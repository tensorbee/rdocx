#![allow(non_camel_case_types)]

use std::collections::{BTreeMap, BTreeSet};
use std::fmt;
use std::io::Write;

use oxml_core::OxmlError;
use oxml_core::raw_xml::{capture_element, capture_empty_element};
use oxml_core::xml::{local_name, matches_local_name};
use oxml_core::xml_text::{decode_plain, resolve_entity};
use oxml_drawing::color::{
    ColorChoice, ColorMap, ColorMapSlot, ResolvedColor, ThemeColorSlot, apply_color_transforms,
    resolve_color,
};
use oxml_drawing::fill::{Fill, SolidFill};
use oxml_drawing::line::{
    CT_LineProperties, LineDash as DrawingLineDash, PresetDash, ST_PresetLineDashVal,
};
use oxml_drawing::order::OrderedRawChildren;
use oxml_drawing::shape_props::{CT_ShapeProperties, ShapePropertiesError};
use oxml_drawing::text::{CT_TextBody, CT_TextCharacterProperties, TextError};
use oxml_drawing::theme::CT_OfficeStyleSheet;
use oxml_layout::{
    Color, FillRule, FontManager, GlyphRun, GroupElement, Paint, Path, PathCommand, PathElement,
    Point, PositionedElement, Rect, Stroke, Transform,
};
use oxml_sml::{ChartCellValue, ChartRange, ChartRangeUpdate, Column, Workbook};
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer, XmlVersion};

pub use oxml_drawing::color::RgbColor;

/// Project the direct chart title from complete current part bytes without rewriting it.
pub fn chart_plain_title(chart_xml: &[u8]) -> Result<Option<String>> {
    CT_ChartSpace::from_xml(chart_xml)?;
    use quick_xml::name::ResolveResult;
    let mut reader = quick_xml::reader::NsReader::from_reader(chart_xml);
    let mut path: Vec<(u8, Vec<u8>)> = Vec::new();
    let mut rich = String::new();
    let mut cached = String::new();
    let mut has_rich = false;
    let title_prefix = |path: &[(u8, Vec<u8>)]| {
        path.len() >= 4
            && path[..4]
                .iter()
                .map(|(ns, name)| (*ns, name.as_slice()))
                .eq([
                    (1, b"chartSpace".as_slice()),
                    (1, b"chart"),
                    (1, b"title"),
                    (1, b"tx"),
                ])
    };
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(OxmlError::from)?;
        let ns = match ns {
            ResolveResult::Bound(uri)
                if oxml_core::xml::is_same_ooxml_namespace(uri.as_ref(), C_NS) =>
            {
                1
            }
            ResolveResult::Bound(uri)
                if oxml_core::xml::is_same_ooxml_namespace(uri.as_ref(), A_NS) =>
            {
                2
            }
            _ => 0,
        };
        match event {
            event @ (Event::Start(_) | Event::Empty(_)) => {
                let empty = matches!(&event, Event::Empty(_));
                let start = match event {
                    Event::Start(start) | Event::Empty(start) => start,
                    _ => unreachable!(),
                };
                path.push((ns, start.local_name().as_ref().to_vec()));
                if path.len() == 5 && title_prefix(&path) && path[4] == (1, b"rich".to_vec()) {
                    has_rich = true;
                }
                if empty {
                    path.pop();
                }
            }
            Event::End(_) => {
                path.pop();
            }
            Event::Eof => break,
            event => {
                let rich_path = path.len() == 8
                    && title_prefix(&path)
                    && path[4] == (1, b"rich".to_vec())
                    && path[5] == (2, b"p".to_vec())
                    && path[6].0 == 2
                    && matches!(path[6].1.as_slice(), b"r" | b"fld")
                    && path[7] == (2, b"t".to_vec());
                let cache_path = path.len() == 8
                    && title_prefix(&path)
                    && path[4..]
                        .iter()
                        .map(|(ns, name)| (*ns, name.as_slice()))
                        .eq([
                            (1, b"strRef".as_slice()),
                            (1, b"strCache"),
                            (1, b"pt"),
                            (1, b"v"),
                        ]);
                let target = if rich_path {
                    &mut rich
                } else if cache_path {
                    &mut cached
                } else {
                    continue;
                };
                match event {
                    Event::Text(text) => target.push_str(&decode_plain(&text)),
                    Event::CData(text) => target.push_str(&text.decode().map_err(|error| {
                        ChartError::InvalidValue {
                            element: "c:title".into(),
                            value: error.to_string(),
                        }
                    })?),
                    Event::GeneralRef(reference) => target.push_str(&resolve_entity(&reference)),
                    _ => {}
                }
            }
        }
    }
    let title = if has_rich { rich } else { cached };
    Ok((!title.is_empty()).then_some(title))
}

/// The transitional ChartML namespace used by OOXML packages.
pub const C_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
/// The fixed ChartML prefix used by writers in this crate.
pub const C_PREFIX: &str = "c";
/// The DrawingML namespace written on a chart-space root.
pub const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
/// The office-document relationships namespace written on a chart-space root.
pub const R_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAX_CATEGORY_ANNOTATIONS: usize = 16_384;
const PLOT_MARGIN_LEFT: f64 = 36.0;
const PLOT_MARGIN_RIGHT: f64 = 12.0;
const PLOT_MARGIN_TOP: f64 = 12.0;
const PLOT_MARGIN_BOTTOM: f64 = 28.0;

/// Errors produced while reading or writing the implemented ChartML core.
#[derive(Debug)]
pub enum ChartError {
    Xml(OxmlError),
    ShapeProperties(ShapePropertiesError),
    Text(TextError),
    UnexpectedElement(String),
    MissingElement(String),
    DuplicateElement(String),
    InvalidAttribute {
        element: String,
        attribute: String,
        value: String,
    },
    InvalidValue {
        element: String,
        value: String,
    },
}

impl fmt::Display for ChartError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Xml(error) => error.fmt(formatter),
            Self::ShapeProperties(error) => error.fmt(formatter),
            Self::Text(error) => error.fmt(formatter),
            Self::UnexpectedElement(element) => {
                write!(formatter, "unexpected ChartML element: {element}")
            }
            Self::MissingElement(element) => {
                write!(formatter, "ChartML requires {element}")
            }
            Self::DuplicateElement(element) => {
                write!(formatter, "ChartML contains duplicate {element}")
            }
            Self::InvalidAttribute {
                element,
                attribute,
                value,
            } => write!(
                formatter,
                "ChartML {element} has invalid @{attribute}: {value}"
            ),
            Self::InvalidValue { element, value } => {
                write!(formatter, "ChartML {element} has invalid value: {value}")
            }
        }
    }
}

impl std::error::Error for ChartError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Xml(error) => Some(error),
            Self::ShapeProperties(error) => Some(error),
            Self::Text(error) => Some(error),
            _ => None,
        }
    }
}

impl From<OxmlError> for ChartError {
    fn from(error: OxmlError) -> Self {
        Self::Xml(error)
    }
}

impl From<ShapePropertiesError> for ChartError {
    fn from(error: ShapePropertiesError) -> Self {
        Self::ShapeProperties(error)
    }
}

impl From<TextError> for ChartError {
    fn from(error: TextError) -> Self {
        Self::Text(error)
    }
}

pub type Result<T> = std::result::Result<T, ChartError>;

/// One supported two-dimensional chart family.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ChartKind {
    Bar,
    Line,
    Pie,
    Doughnut,
    Area,
    Scatter,
    Radar,
}

/// Where a perpendicular category or value axis crosses (`c:crosses`).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum Crosses {
    AutoZero,
    Min,
    Max,
}

impl Crosses {
    /// The ChartML lexical value.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::AutoZero => "autoZero",
            Self::Min => "min",
            Self::Max => "max",
        }
    }

    /// Parse one of the three supported ChartML `ST_Crosses` lexical values.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "autoZero" => Some(Self::AutoZero),
            "min" => Some(Self::Min),
            "max" => Some(Self::Max),
            _ => None,
        }
    }
}

/// Optional font settings applied to authored chart titles, axis tick labels or legends.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ChartFont {
    pub name: Option<String>,
    pub size_pt: Option<f64>,
    pub color: Option<RgbColor>,
}

/// Marker symbol on a line, scatter or radar chart series (`c:marker/c:symbol`).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum MarkerSymbol {
    None,
    Circle,
    Square,
    Diamond,
    Triangle,
    Plus,
    Star,
    X,
    Dash,
    Dot,
    Auto,
}

impl MarkerSymbol {
    /// ChartML `ST_MarkerStyle` lexical value.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Circle => "circle",
            Self::Square => "square",
            Self::Diamond => "diamond",
            Self::Triangle => "triangle",
            Self::Plus => "plus",
            Self::Star => "star",
            Self::X => "x",
            Self::Dash => "dash",
            Self::Dot => "dot",
            Self::Auto => "auto",
        }
    }

    /// Parse a ChartML `ST_MarkerStyle` lexical value.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "none" => Some(Self::None),
            "circle" => Some(Self::Circle),
            "square" => Some(Self::Square),
            "diamond" => Some(Self::Diamond),
            "triangle" => Some(Self::Triangle),
            "plus" => Some(Self::Plus),
            "star" => Some(Self::Star),
            "x" => Some(Self::X),
            "dash" => Some(Self::Dash),
            "dot" => Some(Self::Dot),
            "auto" => Some(Self::Auto),
            _ => None,
        }
    }
}

/// Preset line dash pattern on a series stroke (`a:prstDash`).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum LineDash {
    Solid,
    Dash,
    Dot,
    DashDot,
    LongDash,
    SysDash,
    SysDot,
}

impl LineDash {
    /// DrawingML `ST_PresetLineDashVal` lexical value.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Solid => "solid",
            Self::Dash => "dash",
            Self::Dot => "dot",
            Self::DashDot => "dashDot",
            Self::LongDash => "lgDash",
            Self::SysDash => "sysDash",
            Self::SysDot => "sysDot",
        }
    }

    /// Parse a DrawingML preset line dash name.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "solid" => Some(Self::Solid),
            "dash" => Some(Self::Dash),
            "dot" => Some(Self::Dot),
            "dashDot" => Some(Self::DashDot),
            "lgDash" => Some(Self::LongDash),
            "sysDash" => Some(Self::SysDash),
            "sysDot" => Some(Self::SysDot),
            _ => None,
        }
    }

    const fn to_drawing(self) -> ST_PresetLineDashVal {
        match self {
            Self::Solid => ST_PresetLineDashVal::Solid,
            Self::Dash => ST_PresetLineDashVal::Dash,
            Self::Dot => ST_PresetLineDashVal::Dot,
            Self::DashDot => ST_PresetLineDashVal::DashDot,
            Self::LongDash => ST_PresetLineDashVal::LargeDash,
            Self::SysDash => ST_PresetLineDashVal::SystemDash,
            Self::SysDot => ST_PresetLineDashVal::SystemDot,
        }
    }
}

/// Marker appearance on a chart series (`c:marker`).
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct MarkerStyle {
    pub symbol: MarkerSymbol,
    pub size_pt: Option<u8>,
    pub color: Option<RgbColor>,
}

/// Per-series visual overrides (`c:spPr` and `c:marker`).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct SeriesStyle {
    pub color: Option<RgbColor>,
    pub line_width_pt: Option<f64>,
    pub line_dash: Option<LineDash>,
    pub marker: Option<MarkerStyle>,
}

/// Native ChartML trendline (`c:trendline`).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum Trendline {
    Linear,
    Polynomial(u8),
}

/// One data series for chart authoring, with optional per-series styling and trendline.
#[derive(Clone, Debug, PartialEq)]
pub struct ChartSeries {
    pub name: String,
    pub values: Vec<f64>,
    pub style: Option<SeriesStyle>,
    pub trendline: Option<Trendline>,
}

impl ChartSeries {
    /// Create a plain unstyled series with no trendline.
    pub fn new(name: impl Into<String>, values: Vec<f64>) -> Self {
        Self {
            name: name.into(),
            values,
            style: None,
            trendline: None,
        }
    }
}

/// Data used to author one chart and its editable workbook.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ChartData {
    pub categories: Vec<String>,
    pub series: Vec<ChartSeries>,
    pub number_format: Option<String>,
    pub category_axis_title: Option<String>,
    pub value_axis_title: Option<String>,
    pub palette: Vec<RgbColor>,
    pub x_log_base: Option<f64>,
    pub y_log_base: Option<f64>,
    pub crosses_x_axis: Option<Crosses>,
    pub rounded_corners: Option<bool>,
    pub axis_title_font: Option<ChartFont>,
    pub tick_label_font: Option<ChartFont>,
    pub legend_font: Option<ChartFont>,
    pub legend_position: Option<LegendPosition>,
}

/// Authors one ChartML part and its editable workbook from one validated source.
pub fn authored_chart_parts(
    kind: ChartKind,
    data: &ChartData,
    workbook_relationship_id: &str,
) -> Result<(Vec<u8>, Vec<u8>)> {
    validate_chart_data(kind, data)?;
    let category_column = if kind == ChartKind::Scatter {
        Column::Number {
            header: "Category".to_owned(),
            values: data
                .categories
                .iter()
                .map(|value| value.parse::<f64>().expect("validated scatter category"))
                .collect(),
            number_format: None,
        }
    } else {
        Column::Text {
            header: "Category".to_owned(),
            values: data.categories.clone(),
        }
    };
    let mut columns = Vec::with_capacity(data.series.len() + 1);
    columns.push(category_column);
    columns.extend(data.series.iter().map(|entry| Column::Number {
        header: entry.name.clone(),
        values: entry.values.clone(),
        number_format: data.number_format.clone(),
    }));
    let workbook = Workbook::new("Sheet1", columns).map_err(invalid_authoring_value)?;
    let category_formula = workbook
        .formula_range(0)
        .expect("validated categories produce a formula range");
    let number_format = data.number_format.as_deref().unwrap_or("General");
    let mut chart_series = Vec::with_capacity(data.series.len());
    for (index, entry) in data.series.iter().enumerate() {
        let values_formula = workbook
            .formula_range(index + 1)
            .expect("validated series produces a formula range");
        let values = NumericData::new(
            values_formula,
            number_format.to_owned(),
            entry.values.clone(),
        )
        .map_err(invalid_authoring_value)?;
        let mut series = Series::new(index as u32, index as u32, values);
        series.name = Some(
            StringRef::new(
                format!("Sheet1!${}$1", spreadsheet_column_name(index + 1)),
                vec![entry.name.clone()],
            )
            .map_err(invalid_authoring_value)?,
        );
        series.categories = Some(if kind == ChartKind::Scatter {
            AxisData::Numeric(
                NumericData::new(
                    category_formula.clone(),
                    "General".to_owned(),
                    data.categories
                        .iter()
                        .map(|value| value.parse::<f64>().expect("validated scatter category"))
                        .collect(),
                )
                .map_err(invalid_authoring_value)?,
            )
        } else {
            AxisData::String(
                StringRef::new(category_formula.clone(), data.categories.clone())
                    .map_err(invalid_authoring_value)?,
            )
        });
        if let Some(style) = &entry.style {
            series.marker = style.marker.clone();
        }
        series.trendline = entry.trendline;
        chart_series.push(series);
    }
    apply_palette(kind, data, &mut chart_series);

    let category_axis_id = AxisId::new(48_650_112).map_err(invalid_authoring_value)?;
    let value_axis_id = AxisId::new(48_672_768).map_err(invalid_authoring_value)?;
    let axis_ids = [category_axis_id, value_axis_id];
    let (plot, axes) = match kind {
        ChartKind::Bar => (
            Plot::bar(
                BarDirection::Column,
                BarGrouping::Clustered,
                chart_series,
                axis_ids,
            ),
            category_value_axes(category_axis_id, value_axis_id, data)?,
        ),
        ChartKind::Line => (
            Plot::line(Grouping::Standard, chart_series, axis_ids),
            category_value_axes(category_axis_id, value_axis_id, data)?,
        ),
        ChartKind::Pie => (Plot::pie(chart_series), Vec::new()),
        ChartKind::Doughnut => (Plot::doughnut(chart_series), Vec::new()),
        ChartKind::Area => (
            Plot::area(Grouping::Standard, chart_series, axis_ids),
            category_value_axes(category_axis_id, value_axis_id, data)?,
        ),
        ChartKind::Scatter => (
            Plot::scatter(ScatterStyle::LineMarker, chart_series, axis_ids),
            authored_axes(
                [
                    Axis::new(
                        AxisKind::Value,
                        category_axis_id,
                        AxisPosition::Bottom,
                        value_axis_id,
                    ),
                    Axis::new(
                        AxisKind::Value,
                        value_axis_id,
                        AxisPosition::Left,
                        category_axis_id,
                    ),
                ],
                data,
            )?,
        ),
        ChartKind::Radar => (
            Plot::radar(RadarStyle::Standard, chart_series, axis_ids),
            category_value_axes(category_axis_id, value_axis_id, data)?,
        ),
    };
    let mut plot = plot.map_err(invalid_authoring_value)?;
    if let Plot::Pie { data_labels, .. } | Plot::Doughnut { data_labels, .. } = &mut plot {
        *data_labels = Some(CT_DLbls {
            show_percent: true,
            ..CT_DLbls::default()
        });
    }
    let plot_area = CT_PlotArea::new(vec![plot], axes).map_err(invalid_authoring_value)?;
    let rounded_val = if data.rounded_corners.unwrap_or(false) {
        "1"
    } else {
        "0"
    };
    let chart_shell = format!(
        r#"<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><c:roundedCorners val="{rounded_val}"/><c:chart><c:plotArea/></c:chart><c:externalData r:id="{workbook_relationship_id}"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#,
    );
    let mut chart_space = CT_ChartSpace::from_xml(chart_shell.as_bytes())?;
    chart_space.chart.auto_title_deleted = true;
    chart_space.chart.plot_area = plot_area;
    let show_legend = data.legend_position.is_some()
        || data.legend_font.is_some()
        || data.series.len() > 1
        || matches!(kind, ChartKind::Pie | ChartKind::Doughnut);
    chart_space.chart.legend = if show_legend {
        if data.legend_position.is_some() || data.legend_font.is_some() {
            Some(authored_legend(
                data.legend_position.unwrap_or(LegendPosition::Right),
                data.legend_font.as_ref(),
            )?)
        } else {
            Some(CT_Legend::default())
        }
    } else {
        None
    };
    let chart_xml = chart_space.to_xml()?;
    let workbook_bytes = workbook.to_xlsx_bytes().map_err(invalid_authoring_value)?;
    Ok((chart_xml, workbook_bytes))
}

/// Project one supported chart family and its cached data without changing source.
/// Sparse numeric cache entries remain NaN, and sparse labels remain empty.
/// Unsupported plots and incompatible category vectors return contextual errors.
pub fn read_chart_data(chart_xml: &[u8]) -> Result<(ChartKind, ChartData)> {
    let space = CT_ChartSpace::from_xml(chart_xml)?;
    let [plot] = space.chart.plot_area.plots()? else {
        return Err(invalid_authoring_value(
            "chart data projection requires one supported plot",
        ));
    };
    let (kind, series) = match plot {
        Plot::Bar { series, .. } => (ChartKind::Bar, series),
        Plot::Line { series, .. } => (ChartKind::Line, series),
        Plot::Pie { series, .. } => (ChartKind::Pie, series),
        Plot::Doughnut { series, .. } => (ChartKind::Doughnut, series),
        Plot::Area { series, .. } => (ChartKind::Area, series),
        Plot::Scatter { series, .. } => (ChartKind::Scatter, series),
        Plot::Radar { series, .. } => (ChartKind::Radar, series),
    };
    let first = series
        .first()
        .ok_or_else(|| invalid_authoring_value("chart has no series"))?;
    let categories = chart_category_labels(first)?;
    let mut projected = Vec::with_capacity(series.len());
    for item in series {
        if chart_category_labels(item)? != categories {
            return Err(invalid_authoring_value(
                "chart series use different category or X vectors",
            ));
        }
        let name = match &item.name {
            Some(name) => name.values.first().cloned().unwrap_or_default(),
            None if item.opaque_name => chart_literal_name(item)?,
            None => String::new(),
        };
        projected.push(ChartSeries::new(name, chart_dense_numbers(&item.values)?));
    }
    Ok((
        kind,
        ChartData {
            categories,
            series: projected,
            number_format: (first.values.format_code != "General")
                .then(|| first.values.format_code.clone()),
            ..ChartData::default()
        },
    ))
}

/// Reads a bounded XL_CHART_TYPE value from one owned ChartML plot.
/// Valid unsupported or combination plots return None. Reading does not project
/// dense caches, resolve an embedded workbook, or rewrite retained source.
pub fn read_chart_type(chart_xml: &[u8]) -> Result<Option<i64>> {
    oxml_core::xml::validate_strict_xml_1_0(chart_xml)
        .map_err(|error| invalid_authoring_value(format!("invalid chart XML: {error:?}")))?;
    let nodes = chart_source_nodes(chart_xml)?;
    if !nodes
        .first()
        .is_some_and(|node| node.qualified && node.local == b"chartSpace")
        || nodes.iter().filter(|node| node.parent.is_none()).count() != 1
    {
        return Err(invalid_authoring_value("owned chartSpace required"));
    }
    let chart = chart_child_node(&nodes, 0, b"chart")?;
    let area = chart_child_node(&nodes, chart, b"plotArea")?;
    let mut plots = nodes.iter().enumerate().filter(|(_, node)| {
        node.parent == Some(area) && node.qualified && node.local.ends_with(b"Chart")
    });
    let Some((source_plot, plot)) = plots.next() else {
        return Ok(None);
    };
    if plots.next().is_some() {
        return Ok(None);
    }
    // Index physical children once. Each direct child is visited at most twice
    // for series metadata and twice for plot scalars, independently of series count.
    let mut children = vec![Vec::new(); nodes.len()];
    for (index, node) in nodes.iter().enumerate() {
        if let Some(parent) = node.parent {
            children[parent].push(index);
        }
    }
    let mut remaining_work = nodes.len().saturating_mul(4);
    let mut marker_none = false;
    let mut exploded = false;
    for (index, _) in nodes.iter().enumerate().filter(|(_, node)| {
        node.parent == Some(source_plot) && node.qualified && node.local == b"ser"
    }) {
        if let Some(marker) =
            chart_optional_child_node(&nodes, &children, index, b"marker", &mut remaining_work)?
            && let Some(symbol) = chart_optional_child_node(
                &nodes,
                &children,
                marker,
                b"symbol",
                &mut remaining_work,
            )?
        {
            let symbol = chart_type_scalar(chart_xml, &nodes[symbol])?;
            if !matches!(
                symbol.as_str(),
                "auto"
                    | "circle"
                    | "dash"
                    | "diamond"
                    | "dot"
                    | "none"
                    | "picture"
                    | "plus"
                    | "square"
                    | "star"
                    | "triangle"
                    | "x"
            ) {
                return Err(invalid_authoring_value("invalid marker symbol"));
            }
            marker_none |= symbol == "none";
        }
        if let Some(explosion) =
            chart_optional_child_node(&nodes, &children, index, b"explosion", &mut remaining_work)?
        {
            chart_type_scalar(chart_xml, &nodes[explosion])?
                .parse::<u32>()
                .map_err(|_| invalid_authoring_value("invalid series explosion"))?;
            exploded = true;
        }
    }
    let mut scalar = |local: &[u8]| -> Result<Option<String>> {
        chart_optional_child_node(&nodes, &children, source_plot, local, &mut remaining_work)?
            .map(|index| chart_type_scalar(chart_xml, &nodes[index]))
            .transpose()
    };
    Ok(match plot.local.as_slice() {
        b"barChart" => {
            let direction =
                scalar(b"barDir")?.ok_or_else(|| ChartError::MissingElement("c:barDir".into()))?;
            let direction = BarDirection::parse(&direction)
                .ok_or_else(|| invalid_authoring_value("invalid bar direction"))?;
            let grouping = scalar(b"grouping")?.unwrap_or_else(|| "standard".into());
            let grouping = BarGrouping::parse(&grouping)
                .ok_or_else(|| invalid_authoring_value("invalid bar grouping"))?;
            match (direction, grouping) {
                (BarDirection::Bar, BarGrouping::Clustered) => Some(57),
                (BarDirection::Bar, BarGrouping::Stacked) => Some(58),
                (BarDirection::Bar, BarGrouping::PercentStacked) => Some(59),
                (BarDirection::Column, BarGrouping::Clustered) => Some(51),
                (BarDirection::Column, BarGrouping::Stacked) => Some(52),
                (BarDirection::Column, BarGrouping::PercentStacked) => Some(53),
                (_, BarGrouping::Standard) => None,
            }
        }
        b"lineChart" | b"areaChart" => {
            let grouping = scalar(b"grouping")?.unwrap_or_else(|| "standard".into());
            let grouping = Grouping::parse(&grouping)
                .ok_or_else(|| invalid_authoring_value("invalid chart grouping"))?;
            Some(if plot.local == b"areaChart" {
                match grouping {
                    Grouping::Standard => 1,
                    Grouping::Stacked => 76,
                    Grouping::PercentStacked => 77,
                }
            } else {
                match (grouping, marker_none) {
                    (Grouping::Standard, true) => 4,
                    (Grouping::Stacked, true) => 63,
                    (Grouping::PercentStacked, true) => 64,
                    (Grouping::Standard, false) => 65,
                    (Grouping::Stacked, false) => 66,
                    (Grouping::PercentStacked, false) => 67,
                }
            })
        }
        b"pieChart" => Some(if exploded { 69 } else { 5 }),
        b"doughnutChart" => Some(if exploded { 80 } else { -4120 }),
        b"scatterChart" => {
            let value = scalar(b"scatterStyle")?
                .ok_or_else(|| ChartError::MissingElement("c:scatterStyle".into()))?;
            let style = ScatterStyle::parse(&value)
                .ok_or_else(|| invalid_authoring_value("invalid scatter style"))?;
            (style == ScatterStyle::LineMarker && !marker_none).then_some(74)
        }
        b"radarChart" => {
            let value = scalar(b"radarStyle")?
                .ok_or_else(|| ChartError::MissingElement("c:radarStyle".into()))?;
            let style = RadarStyle::parse(&value)
                .ok_or_else(|| invalid_authoring_value("invalid radar style"))?;
            (style == RadarStyle::Standard && !marker_none).then_some(81)
        }
        _ => None,
    })
}

fn chart_optional_child_node(
    nodes: &[ChartSourceNode],
    children: &[Vec<usize>],
    parent: usize,
    local: &[u8],
    remaining_work: &mut usize,
) -> Result<Option<usize>> {
    let mut found = None;
    for &index in &children[parent] {
        *remaining_work = remaining_work
            .checked_sub(1)
            .ok_or_else(|| invalid_authoring_value("chart metadata work limit"))?;
        let node = &nodes[index];
        if node.qualified && node.local == local && found.replace(index).is_some() {
            return Err(ChartError::DuplicateElement(format!(
                "c:{}",
                String::from_utf8_lossy(local)
            )));
        }
    }
    Ok(found)
}

fn chart_type_scalar(xml: &[u8], node: &ChartSourceNode) -> Result<String> {
    let mut reader = Reader::from_reader(&xml[node.start..node.end]);
    let value = match reader.read_event().map_err(OxmlError::from)? {
        Event::Start(element) | Event::Empty(element) => attribute_value(&element, b"val")?
            .ok_or_else(|| invalid_authoring_value("chart type scalar requires val"))?,
        _ => return Err(invalid_authoring_value("chart type scalar root")),
    };
    loop {
        match reader.read_event().map_err(OxmlError::from)? {
            Event::End(_) | Event::Comment(_) | Event::PI(_) => {}
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {}
            Event::Eof => return Ok(value),
            _ => {
                return Err(invalid_authoring_value(
                    "chart type scalar has non-scalar content",
                ));
            }
        }
    }
}

fn chart_dense_numbers(data: &NumericData) -> Result<Vec<f64>> {
    let (count, indexes) = cache_layout(&data.markup, data.values.len())?;
    let count = chart_projection_count(count)?;
    let mut values = vec![f64::NAN; count];
    for (index, value) in indexes.into_iter().zip(&data.values) {
        values[index as usize] = *value;
    }
    Ok(values)
}

fn chart_projection_count(count: u32) -> Result<usize> {
    if count > 1_048_576 {
        return Err(invalid_attribute("ptCount", "val", count.to_string()));
    }
    Ok(count as usize)
}

fn chart_category_labels(series: &Series) -> Result<Vec<String>> {
    let (markup, labels) = match &series.categories {
        Some(AxisData::String(data)) => (&data.markup, data.values.clone()),
        Some(AxisData::Numeric(data)) => (
            &data.markup,
            data.values.iter().map(|value| value.to_string()).collect(),
        ),
        None if series.opaque_categories => {
            return Err(invalid_authoring_value(
                "unsupported literal or multilevel category projection",
            ));
        }
        None => return Ok(Vec::new()),
    };
    let (count, indexes) = cache_layout(markup, labels.len())?;
    let mut values = vec![String::new(); chart_projection_count(count)?];
    for (index, value) in indexes.into_iter().zip(labels) {
        values[index as usize] = value;
    }
    Ok(values)
}

fn chart_literal_name(series: &Series) -> Result<String> {
    for raw in series.raw_children.at(2) {
        let inherited = series
            .namespace_declarations
            .iter()
            .filter_map(|(name, value)| {
                let prefix = if name == "xmlns" {
                    ""
                } else {
                    name.strip_prefix("xmlns:")?
                };
                Some((prefix.as_bytes().to_vec(), value.clone()))
            })
            .collect::<NamespaceBindings>();
        let mut reader = Reader::from_reader(raw);
        let mut buffer = Vec::new();
        let mut namespaces = inherited;
        let mut depth = 0usize;
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    if depth == 0 {
                        if chart_child_local(&element, &namespaces)?.as_deref() != Some(b"tx") {
                            break;
                        }
                        namespaces = chart_bindings(&namespaces, &element)?;
                    }
                    if depth == 1
                        && chart_child_local(&element, &namespaces)?.as_deref() == Some(b"v")
                    {
                        let value = capture_element(&mut reader, &element)?;
                        return Ok(parse_text_element(&value, b"v", &namespaces)?.0);
                    }
                    depth += 1;
                }
                Event::End(_) => {
                    depth = depth.saturating_sub(1);
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
    }
    Err(invalid_authoring_value(
        "unsupported series name projection",
    ))
}

/// Resolve only the root-owned ChartML externalData relationships attribute.
pub fn chart_workbook_relationship_id(chart_xml: &[u8]) -> Result<Option<String>> {
    use quick_xml::name::ResolveResult;
    use quick_xml::reader::NsReader;
    CT_ChartSpace::from_xml(chart_xml)?;
    let mut reader = NsReader::from_reader(chart_xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut result = None;
    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(OxmlError::from)?;
        let empty = matches!(&event, Event::Empty(_));
        match (namespace, event) {
            (namespace, Event::Start(element) | Event::Empty(element)) => {
                if depth == 1
                    && matches!(namespace, ResolveResult::Bound(value) if oxml_core::xml::is_same_ooxml_namespace(value.as_ref(), C_NS))
                    && element.local_name().as_ref() == b"externalData"
                {
                    if result.is_some() {
                        return Err(ChartError::DuplicateElement("c:externalData".into()));
                    }
                    for attribute in element.attributes() {
                        let attribute = attribute.map_err(OxmlError::from)?;
                        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                        if matches!(namespace, ResolveResult::Bound(value) if oxml_core::xml::is_same_ooxml_namespace(value.as_ref(), R_NS))
                            && local.as_ref() == b"id"
                        {
                            result = Some(
                                attribute
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        reader.decoder(),
                                    )
                                    .map_err(OxmlError::from)?
                                    .into_owned(),
                            );
                        }
                    }
                    if result.is_none() {
                        return Err(ChartError::MissingElement("c:externalData/@r:id".into()));
                    }
                }
                if !empty {
                    depth += 1;
                }
            }
            (_, Event::End(_)) => {
                depth = depth.saturating_sub(1);
            }
            (_, Event::DocType(_)) => {
                return Err(invalid_authoring_value(
                    "DOCTYPE is unsupported in chart data",
                ));
            }
            (_, Event::Eof) => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(result)
}

#[derive(Debug)]
struct ChartSourceNode {
    local: Vec<u8>,
    qualified: bool,
    strict_chart: bool,
    drawing: bool,
    strict_drawing: bool,
    parent: Option<usize>,
    start: usize,
    end: usize,
    close_start: Option<usize>,
}

fn chart_source_nodes(xml: &[u8]) -> Result<Vec<ChartSourceNode>> {
    use quick_xml::name::ResolveResult;
    use quick_xml::reader::NsReader;
    let mut reader = NsReader::from_reader(xml);
    let mut nodes: Vec<ChartSourceNode> = Vec::new();
    let mut stack = Vec::new();
    let mut buffer = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?;
        let end = reader.buffer_position() as usize;
        let empty = matches!(&event, Event::Empty(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let (namespace, local) = reader.resolver().resolve_element(element.name());
                let qualified = matches!(namespace, ResolveResult::Bound(value) if oxml_core::xml::is_same_ooxml_namespace(value.as_ref(), C_NS));
                let strict_chart = matches!(namespace, ResolveResult::Bound(value) if value.as_ref() == STRICT_CHART_NS.as_bytes());
                let strict_drawing = matches!(namespace, ResolveResult::Bound(value) if value.as_ref() == STRICT_DRAWING_NS.as_bytes());
                let drawing = matches!(namespace, ResolveResult::Bound(value) if oxml_core::xml::is_same_ooxml_namespace(value.as_ref(), A_NS));
                let local = local.as_ref().to_vec();
                let index = nodes.len();
                if index >= 1_000_000 {
                    return Err(invalid_authoring_value("chart XML node limit"));
                }
                nodes.push(ChartSourceNode {
                    local,
                    qualified,
                    strict_chart,
                    drawing,
                    strict_drawing,
                    parent: stack.last().copied(),
                    start,
                    end,
                    close_start: None,
                });
                if !empty {
                    stack.push(index);
                }
            }
            Event::End(_) => {
                let index = stack
                    .pop()
                    .ok_or_else(|| invalid_authoring_value("unbalanced chart source"))?;
                nodes[index].end = end;
                nodes[index].close_start = Some(start);
            }
            Event::Text(text) if stack.is_empty() && !text.iter().all(u8::is_ascii_whitespace) => {
                return Err(invalid_authoring_value("text outside chart XML root"));
            }
            Event::CData(_) | Event::GeneralRef(_) if stack.is_empty() => {
                return Err(invalid_authoring_value("content outside chart XML root"));
            }
            Event::Decl(_) if start != 0 && !(start == 3 && xml.starts_with(b"\xef\xbb\xbf")) => {
                return Err(invalid_authoring_value("misplaced chart XML declaration"));
            }
            Event::DocType(_) => {
                return Err(invalid_authoring_value(
                    "DOCTYPE is unsupported in chart source",
                ));
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    if !stack.is_empty() {
        return Err(invalid_authoring_value("truncated chart source"));
    }
    Ok(nodes)
}

fn chart_child_node(nodes: &[ChartSourceNode], parent: usize, local: &[u8]) -> Result<usize> {
    let found = nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| node.parent == Some(parent) && node.qualified && node.local == local)
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    let [index] = found.as_slice() else {
        return Err(invalid_authoring_value(format!(
            "chart data requires one owned {}",
            String::from_utf8_lossy(local)
        )));
    };
    Ok(*index)
}

fn chart_source_series(xml: &[u8]) -> Result<Vec<Series>> {
    CT_ChartSpace::from_xml(xml)?.chart.plot_area.series()
}

fn resized_chart_range(original: &ChartRange, count: usize) -> Result<ChartRange> {
    let mut range = original.clone();
    range.last_row = range
        .first_row
        .checked_add(
            count
                .checked_sub(1)
                .ok_or_else(|| invalid_authoring_value("empty chart data range"))?,
        )
        .ok_or_else(|| invalid_authoring_value("chart data row overflow"))?;
    range.formula().map_err(invalid_authoring_value)?;
    Ok(range)
}

fn replaced_string_reference(
    original: &StringRef,
    formula: String,
    values: Vec<String>,
) -> StringRef {
    let mut result = original.clone();
    result.formula = formula;
    result.values = values;
    result.markup.declared_point_count = None;
    result.markup.point_indexes.clear();
    result
}

fn replaced_numeric_reference(
    original: &NumericData,
    formula: String,
    values: Vec<f64>,
    number_format: Option<&str>,
) -> NumericData {
    let mut result = original.clone();
    result.formula = formula;
    result.values = values;
    if let Some(format) = number_format {
        result.format_code = format.to_owned();
    }
    result.markup.declared_point_count = None;
    result.markup.point_indexes.clear();
    result
}

/// Stage replacement chart caches and only their formula-owned workbook cells.
/// The caller publishes both returned parts together after proving package owners.
/// Original root, plot, axes, legend and surviving series formatting stay exact.
pub fn replace_chart_data(
    chart_xml: &[u8],
    workbook: &[u8],
    data: &ChartData,
) -> Result<(Vec<u8>, Vec<u8>)> {
    replace_chart_data_in_dialect(chart_xml, workbook, data, false)
}

fn replace_chart_data_in_dialect(
    chart_xml: &[u8],
    workbook: &[u8],
    data: &ChartData,
    strict: bool,
) -> Result<(Vec<u8>, Vec<u8>)> {
    let chart_namespace = if strict { STRICT_CHART_NS } else { C_NS };
    let (kind, current) = read_chart_data(chart_xml)?;
    validate_chart_data(kind, data)?;
    if data.category_axis_title.is_some()
        || data.value_axis_title.is_some()
        || !data.palette.is_empty()
    {
        return Err(invalid_authoring_value(
            "replace_data changes chart data, not axis titles or palette",
        ));
    }
    let workbook_id = chart_workbook_relationship_id(chart_xml)?
        .ok_or_else(|| invalid_authoring_value("chart has no embedded workbook reference"))?;
    let old_series = chart_source_series(chart_xml)?;
    let first = old_series
        .first()
        .ok_or_else(|| invalid_authoring_value("chart has no editable series"))?;
    let first_name = first
        .name
        .as_ref()
        .ok_or_else(|| invalid_authoring_value("series title needs an owned workbook formula"))?;
    let name_origin =
        ChartRange::from_formula(&first_name.formula).map_err(invalid_authoring_value)?;
    let values_origin =
        ChartRange::from_formula(&first.values.formula).map_err(invalid_authoring_value)?;
    if name_origin.first_row != name_origin.last_row || name_origin.sheet != values_origin.sheet {
        return Err(invalid_authoring_value(
            "series title and values must own one embedded worksheet",
        ));
    }
    let category_origin = match first.categories.as_ref() {
        Some(AxisData::String(reference)) => ChartRange::from_formula(&reference.formula),
        Some(AxisData::Numeric(reference)) => ChartRange::from_formula(&reference.formula),
        None => {
            return Err(invalid_authoring_value(
                "categories need an owned workbook formula",
            ));
        }
    }
    .map_err(invalid_authoring_value)?;
    if category_origin.sheet != values_origin.sheet {
        return Err(invalid_authoring_value(
            "chart data must own one embedded worksheet",
        ));
    }
    // Validate every formula boundary before an unchanged-data fast path.
    for series in &old_series {
        for formula in [
            series.name.as_ref().map(|r| r.formula.as_str()),
            Some(series.values.formula.as_str()),
            series.categories.as_ref().map(|r| match r {
                AxisData::String(r) => r.formula.as_str(),
                AxisData::Numeric(r) => r.formula.as_str(),
            }),
        ] {
            let formula = formula.ok_or_else(|| {
                invalid_authoring_value("series needs ordinary formula-backed data")
            })?;
            let range = ChartRange::from_formula(formula).map_err(invalid_authoring_value)?;
            if range.sheet != values_origin.sheet {
                return Err(invalid_authoring_value(
                    "series formula refers to a different worksheet",
                ));
            }
        }
    }
    let same_series_values = |a: &[ChartSeries], b: &[ChartSeries]| {
        a.len() == b.len()
            && a.iter()
                .zip(b)
                .all(|(lhs, rhs)| lhs.name == rhs.name && lhs.values == rhs.values)
    };
    if data.categories == current.categories
        && same_series_values(&data.series, &current.series)
        && data.number_format.as_ref().is_none_or(|format| {
            Some(format) == current.number_format.as_ref()
                || (format == "General" && current.number_format.is_none())
        })
    {
        oxml_sml::chart_unused_columns(workbook, &values_origin.sheet, 0)
            .map_err(invalid_authoring_value)?;
        return Ok((chart_xml.to_vec(), workbook.to_vec()));
    }
    let nodes = chart_source_nodes(chart_xml)?;
    let chart = chart_child_node(&nodes, 0, b"chart")?;
    let plot_area = chart_child_node(&nodes, chart, b"plotArea")?;
    let plot = chart_child_node(&nodes, plot_area, chart_kind_element(kind))?;
    let verify_dialect = |index: usize| {
        let node = &nodes[index];
        if strict && !node.strict_chart {
            return Err(invalid_authoring_value(
                "chart data target uses a different OOXML dialect",
            ));
        }
        Ok(())
    };
    verify_dialect(plot)?;
    let series_nodes = nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| node.parent == Some(plot) && node.qualified && node.local == b"ser")
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    if series_nodes.len() != old_series.len() {
        return Err(invalid_authoring_value(
            "editable series source inventory disagrees",
        ));
    }
    let mut updates = Vec::new();
    let mut patches = Vec::new();
    for (ordinal, (old, &source_index)) in old_series.iter().zip(&series_nodes).enumerate() {
        let old_name = old
            .name
            .as_ref()
            .ok_or_else(|| invalid_authoring_value("series title needs formula-backed data"))?;
        let old_name_range =
            ChartRange::from_formula(&old_name.formula).map_err(invalid_authoring_value)?;
        if old_name_range.first_row != old_name_range.last_row {
            return Err(invalid_authoring_value(
                "series title formula must own one cell",
            ));
        }
        let old_value_range =
            ChartRange::from_formula(&old.values.formula).map_err(invalid_authoring_value)?;
        let categories = old
            .categories
            .as_ref()
            .ok_or_else(|| invalid_authoring_value("series categories are missing"))?;
        let old_category_range = ChartRange::from_formula(match categories {
            AxisData::String(r) => &r.formula,
            AxisData::Numeric(r) => &r.formula,
        })
        .map_err(invalid_authoring_value)?;
        let Some(entry) = data.series.get(ordinal) else {
            for original in [old_name_range, old_value_range, old_category_range] {
                updates.push(ChartRangeUpdate {
                    number_format: None,
                    original: Some(original),
                    target: None,
                    values: Vec::new(),
                });
            }
            patches.push((
                nodes[source_index].start,
                nodes[source_index].end,
                Vec::new(),
            ));
            continue;
        };
        let (name, values) = (&entry.name, &entry.values);
        let new_value_range = resized_chart_range(&old_value_range, values.len())?;
        let new_category_range = resized_chart_range(&old_category_range, data.categories.len())?;
        updates.push(ChartRangeUpdate {
            number_format: None,
            original: Some(old_name_range.clone()),
            target: Some(old_name_range.clone()),
            values: vec![ChartCellValue::Text(name.clone())],
        });
        updates.push(ChartRangeUpdate {
            number_format: Some(
                data.number_format
                    .as_deref()
                    .unwrap_or(&old.values.format_code)
                    .to_owned(),
            ),
            original: Some(old_value_range),
            target: Some(new_value_range.clone()),
            values: values.iter().copied().map(ChartCellValue::Number).collect(),
        });
        let category_cells = if matches!(categories, AxisData::Numeric(_)) {
            data.categories
                .iter()
                .map(|value| {
                    value
                        .parse::<f64>()
                        .map(ChartCellValue::Number)
                        .map_err(invalid_authoring_value)
                })
                .collect::<Result<Vec<_>>>()?
        } else {
            data.categories
                .iter()
                .cloned()
                .map(ChartCellValue::Text)
                .collect()
        };
        updates.push(ChartRangeUpdate {
            number_format: None,
            original: Some(old_category_range),
            target: Some(new_category_range.clone()),
            values: category_cells,
        });
        let tx = chart_child_node(&nodes, source_index, b"tx")?;
        let name_ref = chart_child_node(&nodes, tx, b"strRef")?;
        verify_dialect(name_ref)?;
        let name_reference = replaced_string_reference(
            old_name,
            old_name_range.formula().map_err(invalid_authoring_value)?,
            vec![name.clone()],
        );
        patches.push((
            nodes[name_ref].start,
            nodes[name_ref].end,
            name_reference.to_xml_in_namespace(chart_namespace)?,
        ));
        let value_wrapper = chart_child_node(
            &nodes,
            source_index,
            if kind == ChartKind::Scatter {
                b"yVal"
            } else {
                b"val"
            },
        )?;
        let value_ref = chart_child_node(&nodes, value_wrapper, b"numRef")?;
        verify_dialect(value_ref)?;
        let value_reference = replaced_numeric_reference(
            &old.values,
            new_value_range.formula().map_err(invalid_authoring_value)?,
            values.clone(),
            data.number_format.as_deref(),
        );
        patches.push((
            nodes[value_ref].start,
            nodes[value_ref].end,
            value_reference.to_xml_in_namespace(chart_namespace)?,
        ));
        let category_wrapper = chart_child_node(
            &nodes,
            source_index,
            if kind == ChartKind::Scatter {
                b"xVal"
            } else {
                b"cat"
            },
        )?;
        let (local, bytes) = match categories {
            AxisData::String(reference) => (
                b"strRef".as_slice(),
                replaced_string_reference(
                    reference,
                    new_category_range
                        .formula()
                        .map_err(invalid_authoring_value)?,
                    data.categories.clone(),
                )
                .to_xml_in_namespace(chart_namespace)?,
            ),
            AxisData::Numeric(reference) => (
                b"numRef".as_slice(),
                replaced_numeric_reference(
                    reference,
                    new_category_range
                        .formula()
                        .map_err(invalid_authoring_value)?,
                    data.categories
                        .iter()
                        .map(|v| v.parse::<f64>().map_err(invalid_authoring_value))
                        .collect::<Result<Vec<_>>>()?,
                    None,
                )
                .to_xml_in_namespace(chart_namespace)?,
            ),
        };
        let category_ref = chart_child_node(&nodes, category_wrapper, local)?;
        verify_dialect(category_ref)?;
        patches.push((nodes[category_ref].start, nodes[category_ref].end, bytes));
    }
    let added = data.series.len().saturating_sub(old_series.len());
    if added > 0 {
        let free = oxml_sml::chart_unused_columns(workbook, &values_origin.sheet, added)
            .map_err(invalid_authoring_value)?;
        let (default_xml, _) = authored_chart_parts(kind, data, &workbook_id)?;
        let defaults = chart_source_series(&default_xml)?;
        let max_index = old_series.iter().map(|s| s.index).max().unwrap();
        let max_order = old_series.iter().map(|s| s.order).max().unwrap();
        let mut bytes = Vec::new();
        for (offset, column) in free.into_iter().enumerate() {
            let ordinal = old_series.len() + offset;
            let entry = &data.series[ordinal];
            let (name, values) = (&entry.name, &entry.values);
            let mut series = defaults[ordinal].clone();
            let step = u32::try_from(offset + 1).map_err(invalid_authoring_value)?;
            series.index = max_index
                .checked_add(step)
                .ok_or_else(|| invalid_authoring_value("chart series index overflow"))?;
            series.order = max_order
                .checked_add(step)
                .ok_or_else(|| invalid_authoring_value("chart series order overflow"))?;
            let mut title = name_origin.clone();
            title.column = column;
            let mut numbers = resized_chart_range(&values_origin, values.len())?;
            numbers.column = column;
            let category = resized_chart_range(&category_origin, data.categories.len())?;
            series.name = Some(StringRef::new(
                title.formula().map_err(invalid_authoring_value)?,
                vec![name.clone()],
            )?);
            series.values = NumericData::new(
                numbers.formula().map_err(invalid_authoring_value)?,
                data.number_format
                    .as_deref()
                    .unwrap_or(&first.values.format_code)
                    .to_owned(),
                values.clone(),
            )?;
            series.categories = Some(if kind == ChartKind::Scatter {
                AxisData::Numeric(NumericData::new(
                    category.formula().map_err(invalid_authoring_value)?,
                    "General".into(),
                    data.categories
                        .iter()
                        .map(|v| v.parse::<f64>().map_err(invalid_authoring_value))
                        .collect::<Result<Vec<_>>>()?,
                )?)
            } else {
                AxisData::String(StringRef::new(
                    category.formula().map_err(invalid_authoring_value)?,
                    data.categories.clone(),
                )?)
            });
            updates.push(ChartRangeUpdate {
                number_format: None,
                original: None,
                target: Some(title),
                values: vec![ChartCellValue::Text(name.clone())],
            });
            updates.push(ChartRangeUpdate {
                number_format: Some(
                    data.number_format
                        .as_deref()
                        .unwrap_or(&first.values.format_code)
                        .to_owned(),
                ),
                original: None,
                target: Some(numbers),
                values: values.iter().copied().map(ChartCellValue::Number).collect(),
            });
            bytes.extend(series.to_xml_for_plot_in_dialect(kind == ChartKind::Scatter, strict)?);
        }
        let position = nodes[*series_nodes.last().unwrap()].end;
        patches.push((position, position, bytes));
    }
    let updated_workbook =
        oxml_sml::merge_chart_ranges(workbook, &updates).map_err(invalid_authoring_value)?;
    patches.sort_by_key(|(start, end, _)| (*start, *end));
    for pair in patches.windows(2) {
        if pair[0].1 > pair[1].0 {
            return Err(invalid_authoring_value(
                "overlapping chart data source edits",
            ));
        }
    }
    let mut updated_chart = chart_xml.to_vec();
    for (start, end, bytes) in patches.into_iter().rev() {
        updated_chart.splice(start..end, bytes);
    }
    let (_, projected) = read_chart_data(&updated_chart)?;
    if projected.categories != data.categories
        || !same_series_values(&projected.series, &data.series)
    {
        return Err(invalid_authoring_value(
            "replacement chart cache projection disagrees with requested data",
        ));
    }
    Ok((updated_chart, updated_workbook))
}

/// Replace an editable Word chart's data and explicitly supplied appearance.
/// The legacy replacement path remains data-only for existing callers.
pub fn replace_word_chart_data(
    chart_xml: &[u8],
    workbook: &[u8],
    data: &ChartData,
) -> Result<(Vec<u8>, Vec<u8>)> {
    let mut reader = quick_xml::reader::NsReader::from_reader(chart_xml);
    let strict = loop {
        let (namespace, event) = reader.read_resolved_event().map_err(OxmlError::from)?;
        if matches!(event, Event::Start(_) | Event::Empty(_) | Event::Eof) {
            break matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == STRICT_CHART_NS.as_bytes());
        }
    };
    let mut values = data.clone();
    values.category_axis_title = None;
    values.value_axis_title = None;
    values.palette.clear();
    let (chart, workbook) = replace_chart_data_in_dialect(chart_xml, workbook, &values, strict)?;
    let appearance_requested = data.number_format.is_some()
        || data.category_axis_title.is_some()
        || data.value_axis_title.is_some()
        || !data.palette.is_empty()
        || data.x_log_base.is_some()
        || data.y_log_base.is_some()
        || data.crosses_x_axis.is_some()
        || data.rounded_corners.is_some()
        || requested_chart_font(data.axis_title_font.as_ref()).is_some()
        || requested_chart_font(data.tick_label_font.as_ref()).is_some()
        || requested_chart_font(data.legend_font.as_ref()).is_some()
        || data.legend_position.is_some()
        || data
            .series
            .iter()
            .any(|series| series.style.is_some() || series.trendline.is_some());
    if !appearance_requested {
        return Ok((chart, workbook));
    }
    let (kind, _) = read_chart_data(&chart)?;
    validate_chart_data(kind, data)?;
    let mut source = ChartAppearance::open(&chart)?;
    let chart_node = chart_child_node(&source.nodes, 0, b"chart")?;
    let area = chart_child_node(&source.nodes, chart_node, b"plotArea")?;
    let plot = chart_child_node(&source.nodes, area, chart_kind_element(kind))?;
    source.series(plot, kind, data)?;
    source.axes(area, kind, data)?;
    source.legend(chart_node, data)?;
    if let Some(rounded) = data.rounded_corners {
        source.scalar(0, "roundedCorners", if rounded { "1" } else { "0" })?;
    }
    let chart = source.finish()?;
    for (projected, requested) in chart_source_series(&chart)?.iter().zip(&data.series) {
        if let Some(marker) = requested
            .style
            .as_ref()
            .and_then(|style| style.marker.as_ref())
        {
            let matches = projected.marker.as_ref().is_some_and(|current| {
                current.symbol == marker.symbol
                    && marker
                        .size_pt
                        .is_none_or(|size| current.size_pt == Some(size))
                    && marker
                        .color
                        .is_none_or(|color| current.color == Some(color))
            });
            if !matches {
                return Err(invalid_authoring_value(
                    "edited marker has no supported projection",
                ));
            }
        }
        if requested.trendline.is_some() && requested.trendline != projected.trendline {
            return Err(invalid_authoring_value(
                "edited trendline has no supported projection",
            ));
        }
    }
    Ok((chart, workbook))
}

fn chart_kind_element(kind: ChartKind) -> &'static [u8] {
    match kind {
        ChartKind::Bar => b"barChart",
        ChartKind::Line => b"lineChart",
        ChartKind::Pie => b"pieChart",
        ChartKind::Doughnut => b"doughnutChart",
        ChartKind::Area => b"areaChart",
        ChartKind::Scatter => b"scatterChart",
        ChartKind::Radar => b"radarChart",
    }
}

const STRICT_CHART_NS: &str = "http://purl.oclc.org/ooxml/drawingml/chart";
const STRICT_DRAWING_NS: &str = "http://purl.oclc.org/ooxml/drawingml/main";

/// Direct children in ChartML sequence order for the edited parent types.
fn chart_appearance_sequence(parent: &[u8]) -> &'static [&'static [u8]] {
    match parent {
        b"chartSpace" => &[
            b"date1904",
            b"lang",
            b"roundedCorners",
            b"style",
            b"clrMapOvr",
            b"pivotSource",
            b"protection",
            b"chart",
            b"spPr",
            b"txPr",
            b"externalData",
            b"printSettings",
            b"userShapes",
            b"extLst",
        ],
        b"chart" => &[
            b"title",
            b"autoTitleDeleted",
            b"pivotFmts",
            b"view3D",
            b"floor",
            b"sideWall",
            b"backWall",
            b"plotArea",
            b"legend",
            b"plotVisOnly",
            b"dispBlanksAs",
            b"showDLblsOverMax",
            b"extLst",
        ],
        b"ser" => &[
            b"idx",
            b"order",
            b"tx",
            b"spPr",
            b"invertIfNegative",
            b"pictureOptions",
            b"marker",
            b"explosion",
            b"dPt",
            b"dLbls",
            b"trendline",
            b"errBars",
            b"cat",
            b"xVal",
            b"val",
            b"yVal",
            b"bubbleSize",
            b"bubble3D",
            b"smooth",
            b"shape",
            b"extLst",
        ],
        b"marker" => &[b"symbol", b"size", b"spPr", b"extLst"],
        b"dPt" => &[
            b"idx",
            b"invertIfNegative",
            b"marker",
            b"bubble3D",
            b"explosion",
            b"spPr",
            b"pictureOptions",
            b"extLst",
        ],
        b"catAx" | b"dateAx" | b"serAx" | b"valAx" => &[
            b"axId",
            b"scaling",
            b"delete",
            b"axPos",
            b"majorGridlines",
            b"minorGridlines",
            b"title",
            b"numFmt",
            b"majorTickMark",
            b"minorTickMark",
            b"tickLblPos",
            b"spPr",
            b"txPr",
            b"crossAx",
            b"crosses",
            b"crossesAt",
            b"crossBetween",
            b"auto",
            b"lblAlgn",
            b"lblOffset",
            b"tickLblSkip",
            b"tickMarkSkip",
            b"noMultiLvlLbl",
            b"baseTimeUnit",
            b"majorUnit",
            b"majorTimeUnit",
            b"minorUnit",
            b"minorTimeUnit",
            b"dispUnits",
            b"extLst",
        ],
        b"scaling" => &[b"logBase", b"orientation", b"max", b"min", b"extLst"],
        b"legend" => &[
            b"legendPos",
            b"legendEntry",
            b"layout",
            b"overlay",
            b"spPr",
            b"txPr",
            b"extLst",
        ],
        b"p" => &[b"pPr", b"r", b"br", b"fld", b"endParaRPr", b"extLst"],
        b"pPr" => &[
            b"lnSpc",
            b"spcBef",
            b"spcAft",
            b"buClrTx",
            b"buClr",
            b"buSzTx",
            b"buSzPct",
            b"buSzPts",
            b"buFontTx",
            b"buFont",
            b"buNone",
            b"buAutoNum",
            b"buChar",
            b"buBlip",
            b"tabLst",
            b"defRPr",
            b"extLst",
        ],
        b"defRPr" | b"rPr" | b"endParaRPr" => &[
            b"ln",
            b"noFill",
            b"solidFill",
            b"gradFill",
            b"blipFill",
            b"pattFill",
            b"grpFill",
            b"effectLst",
            b"effectDag",
            b"highlight",
            b"uLnTx",
            b"uLn",
            b"uFillTx",
            b"uFill",
            b"latin",
            b"ea",
            b"cs",
            b"sym",
            b"hlinkClick",
            b"hlinkMouseOver",
            b"extLst",
        ],
        _ => &[],
    }
}

struct ChartAppearanceChange {
    start: usize,
    end: usize,
    rank: usize,
    bytes: Vec<u8>,
}

/// Splices only the explicitly edited property's source slot.
struct ChartAppearance<'a> {
    xml: &'a [u8],
    strict: bool,
    nodes: Vec<ChartSourceNode>,
    direct_children: Vec<Vec<usize>>,
    changes: Vec<ChartAppearanceChange>,
    empty_parents: BTreeMap<usize, Vec<(usize, Vec<u8>)>>,
}

impl<'a> ChartAppearance<'a> {
    fn open(xml: &'a [u8]) -> Result<Self> {
        oxml_core::xml::validate_strict_xml_1_0(xml)
            .map_err(|error| invalid_authoring_value(format!("invalid chart XML: {error:?}")))?;
        let nodes = chart_source_nodes(xml)?;
        let root = nodes
            .first()
            .filter(|node| node.qualified && node.local == b"chartSpace")
            .ok_or_else(|| invalid_authoring_value("owned chart appearance root is absent"))?;
        let strict = root.strict_chart;
        let mut direct_children = vec![Vec::new(); nodes.len()];
        for (index, node) in nodes.iter().enumerate() {
            if let Some(parent) = node.parent.filter(|_| node.qualified || node.drawing) {
                direct_children[parent].push(index);
            }
        }
        Ok(Self {
            xml,
            strict,
            nodes,
            direct_children,
            changes: Vec::new(),
            empty_parents: BTreeMap::new(),
        })
    }

    fn raw(&self, node: usize) -> &'a [u8] {
        let node = &self.nodes[node];
        &self.xml[node.start..node.end]
    }

    fn children(&self, parent: usize, local: &[u8]) -> Vec<usize> {
        self.direct_children[parent]
            .iter()
            .copied()
            .filter(|&index| self.nodes[index].qualified && self.nodes[index].local == local)
            .collect()
    }

    fn child(&self, parent: usize, local: &[u8]) -> Result<Option<usize>> {
        match self.children(parent, local).as_slice() {
            [] => Ok(None),
            [index] => Ok(Some(*index)),
            _ => Err(invalid_authoring_value(format!(
                "ambiguous chart appearance element {}",
                String::from_utf8_lossy(local)
            ))),
        }
    }

    fn inherited(&self, node: usize) -> Result<NamespaceBindings> {
        let mut ancestors = Vec::new();
        let mut cursor = self.nodes[node].parent;
        while let Some(index) = cursor {
            ancestors.push(index);
            cursor = self.nodes[index].parent;
        }
        let mut scope = Vec::new();
        for index in ancestors.into_iter().rev() {
            let mut reader = Reader::from_reader(self.raw(index));
            if let Event::Start(element) = reader.read_event().map_err(OxmlError::from)? {
                scope = bindings_with_local(&scope, &element)?;
            }
        }
        Ok(scope)
    }

    fn verify_chart_dialect(&self, index: usize) -> Result<()> {
        let node = &self.nodes[index];
        if node.qualified && node.strict_chart == self.strict {
            return Ok(());
        }
        Err(invalid_authoring_value(
            "chart appearance target uses a different OOXML dialect",
        ))
    }

    fn close_fragment(
        &self,
        bytes: &mut Vec<u8>,
        scope: &NamespaceBindings,
        generated: bool,
    ) -> Result<()> {
        let targets = if self.strict {
            [
                (b"c".as_slice(), STRICT_CHART_NS),
                (b"a".as_slice(), STRICT_DRAWING_NS),
            ]
        } else {
            [(b"c".as_slice(), C_NS), (b"a".as_slice(), A_NS)]
        };
        let mut reader = Reader::from_reader(bytes.as_slice());
        let (name_len, local) = match reader.read_event().map_err(OxmlError::from)? {
            Event::Start(element) | Event::Empty(element) => {
                (element.name().as_ref().len(), namespace_bindings(&element)?)
            }
            _ => return Err(invalid_authoring_value("missing chart appearance element")),
        };
        let mut used = [!generated; 2];
        let mut replacements = Vec::new();
        if generated || self.strict {
            let mut reader = Reader::from_reader(bytes.as_slice());
            loop {
                match reader.read_event().map_err(OxmlError::from)? {
                    Event::Start(element) | Event::Empty(element) => {
                        let mut record = |name: &[u8]| {
                            used[0] |= name.starts_with(b"c:");
                            used[1] |= name.starts_with(b"a:");
                        };
                        record(element.name().as_ref());
                        for attribute in element.attributes() {
                            let attribute = attribute.map_err(OxmlError::from)?;
                            let name = attribute.key.as_ref();
                            record(name);
                            let target = match name {
                                b"xmlns:c" => targets[0].1,
                                b"xmlns:a" => targets[1].1,
                                _ => continue,
                            };
                            let uri = attribute
                                .decoded_and_normalized_value(
                                    XmlVersion::Implicit1_0,
                                    element.decoder(),
                                )
                                .map_err(OxmlError::from)?;
                            if !oxml_core::xml::is_same_ooxml_namespace_str(&uri, target) {
                                return Err(invalid_authoring_value(
                                    "chart appearance namespace is shadowed",
                                ));
                            }
                            if uri != target {
                                if !generated {
                                    return Err(invalid_authoring_value(
                                        "retained chart appearance has a conflicting OOXML dialect",
                                    ));
                                }
                                let span =
                                    chart_appearance_value_span(bytes, attribute.value.as_ref())?;
                                replacements.push((span, target.as_bytes()));
                            }
                        }
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
        }
        let mut declarations = String::new();
        for ((prefix, uri), used) in targets.into_iter().zip(used) {
            if !used {
                continue;
            }
            if let Some((_, declared)) = local.iter().find(|(name, _)| name == prefix) {
                if !oxml_core::xml::is_same_ooxml_namespace_str(declared, uri) {
                    return Err(invalid_authoring_value(
                        "chart appearance namespace is shadowed",
                    ));
                }
                continue;
            }
            let inherited = scope.iter().find(|(name, _)| name == prefix);
            if inherited.is_some_and(|(_, value)| {
                if generated || self.strict {
                    value == uri
                } else {
                    oxml_core::xml::is_same_ooxml_namespace_str(value, uri)
                }
            }) {
                continue;
            }
            if !generated && inherited.is_some() {
                return Err(invalid_authoring_value(
                    "chart appearance namespace is shadowed",
                ));
            }
            declarations.push_str(&format!(
                " xmlns:{}=\"{uri}\"",
                String::from_utf8_lossy(prefix)
            ));
        }
        for (span, uri) in replacements.into_iter().rev() {
            bytes.splice(span, uri.iter().copied());
        }
        // New fragments own their local bindings in the physical chart's
        // dialect. Existing markup keeps its original namespace scopes.
        bytes.splice(1 + name_len..1 + name_len, declarations.bytes());
        Ok(())
    }

    fn set(&mut self, parent: usize, local: &[u8], mut bytes: Vec<u8>) -> Result<()> {
        self.verify_chart_dialect(parent)?;
        if let Some(index) = self.child(parent, local)? {
            self.verify_chart_dialect(index)?;
            let scope = self.inherited(index)?;
            self.close_fragment(&mut bytes, &scope, false)?;
            self.changes.push(ChartAppearanceChange {
                start: self.nodes[index].start,
                end: self.nodes[index].end,
                rank: 0,
                bytes,
            });
        } else {
            self.insert(parent, local, bytes)?;
        }
        Ok(())
    }

    fn insert(&mut self, parent: usize, local: &[u8], mut bytes: Vec<u8>) -> Result<()> {
        if !self.nodes[parent].strict_drawing {
            self.verify_chart_dialect(parent)?;
        }
        let node = &self.nodes[parent];
        let sequence = chart_appearance_sequence(&node.local);
        let rank = sequence
            .iter()
            .position(|name| *name == local)
            .ok_or_else(|| invalid_authoring_value("missing chart appearance schema slot"))?;
        let mut reader = Reader::from_reader(self.raw(parent));
        let opening = match reader.read_event().map_err(OxmlError::from)? {
            Event::Start(element) | Event::Empty(element) => element,
            _ => return Err(invalid_authoring_value("missing chart appearance parent")),
        };
        let scope = bindings_with_local(&self.inherited(parent)?, &opening)?;
        self.close_fragment(&mut bytes, &scope, true)?;
        if let Some(close) = node.close_start {
            let offset = self.direct_children[parent]
                .iter()
                .map(|&index| &self.nodes[index])
                .find(|child| {
                    child.qualified == node.qualified
                        && child.strict_drawing == node.strict_drawing
                        && sequence[rank + 1..].contains(&child.local.as_slice())
                })
                .map_or(close, |node| node.start);
            self.changes.push(ChartAppearanceChange {
                start: offset,
                end: offset,
                rank,
                bytes,
            });
        } else if matches!(node.local.as_slice(), b"scaling" | b"legend")
            || node.strict_drawing
                && matches!(
                    node.local.as_slice(),
                    b"p" | b"pPr" | b"defRPr" | b"rPr" | b"endParaRPr"
                )
        {
            self.empty_parents
                .entry(parent)
                .or_default()
                .push((rank, bytes));
        } else {
            return Err(invalid_authoring_value(
                "appearance parent has no editable children",
            ));
        }
        Ok(())
    }

    fn scalar(&mut self, parent: usize, local: &str, value: &str) -> Result<()> {
        let Some(index) = self.child(parent, local.as_bytes())? else {
            let mut writer = Writer::new(Vec::new());
            write_scalar(&mut writer, &format!("c:{local}"), value, None)?;
            return self.insert(parent, local.as_bytes(), writer.into_inner());
        };
        self.verify_chart_dialect(parent)?;
        self.verify_chart_dialect(index)?;
        self.set_existing_attribute(index, b"val", value)
    }

    fn set_existing_attribute(
        &mut self,
        index: usize,
        attribute_name: &[u8],
        value: &str,
    ) -> Result<()> {
        let node = &self.nodes[index];
        let raw = self.raw(index);
        let mut reader = Reader::from_reader(raw);
        let event = reader.read_event().map_err(OxmlError::from)?;
        let empty = matches!(event, Event::Empty(_));
        let (Event::Start(element) | Event::Empty(element)) = event else {
            return Err(invalid_authoring_value("missing chart appearance scalar"));
        };
        let lexical = quick_xml::escape::escape(value);
        for attribute in element.attributes() {
            let attribute = attribute.map_err(OxmlError::from)?;
            if attribute.key.as_ref() != attribute_name {
                continue;
            }
            if attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
                .map_err(OxmlError::from)?
                == value
            {
                return Ok(());
            }
            let span = chart_appearance_value_span(raw, attribute.value.as_ref())?;
            self.changes.push(ChartAppearanceChange {
                start: node.start + span.start,
                end: node.start + span.end,
                rank: 0,
                bytes: lexical.as_bytes().to_vec(),
            });
            return Ok(());
        }
        let offset = node.start + reader.buffer_position() as usize - if empty { 2 } else { 1 };
        self.changes.push(ChartAppearanceChange {
            start: offset,
            end: offset,
            rank: 0,
            bytes: format!(
                r#" {}="{lexical}""#,
                String::from_utf8_lossy(attribute_name)
            )
            .into_bytes(),
        });
        Ok(())
    }

    fn shape(
        &mut self,
        parent: usize,
        previous: Option<CT_ShapeProperties>,
        selected: CT_ShapeProperties,
    ) -> Result<()> {
        let mut merged = previous.unwrap_or_default();
        if let Some(fill) = selected.fill {
            merge_chart_appearance_fill(&mut merged.fill, fill)?;
        }
        if let Some(line) = selected.line {
            let current = merged.line.get_or_insert_with(CT_LineProperties::default);
            if let Some(fill) = line.fill {
                merge_chart_appearance_fill(&mut current.fill, fill)?;
            }
            if line.width.is_some() {
                current.width = line.width;
            }
            if let Some(DrawingLineDash::Preset(dash)) = line.dash {
                match &mut current.dash {
                    Some(DrawingLineDash::Preset(existing)) => existing.value = dash.value,
                    Some(DrawingLineDash::Custom(_)) => {
                        return Err(invalid_authoring_value(
                            "cannot replace an imported custom dash while retaining its markup",
                        ));
                    }
                    None => current.dash = Some(DrawingLineDash::Preset(dash)),
                }
            }
        }
        let mut writer = Writer::new(Vec::new());
        merged.write_xml_as(&mut writer, "c:spPr")?;
        self.set(parent, b"spPr", writer.into_inner())
    }

    fn series(&mut self, plot: usize, kind: ChartKind, data: &ChartData) -> Result<()> {
        let actual = chart_source_series(self.xml)?;
        let series = self.children(plot, b"ser");
        let point_palette = !data.palette.is_empty()
            && matches!(kind, ChartKind::Bar | ChartKind::Pie | ChartKind::Doughnut)
            && series.len() == 1
            && data.series[0]
                .style
                .as_ref()
                .and_then(|style| style.color)
                .is_none();
        for (ordinal, ((node, actual), entry)) in
            series.into_iter().zip(actual).zip(&data.series).enumerate()
        {
            let fallback =
                (!data.palette.is_empty()).then(|| data.palette[ordinal % data.palette.len()]);
            if let Some(shape) = series_shape_with_style(kind, fallback, entry.style.as_ref()) {
                self.shape(node, actual.sp_pr, shape)?;
            }
            if let Some(marker) = entry.style.as_ref().and_then(|style| style.marker.as_ref()) {
                if !matches!(
                    kind,
                    ChartKind::Line | ChartKind::Scatter | ChartKind::Radar
                ) {
                    return Err(invalid_authoring_value(
                        "series marker requires a line, scatter, or radar chart",
                    ));
                }
                if actual.opaque_marker {
                    return Err(invalid_authoring_value(
                        "imported marker cannot be edited without discarding source",
                    ));
                }
                self.marker(node, marker)?;
            }
            if let Some(trendline) = entry.trendline {
                if actual.opaque_trendline {
                    return Err(invalid_authoring_value(
                        "imported trendline cannot be edited without discarding source",
                    ));
                }
                let mut writer = Writer::new(Vec::new());
                write_trendline_xml(&mut writer, trendline)?;
                self.set(node, b"trendline", writer.into_inner())?;
            }
            if point_palette {
                self.palette_points(node, kind, data)?;
            }
        }
        Ok(())
    }

    fn marker(&mut self, series: usize, marker: &MarkerStyle) -> Result<()> {
        let Some(node) = self.child(series, b"marker")? else {
            let mut writer = Writer::new(Vec::new());
            write_marker_xml(&mut writer, marker)?;
            return self.insert(series, b"marker", writer.into_inner());
        };
        self.scalar(node, "symbol", marker.symbol.as_str())?;
        if let Some(size) = marker.size_pt {
            self.scalar(node, "size", &size.to_string())?;
        }
        if let Some(color) = marker.color {
            if let Some(shape) = self.child(node, b"spPr")? {
                self.verify_chart_dialect(shape)?;
                let fill = self.marker_color_child(shape, b"solidFill")?;
                let rgb = self.marker_color_child(fill, b"srgbClr")?;
                self.set_existing_attribute(rgb, b"val", &color.to_string())?;
            } else {
                // Marker color is an area fill even when the series uses a stroke.
                self.shape(node, None, series_shape(ChartKind::Bar, color))?;
            }
        }
        Ok(())
    }

    fn marker_color_child(&self, parent: usize, local: &[u8]) -> Result<usize> {
        let mut matches = self.direct_children[parent]
            .iter()
            .copied()
            .filter(|&index| {
                let node = &self.nodes[index];
                node.drawing && node.strict_drawing == self.strict && node.local == local
            });
        matches
            .next()
            .filter(|_| matches.next().is_none())
            .ok_or_else(|| {
                invalid_authoring_value("imported marker has no unambiguous editable sRGB color")
            })
    }

    fn palette_points(&mut self, series: usize, kind: ChartKind, data: &ChartData) -> Result<()> {
        let mut existing = BTreeMap::new();
        for point in self.children(series, b"dPt") {
            let index = chart_child_node(&self.nodes, point, b"idx")?;
            let (value, _) = scalar_value(self.raw(index), "idx")?;
            let value = value
                .ok_or_else(|| invalid_authoring_value("data point index is absent"))?
                .parse::<usize>()
                .map_err(invalid_authoring_value)?;
            if existing.insert(value, point).is_some() {
                return Err(invalid_authoring_value("data point index is ambiguous"));
            }
        }
        for index in 0..data.categories.len() {
            let selected = series_shape(kind, data.palette[index % data.palette.len()]);
            if let Some(point) = existing.get(&index).copied() {
                let previous = self
                    .child(point, b"spPr")?
                    .map(|node| self.shape_at(node))
                    .transpose()?;
                self.shape(point, previous, selected)?;
            } else {
                let mut writer = Writer::new(Vec::new());
                DataPoint {
                    index: index as u32,
                    sp_pr: selected,
                }
                .write_xml(&mut writer)?;
                self.insert(series, b"dPt", writer.into_inner())?;
            }
        }
        Ok(())
    }

    fn shape_at(&self, node: usize) -> Result<CT_ShapeProperties> {
        let scope = self.text_scope(node)?;
        CT_ShapeProperties::from_xml_with_inherited_namespaces(self.raw(node), &scope)
            .map_err(ChartError::from)
    }

    fn text_scope(&self, node: usize) -> Result<Vec<(String, String)>> {
        self.inherited(node)?
            .into_iter()
            .map(|(name, uri)| {
                String::from_utf8(name)
                    .map(|name| (name, uri))
                    .map_err(invalid_authoring_value)
            })
            .collect()
    }

    fn axes(&mut self, area: usize, kind: ChartKind, data: &ChartData) -> Result<()> {
        let title_font = requested_chart_font(data.axis_title_font.as_ref());
        let tick_font = requested_chart_font(data.tick_label_font.as_ref());
        let controls = data.category_axis_title.is_some()
            || data.value_axis_title.is_some()
            || title_font.is_some()
            || tick_font.is_some()
            || data.x_log_base.is_some()
            || data.y_log_base.is_some()
            || data.crosses_x_axis.is_some();
        if matches!(kind, ChartKind::Pie | ChartKind::Doughnut) {
            return if controls {
                Err(invalid_authoring_value(
                    "axis appearance requires a chart with axes",
                ))
            } else {
                Ok(())
            };
        }
        if !controls && data.number_format.is_none() {
            return Ok(());
        }
        let space = CT_ChartSpace::from_xml(self.xml)?;
        let axes = space.chart.plot_area.axes()?;
        let [plot] = space.chart.plot_area.plots()? else {
            return Err(invalid_authoring_value(
                "axis appearance needs one chart plot",
            ));
        };
        let expected = plot
            .axis_ids()
            .ok_or_else(|| invalid_authoring_value("chart has no editable axes"))?;
        let mut paired = Vec::new();
        for (index, node) in self.nodes.iter().enumerate() {
            if node.parent == Some(area) && node.qualified && AxisKind::parse(&node.local).is_some()
            {
                let id = chart_child_node(&self.nodes, index, b"axId")?;
                let (id, _) = parse_axis_id_scalar(self.raw(id), "axId")?;
                if expected.contains(&id) {
                    let axis = axes.iter().find(|axis| axis.id == id).ok_or_else(|| {
                        invalid_authoring_value("chart axis source identity disagrees")
                    })?;
                    paired.push((index, axis));
                }
            }
        }
        if paired.len() != 2 {
            return Err(invalid_authoring_value(
                "chart appearance requires two owned axes",
            ));
        }
        let x_axis = |axis: &Axis| {
            if kind == ChartKind::Scatter {
                matches!(axis.position, AxisPosition::Top | AxisPosition::Bottom)
            } else {
                axis.kind != AxisKind::Value
            }
        };
        if x_axis(paired[0].1) == x_axis(paired[1].1) {
            return Err(invalid_authoring_value(
                "chart axes cannot be disambiguated",
            ));
        }
        let mut title_font_applied = false;
        for (node, axis) in paired {
            let is_x = x_axis(axis);
            let title = if is_x {
                data.category_axis_title.as_deref()
            } else {
                data.value_axis_title.as_deref()
            };
            if title.is_some() || title_font.is_some() && self.child(node, b"title")?.is_some() {
                self.axis_title(node, title, title_font)?;
                title_font_applied = true;
            }
            if let Some(font) = tick_font {
                self.text_font(node, b"txPr", font)?;
            }
            if let Some(base) = if is_x {
                data.x_log_base
            } else {
                data.y_log_base
            } {
                let scaling = chart_child_node(&self.nodes, node, b"scaling")?;
                self.scalar(scaling, "logBase", &base.to_string())?;
            }
            if is_x {
                continue;
            }
            if let Some(crosses) = data.crosses_x_axis {
                if self.child(node, b"crossesAt")?.is_some() {
                    return Err(invalid_authoring_value(
                        "explicit crossing conflicts with an imported crossesAt",
                    ));
                }
                self.scalar(node, "crosses", crosses.as_str())?;
            }
            if let Some(format) = &data.number_format {
                let mut number = axis
                    .number_format
                    .clone()
                    .unwrap_or(NumberFormat::new(format.clone(), false)?);
                number.format_code.clone_from(format);
                number.source_linked = false;
                let mut writer = Writer::new(Vec::new());
                number.write_xml(&mut writer)?;
                self.set(node, b"numFmt", writer.into_inner())?;
            }
        }
        if title_font.is_some() && !title_font_applied {
            return Err(invalid_authoring_value(
                "axis title font requires a supplied or existing axis title",
            ));
        }
        Ok(())
    }

    fn axis_title(
        &mut self,
        axis: usize,
        title: Option<&str>,
        font: Option<&ChartFont>,
    ) -> Result<()> {
        let Some(node) = self.child(axis, b"title")? else {
            let title = title.ok_or_else(|| invalid_authoring_value("axis title is absent"))?;
            let mut writer = Writer::new(Vec::new());
            CT_Title::plain_text_with_font(title, font)?.write_xml(&mut writer)?;
            return self.insert(axis, b"title", writer.into_inner());
        };
        let tx = chart_child_node(&self.nodes, node, b"tx")?;
        let rich = self.child(tx, b"rich")?.ok_or_else(|| {
            invalid_authoring_value("formula-backed or opaque title has no editable rich text")
        })?;
        if self.strict {
            if let Some(title) = title {
                self.strict_title_text(rich, title)?;
            }
            if let Some(font) = font {
                self.strict_text_font(rich, font)?;
            }
            return Ok(());
        }
        let scope = self.text_scope(rich)?;
        let mut body = CT_TextBody::from_xml_as_with_namespaces(self.raw(rich), b"rich", &scope)?;
        if let Some(text) = title {
            let paragraph = body
                .paragraph_mut(0)
                .ok_or_else(|| invalid_authoring_value("axis title has no editable paragraph"))?;
            let [oxml_drawing::text::TextRun::Run(run)] = paragraph.runs.as_mut_slice() else {
                return Err(invalid_authoring_value(
                    "multiple title runs cannot be replaced without dropping imported markup",
                ));
            };
            run.set_text(text);
            if body.paragraph_count() != 1 {
                return Err(invalid_authoring_value(
                    "multiple title paragraphs cannot be replaced without dropping imported markup",
                ));
            }
        }
        if let Some(font) = font {
            apply_chart_text_font(&mut body, font)?;
        }
        let mut writer = Writer::new(Vec::new());
        body.write_xml_as(&mut writer, "c:rich")?;
        self.set(tx, b"rich", writer.into_inner())
    }

    fn text_font(&mut self, parent: usize, local: &[u8], font: &ChartFont) -> Result<()> {
        let body = if let Some(node) = self.child(parent, local)? {
            if self.strict {
                return self.strict_text_font(node, font);
            }
            let scope = self.text_scope(node)?;
            let mut body = CT_TextBody::from_xml_as_with_namespaces(self.raw(node), local, &scope)?;
            apply_chart_text_font(&mut body, font)?;
            body
        } else {
            chart_font_tx_pr_body(font)?
        };
        let mut writer = Writer::new(Vec::new());
        body.write_xml_as(&mut writer, "c:txPr")?;
        self.set(parent, local, writer.into_inner())
    }

    fn legend(&mut self, chart: usize, data: &ChartData) -> Result<()> {
        let font = requested_chart_font(data.legend_font.as_ref());
        if font.is_none() && data.legend_position.is_none() {
            return Ok(());
        }
        let Some(legend) = self.child(chart, b"legend")? else {
            let mut writer = Writer::new(Vec::new());
            authored_legend(data.legend_position.unwrap_or(LegendPosition::Right), font)?
                .write_xml(&mut writer)?;
            return self.insert(chart, b"legend", writer.into_inner());
        };
        if let Some(position) = data.legend_position {
            self.scalar(legend, "legendPos", position.as_str())?;
        }
        if let Some(font) = font {
            self.text_font(legend, b"txPr", font)?;
        }
        Ok(())
    }

    fn strict_text_children<'b>(
        &'b self,
        parent: usize,
        local: &'b [u8],
    ) -> impl Iterator<Item = usize> + 'b {
        self.direct_children[parent]
            .iter()
            .copied()
            .filter(move |&index| {
                self.nodes[index].strict_drawing && self.nodes[index].local == local
            })
    }

    fn strict_text_child(&self, parent: usize, local: &[u8]) -> Result<Option<usize>> {
        let mut children = self.strict_text_children(parent, local);
        let first = children.next();
        if children.next().is_some() {
            return Err(invalid_authoring_value("ambiguous Strict chart text child"));
        }
        Ok(first)
    }

    fn strict_text_body(&self, node: usize, local: &[u8]) -> Result<CT_TextBody> {
        self.verify_chart_dialect(node)?;
        let scope = self.text_scope(node)?;
        let text = CT_TextBody::from_xml_as_with_namespaces(self.raw(node), local, &scope)?;
        if text.paragraph_count() == 0
            || text.paragraph_count() != self.strict_text_children(node, b"p").count()
        {
            return Err(invalid_authoring_value(
                "Strict chart text has no unambiguous typed paragraphs",
            ));
        }
        Ok(text)
    }

    fn strict_text_font(&mut self, body: usize, font: &ChartFont) -> Result<()> {
        use oxml_drawing::text::TextRun;
        let text = self.strict_text_body(body, self.nodes[body].local.as_slice())?;
        let paragraphs = self.strict_text_children(body, b"p").collect::<Vec<_>>();
        for (node, paragraph) in paragraphs.into_iter().zip(text.paragraphs()) {
            if !paragraph
                .runs
                .iter()
                .all(|run| matches!(run, TextRun::Run(_)))
            {
                return Err(invalid_authoring_value(
                    "chart font editing requires ordinary text runs",
                ));
            }
            if let Some(properties) = self.strict_text_child(node, b"pPr")? {
                if let Some(default) = self.strict_text_child(properties, b"defRPr")? {
                    self.strict_font_properties(default, font)?;
                } else {
                    self.insert(
                        properties,
                        b"defRPr",
                        chart_font_def_rpr_xml(font).into_bytes(),
                    )?;
                }
            } else {
                let properties = format!("<a:pPr>{}</a:pPr>", chart_font_def_rpr_xml(font));
                self.insert(node, b"pPr", properties.into_bytes())?;
            }
            let runs = self.strict_text_children(node, b"r").collect::<Vec<_>>();
            for run in runs {
                if let Some(properties) = self.strict_text_child(run, b"rPr")? {
                    self.strict_font_properties(properties, font)?;
                }
            }
            if let Some(properties) = self.strict_text_child(node, b"endParaRPr")? {
                self.strict_font_properties(properties, font)?;
            }
        }
        Ok(())
    }

    fn strict_font_properties(&mut self, node: usize, font: &ChartFont) -> Result<()> {
        if let Some(size) = font.size_pt {
            self.set_existing_attribute(node, b"sz", &((size * 100.0).round() as i32).to_string())?;
        }
        if let Some(name) = &font.name {
            if let Some(latin) = self.strict_text_child(node, b"latin")? {
                self.set_existing_attribute(latin, b"typeface", name)?;
            } else {
                let name = quick_xml::escape::escape(name);
                self.insert(
                    node,
                    b"latin",
                    format!(r#"<a:latin typeface="{name}"/>"#).into_bytes(),
                )?;
            }
        }
        if let Some(color) = font.color {
            let color = color.to_string();
            if let Some(fill) = self.strict_text_child(node, b"solidFill")? {
                let rgb = self.strict_text_child(fill, b"srgbClr")?.ok_or_else(|| {
                    invalid_authoring_value("Strict chart text color has no editable sRGB value")
                })?;
                self.set_existing_attribute(rgb, b"val", &color)?;
            } else {
                for choice in [
                    b"noFill".as_slice(),
                    b"gradFill",
                    b"blipFill",
                    b"pattFill",
                    b"grpFill",
                ] {
                    if self.strict_text_child(node, choice)?.is_some() {
                        return Err(invalid_authoring_value(
                            "cannot replace imported non-solid Strict chart text fill while retaining its markup",
                        ));
                    }
                }
                self.insert(
                    node,
                    b"solidFill",
                    format!(r#"<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>"#)
                        .into_bytes(),
                )?;
            }
        }
        Ok(())
    }

    fn strict_title_text(&mut self, body: usize, title: &str) -> Result<()> {
        let text = self.strict_text_body(body, b"rich")?;
        let [paragraph] = text.paragraphs() else {
            return Err(invalid_authoring_value(
                "multiple Strict title paragraphs cannot be replaced while retaining imported markup",
            ));
        };
        if !matches!(
            paragraph.runs.as_slice(),
            [oxml_drawing::text::TextRun::Run(_)]
        ) {
            return Err(invalid_authoring_value(
                "multiple Strict title runs cannot be replaced while retaining imported markup",
            ));
        }
        let paragraph = self
            .strict_text_child(body, b"p")?
            .ok_or_else(|| invalid_authoring_value("missing Strict title paragraph"))?;
        let run = self
            .strict_text_child(paragraph, b"r")?
            .ok_or_else(|| invalid_authoring_value("missing Strict title run"))?;
        let text = self
            .strict_text_child(run, b"t")?
            .ok_or_else(|| invalid_authoring_value("missing Strict title text"))?;
        let node = &self.nodes[text];
        let raw = self.raw(text);
        let mut reader = Reader::from_reader(raw);
        if !matches!(
            reader.read_event().map_err(OxmlError::from)?,
            Event::Start(_)
        ) {
            return Err(invalid_authoring_value(
                "Strict title requires a complete text element",
            ));
        }
        let start = node.start + reader.buffer_position() as usize;
        loop {
            match reader.read_event().map_err(OxmlError::from)? {
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {}
                Event::End(_) => break,
                _ => {
                    return Err(invalid_authoring_value(
                        "cannot replace Strict title text containing opaque markup",
                    ));
                }
            }
        }
        self.changes.push(ChartAppearanceChange {
            start,
            end: node.close_start.expect("complete title text element"),
            rank: 0,
            bytes: quick_xml::escape::escape(title).into_owned().into_bytes(),
        });
        Ok(())
    }

    fn finish(mut self) -> Result<Vec<u8>> {
        for (parent, mut children) in std::mem::take(&mut self.empty_parents) {
            children.sort_by_key(|(rank, _)| *rank);
            let raw = self.raw(parent);
            let opening = raw.strip_suffix(b"/>").ok_or_else(|| {
                invalid_authoring_value("expected an empty chart appearance parent")
            })?;
            let mut reader = Reader::from_reader(raw);
            let Event::Empty(tag) = reader.read_event().map_err(OxmlError::from)? else {
                return Err(invalid_authoring_value(
                    "expected an empty chart appearance parent",
                ));
            };
            let node = &self.nodes[parent];
            let mut opening_changes = Vec::new();
            self.changes.retain_mut(|change| {
                if node.start < change.start && change.end <= node.start + opening.len() {
                    opening_changes.push((
                        change.start - node.start,
                        change.end - node.start,
                        std::mem::take(&mut change.bytes),
                    ));
                    false
                } else {
                    true
                }
            });
            opening_changes.sort_by_key(|(start, end, _)| (*start, *end));
            let mut bytes = opening.to_vec();
            for (start, end, value) in opening_changes.into_iter().rev() {
                bytes.splice(start..end, value);
            }
            bytes.push(b'>');
            for (_, child) in children {
                bytes.extend(child);
            }
            bytes.extend_from_slice(b"</");
            bytes.extend_from_slice(tag.name().as_ref());
            bytes.push(b'>');
            let node = &self.nodes[parent];
            self.changes.push(ChartAppearanceChange {
                start: node.start,
                end: node.end,
                rank: 0,
                bytes,
            });
        }
        self.changes
            .sort_by_key(|change| (change.start, change.end, change.rank));
        if self
            .changes
            .windows(2)
            .any(|pair| pair[0].end > pair[1].start)
        {
            return Err(invalid_authoring_value(
                "overlapping chart appearance edits",
            ));
        }
        let mut chart = Vec::with_capacity(self.xml.len());
        let mut cursor = 0;
        for change in self.changes {
            chart.extend_from_slice(&self.xml[cursor..change.start]);
            chart.extend(change.bytes);
            cursor = change.end;
        }
        chart.extend_from_slice(&self.xml[cursor..]);
        oxml_core::xml::validate_strict_xml_1_0(&chart).map_err(|error| {
            invalid_authoring_value(format!("invalid edited chart XML: {error:?}"))
        })?;
        Ok(chart)
    }
}

fn chart_appearance_value_span(source: &[u8], value: &[u8]) -> Result<std::ops::Range<usize>> {
    let offset = (value.as_ptr() as usize)
        .checked_sub(source.as_ptr() as usize)
        .filter(|offset| *offset <= source.len() && value.len() <= source.len() - offset)
        .ok_or_else(|| invalid_authoring_value("chart attribute has no source span"))?;
    Ok(offset..offset + value.len())
}

fn requested_chart_font(font: Option<&ChartFont>) -> Option<&ChartFont> {
    font.filter(|font| font.name.is_some() || font.size_pt.is_some() || font.color.is_some())
}

fn merge_chart_appearance_fill(existing: &mut Option<Fill>, selected: Fill) -> Result<()> {
    match existing {
        Some(Fill::Solid(current)) => {
            let Fill::Solid(selected) = selected else {
                return Err(invalid_authoring_value(
                    "explicit chart color must be solid",
                ));
            };
            if let Some(ColorChoice::Srgb { value, .. }) = selected.color {
                current.color = Some(ColorChoice::Srgb {
                    value,
                    transforms: current
                        .color
                        .as_ref()
                        .map_or_else(Vec::new, |color| color.transforms().to_vec()),
                    raw_children: current
                        .color
                        .as_ref()
                        .map_or_else(OrderedRawChildren::default, |color| {
                            color.raw_children().clone()
                        }),
                });
            }
        }
        Some(Fill::NoFill(fill)) if fill.raw_children().is_empty() => *existing = Some(selected),
        Some(_) => {
            return Err(invalid_authoring_value(
                "cannot replace imported non-solid chart fill while retaining its markup",
            ));
        }
        None => *existing = Some(selected),
    }
    Ok(())
}

fn apply_chart_text_font(body: &mut CT_TextBody, font: &ChartFont) -> Result<()> {
    use oxml_drawing::text::{CT_TextCharacterProperties, TextFont, TextRun};
    let apply = |props: &mut CT_TextCharacterProperties| -> Result<()> {
        if let Some(size) = font.size_pt {
            props.font_size = Some((size * 100.0).round() as i32);
        }
        if let Some(name) = &font.name {
            if let Some(existing) = &mut props.latin {
                existing.typeface.clone_from(name);
            } else {
                props.latin = Some(TextFont::new(name)?);
            }
        }
        if let Some(color) = font.color {
            let mut fill = SolidFill::default();
            fill.color = Some(ColorChoice::srgb(color));
            merge_chart_appearance_fill(&mut props.fill, Fill::Solid(fill))?;
        }
        Ok(())
    };
    for index in 0..body.paragraph_count() {
        let paragraph = body.paragraph_mut(index).expect("known paragraph index");
        apply(
            paragraph
                .properties_mut()
                .default_run_properties
                .get_or_insert_with(Default::default),
        )?;
        for run in &mut paragraph.runs {
            if let TextRun::Run(run) = run {
                if let Some(properties) = &mut run.properties {
                    apply(properties)?;
                }
            } else {
                return Err(invalid_authoring_value(
                    "chart font editing requires ordinary text runs",
                ));
            }
        }
        if let Some(properties) = &mut paragraph.end_properties {
            apply(properties)?;
        }
    }
    Ok(())
}

fn validate_chart_data(kind: ChartKind, data: &ChartData) -> Result<()> {
    if data.categories.is_empty() {
        return Err(invalid_authoring_value("at least one category is required"));
    }
    if data.series.is_empty() {
        return Err(invalid_authoring_value("at least one series is required"));
    }
    if matches!(kind, ChartKind::Pie | ChartKind::Doughnut) && data.series.len() != 1 {
        return Err(invalid_authoring_value(
            "pie and doughnut charts require exactly one series",
        ));
    }
    for entry in &data.series {
        let (name, values) = (&entry.name, &entry.values);
        if values.len() != data.categories.len() {
            return Err(invalid_authoring_value(format!(
                "series {name:?} has {} values for {} categories",
                values.len(),
                data.categories.len()
            )));
        }
        if values.iter().any(|value| !value.is_finite()) {
            return Err(invalid_authoring_value(format!(
                "series {name:?} contains a nonfinite value"
            )));
        }
        if let Some(style) = &entry.style {
            validate_series_style(style, name)?;
        }
        if let Some(trendline) = entry.trendline {
            validate_trendline(kind, trendline, name)?;
        }
    }
    if kind == ChartKind::Scatter {
        for category in &data.categories {
            if category
                .parse::<f64>()
                .ok()
                .is_none_or(|value| !value.is_finite())
            {
                return Err(invalid_authoring_value(format!(
                    "scatter category {category:?} is not a finite number"
                )));
            }
        }
    }
    if let Some(format) = &data.number_format {
        if format.is_empty() {
            return Err(invalid_authoring_value("number format must not be empty"));
        }
        NumericData::new("Sheet1!$A$2".to_owned(), format.clone(), vec![0.0])?;
    }
    if let Some(base) = data.x_log_base {
        if kind != ChartKind::Scatter {
            return Err(invalid_authoring_value(
                "x_log_base requires a Scatter chart with a numeric X value axis",
            ));
        }
        validate_log_base(base, "x_log_base")?;
    }
    if let Some(base) = data.y_log_base {
        validate_log_base(base, "y_log_base")?;
    }
    for (label, font) in [
        ("axis_title_font", data.axis_title_font.as_ref()),
        ("tick_label_font", data.tick_label_font.as_ref()),
        ("legend_font", data.legend_font.as_ref()),
    ] {
        if let Some(font) = font {
            validate_chart_font(font, label)?;
        }
    }
    Ok(())
}

fn validate_series_style(style: &SeriesStyle, series_name: &str) -> Result<()> {
    if let Some(width_pt) = style.line_width_pt
        && (!width_pt.is_finite() || !(0.05..=1584.0).contains(&width_pt))
    {
        return Err(invalid_authoring_value(format!(
            "series {series_name:?} line_width_pt must be finite and between 0.05 and 1584.0, got {width_pt}"
        )));
    }
    if let Some(marker) = &style.marker
        && let Some(size_pt) = marker.size_pt
        && !(2..=72).contains(&size_pt)
    {
        return Err(invalid_authoring_value(format!(
            "series {series_name:?} marker size_pt must be between 2 and 72, got {size_pt}"
        )));
    }
    Ok(())
}

fn validate_trendline(kind: ChartKind, trendline: Trendline, series_name: &str) -> Result<()> {
    if matches!(
        kind,
        ChartKind::Pie | ChartKind::Doughnut | ChartKind::Radar
    ) {
        return Err(invalid_authoring_value(format!(
            "series {series_name:?} trendlines are not supported on {kind:?} charts"
        )));
    }
    if let Trendline::Polynomial(order) = trendline
        && !(2..=6).contains(&order)
    {
        return Err(invalid_authoring_value(format!(
            "series {series_name:?} polynomial trendline order must be between 2 and 6, got {order}"
        )));
    }
    Ok(())
}

fn validate_log_base(base: f64, label: &str) -> Result<()> {
    if !base.is_finite() || !(2.0..=1000.0).contains(&base) {
        return Err(invalid_authoring_value(format!(
            "{label} must be finite and between 2.0 and 1000.0, got {base}"
        )));
    }
    Ok(())
}

fn validate_chart_font(font: &ChartFont, label: &str) -> Result<()> {
    if let Some(size_pt) = font.size_pt
        && (!size_pt.is_finite() || !(0.1..=4000.0).contains(&size_pt))
    {
        return Err(invalid_authoring_value(format!(
            "{label}.size_pt must be finite and between 0.1 and 4000.0, got {size_pt}"
        )));
    }
    if let Some(name) = &font.name {
        oxml_core::xml::reject_non_xml_characters(label, name).map_err(invalid_authoring_value)?;
    }
    Ok(())
}

fn chart_font_def_rpr_xml(font: &ChartFont) -> String {
    let mut attrs = String::new();
    if let Some(size_pt) = font.size_pt {
        let hundredths = (size_pt * 100.0).round() as i32;
        attrs.push_str(&format!(r#" sz="{hundredths}""#));
    }
    let mut children = String::new();
    if let Some(color) = font.color {
        children.push_str(&format!(
            r#"<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>"#
        ));
    }
    if let Some(name) = &font.name {
        let escaped = quick_xml::escape::escape(name);
        children.push_str(&format!(r#"<a:latin typeface="{escaped}"/>"#));
    }
    if children.is_empty() {
        format!("<a:defRPr{attrs}/>")
    } else {
        format!("<a:defRPr{attrs}>{children}</a:defRPr>")
    }
}

fn chart_font_tx_pr_body(font: &ChartFont) -> Result<CT_TextBody> {
    let def_rpr = chart_font_def_rpr_xml(font);
    let xml = format!(
        r#"<c:txPr xmlns:c="{C_NS}" xmlns:a="{A_NS}"><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{def_rpr}</a:pPr><a:endParaRPr/></a:p></c:txPr>"#
    );
    CT_TextBody::from_xml_as(xml.as_bytes(), b"txPr").map_err(ChartError::from)
}

fn authored_legend(position: LegendPosition, font: Option<&ChartFont>) -> Result<CT_Legend> {
    let tx_pr = match font {
        Some(font) => {
            let def_rpr = chart_font_def_rpr_xml(font);
            format!(
                r#"<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{def_rpr}</a:pPr><a:endParaRPr/></a:p></c:txPr>"#
            )
        }
        None => String::new(),
    };
    let xml = format!(
        r#"<c:legend xmlns:c="{C_NS}" xmlns:a="{A_NS}"><c:legendPos val="{}"/><c:layout/><c:overlay val="0"/>{tx_pr}</c:legend>"#,
        position.as_str()
    );
    CT_Legend::from_xml_with_namespaces(xml.as_bytes(), &chart_namespace_defaults())
}

fn invalid_authoring_value(error: impl fmt::Display) -> ChartError {
    ChartError::InvalidValue {
        element: "chart authoring".to_owned(),
        value: error.to_string(),
    }
}

fn category_value_axes(category: AxisId, value: AxisId, data: &ChartData) -> Result<Vec<Axis>> {
    authored_axes(
        [
            Axis::new(AxisKind::Category, category, AxisPosition::Bottom, value),
            Axis::new(AxisKind::Value, value, AxisPosition::Left, category),
        ],
        data,
    )
}

fn authored_axes(mut axes: [Axis; 2], data: &ChartData) -> Result<Vec<Axis>> {
    let tick_tx_pr = data
        .tick_label_font
        .as_ref()
        .map(chart_font_tx_pr_body)
        .transpose()?;
    for axis in &mut axes {
        axis.set_deleted(false);
        if let Some(tx_pr) = &tick_tx_pr {
            axis.tx_pr = Some(tx_pr.clone());
        }
    }
    axes[0].title = data
        .category_axis_title
        .as_deref()
        .map(|text| CT_Title::plain_text_with_font(text, data.axis_title_font.as_ref()))
        .transpose()?;
    axes[1].title = data
        .value_axis_title
        .as_deref()
        .map(|text| CT_Title::plain_text_with_font(text, data.axis_title_font.as_ref()))
        .transpose()?;
    if axes[0].kind == AxisKind::Value {
        axes[0].scaling.log_base = data.x_log_base;
    }
    axes[1].scaling.log_base = data.y_log_base;
    axes[1].crosses = data.crosses_x_axis;
    axes[1].number_format = data
        .number_format
        .as_ref()
        .map(|format| NumberFormat::new(format.clone(), false))
        .transpose()?;
    Ok(axes.into())
}

fn apply_palette(kind: ChartKind, data: &ChartData, series: &mut [Series]) {
    for (index, item) in series.iter_mut().enumerate() {
        let style = data.series.get(index).and_then(|s| s.style.as_ref());
        let fallback_color =
            (!data.palette.is_empty()).then(|| data.palette[index % data.palette.len()]);
        if let Some(sp_pr) = series_shape_with_style(kind, fallback_color, style) {
            item.sp_pr = Some(sp_pr);
        }
    }
    if !data.palette.is_empty()
        && matches!(kind, ChartKind::Bar | ChartKind::Pie | ChartKind::Doughnut)
        && series.len() == 1
        && data
            .series
            .first()
            .and_then(|s| s.style.as_ref())
            .and_then(|st| st.color)
            .is_none()
    {
        series[0].authored_data_points = data
            .categories
            .iter()
            .enumerate()
            .map(|(index, _)| DataPoint {
                index: index as u32,
                sp_pr: series_shape(kind, data.palette[index % data.palette.len()]),
            })
            .collect();
    }
}

fn series_shape_with_style(
    kind: ChartKind,
    palette_color: Option<RgbColor>,
    style: Option<&SeriesStyle>,
) -> Option<CT_ShapeProperties> {
    let color = style.and_then(|s| s.color).or(palette_color);
    let line_width_pt = style.and_then(|s| s.line_width_pt);
    let line_dash = style.and_then(|s| s.line_dash);
    if color.is_none() && line_width_pt.is_none() && line_dash.is_none() {
        return None;
    }
    let mut properties = CT_ShapeProperties::default();
    let is_line_family = matches!(
        kind,
        ChartKind::Line | ChartKind::Scatter | ChartKind::Radar
    );
    if is_line_family || line_width_pt.is_some() || line_dash.is_some() {
        let mut line = CT_LineProperties::default();
        if let Some(c) = color {
            let mut solid = SolidFill::default();
            solid.color = Some(ColorChoice::srgb(c));
            if is_line_family {
                line.fill = Some(Fill::Solid(solid));
            } else {
                properties.fill = Some(Fill::Solid(solid));
            }
        }
        if let Some(width_pt) = line_width_pt {
            line.width = Some((width_pt * 12_700.0).round() as u32);
        }
        if let Some(dash) = line_dash {
            line.dash = Some(DrawingLineDash::Preset(PresetDash::new(dash.to_drawing())));
        }
        if is_line_family || line_width_pt.is_some() || line_dash.is_some() {
            properties.line = Some(line);
        }
    } else if let Some(c) = color {
        return Some(series_shape(kind, c));
    }
    Some(properties)
}

fn series_shape(kind: ChartKind, color: RgbColor) -> CT_ShapeProperties {
    let mut solid = SolidFill::default();
    solid.color = Some(ColorChoice::srgb(color));
    let fill = Fill::Solid(solid);
    let mut properties = CT_ShapeProperties::default();
    if matches!(
        kind,
        ChartKind::Line | ChartKind::Scatter | ChartKind::Radar
    ) {
        let mut line = CT_LineProperties::default();
        line.fill = Some(fill);
        properties.line = Some(line);
    } else {
        properties.fill = Some(fill);
    }
    properties
}

fn spreadsheet_column_name(mut index: usize) -> String {
    let mut name = Vec::new();
    index += 1;
    while index != 0 {
        let remainder = (index - 1) % 26;
        name.push((b'A' + remainder as u8) as char);
        index = (index - 1) / 26;
    }
    name.iter().rev().collect()
}

/// Backend-neutral plot geometry and the plot rectangle reserved inside a chart.
#[derive(Clone, Debug)]
pub struct ChartGeometry {
    pub plot_bounds: Rect,
    pub elements: Vec<PositionedElement>,
}

#[derive(Clone, Debug)]
struct AxisScale {
    domain: Domain,
    ticks: Vec<f64>,
}

struct WordColumnLayout {
    plot: Rect,
    scale: AxisScale,
    labels: Vec<GlyphRun>,
}

#[derive(Clone, Copy)]
enum AxisAnnotationMode<'a> {
    Shared,
    Word,
    WordColumn(&'a AxisScale),
}

#[derive(Clone, Copy, Debug)]
struct AxisMapping {
    domain: Domain,
    orientation: Orientation,
    log_base: Option<f64>,
}

#[derive(Clone, Copy, Debug, Default)]
struct GeometryOptions {
    category_orientation: Orientation,
    value: Option<AxisMapping>,
    scatter_x: Option<AxisMapping>,
    scatter_y: Option<AxisMapping>,
}

#[derive(Default)]
struct ChartAnnotations {
    gridlines: Vec<PositionedElement>,
    axis_lines: Vec<PositionedElement>,
    ticks: Vec<PositionedElement>,
    labels: Vec<PositionedElement>,
}

/// Converts one supported typed chart into a labelled backend-neutral group.
pub fn render_chart(
    chart: &CT_Chart,
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    fonts: &mut FontManager,
) -> Result<GroupElement> {
    render_chart_with_axis_ticks(chart, bounds, theme, color_map, fonts, None)
}

/// Renders a Word chart, including explicit linear value-axis intervals.
pub fn render_word_chart(
    chart: &CT_ChartSpace,
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    fonts: &mut FontManager,
) -> Result<GroupElement> {
    render_chart_with_axis_ticks(&chart.chart, bounds, theme, color_map, fonts, Some(chart))
}

fn render_chart_with_axis_ticks(
    chart: &CT_Chart,
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    fonts: &mut FontManager,
    word_chart_space: Option<&CT_ChartSpace>,
) -> Result<GroupElement> {
    if chart.plot_area.plots.is_none()
        && let Some(combo) = parse_combo_bar_line(&chart.plot_area)?
    {
        return render_combo_bar_line_chart(chart, &combo, bounds, theme, color_map, fonts);
    }
    let plots = chart.plot_area.plots()?;
    let plot = plots
        .first()
        .ok_or_else(|| ChartError::MissingElement("c:plot".to_owned()))?;
    plot.validate()?;
    let axes = chart.plot_area.axes()?;
    let word_column = if word_chart_space.is_some_and(word_column_chart_space_admits) {
        word_explicit_column_layout(chart, plot, &axes, bounds, theme, fonts)?
    } else {
        None
    };
    let draw_word_frame =
        word_column.is_some() && word_chart_space.is_some_and(|space| space.sp_pr.is_none());
    let legend_layout = layout_legend(chart, plot, bounds, fonts)?;
    let plot_bounds = word_column
        .as_ref()
        .map_or(legend_layout.plot, |placed| placed.plot);
    let series_colours = resolve_series_colours(plot, theme, color_map)?;
    let options = geometry_options(plot, &axes, chart.disp_blanks_as)?;
    let plot_children = render_plot_geometry(
        plot,
        plot_bounds,
        chart.disp_blanks_as,
        options,
        &series_colours,
    )?;
    if plot_children.is_empty() && !plot_can_render_without_marks(plot) {
        return Err(ChartError::InvalidValue {
            element: "c:plotArea".to_owned(),
            value: "plot has no renderable cached data".to_owned(),
        });
    }

    let mut chart_annotations = render_axes_and_labels(
        plot,
        &axes,
        plot_bounds,
        chart.disp_blanks_as,
        fonts,
        match (&word_column, word_chart_space.is_some()) {
            (Some(placed), _) => AxisAnnotationMode::WordColumn(&placed.scale),
            (None, true) => AxisAnnotationMode::Word,
            (None, false) => AxisAnnotationMode::Shared,
        },
    )?;
    if let Some(placed) = word_column {
        chart_annotations
            .labels
            .extend(placed.labels.into_iter().map(PositionedElement::Text));
    }
    let mut annotations = Vec::new();
    render_data_labels(
        plot,
        plot_bounds,
        chart.disp_blanks_as,
        options,
        fonts,
        &mut chart_annotations.labels,
    )?;
    render_legend(
        legend_layout,
        &series_colours,
        &mut annotations,
        &mut chart_annotations.labels,
    );

    validate_geometry_coordinates(&chart_annotations.gridlines)?;
    validate_geometry_coordinates(&plot_children)?;
    validate_geometry_coordinates(&chart_annotations.axis_lines)?;
    validate_geometry_coordinates(&chart_annotations.ticks)?;
    validate_geometry_coordinates(&annotations)?;
    let mut children = Vec::new();
    if draw_word_frame {
        children.push(PositionedElement::FilledRect {
            rect: bounds,
            color: Color::WHITE,
        });
    }
    children.extend(chart_annotations.gridlines);
    children.push(PositionedElement::Group(GroupElement {
        transform: Transform::IDENTITY,
        clip: Some(Path::rect(plot_bounds)),
        opacity: 1.0,
        effects: Vec::new(),
        children: plot_children,
    }));
    children.extend(chart_annotations.axis_lines);
    children.extend(chart_annotations.ticks);
    children.extend(annotations);
    children.extend(chart_annotations.labels);
    if draw_word_frame {
        let mut stroke = Stroke::new(Paint::Solid(Color::from_hex("898989")), 1.0);
        stroke.join = oxml_layout::LineJoin::Round;
        children.push(PositionedElement::Path(PathElement {
            path: Path::rect(bounds),
            fill: None,
            stroke: Some(stroke),
        }));
    }
    Ok(GroupElement {
        transform: Transform::IDENTITY,
        clip: None,
        opacity: 1.0,
        effects: Vec::new(),
        children,
    })
}

struct ComboBarLine {
    plots: Vec<Plot>,
    axes: Vec<Axis>,
}

fn parse_combo_bar_line(plot_area: &CT_PlotArea) -> Result<Option<ComboBarLine>> {
    if plot_area.plots.is_some() {
        return Ok(None);
    }
    let mut plot_locals = Vec::new();
    for raw in plot_area.raw_children.at(0) {
        if let Some(local) = chart_root_local(raw, &plot_area.namespace_bindings)?
            && is_plot_container(&local)
        {
            plot_locals.push(local);
        }
    }
    if plot_locals.len() < 2
        || !plot_locals
            .iter()
            .all(|local| matches!(local.as_slice(), b"barChart" | b"lineChart"))
        || !plot_locals
            .iter()
            .any(|local| local.as_slice() == b"barChart")
        || !plot_locals
            .iter()
            .any(|local| local.as_slice() == b"lineChart")
    {
        return Ok(None);
    }

    let mut axes = Vec::new();
    for raw in plot_area.raw_children.at(0) {
        if chart_root_local(raw, &plot_area.namespace_bindings)?
            .as_deref()
            .and_then(AxisKind::parse)
            .is_some()
        {
            axes.push(Axis::from_xml_with_namespaces(
                raw,
                &plot_area.namespace_bindings,
            )?);
        }
    }
    validate_combo_axes(&axes)?;
    let declared_axis_ids: BTreeSet<i64> = axes.iter().map(|axis| axis.id.value()).collect();

    let mut plots = Vec::new();
    for raw in plot_area.raw_children.at(0) {
        if let Some(local) = chart_root_local(raw, &plot_area.namespace_bindings)?
            && matches!(local.as_slice(), b"barChart" | b"lineChart")
        {
            let (plot, _) =
                parse_plot(raw, &plot_area.namespace_bindings, Some(&declared_axis_ids))?;
            plot.validate()?;
            let Some(axis_ids) = plot.axis_ids() else {
                return Err(ChartError::MissingElement("c:axId".to_owned()));
            };
            let mut has_value = false;
            let mut has_non_value = false;
            for id in axis_ids {
                let axis = axes.iter().find(|axis| axis.id == id).ok_or_else(|| {
                    ChartError::InvalidValue {
                        element: "c:axId".to_owned(),
                        value: format!("plot references missing axis {}", id.value()),
                    }
                })?;
                if axis.kind == AxisKind::Value {
                    has_value = true;
                } else {
                    has_non_value = true;
                }
            }
            if !has_value || !has_non_value {
                return Err(ChartError::InvalidValue {
                    element: "c:plotArea".to_owned(),
                    value: "combo bar/line plot requires one category axis and one value axis"
                        .to_owned(),
                });
            }
            plots.push(plot);
        }
    }

    Ok(Some(ComboBarLine { plots, axes }))
}

fn validate_combo_axes(axes: &[Axis]) -> Result<()> {
    for (index, axis) in axes.iter().enumerate() {
        if axes[..index].iter().any(|other| other.id == axis.id) {
            return Err(ChartError::DuplicateElement(format!(
                "c:axId {}",
                axis.id.value()
            )));
        }
    }
    for axis in axes {
        if axis.id == axis.cross_axis {
            return Err(ChartError::InvalidValue {
                element: "c:crossAx".to_owned(),
                value: format!("axis {} crosses itself", axis.id.value()),
            });
        }
        if !axes.iter().any(|candidate| candidate.id == axis.cross_axis) {
            return Err(ChartError::InvalidValue {
                element: "c:crossAx".to_owned(),
                value: format!(
                    "axis {} references missing axis {}",
                    axis.id.value(),
                    axis.cross_axis.value()
                ),
            });
        }
    }
    Ok(())
}

fn combo_value_axis_scales(
    combo: &ComboBarLine,
    blanks: DispBlanksAs,
) -> Result<BTreeMap<i64, (AxisScale, AxisMapping)>> {
    let mut scales = BTreeMap::new();
    for axis in &combo.axes {
        if axis.kind != AxisKind::Value {
            continue;
        }
        let mut combined: Option<Domain> = None;
        for plot in &combo.plots {
            if !plot.axis_ids().is_some_and(|ids| ids.contains(&axis.id)) {
                continue;
            }
            let domain = if axis.scaling.log_base.is_some() {
                positive_plot_value_domain(plot, blanks)?
            } else {
                plot_value_domain(plot, blanks)?
            };
            if let Some(domain) = domain {
                combined = Some(match combined {
                    Some(existing) => Domain {
                        min: existing.min.min(domain.min),
                        max: existing.max.max(domain.max),
                    },
                    None => domain,
                });
            }
        }
        if let Some(extent) = combined {
            let scale = axis_scale_for_axis(axis, extent)?;
            let mapping = AxisMapping {
                domain: scale.domain,
                orientation: axis.scaling.orientation,
                log_base: axis.scaling.log_base,
            };
            scales.insert(axis.id.value(), (scale, mapping));
        }
    }
    Ok(scales)
}

fn combo_plot_options(
    plot: &Plot,
    axes: &[Axis],
    value_scales: &BTreeMap<i64, (AxisScale, AxisMapping)>,
) -> GeometryOptions {
    let mut options = GeometryOptions::default();
    if let Some(axis_ids) = plot.axis_ids() {
        for id in axis_ids {
            if let Some(axis) = axes.iter().find(|axis| axis.id == id) {
                if axis.kind == AxisKind::Value {
                    options.value = value_scales
                        .get(&axis.id.value())
                        .map(|(_, mapping)| *mapping);
                } else {
                    options.category_orientation = axis.scaling.orientation;
                }
            }
        }
    }
    options
}

fn render_combo_bar_line_chart(
    chart: &CT_Chart,
    combo: &ComboBarLine,
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    fonts: &mut FontManager,
) -> Result<GroupElement> {
    let all_series: Vec<&Series> = combo
        .plots
        .iter()
        .flat_map(|plot| plot_series(plot).iter())
        .collect();
    let has_right_axis_labels = combo.axes.iter().any(|axis| {
        !axis.deleted
            && axis.position == AxisPosition::Right
            && axis.tick_label_position != TickLabelPosition::None
    });
    let mut legend_layout = layout_legend_for_series(chart, &all_series, bounds, fonts)?;
    if has_right_axis_labels && legend_layout.plot.width > 40.0 {
        legend_layout.plot.width -= 28.0;
    }
    let plot_bounds = legend_layout.plot;
    let all_colours = resolve_series_colours_for_slice(&all_series, theme, color_map)?;
    let value_scales = combo_value_axis_scales(combo, chart.disp_blanks_as)?;

    let mut plot_colour_ranges = Vec::with_capacity(combo.plots.len());
    let mut colour_offset = 0usize;
    for plot in &combo.plots {
        let len = plot_series(plot).len();
        plot_colour_ranges.push(colour_offset..colour_offset + len);
        colour_offset += len;
    }

    let plot_options: Vec<GeometryOptions> = combo
        .plots
        .iter()
        .map(|plot| combo_plot_options(plot, &combo.axes, &value_scales))
        .collect();

    // Draw bar plots first, then line plots on top.
    let mut plot_children = Vec::new();
    for pass_is_line in [false, true] {
        for (index, plot) in combo.plots.iter().enumerate() {
            if matches!(plot, Plot::Line { .. }) != pass_is_line {
                continue;
            }
            let colours = &all_colours[plot_colour_ranges[index].clone()];
            let mut elements = render_plot_geometry(
                plot,
                plot_bounds,
                chart.disp_blanks_as,
                plot_options[index],
                colours,
            )?;
            plot_children.append(&mut elements);
        }
    }
    if plot_children.is_empty() {
        return Err(ChartError::InvalidValue {
            element: "c:plotArea".to_owned(),
            value: "plot has no renderable cached data".to_owned(),
        });
    }

    let mut chart_annotations =
        render_combo_axes_and_labels(combo, &value_scales, plot_bounds, fonts)?;
    let mut annotations = Vec::new();
    for (index, plot) in combo.plots.iter().enumerate() {
        render_data_labels(
            plot,
            plot_bounds,
            chart.disp_blanks_as,
            plot_options[index],
            fonts,
            &mut chart_annotations.labels,
        )?;
    }
    render_legend(
        legend_layout,
        &all_colours,
        &mut annotations,
        &mut chart_annotations.labels,
    );

    validate_geometry_coordinates(&chart_annotations.gridlines)?;
    validate_geometry_coordinates(&plot_children)?;
    validate_geometry_coordinates(&chart_annotations.axis_lines)?;
    validate_geometry_coordinates(&chart_annotations.ticks)?;
    validate_geometry_coordinates(&annotations)?;
    let mut children = chart_annotations.gridlines;
    children.push(PositionedElement::Group(GroupElement {
        transform: Transform::IDENTITY,
        clip: Some(Path::rect(plot_bounds)),
        opacity: 1.0,
        effects: Vec::new(),
        children: plot_children,
    }));
    children.extend(chart_annotations.axis_lines);
    children.extend(chart_annotations.ticks);
    children.extend(annotations);
    children.extend(chart_annotations.labels);
    Ok(GroupElement {
        transform: Transform::IDENTITY,
        clip: None,
        opacity: 1.0,
        effects: Vec::new(),
        children,
    })
}

fn render_combo_axes_and_labels(
    combo: &ComboBarLine,
    value_scales: &BTreeMap<i64, (AxisScale, AxisMapping)>,
    bounds: Rect,
    fonts: &mut FontManager,
) -> Result<ChartAnnotations> {
    let mut annotations = ChartAnnotations::default();
    for axis in &combo.axes {
        if axis.deleted {
            continue;
        }
        axis_line(&mut annotations.axis_lines, bounds, axis.position);
        if axis.kind == AxisKind::Value {
            let Some((scale, _)) = value_scales.get(&axis.id.value()) else {
                continue;
            };
            for tick in &scale.ticks {
                let coordinate = axis_tick_coordinate_scaled(
                    *tick,
                    scale.domain,
                    bounds,
                    axis.position,
                    axis.scaling.orientation,
                    axis.scaling.log_base,
                )?;
                if axis.major_gridlines.is_some() {
                    major_gridline(
                        &mut annotations.gridlines,
                        bounds,
                        axis.position,
                        coordinate,
                    );
                }
                axis_tick(
                    &mut annotations.ticks,
                    bounds,
                    axis.position,
                    coordinate,
                    axis.major_tick_mark,
                );
                if axis.tick_label_position != TickLabelPosition::None {
                    let text = format_axis_value(axis.number_format.as_ref(), *tick)?;
                    let origin = tick_label_origin(
                        bounds,
                        axis.position,
                        axis.tick_label_position,
                        coordinate,
                    );
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            &text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        } else {
            let bound_plots: Vec<&Plot> = combo
                .plots
                .iter()
                .filter(|plot| plot.axis_ids().is_some_and(|ids| ids.contains(&axis.id)))
                .collect();
            let mut count = 1usize;
            for plot in &bound_plots {
                let series = plot_series(plot);
                if !series.is_empty() {
                    count = count.max(series_category_count(series)?);
                }
            }
            if count > MAX_CATEGORY_ANNOTATIONS {
                return Err(ChartError::InvalidValue {
                    element: "c:catAx annotations".to_owned(),
                    value: format!(
                        "logical category count {count} exceeds {MAX_CATEGORY_ANNOTATIONS}"
                    ),
                });
            }
            let first_series = bound_plots
                .iter()
                .flat_map(|plot| plot_series(plot).iter())
                .find(|series| series.categories.is_some())
                .or_else(|| {
                    bound_plots
                        .first()
                        .and_then(|plot| plot_series(plot).first())
                });
            let category_labels: BTreeMap<_, _> =
                if axis.tick_label_position != TickLabelPosition::None {
                    first_series
                        .map(|series| series_categories(series, axis.number_format.as_ref()))
                        .transpose()?
                        .unwrap_or_default()
                        .into_iter()
                        .collect()
                } else {
                    BTreeMap::new()
                };
            for logical_index in 0..count {
                let index = oriented_category_index(logical_index, count, axis.scaling.orientation);
                let fraction = (index as f64 + 0.5) / count as f64;
                let coordinate =
                    if matches!(axis.position, AxisPosition::Bottom | AxisPosition::Top) {
                        bounds.x + fraction * bounds.width
                    } else {
                        bounds.y + fraction * bounds.height
                    };
                if axis.major_gridlines.is_some() {
                    major_gridline(
                        &mut annotations.gridlines,
                        bounds,
                        axis.position,
                        coordinate,
                    );
                }
                axis_tick(
                    &mut annotations.ticks,
                    bounds,
                    axis.position,
                    coordinate,
                    axis.major_tick_mark,
                );
                if axis.tick_label_position != TickLabelPosition::None
                    && let Some(text) = category_labels.get(&logical_index)
                {
                    let origin = tick_label_origin(
                        bounds,
                        axis.position,
                        axis.tick_label_position,
                        coordinate,
                    );
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        }
    }
    Ok(annotations)
}

/// Shapes the stable label used inside a visible unsupported-chart fallback.
pub fn render_chart_placeholder(bounds: Rect, fonts: &mut FontManager) -> Result<GroupElement> {
    if !bounds.width.is_finite()
        || !bounds.height.is_finite()
        || bounds.width <= 0.0
        || bounds.height <= 0.0
    {
        return Err(ChartError::InvalidValue {
            element: "chart fallback bounds".to_owned(),
            value: "width and height must be finite and positive".to_owned(),
        });
    }
    let label = shape_label(
        fonts,
        "Unsupported chart",
        Point {
            x: 4.0,
            y: (bounds.height / 2.0).max(9.0),
        },
    )?;
    Ok(GroupElement {
        transform: Transform::IDENTITY,
        clip: Some(Path::rect(Rect {
            x: 0.0,
            y: 0.0,
            width: bounds.width,
            height: bounds.height,
        })),
        opacity: 1.0,
        effects: Vec::new(),
        children: vec![PositionedElement::Text(label)],
    })
}

/// Converts one supported typed chart into chart-local backend-neutral paths.
pub fn render_geometry(
    chart: &CT_Chart,
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
) -> Result<ChartGeometry> {
    let plot_bounds = geometry_plot_bounds(bounds)?;
    if chart.plot_area.plots.is_none()
        && let Some(combo) = parse_combo_bar_line(&chart.plot_area)?
    {
        let all_series: Vec<&Series> = combo
            .plots
            .iter()
            .flat_map(|plot| plot_series(plot).iter())
            .collect();
        let all_colours = resolve_series_colours_for_slice(&all_series, theme, color_map)?;
        let value_scales = combo_value_axis_scales(&combo, chart.disp_blanks_as)?;
        let mut colour_ranges = Vec::with_capacity(combo.plots.len());
        let mut offset = 0usize;
        for plot in &combo.plots {
            let len = plot_series(plot).len();
            colour_ranges.push(offset..offset + len);
            offset += len;
        }
        let mut children = Vec::new();
        for pass_is_line in [false, true] {
            for (index, plot) in combo.plots.iter().enumerate() {
                if matches!(plot, Plot::Line { .. }) != pass_is_line {
                    continue;
                }
                let options = combo_plot_options(plot, &combo.axes, &value_scales);
                let mut elements = render_plot_geometry(
                    plot,
                    plot_bounds,
                    chart.disp_blanks_as,
                    options,
                    &all_colours[colour_ranges[index].clone()],
                )?;
                children.append(&mut elements);
            }
        }
        if children.is_empty() {
            return Err(ChartError::InvalidValue {
                element: "c:plotArea".to_owned(),
                value: "plot has no renderable cached data".to_owned(),
            });
        }
        validate_geometry_coordinates(&children)?;
        return Ok(ChartGeometry {
            plot_bounds,
            elements: vec![PositionedElement::Group(GroupElement {
                transform: Transform::IDENTITY,
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children,
            })],
        });
    }
    let plots = chart.plot_area.plots()?;
    let plot = plots
        .first()
        .ok_or_else(|| ChartError::MissingElement("c:plot".to_owned()))?;
    plot.validate()?;
    let series_colours = resolve_series_colours(plot, theme, color_map)?;
    let children = render_plot_geometry(
        plot,
        plot_bounds,
        chart.disp_blanks_as,
        geometry_options(plot, &[], chart.disp_blanks_as)?,
        &series_colours,
    )?;
    if children.is_empty() && !plot_can_render_without_marks(plot) {
        return Err(ChartError::InvalidValue {
            element: "c:plotArea".to_owned(),
            value: "plot has no renderable cached data".to_owned(),
        });
    }
    validate_geometry_coordinates(&children)?;
    Ok(ChartGeometry {
        plot_bounds,
        elements: vec![PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children,
        })],
    })
}

fn plot_can_render_without_marks(plot: &Plot) -> bool {
    matches!(
        plot,
        Plot::Radar { series, .. }
            if series
                .iter()
                .any(|series| !series.values.values.is_empty())
    )
}

fn geometry_plot_bounds(bounds: Rect) -> Result<Rect> {
    if ![bounds.x, bounds.y, bounds.width, bounds.height]
        .into_iter()
        .all(f64::is_finite)
        || bounds.width <= 0.0
        || bounds.height <= 0.0
        || !(bounds.x + bounds.width).is_finite()
        || !(bounds.y + bounds.height).is_finite()
    {
        return Err(ChartError::InvalidValue {
            element: "chart geometry bounds".to_owned(),
            value: format!(
                "x={}, y={}, width={}, height={}",
                bounds.x, bounds.y, bounds.width, bounds.height
            ),
        });
    }
    let plot_bounds = Rect {
        x: bounds.x + PLOT_MARGIN_LEFT,
        y: bounds.y + PLOT_MARGIN_TOP,
        width: bounds.width - PLOT_MARGIN_LEFT - PLOT_MARGIN_RIGHT,
        height: bounds.height - PLOT_MARGIN_TOP - PLOT_MARGIN_BOTTOM,
    };
    if ![
        plot_bounds.x,
        plot_bounds.y,
        plot_bounds.width,
        plot_bounds.height,
        plot_bounds.x + plot_bounds.width,
        plot_bounds.y + plot_bounds.height,
    ]
    .into_iter()
    .all(f64::is_finite)
        || plot_bounds.width <= 0.0
        || plot_bounds.height <= 0.0
    {
        return Err(ChartError::InvalidValue {
            element: "chart geometry bounds".to_owned(),
            value: "chart is too small for the fixed plot margins".to_owned(),
        });
    }
    Ok(plot_bounds)
}

fn geometry_options(plot: &Plot, axes: &[Axis], blanks: DispBlanksAs) -> Result<GeometryOptions> {
    let mut options = GeometryOptions::default();
    if let Some(category_axis) = axes.iter().find(|axis| axis.kind != AxisKind::Value) {
        options.category_orientation = category_axis.scaling.orientation;
    }

    if let Plot::Scatter { axis_ids, .. } = plot {
        let (x_domain, y_domain) = scatter_domains(plot, blanks)?;
        if let Some(axis) = axes.iter().find(|axis| axis.id == axis_ids[0]) {
            options.scatter_x = Some(axis_mapping(axis, x_domain)?);
        }
        if let Some(axis) = axes.iter().find(|axis| axis.id == axis_ids[1]) {
            options.scatter_y = Some(axis_mapping(axis, y_domain)?);
        }
    } else if let Some(domain) = plot_value_domain(plot, blanks)? {
        options.value = Some(
            axes.iter()
                .find(|axis| axis.kind == AxisKind::Value)
                .map(|axis| {
                    let extent = if axis.scaling.log_base.is_some() {
                        positive_plot_value_domain(plot, blanks)?.unwrap_or(domain)
                    } else {
                        domain
                    };
                    axis_mapping(axis, extent)
                })
                .transpose()?
                .unwrap_or(AxisMapping {
                    domain,
                    orientation: Orientation::MinMax,
                    log_base: None,
                }),
        );
    }
    Ok(options)
}

fn positive_plot_value_domain(plot: &Plot, blanks: DispBlanksAs) -> Result<Option<Domain>> {
    let values: Vec<f64> = match plot {
        Plot::Bar { series, .. }
        | Plot::Line { series, .. }
        | Plot::Area { series, .. }
        | Plot::Radar { series, .. } => {
            let logical = logical_series_values(series)?;
            let mut vals = Vec::new();
            for (_, points) in &logical {
                for &(_, v) in points {
                    vals.push(v);
                }
            }
            if blanks == DispBlanksAs::Zero && vals.is_empty() {
                vals.push(0.0);
            }
            vals
        }
        _ => return Ok(None),
    };
    if values.is_empty() {
        return Ok(None);
    }
    let mut min = f64::INFINITY;
    let mut max = f64::NEG_INFINITY;
    for value in values {
        if !value.is_finite() || value <= 0.0 {
            return Err(ChartError::InvalidValue {
                element: "c:scaling/c:logBase".to_owned(),
                value: format!("logarithmic axis requires strictly positive values, got {value}"),
            });
        }
        min = min.min(value);
        max = max.max(value);
    }
    Ok(Some(Domain { min, max }))
}

fn log_axis_scale(
    extent: Domain,
    base: f64,
    minimum: Option<f64>,
    maximum: Option<f64>,
) -> Result<AxisScale> {
    if !base.is_finite() || !(2.0..=1000.0).contains(&base) {
        return Err(ChartError::InvalidValue {
            element: "c:scaling/c:logBase".to_owned(),
            value: format!("logarithmic base {base} must be in 2.0..=1000.0"),
        });
    }
    let min_val = minimum.unwrap_or(extent.min);
    let max_val = maximum.unwrap_or(extent.max);
    if !min_val.is_finite() || !max_val.is_finite() || min_val <= 0.0 || max_val <= 0.0 {
        return Err(ChartError::InvalidValue {
            element: "c:scaling/c:logBase".to_owned(),
            value: "logarithmic axis requires strictly positive domain bounds".to_owned(),
        });
    }
    let low_val = min_val.min(max_val);
    let high_val = min_val.max(max_val);
    let min_exp = low_val.log(base).floor();
    let mut max_exp = high_val.log(base).ceil();
    if max_exp <= min_exp {
        max_exp = min_exp + 1.0;
    }
    let domain_min = minimum.unwrap_or_else(|| base.powf(min_exp));
    let domain_max = maximum.unwrap_or_else(|| base.powf(max_exp));
    if domain_max <= domain_min || !domain_min.is_finite() || !domain_max.is_finite() {
        return Err(ChartError::InvalidValue {
            element: "c:scaling/c:logBase".to_owned(),
            value: format!("invalid logarithmic domain {domain_min}..{domain_max}"),
        });
    }
    let span = (max_exp - min_exp).max(1.0);
    let step = (span / 10.0).ceil().max(1.0) as i64;
    let start_k = min_exp as i64;
    let end_k = max_exp as i64;
    let mut ticks = Vec::new();
    let mut k = start_k;
    while k <= end_k {
        let tick = base.powf(k as f64);
        if tick.is_finite()
            && tick >= domain_min * (1.0 - 1e-9)
            && tick <= domain_max * (1.0 + 1e-9)
        {
            ticks.push(tick);
        }
        k = k.saturating_add(step);
    }
    if ticks.is_empty() {
        ticks.push(domain_min);
        ticks.push(domain_max);
    }
    Ok(AxisScale {
        domain: Domain {
            min: domain_min,
            max: domain_max,
        },
        ticks,
    })
}

fn axis_scale_for_axis(axis: &Axis, extent: Domain) -> Result<AxisScale> {
    if let Some(base) = axis.scaling.log_base {
        log_axis_scale(extent, base, axis.scaling.minimum, axis.scaling.maximum)
    } else {
        nice_number_scale(extent, axis.scaling.minimum, axis.scaling.maximum, 6)
    }
}

// The explicit scale already determines the marks and clipping. Word anchors the
// value-axis annotations to its minimum rather than the automatic tick lattice.
fn word_major_unit_ticks(axis: &Axis, domain: Domain) -> Option<Vec<f64>> {
    const MAX_TICKS: usize = 1024;
    let namespaces = chart_namespaces_with_declarations(&axis.namespace_declarations);

    let mut unit = None;
    for raw in axis.raw_children.iter() {
        let mut reader = Reader::from_reader(raw);
        let (element, has_content) = match reader.read_event().ok()? {
            Event::Empty(element) => (element, false),
            Event::Start(element) => (element, true),
            _ => continue,
        };
        if local_name(element.name().as_ref()) != b"majorUnit"
            || !element_is_in_namespace(&element, C_NS, &namespaces).ok()?
        {
            continue;
        }
        if unit.is_some() {
            return None;
        }
        unit = Some(
            attribute_value(&element, b"val")
                .ok()??
                .trim()
                .parse::<f64>()
                .ok()?,
        );
        if has_content {
            loop {
                match reader.read_event().ok()? {
                    Event::End(_) => break,
                    Event::Comment(_) | Event::PI(_) => {}
                    Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {}
                    _ => return None,
                }
            }
        }
    }

    let unit = unit.filter(|unit| unit.is_finite() && *unit > 0.0)?;
    let decimal_terms = word_tick_decimal_terms(domain.min, unit);
    let mut ticks = Vec::new();
    for index in 0..=MAX_TICKS {
        let fused = (index as f64).mul_add(unit, domain.min);
        // Recompose from the stored doubles' shortest decimals when possible.
        // This avoids exposing binary cancellation in the position and label,
        // including at zero, without applying a near-zero threshold.
        let tick = decimal_terms
            .and_then(|(minimum, step, exponent)| {
                let coefficient = step.checked_mul(index as i128)?.checked_add(minimum)?;
                format!("{coefficient}e{exponent}").parse::<f64>().ok()
            })
            .unwrap_or(fused);
        if tick > domain.max {
            return Some(ticks);
        }
        if !tick.is_finite()
            || ticks.last().is_some_and(|previous| tick <= *previous)
            || index == MAX_TICKS
        {
            return None;
        }
        ticks.push(tick);
    }
    None
}

fn word_tick_decimal_terms(minimum: f64, unit: f64) -> Option<(i128, i128, i32)> {
    fn decimal_term(value: f64) -> Option<(i128, i32)> {
        let scientific = format!("{value:e}");
        let (mantissa, power) = scientific.split_once('e')?;
        let fraction_digits = mantissa
            .split_once('.')
            .map_or(0, |(_, fraction)| fraction.len());
        let coefficient = mantissa.replace('.', "").parse::<i128>().ok()?;
        Some((
            coefficient,
            power.parse::<i32>().ok()? - fraction_digits as i32,
        ))
    }

    let (unit, unit_exponent) = decimal_term(unit)?;
    if minimum == 0.0 {
        return Some((0, unit, unit_exponent));
    }
    let (minimum, min_exponent) = decimal_term(minimum)?;
    let exponent = min_exponent.min(unit_exponent);
    Some((
        minimum.checked_mul(10_i128.checked_pow((min_exponent - exponent) as u32)?)?,
        unit.checked_mul(10_i128.checked_pow((unit_exponent - exponent) as u32)?)?,
        exponent,
    ))
}

fn axis_mapping(axis: &Axis, extent: Domain) -> Result<AxisMapping> {
    let scale = axis_scale_for_axis(axis, extent)?;
    Ok(AxisMapping {
        domain: scale.domain,
        orientation: axis.scaling.orientation,
        log_base: axis.scaling.log_base,
    })
}

fn plot_value_domain(plot: &Plot, blanks: DispBlanksAs) -> Result<Option<Domain>> {
    let domain = match plot {
        Plot::Bar {
            grouping, series, ..
        } => {
            let logical = logical_series_values(series)?;
            let stacked = matches!(grouping, BarGrouping::Stacked | BarGrouping::PercentStacked);
            let layers =
                stacked_series_bounds(&logical, stacked, *grouping == BarGrouping::PercentStacked)?;
            domain_from_layers(&layers)?
        }
        Plot::Line {
            grouping, series, ..
        } => {
            let logical = logical_series_values(series)?;
            if *grouping == Grouping::Standard {
                let values = if blanks == DispBlanksAs::Zero {
                    zero_filled_series(&logical, series_category_count(series)?)
                        .into_iter()
                        .flat_map(|(_, points)| points.into_iter().map(|(_, value)| value))
                        .collect::<Vec<_>>()
                } else {
                    logical
                        .into_iter()
                        .flat_map(|(_, points)| points.into_iter().map(|(_, value)| value))
                        .collect::<Vec<_>>()
                };
                data_domain(&values, false)?
            } else {
                let layers =
                    stacked_series_bounds(&logical, true, *grouping == Grouping::PercentStacked)?;
                domain_from_layers(&layers)?
            }
        }
        Plot::Area {
            grouping, series, ..
        } => {
            let logical = logical_series_values(series)?;
            let layers = stacked_series_bounds(
                &logical,
                *grouping != Grouping::Standard,
                *grouping == Grouping::PercentStacked,
            )?;
            domain_from_layers(&layers)?
        }
        Plot::Radar { series, .. } => {
            let values = series
                .iter()
                .flat_map(|series| series.values.values.iter().copied())
                .collect::<Vec<_>>();
            data_domain(&values, true)?
        }
        Plot::Pie { .. } | Plot::Doughnut { .. } | Plot::Scatter { .. } => return Ok(None),
    };
    Ok(Some(domain))
}

fn scatter_domains(plot: &Plot, blanks: DispBlanksAs) -> Result<(Domain, Domain)> {
    let Plot::Scatter { series, .. } = plot else {
        return Err(ChartError::UnexpectedElement("non-scatter plot".to_owned()));
    };
    let mut x_values = Vec::new();
    let mut y_values = Vec::new();
    for series in series {
        for (_, x, y) in scatter_render_points(series, blanks)? {
            x_values.push(x);
            y_values.push(y);
        }
    }
    Ok((
        data_domain(&x_values, false)?,
        data_domain(&y_values, false)?,
    ))
}

fn word_column_chart_space_admits(space: &CT_ChartSpace) -> bool {
    if space.tx_pr.is_some()
        || !space.raw_attributes.is_empty()
        || space
            .sp_pr
            .as_ref()
            .is_some_and(|style| !word_measured_chart_outline(style))
        || space
            .chart
            .raw_attributes
            .iter()
            .any(|(name, _)| !word_chart_namespace_attribute(name.as_bytes()))
        || !space.chart.raw_children.iter().all(word_chart_trivia)
    {
        return false;
    }
    let namespaces = chart_namespaces_with_declarations(&space.namespace_declarations);
    let mut rounded = false;
    let mut external = false;
    for raw in space
        .raw_children
        .iter()
        .filter(|raw| !word_chart_trivia(raw))
    {
        let mut reader = Reader::from_reader(raw);
        let element = match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => element,
            _ => return false,
        };
        match chart_child_local(&element, &namespaces)
            .ok()
            .flatten()
            .as_deref()
        {
            Some(b"roundedCorners")
                if !std::mem::replace(&mut rounded, true)
                    && word_false_chart_option(raw, "roundedCorners") => {}
            Some(b"externalData")
                if !std::mem::replace(&mut external, true)
                    && word_chart_external_data(raw, &namespaces) => {}
            _ => return false,
        }
    }
    true
}

fn word_chart_namespace_attribute(name: &[u8]) -> bool {
    name == b"xmlns" || name.starts_with(b"xmlns:")
}

fn word_chart_trivia(raw: &[u8]) -> bool {
    raw.iter().all(u8::is_ascii_whitespace)
        || matches!(
            Reader::from_reader(raw).read_event(),
            Ok(Event::Comment(_) | Event::PI(_))
        )
}

fn word_false_chart_option(raw: &[u8], name: &str) -> bool {
    parse_bool_value(raw, name).is_ok_and(|(value, markup)| {
        !value
            && markup
                .raw_attributes
                .iter()
                .all(|(key, _)| word_chart_namespace_attribute(key.as_bytes()))
            && markup.raw_content.iter().all(|raw| word_chart_trivia(raw))
    })
}

fn word_chart_external_data(raw: &[u8], inherited: &NamespaceBindings) -> bool {
    let mut reader = Reader::from_reader(raw);
    let Ok(Event::Start(element)) = reader.read_event() else {
        return false;
    };
    let Ok(namespaces) = bindings_with_local(inherited, &element) else {
        return false;
    };
    let mut relationship = false;
    for attribute in element.attributes() {
        let Ok(attribute) = attribute else {
            return false;
        };
        if word_chart_namespace_attribute(attribute.key.as_ref()) {
            continue;
        }
        if relationship
            || attribute.key.local_name().as_ref() != b"id"
            || !attribute.key.prefix().is_some_and(|prefix| {
                namespaces.iter().any(|(key, uri)| {
                    key.as_slice() == prefix.as_ref()
                        && oxml_core::xml::is_same_ooxml_namespace_str(uri, R_NS)
                })
            })
            || attribute.value.is_empty()
        {
            return false;
        }
        relationship = true;
    }
    if !relationship {
        return false;
    }

    let mut auto_update = false;
    loop {
        let (element, empty) = match reader.read_event() {
            Ok(Event::Start(element)) => (element, false),
            Ok(Event::Empty(element)) => (element, true),
            Ok(Event::Text(text)) if text.iter().all(u8::is_ascii_whitespace) => continue,
            Ok(Event::Comment(_) | Event::PI(_)) => continue,
            Ok(Event::End(_)) => return auto_update,
            _ => return false,
        };
        if auto_update
            || !chart_child_local(&element, &namespaces)
                .is_ok_and(|local| local.as_deref() == Some(b"autoUpdate"))
        {
            return false;
        }
        let option = if empty {
            capture_empty_element(&element)
        } else {
            capture_element(&mut reader, &element)
        };
        if !option.is_ok_and(|raw| word_false_chart_option(&raw, "autoUpdate")) {
            return false;
        }
        auto_update = true;
    }
}

fn word_explicit_column_layout(
    chart: &CT_Chart,
    plot: &Plot,
    axes: &[Axis],
    bounds: Rect,
    theme: &CT_OfficeStyleSheet,
    fonts: &mut FontManager,
) -> Result<Option<WordColumnLayout>> {
    const FAMILY: &str = "Carlito";
    const DEFAULT_SIZE: f64 = 10.0;
    let Plot::Bar {
        direction: BarDirection::Column,
        grouping: BarGrouping::Clustered,
        series,
        ..
    } = plot
    else {
        return Ok(None);
    };
    let [series] = series.as_slice() else {
        return Ok(None);
    };
    if chart.title.is_some()
        || chart.legend.is_some()
        || plot_data_labels(plot).is_some()
        || series.data_labels.is_some()
        || !word_ordinary_plot_source(&chart.plot_area)
        || !theme
            .theme_elements
            .font_scheme
            .minor_font
            .latin
            .typeface
            .eq_ignore_ascii_case(FAMILY)
    {
        return Ok(None);
    }
    let [first, second] = axes else {
        return Ok(None);
    };
    let (category, value) = if first.kind == AxisKind::Category {
        (first, second)
    } else {
        (second, first)
    };
    if category.kind != AxisKind::Category
        || category.position != AxisPosition::Bottom
        || category.scaling.log_base.is_some()
        || category.scaling.minimum.is_some()
        || category.scaling.maximum.is_some()
        || value.kind != AxisKind::Value
        || value.position != AxisPosition::Left
        || value.scaling.log_base.is_some()
        || value.scaling.minimum != Some(0.0)
        || value.scaling.maximum.is_none()
    {
        return Ok(None);
    }
    if axes.iter().any(|axis| {
        axis.deleted
            || axis.title.is_some()
            || axis.scaling.orientation != Orientation::MinMax
            || axis.tick_label_position != TickLabelPosition::NextTo
            || !matches!(axis.crosses, None | Some(Crosses::AutoZero))
            || !word_ordinary_axis_source(axis)
            || axis
                .tx_pr
                .as_ref()
                .is_some_and(|body| !word_measured_label_font(body))
    }) {
        return Ok(None);
    }

    let extent = axis_extent(plot, value, chart.disp_blanks_as)?;
    let mut scale = axis_scale_for_axis(value, extent)?;
    let Some(ticks) = word_major_unit_ticks(value, scale.domain) else {
        return Ok(None);
    };
    if ticks.len() < 2
        || ticks.last().copied() != Some(scale.domain.max)
        || ticks.iter().any(|tick| tick.fract() != 0.0)
    {
        return Ok(None);
    }
    let value_text = ticks
        .iter()
        .map(|tick| format_axis_value(value.number_format.as_ref(), *tick))
        .collect::<Result<Vec<_>>>()?;
    if value_text.iter().any(|text| text.parse::<i64>().is_err()) {
        return Ok(None);
    }
    let category_text = series_categories(series, category.number_format.as_ref())?;
    let category_count = series_category_count(std::slice::from_ref(series))?;
    if category_text.is_empty()
        || category_text.len() != category_count
        || category_count > MAX_CATEGORY_ANNOTATIONS
        || category_text
            .iter()
            .enumerate()
            .any(|(index, (ordinal, text))| {
                index != *ordinal || text.trim().is_empty() || text.contains(['\n', '\r'])
            })
    {
        return Ok(None);
    }
    let origin = Point { x: 0.0, y: 0.0 };
    let mut value_labels = value_text
        .iter()
        .map(|text| shape_label_with_size(fonts, text, origin, value.tx_pr.as_ref(), DEFAULT_SIZE))
        .collect::<Result<Vec<_>>>()?;
    let mut category_labels = category_text
        .iter()
        .map(|(_, text)| {
            shape_label_with_size(fonts, text, origin, category.tx_pr.as_ref(), DEFAULT_SIZE)
        })
        .collect::<Result<Vec<_>>>()?;
    for label in value_labels.iter().chain(&category_labels) {
        if !fonts
            .font_data(label.font_id)
            .is_ok_and(|font| font.family.eq_ignore_ascii_case(FAMILY))
        {
            return Ok(None);
        }
    }
    let value_size = value_labels[0].font_size;
    let category_size = category_labels[0].font_size;
    let Ok(value_metrics) = fonts.word_line_metrics(value_labels[0].font_id, value_size) else {
        return Ok(None);
    };
    let Ok(category_metrics) = fonts.word_line_metrics(category_labels[0].font_id, category_size)
    else {
        return Ok(None);
    };
    let label_width = |run: &GlyphRun| run.advances.iter().sum::<f64>();
    // Word's plot-area styling sits inside the extent used by the
    // actual axis lines and marks. The latter determines label anchors.
    let value_gap = (1.25 - 0.32) * value_size;
    let category_gap = (1.2 - 0.32) * category_size;
    let left = 7.0 + value_gap + value_labels.iter().map(label_width).fold(0.0, f64::max);
    let top = 5.5 + 0.5 * value_size;
    let right = 11.0;
    let bottom = 7.0 + category_gap + category_metrics.ascent + category_metrics.descent;
    let placed = Rect {
        x: bounds.x + left,
        y: bounds.y + top,
        width: bounds.width - left - right,
        height: bounds.height - top - bottom,
    };
    if placed.width <= 0.0
        || placed.height <= 0.0
        || ![placed.x, placed.y, placed.width, placed.height]
            .into_iter()
            .all(f64::is_finite)
        || category_labels
            .iter()
            .any(|label| label_width(label) > placed.width / category_count as f64)
        || ticks.windows(2).any(|pair| {
            (pair[1] - pair[0]) / scale.domain.max * placed.height
                < value_metrics.ascent + value_metrics.descent
        })
    {
        return Ok(None);
    }
    for (run, tick) in value_labels.iter_mut().zip(&ticks) {
        let coordinate = axis_tick_coordinate_scaled(
            *tick,
            scale.domain,
            placed,
            value.position,
            value.scaling.orientation,
            None,
        )?;
        run.origin = Point {
            x: placed.x - value_gap - label_width(run),
            y: coordinate
                + (value_metrics.ascent - value_metrics.descent) * 0.5
                + 0.08 * value_size,
        };
    }
    for (index, run) in category_labels.iter_mut().enumerate() {
        let fraction = (index as f64 + 0.5) / category_count as f64;
        run.origin = Point {
            x: placed.x + placed.width * fraction - label_width(run) * 0.5,
            y: placed.y + placed.height + category_gap + category_metrics.ascent,
        };
    }
    scale.ticks = ticks;
    let labels = if first.kind == AxisKind::Category {
        category_labels.into_iter().chain(value_labels).collect()
    } else {
        value_labels.into_iter().chain(category_labels).collect()
    };
    Ok(Some(WordColumnLayout {
        plot: placed,
        scale,
        labels,
    }))
}

fn word_measured_label_font(body: &CT_TextBody) -> bool {
    let Some(properties) = chart_text_properties(body) else {
        return false;
    };
    let (Some(latin), Some(size)) = (&properties.latin, properties.font_size) else {
        return false;
    };
    // The observed override is the existing single-paragraph authored font
    // envelope. Equality includes retained rotation and other opaque markup.
    latin.typeface.eq_ignore_ascii_case("Carlito")
        && (1000..=1300).contains(&size)
        && chart_font_tx_pr_body(&ChartFont {
            name: Some(latin.typeface.clone()),
            size_pt: Some(f64::from(size) / 100.0),
            color: None,
        })
        .is_ok_and(|expected| expected == *body)
}

fn word_measured_chart_outline(properties: &CT_ShapeProperties) -> bool {
    let Some(line) = &properties.line else {
        return false;
    };
    let Some(Fill::Solid(fill)) = &line.fill else {
        return false;
    };
    let Some(ColorChoice::Srgb { value, .. }) = &fill.color else {
        return false;
    };
    // The probe outline changes neither the frame nor its actual bars. Admit
    // its plain one-point RGB style without projecting arbitrary appearance.
    let mut plain_color = SolidFill::default();
    plain_color.color = Some(ColorChoice::srgb(*value));
    let mut plain_line = CT_LineProperties::default();
    plain_line.width = Some(12_700);
    plain_line.fill = Some(Fill::Solid(plain_color));
    let mut outline = CT_ShapeProperties::default();
    outline.fill = Some(Fill::NoFill(Default::default()));
    outline.line = Some(plain_line);
    outline == *properties
}

fn word_ordinary_axis_source(axis: &Axis) -> bool {
    let namespaces = chart_namespaces_with_declarations(&axis.namespace_declarations);
    for raw in axis.raw_children.iter() {
        let mut reader = Reader::from_reader(raw);
        let element = match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => element,
            Ok(Event::Text(text)) if text.iter().all(u8::is_ascii_whitespace) => continue,
            Ok(Event::Comment(_) | Event::PI(_)) => continue,
            _ => return false,
        };
        if axis.kind != AxisKind::Value {
            return false;
        }
        match chart_child_local(&element, &namespaces)
            .ok()
            .flatten()
            .as_deref()
        {
            Some(b"majorUnit") => {}
            Some(b"crossBetween")
                if scalar_value(raw, "crossBetween").is_ok_and(|(value, markup)| {
                    value.as_deref() == Some("between")
                        && markup.raw_attributes.is_empty()
                        && markup.raw_content.is_empty()
                }) => {}
            _ => return false,
        }
    }
    axis.scaling.raw_children.iter().all(|raw| {
        matches!(
            Reader::from_reader(raw).read_event(),
            Ok(Event::Comment(_) | Event::PI(_))
        ) || raw.iter().all(u8::is_ascii_whitespace)
    })
}

fn word_ordinary_plot_source(plot: &CT_PlotArea) -> bool {
    let mut seen_layout = false;
    let mut style = None;
    for raw in plot.raw_children.iter() {
        let mut reader = Reader::from_reader(raw);
        let (element, has_children) = match reader.read_event() {
            Ok(Event::Start(element)) => (element, true),
            Ok(Event::Empty(element)) => (element, false),
            Ok(Event::Text(text)) if text.iter().all(u8::is_ascii_whitespace) => continue,
            Ok(Event::Comment(_) | Event::PI(_)) => continue,
            _ => return false,
        };
        match chart_child_local(&element, &plot.namespace_bindings)
            .ok()
            .flatten()
            .as_deref()
        {
            Some(b"spPr") => {
                if parse_chart_shape_properties(raw, &plot.namespace_bindings, &mut style).is_err()
                    || !style.as_ref().is_some_and(word_measured_chart_outline)
                {
                    return false;
                }
            }
            Some(b"layout") if !std::mem::replace(&mut seen_layout, true) => {
                if element.attributes().any(|attribute| {
                    !attribute.is_ok_and(|attribute| {
                        attribute.key.as_ref() == b"xmlns"
                            || attribute.key.as_ref().starts_with(b"xmlns:")
                    })
                }) {
                    return false;
                }
                if has_children {
                    loop {
                        match reader.read_event() {
                            Ok(Event::End(_)) => break,
                            Ok(Event::Text(text)) if text.iter().all(u8::is_ascii_whitespace) => {}
                            Ok(Event::Comment(_) | Event::PI(_)) => {}
                            _ => return false,
                        }
                    }
                }
            }
            _ => return false,
        }
    }
    true
}

fn render_axes_and_labels(
    plot: &Plot,
    axes: &[Axis],
    bounds: Rect,
    blanks: DispBlanksAs,
    fonts: &mut FontManager,
    mode: AxisAnnotationMode<'_>,
) -> Result<ChartAnnotations> {
    if matches!(plot, Plot::Radar { .. }) {
        return render_radar_axes_and_labels(plot, axes, bounds, blanks, fonts);
    }
    let word_column_scale = match mode {
        AxisAnnotationMode::WordColumn(scale) => Some(scale),
        _ => None,
    };
    let mut annotations = ChartAnnotations::default();
    let series = plot_series(plot);
    let category_count = if series.is_empty() {
        1
    } else {
        series_category_count(series)?
    };
    for axis in axes {
        if axis.deleted {
            continue;
        }
        axis_line(&mut annotations.axis_lines, bounds, axis.position);
        if axis.kind == AxisKind::Value {
            let extent = if axis.scaling.log_base.is_some() && !matches!(plot, Plot::Scatter { .. })
            {
                positive_plot_value_domain(plot, blanks)?
                    .unwrap_or(axis_extent(plot, axis, blanks)?)
            } else {
                axis_extent(plot, axis, blanks)?
            };
            let computed_scale;
            let scale = if let Some(scale) = word_column_scale {
                scale
            } else {
                let mut scale = axis_scale_for_axis(axis, extent)?;
                if matches!(mode, AxisAnnotationMode::Word)
                    && axis.scaling.log_base.is_none()
                    && axis.scaling.minimum.is_some()
                    && axis.scaling.maximum.is_some()
                    && let Some(ticks) = word_major_unit_ticks(axis, scale.domain)
                {
                    scale.ticks = ticks;
                }
                computed_scale = scale;
                &computed_scale
            };
            for tick in &scale.ticks {
                let coordinate = axis_tick_coordinate_scaled(
                    *tick,
                    scale.domain,
                    bounds,
                    axis.position,
                    axis.scaling.orientation,
                    axis.scaling.log_base,
                )?;
                if axis.major_gridlines.is_some() {
                    major_gridline(
                        &mut annotations.gridlines,
                        bounds,
                        axis.position,
                        coordinate,
                    );
                }
                axis_tick(
                    &mut annotations.ticks,
                    bounds,
                    axis.position,
                    coordinate,
                    axis.major_tick_mark,
                );
                if word_column_scale.is_none()
                    && axis.tick_label_position != TickLabelPosition::None
                {
                    let text = format_axis_value(axis.number_format.as_ref(), *tick)?;
                    let origin = tick_label_origin(
                        bounds,
                        axis.position,
                        axis.tick_label_position,
                        coordinate,
                    );
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            &text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        } else {
            let count = category_count;
            if count > MAX_CATEGORY_ANNOTATIONS {
                return Err(ChartError::InvalidValue {
                    element: "c:catAx annotations".to_owned(),
                    value: format!(
                        "logical category count {count} exceeds {MAX_CATEGORY_ANNOTATIONS}"
                    ),
                });
            }
            let category_labels: BTreeMap<_, _> = if word_column_scale.is_none()
                && axis.tick_label_position != TickLabelPosition::None
            {
                series
                    .first()
                    .map(|series| series_categories(series, axis.number_format.as_ref()))
                    .transpose()?
                    .unwrap_or_default()
                    .into_iter()
                    .collect()
            } else {
                BTreeMap::new()
            };
            for logical_index in 0..count {
                let index = oriented_category_index(logical_index, count, axis.scaling.orientation);
                let fraction = (index as f64 + 0.5) / count as f64;
                let coordinate =
                    if matches!(axis.position, AxisPosition::Bottom | AxisPosition::Top) {
                        bounds.x + fraction * bounds.width
                    } else {
                        bounds.y + fraction * bounds.height
                    };
                if axis.major_gridlines.is_some() {
                    major_gridline(
                        &mut annotations.gridlines,
                        bounds,
                        axis.position,
                        coordinate,
                    );
                }
                axis_tick(
                    &mut annotations.ticks,
                    bounds,
                    axis.position,
                    coordinate,
                    axis.major_tick_mark,
                );
                if axis.tick_label_position != TickLabelPosition::None
                    && let Some(text) = category_labels.get(&logical_index)
                {
                    let origin = tick_label_origin(
                        bounds,
                        axis.position,
                        axis.tick_label_position,
                        coordinate,
                    );
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        }
    }
    Ok(annotations)
}

fn render_radar_axes_and_labels(
    plot: &Plot,
    axes: &[Axis],
    bounds: Rect,
    blanks: DispBlanksAs,
    fonts: &mut FontManager,
) -> Result<ChartAnnotations> {
    let mut annotations = ChartAnnotations::default();
    let series = plot_series(plot);
    let count = series_category_count(series)?;
    if count > MAX_CATEGORY_ANNOTATIONS {
        return Err(ChartError::InvalidValue {
            element: "c:radarChart annotations".to_owned(),
            value: format!("logical category count {count} exceeds {MAX_CATEGORY_ANNOTATIONS}"),
        });
    }
    let center = Point {
        x: bounds.x + bounds.width / 2.0,
        y: bounds.y + bounds.height / 2.0,
    };
    let radius = bounds.width.min(bounds.height) / 2.0;
    for axis in axes {
        if axis.deleted {
            continue;
        }
        if axis.kind == AxisKind::Value {
            let scale = nice_number_scale(
                axis_extent(plot, axis, blanks)?,
                axis.scaling.minimum,
                axis.scaling.maximum,
                6,
            )?;
            annotations.axis_lines.push(stroked_segment(
                center,
                radial_point(center, radius, 0, count),
                Color::BLACK,
                1.0,
            ));
            for tick in &scale.ticks {
                let distance =
                    normalized_value_oriented(*tick, scale.domain, axis.scaling.orientation)?
                        * radius;
                if axis.major_gridlines.is_some() && distance > 0.0 {
                    let points: Vec<_> = (0..count)
                        .map(|index| radial_point(center, distance, index, count))
                        .collect();
                    annotations
                        .gridlines
                        .push(PositionedElement::Path(PathElement {
                            path: polyline_path(&points, true),
                            fill: None,
                            stroke: Some(Stroke::new(
                                Paint::Solid(Color {
                                    r: 0.82,
                                    g: 0.82,
                                    b: 0.82,
                                    a: 1.0,
                                }),
                                0.5,
                            )),
                        }));
                }
                radar_value_tick(
                    &mut annotations.ticks,
                    center,
                    distance,
                    axis.major_tick_mark,
                );
                let origin = match axis.tick_label_position {
                    TickLabelPosition::High => Some(Point {
                        x: center.x + radius + 4.0,
                        y: center.y - distance + 3.0,
                    }),
                    TickLabelPosition::Low => Some(Point {
                        x: center.x - radius - 30.0,
                        y: center.y - distance + 3.0,
                    }),
                    TickLabelPosition::NextTo => Some(Point {
                        x: center.x + 4.0,
                        y: center.y - distance + 3.0,
                    }),
                    TickLabelPosition::None => None,
                };
                if let Some(origin) = origin {
                    let text = format_axis_value(axis.number_format.as_ref(), *tick)?;
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            &text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        } else {
            let category_labels: BTreeMap<_, _> =
                if axis.tick_label_position != TickLabelPosition::None {
                    series
                        .first()
                        .map(|series| series_categories(series, axis.number_format.as_ref()))
                        .transpose()?
                        .unwrap_or_default()
                        .into_iter()
                        .collect()
                } else {
                    BTreeMap::new()
                };
            for logical_index in 0..count {
                let index = oriented_category_index(logical_index, count, axis.scaling.orientation);
                let end = radial_point(center, radius, index, count);
                annotations
                    .axis_lines
                    .push(stroked_segment(center, end, Color::BLACK, 1.0));
                radar_category_tick(
                    &mut annotations.ticks,
                    center,
                    radius,
                    index,
                    count,
                    axis.major_tick_mark,
                );
                if let Some(text) = category_labels.get(&logical_index) {
                    let Some(origin) = radar_category_label_origin(
                        bounds,
                        center,
                        radius,
                        index,
                        count,
                        axis.tick_label_position,
                    ) else {
                        continue;
                    };
                    annotations
                        .labels
                        .push(PositionedElement::Text(shape_label_with_properties(
                            fonts,
                            text,
                            origin,
                            axis.tx_pr.as_ref(),
                        )?));
                }
            }
        }
    }
    Ok(annotations)
}

fn radar_category_label_origin(
    bounds: Rect,
    center: Point,
    radius: f64,
    index: usize,
    count: usize,
    position: TickLabelPosition,
) -> Option<Point> {
    let label_radius = match position {
        TickLabelPosition::High => radius + 18.0,
        TickLabelPosition::Low => (radius - 10.0).max(0.0),
        TickLabelPosition::NextTo => radius + 10.0,
        TickLabelPosition::None => return None,
    };
    let label = radial_point(center, label_radius, index, count);
    let mut origin = Point {
        x: label.x - 4.0,
        y: label.y + 3.0,
    };
    if position == TickLabelPosition::High {
        origin.x = origin.x.clamp(
            bounds.x - PLOT_MARGIN_LEFT,
            bounds.x + bounds.width + PLOT_MARGIN_RIGHT,
        );
        origin.y = origin.y.clamp(
            bounds.y - PLOT_MARGIN_TOP,
            bounds.y + bounds.height + PLOT_MARGIN_BOTTOM,
        );
    }
    Some(origin)
}

fn radar_value_tick(
    elements: &mut Vec<PositionedElement>,
    center: Point,
    distance: f64,
    mark: TickMark,
) {
    let (left, right) = match mark {
        TickMark::None => return,
        TickMark::Inside => (4.0, 0.0),
        TickMark::Outside => (0.0, 4.0),
        TickMark::Cross => (2.0, 2.0),
    };
    let y = center.y - distance;
    elements.push(stroked_segment(
        Point {
            x: center.x - left,
            y,
        },
        Point {
            x: center.x + right,
            y,
        },
        Color::BLACK,
        1.0,
    ));
}

fn radar_category_tick(
    elements: &mut Vec<PositionedElement>,
    center: Point,
    radius: f64,
    index: usize,
    count: usize,
    mark: TickMark,
) {
    let (inside, outside) = match mark {
        TickMark::None => return,
        TickMark::Inside => (4.0, 0.0),
        TickMark::Outside => (0.0, 4.0),
        TickMark::Cross => (2.0, 2.0),
    };
    elements.push(stroked_segment(
        radial_point(center, radius - inside, index, count),
        radial_point(center, radius + outside, index, count),
        Color::BLACK,
        1.0,
    ));
}

fn axis_extent(plot: &Plot, axis: &Axis, blanks: DispBlanksAs) -> Result<Domain> {
    if let Plot::Scatter { axis_ids, .. } = plot {
        let (x, y) = scatter_domains(plot, blanks)?;
        return Ok(if axis.id == axis_ids[0] { x } else { y });
    }
    plot_value_domain(plot, blanks)?.ok_or_else(|| ChartError::InvalidValue {
        element: "chart axis".to_owned(),
        value: "axis-free plot supplied an axis".to_owned(),
    })
}

fn axis_tick_coordinate_scaled(
    value: f64,
    domain: Domain,
    bounds: Rect,
    position: AxisPosition,
    orientation: Orientation,
    log_base: Option<f64>,
) -> Result<f64> {
    if matches!(position, AxisPosition::Bottom | AxisPosition::Top) {
        map_x_scaled(value, domain, bounds, orientation, log_base)
    } else {
        map_y_scaled(value, domain, bounds, orientation, log_base)
    }
}

fn axis_line(elements: &mut Vec<PositionedElement>, bounds: Rect, position: AxisPosition) {
    let (start, end) = match position {
        AxisPosition::Bottom => (
            Point {
                x: bounds.x,
                y: bounds.y + bounds.height,
            },
            Point {
                x: bounds.x + bounds.width,
                y: bounds.y + bounds.height,
            },
        ),
        AxisPosition::Top => (
            Point {
                x: bounds.x,
                y: bounds.y,
            },
            Point {
                x: bounds.x + bounds.width,
                y: bounds.y,
            },
        ),
        AxisPosition::Left => (
            Point {
                x: bounds.x,
                y: bounds.y,
            },
            Point {
                x: bounds.x,
                y: bounds.y + bounds.height,
            },
        ),
        AxisPosition::Right => (
            Point {
                x: bounds.x + bounds.width,
                y: bounds.y,
            },
            Point {
                x: bounds.x + bounds.width,
                y: bounds.y + bounds.height,
            },
        ),
    };
    elements.push(stroked_segment(start, end, Color::BLACK, 1.0));
}

fn major_gridline(
    elements: &mut Vec<PositionedElement>,
    bounds: Rect,
    position: AxisPosition,
    coordinate: f64,
) {
    let (start, end) = if matches!(position, AxisPosition::Bottom | AxisPosition::Top) {
        (
            Point {
                x: coordinate,
                y: bounds.y,
            },
            Point {
                x: coordinate,
                y: bounds.y + bounds.height,
            },
        )
    } else {
        (
            Point {
                x: bounds.x,
                y: coordinate,
            },
            Point {
                x: bounds.x + bounds.width,
                y: coordinate,
            },
        )
    };
    elements.push(stroked_segment(
        start,
        end,
        Color {
            r: 0.82,
            g: 0.82,
            b: 0.82,
            a: 1.0,
        },
        0.5,
    ));
}

fn axis_tick(
    elements: &mut Vec<PositionedElement>,
    bounds: Rect,
    position: AxisPosition,
    coordinate: f64,
    mark: TickMark,
) {
    let (inside, outside) = match mark {
        TickMark::None => return,
        TickMark::Inside => (4.0, 0.0),
        TickMark::Outside => (0.0, 4.0),
        TickMark::Cross => (2.0, 2.0),
    };
    let (start, end) = match position {
        AxisPosition::Bottom => (
            Point {
                x: coordinate,
                y: bounds.y + bounds.height - inside,
            },
            Point {
                x: coordinate,
                y: bounds.y + bounds.height + outside,
            },
        ),
        AxisPosition::Top => (
            Point {
                x: coordinate,
                y: bounds.y + inside,
            },
            Point {
                x: coordinate,
                y: bounds.y - outside,
            },
        ),
        AxisPosition::Left => (
            Point {
                x: bounds.x + inside,
                y: coordinate,
            },
            Point {
                x: bounds.x - outside,
                y: coordinate,
            },
        ),
        AxisPosition::Right => (
            Point {
                x: bounds.x + bounds.width - inside,
                y: coordinate,
            },
            Point {
                x: bounds.x + bounds.width + outside,
                y: coordinate,
            },
        ),
    };
    elements.push(stroked_segment(start, end, Color::BLACK, 1.0));
}

fn tick_label_origin(
    bounds: Rect,
    axis_position: AxisPosition,
    label_position: TickLabelPosition,
    coordinate: f64,
) -> Point {
    let side = match label_position {
        TickLabelPosition::NextTo => axis_position,
        TickLabelPosition::High => {
            if matches!(axis_position, AxisPosition::Bottom | AxisPosition::Top) {
                AxisPosition::Top
            } else {
                AxisPosition::Right
            }
        }
        TickLabelPosition::Low => {
            if matches!(axis_position, AxisPosition::Bottom | AxisPosition::Top) {
                AxisPosition::Bottom
            } else {
                AxisPosition::Left
            }
        }
        TickLabelPosition::None => axis_position,
    };
    match side {
        AxisPosition::Bottom => Point {
            x: coordinate - 4.0,
            y: bounds.y + bounds.height + 12.0,
        },
        AxisPosition::Top => Point {
            x: coordinate - 4.0,
            y: bounds.y - 4.0,
        },
        AxisPosition::Left => Point {
            x: bounds.x - 30.0,
            y: coordinate + 3.0,
        },
        AxisPosition::Right => Point {
            x: bounds.x + bounds.width + 4.0,
            y: coordinate + 3.0,
        },
    }
}

fn format_axis_value(format: Option<&NumberFormat>, value: f64) -> Result<String> {
    if let Some(format) = format {
        format_or_general(format, value)
    } else {
        NumberFormat::new("General".to_owned(), false)?.format_value(value)
    }
}

fn format_or_general(format: &NumberFormat, value: f64) -> Result<String> {
    match format.format_value(value) {
        Err(ChartError::InvalidValue { element, .. })
            if element == "c:numFmt/@formatCode projection" && value.is_finite() =>
        {
            Ok(value.to_string())
        }
        result => result,
    }
}
/// Refused numeric label codes, deduplicated in plot, point and axis source order.
pub fn unsupported_number_formats(chart: &CT_Chart) -> Result<Vec<String>> {
    let mut codes = Vec::new();
    let mut note = |format: &NumberFormat| {
        if format.format_code != "General"
            && numeric_sections(&format.format_code).is_none()
            && !codes.contains(&format.format_code)
        {
            codes.push(format.format_code.clone());
        }
    };
    let combo = if chart.plot_area.plots.is_none() {
        parse_combo_bar_line(&chart.plot_area)?
    } else {
        None
    };
    let plots: &[Plot] = match &combo {
        Some(combo) => &combo.plots,
        None => chart.plot_area.plots()?,
    };
    for plot in plots {
        let mut sets = plot_data_labels(plot).into_iter().collect::<Vec<_>>();
        for series in plot_series(plot) {
            sets.extend(series.data_labels.as_ref());
        }
        for labels in &sets {
            labels.number_format.iter().for_each(&mut note);
        }
        for series in plot_series(plot) {
            if let Some(AxisData::Numeric(data)) = &series.categories {
                note(&NumberFormat::new(data.format_code.clone(), false)?);
            }
        }
        for labels in sets {
            // Validate existing duplicate/index policy, then walk physical raw order.
            point_label_overrides(labels)?;
            let mut namespaces = chart_namespace_defaults();
            for (name, uri) in &labels.namespace_declarations {
                if name == "xmlns" {
                    upsert_namespace_binding(&mut namespaces, Vec::new(), uri.clone());
                } else if let Some(prefix) = name.strip_prefix("xmlns:") {
                    upsert_namespace_binding(
                        &mut namespaces,
                        prefix.as_bytes().to_vec(),
                        uri.clone(),
                    );
                }
            }
            for raw in labels.raw_children.at(0) {
                if chart_root_local(raw, &namespaces)?.as_deref() == Some(b"dLbl") {
                    parse_point_label_override(raw, &namespaces)?
                        .number_format
                        .iter()
                        .for_each(&mut note);
                }
            }
        }
    }
    let axes = match &combo {
        Some(combo) => combo.axes.clone(),
        None => chart.plot_area.axes()?,
    };
    for axis in axes {
        axis.number_format.iter().for_each(&mut note);
    }
    Ok(codes)
}

fn shape_label(fonts: &mut FontManager, text: &str, origin: Point) -> Result<GlyphRun> {
    shape_label_with_properties(fonts, text, origin, None)
}

fn shape_label_with_properties(
    fonts: &mut FontManager,
    text: &str,
    origin: Point,
    properties: Option<&CT_TextBody>,
) -> Result<GlyphRun> {
    shape_label_with_size(fonts, text, origin, properties, 9.0)
}

fn shape_label_with_size(
    fonts: &mut FontManager,
    text: &str,
    origin: Point,
    properties: Option<&CT_TextBody>,
    default_size: f64,
) -> Result<GlyphRun> {
    const FAMILY: &str = "Carlito";
    let properties = properties.and_then(chart_text_properties);
    let family = properties
        .and_then(|properties| properties.latin.as_ref())
        .map(|font| font.typeface.as_str())
        .unwrap_or(FAMILY);
    let size = properties
        .and_then(|properties| properties.font_size)
        .map(|size| f64::from(size) / 100.0)
        .unwrap_or(default_size);
    let bold = properties
        .and_then(|properties| properties.bold)
        .unwrap_or(false);
    let italic = properties
        .and_then(|properties| properties.italic)
        .unwrap_or(false);
    let font_id = fonts
        .resolve_font_for_text(Some(family), bold, italic, text)
        .map_err(|error| ChartError::InvalidValue {
            element: "chart label font".to_owned(),
            value: error.to_string(),
        })?;
    let shaped =
        fonts
            .shape_text(font_id, text, size)
            .map_err(|error| ChartError::InvalidValue {
                element: "chart label shaping".to_owned(),
                value: error.to_string(),
            })?;
    Ok(GlyphRun {
        origin,
        font_id,
        font_size: size,
        glyph_ids: shaped.glyph_ids,
        advances: shaped.advances,
        text: text.to_owned(),
        source: None,
        color: Color::BLACK,
        bold,
        italic,
        field_kind: None,
        field_source: None,
        note: None,
        note_reference_source: None,
        tab_aligned: None,
        horizontal_scale: None,
    })
}

fn chart_text_properties(body: &CT_TextBody) -> Option<&CT_TextCharacterProperties> {
    body.paragraphs()
        .first()
        .and_then(|paragraph| paragraph.properties.as_ref())
        .and_then(|properties| properties.default_run_properties.as_ref())
}

fn stroked_segment(start: Point, end: Point, color: Color, width: f64) -> PositionedElement {
    PositionedElement::Path(PathElement {
        path: Path {
            commands: vec![PathCommand::MoveTo(start), PathCommand::LineTo(end)],
            fill_rule: FillRule::NonZero,
        },
        fill: None,
        stroke: Some(Stroke::new(Paint::Solid(color), width)),
    })
}

fn plot_series(plot: &Plot) -> &[Series] {
    match plot {
        Plot::Bar { series, .. }
        | Plot::Line { series, .. }
        | Plot::Pie { series, .. }
        | Plot::Doughnut { series, .. }
        | Plot::Area { series, .. }
        | Plot::Scatter { series, .. }
        | Plot::Radar { series, .. } => series,
    }
}

fn plot_data_labels(plot: &Plot) -> Option<&CT_DLbls> {
    match plot {
        Plot::Bar { data_labels, .. }
        | Plot::Line { data_labels, .. }
        | Plot::Pie { data_labels, .. }
        | Plot::Doughnut { data_labels, .. }
        | Plot::Area { data_labels, .. }
        | Plot::Scatter { data_labels, .. }
        | Plot::Radar { data_labels, .. } => data_labels.as_ref(),
    }
}

fn series_categories(
    series: &Series,
    number_format: Option<&NumberFormat>,
) -> Result<Vec<(usize, String)>> {
    let Some(categories) = &series.categories else {
        return Ok(Vec::new());
    };
    match categories {
        AxisData::String(data) => {
            let (_, indexes) = cache_layout(&data.markup, data.values.len())?;
            indexes
                .into_iter()
                .zip(&data.values)
                .map(|(index, value)| {
                    usize::try_from(index)
                        .map(|index| (index, value.clone()))
                        .map_err(|_| ChartError::InvalidValue {
                            element: "c:cat/c:pt/@idx".to_owned(),
                            value: index.to_string(),
                        })
                })
                .collect()
        }
        AxisData::Numeric(data) => {
            let (_, indexes) = cache_layout(&data.markup, data.values.len())?;
            let cache_format;
            let format = if let Some(format) = number_format {
                format
            } else {
                cache_format = NumberFormat::new(data.format_code.clone(), false)?;
                &cache_format
            };
            indexes
                .into_iter()
                .zip(&data.values)
                .map(|(index, value)| {
                    let index = usize::try_from(index).map_err(|_| ChartError::InvalidValue {
                        element: "c:cat/c:pt/@idx".to_owned(),
                        value: index.to_string(),
                    })?;
                    let text = format_or_general(format, *value)?;
                    Ok((index, text))
                })
                .collect()
        }
    }
}

fn series_name(series: &Series, index: usize) -> String {
    series
        .name
        .as_ref()
        .and_then(|name| name.values.first())
        .cloned()
        .unwrap_or_else(|| format!("Series {}", index + 1))
}

fn render_data_labels(
    plot: &Plot,
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
    fonts: &mut FontManager,
    elements: &mut Vec<PositionedElement>,
) -> Result<()> {
    let plot_labels = plot_data_labels(plot);
    let anchors = plot_label_anchors(plot, bounds, blanks, options)?;
    for (series_index, series) in plot_series(plot).iter().enumerate() {
        let Some(labels) = series.data_labels.as_ref().or(plot_labels) else {
            continue;
        };
        let overrides = point_label_overrides(labels)?;
        let mut categories = None;
        let mut bubble_sizes = None;
        let (_, values) = logical_numeric_values(&series.values)?;
        let mut percentage_total = None;
        for (logical_index, value) in values {
            let point_override = overrides.get(&logical_index);
            if point_override.is_some_and(|point| point.deleted == Some(true)) {
                continue;
            }
            let effective_labels = point_override
                .map(|point| point.apply_to(labels))
                .unwrap_or_else(|| labels.clone());
            let labels = &effective_labels;
            let Some(anchor) = anchors.get(&(series_index, logical_index)).copied() else {
                continue;
            };
            let mut fields = Vec::new();
            if labels.show_series_name {
                fields.push(series_name(series, series_index));
            }
            if labels.show_category_name {
                if categories.is_none() {
                    categories = Some(
                        series_categories(series, None)?
                            .into_iter()
                            .collect::<BTreeMap<_, _>>(),
                    );
                }
                if let Some(category) = categories
                    .as_ref()
                    .and_then(|categories| categories.get(&logical_index))
                {
                    fields.push(category.clone());
                }
            }
            if labels.show_value {
                fields.push(format_axis_value(labels.number_format.as_ref(), value)?);
            }
            if labels.show_percent {
                let total = if let Some(total) = percentage_total {
                    total
                } else {
                    let total = series
                        .values
                        .values
                        .iter()
                        .copied()
                        .filter(|value| *value > 0.0)
                        .try_fold(0.0, |total, value| {
                            checked_geometry_sum(total, value, "data-label percentage total")
                        })?;
                    percentage_total = Some(total);
                    total
                };
                if total > 0.0 {
                    let text = if let Some(format) = &labels.number_format {
                        format_or_general(format, value / total)?
                    } else {
                        NumberFormat::new("0%".to_owned(), false)?.format_value(value / total)?
                    };
                    fields.push(text);
                }
            }
            if labels.show_bubble_size {
                if bubble_sizes.is_none() {
                    bubble_sizes = Some(
                        series
                            .bubble_size
                            .as_ref()
                            .map(logical_numeric_values)
                            .transpose()?
                            .map(|(_, values)| values.into_iter().collect::<BTreeMap<_, _>>())
                            .unwrap_or_default(),
                    );
                }
                if let Some(value) = bubble_sizes
                    .as_ref()
                    .and_then(|sizes| sizes.get(&logical_index))
                {
                    fields.push(format_axis_value(labels.number_format.as_ref(), *value)?);
                }
            }
            if fields.is_empty() {
                continue;
            }
            let separator = labels.separator.as_deref().unwrap_or(", ");
            let text = fields.join(separator);
            let origin = anchor.origin(labels.position);
            elements.push(PositionedElement::Text(shape_label(fonts, &text, origin)?));
        }
    }
    Ok(())
}

#[derive(Clone, Debug, Default)]
struct PointLabelOverride {
    index: Option<usize>,
    deleted: Option<bool>,
    number_format: Option<NumberFormat>,
    position: Option<DataLabelPosition>,
    separator: Option<String>,
    show_legend_key: Option<bool>,
    show_value: Option<bool>,
    show_category_name: Option<bool>,
    show_series_name: Option<bool>,
    show_percent: Option<bool>,
    show_bubble_size: Option<bool>,
}

impl PointLabelOverride {
    fn apply_to(&self, labels: &CT_DLbls) -> CT_DLbls {
        let mut effective = labels.clone();
        if let Some(value) = &self.number_format {
            effective.number_format = Some(value.clone());
        }
        if let Some(value) = self.position {
            effective.position = Some(value);
        }
        if let Some(value) = &self.separator {
            effective.separator = Some(value.clone());
        }
        if let Some(value) = self.show_legend_key {
            effective.show_legend_key = value;
        }
        if let Some(value) = self.show_value {
            effective.show_value = value;
        }
        if let Some(value) = self.show_category_name {
            effective.show_category_name = value;
        }
        if let Some(value) = self.show_series_name {
            effective.show_series_name = value;
        }
        if let Some(value) = self.show_percent {
            effective.show_percent = value;
        }
        if let Some(value) = self.show_bubble_size {
            effective.show_bubble_size = value;
        }
        effective
    }
}

fn point_label_overrides(labels: &CT_DLbls) -> Result<BTreeMap<usize, PointLabelOverride>> {
    let mut namespaces = chart_namespace_defaults();
    for (name, namespace) in &labels.namespace_declarations {
        let prefix = if name == "xmlns" {
            Vec::new()
        } else if let Some(prefix) = name.strip_prefix("xmlns:") {
            prefix.as_bytes().to_vec()
        } else {
            continue;
        };
        upsert_namespace_binding(&mut namespaces, prefix, namespace.clone());
    }
    let mut overrides = BTreeMap::new();
    for raw in labels.raw_children.at(0) {
        if chart_root_local(raw, &namespaces)?.as_deref() != Some(b"dLbl") {
            continue;
        }
        let point = parse_point_label_override(raw, &namespaces)?;
        let index = point
            .index
            .ok_or_else(|| ChartError::MissingElement("c:dLbl/c:idx".to_owned()))?;
        if overrides.insert(index, point).is_some() {
            return Err(ChartError::DuplicateElement(format!(
                "c:dLbl[c:idx={index}]"
            )));
        }
    }
    Ok(overrides)
}

fn parse_point_label_override(
    xml: &[u8],
    inherited: &NamespaceBindings,
) -> Result<PointLabelOverride> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut namespaces = None;
    let mut state = PointLabelOverride::default();
    let mut order = 0;
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if namespaces.is_none() => {
                if !matches_local_name(element.name().as_ref(), b"dLbl")
                    || !element_is_in_namespace(&element, C_NS, inherited)?
                {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                namespaces = Some(chart_bindings(inherited, &element)?);
            }
            Event::Start(element) => {
                let bindings = namespaces
                    .as_ref()
                    .ok_or_else(|| ChartError::UnexpectedElement(element_name(&element)))?;
                let name = chart_child_local(&element, bindings)?;
                let raw = capture_element(&mut reader, &element)?;
                parse_point_label_child(&mut state, name.as_deref(), &raw, bindings, &mut order)?;
            }
            Event::Empty(element) => {
                let bindings = namespaces
                    .as_ref()
                    .ok_or_else(|| ChartError::UnexpectedElement(element_name(&element)))?;
                let name = chart_child_local(&element, bindings)?;
                let raw = capture_empty_element(&element)?;
                parse_point_label_child(&mut state, name.as_deref(), &raw, bindings, &mut order)?;
            }
            Event::End(element) if matches_local_name(element.name().as_ref(), b"dLbl") => {
                if state.index.is_none() {
                    return Err(ChartError::MissingElement("c:dLbl/c:idx".to_owned()));
                }
                return Ok(state);
            }
            Event::Eof => return Err(missing_end("c:dLbl")),
            _ => {}
        }
        buffer.clear();
    }
}

fn parse_point_label_child(
    state: &mut PointLabelOverride,
    name: Option<&[u8]>,
    raw: &[u8],
    namespaces: &NamespaceBindings,
    order: &mut usize,
) -> Result<()> {
    let Some(name) = name else {
        return Ok(());
    };
    let rank = match name {
        b"idx" => 0,
        b"delete" => 1,
        b"layout" => 2,
        b"tx" => 3,
        b"numFmt" => 4,
        b"spPr" => 5,
        b"txPr" => 6,
        b"dLblPos" => 7,
        b"showLegendKey" => 8,
        b"showVal" => 9,
        b"showCatName" => 10,
        b"showSerName" => 11,
        b"showPercent" => 12,
        b"showBubbleSize" => 13,
        b"separator" => 14,
        b"showLeaderLines" => 15,
        b"leaderLines" => 16,
        b"extLst" => 17,
        _ => return Ok(()),
    };
    if rank < *order {
        return Err(ChartError::InvalidValue {
            element: "c:dLbl".to_owned(),
            value: format!("c:{} is out of schema order", String::from_utf8_lossy(name)),
        });
    }
    *order = rank;
    match name {
        b"idx" => {
            let (index, _) = parse_u32_scalar(raw, "idx")?;
            let index = usize::try_from(index).map_err(|_| ChartError::InvalidValue {
                element: "c:dLbl/c:idx".to_owned(),
                value: index.to_string(),
            })?;
            set_once(&mut state.index, index, "c:dLbl/c:idx")?;
        }
        b"delete" => set_once(
            &mut state.deleted,
            parse_bool_value(raw, "delete")?.0,
            "c:dLbl/c:delete",
        )?,
        b"numFmt" => set_once(
            &mut state.number_format,
            NumberFormat::from_xml(raw)?,
            "c:dLbl/c:numFmt",
        )?,
        b"dLblPos" => {
            let (value, _) = scalar_value(raw, "dLblPos")?;
            let value =
                value.ok_or_else(|| invalid_attribute("dLblPos", "val", "<missing>".to_owned()))?;
            let position = DataLabelPosition::parse(&value)
                .ok_or_else(|| invalid_attribute("dLblPos", "val", value))?;
            set_once(&mut state.position, position, "c:dLbl/c:dLblPos")?;
        }
        b"showLegendKey" => set_once(
            &mut state.show_legend_key,
            parse_bool_value(raw, "showLegendKey")?.0,
            "c:dLbl/c:showLegendKey",
        )?,
        b"showVal" => set_once(
            &mut state.show_value,
            parse_bool_value(raw, "showVal")?.0,
            "c:dLbl/c:showVal",
        )?,
        b"showCatName" => set_once(
            &mut state.show_category_name,
            parse_bool_value(raw, "showCatName")?.0,
            "c:dLbl/c:showCatName",
        )?,
        b"showSerName" => set_once(
            &mut state.show_series_name,
            parse_bool_value(raw, "showSerName")?.0,
            "c:dLbl/c:showSerName",
        )?,
        b"showPercent" => set_once(
            &mut state.show_percent,
            parse_bool_value(raw, "showPercent")?.0,
            "c:dLbl/c:showPercent",
        )?,
        b"showBubbleSize" => set_once(
            &mut state.show_bubble_size,
            parse_bool_value(raw, "showBubbleSize")?.0,
            "c:dLbl/c:showBubbleSize",
        )?,
        b"separator" => set_once(
            &mut state.separator,
            parse_text_element(raw, b"separator", namespaces)?.0,
            "c:dLbl/c:separator",
        )?,
        _ => {}
    }
    Ok(())
}

#[derive(Clone, Copy, Debug)]
struct LabelAnchor {
    center: Point,
    base: Point,
    end: Point,
    direction: Point,
}

impl LabelAnchor {
    const fn point(center: Point) -> Self {
        Self {
            center,
            base: center,
            end: center,
            direction: Point { x: 0.0, y: 0.0 },
        }
    }

    const fn segment(center: Point, base: Point, end: Point) -> Self {
        Self {
            center,
            base,
            end,
            direction: Point {
                x: end.x - base.x,
                y: end.y - base.y,
            },
        }
    }

    const fn directed_segment(center: Point, base: Point, end: Point, direction: Point) -> Self {
        Self {
            center,
            base,
            end,
            direction,
        }
    }

    fn origin(self, position: Option<DataLabelPosition>) -> Point {
        let mut origin = self.center;
        match position.unwrap_or(DataLabelPosition::BestFit) {
            DataLabelPosition::Bottom => origin.y += 8.0,
            DataLabelPosition::Top => origin.y -= 5.0,
            DataLabelPosition::Left => origin.x -= 8.0,
            DataLabelPosition::Right => origin.x += 8.0,
            DataLabelPosition::InsideBase => {
                origin = self.along_segment(self.base, 5.0, true).unwrap_or(Point {
                    x: origin.x,
                    y: origin.y + 8.0,
                });
            }
            DataLabelPosition::InsideEnd => {
                origin = self.along_segment(self.end, -5.0, true).unwrap_or(origin);
            }
            DataLabelPosition::OutsideEnd => {
                origin = self.along_segment(self.end, 5.0, false).unwrap_or(Point {
                    x: origin.x,
                    y: origin.y - 5.0,
                });
            }
            DataLabelPosition::BestFit | DataLabelPosition::Center => {}
        }
        origin
    }

    fn along_segment(self, origin: Point, distance: f64, clamp_inside: bool) -> Option<Point> {
        let dx = self.end.x - self.base.x;
        let dy = self.end.y - self.base.y;
        let length = dx.hypot(dy);
        let (dx, dy, direction_length) = if length.is_finite() && length > 0.0 {
            (dx, dy, length)
        } else {
            let direction_length = self.direction.x.hypot(self.direction.y);
            if !direction_length.is_finite() || direction_length == 0.0 {
                return None;
            }
            (self.direction.x, self.direction.y, direction_length)
        };
        let distance = if clamp_inside {
            distance.clamp(-length / 2.0, length / 2.0)
        } else {
            distance
        };
        Some(Point {
            x: origin.x + dx / direction_length * distance,
            y: origin.y + dy / direction_length * distance,
        })
    }
}

fn plot_label_anchors(
    plot: &Plot,
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
) -> Result<BTreeMap<(usize, usize), LabelAnchor>> {
    let mut anchors = BTreeMap::new();
    match plot {
        Plot::Bar {
            direction,
            grouping,
            gap_width,
            overlap,
            series,
            ..
        } => {
            for bar in bar_rectangles(
                *direction, *grouping, *gap_width, *overlap, series, bounds, options,
            )? {
                if !point_in_rect(bar.end, bounds) {
                    continue;
                }
                let visible_base = Point {
                    x: bar.base.x.clamp(bounds.x, bounds.x + bounds.width),
                    y: bar.base.y.clamp(bounds.y, bounds.y + bounds.height),
                };
                let visible_end = Point {
                    x: bar.end.x.clamp(bounds.x, bounds.x + bounds.width),
                    y: bar.end.y.clamp(bounds.y, bounds.y + bounds.height),
                };
                anchors.insert(
                    (bar.series_index, bar.logical_index),
                    LabelAnchor::directed_segment(
                        Point {
                            x: (visible_base.x + visible_end.x) / 2.0,
                            y: (visible_base.y + visible_end.y) / 2.0,
                        },
                        visible_base,
                        visible_end,
                        Point {
                            x: bar.end.x - bar.base.x,
                            y: bar.end.y - bar.base.y,
                        },
                    ),
                );
            }
        }
        Plot::Line {
            grouping, series, ..
        }
        | Plot::Area {
            grouping, series, ..
        } => {
            for (series_index, points) in
                category_label_points(*grouping, series, bounds, blanks, options)?
                    .into_iter()
                    .enumerate()
            {
                for (logical_index, point) in points {
                    anchors.insert((series_index, logical_index), LabelAnchor::point(point));
                }
            }
        }
        Plot::Scatter { series, .. } => {
            let (x_domain, y_domain) = scatter_domains(plot, blanks)?;
            let x_mapping = options.scatter_x.unwrap_or(AxisMapping {
                domain: x_domain,
                orientation: Orientation::MinMax,
                log_base: None,
            });
            let y_mapping = options.scatter_y.unwrap_or(AxisMapping {
                domain: y_domain,
                orientation: Orientation::MinMax,
                log_base: None,
            });
            for (series_index, series) in series.iter().enumerate() {
                let indexed = matched_scatter_points(series)?;
                let points = scatter_points(
                    &indexed,
                    (x_mapping.domain, x_mapping.orientation, x_mapping.log_base),
                    (y_mapping.domain, y_mapping.orientation, y_mapping.log_base),
                    bounds,
                )?;
                for ((logical_index, _, _), point) in indexed.into_iter().zip(points) {
                    anchors.insert((series_index, logical_index), LabelAnchor::point(point));
                }
            }
        }
        Plot::Radar { series, .. } => {
            let center = Point {
                x: bounds.x + bounds.width / 2.0,
                y: bounds.y + bounds.height / 2.0,
            };
            let category_count = series_category_count(series)?;
            for (series_index, points) in radar_series_points(series, bounds, options)?
                .into_iter()
                .enumerate()
            {
                for (logical_index, point) in points {
                    let spoke = radial_point(
                        center,
                        1.0,
                        oriented_category_index(
                            logical_index,
                            category_count,
                            options.category_orientation,
                        ),
                        category_count,
                    );
                    anchors.insert(
                        (series_index, logical_index),
                        LabelAnchor::directed_segment(
                            point,
                            center,
                            point,
                            Point {
                                x: spoke.x - center.x,
                                y: spoke.y - center.y,
                            },
                        ),
                    );
                }
            }
        }
        Plot::Pie {
            first_slice_angle,
            series,
            ..
        } => {
            for slice in pie_slices(*first_slice_angle, None, series, bounds)? {
                anchors.insert(
                    (slice.series_index, slice.logical_index),
                    LabelAnchor::segment(slice.anchor, slice.base, slice.end),
                );
            }
        }
        Plot::Doughnut {
            first_slice_angle,
            hole_size,
            series,
            ..
        } => {
            for slice in pie_slices(*first_slice_angle, Some(*hole_size), series, bounds)? {
                anchors.insert(
                    (slice.series_index, slice.logical_index),
                    LabelAnchor::segment(slice.anchor, slice.base, slice.end),
                );
            }
        }
    }
    anchors.retain(|_, anchor| point_in_rect(anchor.end, bounds));
    Ok(anchors)
}

fn category_label_points(
    grouping: Grouping,
    series: &[Series],
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
) -> Result<Vec<Vec<(usize, Point)>>> {
    validate_series_values(series)?;
    let logical_series = logical_series_values(series)?;
    let category_count = series_category_count(series)?;
    let calculated_series = if blanks == DispBlanksAs::Zero {
        zero_filled_series(&logical_series, category_count)
    } else {
        logical_series.clone()
    };
    let layers = stacked_series_bounds(
        &calculated_series,
        grouping != Grouping::Standard,
        grouping == Grouping::PercentStacked,
    )?;
    let domain = options
        .value
        .map(|mapping| mapping.domain)
        .unwrap_or(domain_from_layers(&layers)?);
    let value_orientation = options
        .value
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let value_log_base = options.value.and_then(|mapping| mapping.log_base);
    let mut point_series = Vec::with_capacity(layers.len());
    for (series_index, layer) in layers.iter().enumerate() {
        let present: BTreeSet<_> = logical_series[series_index]
            .1
            .iter()
            .map(|(index, _)| *index)
            .collect();
        let indexed: Vec<_> = layer
            .iter()
            .filter(|(index, _, _)| present.contains(index))
            .map(|(index, _, upper)| (*index, *upper))
            .collect();
        let points = category_points(
            &indexed,
            category_count,
            domain,
            bounds,
            options.category_orientation,
            value_orientation,
            value_log_base,
        )?;
        point_series.push(
            indexed
                .into_iter()
                .map(|(index, _)| index)
                .zip(points)
                .collect(),
        );
    }
    Ok(point_series)
}

fn point_in_rect(point: Point, bounds: Rect) -> bool {
    const EPSILON: f64 = 1.0e-9;
    point.x >= bounds.x - EPSILON
        && point.x <= bounds.x + bounds.width + EPSILON
        && point.y >= bounds.y - EPSILON
        && point.y <= bounds.y + bounds.height + EPSILON
}

fn resolve_series_colours(
    plot: &Plot,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
) -> Result<Vec<Color>> {
    let refs: Vec<&Series> = plot_series(plot).iter().collect();
    resolve_series_colours_for_slice(&refs, theme, color_map)
}

fn resolve_series_colours_for_slice(
    series_list: &[&Series],
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
) -> Result<Vec<Color>> {
    let lookup = theme_colour_lookup(theme);
    series_list
        .iter()
        .enumerate()
        .map(|(index, series)| {
            if let Some(properties) = series.sp_pr.as_ref() {
                if let Some(fill) = properties.fill.as_ref() {
                    return resolve_series_paint(fill, index, "fill", theme, color_map, &lookup);
                }
                if let Some(fill) = properties.line.as_ref().and_then(|line| line.fill.as_ref()) {
                    return resolve_series_paint(fill, index, "line", theme, color_map, &lookup);
                }
            }
            resolve_series_accent(index, theme, color_map, &lookup)
        })
        .collect()
}

fn resolve_series_paint(
    fill: &Fill,
    series_index: usize,
    source: &str,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    lookup: &[(&str, RgbColor)],
) -> Result<Color> {
    match fill {
        Fill::NoFill(_) => Ok(Color {
            r: 0.0,
            g: 0.0,
            b: 0.0,
            a: 0.0,
        }),
        Fill::Solid(solid) => {
            let choice = solid
                .color
                .as_ref()
                .ok_or_else(|| ChartError::InvalidValue {
                    element: format!("c:ser[{series_index}] direct {source} paint"),
                    value: "solid fill has no colour choice".to_owned(),
                })?;
            resolve_direct_chart_colour(choice, theme, color_map, lookup, || {
                format!("c:ser[{series_index}] direct {source} paint")
            })
        }
        Fill::Gradient(_) => unsupported_series_paint(series_index, source, "gradient"),
        Fill::Pattern(_) => unsupported_series_paint(series_index, source, "pattern"),
        Fill::Blip(_) => unsupported_series_paint(series_index, source, "picture"),
    }
}

fn resolve_direct_chart_colour(
    choice: &ColorChoice,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    lookup: &[(&str, RgbColor)],
    element: impl FnOnce() -> String,
) -> Result<Color> {
    let ColorChoice::Scheme {
        value, transforms, ..
    } = choice
    else {
        return resolve_chart_colour(choice, color_map, lookup, element);
    };
    let theme_slot =
        mapped_theme_slot(value, color_map).ok_or_else(|| ChartError::InvalidValue {
            element: element(),
            value: format!("no concrete theme slot is available for scheme colour {value}"),
        })?;
    let theme_choice = theme.theme_elements.color_scheme.color(theme_slot);
    let base = concrete_theme_colour(theme_choice).ok_or_else(|| ChartError::InvalidValue {
        element: format!("a:clrScheme/a:{}", theme_slot.as_str()),
        value: "selected theme slot has no concrete sRGB or system fallback colour".to_owned(),
    })?;
    let mut combined = theme_choice.transforms().to_vec();
    combined.extend_from_slice(transforms);
    Ok(resolved_layout_colour(apply_color_transforms(
        base, &combined,
    )))
}

fn mapped_theme_slot(value: &str, color_map: &ColorMap) -> Option<ThemeColorSlot> {
    let mapped = match value {
        "bg1" => color_map.theme_slot(ColorMapSlot::Background1),
        "tx1" => color_map.theme_slot(ColorMapSlot::Text1),
        "bg2" => color_map.theme_slot(ColorMapSlot::Background2),
        "tx2" => color_map.theme_slot(ColorMapSlot::Text2),
        "accent1" => color_map.theme_slot(ColorMapSlot::Accent1),
        "accent2" => color_map.theme_slot(ColorMapSlot::Accent2),
        "accent3" => color_map.theme_slot(ColorMapSlot::Accent3),
        "accent4" => color_map.theme_slot(ColorMapSlot::Accent4),
        "accent5" => color_map.theme_slot(ColorMapSlot::Accent5),
        "accent6" => color_map.theme_slot(ColorMapSlot::Accent6),
        "hlink" => color_map.theme_slot(ColorMapSlot::Hyperlink),
        "folHlink" => color_map.theme_slot(ColorMapSlot::FollowedHyperlink),
        "dk1" => ThemeColorSlot::Dark1,
        "lt1" => ThemeColorSlot::Light1,
        "dk2" => ThemeColorSlot::Dark2,
        "lt2" => ThemeColorSlot::Light2,
        _ => return None,
    };
    Some(mapped)
}

fn unsupported_series_paint(series_index: usize, source: &str, kind: &str) -> Result<Color> {
    Err(ChartError::InvalidValue {
        element: format!("c:ser[{series_index}] direct {source} paint"),
        value: format!("unsupported {kind} paint"),
    })
}

fn resolve_series_accent(
    series_index: usize,
    theme: &CT_OfficeStyleSheet,
    color_map: &ColorMap,
    lookup: &[(&str, RgbColor)],
) -> Result<Color> {
    const ACCENTS: [ColorMapSlot; 6] = [
        ColorMapSlot::Accent1,
        ColorMapSlot::Accent2,
        ColorMapSlot::Accent3,
        ColorMapSlot::Accent4,
        ColorMapSlot::Accent5,
        ColorMapSlot::Accent6,
    ];
    let semantic_slot = ACCENTS[series_index % ACCENTS.len()];
    let theme_slot = color_map.theme_slot(semantic_slot);
    let choice = theme.theme_elements.color_scheme.color(theme_slot);
    resolve_chart_colour(choice, color_map, lookup, || {
        format!("c:ser[{series_index}] theme accent")
    })
}

fn resolve_chart_colour(
    choice: &ColorChoice,
    color_map: &ColorMap,
    lookup: &[(&str, RgbColor)],
    element: impl FnOnce() -> String,
) -> Result<Color> {
    resolve_color(choice, color_map, lookup)
        .map(resolved_layout_colour)
        .map_err(|error| ChartError::InvalidValue {
            element: element(),
            value: error.to_string(),
        })
}

fn theme_colour_lookup(theme: &CT_OfficeStyleSheet) -> Vec<(&'static str, RgbColor)> {
    theme
        .theme_elements
        .color_scheme
        .iter()
        .filter_map(|(slot, choice)| {
            concrete_theme_colour(choice).map(|colour| (slot.as_str(), colour))
        })
        .collect()
}

fn concrete_theme_colour(choice: &ColorChoice) -> Option<RgbColor> {
    match choice {
        ColorChoice::Srgb { value, .. } => Some(*value),
        ColorChoice::System { last_color, .. } => *last_color,
        ColorChoice::Scheme { .. } | ColorChoice::Preset { .. } => None,
    }
}

fn resolved_layout_colour(colour: ResolvedColor) -> Color {
    Color {
        r: f64::from(colour.red) / 255.0,
        g: f64::from(colour.green) / 255.0,
        b: f64::from(colour.blue) / 255.0,
        a: f64::from(colour.alpha) / 255.0,
    }
}

struct LegendLayout {
    plot: Rect,
    labels: Vec<GlyphRun>,
    keys: Vec<Rect>,
}

fn layout_legend(
    chart: &CT_Chart,
    plot: &Plot,
    bounds: Rect,
    fonts: &mut FontManager,
) -> Result<LegendLayout> {
    let refs: Vec<&Series> = plot_series(plot).iter().collect();
    layout_legend_for_series(chart, &refs, bounds, fonts)
}

fn layout_legend_for_series(
    chart: &CT_Chart,
    series_list: &[&Series],
    bounds: Rect,
    fonts: &mut FontManager,
) -> Result<LegendLayout> {
    let full_plot = geometry_plot_bounds(bounds)?;
    let Some(legend) = &chart.legend else {
        return Ok(LegendLayout {
            plot: full_plot,
            labels: Vec::new(),
            keys: Vec::new(),
        });
    };
    let settings = legend.settings;
    let horizontal = matches!(
        settings.position,
        LegendPosition::Top | LegendPosition::Bottom
    );
    if series_list.len() > MAX_CATEGORY_ANNOTATIONS {
        return Err(invalid_authoring_value("legend entry limit"));
    }
    let mut labels = series_list
        .iter()
        .enumerate()
        .map(|(index, series)| {
            shape_label(fonts, &series_name(series, index), Point { x: 0.0, y: 0.0 })
        })
        .collect::<Result<Vec<_>>>()?;
    let available = if settings.overlay { full_plot } else { bounds };
    let capacity = available.width - 12.0;
    // Frozen native Word/PowerPoint 9 point legend controls qualify these
    // nominal-font metrics within 1 point and the unchanged cropped paint gate.
    let row_height = labels.first().map_or(0.0, |label| label.font_size * 1.875);
    let mut positions = Vec::with_capacity(labels.len());
    let mut width: f64 = 0.0;
    let mut x = 0.0;
    let mut y = 0.0;
    for label in &labels {
        let entry_width = label.advances.iter().sum::<f64>() + label.font_size * 7.0 / 9.0 + 4.0;
        if !entry_width.is_finite() || entry_width > capacity {
            return Err(invalid_authoring_value("legend label exceeds chart width"));
        }
        if horizontal && x > 0.0 && x + entry_width > capacity {
            x = 0.0;
            y += row_height;
        }
        positions.push(Point { x, y });
        width = width.max(x + entry_width);
        if horizontal {
            x += entry_width + 4.0;
        } else {
            y += row_height;
        }
    }
    let height = if labels.is_empty() {
        0.0
    } else if horizontal {
        y + row_height
    } else {
        y
    };
    if height > available.height - 12.0 {
        return Err(invalid_authoring_value(
            "legend entries exceed chart height",
        ));
    }
    let mut content = bounds;
    if !settings.overlay && !labels.is_empty() {
        match settings.position {
            LegendPosition::Right | LegendPosition::TopRight => content.width -= width + 10.0,
            LegendPosition::Left => {
                content.x += width + 10.0;
                content.width -= width + 10.0;
            }
            LegendPosition::Top => {
                content.y += height + 10.0;
                content.height -= height + 10.0;
            }
            LegendPosition::Bottom => content.height -= height + 10.0,
        }
    }
    let plot_bounds = geometry_plot_bounds(content)?;
    let area = if settings.overlay {
        plot_bounds
    } else {
        bounds
    };
    let origin = match settings.position {
        LegendPosition::Right => Point {
            x: area.x + area.width - width - 6.0,
            y: area.y + (area.height - height) / 2.0,
        },
        LegendPosition::TopRight => Point {
            x: area.x + area.width - width - 6.0,
            y: area.y + 6.0,
        },
        LegendPosition::Left => Point {
            x: area.x + 6.0,
            y: area.y + (area.height - height) / 2.0,
        },
        LegendPosition::Top => Point {
            x: area.x + (area.width - width) / 2.0,
            y: area.y + 6.0,
        },
        LegendPosition::Bottom => Point {
            x: area.x + (area.width - width) / 2.0,
            y: area.y + area.height - height - 6.0,
        },
    };
    let mut keys = Vec::with_capacity(labels.len());
    for (label, offset) in labels.iter_mut().zip(positions) {
        let x = origin.x + offset.x;
        let y = origin.y + offset.y;
        keys.push(Rect {
            x,
            y: y + (row_height - label.font_size * 5.0 / 9.0) / 2.0,
            width: label.font_size * 5.0 / 9.0,
            height: label.font_size * 5.0 / 9.0,
        });
        label.origin = Point {
            x: x + label.font_size * 7.0 / 9.0,
            y: y + label.font_size * 7.0 / 6.0,
        };
    }
    Ok(LegendLayout {
        plot: plot_bounds,
        labels,
        keys,
    })
}

fn render_legend(
    layout: LegendLayout,
    series_colours: &[Color],
    paths: &mut Vec<PositionedElement>,
    labels: &mut Vec<PositionedElement>,
) {
    for (key, colour) in layout.keys.into_iter().zip(series_colours) {
        paths.push(filled_path(Path::rect(key), *colour));
    }
    labels.extend(layout.labels.into_iter().map(PositionedElement::Text));
}

fn validate_geometry_coordinates(elements: &[PositionedElement]) -> Result<()> {
    fn finite_point(point: Point) -> bool {
        point.x.is_finite() && point.y.is_finite()
    }

    for element in elements {
        match element {
            PositionedElement::Path(path) => {
                for command in &path.path.commands {
                    let finite = match command {
                        PathCommand::MoveTo(point) | PathCommand::LineTo(point) => {
                            finite_point(*point)
                        }
                        PathCommand::CurveTo { c1, c2, to } => {
                            finite_point(*c1) && finite_point(*c2) && finite_point(*to)
                        }
                        PathCommand::Close => true,
                    };
                    if !finite {
                        return Err(ChartError::InvalidValue {
                            element: "chart geometry coordinate".to_owned(),
                            value: "generated path contains a nonfinite point".to_owned(),
                        });
                    }
                }
            }
            PositionedElement::Group(group) => validate_geometry_coordinates(&group.children)?,
            _ => {}
        }
    }
    Ok(())
}

fn render_plot_geometry(
    plot: &Plot,
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    match plot {
        Plot::Bar {
            direction,
            grouping,
            gap_width,
            overlap,
            series,
            ..
        } => render_bar_geometry(
            *direction,
            *grouping,
            *gap_width,
            *overlap,
            series,
            bounds,
            options,
            series_colours,
        ),
        Plot::Line {
            grouping,
            marker,
            series,
            ..
        } => render_line_geometry(
            *grouping,
            *marker,
            series,
            bounds,
            blanks,
            options,
            series_colours,
        ),
        Plot::Pie {
            first_slice_angle,
            series,
            ..
        } => render_pie_geometry(*first_slice_angle, None, series, bounds, series_colours),
        Plot::Doughnut {
            first_slice_angle,
            hole_size,
            series,
            ..
        } => render_pie_geometry(
            *first_slice_angle,
            Some(*hole_size),
            series,
            bounds,
            series_colours,
        ),
        Plot::Area {
            grouping, series, ..
        } => render_area_geometry(*grouping, series, bounds, blanks, options, series_colours),
        Plot::Scatter { style, series, .. } => {
            render_scatter_geometry(*style, series, bounds, blanks, options, series_colours)
        }
        Plot::Radar { style, series, .. } => {
            render_radar_geometry(*style, series, bounds, options, series_colours)
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn render_bar_geometry(
    direction: BarDirection,
    grouping: BarGrouping,
    gap_width: u16,
    overlap: i8,
    series: &[Series],
    bounds: Rect,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    let bars = bar_rectangles(
        direction, grouping, gap_width, overlap, series, bounds, options,
    )?;
    bars.into_iter()
        .map(|bar| {
            Ok(filled_path(
                Path::rect(bar.rect),
                series_colour(series_colours, bar.series_index)?,
            ))
        })
        .collect()
}

#[derive(Clone, Copy, Debug)]
struct BarRectangle {
    series_index: usize,
    logical_index: usize,
    rect: Rect,
    base: Point,
    end: Point,
}

fn bar_rectangles(
    direction: BarDirection,
    grouping: BarGrouping,
    gap_width: u16,
    overlap: i8,
    series: &[Series],
    bounds: Rect,
    options: GeometryOptions,
) -> Result<Vec<BarRectangle>> {
    validate_series_values(series)?;
    let logical_series = logical_series_values(series)?;
    let category_count = series_category_count(series)?;
    let stacked = matches!(grouping, BarGrouping::Stacked | BarGrouping::PercentStacked);
    let percent = grouping == BarGrouping::PercentStacked;
    let layers = stacked_series_bounds(&logical_series, stacked, percent)?;
    let domain = options
        .value
        .map(|mapping| mapping.domain)
        .unwrap_or(domain_from_layers(&layers)?);
    let value_orientation = options
        .value
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let value_log_base = options.value.and_then(|mapping| mapping.log_base);
    let category_extent = if direction == BarDirection::Column {
        bounds.width
    } else {
        bounds.height
    };
    let slot = category_extent / category_count as f64;
    let cluster_extent = slot * 100.0 / (100.0 + f64::from(gap_width));
    let bars_per_cluster = if stacked { 1 } else { series.len() };
    let overlap_fraction = if stacked {
        0.0
    } else {
        f64::from(overlap) / 100.0
    };
    let divisor =
        bars_per_cluster as f64 - (bars_per_cluster.saturating_sub(1)) as f64 * overlap_fraction;
    let bar_extent = cluster_extent / divisor;
    let advance = bar_extent * (1.0 - overlap_fraction);
    let mut bars = Vec::new();
    for (series_index, layer) in layers.iter().enumerate() {
        for &(logical_index, start, end) in layer {
            let category = oriented_category_index(
                logical_index,
                category_count,
                options.category_orientation,
            );
            let cluster_start = category as f64 / category_count as f64 * category_extent
                + (slot - cluster_extent) / 2.0;
            let category_start = if stacked {
                cluster_start
            } else {
                cluster_start + series_index as f64 * advance
            };
            let clamped_start = if value_log_base.is_some() && start <= 0.0 {
                domain.min
            } else {
                start
            };
            let (rect, base, end) = if direction == BarDirection::Column {
                let y0 = map_y_scaled(
                    clamped_start,
                    domain,
                    bounds,
                    value_orientation,
                    value_log_base,
                )?;
                let y1 = map_y_scaled(end, domain, bounds, value_orientation, value_log_base)?;
                let center_x = bounds.x + category_start + bar_extent / 2.0;
                (
                    Rect {
                        x: bounds.x + category_start,
                        y: y0.min(y1),
                        width: bar_extent,
                        height: (y1 - y0).abs(),
                    },
                    Point { x: center_x, y: y0 },
                    Point { x: center_x, y: y1 },
                )
            } else {
                let x0 = map_x_scaled(
                    clamped_start,
                    domain,
                    bounds,
                    value_orientation,
                    value_log_base,
                )?;
                let x1 = map_x_scaled(end, domain, bounds, value_orientation, value_log_base)?;
                let center_y = bounds.y + category_start + bar_extent / 2.0;
                (
                    Rect {
                        x: x0.min(x1),
                        y: bounds.y + category_start,
                        width: (x1 - x0).abs(),
                        height: bar_extent,
                    },
                    Point { x: x0, y: center_y },
                    Point { x: x1, y: center_y },
                )
            };
            bars.push(BarRectangle {
                series_index,
                logical_index,
                rect,
                base,
                end,
            });
        }
    }
    Ok(bars)
}

fn render_line_geometry(
    grouping: Grouping,
    marker: bool,
    series: &[Series],
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    validate_series_values(series)?;
    let logical_series = logical_series_values(series)?;
    let category_count = series_category_count(series)?;
    let calculated_series = if blanks == DispBlanksAs::Zero {
        zero_filled_series(&logical_series, category_count)
    } else {
        logical_series.clone()
    };
    let stacked = grouping != Grouping::Standard;
    let percent = grouping == Grouping::PercentStacked;
    let layers = stacked_series_bounds(&calculated_series, stacked, percent)?;
    let domain = options
        .value
        .map(|mapping| mapping.domain)
        .unwrap_or(domain_from_layers(&layers)?);
    let value_orientation = options
        .value
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let value_log_base = options.value.and_then(|mapping| mapping.log_base);
    let mut elements = Vec::new();
    for (series_index, layer) in layers.iter().enumerate() {
        let colour = series_colour(series_colours, series_index)?;
        let indexed: Vec<_> = layer
            .iter()
            .map(|(index, _, upper)| (*index, *upper))
            .collect();
        let indexes: Vec<_> = indexed.iter().map(|(index, _)| *index).collect();
        for (start, end) in contiguous_ranges(&indexes, blanks) {
            let points = category_points(
                &indexed[start..end],
                category_count,
                domain,
                bounds,
                options.category_orientation,
                value_orientation,
                value_log_base,
            )?;
            elements.push(stroked_series_path(
                polyline_path(&points, false),
                colour,
                series[series_index].sp_pr.as_ref(),
            ));
        }
        let series_marker = series[series_index].marker.as_ref();
        let draw_series_marker = match series_marker {
            Some(m) => m.symbol != MarkerSymbol::None,
            None => marker,
        };
        if draw_series_marker {
            let present: BTreeSet<_> = logical_series[series_index]
                .1
                .iter()
                .map(|(index, _)| *index)
                .collect();
            let marker_values: Vec<_> = indexed
                .iter()
                .copied()
                .filter(|(index, _)| present.contains(index))
                .collect();
            let marker_points = category_points(
                &marker_values,
                category_count,
                domain,
                bounds,
                options.category_orientation,
                value_orientation,
                value_log_base,
            )?;
            let marker_colour = series_marker
                .and_then(|m| m.color)
                .map(rgb_to_layout_color)
                .unwrap_or(colour);
            push_markers(&mut elements, &marker_points, marker_colour);
        }
    }
    Ok(elements)
}

fn render_area_geometry(
    grouping: Grouping,
    series: &[Series],
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    validate_series_values(series)?;
    let logical_series = logical_series_values(series)?;
    let category_count = series_category_count(series)?;
    let calculated_series = if blanks == DispBlanksAs::Zero {
        zero_filled_series(&logical_series, category_count)
    } else {
        logical_series
    };
    let stacked = grouping != Grouping::Standard;
    let percent = grouping == Grouping::PercentStacked;
    let layers = stacked_series_bounds(&calculated_series, stacked, percent)?;
    let domain = options
        .value
        .map(|mapping| mapping.domain)
        .unwrap_or(domain_from_layers(&layers)?);
    let value_orientation = options
        .value
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let value_log_base = options.value.and_then(|mapping| mapping.log_base);
    let mut elements = Vec::new();
    for (series_index, layer) in layers.iter().enumerate() {
        let colour = series_colour(series_colours, series_index)?;
        let indexes: Vec<_> = layer.iter().map(|(index, _, _)| *index).collect();
        for (start, end) in contiguous_ranges(&indexes, blanks) {
            let segment = &layer[start..end];
            let top_values: Vec<_> = segment
                .iter()
                .map(|(index, _, upper)| (*index, *upper))
                .collect();
            let lower_values: Vec<_> = segment
                .iter()
                .map(|(index, lower, _)| {
                    let clamped = if value_log_base.is_some() && *lower <= 0.0 {
                        domain.min
                    } else {
                        *lower
                    };
                    (*index, clamped)
                })
                .collect();
            let top = category_points(
                &top_values,
                category_count,
                domain,
                bounds,
                options.category_orientation,
                value_orientation,
                value_log_base,
            )?;
            let mut bottom = category_points(
                &lower_values,
                category_count,
                domain,
                bounds,
                options.category_orientation,
                value_orientation,
                value_log_base,
            )?;
            bottom.reverse();
            let mut commands = Vec::with_capacity(top.len() + bottom.len() + 2);
            commands.push(PathCommand::MoveTo(top[0]));
            commands.extend(top.iter().skip(1).copied().map(PathCommand::LineTo));
            commands.extend(bottom.into_iter().map(PathCommand::LineTo));
            commands.push(PathCommand::Close);
            elements.push(filled_and_stroked_path(
                Path {
                    commands,
                    fill_rule: FillRule::NonZero,
                },
                colour,
            ));
        }
    }
    Ok(elements)
}

fn render_scatter_geometry(
    style: ScatterStyle,
    series: &[Series],
    bounds: Rect,
    blanks: DispBlanksAs,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    validate_series_values(series)?;
    let mut paired_series = Vec::with_capacity(series.len());
    let mut marker_series = Vec::with_capacity(series.len());
    let mut all_x = Vec::new();
    let mut all_y = Vec::new();
    for item in series {
        let markers = matched_scatter_points(item)?;
        let paired = scatter_render_points(item, blanks)?;
        all_x.extend(paired.iter().map(|(_, x, _)| *x));
        all_y.extend(paired.iter().map(|(_, _, y)| *y));
        paired_series.push(paired);
        marker_series.push(markers);
    }
    let x_domain = options
        .scatter_x
        .map(|mapping| mapping.domain)
        .unwrap_or(data_domain(&all_x, false)?);
    let y_domain = options
        .scatter_y
        .map(|mapping| mapping.domain)
        .unwrap_or(data_domain(&all_y, false)?);
    let x_orientation = options
        .scatter_x
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let y_orientation = options
        .scatter_y
        .map(|mapping| mapping.orientation)
        .unwrap_or(Orientation::MinMax);
    let x_log_base = options.scatter_x.and_then(|mapping| mapping.log_base);
    let y_log_base = options.scatter_y.and_then(|mapping| mapping.log_base);
    let draw_line = matches!(
        style,
        ScatterStyle::Line
            | ScatterStyle::LineMarker
            | ScatterStyle::Smooth
            | ScatterStyle::SmoothMarker
    );
    let draw_marker = matches!(
        style,
        ScatterStyle::Marker | ScatterStyle::LineMarker | ScatterStyle::SmoothMarker
    );
    let mut elements = Vec::new();
    for (series_index, paired) in paired_series.iter().enumerate() {
        let colour = series_colour(series_colours, series_index)?;
        if draw_line {
            let indexes: Vec<_> = paired.iter().map(|(index, _, _)| *index).collect();
            for (start, end) in contiguous_ranges(&indexes, blanks) {
                let points = scatter_points(
                    &paired[start..end],
                    (x_domain, x_orientation, x_log_base),
                    (y_domain, y_orientation, y_log_base),
                    bounds,
                )?;
                elements.push(stroked_series_path(
                    polyline_path(&points, false),
                    colour,
                    series[series_index].sp_pr.as_ref(),
                ));
            }
        }
        let series_marker = series[series_index].marker.as_ref();
        let draw_series_marker = match series_marker {
            Some(m) => m.symbol != MarkerSymbol::None,
            None => draw_marker,
        };
        if draw_series_marker {
            let marker_points = scatter_points(
                &marker_series[series_index],
                (x_domain, x_orientation, x_log_base),
                (y_domain, y_orientation, y_log_base),
                bounds,
            )?;
            let marker_colour = series_marker
                .and_then(|m| m.color)
                .map(rgb_to_layout_color)
                .unwrap_or(colour);
            push_markers(&mut elements, &marker_points, marker_colour);
        }
    }
    Ok(elements)
}

type ScatterPoint = (usize, f64, f64);

struct ScatterPointMaps {
    x_count: usize,
    y_count: usize,
    x_by_index: BTreeMap<usize, f64>,
    y_by_index: BTreeMap<usize, f64>,
}

fn scatter_point_maps(series: &Series) -> Result<ScatterPointMaps> {
    let Some(AxisData::Numeric(x_values)) = &series.categories else {
        return Err(ChartError::InvalidValue {
            element: "c:xVal".to_owned(),
            value: "scatter series requires numeric cached x values".to_owned(),
        });
    };
    validate_finite(&x_values.values, "c:xVal/c:numCache")?;
    let (x_count, x_points) = logical_numeric_values(x_values)?;
    let (y_count, y_points) = logical_numeric_values(&series.values)?;
    Ok(ScatterPointMaps {
        x_count,
        y_count,
        x_by_index: x_points.into_iter().collect(),
        y_by_index: y_points.into_iter().collect(),
    })
}

fn matched_scatter_points(series: &Series) -> Result<Vec<ScatterPoint>> {
    let points = scatter_point_maps(series)?;
    Ok(points
        .y_by_index
        .iter()
        .filter_map(|(index, y)| points.x_by_index.get(index).map(|x| (*index, *x, *y)))
        .collect())
}

fn scatter_render_points(series: &Series, blanks: DispBlanksAs) -> Result<Vec<ScatterPoint>> {
    let points = scatter_point_maps(series)?;
    if blanks != DispBlanksAs::Zero {
        return Ok(points
            .y_by_index
            .iter()
            .filter_map(|(index, y)| points.x_by_index.get(index).map(|x| (*index, *x, *y)))
            .collect());
    }
    let count = points.x_count.max(points.y_count);
    let present = points
        .x_by_index
        .keys()
        .chain(points.y_by_index.keys())
        .copied()
        .collect();
    Ok(zero_control_indexes(count, &present)
        .into_iter()
        .map(|index| {
            (
                index,
                points.x_by_index.get(&index).copied().unwrap_or(0.0),
                points.y_by_index.get(&index).copied().unwrap_or(0.0),
            )
        })
        .collect())
}

fn scatter_points(
    values: &[(usize, f64, f64)],
    x_axis: (Domain, Orientation, Option<f64>),
    y_axis: (Domain, Orientation, Option<f64>),
    bounds: Rect,
) -> Result<Vec<Point>> {
    values
        .iter()
        .map(|(_, x, y)| {
            Ok(Point {
                x: map_x_scaled(*x, x_axis.0, bounds, x_axis.1, x_axis.2)?,
                y: map_y_scaled(*y, y_axis.0, bounds, y_axis.1, y_axis.2)?,
            })
        })
        .collect()
}

fn render_radar_geometry(
    style: RadarStyle,
    series: &[Series],
    bounds: Rect,
    options: GeometryOptions,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    let point_series = radar_series_points(series, bounds, options)?;
    let mut elements = Vec::new();
    for (series_index, points) in point_series.iter().enumerate() {
        let colour = series_colour(series_colours, series_index)?;
        let plain_points: Vec<_> = points.iter().map(|(_, point)| *point).collect();
        if plain_points.is_empty() {
            continue;
        }
        let path = polyline_path(&plain_points, true);
        if style == RadarStyle::Filled {
            elements.push(filled_and_stroked_path(path, colour));
        } else {
            elements.push(stroked_path(path, colour));
        }
        if style == RadarStyle::Marker {
            push_markers(&mut elements, &plain_points, colour);
        }
    }
    Ok(elements)
}

fn radar_series_points(
    series: &[Series],
    bounds: Rect,
    options: GeometryOptions,
) -> Result<Vec<Vec<(usize, Point)>>> {
    validate_series_values(series)?;
    let logical_series = logical_series_values(series)?;
    let category_count = series_category_count(series)?;
    let values = logical_series
        .iter()
        .flat_map(|(_, points)| points.iter().map(|(_, value)| *value))
        .collect::<Vec<_>>();
    let mapping = options.value.unwrap_or(AxisMapping {
        domain: data_domain(&values, true)?,
        orientation: Orientation::MinMax,
        log_base: None,
    });
    let center = Point {
        x: bounds.x + bounds.width / 2.0,
        y: bounds.y + bounds.height / 2.0,
    };
    let radius = bounds.width.min(bounds.height) / 2.0;
    let mut point_series = Vec::with_capacity(logical_series.len());
    for (_, logical) in &logical_series {
        let mut points = Vec::with_capacity(logical.len());
        for (category, value) in logical {
            if *value < mapping.domain.min || *value > mapping.domain.max {
                continue;
            }
            points.push((
                *category,
                radial_point(
                    center,
                    normalized_value_oriented(*value, mapping.domain, mapping.orientation)?
                        * radius,
                    oriented_category_index(
                        *category,
                        category_count,
                        options.category_orientation,
                    ),
                    category_count,
                ),
            ));
        }
        point_series.push(points);
    }
    Ok(point_series)
}

fn render_pie_geometry(
    first_slice_angle: u16,
    hole_size: Option<u8>,
    series: &[Series],
    bounds: Rect,
    series_colours: &[Color],
) -> Result<Vec<PositionedElement>> {
    pie_slices(first_slice_angle, hole_size, series, bounds)?
        .into_iter()
        .map(|slice| {
            Ok(filled_path(
                slice.path,
                series_colour(series_colours, slice.series_index)?,
            ))
        })
        .collect()
}

struct PieSliceGeometry {
    series_index: usize,
    logical_index: usize,
    path: Path,
    anchor: Point,
    base: Point,
    end: Point,
}

fn pie_slices(
    first_slice_angle: u16,
    hole_size: Option<u8>,
    series: &[Series],
    bounds: Rect,
) -> Result<Vec<PieSliceGeometry>> {
    validate_series_values(series)?;
    let center = Point {
        x: bounds.x + bounds.width / 2.0,
        y: bounds.y + bounds.height / 2.0,
    };
    let radius = bounds.width.min(bounds.height) / 2.0;
    let mut elements = Vec::new();
    for (series_index, item) in series.iter().enumerate() {
        let (_, logical) = logical_numeric_values(&item.values)?;
        let total = logical
            .iter()
            .map(|(_, value)| *value)
            .filter(|value| *value > 0.0)
            .try_fold(0.0, |total, value| {
                checked_geometry_sum(total, value, "pie value total")
            })?;
        if total <= 0.0 {
            continue;
        }
        let mut angle = f64::from(first_slice_angle).to_radians() - std::f64::consts::FRAC_PI_2;
        for (logical_index, value) in logical {
            if value <= 0.0 {
                continue;
            }
            let next = angle + value / total * std::f64::consts::TAU;
            let path = if let Some(hole_size) = hole_size {
                doughnut_wedge(
                    center,
                    radius,
                    radius * f64::from(hole_size) / 100.0,
                    angle,
                    next,
                )
            } else {
                pie_wedge(center, radius, angle, next)
            };
            let inner_radius = hole_size
                .map(|hole| radius * f64::from(hole) / 100.0)
                .unwrap_or(0.0);
            let anchor_radius = hole_size
                .map(|_| (radius + inner_radius) / 2.0)
                .unwrap_or(radius * 2.0 / 3.0);
            let midpoint = (angle + next) / 2.0;
            elements.push(PieSliceGeometry {
                series_index,
                logical_index,
                path,
                anchor: circle_point(center, anchor_radius, midpoint),
                base: circle_point(center, inner_radius, midpoint),
                end: circle_point(center, radius, midpoint),
            });
            angle = next;
        }
    }
    Ok(elements)
}

fn validate_series_values(series: &[Series]) -> Result<()> {
    if series.is_empty() {
        return Err(ChartError::MissingElement("c:ser".to_owned()));
    }
    for item in series {
        validate_finite(&item.values.values, "c:val/c:numCache")?;
    }
    Ok(())
}

fn validate_finite(values: &[f64], element: &str) -> Result<()> {
    if let Some(value) = values.iter().find(|value| !value.is_finite()) {
        return Err(ChartError::InvalidValue {
            element: element.to_owned(),
            value: value.to_string(),
        });
    }
    Ok(())
}

type IndexedValues = Vec<(usize, f64)>;
type LogicalSeries = (usize, IndexedValues);
type GeometryLayer = Vec<(usize, f64, f64)>;

fn zero_control_indexes(count: usize, present: &BTreeSet<usize>) -> BTreeSet<usize> {
    let mut controls = present.clone();
    if count == 0 {
        return controls;
    }
    controls.insert(0);
    controls.insert(count - 1);
    for index in present {
        if *index > 0 {
            controls.insert(*index - 1);
        }
        if index + 1 < count {
            controls.insert(index + 1);
        }
    }
    controls
}

fn zero_filled_series(series: &[LogicalSeries], count: usize) -> Vec<LogicalSeries> {
    let present = series
        .iter()
        .flat_map(|(_, points)| points.iter().map(|(index, _)| *index))
        .collect();
    let controls = zero_control_indexes(count, &present);
    series
        .iter()
        .map(|(declared, points)| {
            let values: BTreeMap<_, _> = points.iter().copied().collect();
            let filled = controls
                .iter()
                .map(|index| (*index, values.get(index).copied().unwrap_or(0.0)))
                .collect();
            (*declared, filled)
        })
        .collect()
}

fn contiguous_ranges(indexes: &[usize], blanks: DispBlanksAs) -> Vec<(usize, usize)> {
    if indexes.is_empty() {
        return Vec::new();
    }
    if blanks != DispBlanksAs::Gap {
        return vec![(0, indexes.len())];
    }
    let mut ranges = Vec::new();
    let mut start = 0usize;
    for position in 1..indexes.len() {
        if indexes[position - 1].checked_add(1) != Some(indexes[position]) {
            ranges.push((start, position));
            start = position;
        }
    }
    ranges.push((start, indexes.len()));
    ranges
}

fn logical_numeric_values(data: &NumericData) -> Result<LogicalSeries> {
    validate_finite(&data.values, "c:numCache")?;
    let (declared, indexes) = cache_layout(&data.markup, data.values.len())?;
    let declared = usize::try_from(declared).map_err(|_| ChartError::InvalidValue {
        element: "c:ptCount".to_owned(),
        value: declared.to_string(),
    })?;
    let points = indexes
        .into_iter()
        .zip(data.values.iter().copied())
        .map(|(index, value)| {
            usize::try_from(index)
                .map(|index| (index, value))
                .map_err(|_| ChartError::InvalidValue {
                    element: "c:pt/@idx".to_owned(),
                    value: index.to_string(),
                })
        })
        .collect::<Result<Vec<_>>>()?;
    Ok((declared, points))
}

fn logical_series_values(series: &[Series]) -> Result<Vec<LogicalSeries>> {
    series
        .iter()
        .map(|item| logical_numeric_values(&item.values))
        .collect()
}

fn reference_logical_count(markup: &ReferenceMarkup, value_count: usize) -> Result<usize> {
    let (declared, _) = cache_layout(markup, value_count)?;
    usize::try_from(declared).map_err(|_| ChartError::InvalidValue {
        element: "c:ptCount".to_owned(),
        value: declared.to_string(),
    })
}

fn series_category_count(series: &[Series]) -> Result<usize> {
    let mut count = 0usize;
    for item in series {
        count = count.max(reference_logical_count(
            &item.values.markup,
            item.values.values.len(),
        )?);
        if let Some(categories) = &item.categories {
            let category_count = match categories {
                AxisData::String(data) => reference_logical_count(&data.markup, data.values.len())?,
                AxisData::Numeric(data) => {
                    reference_logical_count(&data.markup, data.values.len())?
                }
            };
            count = count.max(category_count);
        }
    }
    if count == 0 {
        return Err(ChartError::InvalidValue {
            element: "c:ser".to_owned(),
            value: "cached series contain no points".to_owned(),
        });
    }
    Ok(count)
}

fn stacked_series_bounds(
    series: &[LogicalSeries],
    stacked: bool,
    percent: bool,
) -> Result<Vec<GeometryLayer>> {
    let mut positive_totals = BTreeMap::<usize, f64>::new();
    let mut negative_totals = BTreeMap::<usize, f64>::new();
    if percent {
        for (_, points) in series {
            for &(index, value) in points {
                let totals = if value >= 0.0 {
                    &mut positive_totals
                } else {
                    &mut negative_totals
                };
                let total = totals.entry(index).or_default();
                *total = checked_geometry_sum(*total, value.abs(), "stacked percentage total")?;
            }
        }
    }
    let mut positive = BTreeMap::<usize, f64>::new();
    let mut negative = BTreeMap::<usize, f64>::new();
    let mut layers = Vec::with_capacity(series.len());
    for (_, points) in series {
        let mut layer = Vec::with_capacity(points.len());
        for &(index, original) in points {
            let total = if original >= 0.0 {
                positive_totals.get(&index).copied().unwrap_or(0.0)
            } else {
                negative_totals.get(&index).copied().unwrap_or(0.0)
            };
            let value = if percent && total != 0.0 {
                original / total
            } else {
                original
            };
            if stacked {
                let accumulators = if value >= 0.0 {
                    &mut positive
                } else {
                    &mut negative
                };
                let accumulator = accumulators.entry(index).or_default();
                let lower = *accumulator;
                *accumulator = checked_geometry_sum(*accumulator, value, "stacked value total")?;
                layer.push((index, lower, *accumulator));
            } else {
                layer.push((index, 0.0, value));
            }
        }
        layers.push(layer);
    }
    Ok(layers)
}

fn checked_geometry_sum(current: f64, value: f64, context: &str) -> Result<f64> {
    let sum = current + value;
    if sum.is_finite() {
        Ok(sum)
    } else {
        Err(ChartError::InvalidValue {
            element: "chart geometry aggregate".to_owned(),
            value: format!("{context} is nonfinite"),
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
struct Domain {
    min: f64,
    max: f64,
}

fn nice_number_scale(
    extent: Domain,
    pinned_minimum: Option<f64>,
    pinned_maximum: Option<f64>,
    target_tick_count: usize,
) -> Result<AxisScale> {
    if target_tick_count < 2
        || !extent.min.is_finite()
        || !extent.max.is_finite()
        || pinned_minimum.is_some_and(|value| !value.is_finite())
        || pinned_maximum.is_some_and(|value| !value.is_finite())
    {
        return Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: "scale bounds and target tick count must be finite and valid".to_owned(),
        });
    }

    let mut data_min = extent.min.min(extent.max);
    let mut data_max = extent.min.max(extent.max);
    if data_min == data_max {
        let expanded = expand_constant_domain(data_min)?;
        data_min = expanded.min;
        data_max = expanded.max;
    }
    let requested_min = match (pinned_minimum, pinned_maximum) {
        (Some(minimum), _) => minimum,
        (None, Some(maximum)) if data_min >= maximum => {
            extend_bound(maximum, stable_positive_step(data_min, data_max, 3)?, false)?
        }
        (None, _) => data_min,
    };
    let requested_max = match (pinned_minimum, pinned_maximum) {
        (_, Some(maximum)) => maximum,
        (Some(minimum), None) if data_max <= minimum => {
            extend_bound(minimum, stable_positive_step(data_min, data_max, 3)?, true)?
        }
        (_, None) => data_max,
    };
    if requested_min >= requested_max {
        return Err(ChartError::InvalidValue {
            element: "c:scaling".to_owned(),
            value: format!("minimum {requested_min} is not less than maximum {requested_max}"),
        });
    }

    let raw_step = stable_positive_step(requested_min, requested_max, target_tick_count)?;
    let step = nice_step(raw_step)?;
    let rounded_minimum = (requested_min / step).floor() * step;
    let rounded_maximum = (requested_max / step).ceil() * step;
    let lower_fallback = pinned_minimum.is_none() && !rounded_minimum.is_finite();
    let upper_fallback = pinned_maximum.is_none() && !rounded_maximum.is_finite();
    let minimum = pinned_minimum.unwrap_or(if rounded_minimum.is_finite() {
        rounded_minimum
    } else {
        requested_min
    });
    let maximum = pinned_maximum.unwrap_or(if rounded_maximum.is_finite() {
        rounded_maximum
    } else {
        requested_max
    });
    if !minimum.is_finite() || !maximum.is_finite() || minimum >= maximum {
        return Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: "nice-number bounds are nonfinite or empty".to_owned(),
        });
    }

    let first = (minimum / step).ceil();
    let last = (maximum / step).floor();
    let tick_count = if last >= first {
        (last - first).min(1024.0) as usize + 1
    } else {
        0
    };
    let mut ticks = Vec::with_capacity(tick_count);
    for index in 0..tick_count {
        let tick = (first + index as f64) * step;
        if tick.is_finite() && tick >= minimum && tick <= maximum {
            ticks.push(clean_tick(tick, step));
        }
    }
    if lower_fallback && ticks.first().is_none_or(|tick| *tick > minimum) {
        ticks.insert(0, minimum);
    }
    if upper_fallback && ticks.last().is_none_or(|tick| *tick < maximum) {
        ticks.push(maximum);
    }
    if ticks.len() < 2 {
        ticks.extend([minimum, maximum]);
        ticks.sort_by(f64::total_cmp);
    }
    ticks.dedup_by(|left, right| *left == *right);
    if ticks.len() < 2 || !ticks.windows(2).all(|pair| pair[0] < pair[1]) {
        return Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: "scale cannot produce two increasing finite ticks".to_owned(),
        });
    }
    Ok(AxisScale {
        domain: Domain {
            min: minimum,
            max: maximum,
        },
        ticks,
    })
}

const MIN_POSITIVE_SUBNORMAL: f64 = f64::from_bits(1);

fn stable_positive_step(minimum: f64, maximum: f64, target_tick_count: usize) -> Result<f64> {
    let scale = minimum.abs().max(maximum.abs());
    let scale = if scale == 0.0 {
        MIN_POSITIVE_SUBNORMAL
    } else {
        scale
    };
    let normalized =
        (maximum / scale - minimum / scale) / target_tick_count.saturating_sub(1) as f64;
    let step = normalized * scale;
    if normalized.is_finite() && normalized > 0.0 && step.is_finite() {
        Ok(step.max(MIN_POSITIVE_SUBNORMAL))
    } else {
        Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: "scale step is nonfinite or empty".to_owned(),
        })
    }
}

fn nice_step(raw_step: f64) -> Result<f64> {
    if !raw_step.is_finite() || raw_step <= 0.0 {
        return Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: format!("invalid raw tick step {raw_step}"),
        });
    }
    let magnitude = 10.0_f64
        .powf(raw_step.log10().floor())
        .max(MIN_POSITIVE_SUBNORMAL);
    let fraction = raw_step / magnitude;
    let multiplier = if fraction <= 1.0 {
        1.0
    } else if fraction <= 2.0 {
        2.0
    } else if fraction <= 5.0 {
        5.0
    } else {
        10.0
    };
    let step = (multiplier * magnitude).max(MIN_POSITIVE_SUBNORMAL);
    if step.is_finite() && step > 0.0 {
        Ok(step)
    } else {
        Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: "nice-number step is nonfinite".to_owned(),
        })
    }
}

fn expand_constant_domain(value: f64) -> Result<Domain> {
    if value == 0.0 {
        return Ok(Domain {
            min: -1.0,
            max: 1.0,
        });
    }
    let padding = (value.abs() * 0.5).max(MIN_POSITIVE_SUBNORMAL);
    let minimum = value - padding;
    let maximum = value + padding;
    if minimum.is_finite() && maximum.is_finite() && minimum < maximum {
        return Ok(Domain {
            min: minimum,
            max: maximum,
        });
    }
    let domain = if value.is_sign_positive() {
        Domain {
            min: 0.0,
            max: value,
        }
    } else {
        Domain {
            min: value,
            max: 0.0,
        }
    };
    if domain.min < domain.max {
        Ok(domain)
    } else {
        Err(ChartError::InvalidValue {
            element: "chart axis scale".to_owned(),
            value: format!("constant value {value} has no finite renderable extent"),
        })
    }
}

fn extend_bound(bound: f64, span: f64, positive: bool) -> Result<f64> {
    let candidate = if positive { bound + span } else { bound - span };
    let extended = if candidate.is_finite()
        && if positive {
            candidate > bound
        } else {
            candidate < bound
        } {
        candidate
    } else if positive {
        bound.next_up()
    } else {
        bound.next_down()
    };
    if extended.is_finite()
        && if positive {
            extended > bound
        } else {
            extended < bound
        }
    {
        Ok(extended)
    } else {
        Err(ChartError::InvalidValue {
            element: "c:scaling".to_owned(),
            value: format!("one-sided bound {bound} leaves no finite automatic extent"),
        })
    }
}

fn clean_tick(value: f64, step: f64) -> f64 {
    if value.abs() <= step.abs() * 1.0e-12 {
        0.0
    } else {
        value
    }
}

fn domain_from_layers(layers: &[GeometryLayer]) -> Result<Domain> {
    let values = layers
        .iter()
        .flatten()
        .flat_map(|(_, lower, upper)| [*lower, *upper]);
    let mut min = 0.0_f64;
    let mut max = 0.0_f64;
    for value in values {
        if !value.is_finite() {
            return Err(ChartError::InvalidValue {
                element: "chart geometry domain".to_owned(),
                value: "aggregate produced a nonfinite value".to_owned(),
            });
        }
        min = min.min(value);
        max = max.max(value);
    }
    if min == max {
        max = 1.0;
    }
    Ok(Domain { min, max })
}

fn data_domain(values: &[f64], include_zero: bool) -> Result<Domain> {
    validate_finite(values, "chart geometry cache")?;
    let Some(first) = values.first().copied() else {
        return Err(ChartError::InvalidValue {
            element: "c:numCache".to_owned(),
            value: "cached series contain no points".to_owned(),
        });
    };
    let mut min = first;
    let mut max = first;
    for value in values.iter().copied() {
        min = min.min(value);
        max = max.max(value);
    }
    if include_zero {
        min = min.min(0.0);
        max = max.max(0.0);
    }
    if min == max {
        if !include_zero {
            return expand_constant_domain(min);
        }
        if min > 0.0 {
            min = 0.0;
        } else if max < 0.0 {
            max = 0.0;
        } else {
            max = 1.0;
        }
    }
    Ok(Domain { min, max })
}

fn normalized_value(value: f64, domain: Domain) -> Result<f64> {
    let scale = value
        .abs()
        .max(domain.min.abs())
        .max(domain.max.abs())
        .max(1.0);
    let value = value / scale;
    let min = domain.min / scale;
    let max = domain.max / scale;
    let range = max - min;
    let normalized = (value - min) / range;
    if !range.is_finite() || range <= 0.0 || !normalized.is_finite() {
        return Err(ChartError::InvalidValue {
            element: "chart geometry domain".to_owned(),
            value: format!("cannot map finite domain {} to {}", domain.min, domain.max),
        });
    }
    Ok(normalized)
}

fn normalized_value_oriented(value: f64, domain: Domain, orientation: Orientation) -> Result<f64> {
    let normalized = normalized_value(value, domain)?;
    Ok(if orientation == Orientation::MaxMin {
        1.0 - normalized
    } else {
        normalized
    })
}

fn normalized_value_scaled(
    value: f64,
    domain: Domain,
    orientation: Orientation,
    log_base: Option<f64>,
) -> Result<f64> {
    let normalized = if let Some(base) = log_base {
        if !value.is_finite()
            || value <= 0.0
            || !domain.min.is_finite()
            || domain.min <= 0.0
            || !domain.max.is_finite()
            || domain.max <= 0.0
        {
            return Err(ChartError::InvalidValue {
                element: "c:scaling/c:logBase".to_owned(),
                value: format!(
                    "cannot map logarithmic value {value} onto domain {}..{}",
                    domain.min, domain.max
                ),
            });
        }
        let log_min = domain.min.log(base);
        let log_max = domain.max.log(base);
        let range = log_max - log_min;
        let mapped = (value.log(base) - log_min) / range;
        if !range.is_finite() || range <= 0.0 || !mapped.is_finite() {
            return Err(ChartError::InvalidValue {
                element: "chart geometry domain".to_owned(),
                value: format!("cannot map log domain {} to {}", domain.min, domain.max),
            });
        }
        mapped
    } else {
        normalized_value(value, domain)?
    };
    Ok(if orientation == Orientation::MaxMin {
        1.0 - normalized
    } else {
        normalized
    })
}

fn map_x_scaled(
    value: f64,
    domain: Domain,
    bounds: Rect,
    orientation: Orientation,
    log_base: Option<f64>,
) -> Result<f64> {
    let coordinate =
        bounds.x + normalized_value_scaled(value, domain, orientation, log_base)? * bounds.width;
    if coordinate.is_finite() {
        Ok(coordinate)
    } else {
        Err(ChartError::InvalidValue {
            element: "chart geometry coordinate".to_owned(),
            value: "x coordinate is nonfinite".to_owned(),
        })
    }
}

fn map_y_scaled(
    value: f64,
    domain: Domain,
    bounds: Rect,
    orientation: Orientation,
    log_base: Option<f64>,
) -> Result<f64> {
    let coordinate = bounds.y + bounds.height
        - normalized_value_scaled(value, domain, orientation, log_base)? * bounds.height;
    if coordinate.is_finite() {
        Ok(coordinate)
    } else {
        Err(ChartError::InvalidValue {
            element: "chart geometry coordinate".to_owned(),
            value: "y coordinate is nonfinite".to_owned(),
        })
    }
}

#[cfg(test)]
fn map_y_oriented(
    value: f64,
    domain: Domain,
    bounds: Rect,
    orientation: Orientation,
) -> Result<f64> {
    map_y_scaled(value, domain, bounds, orientation, None)
}

fn oriented_category_index(index: usize, count: usize, orientation: Orientation) -> usize {
    if orientation == Orientation::MaxMin && index < count {
        count - index - 1
    } else {
        index
    }
}

fn category_points(
    values: &[(usize, f64)],
    count: usize,
    domain: Domain,
    bounds: Rect,
    category_orientation: Orientation,
    value_orientation: Orientation,
    value_log_base: Option<f64>,
) -> Result<Vec<Point>> {
    values
        .iter()
        .map(|(index, value)| {
            let index = oriented_category_index(*index, count, category_orientation);
            let x = bounds.x + (index as f64 + 0.5) / count as f64 * bounds.width;
            let y = map_y_scaled(*value, domain, bounds, value_orientation, value_log_base)?;
            if !x.is_finite() {
                return Err(ChartError::InvalidValue {
                    element: "chart geometry coordinate".to_owned(),
                    value: "category x coordinate is nonfinite".to_owned(),
                });
            }
            Ok(Point { x, y })
        })
        .collect()
}

fn polyline_path(points: &[Point], close: bool) -> Path {
    let mut commands = Vec::with_capacity(points.len() + usize::from(close));
    if let Some(first) = points.first() {
        commands.push(PathCommand::MoveTo(*first));
        commands.extend(points.iter().skip(1).copied().map(PathCommand::LineTo));
        if close {
            commands.push(PathCommand::Close);
        }
    }
    Path {
        commands,
        fill_rule: FillRule::NonZero,
    }
}

fn pie_wedge(center: Point, radius: f64, start: f64, end: f64) -> Path {
    let first = circle_point(center, radius, start);
    let mut commands = vec![PathCommand::MoveTo(center), PathCommand::LineTo(first)];
    append_arc(&mut commands, center, radius, start, end);
    commands.push(PathCommand::Close);
    Path {
        commands,
        fill_rule: FillRule::NonZero,
    }
}

fn doughnut_wedge(
    center: Point,
    outer_radius: f64,
    inner_radius: f64,
    start: f64,
    end: f64,
) -> Path {
    let outer_start = circle_point(center, outer_radius, start);
    let inner_end = circle_point(center, inner_radius, end);
    let mut commands = vec![PathCommand::MoveTo(outer_start)];
    append_arc(&mut commands, center, outer_radius, start, end);
    commands.push(PathCommand::LineTo(inner_end));
    append_arc(&mut commands, center, inner_radius, end, start);
    commands.push(PathCommand::Close);
    Path {
        commands,
        fill_rule: FillRule::NonZero,
    }
}

fn append_arc(commands: &mut Vec<PathCommand>, center: Point, radius: f64, start: f64, end: f64) {
    let segments = ((end - start).abs() / std::f64::consts::FRAC_PI_2)
        .ceil()
        .max(1.0) as usize;
    let sweep = (end - start) / segments as f64;
    for segment in 0..segments {
        let angle = start + segment as f64 * sweep;
        let next = angle + sweep;
        let factor = 4.0 / 3.0 * (sweep / 4.0).tan();
        let from = circle_point(center, radius, angle);
        let to = circle_point(center, radius, next);
        commands.push(PathCommand::CurveTo {
            c1: Point {
                x: from.x - factor * radius * angle.sin(),
                y: from.y + factor * radius * angle.cos(),
            },
            c2: Point {
                x: to.x + factor * radius * next.sin(),
                y: to.y - factor * radius * next.cos(),
            },
            to,
        });
    }
}

fn circle_point(center: Point, radius: f64, angle: f64) -> Point {
    Point {
        x: center.x + radius * angle.cos(),
        y: center.y + radius * angle.sin(),
    }
}

fn radial_point(center: Point, radius: f64, index: usize, count: usize) -> Point {
    circle_point(
        center,
        radius,
        index as f64 * std::f64::consts::TAU / count as f64 - std::f64::consts::FRAC_PI_2,
    )
}

fn marker_path(center: Point) -> Path {
    const RADIUS: f64 = 2.5;
    const KAPPA: f64 = 0.552_284_749_830_793_6;
    let control = RADIUS * KAPPA;
    Path {
        commands: vec![
            PathCommand::MoveTo(Point {
                x: center.x + RADIUS,
                y: center.y,
            }),
            PathCommand::CurveTo {
                c1: Point {
                    x: center.x + RADIUS,
                    y: center.y + control,
                },
                c2: Point {
                    x: center.x + control,
                    y: center.y + RADIUS,
                },
                to: Point {
                    x: center.x,
                    y: center.y + RADIUS,
                },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: center.x - control,
                    y: center.y + RADIUS,
                },
                c2: Point {
                    x: center.x - RADIUS,
                    y: center.y + control,
                },
                to: Point {
                    x: center.x - RADIUS,
                    y: center.y,
                },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: center.x - RADIUS,
                    y: center.y - control,
                },
                c2: Point {
                    x: center.x - control,
                    y: center.y - RADIUS,
                },
                to: Point {
                    x: center.x,
                    y: center.y - RADIUS,
                },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: center.x + control,
                    y: center.y - RADIUS,
                },
                c2: Point {
                    x: center.x + RADIUS,
                    y: center.y - control,
                },
                to: Point {
                    x: center.x + RADIUS,
                    y: center.y,
                },
            },
            PathCommand::Close,
        ],
        fill_rule: FillRule::NonZero,
    }
}

fn push_markers(elements: &mut Vec<PositionedElement>, points: &[Point], colour: Color) {
    for point in points {
        elements.push(filled_path(marker_path(*point), colour));
    }
}

fn series_colour(series_colours: &[Color], index: usize) -> Result<Color> {
    series_colours
        .get(index)
        .copied()
        .ok_or_else(|| ChartError::InvalidValue {
            element: "chart series palette".to_owned(),
            value: format!("missing resolved colour for series {index}"),
        })
}

fn filled_path(path: Path, color: Color) -> PositionedElement {
    PositionedElement::Path(PathElement {
        path,
        fill: Some(Paint::Solid(color)),
        stroke: None,
    })
}

fn stroked_path(path: Path, color: Color) -> PositionedElement {
    PositionedElement::Path(PathElement {
        path,
        fill: None,
        stroke: Some(Stroke::new(Paint::Solid(color), 1.5)),
    })
}

fn rgb_to_layout_color(rgb: RgbColor) -> Color {
    let [r, g, b] = rgb.components();
    Color {
        r: f64::from(r) / 255.0,
        g: f64::from(g) / 255.0,
        b: f64::from(b) / 255.0,
        a: 1.0,
    }
}

fn stroked_series_path(
    path: Path,
    color: Color,
    sp_pr: Option<&CT_ShapeProperties>,
) -> PositionedElement {
    let width = sp_pr
        .and_then(|p| p.line.as_ref())
        .and_then(|l| l.width)
        .map(|emu| (f64::from(emu) / 12_700.0).max(0.25))
        .unwrap_or(1.5);
    let dash = sp_pr
        .and_then(|p| p.line.as_ref())
        .and_then(|l| l.dash.as_ref())
        .and_then(|dash| match dash {
            DrawingLineDash::Preset(preset) => {
                let pattern = preset.value.dash_array();
                (!pattern.is_empty()).then(|| {
                    pattern
                        .iter()
                        .map(|&unit| f64::from(unit) * width)
                        .collect()
                })
            }
            DrawingLineDash::Custom(_) => None,
        });
    let mut stroke = Stroke::new(Paint::Solid(color), width);
    stroke.dash = dash;
    PositionedElement::Path(PathElement {
        path,
        fill: None,
        stroke: Some(stroke),
    })
}

fn filled_and_stroked_path(path: Path, color: Color) -> PositionedElement {
    PositionedElement::Path(PathElement {
        path,
        fill: Some(Paint::Solid(Color {
            a: color.a * 0.55,
            ..color
        })),
        stroke: Some(Stroke::new(Paint::Solid(color), 1.0)),
    })
}

type NamespaceBindings = Vec<(Vec<u8>, String)>;
type XmlAttributes = Vec<(String, String)>;
type RootAttributes = (XmlAttributes, XmlAttributes);

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct ScalarMarkup {
    raw_attributes: XmlAttributes,
    raw_content: Vec<Vec<u8>>,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct TextMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct PointMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
    value: TextMarkup,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct ReferenceMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
    formula: TextMarkup,
    cache_attributes: XmlAttributes,
    cache_children: OrderedRawChildren,
    format_code: Option<TextMarkup>,
    format_code_omitted: bool,
    point_count: ScalarMarkup,
    declared_point_count: Option<u32>,
    point_indexes: Vec<u32>,
    points: Vec<PointMarkup>,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct WrapperMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
}

/// A formula-backed string cache whose count and point indexes are derived.
#[derive(Clone, Debug, PartialEq)]
pub struct StringRef {
    pub formula: String,
    pub values: Vec<String>,
    markup: ReferenceMarkup,
}

impl StringRef {
    pub fn new(formula: String, values: Vec<String>) -> Result<Self> {
        let reference = Self {
            formula,
            values,
            markup: ReferenceMarkup::default(),
        };
        reference.validate()?;
        Ok(reference)
    }

    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &chart_namespace_defaults())
    }

    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let parsed = parse_reference(xml, b"strRef", b"strCache", false, inherited)?;
        let values = parsed.values;
        let reference = Self {
            formula: parsed.formula,
            values,
            markup: parsed.markup,
        };
        reference.validate()?;
        Ok(reference)
    }

    pub fn to_xml(&self) -> Result<Vec<u8>> {
        self.to_xml_in_namespace(C_NS)
    }

    fn to_xml_in_namespace(&self, namespace: &str) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        self.write_xml(&mut writer, Some(namespace))?;
        Ok(writer.into_inner())
    }

    fn validate(&self) -> Result<()> {
        validate_formula(&self.formula, "c:strRef/c:f")?;
        for value in &self.values {
            validate_xml_text(value, "c:strCache/c:pt/c:v")?;
        }
        validate_point_count(self.values.len(), "c:strCache")
    }

    fn write_xml(&self, writer: &mut Writer<Vec<u8>>, namespace: Option<&str>) -> Result<()> {
        self.validate()?;
        let mut start = BytesStart::new("c:strRef");
        if let Some(namespace) = namespace {
            start.push_attribute(("xmlns:c", namespace));
        }
        push_attributes(&mut start, &self.markup.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.markup.raw_children.at(0))?;
        write_text(writer, "c:f", &self.formula, &self.markup.formula)?;
        emit_raw(writer, self.markup.raw_children.at(1))?;
        write_string_cache(writer, &self.values, &self.markup)?;
        emit_raw(writer, self.markup.raw_children.at(2))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:strRef")))
            .map_err(OxmlError::from)?;
        Ok(())
    }
}

/// A formula-backed numeric cache whose metadata and points are derived.
#[derive(Clone, Debug, PartialEq)]
pub struct NumericData {
    pub formula: String,
    pub format_code: String,
    pub values: Vec<f64>,
    markup: ReferenceMarkup,
}

impl NumericData {
    pub fn new(formula: String, format_code: String, values: Vec<f64>) -> Result<Self> {
        validate_formula(&formula, "c:numRef/c:f")?;
        validate_format_code(&format_code)?;
        validate_numeric_values(&values)?;
        validate_point_count(values.len(), "c:numCache")?;
        Ok(Self {
            formula,
            format_code,
            values,
            markup: ReferenceMarkup::default(),
        })
    }

    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &chart_namespace_defaults())
    }

    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let parsed = parse_reference(xml, b"numRef", b"numCache", true, inherited)?;
        let format_code = parsed.format_code.unwrap_or_else(|| "General".to_owned());
        let mut values = Vec::with_capacity(parsed.values.len());
        for value in parsed.values {
            let number = value.parse::<f64>().map_err(|_| ChartError::InvalidValue {
                element: "c:v".to_owned(),
                value: value.clone(),
            })?;
            if !number.is_finite() {
                return Err(ChartError::InvalidValue {
                    element: "c:v".to_owned(),
                    value,
                });
            }
            values.push(number);
        }
        let data = Self {
            formula: parsed.formula,
            format_code,
            values,
            markup: parsed.markup,
        };
        data.validate()?;
        Ok(data)
    }

    pub fn to_xml(&self) -> Result<Vec<u8>> {
        self.to_xml_in_namespace(C_NS)
    }

    fn to_xml_in_namespace(&self, namespace: &str) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        self.write_xml(&mut writer, Some(namespace))?;
        Ok(writer.into_inner())
    }

    fn validate(&self) -> Result<()> {
        validate_formula(&self.formula, "c:numRef/c:f")?;
        validate_format_code(&self.format_code)?;
        validate_numeric_values(&self.values)?;
        validate_point_count(self.values.len(), "c:numCache")
    }

    fn write_xml(&self, writer: &mut Writer<Vec<u8>>, namespace: Option<&str>) -> Result<()> {
        self.validate()?;
        let mut start = BytesStart::new("c:numRef");
        if let Some(namespace) = namespace {
            start.push_attribute(("xmlns:c", namespace));
        }
        push_attributes(&mut start, &self.markup.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.markup.raw_children.at(0))?;
        write_text(writer, "c:f", &self.formula, &self.markup.formula)?;
        emit_raw(writer, self.markup.raw_children.at(1))?;
        write_numeric_cache(writer, self, &self.markup)?;
        emit_raw(writer, self.markup.raw_children.at(2))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:numRef")))
            .map_err(OxmlError::from)?;
        Ok(())
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum AxisData {
    String(StringRef),
    Numeric(NumericData),
}

#[derive(Clone, Debug, PartialEq)]
struct DataPoint {
    index: u32,
    sp_pr: CT_ShapeProperties,
}

impl DataPoint {
    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        writer
            .write_event(Event::Start(BytesStart::new("c:dPt")))
            .map_err(OxmlError::from)?;
        write_scalar(writer, "c:idx", &self.index.to_string(), None)?;
        self.sp_pr.write_xml_as(writer, "c:spPr")?;
        writer
            .write_event(Event::End(BytesEnd::new("c:dPt")))
            .map_err(OxmlError::from)?;
        Ok(())
    }
}

/// The common formula-backed payload of one ChartML series.
#[derive(Clone, Debug, PartialEq)]
pub struct Series {
    pub index: u32,
    pub order: u32,
    pub name: Option<StringRef>,
    pub categories: Option<AxisData>,
    pub values: NumericData,
    pub bubble_size: Option<NumericData>,
    pub sp_pr: Option<CT_ShapeProperties>,
    pub marker: Option<MarkerStyle>,
    pub data_labels: Option<CT_DLbls>,
    pub trendline: Option<Trendline>,
    authored_data_points: Vec<DataPoint>,
    index_markup: ScalarMarkup,
    order_markup: ScalarMarkup,
    name_markup: Option<WrapperMarkup>,
    categories_markup: Option<WrapperMarkup>,
    values_markup: WrapperMarkup,
    bubble_size_markup: Option<WrapperMarkup>,
    opaque_name: bool,
    opaque_categories: bool,
    opaque_bubble_size: bool,
    opaque_marker: bool,
    opaque_trendline: bool,
    uses_scatter_wrappers: bool,
    parsed_from_xml: bool,
    raw_attributes: XmlAttributes,
    namespace_declarations: XmlAttributes,
    raw_children: OrderedRawChildren,
}

impl Series {
    pub fn new(index: u32, order: u32, values: NumericData) -> Self {
        Self {
            index,
            order,
            name: None,
            categories: None,
            values,
            bubble_size: None,
            sp_pr: None,
            marker: None,
            data_labels: None,
            trendline: None,
            authored_data_points: Vec::new(),
            index_markup: ScalarMarkup::default(),
            order_markup: ScalarMarkup::default(),
            name_markup: None,
            categories_markup: None,
            values_markup: WrapperMarkup::default(),
            bubble_size_markup: None,
            opaque_name: false,
            opaque_categories: false,
            opaque_bubble_size: false,
            opaque_marker: false,
            opaque_trendline: false,
            uses_scatter_wrappers: false,
            parsed_from_xml: false,
            raw_attributes: Vec::new(),
            namespace_declarations: Vec::new(),
            raw_children: OrderedRawChildren::default(),
        }
    }

    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &chart_namespace_defaults())
    }

    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) if matches_local_name(element.name().as_ref(), b"ser") => {
                    chart_root_prefix(&element)?;
                    if !element_is_in_namespace(&element, C_NS, inherited)? {
                        return Err(ChartError::UnexpectedElement(element_name(&element)));
                    }
                    return Self::from_element(&mut reader, &element, inherited);
                }
                Event::Empty(element) if matches_local_name(element.name().as_ref(), b"ser") => {
                    return Err(ChartError::MissingElement("c:idx".to_owned()));
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:ser".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(
        reader: &mut Reader<&[u8]>,
        start: &BytesStart<'_>,
        inherited: &NamespaceBindings,
    ) -> Result<Self> {
        reject_conflicting_prefix(start, b"a", A_NS)?;
        let namespaces = chart_bindings(inherited, start)?;
        require_fixed_namespace(&namespaces, b"c", C_NS, start)?;
        require_fixed_namespace(&namespaces, b"a", A_NS, start)?;
        require_fixed_namespace(&namespaces, b"r", R_NS, start)?;
        let (raw_attributes, _) =
            capture_fixed_root_attributes(start, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
        let namespace_declarations = standalone_namespace_declarations(&namespaces)?;
        let mut state = SeriesParseState::default();
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = chart_child_local(&element, &namespaces)?;
                    let raw = capture_element(reader, &element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw, &namespaces)?;
                }
                Event::Empty(element) => {
                    let name = chart_child_local(&element, &namespaces)?;
                    let raw = capture_empty_element(&element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw, &namespaces)?;
                }
                event @ (Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::PI(_)
                | Event::GeneralRef(_)) => state.capture_event(capture_event(event)?),
                Event::End(element) if matches_local_name(element.name().as_ref(), b"ser") => {
                    break;
                }
                Event::Eof => return Err(missing_end("c:ser")),
                _ => {}
            }
            buffer.clear();
        }
        state.finish(raw_attributes, namespace_declarations)
    }

    pub fn to_xml(&self) -> Result<Vec<u8>> {
        self.to_xml_for_plot(self.uses_scatter_wrappers)
    }

    fn to_xml_for_plot(&self, scatter: bool) -> Result<Vec<u8>> {
        self.to_xml_for_plot_in_dialect(scatter, false)
    }

    fn to_xml_for_plot_in_dialect(&self, scatter: bool, strict: bool) -> Result<Vec<u8>> {
        if self.opaque_name && self.name.is_some() {
            return Err(ChartError::DuplicateElement("c:tx".to_owned()));
        }
        if self.opaque_categories && self.categories.is_some() {
            return Err(ChartError::DuplicateElement("c:cat".to_owned()));
        }
        if self.opaque_bubble_size && self.bubble_size.is_some() {
            return Err(ChartError::DuplicateElement("c:bubbleSize".to_owned()));
        }
        if self.opaque_marker && self.marker.is_some() {
            return Err(ChartError::DuplicateElement("c:marker".to_owned()));
        }
        if self.opaque_trendline && self.trendline.is_some() {
            return Err(ChartError::DuplicateElement("c:trendline".to_owned()));
        }
        self.values.validate()?;
        if let Some(name) = &self.name {
            name.validate()?;
        }
        if let Some(categories) = &self.categories {
            if scatter && !matches!(categories, AxisData::Numeric(_)) {
                return Err(ChartError::InvalidValue {
                    element: "c:xVal".to_owned(),
                    value: "scatter x values must use a numeric cache".to_owned(),
                });
            }
            match categories {
                AxisData::String(reference) => reference.validate()?,
                AxisData::Numeric(reference) => reference.validate()?,
            }
        }
        if scatter && self.categories.is_none() {
            return Err(ChartError::MissingElement("c:xVal".to_owned()));
        }
        if let Some(size) = &self.bubble_size {
            size.validate()?;
        }
        if let Some(labels) = &self.data_labels {
            labels.validate()?;
        }
        let mut writer = Writer::new(Vec::new());
        let mut start = BytesStart::new("c:ser");
        let (chart, drawing, relationships) = if strict {
            (
                STRICT_CHART_NS,
                STRICT_DRAWING_NS,
                oxml_core::xml::STRICT_R_NS,
            )
        } else {
            (C_NS, A_NS, R_NS)
        };
        start.push_attribute(("xmlns:c", chart));
        start.push_attribute(("xmlns:a", drawing));
        start.push_attribute(("xmlns:r", relationships));
        push_attributes(&mut start, &self.namespace_declarations);
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(&mut writer, self.raw_children.at(0))?;
        write_scalar(
            &mut writer,
            "c:idx",
            &self.index.to_string(),
            Some(&self.index_markup),
        )?;
        emit_raw(&mut writer, self.raw_children.at(1))?;
        write_scalar(
            &mut writer,
            "c:order",
            &self.order.to_string(),
            Some(&self.order_markup),
        )?;
        emit_raw(&mut writer, self.raw_children.at(2))?;
        if let Some(name) = &self.name {
            write_wrapper_start(
                &mut writer,
                "c:tx",
                self.name_markup
                    .as_ref()
                    .unwrap_or(&WrapperMarkup::default()),
            )?;
            name.write_xml(&mut writer, None)?;
            write_wrapper_end(
                &mut writer,
                "c:tx",
                self.name_markup
                    .as_ref()
                    .unwrap_or(&WrapperMarkup::default()),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(3))?;
        if let Some(properties) = &self.sp_pr {
            properties.write_xml_as(&mut writer, "c:spPr")?;
        }
        if let Some(marker) = &self.marker {
            write_marker_xml(&mut writer, marker)?;
        }
        emit_raw(&mut writer, self.raw_children.at(4))?;
        for point in &self.authored_data_points {
            point.write_xml(&mut writer)?;
        }
        if let Some(labels) = &self.data_labels {
            labels.write_xml(&mut writer, false)?;
        }
        if let Some(trendline) = self.trendline {
            write_trendline_xml(&mut writer, trendline)?;
        }
        emit_raw(&mut writer, self.raw_children.at(5))?;
        if let Some(categories) = &self.categories {
            let default_markup = WrapperMarkup::default();
            let markup = self.categories_markup.as_ref().unwrap_or(&default_markup);
            write_wrapper_start(
                &mut writer,
                if scatter { "c:xVal" } else { "c:cat" },
                markup,
            )?;
            match categories {
                AxisData::String(reference) => reference.write_xml(&mut writer, None)?,
                AxisData::Numeric(reference) => reference.write_xml(&mut writer, None)?,
            }
            write_wrapper_end(
                &mut writer,
                if scatter { "c:xVal" } else { "c:cat" },
                markup,
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(6))?;
        write_wrapper_start(
            &mut writer,
            if scatter { "c:yVal" } else { "c:val" },
            &self.values_markup,
        )?;
        self.values.write_xml(&mut writer, None)?;
        write_wrapper_end(
            &mut writer,
            if scatter { "c:yVal" } else { "c:val" },
            &self.values_markup,
        )?;
        emit_raw(&mut writer, self.raw_children.at(7))?;
        if let Some(size) = &self.bubble_size {
            let default_markup = WrapperMarkup::default();
            let markup = self.bubble_size_markup.as_ref().unwrap_or(&default_markup);
            write_wrapper_start(&mut writer, "c:bubbleSize", markup)?;
            size.write_xml(&mut writer, None)?;
            write_wrapper_end(&mut writer, "c:bubbleSize", markup)?;
        }
        emit_raw(&mut writer, self.raw_children.at(8))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:ser")))
            .map_err(OxmlError::from)?;
        Ok(writer.into_inner())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

#[derive(Default)]
struct SeriesParseState {
    index: Option<(u32, ScalarMarkup)>,
    order: Option<(u32, ScalarMarkup)>,
    name: Option<(StringRef, WrapperMarkup)>,
    categories: Option<(AxisData, WrapperMarkup)>,
    values: Option<(NumericData, WrapperMarkup)>,
    bubble_size: Option<(NumericData, WrapperMarkup)>,
    data_labels: Option<CT_DLbls>,
    marker: Option<MarkerStyle>,
    trendline: Option<Trendline>,
    name_seen: bool,
    categories_seen: bool,
    bubble_size_seen: bool,
    opaque_name: bool,
    opaque_categories: bool,
    opaque_bubble_size: bool,
    opaque_marker: bool,
    opaque_trendline: bool,
    saw_standard_wrapper: bool,
    saw_scatter_wrapper: bool,
    sp_pr: Option<CT_ShapeProperties>,
    raw_children: OrderedRawChildren,
    boundary: usize,
}

impl SeriesParseState {
    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(
        &mut self,
        name: &[u8],
        raw: Vec<u8>,
        namespaces: &NamespaceBindings,
    ) -> Result<()> {
        match name {
            b"idx" => {
                set_once(&mut self.index, parse_u32_scalar(&raw, "idx")?, "c:idx")?;
                self.boundary = self.boundary.max(1);
            }
            b"order" => {
                set_once(&mut self.order, parse_u32_scalar(&raw, "order")?, "c:order")?;
                self.boundary = self.boundary.max(2);
            }
            b"tx" => {
                mark_once(&mut self.name_seen, "c:tx")?;
                let parsed = parse_wrapper(&raw, b"tx", &[b"strRef"], namespaces)?;
                if let Some((_, reference)) = parsed.choice {
                    self.name = Some((
                        StringRef::from_xml_with_namespaces(&reference, &parsed.namespaces)?,
                        parsed.markup,
                    ));
                } else {
                    self.opaque_name = true;
                    self.raw_children.push(2, raw);
                }
                self.boundary = self.boundary.max(3);
            }
            b"spPr" => {
                parse_chart_shape_properties(&raw, namespaces, &mut self.sp_pr)?;
                self.boundary = self.boundary.max(4);
            }
            b"marker" => {
                if self.marker.is_none()
                    && !self.opaque_marker
                    && let Some(parsed) = try_parse_typed_marker(&raw, namespaces)?
                {
                    self.marker = Some(parsed);
                } else {
                    self.opaque_marker = true;
                    self.raw_children.push(4, raw);
                }
                self.boundary = self.boundary.max(4);
            }
            b"trendline" => {
                if self.trendline.is_none()
                    && !self.opaque_trendline
                    && let Some(parsed) = try_parse_typed_trendline(&raw, namespaces)?
                {
                    self.trendline = Some(parsed);
                } else {
                    self.opaque_trendline = true;
                    self.raw_children.push(5, raw);
                }
                self.boundary = self.boundary.max(5);
            }
            b"dLbls" => {
                set_once(
                    &mut self.data_labels,
                    CT_DLbls::from_xml_with_namespaces(&raw, namespaces)?,
                    "c:dLbls",
                )?;
                self.boundary = self.boundary.max(5);
            }
            b"cat" => {
                self.saw_standard_wrapper = true;
                mark_once(&mut self.categories_seen, "c:cat")?;
                let parsed = parse_wrapper(&raw, b"cat", &[b"strRef", b"numRef"], namespaces)?;
                if let Some((choice, reference)) = parsed.choice {
                    let categories = if choice == b"strRef" {
                        AxisData::String(StringRef::from_xml_with_namespaces(
                            &reference,
                            &parsed.namespaces,
                        )?)
                    } else {
                        AxisData::Numeric(NumericData::from_xml_with_namespaces(
                            &reference,
                            &parsed.namespaces,
                        )?)
                    };
                    self.categories = Some((categories, parsed.markup));
                } else {
                    self.opaque_categories = true;
                    self.raw_children.push(5, raw);
                }
                self.boundary = self.boundary.max(6);
            }
            b"xVal" => {
                self.saw_scatter_wrapper = true;
                mark_once(&mut self.categories_seen, "c:xVal")?;
                let parsed = parse_wrapper(&raw, b"xVal", &[b"numRef"], namespaces)?;
                let (_, reference) = parsed
                    .choice
                    .ok_or_else(|| ChartError::MissingElement("c:xVal/c:numRef".to_owned()))?;
                self.categories = Some((
                    AxisData::Numeric(NumericData::from_xml_with_namespaces(
                        &reference,
                        &parsed.namespaces,
                    )?),
                    parsed.markup,
                ));
                self.boundary = self.boundary.max(6);
            }
            b"val" | b"yVal" => {
                if name == b"yVal" {
                    self.saw_scatter_wrapper = true;
                } else {
                    self.saw_standard_wrapper = true;
                }
                let wrapper = if name == b"yVal" {
                    b"yVal".as_slice()
                } else {
                    b"val".as_slice()
                };
                let parsed = parse_wrapper(&raw, wrapper, &[b"numRef"], namespaces)?;
                let (_, reference) = parsed.choice.ok_or_else(|| {
                    ChartError::MissingElement(format!(
                        "c:{}/c:numRef",
                        String::from_utf8_lossy(wrapper)
                    ))
                })?;
                set_once(
                    &mut self.values,
                    (
                        NumericData::from_xml_with_namespaces(&reference, &parsed.namespaces)?,
                        parsed.markup,
                    ),
                    "c:val or c:yVal",
                )?;
                self.boundary = self.boundary.max(7);
            }
            b"bubbleSize" => {
                mark_once(&mut self.bubble_size_seen, "c:bubbleSize")?;
                let parsed = parse_wrapper(&raw, b"bubbleSize", &[b"numRef"], namespaces)?;
                if let Some((_, reference)) = parsed.choice {
                    self.bubble_size = Some((
                        NumericData::from_xml_with_namespaces(&reference, &parsed.namespaces)?,
                        parsed.markup,
                    ));
                } else {
                    self.opaque_bubble_size = true;
                    self.raw_children.push(7, raw);
                }
                self.boundary = self.boundary.max(8);
            }
            _ => {
                let boundary = series_raw_boundary(name, self.boundary);
                self.raw_children.push(boundary, raw);
                self.boundary = self.boundary.max(boundary);
            }
        }
        Ok(())
    }

    fn finish(
        self,
        raw_attributes: XmlAttributes,
        namespace_declarations: XmlAttributes,
    ) -> Result<Series> {
        if self.saw_standard_wrapper && self.saw_scatter_wrapper {
            return Err(ChartError::InvalidValue {
                element: "c:ser".to_owned(),
                value: "category/value and x/y wrappers cannot be combined".to_owned(),
            });
        }
        let (index, index_markup) = self
            .index
            .ok_or_else(|| ChartError::MissingElement("c:idx".to_owned()))?;
        let (order, order_markup) = self
            .order
            .ok_or_else(|| ChartError::MissingElement("c:order".to_owned()))?;
        let (values, values_markup) = self
            .values
            .ok_or_else(|| ChartError::MissingElement("c:val".to_owned()))?;
        let (name, name_markup) = self
            .name
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        let (categories, categories_markup) = self
            .categories
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        let (bubble_size, bubble_size_markup) = self
            .bubble_size
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        Ok(Series {
            index,
            order,
            name,
            categories,
            values,
            bubble_size,
            sp_pr: self.sp_pr,
            marker: self.marker,
            data_labels: self.data_labels,
            trendline: self.trendline,
            authored_data_points: Vec::new(),
            index_markup,
            order_markup,
            name_markup,
            categories_markup,
            values_markup,
            bubble_size_markup,
            opaque_name: self.opaque_name,
            opaque_categories: self.opaque_categories,
            opaque_bubble_size: self.opaque_bubble_size,
            opaque_marker: self.opaque_marker,
            opaque_trendline: self.opaque_trendline,
            uses_scatter_wrappers: self.saw_scatter_wrapper,
            parsed_from_xml: true,
            raw_attributes,
            namespace_declarations,
            raw_children: raw_children_in_schema_order(&self.raw_children, 8),
        })
    }
}

fn series_raw_boundary(name: &[u8], current: usize) -> usize {
    match name {
        b"marker" | b"invertIfNegative" | b"pictureOptions" | b"explosion" | b"dPt" => 4,
        b"trendline" | b"errBars" => 5,
        b"shape" | b"smooth" => 7,
        b"extLst" => 8,
        _ => current,
    }
}

fn write_marker_xml<W: Write>(writer: &mut Writer<W>, marker: &MarkerStyle) -> Result<()> {
    writer
        .write_event(Event::Start(BytesStart::new("c:marker")))
        .map_err(OxmlError::from)?;
    let mut symbol = BytesStart::new("c:symbol");
    symbol.push_attribute(("val", marker.symbol.as_str()));
    writer
        .write_event(Event::Empty(symbol))
        .map_err(OxmlError::from)?;
    if let Some(size_pt) = marker.size_pt {
        if !(2..=72).contains(&size_pt) {
            return Err(invalid_authoring_value(format!(
                "marker size_pt must be between 2 and 72, got {size_pt}"
            )));
        }
        let mut size = BytesStart::new("c:size");
        let val = size_pt.to_string();
        size.push_attribute(("val", val.as_str()));
        writer
            .write_event(Event::Empty(size))
            .map_err(OxmlError::from)?;
    }
    if let Some(color) = marker.color {
        let mut solid = SolidFill::default();
        solid.color = Some(ColorChoice::srgb(color));
        let mut sp_pr = CT_ShapeProperties::default();
        sp_pr.fill = Some(Fill::Solid(solid));
        sp_pr.write_xml_as(writer, "c:spPr")?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("c:marker")))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn write_trendline_xml<W: Write>(writer: &mut Writer<W>, trendline: Trendline) -> Result<()> {
    writer
        .write_event(Event::Start(BytesStart::new("c:trendline")))
        .map_err(OxmlError::from)?;
    let mut kind = BytesStart::new("c:trendlineType");
    match trendline {
        Trendline::Linear => {
            kind.push_attribute(("val", "linear"));
            writer
                .write_event(Event::Empty(kind))
                .map_err(OxmlError::from)?;
        }
        Trendline::Polynomial(order) => {
            if !(2..=6).contains(&order) {
                return Err(invalid_authoring_value(format!(
                    "polynomial trendline order must be between 2 and 6, got {order}"
                )));
            }
            kind.push_attribute(("val", "poly"));
            writer
                .write_event(Event::Empty(kind))
                .map_err(OxmlError::from)?;
            let mut order_el = BytesStart::new("c:order");
            let val = order.to_string();
            order_el.push_attribute(("val", val.as_str()));
            writer
                .write_event(Event::Empty(order_el))
                .map_err(OxmlError::from)?;
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new("c:trendline")))
        .map_err(OxmlError::from)?;
    Ok(())
}

/// Accept the original plain authored style element, plus exact Strict bindings
/// used by scoped fragments. Other attached attributes keep the style opaque.
fn typed_series_style_scope(
    start: &BytesStart<'_>,
    inherited: &NamespaceBindings,
) -> Result<Option<NamespaceBindings>> {
    let scope = bindings_with_local(inherited, start)?;
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let expected = match attribute.key.as_ref() {
            b"xmlns:c" => STRICT_CHART_NS,
            b"xmlns:a" => STRICT_DRAWING_NS,
            _ => return Ok(None),
        };
        if !scope
            .iter()
            .any(|(prefix, uri)| prefix == b"c" && uri == STRICT_CHART_NS)
            || attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(OxmlError::from)?
                != expected
        {
            return Ok(None);
        }
    }
    Ok(Some(scope))
}

fn try_parse_typed_marker(
    raw: &[u8],
    namespaces: &NamespaceBindings,
) -> Result<Option<MarkerStyle>> {
    if !raw.starts_with(b"<c:marker") || !raw.ends_with(b"</c:marker>") {
        return Ok(None);
    }
    let mut reader = Reader::from_reader(raw);
    let mut buf = Vec::new();
    let mut symbol: Option<MarkerSymbol> = None;
    let mut size_pt: Option<u8> = None;
    let mut color: Option<RgbColor> = None;
    let mut marker_scope = None;
    loop {
        match reader.read_event_into(&mut buf).map_err(OxmlError::from)? {
            Event::Start(e) if marker_scope.is_none() && e.name().as_ref() == b"c:marker" => {
                if !raw.starts_with(b"<c:marker>") && e.attributes().next().is_none() {
                    return Ok(None);
                }
                let Some(scope) = typed_series_style_scope(&e, namespaces)? else {
                    return Ok(None);
                };
                marker_scope = Some(scope);
            }
            Event::Empty(e) if marker_scope.is_some() && e.name().as_ref() == b"c:symbol" => {
                let mut val = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(OxmlError::from)?;
                    if attr.key.as_ref() == b"val" {
                        val = Some(
                            attr.normalized_value(XmlVersion::Implicit1_0)
                                .map_err(OxmlError::from)?
                                .into_owned(),
                        );
                    } else {
                        return Ok(None);
                    }
                }
                let Some(parsed) = val.as_deref().and_then(MarkerSymbol::parse) else {
                    return Ok(None);
                };
                if symbol.replace(parsed).is_some() {
                    return Ok(None);
                }
            }
            Event::Empty(e) if marker_scope.is_some() && e.name().as_ref() == b"c:size" => {
                let mut val = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(OxmlError::from)?;
                    if attr.key.as_ref() == b"val" {
                        val = Some(
                            attr.normalized_value(XmlVersion::Implicit1_0)
                                .map_err(OxmlError::from)?
                                .into_owned(),
                        );
                    } else {
                        return Ok(None);
                    }
                }
                let Some(parsed) = val.as_deref().and_then(|s| s.parse::<u8>().ok()) else {
                    return Ok(None);
                };
                if !(2..=72).contains(&parsed) || size_pt.replace(parsed).is_some() {
                    return Ok(None);
                }
            }
            Event::Start(e) if marker_scope.is_some() && e.name().as_ref() == b"c:spPr" => {
                let sp_raw = capture_element(&mut reader, &e)?;
                let inherited: Vec<(String, String)> = marker_scope
                    .as_ref()
                    .expect("matched marker root")
                    .iter()
                    .map(|(k, v)| (String::from_utf8_lossy(k).into_owned(), v.clone()))
                    .collect();
                let Ok(sp_pr) =
                    CT_ShapeProperties::from_xml_with_inherited_namespaces(&sp_raw, &inherited)
                else {
                    return Ok(None);
                };
                if sp_pr.line.is_some() || sp_pr.effects.is_some() {
                    return Ok(None);
                }
                let Some(Fill::Solid(solid)) = sp_pr.fill else {
                    return Ok(None);
                };
                let Some(ColorChoice::Srgb {
                    value,
                    transforms,
                    raw_children,
                }) = solid.color
                else {
                    return Ok(None);
                };
                if !transforms.is_empty()
                    || !raw_children.is_empty()
                    || color.replace(value).is_some()
                {
                    return Ok(None);
                }
            }
            Event::End(e) if marker_scope.is_some() && e.name().as_ref() == b"c:marker" => break,
            Event::Eof => return Ok(None),
            _ => return Ok(None),
        }
        buf.clear();
    }
    let Some(symbol) = symbol else {
        return Ok(None);
    };
    Ok(Some(MarkerStyle {
        symbol,
        size_pt,
        color,
    }))
}

fn try_parse_typed_trendline(
    raw: &[u8],
    namespaces: &NamespaceBindings,
) -> Result<Option<Trendline>> {
    if !raw.starts_with(b"<c:trendline") || !raw.ends_with(b"</c:trendline>") {
        return Ok(None);
    }
    let mut reader = Reader::from_reader(raw);
    let mut buf = Vec::new();
    let mut kind: Option<String> = None;
    let mut order: Option<u8> = None;
    let mut entered = false;
    loop {
        match reader.read_event_into(&mut buf).map_err(OxmlError::from)? {
            Event::Start(e) if !entered && e.name().as_ref() == b"c:trendline" => {
                if !raw.starts_with(b"<c:trendline>") && e.attributes().next().is_none()
                    || typed_series_style_scope(&e, namespaces)?.is_none()
                {
                    return Ok(None);
                }
                entered = true;
            }
            Event::Empty(e) if entered && e.name().as_ref() == b"c:trendlineType" => {
                let mut val = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(OxmlError::from)?;
                    if attr.key.as_ref() == b"val" {
                        val = Some(
                            attr.normalized_value(XmlVersion::Implicit1_0)
                                .map_err(OxmlError::from)?
                                .into_owned(),
                        );
                    } else {
                        return Ok(None);
                    }
                }
                let Some(val) = val else {
                    return Ok(None);
                };
                if kind.replace(val).is_some() {
                    return Ok(None);
                }
            }
            Event::Empty(e) if entered && e.name().as_ref() == b"c:order" => {
                let mut val = None;
                for attr in e.attributes() {
                    let attr = attr.map_err(OxmlError::from)?;
                    if attr.key.as_ref() == b"val" {
                        val = Some(
                            attr.normalized_value(XmlVersion::Implicit1_0)
                                .map_err(OxmlError::from)?
                                .into_owned(),
                        );
                    } else {
                        return Ok(None);
                    }
                }
                let Some(parsed) = val.as_deref().and_then(|s| s.parse::<u8>().ok()) else {
                    return Ok(None);
                };
                if !(2..=6).contains(&parsed) || order.replace(parsed).is_some() {
                    return Ok(None);
                }
            }
            Event::End(e) if entered && e.name().as_ref() == b"c:trendline" => break,
            Event::Eof => return Ok(None),
            _ => return Ok(None),
        }
        buf.clear();
    }
    match (kind.as_deref(), order) {
        (Some("linear"), None) => Ok(Some(Trendline::Linear)),
        (Some("poly"), Some(n)) => Ok(Some(Trendline::Polynomial(n))),
        _ => Ok(None),
    }
}

struct ParsedReference {
    formula: String,
    format_code: Option<String>,
    values: Vec<String>,
    markup: ReferenceMarkup,
}

fn parse_reference(
    xml: &[u8],
    reference_local: &[u8],
    cache_local: &[u8],
    numeric: bool,
    inherited: &NamespaceBindings,
) -> Result<ParsedReference> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element)
                if matches_local_name(element.name().as_ref(), reference_local) =>
            {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let raw_attributes = capture_fixed_attributes(&element, &["xmlns:c"])?;
                let mut formula: Option<(String, TextMarkup)> = None;
                let mut cache: Option<(Option<String>, Vec<String>, CacheMarkup)> = None;
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            match name.as_deref().unwrap_or_default() {
                                b"f" => {
                                    set_once(
                                        &mut formula,
                                        parse_text_element(&raw, b"f", &namespaces)?,
                                        "c:f",
                                    )?;
                                    boundary = boundary.max(1);
                                }
                                name if name == cache_local => {
                                    set_once(
                                        &mut cache,
                                        parse_cache(&raw, cache_local, numeric, &namespaces)?,
                                        &format!("c:{}", String::from_utf8_lossy(cache_local)),
                                    )?;
                                    boundary = boundary.max(2);
                                }
                                _ => raw_children.push(boundary, raw),
                            }
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            match name.as_deref().unwrap_or_default() {
                                b"f" => {
                                    set_once(
                                        &mut formula,
                                        parse_text_element(&raw, b"f", &namespaces)?,
                                        "c:f",
                                    )?;
                                    boundary = boundary.max(1);
                                }
                                name if name == cache_local => {
                                    set_once(
                                        &mut cache,
                                        parse_cache(&raw, cache_local, numeric, &namespaces)?,
                                        &format!("c:{}", String::from_utf8_lossy(cache_local)),
                                    )?;
                                    boundary = boundary.max(2);
                                }
                                _ => raw_children.push(boundary, raw),
                            }
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end)
                            if matches_local_name(end.name().as_ref(), reference_local) =>
                        {
                            let (formula, formula_markup) = formula
                                .ok_or_else(|| ChartError::MissingElement("c:f".to_owned()))?;
                            validate_formula(&formula, "c:f")?;
                            let (format_code, values, cache_markup) = cache.ok_or_else(|| {
                                ChartError::MissingElement(format!(
                                    "c:{}",
                                    String::from_utf8_lossy(cache_local)
                                ))
                            })?;
                            let markup = ReferenceMarkup {
                                raw_attributes,
                                raw_children: raw_children_in_schema_order(&raw_children, 2),
                                formula: formula_markup,
                                cache_attributes: cache_markup.raw_attributes,
                                cache_children: cache_markup.raw_children,
                                format_code: cache_markup.format_code,
                                format_code_omitted: cache_markup.format_code_omitted,
                                point_count: cache_markup.point_count,
                                declared_point_count: cache_markup.declared_point_count,
                                point_indexes: cache_markup.point_indexes,
                                points: cache_markup.points,
                            };
                            return Ok(ParsedReference {
                                formula,
                                format_code,
                                values,
                                markup,
                            });
                        }
                        Event::Eof => {
                            return Err(missing_end(&format!(
                                "c:{}",
                                String::from_utf8_lossy(reference_local)
                            )));
                        }
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element)
                if matches_local_name(element.name().as_ref(), reference_local) =>
            {
                return Err(ChartError::MissingElement("c:f".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(format!(
                    "c:{}",
                    String::from_utf8_lossy(reference_local)
                )));
            }
            _ => {}
        }
        buffer.clear();
    }
}

struct CacheMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
    format_code: Option<TextMarkup>,
    format_code_omitted: bool,
    point_count: ScalarMarkup,
    declared_point_count: Option<u32>,
    point_indexes: Vec<u32>,
    points: Vec<PointMarkup>,
}

fn parse_cache(
    xml: &[u8],
    cache_local: &[u8],
    numeric: bool,
    inherited: &NamespaceBindings,
) -> Result<(Option<String>, Vec<String>, CacheMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), cache_local) => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let raw_attributes = capture_attributes(&element)?;
                let mut state = CacheParseState::new(numeric, namespaces);
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &state.namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            state.parse_child(name.as_deref().unwrap_or_default(), raw)?;
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &state.namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            state.parse_child(name.as_deref().unwrap_or_default(), raw)?;
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            state.capture_event(capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), cache_local) => {
                            return state.finish(raw_attributes);
                        }
                        Event::Eof => {
                            return Err(missing_end(&format!(
                                "c:{}",
                                String::from_utf8_lossy(cache_local)
                            )));
                        }
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), cache_local) => {
                return Err(ChartError::MissingElement("c:ptCount".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(format!(
                    "c:{}",
                    String::from_utf8_lossy(cache_local)
                )));
            }
            _ => {}
        }
        buffer.clear();
    }
}

struct CacheParseState {
    numeric: bool,
    namespaces: NamespaceBindings,
    point_base: usize,
    boundary: usize,
    format_code: Option<(String, TextMarkup)>,
    point_count: Option<(u32, ScalarMarkup)>,
    points: Vec<(u32, String, PointMarkup)>,
    raw_children: OrderedRawChildren,
}

impl CacheParseState {
    fn new(numeric: bool, namespaces: NamespaceBindings) -> Self {
        Self {
            numeric,
            namespaces,
            point_base: usize::from(numeric) + 1,
            boundary: 0,
            format_code: None,
            point_count: None,
            points: Vec::new(),
            raw_children: OrderedRawChildren::default(),
        }
    }

    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(&mut self, name: &[u8], raw: Vec<u8>) -> Result<()> {
        match name {
            b"formatCode" if self.numeric => {
                set_once(
                    &mut self.format_code,
                    parse_text_element(&raw, b"formatCode", &self.namespaces)?,
                    "c:formatCode",
                )?;
                self.boundary = self.boundary.max(1);
            }
            b"ptCount" => {
                set_once(
                    &mut self.point_count,
                    parse_u32_scalar(&raw, "ptCount")?,
                    "c:ptCount",
                )?;
                self.boundary = self.boundary.max(self.point_base);
            }
            b"pt" => {
                self.points.push(parse_point(&raw, &self.namespaces)?);
                self.boundary = self.boundary.max(self.point_base + self.points.len());
            }
            _ => self.raw_children.push(self.boundary, raw),
        }
        Ok(())
    }

    fn finish(
        self,
        raw_attributes: XmlAttributes,
    ) -> Result<(Option<String>, Vec<String>, CacheMarkup)> {
        let (declared, point_count_markup) = self
            .point_count
            .ok_or_else(|| ChartError::MissingElement("c:ptCount".to_owned()))?;
        let actual = u32::try_from(self.points.len()).map_err(|_| ChartError::InvalidValue {
            element: "c:ptCount".to_owned(),
            value: self.points.len().to_string(),
        })?;
        if declared < actual {
            return Err(invalid_attribute("ptCount", "val", declared.to_string()));
        }
        let mut values = Vec::with_capacity(self.points.len());
        let mut point_indexes = Vec::with_capacity(self.points.len());
        let mut point_markup = Vec::with_capacity(self.points.len());
        let mut previous = None;
        for (index, value, markup) in self.points {
            if index >= declared || previous.is_some_and(|last| index <= last) {
                return Err(invalid_attribute("pt", "idx", index.to_string()));
            }
            previous = Some(index);
            values.push(value);
            point_indexes.push(index);
            point_markup.push(markup);
        }
        let (format_code, format_markup) = self
            .format_code
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        let format_code_omitted = self.numeric && format_code.is_none();
        Ok((
            format_code,
            values,
            CacheMarkup {
                raw_attributes,
                raw_children: raw_children_in_schema_order(
                    &self.raw_children,
                    self.point_base + point_markup.len(),
                ),
                format_code: format_markup,
                format_code_omitted,
                point_count: point_count_markup,
                declared_point_count: Some(declared),
                point_indexes,
                points: point_markup,
            },
        ))
    }
}

fn parse_point(xml: &[u8], inherited: &NamespaceBindings) -> Result<(u32, String, PointMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), b"pt") => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let index = required_u32_attribute(&element, "pt", b"idx")?;
                let raw_attributes = capture_attributes_except(&element, b"idx")?;
                let mut value: Option<(String, TextMarkup)> = None;
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            if name.as_deref() == Some(b"v") {
                                set_once(
                                    &mut value,
                                    parse_text_element(&raw, b"v", &namespaces)?,
                                    "c:v",
                                )?;
                                boundary = 1;
                            } else {
                                raw_children.push(boundary, raw);
                            }
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            if name.as_deref() == Some(b"v") {
                                set_once(
                                    &mut value,
                                    parse_text_element(&raw, b"v", &namespaces)?,
                                    "c:v",
                                )?;
                                boundary = 1;
                            } else {
                                raw_children.push(boundary, raw);
                            }
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), b"pt") => {
                            let (value, value_markup) = value
                                .ok_or_else(|| ChartError::MissingElement("c:v".to_owned()))?;
                            return Ok((
                                index,
                                value,
                                PointMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(&raw_children, 1),
                                    value: value_markup,
                                },
                            ));
                        }
                        Event::Eof => return Err(missing_end("c:pt")),
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), b"pt") => {
                return Err(ChartError::MissingElement("c:v".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement("c:pt".to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

fn parse_text_element(
    xml: &[u8],
    local: &[u8],
    inherited: &NamespaceBindings,
) -> Result<(String, TextMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), local) => {
                typed_rewrite_bindings(&element, inherited)?;
                let raw_attributes = capture_attributes(&element)?;
                let mut value = String::new();
                let mut raw_children = OrderedRawChildren::default();
                let mut seen_text = false;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Text(text) => {
                            value.push_str(&decode_plain(&text));
                            seen_text = true;
                        }
                        Event::CData(text) => {
                            let decoded =
                                text.decode().map_err(|error| ChartError::InvalidValue {
                                    element: format!("c:{}", String::from_utf8_lossy(local)),
                                    value: error.to_string(),
                                })?;
                            value.push_str(&decoded);
                            seen_text = true;
                        }
                        Event::GeneralRef(reference) => {
                            value.push_str(&resolve_entity(&reference));
                            seen_text = true;
                        }
                        event @ (Event::Comment(_) | Event::PI(_)) => {
                            raw_children.push(usize::from(seen_text), capture_event(event)?);
                        }
                        Event::Start(child) | Event::Empty(child) => {
                            return Err(ChartError::UnexpectedElement(element_name(&child)));
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), local) => {
                            return Ok((
                                value,
                                TextMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(&raw_children, 1),
                                },
                            ));
                        }
                        Event::Eof => {
                            return Err(missing_end(&format!(
                                "c:{}",
                                String::from_utf8_lossy(local)
                            )));
                        }
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), local) => {
                typed_rewrite_bindings(&element, inherited)?;
                return Ok((
                    String::new(),
                    TextMarkup {
                        raw_attributes: capture_attributes(&element)?,
                        raw_children: OrderedRawChildren::default(),
                    },
                ));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(format!(
                    "c:{}",
                    String::from_utf8_lossy(local)
                )));
            }
            _ => {}
        }
        buffer.clear();
    }
}

struct ParsedWrapper {
    choice: Option<(Vec<u8>, Vec<u8>)>,
    markup: WrapperMarkup,
    namespaces: NamespaceBindings,
}

fn parse_wrapper(
    xml: &[u8],
    local: &[u8],
    choices: &[&[u8]],
    inherited: &NamespaceBindings,
) -> Result<ParsedWrapper> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), local) => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let raw_attributes = capture_attributes(&element)?;
                let mut choice = None;
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            if let Some(name) =
                                name.filter(|name| choices.contains(&name.as_slice()))
                            {
                                if choice.is_some() {
                                    return Err(ChartError::DuplicateElement(format!(
                                        "c:{} reference",
                                        String::from_utf8_lossy(local)
                                    )));
                                }
                                choice = Some((name, raw));
                                boundary = 1;
                            } else {
                                raw_children.push(boundary, raw);
                            }
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            if let Some(name) =
                                name.filter(|name| choices.contains(&name.as_slice()))
                            {
                                if choice.is_some() {
                                    return Err(ChartError::DuplicateElement(format!(
                                        "c:{} reference",
                                        String::from_utf8_lossy(local)
                                    )));
                                }
                                choice = Some((name, raw));
                                boundary = 1;
                            } else {
                                raw_children.push(boundary, raw);
                            }
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), local) => {
                            return Ok(ParsedWrapper {
                                choice,
                                markup: WrapperMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(&raw_children, 1),
                                },
                                namespaces,
                            });
                        }
                        Event::Eof => {
                            return Err(missing_end(&format!(
                                "c:{}",
                                String::from_utf8_lossy(local)
                            )));
                        }
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), local) => {
                let namespaces = chart_bindings(inherited, &element)?;
                return Ok(ParsedWrapper {
                    choice: None,
                    markup: WrapperMarkup {
                        raw_attributes: capture_attributes(&element)?,
                        raw_children: OrderedRawChildren::default(),
                    },
                    namespaces,
                });
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(format!(
                    "c:{}",
                    String::from_utf8_lossy(local)
                )));
            }
            _ => {}
        }
        buffer.clear();
    }
}

fn write_string_cache(
    writer: &mut Writer<Vec<u8>>,
    values: &[String],
    markup: &ReferenceMarkup,
) -> Result<()> {
    let (declared_count, indexes) = cache_layout(markup, values.len())?;
    let mut start = BytesStart::new("c:strCache");
    push_attributes(&mut start, &markup.cache_attributes);
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.cache_children.at(0))?;
    write_scalar(
        writer,
        "c:ptCount",
        &declared_count.to_string(),
        Some(&markup.point_count),
    )?;
    emit_cache_point_raw(writer, markup, 1, values.len(), 0)?;
    for (position, value) in values.iter().enumerate() {
        let default_markup = PointMarkup::default();
        write_point(
            writer,
            indexes[position],
            value,
            markup.points.get(position).unwrap_or(&default_markup),
        )?;
        emit_cache_point_raw(writer, markup, 1, values.len(), position + 1)?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("c:strCache")))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn write_numeric_cache(
    writer: &mut Writer<Vec<u8>>,
    data: &NumericData,
    markup: &ReferenceMarkup,
) -> Result<()> {
    let (declared_count, indexes) = cache_layout(markup, data.values.len())?;
    let mut start = BytesStart::new("c:numCache");
    push_attributes(&mut start, &markup.cache_attributes);
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.cache_children.at(0))?;
    if !markup.format_code_omitted || data.format_code != "General" {
        let default_format_markup = TextMarkup::default();
        write_text(
            writer,
            "c:formatCode",
            &data.format_code,
            markup
                .format_code
                .as_ref()
                .unwrap_or(&default_format_markup),
        )?;
    }
    emit_raw(writer, markup.cache_children.at(1))?;
    write_scalar(
        writer,
        "c:ptCount",
        &declared_count.to_string(),
        Some(&markup.point_count),
    )?;
    emit_cache_point_raw(writer, markup, 2, data.values.len(), 0)?;
    for (position, value) in data.values.iter().enumerate() {
        let default_markup = PointMarkup::default();
        write_point(
            writer,
            indexes[position],
            &value.to_string(),
            markup.points.get(position).unwrap_or(&default_markup),
        )?;
        emit_cache_point_raw(writer, markup, 2, data.values.len(), position + 1)?;
    }
    writer
        .write_event(Event::End(BytesEnd::new("c:numCache")))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn emit_cache_point_raw(
    writer: &mut Writer<Vec<u8>>,
    markup: &ReferenceMarkup,
    point_base: usize,
    current_count: usize,
    completed_points: usize,
) -> Result<()> {
    let original_count = markup.points.len();
    if current_count == 0 {
        for boundary in point_base..=point_base + original_count {
            emit_raw(writer, markup.cache_children.at(boundary))?;
        }
    } else if completed_points == 0 {
        if original_count > 0 {
            emit_raw(writer, markup.cache_children.at(point_base))?;
        }
    } else if completed_points < current_count {
        if completed_points < original_count {
            emit_raw(
                writer,
                markup.cache_children.at(point_base + completed_points),
            )?;
        }
    } else {
        let first_tail = if original_count == 0 {
            point_base
        } else {
            point_base + current_count.min(original_count)
        };
        for boundary in first_tail..=point_base + original_count {
            emit_raw(writer, markup.cache_children.at(boundary))?;
        }
    }
    Ok(())
}

fn write_point(
    writer: &mut Writer<Vec<u8>>,
    index: u32,
    value: &str,
    markup: &PointMarkup,
) -> Result<()> {
    let index = index.to_string();
    let mut start = BytesStart::new("c:pt");
    start.push_attribute(("idx", index.as_str()));
    push_attributes(&mut start, &markup.raw_attributes);
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.raw_children.at(0))?;
    write_text(writer, "c:v", value, &markup.value)?;
    emit_raw(writer, markup.raw_children.at(1))?;
    writer
        .write_event(Event::End(BytesEnd::new("c:pt")))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn cache_layout(markup: &ReferenceMarkup, value_count: usize) -> Result<(u32, Vec<u32>)> {
    if markup.point_indexes.len() == value_count
        && let Some(declared) = markup.declared_point_count
    {
        return Ok((declared, markup.point_indexes.clone()));
    }
    let declared = u32::try_from(value_count).map_err(|_| ChartError::InvalidValue {
        element: "c:ptCount".to_owned(),
        value: value_count.to_string(),
    })?;
    Ok((declared, (0..declared).collect()))
}

fn write_text(
    writer: &mut Writer<Vec<u8>>,
    tag: &str,
    value: &str,
    markup: &TextMarkup,
) -> Result<()> {
    let mut start = BytesStart::new(tag);
    push_attributes(&mut start, &markup.raw_attributes);
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.raw_children.at(0))?;
    writer
        .write_event(Event::Text(BytesText::new(value)))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.raw_children.at(1))?;
    writer
        .write_event(Event::End(BytesEnd::new(tag)))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn write_wrapper_start(
    writer: &mut Writer<Vec<u8>>,
    tag: &str,
    markup: &WrapperMarkup,
) -> Result<()> {
    let mut start = BytesStart::new(tag);
    push_attributes(&mut start, &markup.raw_attributes);
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, markup.raw_children.at(0))
}

fn write_wrapper_end(
    writer: &mut Writer<Vec<u8>>,
    tag: &str,
    markup: &WrapperMarkup,
) -> Result<()> {
    emit_raw(writer, markup.raw_children.at(1))?;
    writer
        .write_event(Event::End(BytesEnd::new(tag)))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn validate_formula(formula: &str, element: &str) -> Result<()> {
    if formula.trim().is_empty() {
        return Err(ChartError::InvalidValue {
            element: element.to_owned(),
            value: formula.to_owned(),
        });
    }
    validate_xml_text(formula, element)
}

fn validate_format_code(format_code: &str) -> Result<()> {
    validate_xml_text(format_code, "c:formatCode")
}

fn validate_xml_text(value: &str, element: &str) -> Result<()> {
    if value.chars().all(|character| {
        matches!(
            character,
            '\u{9}' | '\u{A}' | '\u{D}' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..='\u{10FFFF}'
        )
    }) {
        return Ok(());
    }
    Err(ChartError::InvalidValue {
        element: element.to_owned(),
        value: value.to_owned(),
    })
}

fn validate_numeric_values(values: &[f64]) -> Result<()> {
    if let Some(value) = values.iter().find(|value| !value.is_finite()) {
        return Err(ChartError::InvalidValue {
            element: "c:v".to_owned(),
            value: value.to_string(),
        });
    }
    Ok(())
}

fn validate_point_count(count: usize, element: &str) -> Result<()> {
    u32::try_from(count)
        .map(|_| ())
        .map_err(|_| ChartError::InvalidValue {
            element: element.to_owned(),
            value: count.to_string(),
        })
}

fn parse_u32_scalar(xml: &[u8], local: &str) -> Result<(u32, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    let parsed = value
        .parse::<u32>()
        .map_err(|_| invalid_attribute(local, "val", value))?;
    Ok((parsed, markup))
}

fn required_u32_attribute(element: &BytesStart<'_>, local: &str, attribute: &[u8]) -> Result<u32> {
    let value = attribute_value(element, attribute)?.ok_or_else(|| {
        invalid_attribute(
            local,
            &String::from_utf8_lossy(attribute),
            "<missing>".to_owned(),
        )
    })?;
    value
        .parse::<u32>()
        .map_err(|_| invalid_attribute(local, &String::from_utf8_lossy(attribute), value))
}

fn chart_root_prefix(element: &BytesStart<'_>) -> Result<Vec<u8>> {
    let name = element.name();
    let qualified = name.as_ref();
    let prefix = qualified
        .iter()
        .position(|byte| *byte == b':')
        .map(|position| qualified[..position].to_vec())
        .unwrap_or_default();
    let declaration = if prefix.is_empty() {
        b"xmlns".to_vec()
    } else {
        let mut declaration = b"xmlns:".to_vec();
        declaration.extend_from_slice(&prefix);
        declaration
    };
    if let Some(namespace) = attribute_value(element, &declaration)?
        && !oxml_core::xml::is_same_ooxml_namespace_str(&namespace, C_NS)
    {
        return Err(invalid_attribute(
            &element_name(element),
            "namespace",
            namespace,
        ));
    }
    reject_conflicting_prefix(element, b"c", C_NS)?;
    Ok(prefix)
}

fn typed_rewrite_bindings(
    element: &BytesStart<'_>,
    inherited: &NamespaceBindings,
) -> Result<NamespaceBindings> {
    chart_root_prefix(element)?;
    if !element_is_in_namespace(element, C_NS, inherited)? {
        return Err(ChartError::UnexpectedElement(element_name(element)));
    }
    let bindings = chart_bindings(inherited, element)?;
    require_fixed_namespace(&bindings, b"c", C_NS, element)?;
    Ok(bindings)
}

fn chart_namespace_defaults() -> NamespaceBindings {
    vec![
        (b"c".to_vec(), C_NS.to_owned()),
        (b"a".to_vec(), A_NS.to_owned()),
        (b"r".to_vec(), R_NS.to_owned()),
    ]
}

fn chart_namespaces_with_declarations(declarations: &XmlAttributes) -> NamespaceBindings {
    let mut namespaces = chart_namespace_defaults();
    namespaces.extend(declarations.iter().map(|(name, uri)| {
        let prefix = name.strip_prefix("xmlns:").unwrap_or_default();
        (prefix.as_bytes().to_vec(), uri.clone())
    }));
    namespaces
}

fn chart_bindings(
    inherited: &NamespaceBindings,
    element: &BytesStart<'_>,
) -> Result<NamespaceBindings> {
    let mut bindings = chart_namespace_defaults();
    for (prefix, namespace) in inherited
        .iter()
        .cloned()
        .chain(namespace_bindings(element)?)
    {
        upsert_namespace_binding(&mut bindings, prefix, namespace);
    }
    Ok(bindings)
}

fn root_chart_bindings(
    xml: &[u8],
    local: &[u8],
    inherited: &NamespaceBindings,
) -> Result<NamespaceBindings> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) | Event::Empty(element)
                if matches_local_name(element.name().as_ref(), local) =>
            {
                if !element_is_in_namespace(&element, C_NS, inherited)? {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                return chart_bindings(inherited, &element);
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(format!(
                    "c:{}",
                    String::from_utf8_lossy(local)
                )));
            }
            _ => {}
        }
        buffer.clear();
    }
}

fn chart_child_local(
    element: &BytesStart<'_>,
    inherited: &NamespaceBindings,
) -> Result<Option<Vec<u8>>> {
    Ok(element_is_in_namespace(element, C_NS, inherited)?
        .then(|| local_name(element.name().as_ref()).to_vec()))
}

fn capture_fixed_root_attributes(
    start: &BytesStart<'_>,
    fixed: &[&str],
) -> Result<(XmlAttributes, XmlAttributes)> {
    let mut attributes = Vec::new();
    let mut namespaces = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let name = std::str::from_utf8(attribute.key.as_ref())
            .map_err(OxmlError::from)?
            .to_owned();
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
            .map_err(OxmlError::from)?
            .into_owned();
        if fixed.contains(&name.as_str()) {
            continue;
        }
        if name == "xmlns" || name.starts_with("xmlns:") {
            namespaces.push((name, value));
        } else {
            attributes.push((name, value));
        }
    }
    Ok((attributes, namespaces))
}

fn require_fixed_namespace(
    bindings: &NamespaceBindings,
    prefix: &[u8],
    expected: &str,
    element: &BytesStart<'_>,
) -> Result<()> {
    let actual = bindings
        .iter()
        .find(|(candidate, _)| candidate.as_slice() == prefix)
        .map(|(_, namespace)| namespace.as_str());
    if actual.is_some_and(|uri| oxml_core::xml::is_same_ooxml_namespace_str(uri, expected)) {
        return Ok(());
    }
    Err(invalid_attribute(
        &element_name(element),
        &format!("xmlns:{}", String::from_utf8_lossy(prefix)),
        actual.unwrap_or("<missing>").to_owned(),
    ))
}

fn standalone_namespace_declarations(bindings: &NamespaceBindings) -> Result<XmlAttributes> {
    bindings
        .iter()
        .filter(|(prefix, _)| prefix != b"c" && prefix != b"a" && prefix != b"r")
        .map(|(prefix, namespace)| {
            let prefix = std::str::from_utf8(prefix).map_err(OxmlError::from)?;
            let name = if prefix.is_empty() {
                "xmlns".to_owned()
            } else {
                format!("xmlns:{prefix}")
            };
            Ok((name, namespace.clone()))
        })
        .collect()
}

fn capture_fixed_attributes(start: &BytesStart<'_>, fixed: &[&str]) -> Result<XmlAttributes> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let name = std::str::from_utf8(attribute.key.as_ref())
            .map_err(OxmlError::from)?
            .to_owned();
        if fixed.contains(&name.as_str()) {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
            .map_err(OxmlError::from)?
            .into_owned();
        attributes.push((name, value));
    }
    Ok(attributes)
}

/// A producer-compatible ChartML axis identifier.
///
/// ECMA-376 names an unsigned value, but PowerPoint emits signed 32-bit
/// lexical values in real chart parts. The accepted domain covers both forms.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct AxisId(i64);

impl AxisId {
    pub fn new(value: i64) -> Result<Self> {
        if (i64::from(i32::MIN)..=i64::from(u32::MAX)).contains(&value) {
            Ok(Self(value))
        } else {
            Err(ChartError::InvalidValue {
                element: "c:axId".to_owned(),
                value: value.to_string(),
            })
        }
    }

    pub const fn value(self) -> i64 {
        self.0
    }
}

/// Whether bars extend along the category or value axis.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum BarDirection {
    Bar,
    Column,
}

impl BarDirection {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "bar" => Some(Self::Bar),
            "col" => Some(Self::Column),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Bar => "bar",
            Self::Column => "col",
        }
    }
}

/// Grouping modes supported by a two-dimensional bar plot.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum BarGrouping {
    Clustered,
    PercentStacked,
    Stacked,
    Standard,
}

impl BarGrouping {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "clustered" => Some(Self::Clustered),
            "percentStacked" => Some(Self::PercentStacked),
            "stacked" => Some(Self::Stacked),
            "standard" => Some(Self::Standard),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Clustered => "clustered",
            Self::PercentStacked => "percentStacked",
            Self::Stacked => "stacked",
            Self::Standard => "standard",
        }
    }
}

/// Grouping modes shared by line and later area plots.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum Grouping {
    PercentStacked,
    Stacked,
    Standard,
}

impl Grouping {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "percentStacked" => Some(Self::PercentStacked),
            "stacked" => Some(Self::Stacked),
            "standard" => Some(Self::Standard),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::PercentStacked => "percentStacked",
            Self::Stacked => "stacked",
            Self::Standard => "standard",
        }
    }
}

/// Display style for a two-dimensional scatter plot.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ScatterStyle {
    Line,
    LineMarker,
    Marker,
    None,
    Smooth,
    SmoothMarker,
}

impl ScatterStyle {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "line" => Some(Self::Line),
            "lineMarker" => Some(Self::LineMarker),
            "marker" => Some(Self::Marker),
            "none" => Some(Self::None),
            "smooth" => Some(Self::Smooth),
            "smoothMarker" => Some(Self::SmoothMarker),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Line => "line",
            Self::LineMarker => "lineMarker",
            Self::Marker => "marker",
            Self::None => "none",
            Self::Smooth => "smooth",
            Self::SmoothMarker => "smoothMarker",
        }
    }
}

/// Display style for a two-dimensional radar plot.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RadarStyle {
    Filled,
    Marker,
    Standard,
}

impl RadarStyle {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "filled" => Some(Self::Filled),
            "marker" => Some(Self::Marker),
            "standard" => Some(Self::Standard),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Filled => "filled",
            Self::Marker => "marker",
            Self::Standard => "standard",
        }
    }
}

/// A supported two-dimensional plot owned by one plot area.
#[derive(Clone, Debug, PartialEq)]
pub enum Plot {
    Bar {
        direction: BarDirection,
        grouping: BarGrouping,
        gap_width: u16,
        overlap: i8,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
        axis_ids: [AxisId; 2],
    },
    Line {
        grouping: Grouping,
        marker: bool,
        smooth: bool,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
        axis_ids: [AxisId; 2],
    },
    Pie {
        first_slice_angle: u16,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
    },
    Doughnut {
        first_slice_angle: u16,
        hole_size: u8,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
    },
    Area {
        grouping: Grouping,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
        axis_ids: [AxisId; 2],
    },
    Scatter {
        style: ScatterStyle,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
        axis_ids: [AxisId; 2],
    },
    Radar {
        style: RadarStyle,
        series: Vec<Series>,
        data_labels: Option<CT_DLbls>,
        axis_ids: [AxisId; 2],
    },
}

impl Plot {
    pub fn bar(
        direction: BarDirection,
        grouping: BarGrouping,
        series: Vec<Series>,
        axis_ids: [AxisId; 2],
    ) -> Result<Self> {
        let plot = Self::Bar {
            direction,
            grouping,
            gap_width: 150,
            overlap: 0,
            series,
            data_labels: None,
            axis_ids,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn line(grouping: Grouping, series: Vec<Series>, axis_ids: [AxisId; 2]) -> Result<Self> {
        let plot = Self::Line {
            grouping,
            marker: false,
            smooth: false,
            series,
            data_labels: None,
            axis_ids,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn pie(series: Vec<Series>) -> Result<Self> {
        let plot = Self::Pie {
            first_slice_angle: 0,
            series,
            data_labels: None,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn doughnut(series: Vec<Series>) -> Result<Self> {
        let plot = Self::Doughnut {
            first_slice_angle: 0,
            hole_size: 50,
            series,
            data_labels: None,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn area(grouping: Grouping, series: Vec<Series>, axis_ids: [AxisId; 2]) -> Result<Self> {
        let plot = Self::Area {
            grouping,
            series,
            data_labels: None,
            axis_ids,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn scatter(
        style: ScatterStyle,
        series: Vec<Series>,
        axis_ids: [AxisId; 2],
    ) -> Result<Self> {
        let plot = Self::Scatter {
            style,
            series,
            data_labels: None,
            axis_ids,
        };
        plot.validate()?;
        Ok(plot)
    }

    pub fn radar(style: RadarStyle, series: Vec<Series>, axis_ids: [AxisId; 2]) -> Result<Self> {
        let plot = Self::Radar {
            style,
            series,
            data_labels: None,
            axis_ids,
        };
        plot.validate()?;
        Ok(plot)
    }

    fn axis_ids(&self) -> Option<[AxisId; 2]> {
        match self {
            Self::Bar { axis_ids, .. }
            | Self::Line { axis_ids, .. }
            | Self::Area { axis_ids, .. }
            | Self::Scatter { axis_ids, .. }
            | Self::Radar { axis_ids, .. } => Some(*axis_ids),
            Self::Pie { .. } | Self::Doughnut { .. } => None,
        }
    }

    fn validate(&self) -> Result<()> {
        let (series, labels, axis_ids) = match self {
            Self::Bar {
                gap_width,
                overlap,
                series,
                data_labels,
                axis_ids,
                ..
            } => {
                if *gap_width > 500 {
                    return Err(ChartError::InvalidValue {
                        element: "c:gapWidth".to_owned(),
                        value: gap_width.to_string(),
                    });
                }
                if !(-100..=100).contains(overlap) {
                    return Err(ChartError::InvalidValue {
                        element: "c:overlap".to_owned(),
                        value: overlap.to_string(),
                    });
                }
                (series, data_labels, Some(axis_ids))
            }
            Self::Line {
                series,
                data_labels,
                axis_ids,
                ..
            } => (series, data_labels, Some(axis_ids)),
            Self::Pie {
                first_slice_angle,
                series,
                data_labels,
            } => {
                if *first_slice_angle > 360 {
                    return Err(ChartError::InvalidValue {
                        element: "c:firstSliceAng".to_owned(),
                        value: first_slice_angle.to_string(),
                    });
                }
                (series, data_labels, None)
            }
            Self::Doughnut {
                first_slice_angle,
                hole_size,
                series,
                data_labels,
            } => {
                if *first_slice_angle > 360 {
                    return Err(ChartError::InvalidValue {
                        element: "c:firstSliceAng".to_owned(),
                        value: first_slice_angle.to_string(),
                    });
                }
                if !(10..=90).contains(hole_size) {
                    return Err(ChartError::InvalidValue {
                        element: "c:holeSize".to_owned(),
                        value: hole_size.to_string(),
                    });
                }
                (series, data_labels, None)
            }
            Self::Area {
                series,
                data_labels,
                axis_ids,
                ..
            }
            | Self::Radar {
                series,
                data_labels,
                axis_ids,
                ..
            } => (series, data_labels, Some(axis_ids)),
            Self::Scatter {
                series,
                data_labels,
                axis_ids,
                ..
            } => {
                for item in series {
                    if !matches!(item.categories, Some(AxisData::Numeric(_))) {
                        return Err(ChartError::InvalidValue {
                            element: "c:xVal".to_owned(),
                            value: "scatter series requires numeric x values".to_owned(),
                        });
                    }
                }
                (series, data_labels, Some(axis_ids))
            }
        };
        if series.is_empty() {
            return Err(ChartError::MissingElement("c:ser".to_owned()));
        }
        let scatter_plot = matches!(self, Self::Scatter { .. });
        for item in series {
            if item.bubble_size.is_some() || item.opaque_bubble_size {
                return Err(ChartError::InvalidValue {
                    element: "c:bubbleSize".to_owned(),
                    value: "bubble size is only valid in an opaque bubble plot".to_owned(),
                });
            }
            if item.uses_scatter_wrappers && !scatter_plot {
                return Err(ChartError::InvalidValue {
                    element: "c:ser".to_owned(),
                    value: "x/y wrappers are only valid in scatter plots".to_owned(),
                });
            }
            if scatter_plot && item.parsed_from_xml && !item.uses_scatter_wrappers {
                return Err(ChartError::InvalidValue {
                    element: "c:ser".to_owned(),
                    value: "scatter plots require xVal/yVal wrappers".to_owned(),
                });
            }
        }
        if let Some(axis_ids) = axis_ids {
            if axis_ids[0] == axis_ids[1] {
                return Err(ChartError::DuplicateElement(format!(
                    "c:axId {}",
                    axis_ids[0].value()
                )));
            }
            for id in axis_ids {
                AxisId::new(id.value())?;
            }
        }
        if let Some(labels) = labels {
            labels.validate()?;
        }
        for item in series {
            item.values.validate()?;
        }
        Ok(())
    }
}

/// The concrete ChartML root used by an axis.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum AxisKind {
    Category,
    Value,
    Date,
    Series,
}

impl AxisKind {
    fn parse(local: &[u8]) -> Option<Self> {
        match local {
            b"catAx" => Some(Self::Category),
            b"valAx" => Some(Self::Value),
            b"dateAx" => Some(Self::Date),
            b"serAx" => Some(Self::Series),
            _ => None,
        }
    }

    const fn local(self) -> &'static str {
        match self {
            Self::Category => "catAx",
            Self::Value => "valAx",
            Self::Date => "dateAx",
            Self::Series => "serAx",
        }
    }
}

/// Direction of values along an axis scale.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum Orientation {
    #[default]
    MinMax,
    MaxMin,
}

impl Orientation {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "minMax" => Some(Self::MinMax),
            "maxMin" => Some(Self::MaxMin),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::MinMax => "minMax",
            Self::MaxMin => "maxMin",
        }
    }
}

/// Which side of the plot area carries an axis.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum AxisPosition {
    Bottom,
    Left,
    Right,
    Top,
}

impl AxisPosition {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "b" => Some(Self::Bottom),
            "l" => Some(Self::Left),
            "r" => Some(Self::Right),
            "t" => Some(Self::Top),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Bottom => "b",
            Self::Left => "l",
            Self::Right => "r",
            Self::Top => "t",
        }
    }
}

/// Placement of a major or minor tick relative to its axis line.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum TickMark {
    Cross,
    Inside,
    #[default]
    None,
    Outside,
}

impl TickMark {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "cross" => Some(Self::Cross),
            "in" => Some(Self::Inside),
            "none" => Some(Self::None),
            "out" => Some(Self::Outside),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Cross => "cross",
            Self::Inside => "in",
            Self::None => "none",
            Self::Outside => "out",
        }
    }
}

/// Placement of tick labels relative to an axis.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum TickLabelPosition {
    High,
    Low,
    #[default]
    NextTo,
    None,
}

impl TickLabelPosition {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "high" => Some(Self::High),
            "low" => Some(Self::Low),
            "nextTo" => Some(Self::NextTo),
            "none" => Some(Self::None),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::High => "high",
            Self::Low => "low",
            Self::NextTo => "nextTo",
            Self::None => "none",
        }
    }
}

/// The modelled values of `c:scaling`.
#[derive(Clone, Debug)]
pub struct Scaling {
    pub log_base: Option<f64>,
    pub orientation: Orientation,
    pub maximum: Option<f64>,
    pub minimum: Option<f64>,
    log_base_markup: Option<ScalarMarkup>,
    orientation_markup: Option<ScalarMarkup>,
    maximum_markup: Option<ScalarMarkup>,
    minimum_markup: Option<ScalarMarkup>,
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
}

impl PartialEq for Scaling {
    fn eq(&self, other: &Self) -> bool {
        self.log_base == other.log_base
            && self.orientation == other.orientation
            && self.maximum == other.maximum
            && self.minimum == other.minimum
            && optional_scalar_markup_eq(&self.log_base_markup, &other.log_base_markup)
            && optional_scalar_markup_eq(&self.orientation_markup, &other.orientation_markup)
            && optional_scalar_markup_eq(&self.maximum_markup, &other.maximum_markup)
            && optional_scalar_markup_eq(&self.minimum_markup, &other.minimum_markup)
            && self.raw_attributes == other.raw_attributes
            && self.raw_children == other.raw_children
    }
}

impl Default for Scaling {
    fn default() -> Self {
        Self {
            log_base: None,
            orientation: Orientation::MinMax,
            maximum: None,
            minimum: None,
            log_base_markup: None,
            orientation_markup: None,
            maximum_markup: None,
            minimum_markup: None,
            raw_attributes: Vec::new(),
            raw_children: OrderedRawChildren::default(),
        }
    }
}

/// Shape properties on a major or minor gridline container.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ChartLines {
    pub sp_pr: Option<CT_ShapeProperties>,
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
}

/// Number format applied to axis values and labels.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct NumberFormat {
    pub format_code: String,
    pub source_linked: bool,
    raw_attributes: XmlAttributes,
    raw_content: Vec<Vec<u8>>,
}

/// Placement of a chart data label relative to its data point.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DataLabelPosition {
    BestFit,
    Bottom,
    Center,
    InsideBase,
    InsideEnd,
    Left,
    OutsideEnd,
    Right,
    Top,
}

impl DataLabelPosition {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "bestFit" => Some(Self::BestFit),
            "b" => Some(Self::Bottom),
            "ctr" => Some(Self::Center),
            "inBase" => Some(Self::InsideBase),
            "inEnd" => Some(Self::InsideEnd),
            "l" => Some(Self::Left),
            "outEnd" => Some(Self::OutsideEnd),
            "r" => Some(Self::Right),
            "t" => Some(Self::Top),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::BestFit => "bestFit",
            Self::Bottom => "b",
            Self::Center => "ctr",
            Self::InsideBase => "inBase",
            Self::InsideEnd => "inEnd",
            Self::Left => "l",
            Self::OutsideEnd => "outEnd",
            Self::Right => "r",
            Self::Top => "t",
        }
    }
}

/// Collection-level data-label defaults for one chart series or plot.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct CT_DLbls {
    pub number_format: Option<NumberFormat>,
    pub position: Option<DataLabelPosition>,
    pub separator: Option<String>,
    pub show_legend_key: bool,
    pub show_value: bool,
    pub show_category_name: bool,
    pub show_series_name: bool,
    pub show_percent: bool,
    pub show_bubble_size: bool,
    position_markup: Option<ScalarMarkup>,
    show_legend_key_markup: Option<ScalarMarkup>,
    show_value_markup: Option<ScalarMarkup>,
    show_category_name_markup: Option<ScalarMarkup>,
    show_series_name_markup: Option<ScalarMarkup>,
    show_percent_markup: Option<ScalarMarkup>,
    show_bubble_size_markup: Option<ScalarMarkup>,
    separator_markup: Option<TextMarkup>,
    raw_attributes: XmlAttributes,
    namespace_declarations: XmlAttributes,
    raw_children: OrderedRawChildren,
}

/// How a chart displays cells whose cached values are blank.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum DispBlanksAs {
    #[default]
    Gap,
    Zero,
    Span,
}

impl DispBlanksAs {
    fn parse(value: &str) -> Option<Self> {
        match value {
            "gap" => Some(Self::Gap),
            "zero" => Some(Self::Zero),
            "span" => Some(Self::Span),
            _ => None,
        }
    }

    const fn as_str(self) -> &'static str {
        match self {
            Self::Gap => "gap",
            Self::Zero => "zero",
            Self::Span => "span",
        }
    }
}

/// A chart title with plain-text authoring and preserved unsupported children.
#[derive(Clone, Debug, Default, Eq, PartialEq)]
pub struct CT_Title {
    text: Option<CT_TextBody>,
    raw_attributes: Vec<(String, String)>,
    raw_children: OrderedRawChildren,
}

/// Preserved lexical and ordered-raw state for one typed plot.
#[derive(Clone, Debug, Default, PartialEq)]
struct PlotMarkup {
    raw_attributes: XmlAttributes,
    raw_children: OrderedRawChildren,
    direction: Option<ScalarMarkup>,
    grouping: Option<ScalarMarkup>,
    gap_width: Option<ScalarMarkup>,
    overlap: Option<ScalarMarkup>,
    marker: Option<ScalarMarkup>,
    smooth: Option<ScalarMarkup>,
    first_slice_angle: Option<ScalarMarkup>,
    hole_size: Option<ScalarMarkup>,
    style: Option<ScalarMarkup>,
    axis_ids: Vec<AxisIdMarkup>,
    original_series_keys: Vec<(u32, u32)>,
    original_axis_ids: Vec<AxisId>,
    parsed_bar: Option<bool>,
    parsed_remaining: Option<&'static str>,
}

/// A plot-area shell. F-119 through F-122 replace selected raw slots with types.
#[derive(Clone, Debug, PartialEq)]
pub struct CT_PlotArea {
    raw_attributes: Vec<(String, String)>,
    raw_children: OrderedRawChildren,
    namespace_bindings: NamespaceBindings,
    plots: Option<Vec<Plot>>,
    plot_markup: Vec<PlotMarkup>,
    axes: Vec<Axis>,
}

/// The five ChartML legend positions.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum LegendPosition {
    #[default]
    Right,
    Left,
    Top,
    Bottom,
    TopRight,
}

impl LegendPosition {
    /// The ChartML lexical value.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Right => "r",
            Self::Left => "l",
            Self::Top => "t",
            Self::Bottom => "b",
            Self::TopRight => "tr",
        }
    }
    /// Parse one of the five supported lexical values.
    pub fn parse(value: &str) -> Result<Self> {
        match value {
            "r" => Ok(Self::Right),
            "l" => Ok(Self::Left),
            "t" => Ok(Self::Top),
            "b" => Ok(Self::Bottom),
            "tr" => Ok(Self::TopRight),
            _ => Err(invalid_authoring_value(format!(
                "unknown legend position {value}"
            ))),
        }
    }
}

/// Effective legend settings. An absent legend has right/false defaults.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct LegendSettings {
    pub visible: bool,
    pub position: LegendPosition,
    pub overlay: bool,
}

fn legend_scalar_value(xml: &[u8], node: &ChartSourceNode) -> Result<String> {
    let mut reader = Reader::from_reader(&xml[node.start..node.end]);
    let value = match reader.read_event().map_err(OxmlError::from)? {
        Event::Start(element) | Event::Empty(element) => attribute_value(&element, b"val")?
            .unwrap_or_else(|| {
                if node.local == b"legendPos" {
                    "r".into()
                } else {
                    "1".into()
                }
            }),
        _ => return Err(invalid_authoring_value("legend scalar root")),
    };
    loop {
        match reader.read_event().map_err(OxmlError::from)? {
            Event::End(_) | Event::Comment(_) | Event::PI(_) => {}
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {}
            Event::Eof => return Ok(value),
            _ => {
                return Err(invalid_authoring_value(
                    "legend scalar has non-scalar content",
                ));
            }
        }
    }
}

fn legend_settings_at(
    xml: &[u8],
    nodes: &[ChartSourceNode],
    legend: usize,
) -> Result<LegendSettings> {
    let mut settings = LegendSettings {
        visible: true,
        ..LegendSettings::default()
    };
    let mut position = None;
    let mut overlay = None;
    for (index, node) in nodes
        .iter()
        .enumerate()
        .filter(|(_, n)| n.parent == Some(legend) && n.qualified)
    {
        if node.local != b"legendPos" && node.local != b"overlay" {
            continue;
        }
        if nodes.iter().any(|child| child.parent == Some(index)) {
            return Err(invalid_authoring_value("legend scalar has child elements"));
        }
        let value = legend_scalar_value(xml, node)?;
        if node.local == b"legendPos" {
            set_once(&mut position, LegendPosition::parse(&value)?, "c:legendPos")?;
        } else {
            set_once(
                &mut overlay,
                parse_bool_lexical("c:overlay", "val", &value)?,
                "c:overlay",
            )?;
        }
    }
    settings.position = position.unwrap_or_default();
    settings.overlay = overlay.unwrap_or(false);
    Ok(settings)
}

/// Read only the namespace-owned legend without rewriting producer bytes.
pub fn chart_legend_settings(xml: &[u8]) -> Result<LegendSettings> {
    oxml_core::xml::validate_strict_xml_1_0(xml)
        .map_err(|error| invalid_authoring_value(format!("invalid chart XML: {error:?}")))?;
    let nodes = chart_source_nodes(xml)?;
    if !nodes
        .first()
        .is_some_and(|n| n.qualified && n.local == b"chartSpace")
        || nodes.iter().filter(|n| n.parent.is_none()).count() != 1
    {
        return Err(invalid_authoring_value("owned chartSpace required"));
    }
    let chart = chart_child_node(&nodes, 0, b"chart")?;
    let legends = nodes
        .iter()
        .enumerate()
        .filter(|(_, n)| n.parent == Some(chart) && n.qualified && n.local == b"legend")
        .map(|(i, _)| i)
        .collect::<Vec<_>>();
    match legends.as_slice() {
        [] => Ok(LegendSettings::default()),
        [index] => legend_settings_at(xml, &nodes, *index),
        _ => Err(ChartError::DuplicateElement("c:legend".into())),
    }
}

fn legend_child_rank(local: &[u8]) -> Option<u8> {
    match local {
        b"legendPos" => Some(0),
        b"legendEntry" => Some(1),
        b"layout" => Some(2),
        b"overlay" => Some(3),
        b"spPr" => Some(4),
        b"txPr" => Some(5),
        b"extLst" => Some(6),
        _ => None,
    }
}

fn insert_chart_child(
    xml: &[u8],
    node: &ChartSourceNode,
    position: usize,
    bytes: &[u8],
) -> Result<Vec<u8>> {
    let mut reader = Reader::from_reader(&xml[node.start..node.end]);
    let event = reader.read_event().map_err(OxmlError::from)?;
    let mut result = xml.to_vec();
    if let Event::Empty(element) = event {
        let end = node.start + reader.buffer_position() as usize;
        let name = element_name(&element);
        let mut replacement = xml[node.start..end - 2].to_vec();
        replacement.push(b'>');
        replacement.extend_from_slice(bytes);
        replacement.extend_from_slice(format!("</{name}>").as_bytes());
        result.splice(node.start..node.end, replacement);
    } else {
        result.splice(position..position, bytes.iter().copied());
    }
    Ok(result)
}

/// Stage a legend edit, preserving all other source bytes. None leaves a property unchanged.
/// Position and overlay edits of an absent legend are no-ops. Hiding drops its settings.
pub fn set_chart_legend(
    xml: &[u8],
    visible: Option<bool>,
    position: Option<LegendPosition>,
    overlay: Option<bool>,
) -> Result<Vec<u8>> {
    let current = chart_legend_settings(xml)?;
    if visible == Some(false) {
        if !current.visible {
            return Ok(xml.to_vec());
        }
        let nodes = chart_source_nodes(xml)?;
        let chart = chart_child_node(&nodes, 0, b"chart")?;
        let legend = chart_child_node(&nodes, chart, b"legend")?;
        let mut result = xml.to_vec();
        result.drain(nodes[legend].start..nodes[legend].end);
        return Ok(result);
    }
    if !current.visible && visible != Some(true) {
        return Ok(xml.to_vec());
    }
    if !current.visible {
        let nodes = chart_source_nodes(xml)?;
        let chart = chart_child_node(&nodes, 0, b"chart")?;
        let after = chart_child_node(&nodes, chart, b"plotArea")?;
        let bytes = format!(
            "<c:legend xmlns:c=\"{C_NS}\"><c:legendPos val=\"{}\"/><c:overlay val=\"{}\"/></c:legend>",
            position.unwrap_or_default().as_str(),
            u8::from(overlay.unwrap_or(false))
        );
        return insert_chart_child(xml, &nodes[chart], nodes[after].end, bytes.as_bytes());
    }
    let mut result = xml.to_vec();
    for (local, value, changed) in [
        (
            "legendPos",
            position.unwrap_or(current.position).as_str().to_owned(),
            position.is_some_and(|v| v != current.position),
        ),
        (
            "overlay",
            u8::from(overlay.unwrap_or(current.overlay)).to_string(),
            overlay.is_some_and(|v| v != current.overlay),
        ),
    ] {
        if !changed {
            continue;
        }
        let nodes = chart_source_nodes(&result)?;
        let chart = chart_child_node(&nodes, 0, b"chart")?;
        let legend = chart_child_node(&nodes, chart, b"legend")?;
        if let Some(node) = nodes
            .iter()
            .find(|n| n.parent == Some(legend) && n.qualified && n.local == local.as_bytes())
        {
            let mut reader = Reader::from_reader(&result[node.start..node.end]);
            let event = reader.read_event().map_err(OxmlError::from)?;
            let end = node.start + reader.buffer_position() as usize;
            let mut writer = Writer::new(Vec::new());
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    let mut start = BytesStart::new(element_name(&element));
                    push_attributes(&mut start, &capture_attributes_except(&element, b"val")?);
                    start.push_attribute(("val", value.as_str()));
                    writer
                        .write_event(if result[end - 2..end] == *b"/>" {
                            Event::Empty(start)
                        } else {
                            Event::Start(start)
                        })
                        .map_err(OxmlError::from)?;
                }
                _ => return Err(invalid_authoring_value("legend scalar root")),
            }
            result.splice(node.start..end, writer.into_inner());
        } else {
            let rank = legend_child_rank(local.as_bytes()).expect("owned legend scalar");
            let insert = nodes
                .iter()
                .find(|n| {
                    n.parent == Some(legend)
                        && n.qualified
                        && legend_child_rank(&n.local).is_some_and(|r| r > rank)
                })
                .map(|n| n.start)
                .unwrap_or_else(|| {
                    result[..nodes[legend].end]
                        .iter()
                        .rposition(|v| *v == b'<')
                        .unwrap_or(nodes[legend].start)
                });
            let bytes = format!("<c:{local} xmlns:c=\"{C_NS}\" val=\"{value}\"/>");
            result = insert_chart_child(&result, &nodes[legend], insert, bytes.as_bytes())?;
        }
    }
    let expected = LegendSettings {
        visible: true,
        position: position.unwrap_or(current.position),
        overlay: overlay.unwrap_or(current.overlay),
    };
    if chart_legend_settings(&result)? != expected {
        return Err(invalid_authoring_value("legend edit projection mismatch"));
    }
    Ok(result)
}

/// A legend retaining opaque children and their effective projection.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CT_Legend {
    root_name: String,
    settings: LegendSettings,
    raw_attributes: Vec<(String, String)>,
    raw_children: OrderedRawChildren,
}

#[derive(Clone, Debug, PartialEq)]
struct AxisIdMarkup {
    scalar: ScalarMarkup,
    parsed: AxisId,
    lexical: String,
}

/// The common modelled sequence of one ChartML axis.
#[derive(Clone, Debug)]
pub struct Axis {
    pub kind: AxisKind,
    pub id: AxisId,
    pub scaling: Scaling,
    pub deleted: bool,
    pub position: AxisPosition,
    pub major_gridlines: Option<ChartLines>,
    pub minor_gridlines: Option<ChartLines>,
    pub title: Option<CT_Title>,
    pub number_format: Option<NumberFormat>,
    pub major_tick_mark: TickMark,
    pub minor_tick_mark: TickMark,
    pub tick_label_position: TickLabelPosition,
    pub sp_pr: Option<CT_ShapeProperties>,
    pub tx_pr: Option<CT_TextBody>,
    pub cross_axis: AxisId,
    pub crosses: Option<Crosses>,
    parsed_kind: Option<AxisKind>,
    id_markup: AxisIdMarkup,
    delete_markup: Option<ScalarMarkup>,
    position_markup: ScalarMarkup,
    major_tick_mark_markup: Option<ScalarMarkup>,
    minor_tick_mark_markup: Option<ScalarMarkup>,
    tick_label_position_markup: Option<ScalarMarkup>,
    cross_axis_markup: AxisIdMarkup,
    crosses_markup: Option<ScalarMarkup>,
    raw_attributes: XmlAttributes,
    namespace_declarations: XmlAttributes,
    raw_children: OrderedRawChildren,
}

impl PartialEq for Axis {
    fn eq(&self, other: &Self) -> bool {
        self.kind == other.kind
            && self.id == other.id
            && axis_id_markup_eq(&self.id_markup, &other.id_markup)
            && self.scaling == other.scaling
            && self.deleted == other.deleted
            && optional_scalar_markup_eq(&self.delete_markup, &other.delete_markup)
            && self.position == other.position
            && self.position_markup == other.position_markup
            && self.major_gridlines == other.major_gridlines
            && self.minor_gridlines == other.minor_gridlines
            && self.title == other.title
            && self.number_format == other.number_format
            && self.major_tick_mark == other.major_tick_mark
            && optional_scalar_markup_eq(
                &self.major_tick_mark_markup,
                &other.major_tick_mark_markup,
            )
            && self.minor_tick_mark == other.minor_tick_mark
            && optional_scalar_markup_eq(
                &self.minor_tick_mark_markup,
                &other.minor_tick_mark_markup,
            )
            && self.tick_label_position == other.tick_label_position
            && optional_scalar_markup_eq(
                &self.tick_label_position_markup,
                &other.tick_label_position_markup,
            )
            && self.sp_pr == other.sp_pr
            && self.tx_pr == other.tx_pr
            && self.cross_axis == other.cross_axis
            && axis_id_markup_eq(&self.cross_axis_markup, &other.cross_axis_markup)
            && self.crosses == other.crosses
            && optional_scalar_markup_eq(&self.crosses_markup, &other.crosses_markup)
            && self.raw_attributes == other.raw_attributes
            && self.namespace_declarations == other.namespace_declarations
            && self.raw_children == other.raw_children
    }
}

impl Axis {
    pub fn new(kind: AxisKind, id: AxisId, position: AxisPosition, cross_axis: AxisId) -> Self {
        Self {
            kind,
            id,
            scaling: Scaling::default(),
            deleted: false,
            position,
            major_gridlines: None,
            minor_gridlines: None,
            title: None,
            number_format: None,
            major_tick_mark: TickMark::None,
            minor_tick_mark: TickMark::None,
            tick_label_position: TickLabelPosition::NextTo,
            sp_pr: None,
            tx_pr: None,
            cross_axis,
            crosses: None,
            parsed_kind: None,
            id_markup: default_axis_id_markup(id),
            delete_markup: None,
            position_markup: ScalarMarkup::default(),
            major_tick_mark_markup: None,
            minor_tick_mark_markup: None,
            tick_label_position_markup: None,
            cross_axis_markup: default_axis_id_markup(cross_axis),
            crosses_markup: None,
            raw_attributes: Vec::new(),
            namespace_declarations: Vec::new(),
            raw_children: OrderedRawChildren::default(),
        }
    }

    /// Sets axis visibility and writes the explicit ChartML deletion flag.
    pub fn set_deleted(&mut self, deleted: bool) {
        self.deleted = deleted;
        self.delete_markup.get_or_insert_with(ScalarMarkup::default);
    }

    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &chart_namespace_defaults())
    }

    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = element.name();
                    let local = local_name(name.as_ref());
                    let Some(kind) = AxisKind::parse(local) else {
                        return Err(ChartError::UnexpectedElement(element_name(&element)));
                    };
                    chart_root_prefix(&element)?;
                    if !element_is_in_namespace(&element, C_NS, inherited)? {
                        return Err(ChartError::UnexpectedElement(element_name(&element)));
                    }
                    return Self::from_element(&mut reader, &element, inherited, kind);
                }
                Event::Empty(element) => {
                    let name = element.name();
                    let local = local_name(name.as_ref());
                    if AxisKind::parse(local).is_some() {
                        return Err(ChartError::MissingElement("c:axId".to_owned()));
                    }
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("ChartML axis".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(
        reader: &mut Reader<&[u8]>,
        start: &BytesStart<'_>,
        inherited: &NamespaceBindings,
        kind: AxisKind,
    ) -> Result<Self> {
        reject_conflicting_prefix(start, b"a", A_NS)?;
        reject_conflicting_prefix(start, b"r", R_NS)?;
        let namespaces = chart_bindings(inherited, start)?;
        require_fixed_namespace(&namespaces, b"c", C_NS, start)?;
        require_fixed_namespace(&namespaces, b"a", A_NS, start)?;
        require_fixed_namespace(&namespaces, b"r", R_NS, start)?;
        let (raw_attributes, _) =
            capture_fixed_root_attributes(start, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
        let namespace_declarations = standalone_namespace_declarations(&namespaces)?;
        let mut state = AxisParseState::default();
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = chart_child_local(&element, &namespaces)?;
                    let raw = capture_element(reader, &element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw, &namespaces)?;
                }
                Event::Empty(element) => {
                    let name = chart_child_local(&element, &namespaces)?;
                    let raw = capture_empty_element(&element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw, &namespaces)?;
                }
                event @ (Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::PI(_)
                | Event::GeneralRef(_)) => state.capture_event(capture_event(event)?),
                Event::End(element)
                    if matches_local_name(element.name().as_ref(), kind.local().as_bytes()) =>
                {
                    break;
                }
                Event::Eof => return Err(missing_end(&format!("c:{}", kind.local()))),
                _ => {}
            }
            buffer.clear();
        }
        state.finish(kind, raw_attributes, namespace_declarations)
    }

    pub fn to_xml(&self) -> Result<Vec<u8>> {
        self.validate()?;
        let mut writer = Writer::new(Vec::new());
        let root = format!("c:{}", self.kind.local());
        let mut start = BytesStart::new(&root);
        start.push_attribute(("xmlns:c", C_NS));
        start.push_attribute(("xmlns:a", A_NS));
        start.push_attribute(("xmlns:r", R_NS));
        push_attributes(&mut start, &self.namespace_declarations);
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(&mut writer, self.raw_children.at(0))?;
        write_axis_id(&mut writer, "c:axId", self.id, &self.id_markup)?;
        emit_raw(&mut writer, self.raw_children.at(1))?;
        self.scaling.write_xml(&mut writer)?;
        emit_raw(&mut writer, self.raw_children.at(2))?;
        if self.deleted || self.delete_markup.is_some() {
            write_scalar(
                &mut writer,
                "c:delete",
                bool_lexical(self.deleted),
                self.delete_markup.as_ref(),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(3))?;
        write_scalar(
            &mut writer,
            "c:axPos",
            self.position.as_str(),
            Some(&self.position_markup),
        )?;
        emit_raw(&mut writer, self.raw_children.at(4))?;
        if let Some(lines) = &self.major_gridlines {
            lines.write_xml(&mut writer, "c:majorGridlines")?;
        }
        emit_raw(&mut writer, self.raw_children.at(5))?;
        if let Some(lines) = &self.minor_gridlines {
            lines.write_xml(&mut writer, "c:minorGridlines")?;
        }
        emit_raw(&mut writer, self.raw_children.at(6))?;
        if let Some(title) = &self.title {
            title.write_xml(&mut writer)?;
        }
        emit_raw(&mut writer, self.raw_children.at(7))?;
        if let Some(number_format) = &self.number_format {
            number_format.write_xml(&mut writer)?;
        }
        emit_raw(&mut writer, self.raw_children.at(8))?;
        if self.major_tick_mark != TickMark::None || self.major_tick_mark_markup.is_some() {
            write_scalar(
                &mut writer,
                "c:majorTickMark",
                self.major_tick_mark.as_str(),
                self.major_tick_mark_markup.as_ref(),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(9))?;
        if self.minor_tick_mark != TickMark::None || self.minor_tick_mark_markup.is_some() {
            write_scalar(
                &mut writer,
                "c:minorTickMark",
                self.minor_tick_mark.as_str(),
                self.minor_tick_mark_markup.as_ref(),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(10))?;
        if self.tick_label_position != TickLabelPosition::NextTo
            || self.tick_label_position_markup.is_some()
        {
            write_scalar(
                &mut writer,
                "c:tickLblPos",
                self.tick_label_position.as_str(),
                self.tick_label_position_markup.as_ref(),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(11))?;
        if let Some(properties) = &self.sp_pr {
            properties.write_xml_as(&mut writer, "c:spPr")?;
        }
        emit_raw(&mut writer, self.raw_children.at(12))?;
        if let Some(text) = &self.tx_pr {
            text.write_xml_as(&mut writer, "c:txPr")?;
        }
        emit_raw(&mut writer, self.raw_children.at(13))?;
        write_axis_id(
            &mut writer,
            "c:crossAx",
            self.cross_axis,
            &self.cross_axis_markup,
        )?;
        emit_raw(&mut writer, self.raw_children.at(14))?;
        if let Some(crosses) = self.crosses {
            write_scalar(
                &mut writer,
                "c:crosses",
                crosses.as_str(),
                self.crosses_markup.as_ref(),
            )?;
        }
        emit_raw(&mut writer, self.raw_children.at(15))?;
        writer
            .write_event(Event::End(BytesEnd::new(&root)))
            .map_err(OxmlError::from)?;
        Ok(writer.into_inner())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }

    fn validate(&self) -> Result<()> {
        if let Some(parsed_kind) = self.parsed_kind
            && self.kind != parsed_kind
        {
            return Err(ChartError::InvalidValue {
                element: "ChartML axis root".to_owned(),
                value: format!(
                    "parsed c:{} cannot be relabelled c:{}",
                    parsed_kind.local(),
                    self.kind.local()
                ),
            });
        }
        AxisId::new(self.id.value())?;
        AxisId::new(self.cross_axis.value())?;
        self.scaling.validate()?;
        if let Some(number_format) = &self.number_format {
            number_format.validate()?;
        }
        Ok(())
    }
}

#[derive(Default)]
struct AxisParseState {
    id: Option<(AxisId, AxisIdMarkup)>,
    scaling: Option<Scaling>,
    deleted: Option<(bool, ScalarMarkup)>,
    position: Option<(AxisPosition, ScalarMarkup)>,
    major_gridlines: Option<ChartLines>,
    minor_gridlines: Option<ChartLines>,
    title: Option<CT_Title>,
    number_format: Option<NumberFormat>,
    major_tick_mark: Option<(TickMark, ScalarMarkup)>,
    minor_tick_mark: Option<(TickMark, ScalarMarkup)>,
    tick_label_position: Option<(TickLabelPosition, ScalarMarkup)>,
    sp_pr: Option<CT_ShapeProperties>,
    tx_pr: Option<CT_TextBody>,
    cross_axis: Option<(AxisId, AxisIdMarkup)>,
    crosses: Option<(Crosses, ScalarMarkup)>,
    raw_children: OrderedRawChildren,
    boundary: usize,
}

impl AxisParseState {
    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(
        &mut self,
        name: &[u8],
        raw: Vec<u8>,
        namespaces: &NamespaceBindings,
    ) -> Result<()> {
        match name {
            b"axId" => {
                set_once(&mut self.id, parse_axis_id_scalar(&raw, "axId")?, "c:axId")?;
                self.boundary = self.boundary.max(1);
            }
            b"scaling" => {
                set_once(
                    &mut self.scaling,
                    Scaling::from_xml(&raw, namespaces)?,
                    "c:scaling",
                )?;
                self.boundary = self.boundary.max(2);
            }
            b"delete" => {
                set_once(
                    &mut self.deleted,
                    parse_bool_value(&raw, "delete")?,
                    "c:delete",
                )?;
                self.boundary = self.boundary.max(3);
            }
            b"axPos" => {
                set_once(&mut self.position, parse_axis_position(&raw)?, "c:axPos")?;
                self.boundary = self.boundary.max(4);
            }
            b"majorGridlines" => {
                set_once(
                    &mut self.major_gridlines,
                    ChartLines::from_xml(&raw, b"majorGridlines", namespaces)?,
                    "c:majorGridlines",
                )?;
                self.boundary = self.boundary.max(5);
            }
            b"minorGridlines" => {
                set_once(
                    &mut self.minor_gridlines,
                    ChartLines::from_xml(&raw, b"minorGridlines", namespaces)?,
                    "c:minorGridlines",
                )?;
                self.boundary = self.boundary.max(6);
            }
            b"title" => {
                set_once(&mut self.title, CT_Title::from_xml(&raw)?, "c:title")?;
                self.boundary = self.boundary.max(7);
            }
            b"numFmt" => {
                set_once(
                    &mut self.number_format,
                    NumberFormat::from_xml(&raw)?,
                    "c:numFmt",
                )?;
                self.boundary = self.boundary.max(8);
            }
            b"majorTickMark" => {
                set_once(
                    &mut self.major_tick_mark,
                    parse_tick_mark(&raw, "majorTickMark")?,
                    "c:majorTickMark",
                )?;
                self.boundary = self.boundary.max(9);
            }
            b"minorTickMark" => {
                set_once(
                    &mut self.minor_tick_mark,
                    parse_tick_mark(&raw, "minorTickMark")?,
                    "c:minorTickMark",
                )?;
                self.boundary = self.boundary.max(10);
            }
            b"tickLblPos" => {
                set_once(
                    &mut self.tick_label_position,
                    parse_tick_label_position(&raw)?,
                    "c:tickLblPos",
                )?;
                self.boundary = self.boundary.max(11);
            }
            b"spPr" => {
                parse_chart_shape_properties(&raw, namespaces, &mut self.sp_pr)?;
                self.boundary = self.boundary.max(12);
            }
            b"txPr" => {
                reject_conflicting_prefix_in_xml(&raw, b"a", A_NS)?;
                let inherited = namespaces
                    .iter()
                    .map(|(prefix, uri)| {
                        Ok((
                            std::str::from_utf8(prefix)
                                .map_err(OxmlError::from)?
                                .to_owned(),
                            uri.clone(),
                        ))
                    })
                    .collect::<Result<Vec<_>>>()?;
                let text = CT_TextBody::from_xml_as_with_namespaces(&raw, b"txPr", &inherited)?;
                let mut writer = Writer::new(Vec::new());
                text.write_xml_as(&mut writer, "c:txPr")?;
                reject_rewritten_foreign_elements(&raw, &writer.into_inner(), namespaces, b"txPr")?;
                set_once(&mut self.tx_pr, text, "c:txPr")?;
                self.boundary = self.boundary.max(13);
            }
            b"crossAx" => {
                set_once(
                    &mut self.cross_axis,
                    parse_axis_id_scalar(&raw, "crossAx")?,
                    "c:crossAx",
                )?;
                self.boundary = self.boundary.max(14);
            }
            b"crosses" => {
                set_once(&mut self.crosses, parse_axis_crosses(&raw)?, "c:crosses")?;
                self.boundary = self.boundary.max(15);
            }
            _ => self.raw_children.push(self.boundary, raw),
        }
        Ok(())
    }

    fn finish(
        self,
        kind: AxisKind,
        raw_attributes: XmlAttributes,
        namespace_declarations: XmlAttributes,
    ) -> Result<Axis> {
        let (id, id_markup) = self
            .id
            .ok_or_else(|| ChartError::MissingElement("c:axId".to_owned()))?;
        let scaling = self
            .scaling
            .ok_or_else(|| ChartError::MissingElement("c:scaling".to_owned()))?;
        let (position, position_markup) = self
            .position
            .ok_or_else(|| ChartError::MissingElement("c:axPos".to_owned()))?;
        let (cross_axis, cross_axis_markup) = self
            .cross_axis
            .ok_or_else(|| ChartError::MissingElement("c:crossAx".to_owned()))?;
        let (deleted, delete_markup) = self
            .deleted
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((false, None));
        let (major_tick_mark, major_tick_mark_markup) = self
            .major_tick_mark
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((TickMark::None, None));
        let (minor_tick_mark, minor_tick_mark_markup) = self
            .minor_tick_mark
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((TickMark::None, None));
        let (tick_label_position, tick_label_position_markup) = self
            .tick_label_position
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((TickLabelPosition::NextTo, None));
        let (crosses, crosses_markup) = self
            .crosses
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        let axis = Axis {
            kind,
            id,
            scaling,
            deleted,
            position,
            major_gridlines: self.major_gridlines,
            minor_gridlines: self.minor_gridlines,
            title: self.title,
            number_format: self.number_format,
            major_tick_mark,
            minor_tick_mark,
            tick_label_position,
            sp_pr: self.sp_pr,
            tx_pr: self.tx_pr,
            cross_axis,
            crosses,
            parsed_kind: Some(kind),
            id_markup,
            delete_markup,
            position_markup,
            major_tick_mark_markup,
            minor_tick_mark_markup,
            tick_label_position_markup,
            cross_axis_markup,
            crosses_markup,
            raw_attributes,
            namespace_declarations,
            raw_children: raw_children_in_schema_order(&self.raw_children, 15),
        };
        axis.validate()?;
        Ok(axis)
    }
}

impl Scaling {
    fn from_xml(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element)
                    if matches_local_name(element.name().as_ref(), b"scaling") =>
                {
                    let namespaces = typed_rewrite_bindings(&element, inherited)?;
                    let raw_attributes = capture_attributes(&element)?;
                    let mut log_base = None;
                    let mut orientation = None;
                    let mut maximum = None;
                    let mut minimum = None;
                    let mut raw_children = OrderedRawChildren::default();
                    let mut boundary = 0usize;
                    let mut inner = Vec::new();
                    loop {
                        match reader
                            .read_event_into(&mut inner)
                            .map_err(OxmlError::from)?
                        {
                            Event::Start(child) => {
                                let name = chart_child_local(&child, &namespaces)?;
                                let raw = capture_element(&mut reader, &child)?;
                                parse_scaling_child(
                                    name.as_deref().unwrap_or_default(),
                                    raw,
                                    &mut log_base,
                                    &mut orientation,
                                    &mut maximum,
                                    &mut minimum,
                                    &mut raw_children,
                                    &mut boundary,
                                )?;
                            }
                            Event::Empty(child) => {
                                let name = chart_child_local(&child, &namespaces)?;
                                let raw = capture_empty_element(&child)?;
                                parse_scaling_child(
                                    name.as_deref().unwrap_or_default(),
                                    raw,
                                    &mut log_base,
                                    &mut orientation,
                                    &mut maximum,
                                    &mut minimum,
                                    &mut raw_children,
                                    &mut boundary,
                                )?;
                            }
                            event @ (Event::Text(_)
                            | Event::CData(_)
                            | Event::Comment(_)
                            | Event::PI(_)
                            | Event::GeneralRef(_)) => {
                                raw_children.push(boundary, capture_event(event)?);
                            }
                            Event::End(end)
                                if matches_local_name(end.name().as_ref(), b"scaling") =>
                            {
                                let (log_base, log_base_markup) = optional_markup(log_base);
                                let (orientation, orientation_markup) = orientation
                                    .map(|(value, markup)| (value, Some(markup)))
                                    .unwrap_or((Orientation::MinMax, None));
                                let (maximum, maximum_markup) = optional_markup(maximum);
                                let (minimum, minimum_markup) = optional_markup(minimum);
                                let scaling = Self {
                                    log_base,
                                    orientation,
                                    maximum,
                                    minimum,
                                    log_base_markup,
                                    orientation_markup,
                                    maximum_markup,
                                    minimum_markup,
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(&raw_children, 4),
                                };
                                scaling.validate()?;
                                return Ok(scaling);
                            }
                            Event::Eof => return Err(missing_end("c:scaling")),
                            _ => {}
                        }
                        inner.clear();
                    }
                }
                Event::Empty(element)
                    if matches_local_name(element.name().as_ref(), b"scaling") =>
                {
                    typed_rewrite_bindings(&element, inherited)?;
                    return Ok(Self {
                        raw_attributes: capture_attributes(&element)?,
                        ..Self::default()
                    });
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:scaling".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.validate()?;
        let mut start = BytesStart::new("c:scaling");
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        if let Some(value) = self.log_base {
            write_scalar(
                writer,
                "c:logBase",
                &value.to_string(),
                self.log_base_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(1))?;
        if self.orientation != Orientation::MinMax || self.orientation_markup.is_some() {
            write_scalar(
                writer,
                "c:orientation",
                self.orientation.as_str(),
                self.orientation_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(2))?;
        if let Some(value) = self.maximum {
            write_scalar(
                writer,
                "c:max",
                &value.to_string(),
                self.maximum_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(3))?;
        if let Some(value) = self.minimum {
            write_scalar(
                writer,
                "c:min",
                &value.to_string(),
                self.minimum_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(4))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:scaling")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    fn validate(&self) -> Result<()> {
        if let Some(value) = self.log_base
            && (!value.is_finite() || !(2.0..=1000.0).contains(&value))
        {
            return Err(ChartError::InvalidValue {
                element: "c:logBase".to_owned(),
                value: value.to_string(),
            });
        }
        for (element, value) in [("c:max", self.maximum), ("c:min", self.minimum)] {
            if let Some(value) = value
                && !value.is_finite()
            {
                return Err(ChartError::InvalidValue {
                    element: element.to_owned(),
                    value: value.to_string(),
                });
            }
        }
        if let (Some(minimum), Some(maximum)) = (self.minimum, self.maximum)
            && minimum > maximum
        {
            return Err(ChartError::InvalidValue {
                element: "c:scaling".to_owned(),
                value: format!("minimum {minimum} exceeds maximum {maximum}"),
            });
        }
        Ok(())
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_scaling_child(
    name: &[u8],
    raw: Vec<u8>,
    log_base: &mut Option<(f64, ScalarMarkup)>,
    orientation: &mut Option<(Orientation, ScalarMarkup)>,
    maximum: &mut Option<(f64, ScalarMarkup)>,
    minimum: &mut Option<(f64, ScalarMarkup)>,
    raw_children: &mut OrderedRawChildren,
    boundary: &mut usize,
) -> Result<()> {
    match name {
        b"logBase" => {
            set_once(log_base, parse_f64_scalar(&raw, "logBase")?, "c:logBase")?;
            *boundary = (*boundary).max(1);
        }
        b"orientation" => {
            let (value, markup) = scalar_value(&raw, "orientation")?;
            let value = value
                .ok_or_else(|| invalid_attribute("orientation", "val", "<missing>".to_owned()))?;
            let parsed = Orientation::parse(&value)
                .ok_or_else(|| invalid_attribute("orientation", "val", value))?;
            set_once(orientation, (parsed, markup), "c:orientation")?;
            *boundary = (*boundary).max(2);
        }
        b"max" => {
            set_once(maximum, parse_f64_scalar(&raw, "max")?, "c:max")?;
            *boundary = (*boundary).max(3);
        }
        b"min" => {
            set_once(minimum, parse_f64_scalar(&raw, "min")?, "c:min")?;
            *boundary = (*boundary).max(4);
        }
        _ => raw_children.push(*boundary, raw),
    }
    Ok(())
}

impl ChartLines {
    fn from_xml(xml: &[u8], local: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) if matches_local_name(element.name().as_ref(), local) => {
                    let namespaces = typed_rewrite_bindings(&element, inherited)?;
                    let raw_attributes = capture_attributes(&element)?;
                    let mut sp_pr = None;
                    let mut raw_children = OrderedRawChildren::default();
                    let mut boundary = 0usize;
                    let mut inner = Vec::new();
                    loop {
                        match reader
                            .read_event_into(&mut inner)
                            .map_err(OxmlError::from)?
                        {
                            Event::Start(child) => {
                                let name = chart_child_local(&child, &namespaces)?;
                                let raw = capture_element(&mut reader, &child)?;
                                if name.as_deref() == Some(b"spPr") {
                                    parse_chart_shape_properties(&raw, &namespaces, &mut sp_pr)?;
                                    boundary = 1;
                                } else {
                                    raw_children.push(boundary, raw);
                                }
                            }
                            Event::Empty(child) => {
                                let name = chart_child_local(&child, &namespaces)?;
                                let raw = capture_empty_element(&child)?;
                                if name.as_deref() == Some(b"spPr") {
                                    parse_chart_shape_properties(&raw, &namespaces, &mut sp_pr)?;
                                    boundary = 1;
                                } else {
                                    raw_children.push(boundary, raw);
                                }
                            }
                            event @ (Event::Text(_)
                            | Event::CData(_)
                            | Event::Comment(_)
                            | Event::PI(_)
                            | Event::GeneralRef(_)) => {
                                raw_children.push(boundary, capture_event(event)?);
                            }
                            Event::End(end) if matches_local_name(end.name().as_ref(), local) => {
                                return Ok(Self {
                                    sp_pr,
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(&raw_children, 1),
                                });
                            }
                            Event::Eof => {
                                return Err(missing_end(&format!(
                                    "c:{}",
                                    String::from_utf8_lossy(local)
                                )));
                            }
                            _ => {}
                        }
                        inner.clear();
                    }
                }
                Event::Empty(element) if matches_local_name(element.name().as_ref(), local) => {
                    typed_rewrite_bindings(&element, inherited)?;
                    return Ok(Self {
                        sp_pr: None,
                        raw_attributes: capture_attributes(&element)?,
                        raw_children: OrderedRawChildren::default(),
                    });
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => {
                    return Err(ChartError::MissingElement(format!(
                        "c:{}",
                        String::from_utf8_lossy(local)
                    )));
                }
                _ => {}
            }
            buffer.clear();
        }
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()> {
        let mut start = BytesStart::new(tag);
        push_attributes(&mut start, &self.raw_attributes);
        if self.sp_pr.is_none() && self.raw_children.is_empty() {
            writer
                .write_event(Event::Empty(start))
                .map_err(OxmlError::from)?;
            return Ok(());
        }
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        if let Some(properties) = &self.sp_pr {
            properties.write_xml_as(writer, "c:spPr")?;
        }
        emit_raw(writer, self.raw_children.at(1))?;
        writer
            .write_event(Event::End(BytesEnd::new(tag)))
            .map_err(OxmlError::from)?;
        Ok(())
    }
}

fn parse_chart_shape_properties(
    raw: &[u8],
    namespaces: &NamespaceBindings,
    slot: &mut Option<CT_ShapeProperties>,
) -> Result<()> {
    reject_conflicting_prefix_in_xml(raw, b"a", A_NS)?;
    let inherited = namespaces
        .iter()
        .map(|(prefix, uri)| {
            Ok((
                std::str::from_utf8(prefix)
                    .map_err(OxmlError::from)?
                    .to_owned(),
                uri.clone(),
            ))
        })
        .collect::<Result<Vec<_>>>()?;
    let properties = CT_ShapeProperties::from_xml_with_inherited_namespaces(raw, &inherited)?;
    let mut writer = Writer::new(Vec::new());
    properties.write_xml_as(&mut writer, "c:spPr")?;
    reject_rewritten_foreign_elements(raw, &writer.into_inner(), namespaces, b"spPr")?;
    set_once(slot, properties, "c:spPr")
}

impl NumberFormat {
    pub fn new(format_code: String, source_linked: bool) -> Result<Self> {
        let number_format = Self {
            format_code,
            source_linked,
            raw_attributes: Vec::new(),
            raw_content: Vec::new(),
        };
        number_format.validate()?;
        Ok(number_format)
    }

    fn from_xml(xml: &[u8]) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Empty(element) if matches_local_name(element.name().as_ref(), b"numFmt") => {
                    return Self::from_element(&element, Vec::new());
                }
                Event::Start(element) if matches_local_name(element.name().as_ref(), b"numFmt") => {
                    let mut raw_content = Vec::new();
                    let mut inner = Vec::new();
                    loop {
                        match reader
                            .read_event_into(&mut inner)
                            .map_err(OxmlError::from)?
                        {
                            Event::End(end)
                                if matches_local_name(end.name().as_ref(), b"numFmt") =>
                            {
                                return Self::from_element(&element, raw_content);
                            }
                            event @ (Event::Text(_)
                            | Event::CData(_)
                            | Event::Comment(_)
                            | Event::PI(_)
                            | Event::GeneralRef(_)) => raw_content.push(capture_event(event)?),
                            Event::Eof => return Err(missing_end("c:numFmt")),
                            _ => return Err(ChartError::UnexpectedElement("c:numFmt".to_owned())),
                        }
                        inner.clear();
                    }
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:numFmt".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(element: &BytesStart<'_>, raw_content: Vec<Vec<u8>>) -> Result<Self> {
        reject_conflicting_prefix(element, b"c", C_NS)?;
        let format_code = attribute_value(element, b"formatCode")?
            .ok_or_else(|| invalid_attribute("numFmt", "formatCode", "<missing>".to_owned()))?;
        let source_linked = attribute_value(element, b"sourceLinked")?
            .ok_or_else(|| invalid_attribute("numFmt", "sourceLinked", "<missing>".to_owned()))?;
        let source_linked = parse_bool_lexical("numFmt", "sourceLinked", &source_linked)?;
        let number_format = Self {
            format_code,
            source_linked,
            raw_attributes: capture_attributes_excluding(
                element,
                &[b"formatCode", b"sourceLinked"],
            )?,
            raw_content,
        };
        number_format.validate()?;
        Ok(number_format)
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.validate()?;
        let mut start = BytesStart::new("c:numFmt");
        start.push_attribute(("formatCode", self.format_code.as_str()));
        start.push_attribute(("sourceLinked", bool_lexical(self.source_linked)));
        push_attributes(&mut start, &self.raw_attributes);
        if self.raw_content.is_empty() {
            writer
                .write_event(Event::Empty(start))
                .map_err(OxmlError::from)?;
            return Ok(());
        }
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        for raw in &self.raw_content {
            writer.get_mut().write_all(raw).map_err(OxmlError::from)?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("c:numFmt")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    /// Projects one cached value through the supported deterministic subset.
    pub fn format_value(&self, value: f64) -> Result<String> {
        if !value.is_finite() {
            return Err(ChartError::InvalidValue {
                element: "c:numFmt value".to_owned(),
                value: value.to_string(),
            });
        }
        if self.format_code == "General" {
            return Ok(value.to_string());
        }

        let sections =
            numeric_sections(&self.format_code).ok_or_else(|| ChartError::InvalidValue {
                element: "c:numFmt/@formatCode projection".into(),
                value: self.format_code.clone(),
            })?;
        let index = if value < 0.0 && sections.len() >= 2 {
            1
        } else if value == 0.0 && sections.len() >= 3 {
            2
        } else {
            0
        };
        let mut text = sections[index].format(value.abs())?;
        if value < 0.0 && sections.len() == 1 && !text.starts_with('-') {
            text.insert(0, '-');
        }
        Ok(text)
    }

    fn validate(&self) -> Result<()> {
        validate_xml_text(&self.format_code, "c:numFmt/@formatCode")
    }
}

#[derive(Clone, PartialEq)]
enum NumericToken {
    Digit(bool),
    Point,
    Comma,
    Percent,
    Literal(String),
}
struct NumericSection {
    tokens: Vec<NumericToken>,
    group: usize,
    scale: usize,
}
fn numeric_sections(code: &str) -> Option<Vec<NumericSection>> {
    if code.is_empty() {
        return None;
    }
    let mut parts = vec![String::new()];
    let mut chars = code.chars().peekable();
    let mut quoted = false;
    while let Some(c) = chars.next() {
        if c == '\\' || !quoted && matches!(c, '_' | '*') {
            parts.last_mut()?.push(c);
            parts.last_mut()?.push(chars.next()?);
            continue;
        }
        if c == '"' {
            if quoted && chars.peek() == Some(&'"') {
                parts.last_mut()?.push_str("\"\"");
                chars.next();
                continue;
            }
            quoted = !quoted;
        }
        if c == ';' && !quoted {
            parts.push(String::new());
        } else {
            parts.last_mut()?.push(c);
        }
    }
    if quoted || parts.len() > 4 {
        return None;
    }
    parts.truncate(3);
    if parts.len() > 1 && parts.iter().any(|part| part == "General") {
        return None;
    }
    let sections = parts
        .iter()
        .map(|part| numeric_section(part))
        .collect::<Option<Vec<_>>>()?;
    if !sections.iter().any(|section| {
        section
            .tokens
            .iter()
            .any(|t| matches!(t, NumericToken::Digit(_)))
    }) {
        return None;
    }
    Some(sections)
}
fn numeric_section(code: &str) -> Option<NumericSection> {
    let mut chars = code.chars().peekable();
    let mut tokens = Vec::new();
    let mut point = false;
    while let Some(c) = chars.next() {
        let token = match c {
            '"' => {
                let mut literal = String::new();
                loop {
                    match chars.next()? {
                        '"' if chars.peek() == Some(&'"') => {
                            chars.next();
                            literal.push('"');
                        }
                        '"' => break,
                        c => literal.push(c),
                    }
                }
                NumericToken::Literal(literal)
            }
            '\\' => NumericToken::Literal(chars.next()?.to_string()),
            '_' => {
                chars.next()?;
                NumericToken::Literal(" ".into())
            }
            '*' => {
                chars.next()?;
                continue;
            }
            '[' => {
                let mut bracket = String::new();
                loop {
                    let c = chars.next()?;
                    if c == ']' {
                        break;
                    }
                    bracket.push(c);
                }
                if let Some(currency) = bracket.strip_prefix('$') {
                    let symbol = currency
                        .rsplit_once('-')
                        .filter(|(_, suffix)| {
                            !suffix.is_empty() && suffix.bytes().all(|b| b.is_ascii_hexdigit())
                        })
                        .map_or(currency, |(symbol, _)| symbol);
                    NumericToken::Literal(symbol.into())
                } else if [
                    "red", "blue", "green", "yellow", "black", "white", "cyan", "magenta",
                ]
                .contains(&bracket.to_ascii_lowercase().as_str())
                {
                    continue;
                } else {
                    return None;
                }
            }
            '0' | '#' | '?' => NumericToken::Digit(c == '0'),
            '.' => {
                if point {
                    return None;
                }
                point = true;
                NumericToken::Point
            }
            ',' => NumericToken::Comma,
            '%' => NumericToken::Percent,
            c if matches!(c.to_ascii_lowercase(), 'y' | 'm' | 'd' | 'h' | 's') => return None,
            'A' | 'a'
                if {
                    let mut following = chars.clone();
                    following.next() == Some('/') && matches!(following.next(), Some('P' | 'p'))
                } =>
            {
                return None;
            }
            'E' | 'e' if matches!(chars.peek(), Some('+' | '-')) => return None,
            '/' => {
                if matches!(tokens.last(), Some(NumericToken::Digit(_)))
                    && matches!(chars.peek(), Some('0' | '#' | '?'))
                {
                    return None;
                }
                NumericToken::Literal("/".into())
            }
            c => NumericToken::Literal(c.to_string()),
        };
        tokens.push(token);
    }
    let decimal = tokens
        .iter()
        .position(|t| *t == NumericToken::Point)
        .unwrap_or(tokens.len());
    let integer_digits = tokens[..decimal]
        .iter()
        .enumerate()
        .filter_map(|(i, t)| matches!(t, NumericToken::Digit(_)).then_some(i))
        .collect::<Vec<_>>();
    let mut group = 0;
    let mut scale = 0;
    for (i, token) in tokens[..decimal].iter_mut().enumerate() {
        if *token != NumericToken::Comma {
            continue;
        }
        let left = integer_digits.iter().any(|at| *at < i);
        let right = integer_digits.iter().filter(|at| **at > i).count();
        if left && right > 0 {
            group = right;
            *token = NumericToken::Literal(String::new());
        } else if left {
            scale += 1;
            *token = NumericToken::Literal(String::new());
        } else {
            *token = NumericToken::Literal(",".into());
        }
    }
    // Fractional commas are ordinary literal commas, not scale/group directives.
    for token in &mut tokens[decimal..] {
        if *token == NumericToken::Comma {
            *token = NumericToken::Literal(",".into());
        }
    }
    Some(NumericSection {
        tokens,
        group,
        scale,
    })
}
impl NumericSection {
    fn format(&self, value: f64) -> Result<String> {
        let mut scaled = value;
        for token in &self.tokens {
            if *token == NumericToken::Percent {
                scaled *= 100.0;
            }
        }
        for _ in 0..self.scale {
            scaled /= 1000.0;
        }
        if !scaled.is_finite() {
            return Err(ChartError::InvalidValue {
                element: "c:numFmt value".into(),
                value: scaled.to_string(),
            });
        }
        let point = self
            .tokens
            .iter()
            .position(|t| *t == NumericToken::Point)
            .unwrap_or(self.tokens.len());
        let precision = self.tokens[point..]
            .iter()
            .filter(|t| matches!(t, NumericToken::Digit(_)))
            .count();
        let rounded = format!("{scaled:.precision$}");
        let (integer, fraction) = rounded.split_once('.').unwrap_or((&rounded, ""));
        let integer_places = self.tokens[..point]
            .iter()
            .filter(|t| matches!(t, NumericToken::Digit(_)))
            .count();
        let required = self.tokens[..point]
            .iter()
            .filter(|t| **t == NumericToken::Digit(true))
            .count();
        let integer = if integer == "0" && required == 0 {
            String::new()
        } else {
            format!("{integer:0>required$}")
        };
        let extra = integer.len().saturating_sub(integer_places);
        let mut integer_at = 0;
        let mut fraction_at = 0;
        let mut places = integer_places;
        let mut out = String::new();
        let mut fractional_end = fraction.len();
        for token in self.tokens[point..].iter().rev() {
            if let NumericToken::Digit(required) = token {
                if !required
                    && fractional_end > 0
                    && fraction.as_bytes()[fractional_end - 1] == b'0'
                {
                    fractional_end -= 1;
                } else {
                    break;
                }
            }
        }
        for (at, token) in self.tokens.iter().enumerate() {
            match token {
                NumericToken::Digit(required) if at < point => {
                    let take = if integer_at == 0 { extra + 1 } else { 1 };
                    if integer.len().saturating_sub(integer_at) >= places {
                        for _ in 0..take {
                            if integer_at < integer.len() {
                                out.push(integer.as_bytes()[integer_at] as char);
                                integer_at += 1;
                                let remaining = integer.len() - integer_at;
                                if self.group > 0 && remaining > 0 && remaining % self.group == 0 {
                                    out.push(',');
                                }
                            }
                        }
                    } else if *required {
                        out.push('0');
                    }
                    places = places.saturating_sub(1);
                }
                NumericToken::Digit(required) => {
                    if fraction_at < fractional_end || *required {
                        out.push(
                            fraction
                                .as_bytes()
                                .get(fraction_at)
                                .copied()
                                .unwrap_or(b'0') as char,
                        );
                    }
                    fraction_at += 1;
                }
                NumericToken::Point => {
                    if fractional_end > 0 {
                        out.push('.');
                    }
                }
                NumericToken::Literal(text) => out.push_str(text),
                NumericToken::Percent => out.push('%'),
                NumericToken::Comma => {}
            }
        }
        Ok(out)
    }
}

impl CT_DLbls {
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        Self::from_xml_with_namespaces(xml, &chart_namespace_defaults())
    }

    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) if matches_local_name(element.name().as_ref(), b"dLbls") => {
                    chart_root_prefix(&element)?;
                    if !element_is_in_namespace(&element, C_NS, inherited)? {
                        return Err(ChartError::UnexpectedElement(element_name(&element)));
                    }
                    return Self::from_element(&mut reader, &element, inherited);
                }
                Event::Empty(element) if matches_local_name(element.name().as_ref(), b"dLbls") => {
                    chart_root_prefix(&element)?;
                    let namespaces = chart_bindings(inherited, &element)?;
                    if !element_is_in_namespace(&element, C_NS, inherited)? {
                        return Err(ChartError::UnexpectedElement(element_name(&element)));
                    }
                    let (raw_attributes, _) = capture_fixed_root_attributes(
                        &element,
                        &["xmlns:c", "xmlns:a", "xmlns:r"],
                    )?;
                    return Ok(Self {
                        raw_attributes,
                        namespace_declarations: standalone_namespace_declarations(&namespaces)?,
                        ..Self::default()
                    });
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:dLbls".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(
        reader: &mut Reader<&[u8]>,
        start: &BytesStart<'_>,
        inherited: &NamespaceBindings,
    ) -> Result<Self> {
        reject_conflicting_prefix(start, b"a", A_NS)?;
        let namespaces = chart_bindings(inherited, start)?;
        require_fixed_namespace(&namespaces, b"c", C_NS, start)?;
        let (raw_attributes, _) =
            capture_fixed_root_attributes(start, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
        let namespace_declarations = standalone_namespace_declarations(&namespaces)?;
        let mut state = DataLabelsParseState::new(namespaces);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = chart_child_local(&element, &state.namespaces)?;
                    let raw = capture_element(reader, &element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw)?;
                }
                Event::Empty(element) => {
                    let name = chart_child_local(&element, &state.namespaces)?;
                    let raw = capture_empty_element(&element)?;
                    state.parse_child(name.as_deref().unwrap_or_default(), raw)?;
                }
                event @ (Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::PI(_)
                | Event::GeneralRef(_)) => state.capture_event(capture_event(event)?),
                Event::End(element) if matches_local_name(element.name().as_ref(), b"dLbls") => {
                    return state.finish(raw_attributes, namespace_declarations);
                }
                Event::Eof => return Err(missing_end("c:dLbls")),
                _ => {}
            }
            buffer.clear();
        }
    }

    pub fn to_xml(&self) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        self.write_xml(&mut writer, true)?;
        Ok(writer.into_inner())
    }

    fn write_xml(&self, writer: &mut Writer<Vec<u8>>, standalone: bool) -> Result<()> {
        self.validate()?;
        let mut start = BytesStart::new("c:dLbls");
        if standalone {
            start.push_attribute(("xmlns:c", C_NS));
            start.push_attribute(("xmlns:a", A_NS));
            start.push_attribute(("xmlns:r", R_NS));
        }
        push_attributes(&mut start, &self.namespace_declarations);
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        if let Some(number_format) = &self.number_format {
            number_format.write_xml(writer)?;
        }
        emit_raw(writer, self.raw_children.at(1))?;
        if let Some(position) = self.position {
            write_scalar(
                writer,
                "c:dLblPos",
                position.as_str(),
                self.position_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(2))?;
        write_optional_bool(
            writer,
            "c:showLegendKey",
            self.show_legend_key,
            self.show_legend_key_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(3))?;
        write_optional_bool(
            writer,
            "c:showVal",
            self.show_value,
            self.show_value_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(4))?;
        write_optional_bool(
            writer,
            "c:showCatName",
            self.show_category_name,
            self.show_category_name_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(5))?;
        write_optional_bool(
            writer,
            "c:showSerName",
            self.show_series_name,
            self.show_series_name_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(6))?;
        write_optional_bool(
            writer,
            "c:showPercent",
            self.show_percent,
            self.show_percent_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(7))?;
        write_optional_bool(
            writer,
            "c:showBubbleSize",
            self.show_bubble_size,
            self.show_bubble_size_markup.as_ref(),
        )?;
        emit_raw(writer, self.raw_children.at(8))?;
        if let Some(separator) = &self.separator {
            write_text(
                writer,
                "c:separator",
                separator,
                self.separator_markup
                    .as_ref()
                    .unwrap_or(&TextMarkup::default()),
            )?;
        }
        emit_raw(writer, self.raw_children.at(9))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:dLbls")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    fn validate(&self) -> Result<()> {
        if let Some(number_format) = &self.number_format {
            number_format.validate()?;
        }
        if let Some(separator) = &self.separator {
            validate_xml_text(separator, "c:separator")?;
        }
        Ok(())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

struct DataLabelsParseState {
    namespaces: NamespaceBindings,
    number_format: Option<NumberFormat>,
    position: Option<(DataLabelPosition, ScalarMarkup)>,
    show_legend_key: Option<(bool, ScalarMarkup)>,
    show_value: Option<(bool, ScalarMarkup)>,
    show_category_name: Option<(bool, ScalarMarkup)>,
    show_series_name: Option<(bool, ScalarMarkup)>,
    show_percent: Option<(bool, ScalarMarkup)>,
    show_bubble_size: Option<(bool, ScalarMarkup)>,
    separator: Option<(String, TextMarkup)>,
    raw_children: OrderedRawChildren,
    boundary: usize,
}

impl DataLabelsParseState {
    fn new(namespaces: NamespaceBindings) -> Self {
        Self {
            namespaces,
            number_format: None,
            position: None,
            show_legend_key: None,
            show_value: None,
            show_category_name: None,
            show_series_name: None,
            show_percent: None,
            show_bubble_size: None,
            separator: None,
            raw_children: OrderedRawChildren::default(),
            boundary: 0,
        }
    }

    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(&mut self, name: &[u8], raw: Vec<u8>) -> Result<()> {
        match name {
            b"numFmt" => {
                set_once(
                    &mut self.number_format,
                    NumberFormat::from_xml(&raw)?,
                    "c:numFmt",
                )?;
                self.boundary = self.boundary.max(1);
            }
            b"dLblPos" => {
                let (value, markup) = scalar_value(&raw, "dLblPos")?;
                let lexical = value
                    .ok_or_else(|| invalid_attribute("dLblPos", "val", "<missing>".to_owned()))?;
                let position = DataLabelPosition::parse(&lexical)
                    .ok_or_else(|| invalid_attribute("dLblPos", "val", lexical))?;
                set_once(&mut self.position, (position, markup), "c:dLblPos")?;
                self.boundary = self.boundary.max(2);
            }
            b"showLegendKey" => {
                set_once(
                    &mut self.show_legend_key,
                    parse_bool_value(&raw, "showLegendKey")?,
                    "c:showLegendKey",
                )?;
                self.boundary = self.boundary.max(3);
            }
            b"showVal" => {
                set_once(
                    &mut self.show_value,
                    parse_bool_value(&raw, "showVal")?,
                    "c:showVal",
                )?;
                self.boundary = self.boundary.max(4);
            }
            b"showCatName" => {
                set_once(
                    &mut self.show_category_name,
                    parse_bool_value(&raw, "showCatName")?,
                    "c:showCatName",
                )?;
                self.boundary = self.boundary.max(5);
            }
            b"showSerName" => {
                set_once(
                    &mut self.show_series_name,
                    parse_bool_value(&raw, "showSerName")?,
                    "c:showSerName",
                )?;
                self.boundary = self.boundary.max(6);
            }
            b"showPercent" => {
                set_once(
                    &mut self.show_percent,
                    parse_bool_value(&raw, "showPercent")?,
                    "c:showPercent",
                )?;
                self.boundary = self.boundary.max(7);
            }
            b"showBubbleSize" => {
                set_once(
                    &mut self.show_bubble_size,
                    parse_bool_value(&raw, "showBubbleSize")?,
                    "c:showBubbleSize",
                )?;
                self.boundary = self.boundary.max(8);
            }
            b"separator" => {
                set_once(
                    &mut self.separator,
                    parse_text_element(&raw, b"separator", &self.namespaces)?,
                    "c:separator",
                )?;
                self.boundary = self.boundary.max(9);
            }
            _ => {
                let boundary = data_labels_raw_boundary(name, self.boundary);
                self.raw_children.push(boundary, raw);
                self.boundary = self.boundary.max(boundary);
            }
        }
        Ok(())
    }

    fn finish(
        self,
        raw_attributes: XmlAttributes,
        namespace_declarations: XmlAttributes,
    ) -> Result<CT_DLbls> {
        let (position, position_markup) = optional_markup(self.position);
        let (show_legend_key, show_legend_key_markup) = optional_bool_markup(self.show_legend_key);
        let (show_value, show_value_markup) = optional_bool_markup(self.show_value);
        let (show_category_name, show_category_name_markup) =
            optional_bool_markup(self.show_category_name);
        let (show_series_name, show_series_name_markup) =
            optional_bool_markup(self.show_series_name);
        let (show_percent, show_percent_markup) = optional_bool_markup(self.show_percent);
        let (show_bubble_size, show_bubble_size_markup) =
            optional_bool_markup(self.show_bubble_size);
        let (separator, separator_markup) = self
            .separator
            .map(|(value, markup)| (Some(value), Some(markup)))
            .unwrap_or((None, None));
        let labels = CT_DLbls {
            number_format: self.number_format,
            position,
            separator,
            show_legend_key,
            show_value,
            show_category_name,
            show_series_name,
            show_percent,
            show_bubble_size,
            position_markup,
            show_legend_key_markup,
            show_value_markup,
            show_category_name_markup,
            show_series_name_markup,
            show_percent_markup,
            show_bubble_size_markup,
            separator_markup,
            raw_attributes,
            namespace_declarations,
            raw_children: raw_children_in_schema_order(&self.raw_children, 9),
        };
        labels.validate()?;
        Ok(labels)
    }
}

fn data_labels_raw_boundary(name: &[u8], current: usize) -> usize {
    match name {
        b"dLbl" | b"delete" => 0,
        b"spPr" | b"txPr" => 1,
        b"showLeaderLines" | b"leaderLines" | b"extLst" => 9,
        _ => current,
    }
}

fn optional_bool_markup(value: Option<(bool, ScalarMarkup)>) -> (bool, Option<ScalarMarkup>) {
    value
        .map(|(value, markup)| (value, Some(markup)))
        .unwrap_or((false, None))
}

fn write_optional_bool(
    writer: &mut Writer<Vec<u8>>,
    tag: &str,
    value: bool,
    markup: Option<&ScalarMarkup>,
) -> Result<()> {
    if value || markup.is_some() {
        write_scalar(writer, tag, bool_lexical(value), markup)?;
    }
    Ok(())
}

fn default_axis_id_markup(id: AxisId) -> AxisIdMarkup {
    AxisIdMarkup {
        scalar: ScalarMarkup::default(),
        parsed: id,
        lexical: id.value().to_string(),
    }
}

fn parse_axis_id_scalar(xml: &[u8], local: &str) -> Result<(AxisId, AxisIdMarkup)> {
    let (value, scalar) = scalar_value(xml, local)?;
    let lexical = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    let parsed = lexical
        .parse::<i64>()
        .map_err(|_| invalid_attribute(local, "val", lexical.clone()))?;
    let id = AxisId::new(parsed).map_err(|_| invalid_attribute(local, "val", lexical.clone()))?;
    Ok((
        id,
        AxisIdMarkup {
            scalar,
            parsed: id,
            lexical,
        },
    ))
}

fn write_axis_id<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    id: AxisId,
    markup: &AxisIdMarkup,
) -> Result<()> {
    AxisId::new(id.value())?;
    let normalized;
    let value = if id == markup.parsed {
        markup.lexical.as_str()
    } else {
        normalized = id.value().to_string();
        normalized.as_str()
    };
    write_scalar(writer, tag, value, Some(&markup.scalar))
}

fn parse_f64_scalar(xml: &[u8], local: &str) -> Result<(f64, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    let parsed = value
        .parse::<f64>()
        .map_err(|_| invalid_attribute(local, "val", value.clone()))?;
    if !parsed.is_finite() {
        return Err(invalid_attribute(local, "val", value));
    }
    Ok((parsed, markup))
}

fn parse_axis_position(xml: &[u8]) -> Result<(AxisPosition, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, "axPos")?;
    let value = value.ok_or_else(|| invalid_attribute("axPos", "val", "<missing>".to_owned()))?;
    let parsed =
        AxisPosition::parse(&value).ok_or_else(|| invalid_attribute("axPos", "val", value))?;
    Ok((parsed, markup))
}

fn parse_axis_crosses(xml: &[u8]) -> Result<(Crosses, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, "crosses")?;
    let value = value.ok_or_else(|| invalid_attribute("crosses", "val", "<missing>".to_owned()))?;
    let parsed =
        Crosses::parse(&value).ok_or_else(|| invalid_attribute("crosses", "val", value))?;
    Ok((parsed, markup))
}

fn parse_tick_mark(xml: &[u8], local: &str) -> Result<(TickMark, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    let parsed = TickMark::parse(&value).ok_or_else(|| invalid_attribute(local, "val", value))?;
    Ok((parsed, markup))
}

fn parse_tick_label_position(xml: &[u8]) -> Result<(TickLabelPosition, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, "tickLblPos")?;
    let value =
        value.ok_or_else(|| invalid_attribute("tickLblPos", "val", "<missing>".to_owned()))?;
    let parsed = TickLabelPosition::parse(&value)
        .ok_or_else(|| invalid_attribute("tickLblPos", "val", value))?;
    Ok((parsed, markup))
}

fn optional_markup<T>(value: Option<(T, ScalarMarkup)>) -> (Option<T>, Option<ScalarMarkup>) {
    value
        .map(|(value, markup)| (Some(value), Some(markup)))
        .unwrap_or((None, None))
}

fn optional_scalar_markup_eq(left: &Option<ScalarMarkup>, right: &Option<ScalarMarkup>) -> bool {
    let empty = ScalarMarkup::default();
    left.as_ref().unwrap_or(&empty) == right.as_ref().unwrap_or(&empty)
}

fn axis_id_markup_eq(left: &AxisIdMarkup, right: &AxisIdMarkup) -> bool {
    left.scalar == right.scalar
}

const fn bool_lexical(value: bool) -> &'static str {
    if value { "1" } else { "0" }
}

fn parse_bool_lexical(element: &str, attribute: &str, value: &str) -> Result<bool> {
    match value {
        "1" | "true" => Ok(true),
        "0" | "false" => Ok(false),
        _ => Err(invalid_attribute(element, attribute, value.to_owned())),
    }
}

impl CT_Title {
    fn plain_text_with_font(text: &str, font: Option<&ChartFont>) -> Result<Self> {
        let body = if let Some(font) = font {
            let def_rpr = chart_font_def_rpr_xml(font);
            let escaped = quick_xml::escape::escape(text);
            let xml = format!(
                r#"<c:txPr xmlns:c="{C_NS}" xmlns:a="{A_NS}"><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{def_rpr}</a:pPr><a:r><a:t>{escaped}</a:t></a:r><a:endParaRPr/></a:p></c:txPr>"#
            );
            CT_TextBody::from_xml_as(xml.as_bytes(), b"txPr")?
        } else {
            let mut body = CT_TextBody::new();
            body.set_text(text);
            body
        };
        let mut raw_children = OrderedRawChildren::default();
        raw_children.push(1, br#"<c:layout/><c:overlay val="0"/>"#.to_vec());
        Ok(Self {
            text: Some(body),
            raw_children,
            ..Self::default()
        })
    }

    fn from_xml(xml: &[u8]) -> Result<Self> {
        let (raw_attributes, raw_children) = parse_raw_shell(xml, b"title", "c:title")?;
        Ok(Self {
            text: None,
            raw_attributes,
            raw_children,
        })
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        if self.text.is_none() {
            return write_raw_shell(writer, "c:title", &self.raw_attributes, &self.raw_children);
        }
        let mut start = BytesStart::new("c:title");
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        writer
            .write_event(Event::Start(BytesStart::new("c:tx")))
            .map_err(OxmlError::from)?;
        if let Some(text) = &self.text {
            text.write_xml_as(writer, "c:rich")?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("c:tx")))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(1))?;
        writer
            .write_event(Event::End(BytesEnd::new("c:title")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

impl CT_PlotArea {
    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let (raw_attributes, captured_children) = parse_raw_shell(xml, b"plotArea", "c:plotArea")?;
        let namespace_bindings = root_chart_bindings(xml, b"plotArea", inherited)?;
        let direct_roots: Vec<_> = captured_children
            .at(0)
            .filter_map(|raw| chart_root_local(raw, &namespace_bindings).transpose())
            .collect::<Result<_>>()?;
        let plot_roots: Vec<_> = direct_roots
            .iter()
            .filter(|local| is_plot_container(local))
            .cloned()
            .collect();
        let typed_local = (plot_roots.len() == 1
            && matches!(
                plot_roots[0].as_slice(),
                b"barChart"
                    | b"lineChart"
                    | b"pieChart"
                    | b"doughnutChart"
                    | b"areaChart"
                    | b"scatterChart"
                    | b"radarChart"
            ))
        .then(|| plot_roots[0].clone());

        let Some(typed_local) = typed_local else {
            return Ok(Self {
                raw_attributes,
                raw_children: captured_children,
                namespace_bindings,
                plots: None,
                plot_markup: Vec::new(),
                axes: Vec::new(),
            });
        };

        let mut parsed_axes = std::collections::VecDeque::new();
        let mut declared_axis_ids = BTreeSet::new();
        for raw in captured_children.at(0) {
            if chart_root_local(raw, &namespace_bindings)?
                .as_deref()
                .and_then(AxisKind::parse)
                .is_some()
            {
                let axis = Axis::from_xml_with_namespaces(raw, &namespace_bindings)?;
                declared_axis_ids.insert(axis.id.value());
                parsed_axes.push_back(axis);
            }
        }

        let mut raw_children = OrderedRawChildren::default();
        let mut plots = Vec::new();
        let mut plot_markup = Vec::new();
        let mut axes = Vec::new();
        let mut boundary = 0usize;
        for raw in captured_children.at(0) {
            let local = chart_root_local(raw, &namespace_bindings)?;
            if local.as_deref() == Some(typed_local.as_slice()) {
                let (plot, markup) =
                    parse_plot(raw, &namespace_bindings, Some(&declared_axis_ids))?;
                plots.push(plot);
                plot_markup.push(markup);
                boundary = 1;
            } else if local.as_deref().and_then(AxisKind::parse).is_some() {
                if let Some(axis) = parsed_axes.pop_front() {
                    axes.push(axis);
                }
                boundary = axes.len() + 1;
            } else {
                raw_children.push(boundary, raw.to_vec());
            }
        }
        let plot_area = Self {
            raw_attributes,
            raw_children,
            namespace_bindings,
            plots: Some(plots),
            plot_markup,
            axes,
        };
        plot_area.validate_typed()?;
        Ok(plot_area)
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        let Some(plots) = &self.plots else {
            return write_raw_shell(
                writer,
                "c:plotArea",
                &self.raw_attributes,
                &self.raw_children,
            );
        };
        self.validate_typed()?;
        let mut start = BytesStart::new("c:plotArea");
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        for (index, plot) in plots.iter().enumerate() {
            write_plot(
                writer,
                plot,
                self.plot_markup
                    .get(index)
                    .unwrap_or(&PlotMarkup::default()),
            )?;
        }
        emit_raw(writer, self.raw_children.at(1))?;
        for (index, axis) in self.axes.iter().enumerate() {
            writer
                .get_mut()
                .write_all(&axis.to_xml()?)
                .map_err(OxmlError::from)?;
            emit_raw(writer, self.raw_children.at(index + 2))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("c:plotArea")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }

    /// Creates a supported single-family plot area with owned axes.
    pub fn new(plots: Vec<Plot>, axes: Vec<Axis>) -> Result<Self> {
        let plot_markup = plots
            .iter()
            .map(|plot| {
                let mut markup = PlotMarkup::default();
                if matches!(plot, Plot::Line { .. }) {
                    markup.marker = Some(ScalarMarkup::default());
                    markup.smooth = Some(ScalarMarkup::default());
                }
                if matches!(plot, Plot::Doughnut { .. }) {
                    markup.hole_size = Some(ScalarMarkup::default());
                }
                markup
            })
            .collect();
        let plot_area = Self {
            raw_attributes: Vec::new(),
            raw_children: OrderedRawChildren::default(),
            namespace_bindings: chart_namespace_defaults(),
            plot_markup,
            plots: Some(plots),
            axes,
        };
        plot_area.validate_typed()?;
        Ok(plot_area)
    }

    /// Returns the owned supported plots, or an error for an opaque choice.
    pub fn plots(&self) -> Result<&[Plot]> {
        self.plots
            .as_deref()
            .ok_or_else(|| ChartError::InvalidValue {
                element: "c:plotArea".to_owned(),
                value: "unsupported or combination plot area is opaque".to_owned(),
            })
    }

    /// Returns mutable supported plots without exposing opaque content to edits.
    pub fn plots_mut(&mut self) -> Result<&mut [Plot]> {
        self.plots
            .as_deref_mut()
            .ok_or_else(|| ChartError::InvalidValue {
                element: "c:plotArea".to_owned(),
                value: "cannot combine typed plots with an opaque plot choice".to_owned(),
            })
    }

    /// Parses the common series payloads nested in category-based plot shells.
    pub fn series(&self) -> Result<Vec<Series>> {
        if let Some(plots) = &self.plots {
            return Ok(plots
                .iter()
                .flat_map(|plot| match plot {
                    Plot::Bar { series, .. }
                    | Plot::Line { series, .. }
                    | Plot::Pie { series, .. }
                    | Plot::Doughnut { series, .. }
                    | Plot::Area { series, .. }
                    | Plot::Scatter { series, .. }
                    | Plot::Radar { series, .. } => series.clone(),
                })
                .collect());
        }
        let mut series = Vec::new();
        for raw in self.raw_children.at(0) {
            parse_plot_series(raw, &self.namespace_bindings, &mut series)?;
        }
        Ok(series)
    }

    /// Parses and validates the direct axis children of this plot area.
    pub fn axes(&self) -> Result<Vec<Axis>> {
        if self.plots.is_some() {
            self.validate_typed()?;
            return Ok(self.axes.clone());
        }
        let mut axes = Vec::new();
        for raw in self.raw_children.at(0) {
            if let Some(axis) = parse_plot_axis(raw, &self.namespace_bindings)? {
                axes.push(axis);
            }
        }
        validate_axis_pairs(&axes)?;
        Ok(axes)
    }

    fn validate_typed(&self) -> Result<()> {
        let plots = self
            .plots
            .as_ref()
            .ok_or_else(|| ChartError::InvalidValue {
                element: "c:plotArea".to_owned(),
                value: "opaque plot area has no typed validation view".to_owned(),
            })?;
        if plots.len() != 1 {
            return Err(ChartError::InvalidValue {
                element: "c:plotArea".to_owned(),
                value: "typed plot area requires exactly one plot family".to_owned(),
            });
        }
        validate_axis_pairs(&self.axes)?;
        for plot in plots {
            plot.validate()?;
            if let Some(axis_ids) = plot.axis_ids() {
                for id in axis_ids {
                    if !self.axes.iter().any(|axis| axis.id == id) {
                        return Err(ChartError::InvalidValue {
                            element: "c:axId".to_owned(),
                            value: format!("plot references missing axis {}", id.value()),
                        });
                    }
                }
            } else if !self.axes.is_empty() {
                return Err(ChartError::InvalidValue {
                    element: "c:plotArea".to_owned(),
                    value: "pie and doughnut plot areas must not own axes".to_owned(),
                });
            }
            if plot.axis_ids().is_some() && self.axes.len() != 2 {
                return Err(ChartError::InvalidValue {
                    element: "c:plotArea".to_owned(),
                    value: format!(
                        "axis-owned plot requires exactly 2 axes, found {}",
                        self.axes.len()
                    ),
                });
            }
        }
        Ok(())
    }
}

impl Default for CT_PlotArea {
    fn default() -> Self {
        Self {
            raw_attributes: Vec::new(),
            raw_children: OrderedRawChildren::default(),
            namespace_bindings: chart_namespace_defaults(),
            plots: Some(Vec::new()),
            plot_markup: Vec::new(),
            axes: Vec::new(),
        }
    }
}

fn chart_root_local(xml: &[u8], inherited: &NamespaceBindings) -> Result<Option<Vec<u8>>> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) | Event::Empty(element) => {
                return Ok(element_is_in_namespace(&element, C_NS, inherited)?
                    .then(|| local_name(element.name().as_ref()).to_vec()));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
        buffer.clear();
    }
}

fn is_plot_container(local: &[u8]) -> bool {
    matches!(
        local,
        b"areaChart"
            | b"area3DChart"
            | b"barChart"
            | b"bar3DChart"
            | b"bubbleChart"
            | b"doughnutChart"
            | b"lineChart"
            | b"line3DChart"
            | b"ofPieChart"
            | b"pieChart"
            | b"pie3DChart"
            | b"radarChart"
            | b"scatterChart"
            | b"stockChart"
            | b"surfaceChart"
            | b"surface3DChart"
    )
}

fn parse_plot(
    xml: &[u8],
    inherited: &NamespaceBindings,
    declared_axis_ids: Option<&BTreeSet<i64>>,
) -> Result<(Plot, PlotMarkup)> {
    let local = chart_root_local(xml, inherited)?
        .ok_or_else(|| ChartError::MissingElement("c:barChart or c:lineChart".to_owned()))?;
    match local.as_slice() {
        b"barChart" => parse_bar_plot(xml, inherited, declared_axis_ids),
        b"lineChart" => parse_line_plot(xml, inherited, declared_axis_ids),
        b"pieChart" | b"doughnutChart" | b"areaChart" | b"scatterChart" | b"radarChart" => {
            parse_remaining_plot(xml, inherited, &local)
        }
        _ => Err(ChartError::UnexpectedElement(format!(
            "c:{}",
            String::from_utf8_lossy(&local)
        ))),
    }
}

fn resolve_bar_or_line_axis_ids(
    root: &str,
    mut axis_ids: Vec<(AxisId, AxisIdMarkup, Vec<u8>)>,
    declared_axis_ids: Option<&BTreeSet<i64>>,
    raw_children: &mut OrderedRawChildren,
    axis_raw_base: usize,
) -> Result<([AxisId; 2], Vec<AxisIdMarkup>)> {
    if axis_ids.len() >= 3
        && let Some(declared) = declared_axis_ids
    {
        if declared.contains(&axis_ids[0].0.value()) && declared.contains(&axis_ids[1].0.value()) {
            for extra in axis_ids.drain(2..) {
                raw_children.push(axis_raw_base + 2, extra.2);
            }
        } else if axis_ids.len() == 3 {
            let matched: Vec<usize> = axis_ids
                .iter()
                .enumerate()
                .filter_map(|(idx, (id, _, _))| declared.contains(&id.value()).then_some(idx))
                .collect();
            if matched.len() == 2
                && let Some(undeclared_idx) = (0..3).find(|idx| !matched.contains(idx))
            {
                let slot = match undeclared_idx {
                    0 => axis_raw_base,
                    1 => axis_raw_base + 1,
                    _ => axis_raw_base + 2,
                };
                let undeclared = axis_ids.remove(undeclared_idx);
                raw_children.push(slot, undeclared.2);
            }
        }
    }
    let found = axis_ids.len();
    match <[_; 2]>::try_from(axis_ids) {
        Ok([first, second]) => Ok(([first.0, second.0], vec![first.1, second.1])),
        Err(_) => Err(ChartError::InvalidValue {
            element: format!("c:{root}/c:axId"),
            value: format!("expected 2, found {found}"),
        }),
    }
}

fn parse_remaining_plot(
    xml: &[u8],
    inherited: &NamespaceBindings,
    local: &[u8],
) -> Result<(Plot, PlotMarkup)> {
    let root = String::from_utf8_lossy(local).into_owned();
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), local) => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let (mut raw_attributes, namespace_declarations) =
                    capture_fixed_root_attributes(&element, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
                raw_attributes.splice(0..0, namespace_declarations);
                let mut grouping = None;
                let mut style = None;
                let mut first_slice_angle = None;
                let mut hole_size = None;
                let mut series = Vec::new();
                let mut data_labels = None;
                let mut axis_ids = Vec::new();
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            parse_remaining_plot_child(
                                local,
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut grouping,
                                &mut style,
                                &mut first_slice_angle,
                                &mut hole_size,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            parse_remaining_plot_child(
                                local,
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut grouping,
                                &mut style,
                                &mut first_slice_angle,
                                &mut hole_size,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), local) => {
                            let needs_axes =
                                matches!(local, b"areaChart" | b"scatterChart" | b"radarChart");
                            if needs_axes && axis_ids.len() != 2 {
                                return Err(ChartError::InvalidValue {
                                    element: format!("c:{root}/c:axId"),
                                    value: format!("expected 2, found {}", axis_ids.len()),
                                });
                            }
                            if !needs_axes && !axis_ids.is_empty() {
                                return Err(ChartError::InvalidValue {
                                    element: format!("c:{root}/c:axId"),
                                    value: "axis-free plot contains axis references".to_owned(),
                                });
                            }
                            let parsed_ids = needs_axes.then(|| [axis_ids[0].0, axis_ids[1].0]);
                            let original_series_keys = series
                                .iter()
                                .map(|item| (item.index, item.order))
                                .collect::<Vec<_>>();
                            let plot = match local {
                                b"pieChart" => Plot::Pie {
                                    first_slice_angle: first_slice_angle
                                        .as_ref()
                                        .map_or(0, |item| item.0),
                                    series,
                                    data_labels,
                                },
                                b"doughnutChart" => Plot::Doughnut {
                                    first_slice_angle: first_slice_angle
                                        .as_ref()
                                        .map_or(0, |item| item.0),
                                    hole_size: hole_size.as_ref().map_or(50, |item| item.0),
                                    series,
                                    data_labels,
                                },
                                b"areaChart" => Plot::Area {
                                    grouping: grouping
                                        .as_ref()
                                        .ok_or_else(|| {
                                            ChartError::MissingElement("c:grouping".to_owned())
                                        })?
                                        .0,
                                    series,
                                    data_labels,
                                    axis_ids: parsed_ids.ok_or_else(|| {
                                        ChartError::MissingElement("c:areaChart/c:axId".to_owned())
                                    })?,
                                },
                                b"scatterChart" => {
                                    let lexical = style
                                        .as_ref()
                                        .ok_or_else(|| {
                                            ChartError::MissingElement("c:scatterStyle".to_owned())
                                        })?
                                        .0
                                        .as_str();
                                    Plot::Scatter {
                                        style: ScatterStyle::parse(lexical).ok_or_else(|| {
                                            invalid_attribute(
                                                "scatterStyle",
                                                "val",
                                                lexical.to_owned(),
                                            )
                                        })?,
                                        series,
                                        data_labels,
                                        axis_ids: parsed_ids.ok_or_else(|| {
                                            ChartError::MissingElement(
                                                "c:scatterChart/c:axId".to_owned(),
                                            )
                                        })?,
                                    }
                                }
                                b"radarChart" => {
                                    let lexical = style
                                        .as_ref()
                                        .ok_or_else(|| {
                                            ChartError::MissingElement("c:radarStyle".to_owned())
                                        })?
                                        .0
                                        .as_str();
                                    Plot::Radar {
                                        style: RadarStyle::parse(lexical).ok_or_else(|| {
                                            invalid_attribute(
                                                "radarStyle",
                                                "val",
                                                lexical.to_owned(),
                                            )
                                        })?,
                                        series,
                                        data_labels,
                                        axis_ids: parsed_ids.ok_or_else(|| {
                                            ChartError::MissingElement(
                                                "c:radarChart/c:axId".to_owned(),
                                            )
                                        })?,
                                    }
                                }
                                _ => {
                                    return Err(ChartError::UnexpectedElement(format!(
                                        "c:{}",
                                        String::from_utf8_lossy(local)
                                    )));
                                }
                            };
                            plot.validate()?;
                            let final_boundary = boundary.max(original_series_keys.len() + 6);
                            return Ok((
                                plot,
                                PlotMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(
                                        &raw_children,
                                        final_boundary,
                                    ),
                                    grouping: grouping.map(|item| item.1),
                                    first_slice_angle: first_slice_angle.map(|item| item.1),
                                    hole_size: hole_size.map(|item| item.1),
                                    style: style.map(|item| item.1),
                                    axis_ids: axis_ids.into_iter().map(|item| item.1).collect(),
                                    original_series_keys,
                                    original_axis_ids: parsed_ids
                                        .map_or_else(Vec::new, |ids| ids.to_vec()),
                                    parsed_remaining: match local {
                                        b"pieChart" => Some("pieChart"),
                                        b"doughnutChart" => Some("doughnutChart"),
                                        b"areaChart" => Some("areaChart"),
                                        b"scatterChart" => Some("scatterChart"),
                                        b"radarChart" => Some("radarChart"),
                                        _ => None,
                                    },
                                    ..PlotMarkup::default()
                                },
                            ));
                        }
                        Event::Eof => return Err(missing_end(&format!("c:{root}"))),
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), local) => {
                return Err(ChartError::MissingElement("c:ser".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement(format!("c:{root}"))),
            _ => {}
        }
        buffer.clear();
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_remaining_plot_child(
    root: &[u8],
    name: &[u8],
    raw: Vec<u8>,
    namespaces: &NamespaceBindings,
    grouping: &mut Option<(Grouping, ScalarMarkup)>,
    style: &mut Option<(String, ScalarMarkup)>,
    first_slice_angle: &mut Option<(u16, ScalarMarkup)>,
    hole_size: &mut Option<(u8, ScalarMarkup)>,
    series: &mut Vec<Series>,
    data_labels: &mut Option<CT_DLbls>,
    axis_ids: &mut Vec<(AxisId, AxisIdMarkup)>,
    raw_children: &mut OrderedRawChildren,
    boundary: &mut usize,
) -> Result<()> {
    let property_first = matches!(root, b"areaChart" | b"scatterChart" | b"radarChart");
    let base = usize::from(property_first);
    match name {
        b"grouping" if root == b"areaChart" => {
            let (value, markup) = required_scalar(&raw, "grouping")?;
            let parsed = Grouping::parse(&value)
                .ok_or_else(|| invalid_attribute("grouping", "val", value))?;
            set_once(grouping, (parsed, markup), "c:grouping")?;
            *boundary = (*boundary).max(1);
        }
        b"scatterStyle" if root == b"scatterChart" => {
            let (value, markup) = required_scalar(&raw, "scatterStyle")?;
            if ScatterStyle::parse(&value).is_none() {
                return Err(invalid_attribute("scatterStyle", "val", value));
            }
            set_once(style, (value, markup), "c:scatterStyle")?;
            *boundary = (*boundary).max(1);
        }
        b"radarStyle" if root == b"radarChart" => {
            let (value, markup) = required_scalar(&raw, "radarStyle")?;
            if RadarStyle::parse(&value).is_none() {
                return Err(invalid_attribute("radarStyle", "val", value));
            }
            set_once(style, (value, markup), "c:radarStyle")?;
            *boundary = (*boundary).max(1);
        }
        b"ser" => {
            series.push(Series::from_xml_with_namespaces(&raw, namespaces)?);
            *boundary = (*boundary).max(base + series.len());
        }
        b"dLbls" => {
            set_once(
                data_labels,
                CT_DLbls::from_xml_with_namespaces(&raw, namespaces)?,
                "c:dLbls",
            )?;
            *boundary = (*boundary).max(base + series.len() + 1);
        }
        b"firstSliceAng" if matches!(root, b"pieChart" | b"doughnutChart") => {
            let (value, markup) = required_scalar(&raw, "firstSliceAng")?;
            let parsed = value
                .parse::<u16>()
                .map_err(|_| invalid_attribute("firstSliceAng", "val", value.clone()))?;
            if parsed > 360 {
                return Err(invalid_attribute("firstSliceAng", "val", value));
            }
            set_once(first_slice_angle, (parsed, markup), "c:firstSliceAng")?;
            *boundary = (*boundary).max(series.len() + 2);
        }
        b"holeSize" if root == b"doughnutChart" => {
            let (value, markup) = required_scalar(&raw, "holeSize")?;
            let parsed = value
                .parse::<u8>()
                .map_err(|_| invalid_attribute("holeSize", "val", value.clone()))?;
            if !(10..=90).contains(&parsed) {
                return Err(invalid_attribute("holeSize", "val", value));
            }
            set_once(hole_size, (parsed, markup), "c:holeSize")?;
            *boundary = (*boundary).max(series.len() + 3);
        }
        b"axId" if property_first => {
            if axis_ids.len() == 2 {
                if root != b"areaChart" {
                    return Err(ChartError::DuplicateElement("c:axId".to_owned()));
                }
                raw_children.push(base + series.len() + 3, raw);
                return Ok(());
            }
            axis_ids.push(parse_axis_id_scalar(&raw, "axId")?);
            *boundary = (*boundary).max(base + series.len() + 1 + axis_ids.len());
        }
        b"axId" => {
            return Err(ChartError::InvalidValue {
                element: "c:axId".to_owned(),
                value: "axis-free plot contains axis reference".to_owned(),
            });
        }
        _ => {
            let raw_boundary = match (root, name) {
                (_, b"varyColors") => base,
                (b"pieChart", b"extLst") => series.len() + 2,
                (b"doughnutChart", b"extLst") => series.len() + 3,
                (b"areaChart" | b"scatterChart" | b"radarChart", b"dropLines") => {
                    base + series.len() + 1
                }
                (b"areaChart" | b"scatterChart" | b"radarChart", b"extLst") => {
                    base + series.len() + 3
                }
                _ => *boundary,
            };
            raw_children.push(raw_boundary, raw);
            *boundary = (*boundary).max(raw_boundary);
        }
    }
    Ok(())
}

fn parse_bar_plot(
    xml: &[u8],
    inherited: &NamespaceBindings,
    declared_axis_ids: Option<&BTreeSet<i64>>,
) -> Result<(Plot, PlotMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), b"barChart") => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let (mut raw_attributes, namespace_declarations) =
                    capture_fixed_root_attributes(&element, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
                raw_attributes.splice(0..0, namespace_declarations);
                let mut direction = None;
                let mut grouping = None;
                let mut gap_width = None;
                let mut overlap = None;
                let mut series = Vec::new();
                let mut data_labels = None;
                let mut axis_ids = Vec::new();
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            parse_bar_child(
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut direction,
                                &mut grouping,
                                &mut gap_width,
                                &mut overlap,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            parse_bar_child(
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut direction,
                                &mut grouping,
                                &mut gap_width,
                                &mut overlap,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), b"barChart") => {
                            let (direction, direction_markup) = direction
                                .ok_or_else(|| ChartError::MissingElement("c:barDir".to_owned()))?;
                            let (grouping, grouping_markup) = grouping.ok_or_else(|| {
                                ChartError::MissingElement("c:grouping".to_owned())
                            })?;
                            let (parsed_ids, axis_id_markups) = resolve_bar_or_line_axis_ids(
                                "barChart",
                                axis_ids,
                                declared_axis_ids,
                                &mut raw_children,
                                series.len() + 5,
                            )?;
                            let original_series_keys: Vec<(u32, u32)> =
                                series.iter().map(|item| (item.index, item.order)).collect();
                            let plot = Plot::Bar {
                                direction,
                                grouping,
                                gap_width: gap_width.as_ref().map_or(150, |item| item.0),
                                overlap: overlap.as_ref().map_or(0, |item| item.0),
                                series,
                                data_labels,
                                axis_ids: parsed_ids,
                            };
                            plot.validate()?;
                            return Ok((
                                plot,
                                PlotMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(
                                        &raw_children,
                                        original_series_keys.len() + 7,
                                    ),
                                    direction: Some(direction_markup),
                                    grouping: Some(grouping_markup),
                                    gap_width: gap_width.map(|item| item.1),
                                    overlap: overlap.map(|item| item.1),
                                    marker: None,
                                    smooth: None,
                                    first_slice_angle: None,
                                    hole_size: None,
                                    style: None,
                                    axis_ids: axis_id_markups,
                                    original_series_keys,
                                    original_axis_ids: parsed_ids.to_vec(),
                                    parsed_bar: Some(true),
                                    parsed_remaining: None,
                                },
                            ));
                        }
                        Event::Eof => return Err(missing_end("c:barChart")),
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), b"barChart") => {
                return Err(ChartError::MissingElement("c:barDir".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement("c:barChart".to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_bar_child(
    name: &[u8],
    raw: Vec<u8>,
    namespaces: &NamespaceBindings,
    direction: &mut Option<(BarDirection, ScalarMarkup)>,
    grouping: &mut Option<(BarGrouping, ScalarMarkup)>,
    gap_width: &mut Option<(u16, ScalarMarkup)>,
    overlap: &mut Option<(i8, ScalarMarkup)>,
    series: &mut Vec<Series>,
    data_labels: &mut Option<CT_DLbls>,
    axis_ids: &mut Vec<(AxisId, AxisIdMarkup, Vec<u8>)>,
    raw_children: &mut OrderedRawChildren,
    boundary: &mut usize,
) -> Result<()> {
    match name {
        b"barDir" => {
            let (value, markup) = required_scalar(&raw, "barDir")?;
            let value = BarDirection::parse(&value)
                .ok_or_else(|| invalid_attribute("barDir", "val", value))?;
            set_once(direction, (value, markup), "c:barDir")?;
            *boundary = (*boundary).max(1);
        }
        b"grouping" => {
            let (value, markup) = required_scalar(&raw, "grouping")?;
            let value = BarGrouping::parse(&value)
                .ok_or_else(|| invalid_attribute("grouping", "val", value))?;
            set_once(grouping, (value, markup), "c:grouping")?;
            *boundary = (*boundary).max(2);
        }
        b"ser" => {
            series.push(Series::from_xml_with_namespaces(&raw, namespaces)?);
            *boundary = (*boundary).max(series.len() + 2);
        }
        b"dLbls" => {
            set_once(
                data_labels,
                CT_DLbls::from_xml_with_namespaces(&raw, namespaces)?,
                "c:dLbls",
            )?;
            *boundary = (*boundary).max(series.len() + 3);
        }
        b"gapWidth" => {
            let (value, markup) = required_scalar(&raw, "gapWidth")?;
            let parsed = value
                .parse::<u16>()
                .map_err(|_| invalid_attribute("gapWidth", "val", value.clone()))?;
            if parsed > 500 {
                return Err(invalid_attribute("gapWidth", "val", value));
            }
            set_once(gap_width, (parsed, markup), "c:gapWidth")?;
            *boundary = (*boundary).max(series.len() + 4);
        }
        b"overlap" => {
            let (value, markup) = required_scalar(&raw, "overlap")?;
            let parsed = value
                .parse::<i8>()
                .map_err(|_| invalid_attribute("overlap", "val", value.clone()))?;
            if !(-100..=100).contains(&parsed) {
                return Err(invalid_attribute("overlap", "val", value));
            }
            set_once(overlap, (parsed, markup), "c:overlap")?;
            *boundary = (*boundary).max(series.len() + 5);
        }
        b"axId" => {
            let (id, markup) = parse_axis_id_scalar(&raw, "axId")?;
            axis_ids.push((id, markup, raw));
            *boundary = (*boundary).max(series.len() + 5 + axis_ids.len().min(2));
        }
        _ => raw_children.push(*boundary, raw),
    }
    Ok(())
}

fn parse_line_plot(
    xml: &[u8],
    inherited: &NamespaceBindings,
    declared_axis_ids: Option<&BTreeSet<i64>>,
) -> Result<(Plot, PlotMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), b"lineChart") => {
                let namespaces = typed_rewrite_bindings(&element, inherited)?;
                let (mut raw_attributes, namespace_declarations) =
                    capture_fixed_root_attributes(&element, &["xmlns:c", "xmlns:a", "xmlns:r"])?;
                raw_attributes.splice(0..0, namespace_declarations);
                let mut grouping = None;
                let mut marker = None;
                let mut smooth = None;
                let mut series = Vec::new();
                let mut data_labels = None;
                let mut axis_ids = Vec::new();
                let mut raw_children = OrderedRawChildren::default();
                let mut boundary = 0usize;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            parse_line_child(
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut grouping,
                                &mut marker,
                                &mut smooth,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_empty_element(&child)?;
                            parse_line_child(
                                name.as_deref().unwrap_or_default(),
                                raw,
                                &namespaces,
                                &mut grouping,
                                &mut marker,
                                &mut smooth,
                                &mut series,
                                &mut data_labels,
                                &mut axis_ids,
                                &mut raw_children,
                                &mut boundary,
                            )?;
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(boundary, capture_event(event)?);
                        }
                        Event::End(end)
                            if matches_local_name(end.name().as_ref(), b"lineChart") =>
                        {
                            let (grouping, grouping_markup) = grouping.ok_or_else(|| {
                                ChartError::MissingElement("c:grouping".to_owned())
                            })?;
                            let (parsed_ids, axis_id_markups) = resolve_bar_or_line_axis_ids(
                                "lineChart",
                                axis_ids,
                                declared_axis_ids,
                                &mut raw_children,
                                series.len() + 4,
                            )?;
                            let original_series_keys: Vec<(u32, u32)> =
                                series.iter().map(|item| (item.index, item.order)).collect();
                            let plot = Plot::Line {
                                grouping,
                                marker: marker.as_ref().is_some_and(|item| item.0),
                                smooth: smooth.as_ref().is_some_and(|item| item.0),
                                series,
                                data_labels,
                                axis_ids: parsed_ids,
                            };
                            plot.validate()?;
                            return Ok((
                                plot,
                                PlotMarkup {
                                    raw_attributes,
                                    raw_children: raw_children_in_schema_order(
                                        &raw_children,
                                        original_series_keys.len() + 6,
                                    ),
                                    direction: None,
                                    grouping: Some(grouping_markup),
                                    gap_width: None,
                                    overlap: None,
                                    marker: marker.map(|item| item.1),
                                    smooth: smooth.map(|item| item.1),
                                    first_slice_angle: None,
                                    hole_size: None,
                                    style: None,
                                    axis_ids: axis_id_markups,
                                    original_series_keys,
                                    original_axis_ids: parsed_ids.to_vec(),
                                    parsed_bar: Some(false),
                                    parsed_remaining: None,
                                },
                            ));
                        }
                        Event::Eof => return Err(missing_end("c:lineChart")),
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), b"lineChart") => {
                return Err(ChartError::MissingElement("c:grouping".to_owned()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement("c:lineChart".to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_line_child(
    name: &[u8],
    raw: Vec<u8>,
    namespaces: &NamespaceBindings,
    grouping: &mut Option<(Grouping, ScalarMarkup)>,
    marker: &mut Option<(bool, ScalarMarkup)>,
    smooth: &mut Option<(bool, ScalarMarkup)>,
    series: &mut Vec<Series>,
    data_labels: &mut Option<CT_DLbls>,
    axis_ids: &mut Vec<(AxisId, AxisIdMarkup, Vec<u8>)>,
    raw_children: &mut OrderedRawChildren,
    boundary: &mut usize,
) -> Result<()> {
    match name {
        b"grouping" => {
            let (value, markup) = required_scalar(&raw, "grouping")?;
            let value = Grouping::parse(&value)
                .ok_or_else(|| invalid_attribute("grouping", "val", value))?;
            set_once(grouping, (value, markup), "c:grouping")?;
            *boundary = (*boundary).max(1);
        }
        b"ser" => {
            series.push(Series::from_xml_with_namespaces(&raw, namespaces)?);
            *boundary = (*boundary).max(series.len() + 1);
        }
        b"dLbls" => {
            set_once(
                data_labels,
                CT_DLbls::from_xml_with_namespaces(&raw, namespaces)?,
                "c:dLbls",
            )?;
            *boundary = (*boundary).max(series.len() + 2);
        }
        b"marker" => {
            set_once(marker, parse_bool_value(&raw, "marker")?, "c:marker")?;
            *boundary = (*boundary).max(series.len() + 3);
        }
        b"smooth" => {
            set_once(smooth, parse_bool_value(&raw, "smooth")?, "c:smooth")?;
            *boundary = (*boundary).max(series.len() + 4);
        }
        b"axId" => {
            let (id, markup) = parse_axis_id_scalar(&raw, "axId")?;
            axis_ids.push((id, markup, raw));
            *boundary = (*boundary).max(series.len() + 4 + axis_ids.len().min(2));
        }
        _ => raw_children.push(*boundary, raw),
    }
    Ok(())
}

fn required_scalar(xml: &[u8], local: &str) -> Result<(String, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    Ok((value, markup))
}

fn write_plot<W: Write>(writer: &mut Writer<W>, plot: &Plot, markup: &PlotMarkup) -> Result<()> {
    plot.validate()?;
    if let Some(parsed_bar) = markup.parsed_bar
        && parsed_bar != matches!(plot, Plot::Bar { .. })
    {
        return Err(ChartError::InvalidValue {
            element: "c:plotArea".to_owned(),
            value: "a parsed plot family cannot be replaced while preserved payload remains"
                .to_owned(),
        });
    }
    let current_remaining = match plot {
        Plot::Pie { .. } => Some("pieChart"),
        Plot::Doughnut { .. } => Some("doughnutChart"),
        Plot::Area { .. } => Some("areaChart"),
        Plot::Scatter { .. } => Some("scatterChart"),
        Plot::Radar { .. } => Some("radarChart"),
        Plot::Bar { .. } | Plot::Line { .. } => None,
    };
    if let Some(parsed) = markup.parsed_remaining
        && current_remaining != Some(parsed)
    {
        return Err(ChartError::InvalidValue {
            element: "c:plotArea".to_owned(),
            value: "a parsed plot family cannot be replaced while preserved payload remains"
                .to_owned(),
        });
    }
    match plot {
        Plot::Bar {
            direction,
            grouping,
            gap_width,
            overlap,
            series,
            data_labels,
            axis_ids,
        } => {
            let mut start = BytesStart::new("c:barChart");
            push_attributes(&mut start, &markup.raw_attributes);
            writer
                .write_event(Event::Start(start))
                .map_err(OxmlError::from)?;
            emit_raw(writer, markup.raw_children.at(0))?;
            write_scalar(
                writer,
                "c:barDir",
                direction.as_str(),
                markup.direction.as_ref(),
            )?;
            emit_raw(writer, markup.raw_children.at(1))?;
            write_scalar(
                writer,
                "c:grouping",
                grouping.as_str(),
                markup.grouping.as_ref(),
            )?;
            let original_to_current =
                series_original_to_current(&markup.original_series_keys, series);
            emit_repeated_raw(
                writer,
                &markup.raw_children,
                2,
                &original_to_current,
                series.len(),
                0,
            )?;
            for (index, item) in series.iter().enumerate() {
                writer
                    .get_mut()
                    .write_all(&item.to_xml()?)
                    .map_err(OxmlError::from)?;
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    2,
                    &original_to_current,
                    series.len(),
                    index + 1,
                )?;
            }
            if let Some(labels) = data_labels {
                writer
                    .get_mut()
                    .write_all(&labels.to_xml()?)
                    .map_err(OxmlError::from)?;
            }
            let trailing = markup.original_series_keys.len();
            emit_raw(writer, markup.raw_children.at(trailing + 3))?;
            if *gap_width != 150 || markup.gap_width.is_some() {
                write_scalar(
                    writer,
                    "c:gapWidth",
                    &gap_width.to_string(),
                    markup.gap_width.as_ref(),
                )?;
            }
            emit_raw(writer, markup.raw_children.at(trailing + 4))?;
            if *overlap != 0 || markup.overlap.is_some() {
                write_scalar(
                    writer,
                    "c:overlap",
                    &overlap.to_string(),
                    markup.overlap.as_ref(),
                )?;
            }
            let axis_original_to_current =
                axis_original_to_current(&markup.original_axis_ids, axis_ids);
            let axis_current_to_original =
                invert_original_to_current(&axis_original_to_current, axis_ids.len());
            emit_repeated_raw(
                writer,
                &markup.raw_children,
                trailing + 5,
                &axis_original_to_current,
                axis_ids.len(),
                0,
            )?;
            for (index, id) in axis_ids.iter().enumerate() {
                let default_markup = default_axis_id_markup(*id);
                let original_markup = axis_current_to_original[index]
                    .and_then(|original| markup.axis_ids.get(original));
                write_axis_id(
                    writer,
                    "c:axId",
                    *id,
                    original_markup.unwrap_or(&default_markup),
                )?;
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    trailing + 5,
                    &axis_original_to_current,
                    axis_ids.len(),
                    index + 1,
                )?;
            }
            writer
                .write_event(Event::End(BytesEnd::new("c:barChart")))
                .map_err(OxmlError::from)?;
        }
        Plot::Line {
            grouping,
            marker,
            smooth,
            series,
            data_labels,
            axis_ids,
        } => {
            let mut start = BytesStart::new("c:lineChart");
            push_attributes(&mut start, &markup.raw_attributes);
            writer
                .write_event(Event::Start(start))
                .map_err(OxmlError::from)?;
            emit_raw(writer, markup.raw_children.at(0))?;
            write_scalar(
                writer,
                "c:grouping",
                grouping.as_str(),
                markup.grouping.as_ref(),
            )?;
            let original_to_current =
                series_original_to_current(&markup.original_series_keys, series);
            emit_repeated_raw(
                writer,
                &markup.raw_children,
                1,
                &original_to_current,
                series.len(),
                0,
            )?;
            for (index, item) in series.iter().enumerate() {
                writer
                    .get_mut()
                    .write_all(&item.to_xml()?)
                    .map_err(OxmlError::from)?;
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    1,
                    &original_to_current,
                    series.len(),
                    index + 1,
                )?;
            }
            if let Some(labels) = data_labels {
                writer
                    .get_mut()
                    .write_all(&labels.to_xml()?)
                    .map_err(OxmlError::from)?;
            }
            let trailing = markup.original_series_keys.len();
            emit_raw(writer, markup.raw_children.at(trailing + 2))?;
            if *marker || markup.marker.is_some() {
                write_scalar(
                    writer,
                    "c:marker",
                    bool_lexical(*marker),
                    markup.marker.as_ref(),
                )?;
            }
            emit_raw(writer, markup.raw_children.at(trailing + 3))?;
            if *smooth || markup.smooth.is_some() {
                write_scalar(
                    writer,
                    "c:smooth",
                    bool_lexical(*smooth),
                    markup.smooth.as_ref(),
                )?;
            }
            let axis_original_to_current =
                axis_original_to_current(&markup.original_axis_ids, axis_ids);
            let axis_current_to_original =
                invert_original_to_current(&axis_original_to_current, axis_ids.len());
            emit_repeated_raw(
                writer,
                &markup.raw_children,
                trailing + 4,
                &axis_original_to_current,
                axis_ids.len(),
                0,
            )?;
            for (index, id) in axis_ids.iter().enumerate() {
                let default_markup = default_axis_id_markup(*id);
                let original_markup = axis_current_to_original[index]
                    .and_then(|original| markup.axis_ids.get(original));
                write_axis_id(
                    writer,
                    "c:axId",
                    *id,
                    original_markup.unwrap_or(&default_markup),
                )?;
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    trailing + 4,
                    &axis_original_to_current,
                    axis_ids.len(),
                    index + 1,
                )?;
            }
            writer
                .write_event(Event::End(BytesEnd::new("c:lineChart")))
                .map_err(OxmlError::from)?;
        }
        remaining => {
            let (
                root,
                property,
                series,
                data_labels,
                axis_ids,
                first_slice_angle,
                hole_size,
                scatter,
            ) = match remaining {
                Plot::Pie {
                    first_slice_angle,
                    series,
                    data_labels,
                } => (
                    "pieChart",
                    None,
                    series,
                    data_labels,
                    None,
                    Some(*first_slice_angle),
                    None,
                    false,
                ),
                Plot::Doughnut {
                    first_slice_angle,
                    hole_size,
                    series,
                    data_labels,
                } => (
                    "doughnutChart",
                    None,
                    series,
                    data_labels,
                    None,
                    Some(*first_slice_angle),
                    Some(*hole_size),
                    false,
                ),
                Plot::Area {
                    grouping,
                    series,
                    data_labels,
                    axis_ids,
                } => (
                    "areaChart",
                    Some(("c:grouping", grouping.as_str(), markup.grouping.as_ref())),
                    series,
                    data_labels,
                    Some(axis_ids),
                    None,
                    None,
                    false,
                ),
                Plot::Scatter {
                    style,
                    series,
                    data_labels,
                    axis_ids,
                } => (
                    "scatterChart",
                    Some(("c:scatterStyle", style.as_str(), markup.style.as_ref())),
                    series,
                    data_labels,
                    Some(axis_ids),
                    None,
                    None,
                    true,
                ),
                Plot::Radar {
                    style,
                    series,
                    data_labels,
                    axis_ids,
                } => (
                    "radarChart",
                    Some(("c:radarStyle", style.as_str(), markup.style.as_ref())),
                    series,
                    data_labels,
                    Some(axis_ids),
                    None,
                    None,
                    false,
                ),
                Plot::Bar { .. } | Plot::Line { .. } => unreachable!("handled above"),
            };
            let tag = format!("c:{root}");
            let mut start = BytesStart::new(&tag);
            push_attributes(&mut start, &markup.raw_attributes);
            writer
                .write_event(Event::Start(start))
                .map_err(OxmlError::from)?;
            let base = usize::from(property.is_some());
            if let Some((name, value, scalar_markup)) = property {
                emit_raw(writer, markup.raw_children.at(0))?;
                write_scalar(writer, name, value, scalar_markup)?;
            }
            let original_to_current =
                series_original_to_current(&markup.original_series_keys, series);
            emit_repeated_raw(
                writer,
                &markup.raw_children,
                base,
                &original_to_current,
                series.len(),
                0,
            )?;
            for (index, item) in series.iter().enumerate() {
                writer
                    .get_mut()
                    .write_all(&item.to_xml_for_plot(scatter)?)
                    .map_err(OxmlError::from)?;
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    base,
                    &original_to_current,
                    series.len(),
                    index + 1,
                )?;
            }
            if let Some(labels) = data_labels {
                writer
                    .get_mut()
                    .write_all(&labels.to_xml()?)
                    .map_err(OxmlError::from)?;
            }
            let trailing = base + markup.original_series_keys.len();
            if let Some(axis_ids) = axis_ids {
                let axis_original_to_current =
                    axis_original_to_current(&markup.original_axis_ids, axis_ids);
                let axis_current_to_original =
                    invert_original_to_current(&axis_original_to_current, axis_ids.len());
                emit_repeated_raw(
                    writer,
                    &markup.raw_children,
                    trailing + 1,
                    &axis_original_to_current,
                    axis_ids.len(),
                    0,
                )?;
                for (index, id) in axis_ids.iter().enumerate() {
                    let default_markup = default_axis_id_markup(*id);
                    let original_markup = axis_current_to_original[index]
                        .and_then(|original| markup.axis_ids.get(original));
                    write_axis_id(
                        writer,
                        "c:axId",
                        *id,
                        original_markup.unwrap_or(&default_markup),
                    )?;
                    emit_repeated_raw(
                        writer,
                        &markup.raw_children,
                        trailing + 1,
                        &axis_original_to_current,
                        axis_ids.len(),
                        index + 1,
                    )?;
                }
            } else {
                emit_raw(writer, markup.raw_children.at(trailing + 1))?;
                if let Some(angle) = first_slice_angle {
                    if angle != 0 || markup.first_slice_angle.is_some() {
                        write_scalar(
                            writer,
                            "c:firstSliceAng",
                            &angle.to_string(),
                            markup.first_slice_angle.as_ref(),
                        )?;
                    }
                    emit_raw(writer, markup.raw_children.at(trailing + 2))?;
                }
                if let Some(size) = hole_size {
                    if size != 50 || markup.hole_size.is_some() {
                        write_scalar(
                            writer,
                            "c:holeSize",
                            &size.to_string(),
                            markup.hole_size.as_ref(),
                        )?;
                    }
                    emit_raw(writer, markup.raw_children.at(trailing + 3))?;
                }
            }
            writer
                .write_event(Event::End(BytesEnd::new(&tag)))
                .map_err(OxmlError::from)?;
        }
    }
    Ok(())
}

fn series_original_to_current(original: &[(u32, u32)], current: &[Series]) -> Vec<Option<usize>> {
    let mut used = vec![false; current.len()];
    let mut matches = vec![None; original.len()];
    for original_index in 0..original.len().min(current.len()) {
        if original[original_index]
            == (current[original_index].index, current[original_index].order)
        {
            matches[original_index] = Some(original_index);
            used[original_index] = true;
        }
    }
    for (original_index, key) in original.iter().enumerate() {
        if matches[original_index].is_some() {
            continue;
        }
        if let Some(current_index) = current
            .iter()
            .enumerate()
            .position(|(index, item)| !used[index] && (item.index, item.order) == *key)
        {
            matches[original_index] = Some(current_index);
            used[current_index] = true;
        }
    }
    match_unidentified_by_position(&mut matches, &mut used);
    matches
}

fn axis_original_to_current(original: &[AxisId], current: &[AxisId]) -> Vec<Option<usize>> {
    let mut used = vec![false; current.len()];
    let mut matches = vec![None; original.len()];
    for (original_index, id) in original.iter().enumerate() {
        if let Some(current_index) = current
            .iter()
            .enumerate()
            .position(|(index, current_id)| !used[index] && current_id == id)
        {
            matches[original_index] = Some(current_index);
            used[current_index] = true;
        }
    }
    match_unidentified_by_position(&mut matches, &mut used);
    matches
}

fn match_unidentified_by_position(matches: &mut [Option<usize>], used: &mut [bool]) {
    for original_index in 0..matches.len() {
        if matches[original_index].is_none() && original_index < used.len() && !used[original_index]
        {
            matches[original_index] = Some(original_index);
            used[original_index] = true;
        }
    }
    for matched in matches.iter_mut().filter(|matched| matched.is_none()) {
        if let Some(current_index) = used.iter().position(|used| !used) {
            *matched = Some(current_index);
            used[current_index] = true;
        }
    }
}

fn invert_original_to_current(
    original_to_current: &[Option<usize>],
    current_len: usize,
) -> Vec<Option<usize>> {
    let mut current_to_original = vec![None; current_len];
    for (original, current) in original_to_current.iter().enumerate() {
        if let Some(current) = current {
            current_to_original[*current] = Some(original);
        }
    }
    current_to_original
}

fn emit_repeated_raw<W: Write>(
    writer: &mut Writer<W>,
    raw_children: &OrderedRawChildren,
    offset: usize,
    original_to_current: &[Option<usize>],
    current_len: usize,
    current_boundary: usize,
) -> Result<()> {
    if current_boundary == 0 {
        emit_raw(writer, raw_children.at(offset))?;
    }
    for original_boundary in 1..=original_to_current.len() {
        let effective = original_to_current
            .iter()
            .skip(original_boundary)
            .flatten()
            .copied()
            .next()
            .unwrap_or(current_len);
        if effective == current_boundary {
            emit_raw(writer, raw_children.at(offset + original_boundary))?;
        }
    }
    Ok(())
}

fn parse_plot_axis(xml: &[u8], inherited: &NamespaceBindings) -> Result<Option<Axis>> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) | Event::Empty(element) => {
                if !element_is_in_namespace(&element, C_NS, inherited)? {
                    return Ok(None);
                }
                let name = element.name();
                if AxisKind::parse(local_name(name.as_ref())).is_none() {
                    return Ok(None);
                }
                return Axis::from_xml_with_namespaces(xml, inherited).map(Some);
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
        buffer.clear();
    }
}

fn validate_axis_pairs(axes: &[Axis]) -> Result<()> {
    for (index, axis) in axes.iter().enumerate() {
        if axes[..index].iter().any(|other| other.id == axis.id) {
            return Err(ChartError::DuplicateElement(format!(
                "c:axId {}",
                axis.id.value()
            )));
        }
    }
    for axis in axes {
        if axis.id == axis.cross_axis {
            return Err(ChartError::InvalidValue {
                element: "c:crossAx".to_owned(),
                value: format!("axis {} crosses itself", axis.id.value()),
            });
        }
        let crossed = axes
            .iter()
            .find(|candidate| candidate.id == axis.cross_axis)
            .ok_or_else(|| ChartError::InvalidValue {
                element: "c:crossAx".to_owned(),
                value: format!(
                    "axis {} references missing axis {}",
                    axis.id.value(),
                    axis.cross_axis.value()
                ),
            })?;
        if crossed.cross_axis != axis.id {
            return Err(ChartError::InvalidValue {
                element: "c:crossAx".to_owned(),
                value: format!(
                    "axis {} references {}, which references {}",
                    axis.id.value(),
                    crossed.id.value(),
                    crossed.cross_axis.value()
                ),
            });
        }
    }
    Ok(())
}

fn parse_plot_series(
    xml: &[u8],
    inherited: &NamespaceBindings,
    series: &mut Vec<Series>,
) -> Result<()> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) => {
                if !element_is_in_namespace(&element, C_NS, inherited)? {
                    return Ok(());
                }
                let local = local_name(element.name().as_ref()).to_vec();
                if !is_supported_series_plot(&local) {
                    return Ok(());
                }
                let namespaces = chart_bindings(inherited, &element)?;
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            let raw = capture_element(&mut reader, &child)?;
                            if name.as_deref() == Some(b"ser") {
                                series.push(Series::from_xml_with_namespaces(&raw, &namespaces)?);
                            }
                        }
                        Event::Empty(child) => {
                            let name = chart_child_local(&child, &namespaces)?;
                            if name.as_deref() == Some(b"ser") {
                                return Err(ChartError::MissingElement("c:ser/c:idx".to_owned()));
                            }
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), &local) => {
                            return Ok(());
                        }
                        Event::Eof => {
                            return Err(missing_end(&format!(
                                "c:{}",
                                String::from_utf8_lossy(&local)
                            )));
                        }
                        _ => {}
                    }
                    inner.clear();
                }
            }
            Event::Empty(_) | Event::Eof => return Ok(()),
            _ => {}
        }
        buffer.clear();
    }
}

fn is_supported_series_plot(local: &[u8]) -> bool {
    matches!(
        local,
        b"areaChart"
            | b"area3DChart"
            | b"barChart"
            | b"bar3DChart"
            | b"doughnutChart"
            | b"lineChart"
            | b"line3DChart"
            | b"ofPieChart"
            | b"pieChart"
            | b"pie3DChart"
            | b"radarChart"
            | b"stockChart"
            | b"surfaceChart"
            | b"surface3DChart"
    )
}

impl Default for CT_Legend {
    fn default() -> Self {
        Self {
            root_name: "c:legend".into(),
            settings: LegendSettings {
                visible: true,
                ..LegendSettings::default()
            },
            raw_attributes: Vec::new(),
            raw_children: OrderedRawChildren::default(),
        }
    }
}

impl CT_Legend {
    fn from_xml_with_namespaces(xml: &[u8], namespaces: &NamespaceBindings) -> Result<Self> {
        let mut wrapper = BytesStart::new("scope");
        for (prefix, uri) in namespaces {
            let name = if prefix.is_empty() {
                "xmlns".to_owned()
            } else {
                format!("xmlns:{}", String::from_utf8_lossy(prefix))
            };
            wrapper.push_attribute((name.as_str(), uri.as_str()));
        }
        let mut writer = Writer::new(Vec::new());
        writer
            .write_event(Event::Start(wrapper))
            .map_err(OxmlError::from)?;
        writer.get_mut().extend_from_slice(xml);
        writer
            .write_event(Event::End(BytesEnd::new("scope")))
            .map_err(OxmlError::from)?;
        let wrapped = writer.into_inner();
        let nodes = chart_source_nodes(&wrapped)?;
        let legend = chart_child_node(&nodes, 0, b"legend")?;
        let settings = legend_settings_at(&wrapped, &nodes, legend)?;
        let (raw_attributes, raw_children) = parse_raw_shell(xml, b"legend", "c:legend")?;
        let mut reader = Reader::from_reader(xml);
        let root_name = loop {
            match reader.read_event().map_err(OxmlError::from)? {
                Event::Start(e) | Event::Empty(e) => break element_name(&e),
                Event::Eof => return Err(missing_end("legend")),
                _ => {}
            }
        };
        // Preserve a producer root alias only when a foreign c binding must
        // remain in scope for opaque descendants. Otherwise retain fixed c output.
        let root_name = if raw_attributes.iter().any(|(name, uri)| {
            name == "xmlns:c" && !oxml_core::xml::is_same_ooxml_namespace_str(uri, C_NS)
        }) {
            root_name
        } else {
            "c:legend".to_owned()
        };
        Ok(Self {
            root_name,
            settings,
            raw_attributes,
            raw_children,
        })
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        write_raw_shell(
            writer,
            &self.root_name,
            &self.raw_attributes,
            &self.raw_children,
        )
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

fn parse_raw_shell(
    xml: &[u8],
    local: &[u8],
    tag: &str,
) -> Result<(XmlAttributes, OrderedRawChildren)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), local) => {
                if local != b"legend" {
                    reject_conflicting_prefix(&element, b"c", C_NS)?;
                }
                let raw_attributes = capture_attributes(&element)?;
                let mut raw_children = OrderedRawChildren::default();
                let mut child_buffer = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut child_buffer)
                        .map_err(OxmlError::from)?
                    {
                        Event::Start(child) => {
                            raw_children.push(0, capture_element(&mut reader, &child)?)
                        }
                        Event::Empty(child) => raw_children.push(0, capture_empty_element(&child)?),
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => {
                            raw_children.push(0, capture_event(event)?);
                        }
                        Event::End(end) if matches_local_name(end.name().as_ref(), local) => break,
                        Event::Eof => return Err(missing_end(tag)),
                        _ => {}
                    }
                    child_buffer.clear();
                }
                return Ok((raw_attributes, raw_children));
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), local) => {
                if local != b"legend" {
                    reject_conflicting_prefix(&element, b"c", C_NS)?;
                }
                return Ok((capture_attributes(&element)?, OrderedRawChildren::default()));
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement(tag.to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

fn write_raw_shell<W: Write>(
    writer: &mut Writer<W>,
    tag: &str,
    raw_attributes: &XmlAttributes,
    raw_children: &OrderedRawChildren,
) -> Result<()> {
    let mut start = BytesStart::new(tag);
    push_attributes(&mut start, raw_attributes);
    if raw_children.is_empty() {
        writer
            .write_event(Event::Empty(start))
            .map_err(OxmlError::from)?;
        return Ok(());
    }
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    emit_raw(writer, raw_children.at(0))?;
    writer
        .write_event(Event::End(BytesEnd::new(tag)))
        .map_err(OxmlError::from)?;
    Ok(())
}

/// The implemented behavior-bearing core of one `c:chart`.
#[derive(Clone, Debug, PartialEq)]
pub struct CT_Chart {
    pub title: Option<CT_Title>,
    pub auto_title_deleted: bool,
    pub plot_area: CT_PlotArea,
    pub legend: Option<CT_Legend>,
    pub plot_vis_only: bool,
    pub disp_blanks_as: DispBlanksAs,
    auto_title_deleted_markup: Option<ScalarMarkup>,
    plot_vis_only_markup: Option<ScalarMarkup>,
    disp_blanks_as_markup: Option<ScalarMarkup>,
    raw_attributes: Vec<(String, String)>,
    raw_children: OrderedRawChildren,
}

impl CT_Chart {
    fn from_xml_with_namespaces(xml: &[u8], inherited: &NamespaceBindings) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) if matches_local_name(element.name().as_ref(), b"chart") => {
                    reject_conflicting_prefix(&element, b"c", C_NS)?;
                    return Self::from_element(&mut reader, &element, inherited);
                }
                Event::Empty(element) if matches_local_name(element.name().as_ref(), b"chart") => {
                    return Err(ChartError::MissingElement("c:plotArea".to_owned()));
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:chart".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(
        reader: &mut Reader<&[u8]>,
        start: &BytesStart<'_>,
        inherited: &NamespaceBindings,
    ) -> Result<Self> {
        let namespaces = bindings_with_local(inherited, start)?;
        let raw_attributes = capture_attributes(start)?;
        let mut state = ChartParseState::default();
        let mut buffer = Vec::new();

        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = if element_is_in_namespace(&element, C_NS, &namespaces)? {
                        local_name(element.name().as_ref()).to_vec()
                    } else {
                        Vec::new()
                    };
                    let raw = capture_element(reader, &element)?;
                    state.parse_child(&name, raw, &namespaces)?;
                }
                Event::Empty(element) => {
                    let name = if element_is_in_namespace(&element, C_NS, &namespaces)? {
                        local_name(element.name().as_ref()).to_vec()
                    } else {
                        Vec::new()
                    };
                    let raw = capture_empty_element(&element)?;
                    state.parse_child(&name, raw, &namespaces)?;
                }
                event @ (Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::PI(_)
                | Event::GeneralRef(_)) => {
                    state.capture_event(capture_event(event)?);
                }
                Event::End(element) if matches_local_name(element.name().as_ref(), b"chart") => {
                    break;
                }
                Event::Eof => return Err(missing_end("c:chart")),
                _ => {}
            }
            buffer.clear();
        }

        state.finish(raw_attributes)
    }

    fn write_xml<W: Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        let mut start = BytesStart::new("c:chart");
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        emit_raw(writer, self.raw_children.at(0))?;
        if let Some(title) = &self.title {
            title.write_xml(writer)?;
        }
        emit_raw(writer, self.raw_children.at(1))?;
        if self.auto_title_deleted_markup.is_some() || self.auto_title_deleted {
            write_scalar(
                writer,
                "c:autoTitleDeleted",
                if self.auto_title_deleted { "1" } else { "0" },
                self.auto_title_deleted_markup.as_ref(),
            )?;
        }
        for raw_boundary in 2..8 {
            emit_raw(writer, self.raw_children.at(raw_boundary))?;
        }
        self.plot_area.write_xml(writer)?;
        emit_raw(writer, self.raw_children.at(8))?;
        if let Some(legend) = &self.legend {
            legend.write_xml(writer)?;
        }
        emit_raw(writer, self.raw_children.at(9))?;
        if self.plot_vis_only_markup.is_some() || !self.plot_vis_only {
            write_scalar(
                writer,
                "c:plotVisOnly",
                if self.plot_vis_only { "1" } else { "0" },
                self.plot_vis_only_markup.as_ref(),
            )?;
        }
        emit_raw(writer, self.raw_children.at(10))?;
        if self.disp_blanks_as_markup.is_some() || self.disp_blanks_as != DispBlanksAs::Gap {
            write_scalar(
                writer,
                "c:dispBlanksAs",
                self.disp_blanks_as.as_str(),
                self.disp_blanks_as_markup.as_ref(),
            )?;
        }
        for raw_boundary in 11..=13 {
            emit_raw(writer, self.raw_children.at(raw_boundary))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("c:chart")))
            .map_err(OxmlError::from)?;
        Ok(())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

#[derive(Default)]
struct ChartParseState {
    title: Option<CT_Title>,
    auto_title_deleted: Option<(bool, ScalarMarkup)>,
    plot_area: Option<CT_PlotArea>,
    legend: Option<CT_Legend>,
    plot_vis_only: Option<(bool, ScalarMarkup)>,
    disp_blanks_as: Option<(DispBlanksAs, ScalarMarkup)>,
    raw_children: OrderedRawChildren,
    boundary: usize,
}

impl ChartParseState {
    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(
        &mut self,
        name: &[u8],
        raw: Vec<u8>,
        namespaces: &NamespaceBindings,
    ) -> Result<()> {
        match name {
            b"title" => {
                set_once(&mut self.title, CT_Title::from_xml(&raw)?, "c:title")?;
                self.boundary = self.boundary.max(1);
            }
            b"autoTitleDeleted" => {
                set_once(
                    &mut self.auto_title_deleted,
                    parse_bool_value(&raw, "autoTitleDeleted")?,
                    "c:autoTitleDeleted",
                )?;
                self.boundary = self.boundary.max(2);
            }
            b"plotArea" => {
                set_once(
                    &mut self.plot_area,
                    CT_PlotArea::from_xml_with_namespaces(&raw, namespaces)?,
                    "c:plotArea",
                )?;
                self.boundary = self.boundary.max(8);
            }
            b"legend" => {
                set_once(
                    &mut self.legend,
                    CT_Legend::from_xml_with_namespaces(&raw, namespaces)?,
                    "c:legend",
                )?;
                self.boundary = self.boundary.max(9);
            }
            b"plotVisOnly" => {
                set_once(
                    &mut self.plot_vis_only,
                    parse_bool_value(&raw, "plotVisOnly")?,
                    "c:plotVisOnly",
                )?;
                self.boundary = self.boundary.max(10);
            }
            b"dispBlanksAs" => {
                set_once(
                    &mut self.disp_blanks_as,
                    parse_enum_value(&raw, "dispBlanksAs")?,
                    "c:dispBlanksAs",
                )?;
                self.boundary = self.boundary.max(11);
            }
            _ => {
                self.raw_children
                    .push(chart_raw_slot(name).unwrap_or(self.boundary), raw);
                self.boundary = self.boundary.max(chart_raw_boundary_after(name));
            }
        }
        Ok(())
    }

    fn finish(self, raw_attributes: XmlAttributes) -> Result<CT_Chart> {
        let (auto_title_deleted, auto_title_deleted_markup) = self
            .auto_title_deleted
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((false, None));
        let (plot_vis_only, plot_vis_only_markup) = self
            .plot_vis_only
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((true, None));
        let (disp_blanks_as, disp_blanks_as_markup) = self
            .disp_blanks_as
            .map(|(value, markup)| (value, Some(markup)))
            .unwrap_or((DispBlanksAs::Gap, None));
        Ok(CT_Chart {
            title: self.title,
            auto_title_deleted,
            plot_area: self
                .plot_area
                .ok_or_else(|| ChartError::MissingElement("c:plotArea".to_owned()))?,
            legend: self.legend,
            plot_vis_only,
            disp_blanks_as,
            auto_title_deleted_markup,
            plot_vis_only_markup,
            disp_blanks_as_markup,
            raw_attributes,
            raw_children: raw_children_in_schema_order(&self.raw_children, 13),
        })
    }
}

fn chart_raw_slot(name: &[u8]) -> Option<usize> {
    match name {
        b"pivotFmts" => Some(2),
        b"view3D" => Some(3),
        b"floor" => Some(4),
        b"sideWall" => Some(5),
        b"backWall" => Some(6),
        // Both unmodelled tail children share a slot so producer sibling order
        // remains byte-stable until a later story types either element.
        b"showDLblsOverMax" | b"extLst" => Some(11),
        _ => None,
    }
}

fn chart_raw_boundary_after(name: &[u8]) -> usize {
    match name {
        b"title" => 1,
        b"autoTitleDeleted" => 2,
        b"pivotFmts" => 3,
        b"view3D" => 4,
        b"floor" => 5,
        b"sideWall" => 6,
        b"backWall" => 7,
        b"plotArea" => 8,
        b"legend" => 9,
        b"plotVisOnly" => 10,
        b"dispBlanksAs" => 11,
        b"showDLblsOverMax" | b"extLst" => 11,
        _ => 0,
    }
}

/// One complete `c:chartSpace` part with the F-118 core typed.
#[derive(Clone, Debug, PartialEq)]
pub struct CT_ChartSpace {
    pub chart: CT_Chart,
    pub sp_pr: Option<CT_ShapeProperties>,
    pub tx_pr: Option<CT_TextBody>,
    raw_attributes: Vec<(String, String)>,
    namespace_declarations: Vec<(String, String)>,
    raw_children: OrderedRawChildren,
}

impl CT_ChartSpace {
    /// Parses one complete ChartML chart-space part.
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element)
                    if matches_local_name(element.name().as_ref(), b"chartSpace") =>
                {
                    validate_chart_space_namespace(&element)?;
                    return Self::from_element(&mut reader, &element);
                }
                Event::Empty(element)
                    if matches_local_name(element.name().as_ref(), b"chartSpace") =>
                {
                    validate_chart_space_namespace(&element)?;
                    return Err(ChartError::MissingElement("c:chart".to_owned()));
                }
                Event::Start(element) | Event::Empty(element) => {
                    return Err(ChartError::UnexpectedElement(element_name(&element)));
                }
                Event::Eof => return Err(ChartError::MissingElement("c:chartSpace".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn from_element(reader: &mut Reader<&[u8]>, start: &BytesStart<'_>) -> Result<Self> {
        let namespaces = namespace_bindings(start)?;
        let (raw_attributes, namespace_declarations) = capture_root_attributes(start)?;
        let mut state = ChartSpaceParseState::default();
        let mut buffer = Vec::new();

        loop {
            match reader
                .read_event_into(&mut buffer)
                .map_err(OxmlError::from)?
            {
                Event::Start(element) => {
                    let name = if element_is_in_namespace(&element, C_NS, &namespaces)? {
                        local_name(element.name().as_ref()).to_vec()
                    } else {
                        Vec::new()
                    };
                    let raw = capture_element(reader, &element)?;
                    state.parse_child(&name, raw, &namespaces)?;
                }
                Event::Empty(element) => {
                    let name = if element_is_in_namespace(&element, C_NS, &namespaces)? {
                        local_name(element.name().as_ref()).to_vec()
                    } else {
                        Vec::new()
                    };
                    let raw = capture_empty_element(&element)?;
                    state.parse_child(&name, raw, &namespaces)?;
                }
                event @ (Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::PI(_)
                | Event::GeneralRef(_)) => {
                    state.capture_event(capture_event(event)?);
                }
                Event::End(element)
                    if matches_local_name(element.name().as_ref(), b"chartSpace") =>
                {
                    break;
                }
                Event::Eof => return Err(missing_end("c:chartSpace")),
                _ => {}
            }
            buffer.clear();
        }

        state.finish(raw_attributes, namespace_declarations)
    }

    /// Writes one chart-space part using fixed OOXML prefixes and schema order.
    pub fn to_xml(&self) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        let mut start = BytesStart::new("c:chartSpace");
        start.push_attribute(("xmlns:c", C_NS));
        start.push_attribute(("xmlns:a", A_NS));
        start.push_attribute(("xmlns:r", R_NS));
        push_attributes(&mut start, &self.namespace_declarations);
        push_attributes(&mut start, &self.raw_attributes);
        writer
            .write_event(Event::Start(start))
            .map_err(OxmlError::from)?;
        for raw_boundary in 0..8 {
            emit_raw(&mut writer, self.raw_children.at(raw_boundary))?;
        }
        self.chart.write_xml(&mut writer)?;
        emit_raw(&mut writer, self.raw_children.at(8))?;
        if let Some(properties) = &self.sp_pr {
            properties.write_xml_as(&mut writer, "c:spPr")?;
        }
        emit_raw(&mut writer, self.raw_children.at(9))?;
        if let Some(text) = &self.tx_pr {
            text.write_xml_as(&mut writer, "c:txPr")?;
        }
        for raw_boundary in 10..=14 {
            emit_raw(&mut writer, self.raw_children.at(raw_boundary))?;
        }
        writer
            .write_event(Event::End(BytesEnd::new("c:chartSpace")))
            .map_err(OxmlError::from)?;
        Ok(writer.into_inner())
    }

    pub fn raw_children(&self) -> &OrderedRawChildren {
        &self.raw_children
    }
}

#[derive(Default)]
struct ChartSpaceParseState {
    chart: Option<CT_Chart>,
    sp_pr: Option<CT_ShapeProperties>,
    tx_pr: Option<CT_TextBody>,
    raw_children: OrderedRawChildren,
    boundary: usize,
}

impl ChartSpaceParseState {
    fn capture_event(&mut self, raw: Vec<u8>) {
        self.raw_children.push(self.boundary, raw);
    }

    fn parse_child(
        &mut self,
        name: &[u8],
        raw: Vec<u8>,
        namespaces: &NamespaceBindings,
    ) -> Result<()> {
        match name {
            b"chart" => {
                set_once(
                    &mut self.chart,
                    CT_Chart::from_xml_with_namespaces(&raw, namespaces)?,
                    "c:chart",
                )?;
                self.boundary = self.boundary.max(8);
            }
            b"spPr" => {
                parse_chart_shape_properties(&raw, namespaces, &mut self.sp_pr)?;
                self.boundary = self.boundary.max(9);
            }
            b"txPr" => {
                reject_conflicting_prefix_in_xml(&raw, b"a", A_NS)?;
                let inherited = namespaces
                    .iter()
                    .map(|(prefix, uri)| {
                        Ok((
                            std::str::from_utf8(prefix)
                                .map_err(OxmlError::from)?
                                .to_owned(),
                            uri.clone(),
                        ))
                    })
                    .collect::<Result<Vec<_>>>()?;
                let text = CT_TextBody::from_xml_as_with_namespaces(&raw, b"txPr", &inherited)?;
                let mut writer = Writer::new(Vec::new());
                text.write_xml_as(&mut writer, "c:txPr")?;
                reject_rewritten_foreign_elements(&raw, &writer.into_inner(), namespaces, b"txPr")?;
                set_once(&mut self.tx_pr, text, "c:txPr")?;
                self.boundary = self.boundary.max(10);
            }
            _ => {
                self.raw_children
                    .push(chart_space_raw_slot(name).unwrap_or(self.boundary), raw);
                self.boundary = self.boundary.max(chart_space_raw_boundary_after(name));
            }
        }
        Ok(())
    }

    fn finish(
        self,
        raw_attributes: XmlAttributes,
        namespace_declarations: XmlAttributes,
    ) -> Result<CT_ChartSpace> {
        Ok(CT_ChartSpace {
            chart: self
                .chart
                .ok_or_else(|| ChartError::MissingElement("c:chart".to_owned()))?,
            sp_pr: self.sp_pr,
            tx_pr: self.tx_pr,
            raw_attributes,
            namespace_declarations,
            raw_children: raw_children_in_schema_order(&self.raw_children, 14),
        })
    }
}

fn raw_children_in_schema_order(
    raw_children: &OrderedRawChildren,
    final_boundary: usize,
) -> OrderedRawChildren {
    let mut ordered = OrderedRawChildren::default();
    for boundary in 0..=final_boundary {
        for raw in raw_children.at(boundary) {
            ordered.push(boundary, raw.to_vec());
        }
    }
    ordered
}

fn chart_space_raw_slot(name: &[u8]) -> Option<usize> {
    match name {
        b"date1904" => Some(0),
        b"lang" => Some(1),
        b"roundedCorners" => Some(2),
        b"style" => Some(3),
        b"clrMapOvr" => Some(4),
        b"pivotSource" => Some(5),
        b"protection" => Some(6),
        b"externalData" => Some(10),
        b"printSettings" => Some(11),
        b"userShapes" => Some(12),
        b"extLst" => Some(13),
        _ => None,
    }
}

fn chart_space_raw_boundary_after(name: &[u8]) -> usize {
    match name {
        b"date1904" => 1,
        b"lang" => 2,
        b"roundedCorners" => 3,
        b"style" => 4,
        b"clrMapOvr" => 5,
        b"pivotSource" => 6,
        b"protection" => 7,
        b"chart" => 8,
        b"spPr" => 9,
        b"txPr" => 10,
        b"externalData" => 11,
        b"printSettings" => 12,
        b"userShapes" => 13,
        b"extLst" => 14,
        _ => 0,
    }
}

fn parse_bool_value(xml: &[u8], local: &str) -> Result<(bool, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = match value.as_deref().unwrap_or("1") {
        "1" | "true" => true,
        "0" | "false" => false,
        invalid => return Err(invalid_attribute(local, "val", invalid.to_owned())),
    };
    Ok((value, markup))
}

fn parse_enum_value(xml: &[u8], local: &str) -> Result<(DispBlanksAs, ScalarMarkup)> {
    let (value, markup) = scalar_value(xml, local)?;
    let value = value.ok_or_else(|| invalid_attribute(local, "val", "<missing>".to_owned()))?;
    let parsed =
        DispBlanksAs::parse(&value).ok_or_else(|| invalid_attribute(local, "val", value))?;
    Ok((parsed, markup))
}

fn scalar_value(xml: &[u8], expected: &str) -> Result<(Option<String>, ScalarMarkup)> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Empty(element)
                if matches_local_name(element.name().as_ref(), expected.as_bytes()) =>
            {
                reject_conflicting_prefix(&element, b"c", C_NS)?;
                return Ok((
                    attribute_value(&element, b"val")?,
                    ScalarMarkup {
                        raw_attributes: capture_attributes_except(&element, b"val")?,
                        raw_content: Vec::new(),
                    },
                ));
            }
            Event::Start(element)
                if matches_local_name(element.name().as_ref(), expected.as_bytes()) =>
            {
                reject_conflicting_prefix(&element, b"c", C_NS)?;
                let value = attribute_value(&element, b"val")?;
                let raw_attributes = capture_attributes_except(&element, b"val")?;
                let mut raw_content = Vec::new();
                let mut inner = Vec::new();
                loop {
                    match reader
                        .read_event_into(&mut inner)
                        .map_err(OxmlError::from)?
                    {
                        Event::End(end)
                            if matches_local_name(end.name().as_ref(), expected.as_bytes()) =>
                        {
                            return Ok((
                                value,
                                ScalarMarkup {
                                    raw_attributes,
                                    raw_content,
                                },
                            ));
                        }
                        event @ (Event::Text(_)
                        | Event::CData(_)
                        | Event::Comment(_)
                        | Event::PI(_)
                        | Event::GeneralRef(_)) => raw_content.push(capture_event(event)?),
                        Event::Eof => return Err(missing_end(expected)),
                        _ => return Err(ChartError::UnexpectedElement(expected.to_owned())),
                    }
                    inner.clear();
                }
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => return Err(ChartError::MissingElement(expected.to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

fn set_once<T>(slot: &mut Option<T>, value: T, name: &str) -> Result<()> {
    if slot.is_some() {
        return Err(ChartError::DuplicateElement(name.to_owned()));
    }
    *slot = Some(value);
    Ok(())
}

fn mark_once(seen: &mut bool, name: &str) -> Result<()> {
    if *seen {
        return Err(ChartError::DuplicateElement(name.to_owned()));
    }
    *seen = true;
    Ok(())
}

fn validate_chart_space_namespace(element: &BytesStart<'_>) -> Result<()> {
    let name = element.name();
    let qualified = name.as_ref();
    let declaration = match qualified.iter().position(|byte| *byte == b':') {
        Some(position) => {
            let mut declaration = b"xmlns:".to_vec();
            declaration.extend_from_slice(&qualified[..position]);
            declaration
        }
        None => b"xmlns".to_vec(),
    };
    let namespace = attribute_value(element, &declaration)?
        .ok_or_else(|| invalid_attribute("chartSpace", "namespace", "<missing>".to_owned()))?;
    if !oxml_core::xml::is_same_ooxml_namespace_str(&namespace, C_NS) {
        return Err(invalid_attribute("chartSpace", "namespace", namespace));
    }
    reject_conflicting_prefix(element, b"c", C_NS)?;
    reject_conflicting_prefix(element, b"a", A_NS)?;
    reject_conflicting_prefix(element, b"r", R_NS)
}

fn reject_conflicting_prefix_in_xml(xml: &[u8], prefix: &[u8], namespace: &str) -> Result<()> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) | Event::Empty(element) => {
                return reject_conflicting_prefix(&element, prefix, namespace);
            }
            Event::Eof => return Err(ChartError::MissingElement("XML root".to_owned())),
            _ => {}
        }
        buffer.clear();
    }
}

fn reject_rewritten_foreign_elements(
    original: &[u8],
    written: &[u8],
    inherited: &NamespaceBindings,
    root_local: &[u8],
) -> Result<()> {
    let original = foreign_element_regions(original, inherited, root_local)?;
    let mut written_namespaces = inherited.clone();
    written_namespaces.retain(|(prefix, _)| prefix != b"a");
    written_namespaces.push((b"a".to_vec(), A_NS.to_owned()));
    let written = foreign_element_regions(written, &written_namespaces, root_local)?;
    if original != written {
        return Err(invalid_attribute(
            &String::from_utf8_lossy(root_local),
            "namespace",
            "foreign DrawingML content would be converted to typed content".to_owned(),
        ));
    }
    Ok(())
}

fn foreign_element_regions(
    xml: &[u8],
    inherited: &NamespaceBindings,
    root_local: &[u8],
) -> Result<Vec<Vec<u8>>> {
    let mut reader = Reader::from_reader(xml);
    let mut buffer = Vec::new();
    let root_namespaces = loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) if matches_local_name(element.name().as_ref(), root_local) => {
                break bindings_with_local(inherited, &element)?;
            }
            Event::Empty(element) if matches_local_name(element.name().as_ref(), root_local) => {
                return Ok(Vec::new());
            }
            Event::Start(element) | Event::Empty(element) => {
                return Err(ChartError::UnexpectedElement(element_name(&element)));
            }
            Event::Eof => {
                return Err(ChartError::MissingElement(
                    String::from_utf8_lossy(root_local).into_owned(),
                ));
            }
            _ => {}
        }
        buffer.clear();
    };

    let mut namespace_stack = vec![root_namespaces];
    let mut foreign = Vec::new();
    let mut child_buffer = Vec::new();
    loop {
        match reader
            .read_event_into(&mut child_buffer)
            .map_err(OxmlError::from)?
        {
            Event::Start(element) => {
                let namespaces = namespace_stack.last().expect("root namespace binding");
                if element_is_in_namespace(&element, A_NS, namespaces)? {
                    namespace_stack.push(bindings_with_local(namespaces, &element)?);
                } else {
                    foreign.push(capture_element(&mut reader, &element)?);
                }
            }
            Event::Empty(element) => {
                let namespaces = namespace_stack.last().expect("root namespace binding");
                if !element_is_in_namespace(&element, A_NS, namespaces)? {
                    foreign.push(capture_empty_element(&element)?);
                }
            }
            Event::End(element) if matches_local_name(element.name().as_ref(), root_local) => {
                return Ok(foreign);
            }
            Event::End(_) => {
                namespace_stack.pop();
            }
            Event::Eof => {
                return Err(missing_end(&String::from_utf8_lossy(root_local)));
            }
            _ => {}
        }
        child_buffer.clear();
    }
}

fn reject_conflicting_prefix(
    element: &BytesStart<'_>,
    prefix: &[u8],
    namespace: &str,
) -> Result<()> {
    let mut key = b"xmlns:".to_vec();
    key.extend_from_slice(prefix);
    if let Some(value) = attribute_value(element, &key)?
        && !oxml_core::xml::is_same_ooxml_namespace_str(&value, namespace)
    {
        return Err(invalid_attribute(
            &element_name(element),
            &String::from_utf8_lossy(&key),
            value,
        ));
    }
    Ok(())
}

fn namespace_bindings(element: &BytesStart<'_>) -> Result<NamespaceBindings> {
    let mut bindings = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let key = attribute.key.as_ref();
        let prefix = if key == b"xmlns" {
            Vec::new()
        } else if let Some(prefix) = key.strip_prefix(b"xmlns:") {
            prefix.to_vec()
        } else {
            continue;
        };
        let namespace = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
            .map_err(OxmlError::from)?
            .into_owned();
        bindings.push((prefix, namespace));
    }
    Ok(bindings)
}

fn bindings_with_local(
    inherited: &NamespaceBindings,
    element: &BytesStart<'_>,
) -> Result<NamespaceBindings> {
    let mut bindings = inherited.clone();
    for (prefix, namespace) in namespace_bindings(element)? {
        upsert_namespace_binding(&mut bindings, prefix, namespace);
    }
    Ok(bindings)
}

fn upsert_namespace_binding(bindings: &mut NamespaceBindings, prefix: Vec<u8>, namespace: String) {
    if let Some((_, current)) = bindings.iter_mut().find(|(current, _)| current == &prefix) {
        *current = namespace;
    } else {
        bindings.push((prefix, namespace));
    }
}

fn element_is_in_namespace(
    element: &BytesStart<'_>,
    expected: &str,
    inherited: &NamespaceBindings,
) -> Result<bool> {
    let name = element.name();
    let qualified = name.as_ref();
    let prefix = qualified
        .iter()
        .position(|byte| *byte == b':')
        .map(|position| &qualified[..position])
        .unwrap_or_default();
    let local = namespace_bindings(element)?;
    let namespace = local
        .iter()
        .rev()
        .chain(inherited.iter().rev())
        .find(|(candidate, _)| candidate.as_slice() == prefix)
        .map(|(_, namespace)| namespace.as_str());
    Ok(namespace.is_some_and(|uri| oxml_core::xml::is_same_ooxml_namespace_str(uri, expected)))
}

fn attribute_value(element: &BytesStart<'_>, name: &[u8]) -> Result<Option<String>> {
    for attribute in element.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        if attribute.key.as_ref() == name {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
                    .map_err(OxmlError::from)?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn capture_root_attributes(start: &BytesStart<'_>) -> Result<RootAttributes> {
    let mut attributes = Vec::new();
    let mut namespaces = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let name = std::str::from_utf8(attribute.key.as_ref())
            .map_err(OxmlError::from)?
            .to_owned();
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
            .map_err(OxmlError::from)?
            .into_owned();
        if name == "xmlns:c" || name == "xmlns:a" || name == "xmlns:r" {
            continue;
        }
        if name == "xmlns" || name.starts_with("xmlns:") {
            namespaces.push((name, value));
        } else {
            attributes.push((name, value));
        }
    }
    Ok((attributes, namespaces))
}

fn capture_attributes(start: &BytesStart<'_>) -> Result<XmlAttributes> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        attributes.push((
            std::str::from_utf8(attribute.key.as_ref())
                .map_err(OxmlError::from)?
                .to_owned(),
            attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(OxmlError::from)?
                .into_owned(),
        ));
    }
    Ok(attributes)
}

fn capture_attributes_except(start: &BytesStart<'_>, excluded: &[u8]) -> Result<XmlAttributes> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        if attribute.key.as_ref() == excluded {
            continue;
        }
        attributes.push((
            std::str::from_utf8(attribute.key.as_ref())
                .map_err(OxmlError::from)?
                .to_owned(),
            attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(OxmlError::from)?
                .into_owned(),
        ));
    }
    Ok(attributes)
}

fn capture_attributes_excluding(
    start: &BytesStart<'_>,
    excluded: &[&[u8]],
) -> Result<XmlAttributes> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        if excluded.contains(&attribute.key.as_ref()) {
            continue;
        }
        attributes.push((
            std::str::from_utf8(attribute.key.as_ref())
                .map_err(OxmlError::from)?
                .to_owned(),
            attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(OxmlError::from)?
                .into_owned(),
        ));
    }
    Ok(attributes)
}

fn push_attributes(start: &mut BytesStart<'_>, attributes: &[(String, String)]) {
    for (name, value) in attributes {
        start.push_attribute((name.as_str(), value.as_str()));
    }
}

fn write_scalar<W: Write>(
    writer: &mut Writer<W>,
    name: &str,
    value: &str,
    markup: Option<&ScalarMarkup>,
) -> Result<()> {
    let mut start = BytesStart::new(name);
    start.push_attribute(("val", value));
    if let Some(markup) = markup {
        push_attributes(&mut start, &markup.raw_attributes);
    }
    let has_content = markup.is_some_and(|markup| !markup.raw_content.is_empty());
    if !has_content {
        writer
            .write_event(Event::Empty(start))
            .map_err(OxmlError::from)?;
        return Ok(());
    }
    writer
        .write_event(Event::Start(start))
        .map_err(OxmlError::from)?;
    if let Some(markup) = markup {
        for raw in &markup.raw_content {
            writer.get_mut().write_all(raw).map_err(OxmlError::from)?;
        }
    }
    writer
        .write_event(Event::End(BytesEnd::new(name)))
        .map_err(OxmlError::from)?;
    Ok(())
}

fn capture_event(event: Event<'_>) -> Result<Vec<u8>> {
    let mut writer = Writer::new(Vec::new());
    writer
        .write_event(event.into_owned())
        .map_err(OxmlError::from)?;
    Ok(writer.into_inner())
}

fn emit_raw<'a, W: Write>(
    writer: &mut Writer<W>,
    children: impl Iterator<Item = &'a [u8]>,
) -> Result<()> {
    for child in children {
        writer.get_mut().write_all(child).map_err(OxmlError::from)?;
    }
    Ok(())
}

fn invalid_attribute(element: &str, attribute: &str, value: String) -> ChartError {
    ChartError::InvalidAttribute {
        element: element.to_owned(),
        attribute: attribute.to_owned(),
        value,
    }
}

fn element_name(element: &BytesStart<'_>) -> String {
    String::from_utf8_lossy(element.name().as_ref()).into_owned()
}

fn missing_end(element: &str) -> ChartError {
    ChartError::Xml(OxmlError::MissingElement(format!("closing {element}")))
}

#[cfg(test)]
mod tests {
    use std::collections::HashSet;
    use std::fs;
    use std::path::{Path, PathBuf};
    use std::process::Command;

    use oxml_core::raw_xml::{capture_element, capture_empty_element};
    use oxml_drawing::color::{ColorMap, ColorMapSlot, RgbColor, ThemeColorSlot};
    use oxml_drawing::theme::CT_OfficeStyleSheet;
    use oxml_layout::{
        Color, FontManager, LayoutResult, PageFrame, Paint, PathCommand, Point, PositionedElement,
        Rect,
    };
    use oxml_opc::OpcPackage;
    use quick_xml::Reader;
    use quick_xml::events::Event;

    use super::{
        A_NS, Axis, AxisData, AxisId, AxisKind, AxisPosition, BarDirection, BarGrouping, C_NS,
        CT_ChartSpace, CT_DLbls, CT_ShapeProperties, CT_TextBody, ChartData, ChartFont,
        ChartGeometry, ChartKind, ChartSeries, Crosses, DataLabelPosition, DispBlanksAs, Domain,
        Grouping, LegendPosition, LineDash, MarkerStyle, MarkerSymbol, NumberFormat, NumericData,
        Orientation, Plot, R_NS, ScatterStyle, Series, SeriesStyle, StringRef, TickLabelPosition,
        TickMark, Trendline, authored_chart_parts, capture_event, chart_workbook_relationship_id,
        local_name, matches_local_name, nice_number_scale, read_chart_data,
        render_chart as render_chart_with_theme, render_geometry as render_geometry_with_theme,
        replace_chart_data,
    };

    const MANIFEST: &str = include_str!("../../../scripts/pptx-corpus-manifest.tsv");
    const EXPECTED_DECKS: usize = 50;
    const LIBREOFFICE_VERSION: &str =
        "LibreOffice 26.2.5.2 cd7284b4cbbfeb507e630c1aac019f4157393acb";
    const PDFTOTEXT_VERSION: &str = "pdftotext version 26.01.0";
    const PDFTOPPM_VERSION: &str = "pdftoppm version 26.01.0";
    const PLOT_RENDER_NORMALIZED_MAE_THRESHOLD: f64 = 0.0;

    #[test]
    fn strictly_scoped_series_marker_projects_only_owned_appearance() {
        use super::{STRICT_CHART_NS, STRICT_DRAWING_NS};

        let raw = format!(
            r#"<c:marker xmlns:c="{STRICT_CHART_NS}" xmlns:a="{STRICT_DRAWING_NS}"><c:symbol val="square"/><c:size val="9"/><c:spPr><a:solidFill><a:srgbClr val="142850"/></a:solidFill></c:spPr></c:marker>"#,
        );
        let scope = super::chart_namespace_defaults();
        let marker = super::try_parse_typed_marker(raw.as_bytes(), &scope)
            .unwrap()
            .unwrap();
        assert_eq!(marker.symbol, MarkerSymbol::Square);
        assert_eq!(marker.size_pt, Some(9));
        assert_eq!(marker.color, Some(RgbColor::new(20, 40, 80)));
        let opaque = raw.replace(STRICT_DRAWING_NS, "urn:producer");
        assert!(
            super::try_parse_typed_marker(opaque.as_bytes(), &scope)
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn authored_charts_emit_portable_viewer_defaults() {
        let data = ChartData {
            categories: vec!["August".to_owned(), "September".to_owned()],
            series: vec![ChartSeries::new("Price".to_owned(), vec![12.5, 19.2])],
            number_format: Some(r"0.##\%".to_owned()),
            category_axis_title: Some("Month".to_owned()),
            value_axis_title: Some("Change".to_owned()),
            palette: vec![
                RgbColor::parse("2B6FE3").unwrap(),
                RgbColor::parse("F0761F").unwrap(),
            ],
            ..Default::default()
        };
        let (line, line_workbook) = authored_chart_parts(ChartKind::Line, &data, "rId1").unwrap();
        let line = std::str::from_utf8(&line).unwrap();
        assert_eq!(line.matches(r#"<c:delete val="0"/>"#).count(), 2);
        assert!(line.contains(r#"<c:numFmt formatCode="0.##\%" sourceLinked="0"/>"#));
        assert!(line.contains("<a:t>Month</a:t>"));
        assert!(line.contains("<a:t>Change</a:t>"));
        assert!(line.contains(r#"<a:srgbClr val="2B6FE3"/>"#));
        let assert_portable_line = |xml: &str| {
            let titles = xml
                .split("<c:title>")
                .skip(1)
                .map(|tail| tail.split_once("</c:title>").unwrap().0)
                .collect::<Vec<_>>();
            assert_eq!(titles.len(), 2);
            for title in titles {
                let text = title.find("<c:tx>").unwrap();
                let layout = title.find("<c:layout/>").unwrap();
                let overlay = title.find(r#"<c:overlay val="0"/>"#).unwrap();
                assert!(text < layout && layout < overlay);
            }

            let line_plot = xml
                .split_once("<c:lineChart>")
                .unwrap()
                .1
                .split_once("</c:lineChart>")
                .unwrap()
                .0;
            assert_eq!(line_plot.matches(r#"<c:marker val="0"/>"#).count(), 1);
            assert_eq!(line_plot.matches(r#"<c:smooth val="0"/>"#).count(), 1);
            let marker = line_plot.find(r#"<c:marker val="0"/>"#).unwrap();
            let smooth = line_plot.find(r#"<c:smooth val="0"/>"#).unwrap();
            let axis_id = line_plot.find("<c:axId").unwrap();
            assert!(marker < smooth && smooth < axis_id);
        };
        assert_portable_line(line);
        for axis in line.split("<c:crossAx").take(2) {
            let scaling = axis.rfind("<c:scaling").unwrap();
            let deleted = axis.rfind("<c:delete").unwrap();
            let position = axis.rfind("<c:axPos").unwrap();
            assert!(scaling < deleted && deleted < position);
        }

        let parsed = CT_ChartSpace::from_xml(line.as_bytes()).unwrap();
        let rewritten = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert_portable_line(&rewritten);
        assert!(rewritten.contains(r#"<a:srgbClr val="2B6FE3"/>"#));
        assert!(rewritten.contains(r#"<c:externalData r:id="rId1">"#));

        for kind in [
            ChartKind::Bar,
            ChartKind::Pie,
            ChartKind::Doughnut,
            ChartKind::Area,
            ChartKind::Scatter,
            ChartKind::Radar,
        ] {
            let mut kind_data = data.clone();
            if kind == ChartKind::Scatter {
                kind_data.categories = vec!["1".to_owned(), "2".to_owned()];
            }
            let (chart, workbook) = authored_chart_parts(kind, &kind_data, "rId1").unwrap();
            let chart = std::str::from_utf8(&chart).unwrap();
            assert!(!chart.contains(r#"<c:marker val="0"/>"#));
            assert!(!chart.contains(r#"<c:smooth val="0"/>"#));
            if kind != ChartKind::Scatter {
                assert_eq!(workbook, line_workbook);
            }
            if matches!(kind, ChartKind::Pie | ChartKind::Doughnut) {
                assert!(chart.contains("<c:legend"));
                assert!(chart.contains(r#"<c:showPercent val="1"/>"#));
            }
            if kind == ChartKind::Doughnut {
                assert!(chart.contains(r#"<c:holeSize val="50"/>"#));
            }
            if matches!(kind, ChartKind::Bar | ChartKind::Pie | ChartKind::Doughnut) {
                assert_eq!(chart.matches("<c:dPt>").count(), 2);
                assert!(chart.contains(
                    r#"<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="2B6FE3"/>"#
                ));
                assert!(chart.contains(
                    r#"<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="F0761F"/>"#
                ));
            }

            let parsed = CT_ChartSpace::from_xml(chart.as_bytes()).unwrap();
            let rewritten = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert_eq!(
                rewritten.matches("<c:dPt>").count(),
                usize::from(matches!(
                    kind,
                    ChartKind::Bar | ChartKind::Pie | ChartKind::Doughnut
                )) * 2
            );
            assert!(rewritten.contains(r#"<a:srgbClr val="2B6FE3"/>"#));
            if matches!(kind, ChartKind::Bar | ChartKind::Pie | ChartKind::Doughnut) {
                assert!(rewritten.contains(r#"<a:srgbClr val="F0761F"/>"#));
            }
        }
    }

    #[test]
    fn optional_numeric_cache_format_remains_omitted() {
        let xml = br#"<c:numRef xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>12.5</c:v></c:pt><c:pt idx="1"><c:v>19.2</c:v></c:pt></c:numCache></c:numRef>"#;
        let mut parsed = NumericData::from_xml(xml).unwrap();
        assert_eq!(parsed.format_code, "General");
        let written = parsed.to_xml().unwrap();
        assert!(!String::from_utf8_lossy(&written).contains("formatCode"));
        assert_eq!(NumericData::from_xml(&written).unwrap(), parsed);

        parsed.format_code = "0.00".to_owned();
        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert!(written.contains("<c:formatCode>0.00</c:formatCode>"));
    }

    fn render_geometry(chart: &super::CT_Chart, bounds: Rect) -> super::Result<ChartGeometry> {
        render_geometry_with_theme(
            chart,
            bounds,
            &CT_OfficeStyleSheet::office_default(),
            &ColorMap::default(),
        )
    }

    fn render_chart(
        chart: &super::CT_Chart,
        bounds: Rect,
        fonts: &mut FontManager,
    ) -> super::Result<oxml_layout::GroupElement> {
        render_chart_with_theme(
            chart,
            bounds,
            &CT_OfficeStyleSheet::office_default(),
            &ColorMap::default(),
            fonts,
        )
    }

    #[test]
    fn bar_chart_rasterises_at_computed_positions() {
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let geometry = render_geometry(
            &chart.chart,
            Rect {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 140.0,
            },
        )
        .unwrap();
        assert_eq!(
            geometry.plot_bounds,
            Rect {
                x: 36.0,
                y: 12.0,
                width: 152.0,
                height: 100.0,
            }
        );
        let bounds = path_bounds(&geometry);
        assert_eq!(bounds.len(), 2);
        assert_rect_near(
            bounds[0],
            Rect {
                x: 58.8,
                y: 62.0,
                width: 30.4,
                height: 50.0,
            },
        );
        assert_rect_near(
            bounds[1],
            Rect {
                x: 134.8,
                y: 12.0,
                width: 30.4,
                height: 100.0,
            },
        );

        let layout = LayoutResult::new(
            vec![PageFrame::new(1, 200.0, 140.0, geometry.elements).into()],
            Vec::new(),
            None,
            Vec::new(),
        );
        let png = oxml_pdf::render_page_to_png(&layout, 0, 72.0).unwrap();
        let pixmap = tiny_skia::Pixmap::decode_png(&png).unwrap();
        for (x, y) in [(74, 87), (150, 37)] {
            let pixel = pixmap.pixel(x, y).unwrap();
            assert_ne!((pixel.red(), pixel.green(), pixel.blue()), (255, 255, 255));
        }
    }

    #[test]
    fn unstyled_four_series_use_accent_one_through_four() {
        let chart = four_series_bar_chart();
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();
        let colours = path_colours(&geometry);

        assert_eq!(
            &colours[..4],
            &[
                Color::from_hex("156082"),
                Color::from_hex("E97132"),
                Color::from_hex("196B24"),
                Color::from_hex("0F9ED5"),
            ]
        );
    }

    #[test]
    fn direct_series_solid_colour_overrides_theme_accent() {
        for (paint, expected) in [
            (
                "<a:solidFill><a:srgbClr val=\"123456\"/></a:solidFill>",
                Color::from_hex("123456"),
            ),
            (
                "<a:ln><a:solidFill><a:srgbClr val=\"654321\"/></a:solidFill></a:ln>",
                Color::from_hex("654321"),
            ),
            (
                "<a:noFill/>",
                Color {
                    r: 0.0,
                    g: 0.0,
                    b: 0.0,
                    a: 0.0,
                },
            ),
        ] {
            let styled =
                plot_series(0).replace("<q:cat>", &format!("<q:spPr>{paint}</q:spPr><q:cat>"));
            let plot = bar_plot("").replace(&plot_series(0), &styled);
            let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
            let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();

            assert_eq!(path_colours(&geometry)[0], expected);
        }

        let styled = plot_series(0).replace(
            "<q:cat>",
            "<q:spPr><a:solidFill><a:srgbClr val=\"123456\"/></a:solidFill></q:spPr><q:cat>",
        );
        let plot = bar_plot("").replace(&plot_series(0), &styled);
        let xml = chart_with_plot(&plot).replace(
            "</q:plotArea></q:chart>",
            "</q:plotArea><q:legend/></q:chart>",
        );
        let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        assert!(group.children.iter().any(|element| matches!(
            element,
            PositionedElement::Path(path)
                if path.fill == Some(Paint::Solid(Color::from_hex("123456")))
        )));

        let mut theme = CT_OfficeStyleSheet::office_default();
        let preset = oxml_drawing::fill::Fill::from_xml(
            br#"<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:prstClr val="red"/></a:solidFill>"#,
        )
        .unwrap();
        let oxml_drawing::fill::Fill::Solid(preset) = preset else {
            panic!("expected solid fill");
        };
        theme.theme_elements.color_scheme.hyperlink = preset.color.unwrap();
        let geometry =
            render_geometry_with_theme(&chart.chart, chart_bounds(), &theme, &ColorMap::default())
                .unwrap();
        assert_eq!(path_colours(&geometry)[0], Color::from_hex("123456"));

        for (paint, expected_alpha) in [
            ("<a:noFill/>", 0.0),
            (
                "<a:solidFill><a:srgbClr val=\"123456\"><a:alpha val=\"50000\"/></a:srgbClr></a:solidFill>",
                (128.0 / 255.0) * 0.55,
            ),
        ] {
            let (_, area, _) = remaining_plot_fixtures()
                .into_iter()
                .find(|(kind, _, _)| *kind == "areaChart")
                .unwrap();
            let styled_area = area.replace("<q:cat>", &format!("<q:spPr>{paint}</q:spPr><q:cat>"));
            let chart =
                CT_ChartSpace::from_xml(chart_with_optional_axes(&styled_area, true).as_bytes())
                    .unwrap();
            let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();
            let actual_alpha = path_colours(&geometry)[0].a;

            assert!((actual_alpha - expected_alpha).abs() < 1.0e-12);
        }
    }

    #[test]
    fn series_accent_cycle_repeats_after_six() {
        let chart = seven_series_bar_chart();
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();
        let colours = path_colours(&geometry);

        assert_eq!(colours[0], Color::from_hex("156082"));
        assert_eq!(colours[6], colours[0]);
    }

    #[test]
    fn series_colours_honor_colour_map_and_transform_order() {
        let styled = plot_series(0).replace(
            "<q:cat>",
            "<q:spPr><a:solidFill><a:schemeClr val=\"accent1\"><a:shade val=\"80000\"/><a:lumOff val=\"5000\"/><a:alpha val=\"50000\"/></a:schemeClr></a:solidFill></q:spPr><q:cat>",
        );
        let plot = bar_plot("").replace(&plot_series(0), &styled);
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
        let color_map =
            ColorMap::default().with_overrides(&[(ColorMapSlot::Accent1, ThemeColorSlot::Accent4)]);
        let mut theme = CT_OfficeStyleSheet::office_default();
        let theme_fill = oxml_drawing::fill::Fill::from_xml(
            br#"<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="336699"><a:tint val="20000"/><a:lumMod val="90000"/></a:srgbClr></a:solidFill>"#,
        )
        .unwrap();
        let oxml_drawing::fill::Fill::Solid(theme_fill) = theme_fill else {
            panic!("expected solid fill");
        };
        let theme_colour = theme_fill.color.unwrap();
        theme.theme_elements.color_scheme.accent4 = theme_colour.clone();
        let geometry =
            render_geometry_with_theme(&chart.chart, chart_bounds(), &theme, &color_map).unwrap();
        let series_fill = oxml_drawing::fill::Fill::from_xml(
            br#"<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:schemeClr val="accent1"><a:shade val="80000"/><a:lumOff val="5000"/><a:alpha val="50000"/></a:schemeClr></a:solidFill>"#,
        )
        .unwrap();
        let oxml_drawing::fill::Fill::Solid(series_fill) = series_fill else {
            panic!("expected solid fill");
        };
        let mut transforms = theme_colour.transforms().to_vec();
        transforms.extend_from_slice(series_fill.color.as_ref().unwrap().transforms());
        let expected = oxml_drawing::color::apply_color_transforms(
            RgbColor::parse("336699").unwrap(),
            &transforms,
        );

        assert_eq!(path_colours(&geometry)[0], resolved_layout_colour(expected));
    }

    #[test]
    fn chart_colours_do_not_use_word_tint_shade() {
        let styled = plot_series(0).replace(
            "<q:cat>",
            "<q:spPr><a:solidFill><a:srgbClr val=\"808080\"><a:tint val=\"50000\"/></a:srgbClr></a:solidFill></q:spPr><q:cat>",
        );
        let plot = bar_plot("").replace(&plot_series(0), &styled);
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();

        assert_eq!(
            path_colours(&geometry)[0],
            Color {
                r: 205.0 / 255.0,
                g: 205.0 / 255.0,
                b: 205.0 / 255.0,
                a: 1.0,
            }
        );
    }

    #[test]
    fn unsupported_direct_series_paint_is_contextual() {
        let styled = plot_series(0).replace(
            "<q:cat>",
            "<q:spPr><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst></a:gradFill></q:spPr><q:cat>",
        );
        let plot = bar_plot("").replace(&plot_series(0), &styled);
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
        let error = render_geometry(&chart.chart, chart_bounds()).unwrap_err();

        assert!(error.to_string().contains("c:ser[0] direct fill paint"));
        assert!(error.to_string().contains("gradient"));
    }

    #[test]
    fn resolved_chart_palette_raster_is_deterministic() {
        let raster = || {
            let chart = four_series_bar_chart();
            let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
            let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
            let layout = LayoutResult::new(
                vec![PageFrame::new(1, 200.0, 140.0, vec![PositionedElement::Group(group)]).into()],
                fonts.all_font_data(),
                None,
                Vec::new(),
            );
            oxml_pdf::render_page_to_png(&layout, 0, 72.0).unwrap()
        };
        let chart = four_series_bar_chart();
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();

        assert_eq!(path_colours(&geometry)[0], Color::from_hex("156082"));
        assert_eq!(raster(), raster());
    }

    #[test]
    fn bar_geometry_handles_direction_grouping_gap_and_overlap() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let Plot::Bar {
            overlap, series, ..
        } = &mut chart.chart.plot_area.plots_mut().unwrap()[0]
        else {
            panic!("expected bar plot");
        };
        let mut second = series[0].clone();
        second.index = 1;
        second.order = 1;
        second.values.values = vec![2.0, 1.0];
        series.push(second);

        *overlap = 25;
        let clustered = render_geometry(&chart.chart, chart_bounds()).unwrap();
        let clustered_bounds = path_bounds(&clustered);
        let clustered_width = 30.4 / 1.75;
        let clustered_advance = clustered_width * 0.75;
        assert_rects_near(
            &clustered_bounds,
            &[
                Rect {
                    x: 58.8,
                    y: 62.0,
                    width: clustered_width,
                    height: 50.0,
                },
                Rect {
                    x: 134.8,
                    y: 12.0,
                    width: clustered_width,
                    height: 100.0,
                },
                Rect {
                    x: 58.8 + clustered_advance,
                    y: 12.0,
                    width: clustered_width,
                    height: 100.0,
                },
                Rect {
                    x: 134.8 + clustered_advance,
                    y: 62.0,
                    width: clustered_width,
                    height: 50.0,
                },
            ],
        );

        let Plot::Bar { direction, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] else {
            unreachable!()
        };
        *direction = BarDirection::Bar;
        let horizontal = path_bounds(&render_geometry(&chart.chart, chart_bounds()).unwrap());
        let horizontal_width = 20.0 / 1.75;
        let horizontal_advance = horizontal_width * 0.75;
        assert_rects_near(
            &horizontal,
            &[
                Rect {
                    x: 36.0,
                    y: 27.0,
                    width: 76.0,
                    height: horizontal_width,
                },
                Rect {
                    x: 36.0,
                    y: 77.0,
                    width: 152.0,
                    height: horizontal_width,
                },
                Rect {
                    x: 36.0,
                    y: 27.0 + horizontal_advance,
                    width: 152.0,
                    height: horizontal_width,
                },
                Rect {
                    x: 36.0,
                    y: 77.0 + horizontal_advance,
                    width: 76.0,
                    height: horizontal_width,
                },
            ],
        );

        let Plot::Bar {
            direction,
            grouping,
            ..
        } = &mut chart.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *direction = BarDirection::Column;
        *grouping = BarGrouping::Stacked;
        let stacked = path_bounds(&render_geometry(&chart.chart, chart_bounds()).unwrap());
        assert_rects_near(
            &stacked,
            &[
                Rect {
                    x: 58.8,
                    y: 112.0 - 100.0 / 3.0,
                    width: 30.4,
                    height: 100.0 / 3.0,
                },
                Rect {
                    x: 134.8,
                    y: 112.0 - 200.0 / 3.0,
                    width: 30.4,
                    height: 200.0 / 3.0,
                },
                Rect {
                    x: 58.8,
                    y: 12.0,
                    width: 30.4,
                    height: 200.0 / 3.0,
                },
                Rect {
                    x: 134.8,
                    y: 12.0,
                    width: 30.4,
                    height: 100.0 / 3.0,
                },
            ],
        );

        let Plot::Bar {
            grouping, series, ..
        } = &mut chart.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *grouping = BarGrouping::PercentStacked;
        series[1].values.values = vec![2.0, 2.0];
        let percent = path_bounds(&render_geometry(&chart.chart, chart_bounds()).unwrap());
        assert_rects_near(
            &percent,
            &[
                Rect {
                    x: 58.8,
                    y: 112.0 - 100.0 / 3.0,
                    width: 30.4,
                    height: 100.0 / 3.0,
                },
                Rect {
                    x: 134.8,
                    y: 62.0,
                    width: 30.4,
                    height: 50.0,
                },
                Rect {
                    x: 58.8,
                    y: 12.0,
                    width: 30.4,
                    height: 200.0 / 3.0,
                },
                Rect {
                    x: 134.8,
                    y: 12.0,
                    width: 30.4,
                    height: 50.0,
                },
            ],
        );
    }

    #[test]
    fn line_scatter_and_radar_emit_paths_and_markers() {
        let line = CT_ChartSpace::from_xml(chart_with_plot(&line_plot("")).as_bytes()).unwrap();
        let line_geometry = render_geometry(&line.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&line_geometry)[0],
            &[Point { x: 74.0, y: 112.0 }, Point { x: 150.0, y: 12.0 }],
            false,
        );
        assert_rects_near(
            &path_bounds(&line_geometry)[1..],
            &[
                Rect {
                    x: 71.5,
                    y: 109.5,
                    width: 5.0,
                    height: 5.0,
                },
                Rect {
                    x: 147.5,
                    y: 9.5,
                    width: 5.0,
                    height: 5.0,
                },
            ],
        );

        let (scatter_plot, _) = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "scatterChart")
            .map(|(_, plot, axes)| (plot, axes))
            .unwrap();
        let mut scatter =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&scatter_plot, true).as_bytes())
                .unwrap();
        let Plot::Scatter { style, .. } = &mut scatter.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *style = ScatterStyle::LineMarker;
        let scatter_geometry = render_geometry(&scatter.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&scatter_geometry)[0],
            &[Point { x: 36.0, y: 112.0 }, Point { x: 188.0, y: 12.0 }],
            false,
        );
        assert_rects_near(
            &path_bounds(&scatter_geometry)[1..],
            &[
                Rect {
                    x: 33.5,
                    y: 109.5,
                    width: 5.0,
                    height: 5.0,
                },
                Rect {
                    x: 185.5,
                    y: 9.5,
                    width: 5.0,
                    height: 5.0,
                },
            ],
        );

        let (radar_plot, _) = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "radarChart")
            .map(|(_, plot, axes)| (plot, axes))
            .unwrap();
        let radar = CT_ChartSpace::from_xml(chart_with_optional_axes(&radar_plot, true).as_bytes())
            .unwrap();
        let radar_geometry = render_geometry(&radar.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&radar_geometry)[0],
            &[Point { x: 112.0, y: 37.0 }, Point { x: 112.0, y: 112.0 }],
            true,
        );
        assert_rects_near(
            &path_bounds(&radar_geometry)[1..],
            &[
                Rect {
                    x: 109.5,
                    y: 34.5,
                    width: 5.0,
                    height: 5.0,
                },
                Rect {
                    x: 109.5,
                    y: 109.5,
                    width: 5.0,
                    height: 5.0,
                },
            ],
        );
    }

    #[test]
    fn pie_doughnut_and_area_emit_closed_paths() {
        let fixtures = remaining_plot_fixtures();
        let pie_plot = fixtures
            .iter()
            .find(|(kind, _, _)| *kind == "pieChart")
            .unwrap();
        let pie =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&pie_plot.1, pie_plot.2).as_bytes())
                .unwrap();
        let pie_geometry = render_geometry(&pie.chart, chart_bounds()).unwrap();
        let pie_commands = path_commands(&pie_geometry);
        assert_eq!(pie_commands.len(), 2);
        let [
            PathCommand::MoveTo(center),
            PathCommand::LineTo(start),
            ..,
            PathCommand::CurveTo { to: end, .. },
            PathCommand::Close,
        ] = pie_commands[0]
        else {
            panic!("expected closed cubic pie wedge");
        };
        assert_point_near(*center, Point { x: 112.0, y: 62.0 });
        assert_point_near(
            *start,
            Point {
                x: 137.0,
                y: 62.0 - 25.0 * 3.0_f64.sqrt(),
            },
        );
        assert_point_near(
            *end,
            Point {
                x: 137.0,
                y: 62.0 + 25.0 * 3.0_f64.sqrt(),
            },
        );

        let doughnut_plot = fixtures
            .iter()
            .find(|(kind, _, _)| *kind == "doughnutChart")
            .unwrap();
        let doughnut = CT_ChartSpace::from_xml(
            chart_with_optional_axes(&doughnut_plot.1, doughnut_plot.2).as_bytes(),
        )
        .unwrap();
        let doughnut_geometry = render_geometry(&doughnut.chart, chart_bounds()).unwrap();
        let doughnut_commands = path_commands(&doughnut_geometry);
        assert_eq!(doughnut_commands.len(), 2);
        let commands = doughnut_commands[0];
        assert_eq!(commands.len(), 7);
        let PathCommand::MoveTo(outer_start) = commands[0] else {
            panic!("expected doughnut outer start");
        };
        let PathCommand::LineTo(inner_end) = commands[3] else {
            panic!("expected doughnut inner-radius join");
        };
        let PathCommand::CurveTo {
            to: inner_start, ..
        } = commands[5]
        else {
            panic!("expected reverse inner arc");
        };
        let diagonal = 25.0 * 2.0_f64.sqrt();
        assert_point_near(
            outer_start,
            Point {
                x: 112.0 + diagonal,
                y: 62.0 - diagonal,
            },
        );
        assert_point_near(
            inner_end,
            Point {
                x: 112.0 + 30.0 * 75.0_f64.to_radians().cos(),
                y: 62.0 + 30.0 * 75.0_f64.to_radians().sin(),
            },
        );
        let inner_diagonal = 15.0 * 2.0_f64.sqrt();
        assert_point_near(
            inner_start,
            Point {
                x: 112.0 + inner_diagonal,
                y: 62.0 - inner_diagonal,
            },
        );
        assert_eq!(commands.last(), Some(&PathCommand::Close));

        let area_plot = fixtures
            .iter()
            .find(|(kind, _, _)| *kind == "areaChart")
            .unwrap();
        let mut area =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&area_plot.1, area_plot.2).as_bytes())
                .unwrap();
        let area_geometry = render_geometry(&area.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&area_geometry)[0],
            &[
                Point { x: 74.0, y: 62.0 },
                Point { x: 150.0, y: 12.0 },
                Point { x: 150.0, y: 112.0 },
                Point { x: 74.0, y: 112.0 },
            ],
            true,
        );

        let Plot::Area {
            grouping, series, ..
        } = &mut area.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *grouping = Grouping::Stacked;
        let mut second = series[0].clone();
        second.index = 1;
        second.order = 1;
        second.values.values = vec![2.0, 1.0];
        series.push(second);
        let stacked_area = render_geometry(&area.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&stacked_area)[1],
            &[
                Point { x: 74.0, y: 12.0 },
                Point { x: 150.0, y: 12.0 },
                Point {
                    x: 150.0,
                    y: 112.0 - 200.0 / 3.0,
                },
                Point {
                    x: 74.0,
                    y: 112.0 - 100.0 / 3.0,
                },
            ],
            true,
        );
    }

    #[test]
    fn sparse_cache_indexes_preserve_slots_and_scatter_pairing() {
        let series = sparse_category_series();
        let bar = format!(
            r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{series}<q:gapWidth val="150"/><q:overlap val="0"/><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:barChart>"#
        );
        let bar = CT_ChartSpace::from_xml(chart_with_plot(&bar).as_bytes()).unwrap();
        assert_rects_near(
            &path_bounds(&render_geometry(&bar.chart, chart_bounds()).unwrap()),
            &[
                Rect {
                    x: 51.2,
                    y: 62.0,
                    width: 304.0 / 15.0,
                    height: 50.0,
                },
                Rect {
                    x: 36.0 + 304.0 / 3.0 + 15.2,
                    y: 12.0,
                    width: 304.0 / 15.0,
                    height: 100.0,
                },
            ],
        );

        let line = format!(
            r#"<q:lineChart><q:grouping val="standard"/>{series}<q:marker val="0"/><q:smooth val="0"/><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:lineChart>"#
        );
        let mut line = CT_ChartSpace::from_xml(chart_with_plot(&line).as_bytes()).unwrap();
        let first = Point {
            x: 36.0 + 76.0 / 3.0,
            y: 62.0,
        };
        let missing = Point { x: 112.0, y: 112.0 };
        let last = Point {
            x: 36.0 + 380.0 / 3.0,
            y: 12.0,
        };
        let gap = render_geometry(&line.chart, chart_bounds()).unwrap();
        let gap_commands = path_commands(&gap);
        assert_eq!(gap_commands.len(), 2);
        assert_path_points(
            gap_commands[0],
            &[Point {
                x: first.x,
                y: 112.0,
            }],
            false,
        );
        assert_path_points(gap_commands[1], &[last], false);
        line.chart.disp_blanks_as = DispBlanksAs::Zero;
        assert_path_points(
            path_commands(&render_geometry(&line.chart, chart_bounds()).unwrap())[0],
            &[first, missing, last],
            false,
        );
        line.chart.disp_blanks_as = DispBlanksAs::Span;
        assert_path_points(
            path_commands(&render_geometry(&line.chart, chart_bounds()).unwrap())[0],
            &[
                Point {
                    x: first.x,
                    y: 112.0,
                },
                last,
            ],
            false,
        );

        let area = format!(
            r#"<q:areaChart><q:grouping val="standard"/>{series}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:areaChart>"#
        );
        let mut area = CT_ChartSpace::from_xml(chart_with_plot(&area).as_bytes()).unwrap();
        let area_gap = render_geometry(&area.chart, chart_bounds()).unwrap();
        let area_gap_commands = path_commands(&area_gap);
        assert_eq!(area_gap_commands.len(), 2);
        assert_path_points(
            area_gap_commands[0],
            &[
                first,
                Point {
                    x: first.x,
                    y: 112.0,
                },
            ],
            true,
        );
        assert_path_points(
            area_gap_commands[1],
            &[
                last,
                Point {
                    x: last.x,
                    y: 112.0,
                },
            ],
            true,
        );
        area.chart.disp_blanks_as = DispBlanksAs::Zero;
        assert_path_points(
            path_commands(&render_geometry(&area.chart, chart_bounds()).unwrap())[0],
            &[
                first,
                missing,
                last,
                Point {
                    x: last.x,
                    y: 112.0,
                },
                missing,
                Point {
                    x: first.x,
                    y: 112.0,
                },
            ],
            true,
        );
        area.chart.disp_blanks_as = DispBlanksAs::Span;
        assert_path_points(
            path_commands(&render_geometry(&area.chart, chart_bounds()).unwrap())[0],
            &[
                first,
                last,
                Point {
                    x: last.x,
                    y: 112.0,
                },
                Point {
                    x: first.x,
                    y: 112.0,
                },
            ],
            true,
        );

        let radar = format!(
            r#"<q:radarChart><q:radarStyle val="standard"/>{series}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#
        );
        let radar = CT_ChartSpace::from_xml(chart_with_plot(&radar).as_bytes()).unwrap();
        assert_path_points(
            path_commands(&render_geometry(&radar.chart, chart_bounds()).unwrap())[0],
            &[
                Point { x: 112.0, y: 37.0 },
                Point {
                    x: 112.0 - 25.0 * 3.0_f64.sqrt(),
                    y: 87.0,
                },
            ],
            true,
        );

        let scatter = format!(
            r#"<q:scatterChart><q:scatterStyle val="lineMarker"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:scatterChart>"#,
            sparse_scatter_series()
        );
        let mut scatter = CT_ChartSpace::from_xml(chart_with_plot(&scatter).as_bytes()).unwrap();
        let scatter_geometry = render_geometry(&scatter.chart, chart_bounds()).unwrap();
        assert_eq!(geometry_children(&scatter_geometry).len(), 4);
        let gap_commands = path_commands(&scatter_geometry);
        assert_path_points(gap_commands[0], &[Point { x: 36.0, y: 112.0 }], false);
        assert_path_points(gap_commands[1], &[Point { x: 188.0, y: 12.0 }], false);

        scatter.chart.disp_blanks_as = DispBlanksAs::Zero;
        let zero = render_geometry(&scatter.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&zero)[0],
            &[
                Point { x: 74.0, y: 87.0 },
                Point { x: 36.0, y: 62.0 },
                Point { x: 150.0, y: 112.0 },
                Point { x: 188.0, y: 12.0 },
            ],
            false,
        );

        scatter.chart.disp_blanks_as = DispBlanksAs::Span;
        assert_path_points(
            path_commands(&render_geometry(&scatter.chart, chart_bounds()).unwrap())[0],
            &[Point { x: 36.0, y: 112.0 }, Point { x: 188.0, y: 12.0 }],
            false,
        );
    }

    #[test]
    fn sparse_scatter_domains_and_labels_use_only_matched_points() {
        let scatter = format!(
            r#"<q:scatterChart><q:scatterStyle val="lineMarker"/>{}<q:dLbls><q:showVal val="1"/></q:dLbls><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:scatterChart>"#,
            sparse_scatter_series()
        );
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&scatter).as_bytes()).unwrap();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        assert_eq!(
            super::scatter_domains(plot, DispBlanksAs::Gap).unwrap(),
            (
                Domain {
                    min: 10.0,
                    max: 40.0,
                },
                Domain {
                    min: 100.0,
                    max: 400.0,
                },
            )
        );
        let axes = chart.chart.plot_area.axes().unwrap();
        let options = super::geometry_options(plot, &axes, DispBlanksAs::Gap).unwrap();
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, options).unwrap();
        assert_eq!(
            anchors.keys().copied().collect::<Vec<_>>(),
            vec![(0, 0), (0, 3)]
        );
        assert_eq!(anchors[&(0, 0)].center, Point { x: 0.0, y: 140.0 });
        assert_eq!(anchors[&(0, 3)].center, Point { x: 200.0, y: 0.0 });
    }

    #[test]
    fn sparse_bubble_size_labels_resolve_logical_indexes() {
        let scatter = format!(
            r#"<q:scatterChart><q:scatterStyle val="marker"/>{}<q:dLbls><q:showBubbleSize val="1"/></q:dLbls><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:scatterChart>"#,
            sparse_scatter_series()
        );
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&scatter).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Scatter { series, .. } = plot else {
            panic!("expected scatter plot");
        };
        series[0].bubble_size = Some(
            NumericData::from_xml(
                format!(
                    r#"<q:numRef xmlns:q="{C_NS}"><q:f>Sheet1!$C$2:$C$5</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="4"/><q:pt idx="0"><q:v>5</q:v></q:pt><q:pt idx="3"><q:v>9</q:v></q:pt></q:numCache></q:numRef>"#
                )
                .as_bytes(),
            )
            .unwrap(),
        );
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let mut rendered = Vec::new();
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut rendered,
        )
        .unwrap();
        let text: Vec<_> = rendered
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(text, vec!["5", "9"]);
    }

    #[test]
    fn geometry_rejects_invalid_bounds_and_opaque_plots() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        for bounds in [
            Rect {
                x: 0.0,
                y: 0.0,
                width: f64::NAN,
                height: 100.0,
            },
            Rect {
                x: 0.0,
                y: 0.0,
                width: 0.0,
                height: 100.0,
            },
            Rect {
                x: 0.0,
                y: 0.0,
                width: 40.0,
                height: 30.0,
            },
        ] {
            assert!(render_geometry(&chart.chart, bounds).is_err());
        }

        let Plot::Bar { series, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] else {
            unreachable!()
        };
        series[0].values.values.clear();
        assert!(render_geometry(&chart.chart, chart_bounds()).is_err());

        let opaque = CT_ChartSpace::from_xml(
            chart_with_plot(r#"<q:bar3DChart><q:barDir val="col"/></q:bar3DChart>"#).as_bytes(),
        )
        .unwrap();
        let error = render_geometry(&opaque.chart, chart_bounds()).unwrap_err();
        assert!(error.to_string().contains("unsupported or combination"));

        let (scatter_plot, _) = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "scatterChart")
            .map(|(_, plot, axes)| (plot, axes))
            .unwrap();
        let mut scatter =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&scatter_plot, true).as_bytes())
                .unwrap();
        for invalid in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            let Plot::Scatter { series, .. } = &mut scatter.chart.plot_area.plots_mut().unwrap()[0]
            else {
                unreachable!()
            };
            let Some(AxisData::Numeric(x_values)) = &mut series[0].categories else {
                unreachable!()
            };
            x_values.values[0] = invalid;
            let error = render_geometry(&scatter.chart, chart_bounds()).unwrap_err();
            assert!(error.to_string().contains("xVal"));
        }
    }

    #[test]
    fn finite_extremes_never_produce_nonfinite_geometry() {
        let mut line = CT_ChartSpace::from_xml(chart_with_plot(&line_plot("")).as_bytes()).unwrap();
        let Plot::Line { series, .. } = &mut line.chart.plot_area.plots_mut().unwrap()[0] else {
            unreachable!()
        };
        series[0].values.values = vec![-f64::MAX, f64::MAX];
        let extreme_line = render_geometry(&line.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&extreme_line)[0],
            &[Point { x: 74.0, y: 112.0 }, Point { x: 150.0, y: 12.0 }],
            false,
        );

        let mut stacked =
            CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let Plot::Bar {
            grouping, series, ..
        } = &mut stacked.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *grouping = BarGrouping::Stacked;
        series[0].values.values = vec![f64::MAX, 1.0];
        let mut second = series[0].clone();
        second.index = 1;
        second.order = 1;
        series.push(second);
        let error = render_geometry(&stacked.chart, chart_bounds()).unwrap_err();
        assert!(error.to_string().contains("stacked value total"));

        let Plot::Bar { grouping, .. } = &mut stacked.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *grouping = BarGrouping::PercentStacked;
        let error = render_geometry(&stacked.chart, chart_bounds()).unwrap_err();
        assert!(error.to_string().contains("stacked percentage total"));

        let (pie_plot, _) = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "pieChart")
            .map(|(_, plot, axes)| (plot, axes))
            .unwrap();
        let mut pie =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&pie_plot, false).as_bytes()).unwrap();
        let Plot::Pie { series, .. } = &mut pie.chart.plot_area.plots_mut().unwrap()[0] else {
            unreachable!()
        };
        series[0].values.values = vec![f64::MAX, f64::MAX];
        let error = render_geometry(&pie.chart, chart_bounds()).unwrap_err();
        assert!(error.to_string().contains("pie value total"));

        let (scatter_plot, _) = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "scatterChart")
            .map(|(_, plot, axes)| (plot, axes))
            .unwrap();
        let mut scatter =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&scatter_plot, true).as_bytes())
                .unwrap();
        let Plot::Scatter { style, series, .. } =
            &mut scatter.chart.plot_area.plots_mut().unwrap()[0]
        else {
            unreachable!()
        };
        *style = ScatterStyle::Line;
        let Some(AxisData::Numeric(x_values)) = &mut series[0].categories else {
            unreachable!()
        };
        x_values.values = vec![-f64::MAX, f64::MAX];
        series[0].values.values = vec![-f64::MAX, f64::MAX];
        let extreme_scatter = render_geometry(&scatter.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&extreme_scatter)[0],
            &[Point { x: 36.0, y: 112.0 }, Point { x: 188.0, y: 12.0 }],
            false,
        );
    }

    #[test]
    fn geometry_is_backend_neutral_and_deterministic() {
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let first = render_geometry(&chart.chart, chart_bounds()).unwrap();
        let second = render_geometry(&chart.chart, chart_bounds()).unwrap();
        assert_eq!(
            format!("{:?}", first.elements),
            format!("{:?}", second.elements)
        );

        let raster = |geometry: ChartGeometry| {
            let layout = LayoutResult::new(
                vec![PageFrame::new(1, 200.0, 140.0, geometry.elements).into()],
                Vec::new(),
                None,
                Vec::new(),
            );
            oxml_pdf::render_page_to_png(&layout, 0, 72.0).unwrap()
        };
        assert_eq!(raster(first), raster(second));
    }

    #[test]
    fn zero_to_one_hundred_axis_uses_expected_ticks() {
        let scale = nice_number_scale(
            Domain {
                min: 0.0,
                max: 100.0,
            },
            None,
            None,
            6,
        )
        .unwrap();
        assert_eq!(scale.ticks, vec![0.0, 20.0, 40.0, 60.0, 80.0, 100.0]);
    }

    #[test]
    fn nice_number_ticks_cover_unpinned_extents() {
        for domain in [
            Domain {
                min: 3.0,
                max: 97.0,
            },
            Domain {
                min: -97.0,
                max: -3.0,
            },
            Domain {
                min: -3.5,
                max: 8.25,
            },
            Domain {
                min: 0.125,
                max: 0.875,
            },
            Domain {
                min: 1.0e12,
                max: 7.0e12,
            },
            Domain {
                min: -f64::MAX,
                max: f64::MAX,
            },
            Domain {
                min: f64::from_bits(1),
                max: f64::from_bits(5),
            },
        ] {
            let scale = nice_number_scale(domain, None, None, 6).unwrap();
            assert!(scale.domain.min <= domain.min);
            assert!(scale.domain.max >= domain.max);
            assert!(scale.ticks.iter().all(|tick| tick.is_finite()));
            assert!(scale.ticks.windows(2).all(|pair| pair[0] < pair[1]));
        }

        let constant = nice_number_scale(Domain { min: 4.0, max: 4.0 }, None, None, 6).unwrap();
        assert!(constant.domain.min < 4.0 && constant.domain.max > 4.0);
    }

    #[test]
    fn one_sided_explicit_scale_beyond_data_derives_a_valid_opposite_bound() {
        let minimum = nice_number_scale(
            Domain {
                min: 0.0,
                max: 10.0,
            },
            Some(20.0),
            None,
            6,
        )
        .unwrap();
        assert_eq!(minimum.domain.min, 20.0);
        assert!(minimum.domain.max > 20.0);
        assert!(minimum.ticks.windows(2).all(|pair| pair[0] < pair[1]));

        let maximum = nice_number_scale(
            Domain {
                min: 0.0,
                max: 10.0,
            },
            None,
            Some(-20.0),
            6,
        )
        .unwrap();
        assert_eq!(maximum.domain.max, -20.0);
        assert!(maximum.domain.min < -20.0);
        assert!(maximum.ticks.windows(2).all(|pair| pair[0] < pair[1]));
    }

    #[test]
    fn standard_line_domain_does_not_force_zero() {
        let mut chart =
            CT_ChartSpace::from_xml(chart_with_plot(&line_plot("")).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Line { series, .. } = plot else {
            panic!("expected line plot");
        };
        series[0].values.values = vec![1_000.0, 1_010.0];
        assert_eq!(
            super::plot_value_domain(plot, DispBlanksAs::Gap).unwrap(),
            Some(Domain {
                min: 1_000.0,
                max: 1_010.0,
            })
        );
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();
        assert_path_points(
            path_commands(&geometry)[0],
            &[Point { x: 74.0, y: 112.0 }, Point { x: 150.0, y: 12.0 }],
            false,
        );
    }

    #[test]
    fn explicit_scaling_bounds_and_orientation_are_honored() {
        let scale = nice_number_scale(
            Domain {
                min: 25.0,
                max: 75.0,
            },
            Some(0.0),
            Some(100.0),
            6,
        )
        .unwrap();
        assert_eq!(
            scale.domain,
            Domain {
                min: 0.0,
                max: 100.0
            }
        );
        assert_eq!(
            super::map_y_oriented(0.0, scale.domain, chart_bounds(), Orientation::MaxMin).unwrap(),
            0.0
        );
        assert_eq!(
            super::map_y_oriented(100.0, scale.domain, chart_bounds(), Orientation::MaxMin)
                .unwrap(),
            140.0
        );

        let mut chart = labelled_bar_chart();
        let Plot::Bar { series, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![25.0, 75.0];
        let value_axis = chart
            .chart
            .plot_area
            .axes
            .iter_mut()
            .find(|axis| axis.kind == AxisKind::Value)
            .unwrap();
        value_axis.scaling.orientation = Orientation::MaxMin;
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        let plot = group
            .children
            .iter()
            .find_map(|element| match element {
                PositionedElement::Group(group) => Some(group),
                _ => None,
            })
            .unwrap();
        let bars: Vec<_> = plot
            .children
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Path(path) => path.path.bounds(),
                _ => None,
            })
            .collect();
        assert_eq!(bars.len(), 2);
        assert!((bars[0].y - 12.0).abs() < 1.0e-9);
        assert!((bars[0].height - 25.0).abs() < 1.0e-9);
        assert!((bars[1].height - 75.0).abs() < 1.0e-9);
    }

    #[test]
    fn family_label_anchors_share_rendered_geometry() {
        let mut bar = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let bar_plot = &mut bar.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = bar_plot else {
            panic!("expected bar plot");
        };
        let mut second = series[0].clone();
        second.index = 1;
        second.order = 1;
        series.push(second);
        let anchors = super::plot_label_anchors(
            bar_plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
        )
        .unwrap();
        assert_point_near(anchors[&(0, 0)].center, Point { x: 40.0, y: 105.0 });
        assert_point_near(anchors[&(1, 0)].center, Point { x: 60.0, y: 105.0 });

        let pie = CT_ChartSpace::from_xml(
            chart_with_optional_axes(
                &remaining_plot_fixtures()
                    .into_iter()
                    .find(|(kind, _, _)| *kind == "pieChart")
                    .unwrap()
                    .1,
                false,
            )
            .as_bytes(),
        )
        .unwrap();
        let Plot::Pie {
            first_slice_angle,
            series,
            ..
        } = &pie.chart.plot_area.plots().unwrap()[0]
        else {
            panic!("expected pie plot");
        };
        let slices = super::pie_slices(*first_slice_angle, None, series, chart_bounds()).unwrap();
        assert_eq!(slices.len(), 2);
        let first_span = std::f64::consts::TAU / 3.0;
        let first_midpoint = f64::from(*first_slice_angle).to_radians()
            - std::f64::consts::FRAC_PI_2
            + first_span / 2.0;
        assert_point_near(
            slices[0].anchor,
            super::circle_point(Point { x: 100.0, y: 70.0 }, 140.0 / 3.0, first_midpoint),
        );
        let second_midpoint = first_midpoint + std::f64::consts::PI;
        assert_point_near(
            slices[1].anchor,
            super::circle_point(Point { x: 100.0, y: 70.0 }, 140.0 / 3.0, second_midpoint),
        );

        let radar = format!(
            r#"<q:radarChart><q:radarStyle val="standard"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            plot_series(0)
        );
        let radar = CT_ChartSpace::from_xml(chart_with_plot(&radar).as_bytes()).unwrap();
        let Plot::Radar { series, .. } = &radar.chart.plot_area.plots().unwrap()[0] else {
            panic!("expected radar plot");
        };
        let radar_points =
            super::radar_series_points(series, chart_bounds(), super::GeometryOptions::default())
                .unwrap();
        assert_eq!(radar_points[0][0], (0, Point { x: 100.0, y: 35.0 }));
        assert_eq!(radar_points[0][1], (1, Point { x: 100.0, y: 140.0 }));
    }

    #[test]
    fn radar_annotations_use_spokes_perimeter_labels_and_radial_gridlines() {
        let radar_plot = format!(
            r#"<q:radarChart><q:radarStyle val="marker"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            sparse_category_series()
        );
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&radar_plot).as_bytes()).unwrap();
        for axis in &mut chart.chart.plot_area.axes {
            axis.major_tick_mark = TickMark::Cross;
            if axis.kind == AxisKind::Value {
                axis.major_gridlines = Some(super::ChartLines::default());
            }
        }
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let axes = chart.chart.plot_area.axes().unwrap();
        let bounds = super::geometry_plot_bounds(chart_bounds()).unwrap();
        let center = Point { x: 112.0, y: 62.0 };
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let annotations = super::render_axes_and_labels(
            plot,
            &axes,
            bounds,
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        assert_eq!(annotations.axis_lines.len(), 4);
        for spoke in annotations.axis_lines.iter().take(3) {
            let PositionedElement::Path(spoke) = spoke else {
                panic!("radar spoke must be a path");
            };
            assert_eq!(
                spoke.path.commands.first(),
                Some(&PathCommand::MoveTo(center))
            );
        }
        assert!(!annotations.gridlines.is_empty());
        for gridline in &annotations.gridlines {
            let PositionedElement::Path(gridline) = gridline else {
                panic!("radar gridline must be a path");
            };
            assert_eq!(gridline.path.commands.last(), Some(&PathCommand::Close));
            let radii: Vec<_> = gridline
                .path
                .commands
                .iter()
                .filter_map(|command| match command {
                    PathCommand::MoveTo(point) | PathCommand::LineTo(point) => {
                        Some((point.x - center.x).hypot(point.y - center.y))
                    }
                    _ => None,
                })
                .collect();
            assert_eq!(radii.len(), 3);
            assert!(
                radii
                    .windows(2)
                    .all(|pair| (pair[0] - pair[1]).abs() < 1.0e-9)
            );
        }
        let text: Vec<_> = annotations
            .labels
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(text.contains(&"North"));
        assert!(text.contains(&"West"));
    }

    #[test]
    fn radar_tick_label_positions_are_distinct() {
        let radar_plot = format!(
            r#"<q:radarChart><q:radarStyle val="marker"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            plot_series(0)
        );
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&radar_plot).as_bytes()).unwrap();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let axes = chart.chart.plot_area.axes().unwrap();
        let bounds = super::geometry_plot_bounds(chart_bounds()).unwrap();
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");

        let category_axis = axes
            .iter()
            .find(|axis| axis.kind == AxisKind::Category)
            .unwrap();
        for (position, expected) in [
            (TickLabelPosition::High, Point { x: 108.0, y: 0.0 }),
            (TickLabelPosition::Low, Point { x: 108.0, y: 25.0 }),
            (TickLabelPosition::NextTo, Point { x: 108.0, y: 5.0 }),
        ] {
            let mut axis = category_axis.clone();
            axis.tick_label_position = position;
            let annotations = super::render_axes_and_labels(
                plot,
                &[axis],
                bounds,
                DispBlanksAs::Gap,
                &mut fonts,
                super::AxisAnnotationMode::Shared,
            )
            .unwrap();
            let north = annotations
                .labels
                .iter()
                .find_map(|element| match element {
                    PositionedElement::Text(run) if run.text == "North" => Some(run),
                    _ => None,
                })
                .unwrap();
            assert_point_near(north.origin, expected);
        }
        let mut hidden_category = category_axis.clone();
        hidden_category.tick_label_position = TickLabelPosition::None;
        let annotations = super::render_axes_and_labels(
            plot,
            &[hidden_category],
            bounds,
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        assert!(annotations.labels.is_empty());

        let narrow_bounds = Rect {
            x: 36.0,
            y: 12.0,
            width: 24.0,
            height: 100.0,
        };
        let narrow_center = Point { x: 48.0, y: 62.0 };
        assert_eq!(
            super::radar_category_label_origin(
                narrow_bounds,
                narrow_center,
                12.0,
                1,
                4,
                TickLabelPosition::High,
            ),
            Some(Point { x: 72.0, y: 65.0 })
        );
        assert_eq!(
            super::radar_category_label_origin(
                narrow_bounds,
                narrow_center,
                12.0,
                1,
                4,
                TickLabelPosition::NextTo,
            ),
            Some(Point { x: 66.0, y: 65.0 })
        );

        let value_axis = axes
            .iter()
            .find(|axis| axis.kind == AxisKind::Value)
            .unwrap();
        for (position, expected) in [
            (TickLabelPosition::High, Point { x: 166.0, y: 65.0 }),
            (TickLabelPosition::Low, Point { x: 32.0, y: 65.0 }),
            (TickLabelPosition::NextTo, Point { x: 116.0, y: 65.0 }),
        ] {
            let mut axis = value_axis.clone();
            axis.tick_label_position = position;
            let annotations = super::render_axes_and_labels(
                plot,
                &[axis],
                bounds,
                DispBlanksAs::Gap,
                &mut fonts,
                super::AxisAnnotationMode::Shared,
            )
            .unwrap();
            let zero = annotations
                .labels
                .iter()
                .find_map(|element| match element {
                    PositionedElement::Text(run) if run.text == "0" => Some(run),
                    _ => None,
                })
                .unwrap();
            assert_point_near(zero.origin, expected);
        }
        let mut hidden_value = value_axis.clone();
        hidden_value.tick_label_position = TickLabelPosition::None;
        let annotations = super::render_axes_and_labels(
            plot,
            &[hidden_value],
            bounds,
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        assert!(annotations.labels.is_empty());
    }

    #[test]
    fn radar_negative_and_mixed_sign_domains_preserve_values() {
        let radar_plot = format!(
            r#"<q:radarChart><q:radarStyle val="standard"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            plot_series(0)
        );
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&radar_plot).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Radar { series, .. } = plot else {
            panic!("expected radar plot");
        };
        series[0].values.values = vec![-10.0, -5.0];
        let points =
            super::radar_series_points(series, chart_bounds(), super::GeometryOptions::default())
                .unwrap();
        assert_eq!(points[0][0], (0, Point { x: 100.0, y: 70.0 }));
        assert_eq!(points[0][1], (1, Point { x: 100.0, y: 105.0 }));

        series[0].values.values = vec![-5.0, 10.0];
        let options = super::GeometryOptions {
            value: Some(super::AxisMapping {
                domain: Domain {
                    min: -10.0,
                    max: 10.0,
                },
                orientation: Orientation::MinMax,
                log_base: None,
            }),
            ..super::GeometryOptions::default()
        };
        let points = super::radar_series_points(series, chart_bounds(), options).unwrap();
        assert_eq!(points[0][0], (0, Point { x: 100.0, y: 52.5 }));
        assert_eq!(points[0][1], (1, Point { x: 100.0, y: 140.0 }));
    }

    #[test]
    fn radar_explicit_bounds_suppress_out_of_range_points_and_labels() {
        let radar_plot = format!(
            r#"<q:radarChart><q:radarStyle val="marker"/>{}<q:dLbls><q:showVal val="1"/></q:dLbls><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            plot_series(0)
        );
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&radar_plot).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Radar { series, .. } = plot else {
            panic!("expected radar plot");
        };
        series[0].values.values = vec![25.0, 75.0];
        let options = super::GeometryOptions {
            value: Some(super::AxisMapping {
                domain: Domain {
                    min: 50.0,
                    max: 100.0,
                },
                orientation: Orientation::MinMax,
                log_base: None,
            }),
            ..super::GeometryOptions::default()
        };
        let points = super::radar_series_points(series, chart_bounds(), options).unwrap();
        assert_eq!(points[0], vec![(1, Point { x: 100.0, y: 105.0 })]);
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, options).unwrap();
        assert_eq!(anchors.keys().copied().collect::<Vec<_>>(), vec![(0, 1)]);

        let Plot::Radar { series, .. } = plot else {
            panic!("expected radar plot");
        };
        series[0].values.values = vec![75.0, 125.0];
        let reversed = super::GeometryOptions {
            value: Some(super::AxisMapping {
                domain: Domain {
                    min: 50.0,
                    max: 100.0,
                },
                orientation: Orientation::MaxMin,
                log_base: None,
            }),
            ..super::GeometryOptions::default()
        };
        let points = super::radar_series_points(series, chart_bounds(), reversed).unwrap();
        assert_eq!(points[0], vec![(0, Point { x: 100.0, y: 35.0 })]);
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, reversed).unwrap();
        assert_eq!(anchors.keys().copied().collect::<Vec<_>>(), vec![(0, 0)]);

        let value_axis = chart
            .chart
            .plot_area
            .axes
            .iter_mut()
            .find(|axis| axis.kind == AxisKind::Value)
            .unwrap();
        value_axis.scaling.minimum = Some(50.0);
        value_axis.scaling.maximum = Some(100.0);
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Radar { series, .. } = plot else {
            panic!("expected radar plot");
        };
        series[0].values.values = vec![25.0, 25.0];
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let rendered = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        assert!(rendered.children.iter().any(|element| matches!(
            element,
            PositionedElement::Group(group) if group.clip.is_some() && group.children.is_empty()
        )));
        assert!(
            rendered
                .children
                .iter()
                .any(|element| matches!(element, PositionedElement::Path(_)))
        );
        assert!(!rendered.children.iter().any(|element| matches!(
            element,
            PositionedElement::Text(run) if run.text == "25"
        )));
    }

    #[test]
    fn inside_and_outside_label_positions_follow_family_geometry() {
        let mut horizontal =
            CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut horizontal.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { direction, .. } = plot else {
            panic!("expected bar plot");
        };
        *direction = BarDirection::Bar;
        let anchors = super::plot_label_anchors(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
        )
        .unwrap();
        let anchor = anchors[&(0, 0)];
        assert_point_near(
            anchor.origin(Some(DataLabelPosition::InsideBase)),
            Point { x: 5.0, y: 35.0 },
        );
        assert_point_near(
            anchor.origin(Some(DataLabelPosition::InsideEnd)),
            Point { x: 95.0, y: 35.0 },
        );
        assert_point_near(
            anchor.origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 105.0, y: 35.0 },
        );

        let mut negative =
            CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut negative.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![-1.0, -2.0];
        let anchors = super::plot_label_anchors(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
        )
        .unwrap();
        assert_point_near(
            anchors[&(0, 0)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 50.0, y: 75.0 },
        );
        let reversed = super::GeometryOptions {
            value: Some(super::AxisMapping {
                domain: Domain {
                    min: -2.0,
                    max: 0.0,
                },
                orientation: Orientation::MaxMin,
                log_base: None,
            }),
            ..super::GeometryOptions::default()
        };
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, reversed).unwrap();
        assert_point_near(
            anchors[&(0, 0)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 50.0, y: 65.0 },
        );

        let pie = CT_ChartSpace::from_xml(
            chart_with_optional_axes(
                &remaining_plot_fixtures()
                    .into_iter()
                    .find(|(kind, _, _)| *kind == "pieChart")
                    .unwrap()
                    .1,
                false,
            )
            .as_bytes(),
        )
        .unwrap();
        let Plot::Pie { series, .. } = &pie.chart.plot_area.plots().unwrap()[0] else {
            panic!("expected pie plot");
        };
        let pie_slice = &super::pie_slices(30, None, series, chart_bounds()).unwrap()[0];
        assert_point_near(
            super::LabelAnchor::segment(pie_slice.anchor, pie_slice.base, pie_slice.end)
                .origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 175.0, y: 70.0 },
        );
        let doughnut_slice = &super::pie_slices(30, Some(60), series, chart_bounds()).unwrap()[0];
        assert_point_near(
            super::LabelAnchor::segment(
                doughnut_slice.anchor,
                doughnut_slice.base,
                doughnut_slice.end,
            )
            .origin(Some(DataLabelPosition::InsideBase)),
            Point { x: 147.0, y: 70.0 },
        );

        let short = super::LabelAnchor::segment(
            Point { x: 2.0, y: 0.0 },
            Point { x: 0.0, y: 0.0 },
            Point { x: 4.0, y: 0.0 },
        );
        assert_eq!(
            short.origin(Some(DataLabelPosition::InsideBase)),
            Point { x: 2.0, y: 0.0 }
        );
        assert_eq!(
            short.origin(Some(DataLabelPosition::InsideEnd)),
            Point { x: 2.0, y: 0.0 }
        );
        let thin_bounds = Rect {
            x: 0.0,
            y: 0.0,
            width: 80.0,
            height: 80.0,
        };
        let thin = &super::pie_slices(30, Some(90), series, thin_bounds).unwrap()[0];
        let thin = super::LabelAnchor::segment(thin.anchor, thin.base, thin.end);
        assert_point_near(
            thin.origin(Some(DataLabelPosition::InsideBase)),
            Point { x: 78.0, y: 40.0 },
        );
        assert_point_near(
            thin.origin(Some(DataLabelPosition::InsideEnd)),
            Point { x: 78.0, y: 40.0 },
        );
    }

    #[test]
    fn degenerate_bar_and_radar_anchors_preserve_family_direction() {
        let mut bars = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut bars.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![80.0, 125.0];
        for (direction, orientation, boundary, outside) in [
            (
                BarDirection::Column,
                Orientation::MinMax,
                Point { x: 50.0, y: 140.0 },
                Point { x: 50.0, y: 135.0 },
            ),
            (
                BarDirection::Column,
                Orientation::MaxMin,
                Point { x: 50.0, y: 0.0 },
                Point { x: 50.0, y: 5.0 },
            ),
            (
                BarDirection::Bar,
                Orientation::MinMax,
                Point { x: 0.0, y: 35.0 },
                Point { x: 5.0, y: 35.0 },
            ),
            (
                BarDirection::Bar,
                Orientation::MaxMin,
                Point { x: 200.0, y: 35.0 },
                Point { x: 195.0, y: 35.0 },
            ),
        ] {
            let Plot::Bar {
                direction: plot_direction,
                ..
            } = plot
            else {
                panic!("expected bar plot");
            };
            *plot_direction = direction;
            let options = super::GeometryOptions {
                value: Some(super::AxisMapping {
                    domain: Domain {
                        min: 80.0,
                        max: 100.0,
                    },
                    orientation,
                    log_base: None,
                }),
                ..super::GeometryOptions::default()
            };
            let anchors =
                super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, options)
                    .unwrap();
            let anchor = anchors[&(0, 0)];
            assert_point_near(anchor.center, boundary);
            assert_point_near(anchor.base, boundary);
            assert_point_near(anchor.end, boundary);
            assert_point_near(anchor.origin(Some(DataLabelPosition::InsideBase)), boundary);
            assert_point_near(anchor.origin(Some(DataLabelPosition::InsideEnd)), boundary);
            assert_point_near(anchor.origin(Some(DataLabelPosition::OutsideEnd)), outside);
        }

        let radar_plot = format!(
            r#"<q:radarChart><q:radarStyle val="standard"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:radarChart>"#,
            plot_series(0)
        );
        let mut radar = CT_ChartSpace::from_xml(chart_with_plot(&radar_plot).as_bytes()).unwrap();
        let plot = &mut radar.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Radar { series, .. } = plot else {
            panic!("expected radar plot");
        };
        series[0].values.values = vec![0.0, 0.0, 0.0, 0.0];
        let anchors = super::plot_label_anchors(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
        )
        .unwrap();
        let center = Point { x: 100.0, y: 70.0 };
        for logical_index in 0..4 {
            assert_point_near(
                anchors[&(0, logical_index)].origin(Some(DataLabelPosition::InsideBase)),
                center,
            );
            assert_point_near(
                anchors[&(0, logical_index)].origin(Some(DataLabelPosition::InsideEnd)),
                center,
            );
        }
        assert_point_near(
            anchors[&(0, 0)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 100.0, y: 65.0 },
        );
        assert_point_near(
            anchors[&(0, 1)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 105.0, y: 70.0 },
        );
        assert_point_near(
            anchors[&(0, 2)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 100.0, y: 75.0 },
        );
        assert_point_near(
            anchors[&(0, 3)].origin(Some(DataLabelPosition::OutsideEnd)),
            Point { x: 95.0, y: 70.0 },
        );
    }

    #[test]
    fn labels_outside_explicit_axis_bounds_are_suppressed() {
        let mut chart =
            CT_ChartSpace::from_xml(chart_with_plot(&line_plot("")).as_bytes()).unwrap();
        {
            let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
            let Plot::Line { series, .. } = plot else {
                panic!("expected line plot");
            };
            series[0].values.values = vec![25.0, 75.0];
        }
        let value_axis = chart
            .chart
            .plot_area
            .axes
            .iter_mut()
            .find(|axis| axis.kind == AxisKind::Value)
            .unwrap();
        value_axis.scaling.minimum = Some(50.0);
        value_axis.scaling.maximum = Some(100.0);
        value_axis.scaling.orientation = Orientation::MaxMin;
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let axes = chart.chart.plot_area.axes().unwrap();
        let options = super::geometry_options(plot, &axes, DispBlanksAs::Gap).unwrap();
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, options).unwrap();
        assert!(!anchors.contains_key(&(0, 0)));
        assert_point_near(anchors[&(0, 1)].center, Point { x: 150.0, y: 70.0 });

        let mut bars = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut bars.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![90.0, 125.0];
        let options = super::GeometryOptions {
            value: Some(super::AxisMapping {
                domain: Domain {
                    min: 80.0,
                    max: 100.0,
                },
                orientation: Orientation::MinMax,
                log_base: None,
            }),
            ..super::GeometryOptions::default()
        };
        let anchors =
            super::plot_label_anchors(plot, chart_bounds(), DispBlanksAs::Gap, options).unwrap();
        assert_eq!(anchors.keys().copied().collect::<Vec<_>>(), vec![(0, 0)]);
        assert_point_near(anchors[&(0, 0)].base, Point { x: 50.0, y: 140.0 });
        assert_point_near(anchors[&(0, 0)].end, Point { x: 50.0, y: 70.0 });
        assert_point_near(anchors[&(0, 0)].center, Point { x: 50.0, y: 105.0 });
        assert_point_near(
            anchors[&(0, 0)].origin(Some(DataLabelPosition::InsideBase)),
            Point { x: 50.0, y: 135.0 },
        );
    }

    #[test]
    fn zero_bars_render_and_emit_requested_value_labels() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![0.0, 0.0];
        let geometry = render_geometry(&chart.chart, chart_bounds()).unwrap();
        assert_eq!(path_commands(&geometry).len(), 2);
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let mut labels = Vec::new();
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut labels,
        )
        .unwrap();
        let text: Vec<_> = labels
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(text, vec!["0", "0"]);
    }

    #[test]
    fn word_explicit_column_plot_uses_measured_axes_and_a_default_chart_frame() {
        let plot = bar_plot("").replace("<q:dLbls><q:showVal val=\"1\"/></q:dLbls>", "");
        let automatic = chart_with_plot(&plot);
        let source = automatic
            .replace(
                r#"<q:scaling/><q:axPos val="l"/>"#,
                r#"<q:scaling><q:max val="10"/><q:min val="0"/></q:scaling><q:axPos val="l"/>"#,
            )
            .replace("</q:valAx>", r#"<q:majorUnit val="5"/></q:valAx>"#);
        let chart = CT_ChartSpace::from_xml(source.as_bytes()).unwrap();
        let bounds = Rect {
            x: 0.0,
            y: 0.0,
            width: 140.0,
            height: 90.0,
        };
        let mut theme = CT_OfficeStyleSheet::office_default();
        theme.theme_elements.font_scheme.minor_font.latin.typeface = "Carlito".to_owned();
        let colors = ColorMap::default();
        let mut fonts = FontManager::new_deterministic().unwrap();
        let clip = |group: &oxml_layout::GroupElement| {
            group
                .children
                .iter()
                .find_map(|element| {
                    if let PositionedElement::Group(group) = element {
                        return group.clip.as_ref().and_then(|path| path.bounds());
                    }
                    None
                })
                .unwrap()
        };
        let word = super::render_word_chart(&chart, bounds, &theme, &colors, &mut fonts).unwrap();
        let plot = clip(&word);
        // Native vector control of the 140-by-90 point default-font chart.
        for (actual, expected) in [
            (plot.x, 25.92),
            (plot.y, 11.10),
            (plot.x + plot.width, 129.0),
            (plot.y + plot.height, 64.95),
        ] {
            assert!((actual - expected).abs() <= 1.0, "{plot:?}");
        }
        assert!(matches!(
            word.children.first(),
            Some(PositionedElement::FilledRect { rect, color }) if *rect == bounds && *color == Color::WHITE
        ));
        assert!(matches!(
            word.children.last(),
            Some(PositionedElement::Path(path)) if path.path.bounds() == Some(bounds)
                && path.stroke.as_ref().is_some_and(|stroke| {
                    stroke.width == 1.0 && stroke.paint == Paint::Solid(Color::from_hex("898989"))
                })
        ));
        let font_labels: Vec<_> = word
            .children
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run),
                _ => None,
            })
            .collect();
        assert_eq!(font_labels.len(), 5);
        assert!(font_labels.iter().all(|label| label.font_size == 10.0));
        let legacy = super::geometry_plot_bounds(bounds).unwrap();
        assert_eq!(
            clip(
                &render_chart_with_theme(&chart.chart, bounds, &theme, &colors, &mut fonts)
                    .unwrap()
            ),
            legacy
        );

        let mut previous_theme = theme.clone();
        previous_theme
            .theme_elements
            .font_scheme
            .minor_font
            .latin
            .typeface = "Arial".to_owned();
        // Word's style wrapper appears immediately after roundedCorners.
        let word_style = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>"#;
        let rounded = r#"<q:roundedCorners val="0"/>"#;
        let normal_metadata = source
            .replace(
                "<q:chart>",
                &format!("{rounded}<!--chart space--><q:chart>"),
            )
            .replace(
                "</q:chart>",
                "</q:chart>
<?retained layout?><q:externalData r:id=\"rId0\"><q:autoUpdate val=\"0\"/></q:externalData>",
            );
        let wrapped_style = normal_metadata.replace(rounded, &format!("{rounded}{word_style}"));
        let parsed = CT_ChartSpace::from_xml(normal_metadata.as_bytes()).unwrap();
        let with_metadata =
            super::render_word_chart(&parsed, bounds, &theme, &colors, &mut fonts).unwrap();
        assert_eq!(word, with_metadata);
        let parsed = CT_ChartSpace::from_xml(wrapped_style.as_bytes()).unwrap();
        let previous =
            super::render_word_chart(&parsed, bounds, &previous_theme, &colors, &mut fonts)
                .unwrap();
        let rendering =
            super::render_word_chart(&parsed, bounds, &theme, &colors, &mut fonts).unwrap();
        assert_eq!(rendering, previous);
        assert_eq!(clip(&rendering), legacy);
        assert!(
            parsed
                .to_xml()
                .unwrap()
                .windows(word_style.len())
                .any(|raw| raw == word_style.as_bytes())
        );

        let upper_off_grid = source.replace(r#"<q:max val="10"/>"#, r#"<q:max val="11"/>"#);
        for source in [
            automatic,
            source.replace(
                "<q:plotArea>",
                "<q:plotArea><q:layout><q:manualLayout/></q:layout>",
            ),
            source.replace(r#"<q:min val="0"/>"#, r#"<q:min val="1.5"/>"#),
            upper_off_grid.clone(),
            normal_metadata.replace(rounded, &format!("{rounded}{rounded}")),
            normal_metadata.replace(r#"<q:autoUpdate val="0"/>"#, r#"<q:autoUpdate val="1"/>"#),
            normal_metadata.replace(r#"<q:autoUpdate val="0"/>"#, r#"<q:autoUpdate val="0"/><x:appearance/>"#),
            normal_metadata.replace("</q:chart>", "</q:chart><x:appearance/>"),
            source.replace("<q:plotArea>", "<q:view3D/><q:plotArea>"),
            source.replace("<q:chart>", r#"<q:style val="2"/><q:chart>"#),
            source.replace("<q:chart>", r#"<q:clrMapOvr bg1="lt2" tx1="dk2" bg2="lt1" tx2="dk1" accent1="accent2" accent2="accent1" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><q:chart>"#),
            source.replace("</q:valAx>", r#"<q:crossBetween val="midCat"/></q:valAx>"#),
            source.replace("</q:catAx>", r#"<q:tickLblSkip val="2"/></q:catAx>"#),
            source.replace("</q:catAx>", r#"<q:lblOffset val="200"/></q:catAx>"#),
            source.replace("</q:valAx>", r#"<q:crossesAt val="2"/></q:valAx>"#),
            source.replace("</q:valAx>", r#"<q:dispUnits><q:builtInUnit val="thousands"/></q:dispUnits></q:valAx>"#),
            source.replace("</q:catAx>", r#"<q:txPr><a:bodyPr rot="600000"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1300"><a:latin typeface="Carlito"/></a:defRPr></a:pPr><a:endParaRPr/></a:p></q:txPr></q:catAx>"#),
            source.replace("<q:cat>", r#"<q:dLbls><q:showVal val="1"/></q:dLbls><q:cat>"#),
        ] {
            let parsed = CT_ChartSpace::from_xml(source.as_bytes()).unwrap();
            let word =
                super::render_word_chart(&parsed, bounds, &theme, &colors, &mut fonts).unwrap();
            assert_eq!(clip(&word), legacy);
            let previous = super::render_word_chart(
                &parsed, bounds, &previous_theme, &colors, &mut fonts,
            ).unwrap();
            assert_eq!(word, previous);
            assert!(!matches!(
                word.children.first(),
                Some(PositionedElement::FilledRect { .. })
            ));
        }
        let chart_off_grid = CT_ChartSpace::from_xml(upper_off_grid.as_bytes()).unwrap();
        let word =
            super::render_word_chart(&chart_off_grid, bounds, &theme, &colors, &mut fonts).unwrap();
        let labels: Vec<_> = word
            .children
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) if run.text.parse::<f64>().is_ok() => {
                    Some(run.text.as_str())
                }
                _ => None,
            })
            .collect();
        assert_eq!(labels, ["0", "5", "10"]);

        let font_source = source.replace(
            "</q:valAx>",
            r#"<q:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1300"><a:latin typeface="Carlito"/></a:defRPr></a:pPr><a:endParaRPr/></a:p></q:txPr><q:crossBetween val="between"/></q:valAx>"#,
        );
        let font_chart = CT_ChartSpace::from_xml(font_source.as_bytes()).unwrap();
        let word =
            super::render_word_chart(&font_chart, bounds, &theme, &colors, &mut fonts).unwrap();
        let font_plot = clip(&word);
        assert!(font_plot.x > plot.x && font_plot.y > plot.y);
        assert_eq!(font_plot.y + font_plot.height, plot.y + plot.height);

        let mut styled = chart.clone();
        styled.sp_pr = Some(CT_ShapeProperties::from_xml_with_inherited_namespaces(
            br#"<a:spPr><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="CC2266"/></a:solidFill></a:ln></a:spPr>"#,
            &[("a".to_owned(), A_NS.to_owned())],
        ).unwrap());
        let word = super::render_word_chart(&styled, bounds, &theme, &colors, &mut fonts).unwrap();
        assert_eq!(clip(&word), plot);
        assert!(!matches!(
            word.children.first(),
            Some(PositionedElement::FilledRect { .. })
        ));

        styled.sp_pr = Some(CT_ShapeProperties::default());
        let word = super::render_word_chart(&styled, bounds, &theme, &colors, &mut fonts).unwrap();
        assert_eq!(clip(&word), legacy);

        theme.theme_elements.font_scheme.minor_font.latin.typeface = "Arial".to_owned();
        let word = super::render_word_chart(&chart, bounds, &theme, &colors, &mut fonts).unwrap();
        assert_eq!(clip(&word), legacy);
    }

    #[test]
    fn word_explicit_major_units_share_tick_coordinates_and_preserve_the_standard_route() {
        let xml = chart_with_plot(&bar_plot("").replace("<q:showVal val=\"1\"/>", "")).replace(
            r#"<q:axPos val="l"/>"#,
            r#"<q:axPos val="l"/><q:majorGridlines/><q:majorTickMark val="out"/>"#,
        );
        let explicit = xml.replacen(
            r#"<q:scaling/><q:axPos val="l"/>"#,
            r#"<q:scaling><q:max val="9.5"/><q:min val="1.5"/></q:scaling><q:axPos val="l"/>"#,
            1,
        );
        let with_unit = |source: &str, markup: &str| {
            source.replace("</q:valAx>", &format!("{markup}</q:valAx>"))
        };
        let mut fonts = FontManager::new_deterministic().unwrap();
        let bounds = chart_bounds();
        let theme = CT_OfficeStyleSheet::office_default();
        let colors = ColorMap::default();
        let mut render_word = |chart: &CT_ChartSpace| {
            super::render_word_chart(chart, bounds, &theme, &colors, &mut fonts).unwrap()
        };
        let parsed = CT_ChartSpace::from_xml(explicit.as_bytes()).unwrap();
        let standard = render_word(&parsed);
        let markup = r#"<q:majorUnit xmlns:c="urn:producer" val="&#51;">  </q:majorUnit>"#;
        let major = CT_ChartSpace::from_xml(with_unit(&explicit, markup).as_bytes()).unwrap();
        let word = render_word(&major);
        let labels: Vec<_> = word
            .children
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) if run.text.parse::<f64>().is_ok() => {
                    Some(run.text.as_str())
                }
                _ => None,
            })
            .collect();
        assert_eq!(labels, ["1.5", "4.5", "7.5"]);
        let horizontal_lines = |stroke_width: f64| {
            word.children
                .iter()
                .filter_map(|element| {
                    let PositionedElement::Path(path) = element else {
                        return None;
                    };
                    let bounds = path.path.bounds()?;
                    (path.stroke.as_ref()?.width == stroke_width
                        && bounds.height == 0.0
                        && (stroke_width == 0.5 || bounds.width == 4.0))
                        .then_some(bounds.y)
                })
                .collect::<Vec<_>>()
        };
        let gridlines = horizontal_lines(0.5);
        assert_eq!(gridlines, horizontal_lines(1.0));
        assert_eq!(gridlines.len(), 3);
        assert!((gridlines[0] - gridlines[1] - (gridlines[1] - gridlines[2])).abs() < 1e-9);
        let marks = |group: &oxml_layout::GroupElement| {
            group
                .children
                .iter()
                .find_map(|element| match element {
                    PositionedElement::Group(marks) => Some(marks.clone()),
                    _ => None,
                })
                .unwrap()
        };
        assert_eq!(marks(&word), marks(&standard));

        for ignored in [
            r#"<x:majorUnit val="3"/>"#,
            r#"<q:majorUnit val="-3"/>"#,
            r#"<q:majorUnit val="NaN"/>"#,
            r#"<q:majorUnit val="bad"/>"#,
            r#"<q:majorUnit val="3"><x:value/></q:majorUnit>"#,
            r#"<q:majorUnit val="3"/><q:majorUnit val="4"/>"#,
            r#"<q:majorUnit val="0.00000001"/>"#,
        ] {
            let chart = CT_ChartSpace::from_xml(with_unit(&explicit, ignored).as_bytes()).unwrap();
            assert_eq!(render_word(&chart), standard, "{ignored}");
        }
        let automatic = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        let automatic_with_unit =
            CT_ChartSpace::from_xml(with_unit(&xml, markup).as_bytes()).unwrap();
        assert_eq!(render_word(&automatic), render_word(&automatic_with_unit));
        assert_eq!(
            render_chart(&major.chart, bounds, &mut fonts).unwrap(),
            standard,
            "PowerPoint uses this unchanged shared chart route",
        );
    }

    #[test]
    fn axes_gridlines_and_tick_marks_follow_model_state() {
        let chart = labelled_bar_chart();
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        let ranks: Vec<_> = group
            .children
            .iter()
            .map(|element| match element {
                PositionedElement::Group(group) => {
                    assert!(group.clip.is_some());
                    1
                }
                PositionedElement::Path(path)
                    if path
                        .stroke
                        .as_ref()
                        .is_some_and(|stroke| stroke.width == 0.5) =>
                {
                    0
                }
                PositionedElement::Path(path) if path.fill.is_some() => 4,
                PositionedElement::Path(path) => {
                    let bounds = path.path.bounds().expect("axis or tick bounds");
                    assert_eq!(path.stroke.as_ref().map(|stroke| stroke.width), Some(1.0));
                    if bounds.width > 4.0 || bounds.height > 4.0 {
                        2
                    } else {
                        3
                    }
                }
                PositionedElement::Text(_) => 5,
                _ => panic!("unexpected labelled chart element"),
            })
            .collect();
        assert!(ranks.windows(2).all(|pair| pair[0] <= pair[1]), "{ranks:?}");
        for required in 0..=5 {
            assert!(
                ranks.contains(&required),
                "missing z-order rank {required}: {ranks:?}"
            );
        }
        assert_eq!(ranks.iter().filter(|rank| **rank == 1).count(), 1);
        assert_eq!(ranks.iter().filter(|rank| **rank == 2).count(), 2);

        let mut deleted = chart.clone();
        for axis in &mut deleted.chart.plot_area.axes {
            axis.deleted = true;
        }
        let deleted_group = render_chart(&deleted.chart, chart_bounds(), &mut fonts).unwrap();
        assert_eq!(
            deleted_group
                .children
                .iter()
                .filter(|element| {
                    matches!(
                        element,
                        PositionedElement::Path(path) if path.stroke.is_some()
                    )
                })
                .count(),
            0
        );
    }

    #[test]
    fn category_ticks_cover_unlabelled_and_sparse_logical_slots() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let Plot::Bar { series, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] else {
            panic!("expected bar plot");
        };
        series[0].categories = None;
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let mut category_axis = chart
            .chart
            .plot_area
            .axes()
            .unwrap()
            .into_iter()
            .find(|axis| axis.kind == AxisKind::Category)
            .unwrap();
        category_axis.major_gridlines = Some(super::ChartLines::default());
        category_axis.major_tick_mark = TickMark::Cross;
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let annotations = super::render_axes_and_labels(
            plot,
            &[category_axis],
            chart_bounds(),
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        assert_eq!(annotations.gridlines.len(), 2);
        assert_eq!(annotations.ticks.len(), 2);
        assert!(annotations.labels.is_empty());

        let sparse_plot = format!(
            r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{}<q:gapWidth val="150"/><q:overlap val="0"/><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:barChart>"#,
            sparse_category_series()
        );
        let sparse = CT_ChartSpace::from_xml(chart_with_plot(&sparse_plot).as_bytes()).unwrap();
        let plot = &sparse.chart.plot_area.plots().unwrap()[0];
        let mut category_axis = sparse
            .chart
            .plot_area
            .axes()
            .unwrap()
            .into_iter()
            .find(|axis| axis.kind == AxisKind::Category)
            .unwrap();
        category_axis.major_gridlines = Some(super::ChartLines::default());
        category_axis.major_tick_mark = TickMark::Cross;
        let annotations = super::render_axes_and_labels(
            plot,
            &[category_axis],
            chart_bounds(),
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        assert_eq!(annotations.gridlines.len(), 3);
        assert_eq!(annotations.ticks.len(), 3);
        assert_eq!(annotations.labels.len(), 2);

        let oversized_plot = sparse_plot.replacen(
            r#"<q:ptCount val="3"/>"#,
            r#"<q:ptCount val="4294967295"/>"#,
            1,
        );
        let oversized =
            CT_ChartSpace::from_xml(chart_with_plot(&oversized_plot).as_bytes()).unwrap();
        let plot = &oversized.chart.plot_area.plots().unwrap()[0];
        let category_axis = oversized
            .chart
            .plot_area
            .axes()
            .unwrap()
            .into_iter()
            .find(|axis| axis.kind == AxisKind::Category)
            .unwrap();
        let result = super::render_axes_and_labels(
            plot,
            &[category_axis],
            chart_bounds(),
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        );
        let error = match result {
            Err(error) => error,
            Ok(_) => panic!("oversized category annotations rendered"),
        };
        assert!(
            error
                .to_string()
                .contains("logical category count 4294967295")
        );
        assert!(error.to_string().contains("exceeds 16384"));
    }

    #[test]
    fn unsupported_numeric_category_formats_return_projection_errors() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let Plot::Bar { series, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] else {
            panic!("expected bar plot");
        };
        series[0].categories = Some(AxisData::Numeric(
            NumericData::new(
                "Sheet1!$A$2:$A$3".to_owned(),
                "General".to_owned(),
                vec![1.0, 2.0],
            )
            .unwrap(),
        ));
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let mut category_axis = chart
            .chart
            .plot_area
            .axes()
            .unwrap()
            .into_iter()
            .find(|axis| axis.kind == AxisKind::Category)
            .unwrap();
        category_axis.number_format = Some(NumberFormat::new("0.00".to_owned(), false).unwrap());
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let annotations = super::render_axes_and_labels(
            plot,
            &[category_axis.clone()],
            chart_bounds(),
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        )
        .unwrap();
        let text: Vec<_> = annotations
            .labels
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(text, vec!["1.00", "2.00"]);

        category_axis.number_format = Some(NumberFormat::new("#,##0".to_owned(), false).unwrap());
        let result = super::render_axes_and_labels(
            plot,
            &[category_axis],
            chart_bounds(),
            DispBlanksAs::Gap,
            &mut fonts,
            super::AxisAnnotationMode::Shared,
        );
        let annotations = result.expect("supported grouping must draw the numeric category axis");
        let text = annotations
            .labels
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(text, ["1", "2"]);
    }

    #[test]
    fn labels_and_legend_shape_with_deterministic_fonts() {
        let chart = labelled_bar_chart();
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        let labels: Vec<_> = group
            .children
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run),
                _ => None,
            })
            .collect();
        for text in ["North", "South", "20", "Sales", "100"] {
            assert!(labels.iter().any(|run| run.text == text), "missing {text}");
        }
        let styled_tick = labels.iter().find(|run| run.text == "20").unwrap();
        assert_eq!(styled_tick.font_size, 12.0);
        assert!(styled_tick.bold);
        assert!(
            labels
                .iter()
                .all(|run| !run.glyph_ids.is_empty() && run.glyph_ids.len() == run.advances.len())
        );
    }

    #[test]
    fn labelled_chart_raster_is_deterministic() {
        let raster = || {
            let chart = labelled_bar_chart();
            let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
            let group = render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
            let layout = LayoutResult::new(
                vec![PageFrame::new(1, 200.0, 140.0, vec![PositionedElement::Group(group)]).into()],
                fonts.all_font_data(),
                None,
                Vec::new(),
            );
            oxml_pdf::render_page_to_png(&layout, 0, 72.0).unwrap()
        };
        assert_eq!(raster(), raster());
    }

    fn labelled_bar_chart() -> CT_ChartSpace {
        let series = plot_series(0)
            .replace(
                "<q:cat>",
                "<q:tx><q:strRef><q:f>Sheet1!$B$1</q:f><q:strCache><q:ptCount val=\"1\"/><q:pt idx=\"0\"><q:v>Sales</q:v></q:pt></q:strCache></q:strRef></q:tx><q:cat>",
            )
            .replace("<q:v>1</q:v>", "<q:v>0</q:v>")
            .replace("<q:v>2</q:v>", "<q:v>100</q:v>");
        let plot = format!(
            r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{series}<q:dLbls><q:numFmt formatCode="0" sourceLinked="0"/><q:showVal val="1"/></q:dLbls><q:gapWidth val="150"/><q:overlap val="0"/><q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:barChart>"#
        );
        let xml = chart_with_plot(&plot)
            .replacen(
                "<q:scaling/>",
                "<q:scaling><q:orientation val=\"minMax\"/></q:scaling>",
                1,
            )
            .replacen(
                "<q:scaling/>",
                "<q:scaling><q:max val=\"100\"/><q:min val=\"0\"/></q:scaling>",
                1,
            )
            .replace(
                "<q:axPos val=\"b\"/>",
                "<q:axPos val=\"b\"/><q:majorTickMark val=\"cross\"/>",
            )
            .replace(
                "<q:axPos val=\"l\"/>",
                "<q:axPos val=\"l\"/><q:majorGridlines/><q:numFmt formatCode=\"0\" sourceLinked=\"0\"/><q:majorTickMark val=\"out\"/><q:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"1200\" b=\"1\"><a:latin typeface=\"Carlito\"/></a:defRPr></a:pPr></a:p></q:txPr>",
            )
            .replace("</q:plotArea></q:chart>", "</q:plotArea><q:legend/></q:chart>");
        CT_ChartSpace::from_xml(xml.as_bytes()).unwrap()
    }

    fn chart_bounds() -> Rect {
        Rect {
            x: 0.0,
            y: 0.0,
            width: 200.0,
            height: 140.0,
        }
    }

    fn four_series_bar_chart() -> CT_ChartSpace {
        let series = (0..4).map(plot_series).collect::<String>();
        let plot = bar_plot("").replace(&plot_series(0), &series);
        CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap()
    }

    fn seven_series_bar_chart() -> CT_ChartSpace {
        let series = (0..7).map(plot_series).collect::<String>();
        let plot = bar_plot("").replace(&plot_series(0), &series);
        CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap()
    }

    fn path_colours(geometry: &ChartGeometry) -> Vec<Color> {
        let mut colours = geometry_children(geometry)
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Path(path) => match path
                    .fill
                    .as_ref()
                    .or_else(|| path.stroke.as_ref().map(|stroke| &stroke.paint))
                {
                    Some(Paint::Solid(colour)) => Some(*colour),
                    _ => None,
                },
                _ => None,
            })
            .collect::<Vec<_>>();
        colours.dedup_by(|left, right| left == right);
        colours
    }

    fn resolved_layout_colour(colour: oxml_drawing::color::ResolvedColor) -> Color {
        Color {
            r: f64::from(colour.red) / 255.0,
            g: f64::from(colour.green) / 255.0,
            b: f64::from(colour.blue) / 255.0,
            a: f64::from(colour.alpha) / 255.0,
        }
    }

    fn geometry_children(geometry: &ChartGeometry) -> &[PositionedElement] {
        let [PositionedElement::Group(group)] = geometry.elements.as_slice() else {
            panic!("chart geometry must contain one group");
        };
        &group.children
    }

    fn path_commands(geometry: &ChartGeometry) -> Vec<&[PathCommand]> {
        geometry_children(geometry)
            .iter()
            .map(|element| {
                let PositionedElement::Path(path) = element else {
                    panic!("chart geometry child must be a path");
                };
                path.path.commands.as_slice()
            })
            .collect()
    }

    fn path_bounds(geometry: &ChartGeometry) -> Vec<Rect> {
        geometry_children(geometry)
            .iter()
            .map(|element| {
                let PositionedElement::Path(path) = element else {
                    panic!("chart geometry child must be a path");
                };
                path.path.bounds().expect("chart path has bounds")
            })
            .collect()
    }

    fn assert_rect_near(actual: Rect, expected: Rect) {
        assert_near(actual.x, expected.x);
        assert_near(actual.y, expected.y);
        assert_near(actual.width, expected.width);
        assert_near(actual.height, expected.height);
    }

    fn assert_rects_near(actual: &[Rect], expected: &[Rect]) {
        assert_eq!(actual.len(), expected.len());
        for (actual, expected) in actual.iter().copied().zip(expected.iter().copied()) {
            assert_rect_near(actual, expected);
        }
    }

    fn assert_path_points(commands: &[PathCommand], expected: &[Point], closed: bool) {
        let points: Vec<_> = commands
            .iter()
            .filter_map(|command| match command {
                PathCommand::MoveTo(point) | PathCommand::LineTo(point) => Some(*point),
                PathCommand::Close => None,
                PathCommand::CurveTo { .. } => panic!("expected polygonal path"),
            })
            .collect();
        assert_eq!(points.len(), expected.len());
        for (actual, expected) in points.into_iter().zip(expected.iter().copied()) {
            assert_point_near(actual, expected);
        }
        assert_eq!(commands.last() == Some(&PathCommand::Close), closed);
    }

    fn assert_point_near(actual: Point, expected: Point) {
        assert_near(actual.x, expected.x);
        assert_near(actual.y, expected.y);
    }

    fn assert_near(actual: f64, expected: f64) {
        assert!(
            (actual - expected).abs() < 1e-9,
            "expected {expected}, got {actual}"
        );
    }

    #[test]
    fn remaining_v1_plots_round_trip_and_render() {
        for (kind, plot, axes) in remaining_plot_fixtures() {
            let xml = chart_with_optional_axes(&plot, axes);
            let parsed = CT_ChartSpace::from_xml(xml.as_bytes())
                .unwrap_or_else(|error| panic!("{kind}: parse failed: {error}"));
            assert_eq!(parsed.chart.plot_area.plots().unwrap().len(), 1);
            assert_eq!(
                parsed.chart.plot_area.axes().unwrap().len(),
                usize::from(axes) * 2
            );
            let written = parsed
                .to_xml()
                .unwrap_or_else(|error| panic!("{kind}: write failed: {error}"));
            assert_eq!(
                parsed,
                CT_ChartSpace::from_xml(&written)
                    .unwrap_or_else(|error| panic!("{kind}: reparse failed: {error}"))
            );
        }
        if let Some(corpus) = require_or_skip_corpus() {
            verify_remaining_plot_viewer_gate(&corpus);
        }
    }

    #[test]
    fn remaining_plot_families_write_fixed_prefixes_in_schema_order() {
        for (kind, plot, axes) in remaining_plot_fixtures() {
            let parsed =
                CT_ChartSpace::from_xml(chart_with_optional_axes(&plot, axes).as_bytes()).unwrap();
            let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(written.contains(&format!("<c:{kind}")));
            assert!(!written.contains(&format!("<q:{kind}")));
            let series = written.find("<c:ser").unwrap();
            let labels = written.find("<c:dLbls").unwrap();
            assert!(series < labels, "{kind}: series must precede labels");
            if matches!(kind, "areaChart" | "scatterChart" | "radarChart") {
                let property = match kind {
                    "areaChart" => "<c:grouping",
                    "scatterChart" => "<c:scatterStyle",
                    "radarChart" => "<c:radarStyle",
                    _ => unreachable!(),
                };
                assert!(written.find(property).unwrap() < series);
                assert!(labels < written.find("<c:axId").unwrap());
            } else {
                assert!(labels < written.find("<c:firstSliceAng").unwrap());
            }
            if kind == "doughnutChart" {
                assert!(
                    written.find("<c:firstSliceAng").unwrap()
                        < written.find("<c:holeSize").unwrap()
                );
            }
        }
    }

    #[test]
    fn scatter_series_map_numeric_categories_and_values_to_x_and_y() {
        let plot = remaining_plot_fixtures()
            .into_iter()
            .find(|(kind, _, _)| *kind == "scatterChart")
            .unwrap()
            .1;
        let mut parsed =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&plot, true).as_bytes()).unwrap();
        let standalone_series = {
            let Plot::Scatter { series, .. } = &mut parsed.chart.plot_area.plots_mut().unwrap()[0]
            else {
                panic!("expected scatter plot");
            };
            let Some(AxisData::Numeric(x_values)) = &mut series[0].categories else {
                panic!("expected numeric x values");
            };
            x_values.values[0] = 3.5;
            series[0].values.values[0] = 7.5;
            series[0].clone()
        };
        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert!(written.contains("<c:xVal>"));
        assert!(written.contains("<c:yVal>"));
        assert!(!written.contains("<c:cat>"));
        assert!(!written.contains("<c:val>"));
        assert!(written.contains("<c:v>3.5</c:v>"));
        assert!(written.contains("<c:v>7.5</c:v>"));
        let standalone = String::from_utf8(standalone_series.to_xml().unwrap()).unwrap();
        assert!(standalone.contains("<c:xVal>"));
        assert!(standalone.contains("<c:yVal>"));
        assert!(!standalone.contains("<c:cat>"));
        assert!(!standalone.contains("<c:val>"));
    }

    #[test]
    fn malformed_remaining_plots_return_errors_without_panicking() {
        let series = plot_series(0);
        let scatter = numeric_plot_series(0);
        let opaque_bubble = series.replace(
            "</q:val></q:ser>",
            "</q:val><q:bubbleSize><x:opaque/></q:bubbleSize></q:ser>",
        );
        let cases = [
            r#"<q:pieChart/>"#.to_owned(),
            format!(r#"<q:pieChart>{series}<q:firstSliceAng val="361"/></q:pieChart>"#),
            format!(
                r#"<q:pieChart>{series}<q:firstSliceAng val="1"/><q:firstSliceAng val="2"/></q:pieChart>"#
            ),
            format!(r#"<q:doughnutChart>{series}<q:holeSize val="9"/></q:doughnutChart>"#),
            format!(
                r#"<q:doughnutChart>{series}<q:holeSize val="50"/><q:holeSize val="60"/></q:doughnutChart>"#
            ),
            format!(
                r#"<q:areaChart><q:grouping val="clustered"/>{series}<q:axId val="1"/><q:axId val="2"/></q:areaChart>"#
            ),
            format!(
                r#"<q:areaChart><q:grouping val="standard"/><q:grouping val="stacked"/>{series}<q:axId val="1"/><q:axId val="2"/></q:areaChart>"#
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="dots"/>{scatter}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="marker"/><q:scatterStyle val="line"/>{scatter}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#
            ),
            format!(
                r#"<q:radarChart><q:radarStyle val="smooth"/>{series}<q:axId val="1"/><q:axId val="2"/></q:radarChart>"#
            ),
            format!(
                r#"<q:radarChart><q:radarStyle val="marker"/>{series}<q:dLbls/><q:dLbls/><q:axId val="1"/><q:axId val="2"/></q:radarChart>"#
            ),
            format!(r#"<q:pieChart>{series}<q:axId val="1"/></q:pieChart>"#),
            format!(
                r#"<q:areaChart><q:grouping val="standard"/>{series}<q:axId val="1"/></q:areaChart>"#
            ),
            r#"<q:areaChart><q:grouping val="standard"/><q:axId val="1"/><q:axId val="2"/></q:areaChart>"#.to_owned(),
            format!(
                r#"<q:areaChart><q:grouping val="standard"/>{series}<q:axId val="1"/><q:axId val="2"/><q:axId val="3"/></q:areaChart>"#
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="marker"/>{series}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="marker"/>{}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#,
                scatter
                    .replace("<q:yVal>", "<q:val>")
                    .replace("</q:yVal>", "</q:val>")
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="marker"/>{}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#,
                scatter_without_x(0)
            ),
            format!(
                r#"<q:scatterChart><q:scatterStyle val="marker"/>{}<q:axId val="1"/><q:axId val="2"/></q:scatterChart>"#,
                scatter_without_y(0)
            ),
            format!(r#"<q:pieChart>{opaque_bubble}</q:pieChart>"#),
        ];
        for plot in cases {
            let xml = chart_with_optional_axes(&plot, false);
            let result = std::panic::catch_unwind(|| CT_ChartSpace::from_xml(xml.as_bytes()));
            assert!(result.is_ok(), "parser panicked for {plot}");
            assert!(result.unwrap().is_err(), "malformed plot parsed: {plot}");
        }

        let missing_axis = format!(
            r#"<q:areaChart><q:grouping val="standard"/>{series}<q:axId val="-1884094432"/><q:axId val="7"/></q:areaChart>"#
        );
        let missing_axis =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&missing_axis, true).as_bytes())
                .unwrap_err();
        assert!(missing_axis.to_string().contains("missing axis 7"));

        let values =
            NumericData::new("S!$A$1".to_owned(), "General".to_owned(), vec![1.0]).unwrap();
        let mut bubble_series = Series::new(0, 0, values.clone());
        bubble_series.bubble_size = Some(values);
        assert!(Plot::pie(vec![bubble_series]).is_err());
    }

    #[test]
    fn unsupported_plot_families_and_children_remain_byte_preserved() {
        for raw in [
            r#"<q:pie3DChart x:keep="3d"><q:ser><x:opaque/></q:ser></q:pie3DChart>"#,
            r#"<q:ofPieChart x:keep="of"><x:opaque/></q:ofPieChart>"#,
            r#"<q:stockChart x:keep="stock"><x:opaque/></q:stockChart>"#,
            r#"<q:surfaceChart x:keep="surface"><x:opaque/></q:surfaceChart>"#,
            r#"<q:bubbleChart x:keep="bubble"><x:opaque/></q:bubbleChart>"#,
        ] {
            let parsed =
                CT_ChartSpace::from_xml(chart_with_optional_axes(raw, false).as_bytes()).unwrap();
            assert!(parsed.chart.plot_area.plots().is_err());
            let written = parsed.to_xml().unwrap();
            assert!(
                written
                    .windows(raw.len())
                    .any(|window| window == raw.as_bytes())
            );
        }

        let pie = remaining_plot_fixtures()[0].1.clone();
        let preserved = r#"<!--point--><q:dPt x:id="1"><q:explosion val="7"/><x:tail/></q:dPt>"#;
        let plot = pie.replace("<q:dLbls>", &format!("{preserved}<q:dLbls>"));
        let parsed =
            CT_ChartSpace::from_xml(chart_with_optional_axes(&plot, false).as_bytes()).unwrap();
        let written = parsed.to_xml().unwrap();
        assert!(
            written
                .windows(preserved.len())
                .any(|window| window == preserved.as_bytes())
        );

        for (kind, mut plot, axes) in [
            ("pieChart", remaining_plot_fixtures()[0].1.clone(), false),
            ("areaChart", remaining_plot_fixtures()[2].1.clone(), true),
        ] {
            plot = plot.replace(r#"<q:dLbls><q:showVal val="1"/></q:dLbls>"#, "");
            if kind == "pieChart" {
                plot = plot.replace(
                    "</q:extLst></q:pieChart>",
                    "</q:extLst><!--after-ext--></q:pieChart>",
                );
            } else {
                plot = plot.replace(
                    "</q:dropLines><q:axId",
                    "</q:dropLines><!--after-drop-lines--><q:axId",
                );
            }
            let mut parsed =
                CT_ChartSpace::from_xml(chart_with_optional_axes(&plot, axes).as_bytes()).unwrap();
            let labels =
                CT_DLbls::from_xml(format!(r#"<c:dLbls xmlns:c="{C_NS}"/>"#).as_bytes()).unwrap();
            match &mut parsed.chart.plot_area.plots_mut().unwrap()[0] {
                Plot::Pie { data_labels, .. } | Plot::Area { data_labels, .. } => {
                    *data_labels = Some(labels)
                }
                _ => panic!("expected pie or area"),
            }
            let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(
                written.find("<c:dLbls").unwrap() < written.find("<q:extLst").unwrap(),
                "{kind}: inserted labels must precede the preserved extension"
            );
            if kind == "areaChart" {
                assert!(written.find("<c:dLbls").unwrap() < written.find("<q:dropLines").unwrap());
                assert!(
                    written.find("<q:dropLines").unwrap()
                        < written.find("<!--after-drop-lines-->").unwrap()
                );
            } else {
                assert!(
                    written.find("<q:extLst").unwrap() < written.find("<!--after-ext-->").unwrap()
                );
            }
        }
    }

    #[test]
    fn every_supported_corpus_plot_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut pie_count = 0usize;
        let mut bar_count = 0usize;
        let mut line_count = 0usize;
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path)).unwrap();
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let parsed = CT_ChartSpace::from_xml(xml).unwrap();
                if let Ok(plots) = parsed.chart.plot_area.plots() {
                    for plot in plots {
                        match plot {
                            Plot::Pie { .. } => pie_count += 1,
                            Plot::Bar { .. } => bar_count += 1,
                            Plot::Line { .. } => line_count += 1,
                            _ => {}
                        }
                    }
                }
                let written = parsed.to_xml().unwrap();
                assert_eq!(parsed, CT_ChartSpace::from_xml(&written).unwrap());
            }
        }
        assert_eq!(pie_count, 1, "typed corpus pie coverage changed");
        assert_eq!(bar_count, 11, "typed corpus bar coverage changed");
        assert_eq!(line_count, 2, "typed corpus line coverage changed");
    }

    fn standalone_axis(local: &str, children: &str) -> String {
        format!(
            r#"<c:{local} xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">{children}</c:{local}>"#
        )
    }

    fn minimal_axis(local: &str, id: &str, position: &str, cross_axis: &str) -> String {
        format!(
            r#"<c:{local}><c:axId val="{id}"/><c:scaling/><c:axPos val="{position}"/><c:crossAx val="{cross_axis}"/></c:{local}>"#
        )
    }

    fn chart_with_axes(axes: &[String]) -> String {
        format!(
            r#"<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><c:chart><c:plotArea>{}</c:plotArea></c:chart></c:chartSpace>"#,
            axes.join("")
        )
    }

    #[test]
    fn data_labels_write_fixed_prefixes_in_schema_order() {
        let xml = format!(
            r#"<q:dLbls xmlns:q="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:x="urn:producer"><q:dLbl><q:idx val="0"/><x:point/></q:dLbl><q:numFmt formatCode="0.0%" sourceLinked="0"/><q:spPr><x:shape/></q:spPr><q:txPr><x:text/></q:txPr><q:dLblPos val="outEnd"/><q:showLegendKey val="1"/><q:showVal val="true"/><q:showCatName val="0"/><q:showSerName val="1"/><q:showPercent val="0"/><q:showBubbleSize val="1"/><q:separator> / </q:separator><q:leaderLines><x:line/></q:leaderLines><q:extLst><q:ext uri="labels"><x:tail/></q:ext></q:extLst></q:dLbls>"#
        );
        let parsed = CT_DLbls::from_xml(xml.as_bytes()).unwrap();
        assert_eq!(parsed.number_format.as_ref().unwrap().format_code, "0.0%");
        assert_eq!(parsed.position, Some(DataLabelPosition::OutsideEnd));
        assert_eq!(parsed.separator.as_deref(), Some(" / "));
        assert!(parsed.show_legend_key);
        assert!(parsed.show_value);
        assert!(!parsed.show_category_name);
        assert!(parsed.show_series_name);
        assert!(!parsed.show_percent);
        assert!(parsed.show_bubble_size);

        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert!(written.starts_with(&format!(
            "<c:dLbls xmlns:c=\"{C_NS}\" xmlns:a=\"{A_NS}\" xmlns:r=\"{R_NS}\""
        )));
        let mut cursor = 0usize;
        for tag in [
            "<q:dLbl",
            "<c:numFmt",
            "<q:spPr",
            "<q:txPr",
            "<c:dLblPos",
            "<c:showLegendKey",
            "<c:showVal",
            "<c:showCatName",
            "<c:showSerName",
            "<c:showPercent",
            "<c:showBubbleSize",
            "<c:separator",
            "<q:leaderLines",
            "<q:extLst",
        ] {
            let position = written[cursor..]
                .find(tag)
                .unwrap_or_else(|| panic!("missing ordered data-label tag {tag}"));
            cursor += position + tag.len();
        }
        assert_eq!(parsed, CT_DLbls::from_xml(written.as_bytes()).unwrap());
    }

    #[test]
    fn percentage_formatted_label_renders_with_correct_text() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        assert_command_version("soffice", &["--version"], LIBREOFFICE_VERSION);
        assert_command_version("pdftotext", &["-v"], PDFTOTEXT_VERSION);

        let source = corpus.join("bar-chart.pptx");
        let mut package = OpcPackage::open(&source).expect("open percentage-label source deck");
        let chart_part = "/ppt/charts/chart1.xml";
        let original_parts = package.parts.clone();
        let chart_xml = package
            .get_part(chart_part)
            .expect("bar chart part")
            .to_vec();
        let original_series = first_series_xml(&chart_xml).expect("bar chart series");
        let mut series = Series::from_xml(&original_series).expect("parse bar chart series");
        series.values.values.fill(0.25);
        let labels = CT_DLbls {
            number_format: Some(NumberFormat::new("0%".to_owned(), false).unwrap()),
            position: Some(DataLabelPosition::OutsideEnd),
            show_value: true,
            ..CT_DLbls::default()
        };
        series.data_labels = Some(labels);
        let replacement = series.to_xml().expect("serialize typed percentage labels");
        let candidate_chart = replace_once(&chart_xml, &original_series, &replacement);
        package.set_part(chart_part, candidate_chart);
        for (part, bytes) in &original_parts {
            if part == chart_part {
                assert_ne!(package.parts[part], *bytes);
            } else {
                assert_eq!(
                    package.parts[part], *bytes,
                    "unexpected changed part {part}"
                );
            }
        }

        let temp_root =
            std::env::temp_dir().join(format!("oxml-chart-f123-label-gate-{}", std::process::id()));
        let profile = std::env::temp_dir().join(format!(
            "oxml-chart-f123-label-profile-{}",
            std::process::id()
        ));
        if temp_root.exists() {
            fs::remove_dir_all(&temp_root).expect("remove stale F-123 evidence");
        }
        if profile.exists() {
            fs::remove_dir_all(&profile).expect("remove stale F-123 profile");
        }
        fs::create_dir_all(&temp_root).expect("create F-123 evidence root");
        let unbound_candidate = temp_root.join("f123-percentage-label.pptx");
        package
            .save(&unbound_candidate)
            .expect("save percentage-label candidate");
        let candidate_sha = sha256(&unbound_candidate);
        let evidence_dir = temp_root.join(&candidate_sha);
        fs::create_dir(&evidence_dir).expect("create SHA-bound evidence directory");
        let candidate = evidence_dir.join("f123-percentage-label.pptx");
        fs::rename(&unbound_candidate, &candidate).expect("bind candidate to evidence SHA");
        assert_eq!(sha256(&candidate), candidate_sha);

        let profile_argument = format!("-env:UserInstallation=file://{}", profile.display());
        let conversion = Command::new("soffice")
            .args([
                "--headless",
                &profile_argument,
                "--convert-to",
                "pdf:impress_pdf_Export",
                "--outdir",
            ])
            .arg(&evidence_dir)
            .arg(&candidate)
            .output()
            .expect("run pinned LibreOffice percentage-label gate");
        assert!(
            conversion.status.success(),
            "LibreOffice conversion failed: {}",
            String::from_utf8_lossy(&conversion.stderr)
        );
        let pdf = evidence_dir.join("f123-percentage-label.pdf");
        assert!(
            pdf.is_file(),
            "LibreOffice did not create {}",
            pdf.display()
        );
        let text_path = evidence_dir.join("f123-percentage-label.txt");
        let extraction = Command::new("pdftotext")
            .arg(&pdf)
            .arg(&text_path)
            .output()
            .expect("run pinned Poppler percentage-label extraction");
        assert!(
            extraction.status.success(),
            "pdftotext failed: {}",
            String::from_utf8_lossy(&extraction.stderr)
        );
        let extracted = fs::read_to_string(&text_path).expect("read percentage-label text");
        assert!(
            extracted.contains("25%"),
            "SHA-bound viewer text lacks 25%: {extracted:?}"
        );
        for artifact in [&candidate, &pdf, &text_path] {
            assert_eq!(
                artifact.parent(),
                Some(evidence_dir.as_path()),
                "evidence escaped candidate SHA"
            );
        }
        eprintln!("F-123 candidate/render/text evidence SHA-256 {candidate_sha}, extracted 25%");
        fs::remove_dir_all(&temp_root).expect("remove F-123 evidence");
        if profile.exists() {
            fs::remove_dir_all(&profile).expect("remove F-123 profile");
        }
    }

    #[test]
    fn common_number_formats_project_cached_values_deterministically() {
        for (code, value, expected) in [
            ("General", 0.25, "0.25"),
            ("0", 12.6, "13"),
            ("0.0", 12.64, "12.6"),
            ("0.00", -12.645, "-12.64"),
            ("0%", 0.25, "25%"),
            ("0.0%", 0.256, "25.6%"),
            ("0.00%", 0.256, "25.60%"),
        ] {
            let format = NumberFormat::new(code.to_owned(), false).unwrap();
            assert_eq!(format.format_value(value).unwrap(), expected, "{code}");
        }
    }

    #[test]
    fn malformed_data_labels_and_number_formats_return_errors_without_panicking() {
        let cases = [
            format!(
                r#"<c:dLbls xmlns:c="{C_NS}"><c:showVal val="1"/><c:showVal val="0"/></c:dLbls>"#
            ),
            format!(r#"<c:dLbls xmlns:c="{C_NS}"><c:showVal val="yes"/></c:dLbls>"#),
            format!(r#"<c:dLbls xmlns:c="{C_NS}"><c:dLblPos val="middle"/></c:dLbls>"#),
            format!(r#"<c:dLbls xmlns:c="{C_NS}"><c:numFmt sourceLinked="1"/></c:dLbls>"#),
            format!(
                r#"<c:dLbls xmlns:c="{C_NS}"><c:numFmt formatCode="0" sourceLinked="maybe"/></c:dLbls>"#
            ),
        ];
        for xml in cases {
            let result = std::panic::catch_unwind(|| CT_DLbls::from_xml(xml.as_bytes()));
            assert!(result.is_ok(), "data-label parser panicked for {xml}");
            assert!(result.unwrap().is_err(), "malformed labels parsed: {xml}");
        }

        let invalid_code = NumberFormat::new("bad\u{0}code".to_owned(), false);
        assert!(invalid_code.is_err());
        let unsupported = NumberFormat::new("yyyy-mm-dd".to_owned(), false).unwrap();
        assert!(unsupported.format_value(12.0).is_err());
        let general = NumberFormat::new("General".to_owned(), false).unwrap();
        for value in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            assert!(general.format_value(value).is_err());
        }

        let invalid_separator = CT_DLbls {
            separator: Some("bad\u{0}separator".to_owned()),
            ..CT_DLbls::default()
        };
        assert!(invalid_separator.to_xml().is_err());
    }

    #[test]
    fn data_labels_preserve_point_overrides_and_extensions_byte_for_byte() {
        let xml = format!(
            r#"<q:dLbls xmlns:q="{C_NS}" xmlns:x="urn:producer" x:keep="labels"><!--before--><q:dLbl x:keep="point"><q:idx val="0"/><q:spPr><x:shape/></q:spPr><q:txPr><x:text/></q:txPr><q:extLst><q:ext uri="point"><x:point/></q:ext></q:extLst></q:dLbl><?after-point?><q:numFmt formatCode="0%" sourceLinked="0"/><q:spPr><x:collection-shape/></q:spPr><q:txPr><x:collection-text/></q:txPr><q:showVal val="1"/><q:separator><![CDATA[ | ]]></q:separator><q:showLeaderLines val="1"/><q:leaderLines><q:spPr><x:leader-shape/></q:spPr></q:leaderLines><q:extLst><q:ext uri="collection"><x:tail/></q:ext></q:extLst><!--after--></q:dLbls>"#
        );
        let parsed = CT_DLbls::from_xml(xml.as_bytes()).unwrap();
        let written = parsed.to_xml().unwrap();
        for raw in [
            br#"<!--before-->"#.as_slice(),
            br#"<q:dLbl x:keep="point"><q:idx val="0"/><q:spPr><x:shape/></q:spPr><q:txPr><x:text/></q:txPr><q:extLst><q:ext uri="point"><x:point/></q:ext></q:extLst></q:dLbl>"#.as_slice(),
            br#"<?after-point?>"#.as_slice(),
            br#"<q:spPr><x:collection-shape/></q:spPr>"#.as_slice(),
            br#"<q:txPr><x:collection-text/></q:txPr>"#.as_slice(),
            br#"<q:showLeaderLines val="1"/>"#.as_slice(),
            br#"<q:leaderLines><q:spPr><x:leader-shape/></q:spPr></q:leaderLines>"#.as_slice(),
            br#"<q:extLst><q:ext uri="collection"><x:tail/></q:ext></q:extLst>"#.as_slice(),
            br#"<!--after-->"#.as_slice(),
        ] {
            assert!(
                written.windows(raw.len()).any(|window| window == raw),
                "preserved data-label bytes changed: {}",
                String::from_utf8_lossy(raw)
            );
        }
        assert_eq!(parsed, CT_DLbls::from_xml(&written).unwrap());
    }

    #[test]
    fn every_corpus_data_label_collection_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut label_collections = 0usize;
        let mut axis_number_formats = 0usize;
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path))
                .unwrap_or_else(|error| panic!("{path}: open failed: {error}"));
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let chart = CT_ChartSpace::from_xml(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: parse failed: {error}"));
                for series in chart.chart.plot_area.series().unwrap_or_else(|error| {
                    panic!("{path} {part}: series projection failed: {error}")
                }) {
                    if let Some(labels) = series.data_labels {
                        let written = labels.to_xml().unwrap_or_else(|error| {
                            panic!("{path} {part}: label write failed: {error}")
                        });
                        let reparsed = CT_DLbls::from_xml(&written).unwrap_or_else(|error| {
                            panic!("{path} {part}: written labels parse failed: {error}")
                        });
                        assert_eq!(labels, reparsed, "{path} {part}: labels changed");
                        label_collections += 1;
                    }
                }
                for axis in chart.chart.plot_area.axes().unwrap_or_else(|error| {
                    panic!("{path} {part}: axis projection failed: {error}")
                }) {
                    if axis.number_format.is_some() {
                        let written = axis.to_xml().unwrap_or_else(|error| {
                            panic!("{path} {part}: axis write failed: {error}")
                        });
                        let reparsed = Axis::from_xml(&written).unwrap_or_else(|error| {
                            panic!("{path} {part}: written axis parse failed: {error}")
                        });
                        assert_eq!(axis, reparsed, "{path} {part}: axis changed");
                        axis_number_formats += 1;
                    }
                }
            }
        }
        assert!(label_collections > 0, "the pinned corpus has no c:dLbls");
        assert!(
            axis_number_formats > 0,
            "the pinned corpus has no axis c:numFmt"
        );
        eprintln!(
            "ChartML data-label corpus gate checked {label_collections} collections and {axis_number_formats} axis number formats"
        );
    }

    fn full_axis(local: &str, position: &str) -> String {
        format!(
            r#"<q:{local} xmlns:q="{C_NS}" xmlns:d="{A_NS}" xmlns:r="{R_NS}" xmlns:x="urn:producer"><q:axId val="-1125255920"/><q:scaling><q:logBase val="10"/><q:orientation val="maxMin"/><q:max val="100"/><q:min val="-10"/></q:scaling><q:delete val="1"/><q:axPos val="{position}"/><q:majorGridlines><q:spPr><d:ln/></q:spPr></q:majorGridlines><q:minorGridlines/><q:title><x:title/></q:title><q:numFmt formatCode="0.0" sourceLinked="0"/><q:majorTickMark val="cross"/><q:minorTickMark val="in"/><q:tickLblPos val="high"/><q:spPr><d:solidFill><d:srgbClr val="112233"/></d:solidFill></q:spPr><q:txPr><d:bodyPr/><d:p/></q:txPr><q:crossAx val="-1004303696"/></q:{local}>"#
        )
    }

    #[test]
    fn axis_id_pairs_are_reciprocal() {
        assert_eq!(
            AxisId::new(i64::from(i32::MIN)).unwrap().value(),
            i64::from(i32::MIN)
        );
        assert_eq!(
            AxisId::new(i64::from(u32::MAX)).unwrap().value(),
            i64::from(u32::MAX)
        );
        assert!(AxisId::new(i64::from(i32::MIN) - 1).is_err());
        assert!(AxisId::new(i64::from(u32::MAX) + 1).is_err());

        let valid = chart_with_axes(&[
            minimal_axis("catAx", "-1884094432", "b", "-1884097184"),
            minimal_axis("valAx", "-1884097184", "l", "-1884094432"),
        ]);
        let axes = CT_ChartSpace::from_xml(valid.as_bytes())
            .unwrap()
            .chart
            .plot_area
            .axes()
            .unwrap();
        assert_eq!(axes.len(), 2);
        assert_eq!(axes[0].id.value(), -1_884_094_432);
        assert_eq!(axes[0].cross_axis, axes[1].id);
        assert_eq!(axes[1].cross_axis, axes[0].id);

        let invalid_sets = [
            vec![
                minimal_axis("catAx", "1", "b", "2"),
                minimal_axis("valAx", "1", "l", "2"),
            ],
            vec![minimal_axis("catAx", "1", "b", "1")],
            vec![minimal_axis("catAx", "1", "b", "2")],
            vec![
                minimal_axis("catAx", "1", "b", "2"),
                minimal_axis("valAx", "2", "l", "3"),
                minimal_axis("serAx", "3", "r", "2"),
            ],
        ];
        for axes in invalid_sets {
            let chart = CT_ChartSpace::from_xml(chart_with_axes(&axes).as_bytes()).unwrap();
            assert!(chart.chart.plot_area.axes().is_err());
        }

        let empty = CT_ChartSpace::from_xml(chart_with_axes(&[]).as_bytes()).unwrap();
        assert!(empty.chart.plot_area.axes().unwrap().is_empty());
    }

    #[test]
    fn all_axis_forms_write_fixed_prefixes_in_schema_order() {
        for (local, kind, position) in [
            ("catAx", AxisKind::Category, AxisPosition::Bottom),
            ("valAx", AxisKind::Value, AxisPosition::Left),
            ("dateAx", AxisKind::Date, AxisPosition::Top),
            ("serAx", AxisKind::Series, AxisPosition::Right),
        ] {
            let xml = full_axis(local, position.as_str());
            let parsed = Axis::from_xml(xml.as_bytes()).unwrap();
            assert_eq!(parsed.kind, kind);
            assert_eq!(parsed.id.value(), -1_125_255_920);
            assert_eq!(parsed.scaling.log_base, Some(10.0));
            assert_eq!(parsed.scaling.orientation, Orientation::MaxMin);
            assert_eq!(parsed.scaling.maximum, Some(100.0));
            assert_eq!(parsed.scaling.minimum, Some(-10.0));
            assert!(parsed.deleted);
            assert_eq!(parsed.position, position);
            assert!(parsed.major_gridlines.is_some());
            assert!(parsed.minor_gridlines.is_some());
            assert!(parsed.title.is_some());
            assert_eq!(parsed.number_format.as_ref().unwrap().format_code, "0.0");
            assert_eq!(parsed.major_tick_mark, TickMark::Cross);
            assert_eq!(parsed.minor_tick_mark, TickMark::Inside);
            assert_eq!(parsed.tick_label_position, TickLabelPosition::High);
            assert!(parsed.sp_pr.is_some());
            assert!(parsed.tx_pr.is_some());
            assert_eq!(parsed.cross_axis.value(), -1_004_303_696);

            let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(written.starts_with(&format!(
                "<c:{local} xmlns:c=\"{C_NS}\" xmlns:a=\"{A_NS}\" xmlns:r=\"{R_NS}\""
            )));
            assert!(written.contains("<c:axId val=\"-1125255920\""));
            let mut cursor = 0usize;
            for tag in [
                "<c:axId",
                "<c:scaling",
                "<c:delete",
                "<c:axPos",
                "<c:majorGridlines",
                "<c:minorGridlines",
                "<c:title",
                "<c:numFmt",
                "<c:majorTickMark",
                "<c:minorTickMark",
                "<c:tickLblPos",
                "<c:spPr",
                "<c:txPr",
                "<c:crossAx",
            ] {
                let position = written[cursor..]
                    .find(tag)
                    .unwrap_or_else(|| panic!("missing ordered axis tag {tag}"));
                cursor += position + tag.len();
            }
            assert_eq!(parsed, Axis::from_xml(written.as_bytes()).unwrap());
        }

        let mut constructed = Axis::new(
            AxisKind::Value,
            AxisId::new(1).unwrap(),
            AxisPosition::Left,
            AxisId::new(2).unwrap(),
        );
        assert_eq!(
            constructed,
            Axis::from_xml(&constructed.to_xml().unwrap()).unwrap()
        );
        constructed.kind = AxisKind::Category;
        constructed.id = AxisId::new(3).unwrap();
        constructed.cross_axis = AxisId::new(4).unwrap();
        constructed.scaling.minimum = Some(0.0);
        constructed.scaling.maximum = Some(10.0);
        let written = constructed.to_xml().unwrap();
        assert!(written.starts_with(b"<c:catAx"));
        assert_eq!(constructed, Axis::from_xml(&written).unwrap());
    }

    #[test]
    fn axis_equality_normalizes_ids_without_losing_lexical_preservation() {
        let padded = Axis::from_xml(
            standalone_axis(
                "catAx",
                "<c:axId val=\"01\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"002\"/>",
            )
            .as_bytes(),
        )
        .unwrap();
        let normalized = Axis::from_xml(
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            )
            .as_bytes(),
        )
        .unwrap();
        assert_eq!(padded, normalized);

        let preserved = String::from_utf8(padded.to_xml().unwrap()).unwrap();
        assert!(preserved.contains("<c:axId val=\"01\""));
        assert!(preserved.contains("<c:crossAx val=\"002\""));

        let mut mutated = padded;
        mutated.id = AxisId::new(3).unwrap();
        mutated.cross_axis = AxisId::new(4).unwrap();
        let rewritten = String::from_utf8(mutated.to_xml().unwrap()).unwrap();
        assert!(rewritten.contains("<c:axId val=\"3\""));
        assert!(rewritten.contains("<c:crossAx val=\"4\""));
        assert!(!rewritten.contains("val=\"01\""));
        assert!(!rewritten.contains("val=\"002\""));
    }

    #[test]
    fn malformed_axis_values_return_errors_without_panicking() {
        let cases = [
            standalone_axis(
                "catAx",
                "<c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"-2147483649\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"4294967296\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling><c:logBase val=\"1\"/></c:scaling><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling><c:max val=\"NaN\"/></c:scaling><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling><c:max val=\"1\"/><c:min val=\"2\"/></c:scaling><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling><c:orientation val=\"sideways\"/></c:scaling><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:delete val=\"yes\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"middle\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:majorTickMark val=\"near\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:tickLblPos val=\"middle\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:axId val=\"2\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:numFmt sourceLinked=\"1\"/><c:crossAx val=\"2\"/>",
            ),
            standalone_axis(
                "catAx",
                "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:numFmt formatCode=\"0\" sourceLinked=\"maybe\"/><c:crossAx val=\"2\"/>",
            ),
        ];
        for xml in cases {
            let result = std::panic::catch_unwind(|| Axis::from_xml(xml.as_bytes()));
            assert!(result.is_ok(), "axis parser panicked for {xml}");
            assert!(result.unwrap().is_err(), "malformed axis parsed: {xml}");
        }

        let mut axis = Axis::new(
            AxisKind::Value,
            AxisId::new(1).unwrap(),
            AxisPosition::Left,
            AxisId::new(2).unwrap(),
        );
        axis.scaling.maximum = Some(f64::INFINITY);
        assert!(axis.to_xml().is_err());
    }

    #[test]
    fn axes_preserve_unmodelled_children_byte_for_byte() {
        let xml = format!(
            r#"<q:catAx xmlns:q="{C_NS}" xmlns:d="{A_NS}" xmlns:x="urn:producer" x:keep="axis"><!--before--><q:axId val="-1884094432" x:keep="id"/><?after-id?><q:scaling x:keep="scaling"><!--scale--><q:orientation val="minMax"/><q:extLst><q:ext uri="scale"><x:data/></q:ext></q:extLst></q:scaling><q:axPos val="b"/><q:majorGridlines x:keep="grid"><x:grid/></q:majorGridlines><q:title><x:title/></q:title><q:crossAx val="-1884097184"/><q:crosses val="autoZero"/><q:auto val="1"><x:auto/></q:auto><q:extLst><q:ext uri="axis"><x:tail/></q:ext></q:extLst><!--after--></q:catAx>"#
        );
        let parsed = Axis::from_xml(xml.as_bytes()).unwrap();
        let mut relabelled = parsed.clone();
        relabelled.kind = AxisKind::Value;
        assert!(
            relabelled.to_xml().is_err(),
            "a parsed category axis must not retain its tail under a value-axis root"
        );
        let written = parsed.to_xml().unwrap();
        for raw in [
            br#"<!--before-->"#.as_slice(),
            br#"<?after-id?>"#.as_slice(),
            br#"<!--scale-->"#.as_slice(),
            br#"<q:extLst><q:ext uri="scale"><x:data/></q:ext></q:extLst>"#.as_slice(),
            br#"<x:grid/>"#.as_slice(),
            br#"<x:title/>"#.as_slice(),
            br#"<c:crosses val="autoZero"/>"#.as_slice(),
            br#"<q:auto val="1"><x:auto/></q:auto>"#.as_slice(),
            br#"<q:extLst><q:ext uri="axis"><x:tail/></q:ext></q:extLst>"#.as_slice(),
            br#"<!--after-->"#.as_slice(),
        ] {
            assert!(
                written.windows(raw.len()).any(|window| window == raw),
                "preserved axis bytes changed: {}",
                String::from_utf8_lossy(raw)
            );
        }
        let written = String::from_utf8(written).unwrap();
        assert!(written.starts_with("<c:catAx"));
        assert!(written.contains("x:keep=\"axis\""));
        assert!(written.contains("x:keep=\"id\""));
        assert_eq!(parsed, Axis::from_xml(written.as_bytes()).unwrap());
    }

    #[test]
    fn every_corpus_axis_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut axis_count = 0usize;
        let mut chart_parts = 0usize;
        let mut kinds = HashSet::new();
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path))
                .unwrap_or_else(|error| panic!("{path}: open failed: {error}"));
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let chart = CT_ChartSpace::from_xml(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: parse failed: {error}"));
                let axes = chart.chart.plot_area.axes().unwrap_or_else(|error| {
                    panic!("{path} {part}: axis projection failed: {error}")
                });
                for axis in axes {
                    kinds.insert(axis.kind);
                    let written = axis.to_xml().unwrap_or_else(|error| {
                        panic!("{path} {part}: axis write failed: {error}")
                    });
                    let reparsed = Axis::from_xml(&written).unwrap_or_else(|error| {
                        panic!("{path} {part}: written axis parse failed: {error}")
                    });
                    assert_eq!(axis, reparsed, "{path} {part}: axis model changed");
                    axis_count += 1;
                }
                chart_parts += 1;
            }
        }
        assert!(
            axis_count > 0,
            "the pinned corpus contained no ChartML axes"
        );
        assert!(kinds.contains(&AxisKind::Category));
        assert!(kinds.contains(&AxisKind::Value));

        for kind in ["dateAx", "serAx"] {
            let parsed = Axis::from_xml(
                standalone_axis(
                    kind,
                    "<c:axId val=\"1\"/><c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>",
                )
                .as_bytes(),
            )
            .unwrap();
            assert_eq!(parsed, Axis::from_xml(&parsed.to_xml().unwrap()).unwrap());
        }
        eprintln!(
            "ChartML axis corpus gate checked {axis_count} axes across {chart_parts} chart parts"
        );
    }

    #[test]
    fn series_formula_and_cache_are_consistent_with_one_source() {
        let values = NumericData::new(
            "'Sales 24'!$B$2:$B$4".to_owned(),
            "0.0".to_owned(),
            vec![4.25, 8.5, 17.0],
        )
        .unwrap();
        let mut series = Series::new(3, 1, values);
        series.categories = Some(AxisData::String(
            StringRef::new(
                "'Sales 24'!$A$2:$A$4".to_owned(),
                vec!["North".to_owned(), "South".to_owned(), "West".to_owned()],
            )
            .unwrap(),
        ));

        let written = String::from_utf8(series.to_xml().unwrap()).unwrap();
        assert!(written.contains("<c:f>&apos;Sales 24&apos;!$B$2:$B$4</c:f>"));
        assert!(written.contains("<c:formatCode>0.0</c:formatCode>"));
        assert_eq!(written.matches("<c:ptCount val=\"3\"").count(), 2);
        for (index, value) in ["4.25", "8.5", "17"].iter().enumerate() {
            assert!(written.contains(&format!("<c:pt idx=\"{index}\"><c:v>{value}</c:v></c:pt>")));
        }
        let reparsed = Series::from_xml(written.as_bytes()).unwrap();
        assert_eq!(reparsed.index, series.index);
        assert_eq!(reparsed.order, series.order);
        match (&reparsed.categories, &series.categories) {
            (Some(AxisData::String(left)), Some(AxisData::String(right))) => {
                assert_eq!(left.formula, right.formula);
                assert_eq!(left.values, right.values);
            }
            _ => panic!("expected string categories"),
        }
        assert_eq!(reparsed.values.formula, series.values.formula);
        assert_eq!(reparsed.values.format_code, series.values.format_code);
        assert_eq!(reparsed.values.values, series.values.values);
    }

    #[test]
    fn string_and_numeric_references_write_fixed_prefixes_in_schema_order() {
        let string_xml = br#"<q:strRef xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:strCache><q:pt idx="0"><q:v>West</q:v></q:pt><q:ptCount val="1"/></q:strCache><q:f>Sheet1!$A$2</q:f></q:strRef>"#;
        let string_ref = StringRef::from_xml(string_xml).unwrap();
        let written = String::from_utf8(string_ref.to_xml().unwrap()).unwrap();
        assert!(written.starts_with("<c:strRef xmlns:c="));
        assert!(written.find("<c:f>").unwrap() < written.find("<c:strCache>").unwrap());
        assert!(written.find("<c:ptCount").unwrap() < written.find("<c:pt idx=").unwrap());

        let numeric_xml = br#"<q:numRef xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:numCache><q:ptCount val="2"/><q:pt idx="0"><q:v>1.5</q:v></q:pt><q:pt idx="1"><q:v>2.5</q:v></q:pt><q:formatCode>0.00</q:formatCode></q:numCache><q:f>Sheet1!$B$2:$B$3</q:f></q:numRef>"#;
        let numeric = NumericData::from_xml(numeric_xml).unwrap();
        let written = String::from_utf8(numeric.to_xml().unwrap()).unwrap();
        let positions: Vec<_> = [
            "<c:f>",
            "<c:numCache>",
            "<c:formatCode>",
            "<c:ptCount",
            "<c:pt idx=",
        ]
        .iter()
        .map(|tag| written.find(tag).unwrap())
        .collect();
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        assert_eq!(numeric, NumericData::from_xml(written.as_bytes()).unwrap());
    }

    #[test]
    fn mixed_chartml_aliases_resolve_by_namespace_uri() {
        let xml = br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="4"/><q:order val="2"/><c:cat><q:strRef><c:f>Sheet1!$A$2:$A$3</c:f><q:strCache><c:ptCount val="2"/><q:pt idx="0"><c:v>North</c:v></q:pt><c:pt idx="1"><q:v>West</q:v></c:pt></q:strCache></q:strRef></c:cat><q:val><c:numRef><q:f>Sheet1!$B$2:$B$3</q:f><c:numCache><q:formatCode>0.0</q:formatCode><c:ptCount val="2"/><q:pt idx="0"><c:v>1.5</c:v></q:pt><c:pt idx="1"><q:v>2.5</q:v></c:pt></c:numCache></c:numRef></q:val></q:ser>"#;
        let parsed = Series::from_xml(xml).unwrap();
        assert_eq!(parsed.index, 4);
        assert_eq!(parsed.order, 2);
        assert_eq!(parsed.values.values, vec![1.5, 2.5]);
        assert!(matches!(parsed.categories, Some(AxisData::String(_))));
        assert_eq!(parsed, Series::from_xml(&parsed.to_xml().unwrap()).unwrap());

        let foreign = br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:x="urn:producer"><c:idx val="0"/><c:order val="0"/><c:spPr><x:solidFill><x:srgbClr val="112233"/></x:solidFill></c:spPr><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#;
        let parsed = Series::from_xml(foreign).unwrap();
        assert!(parsed.sp_pr.as_ref().unwrap().fill.is_none());
        let written = parsed.to_xml().unwrap();
        assert!(
            std::str::from_utf8(&written)
                .unwrap()
                .contains(r#"<x:solidFill><x:srgbClr val="112233"/></x:solidFill>"#)
        );
        assert_eq!(parsed, Series::from_xml(&written).unwrap());
    }

    #[test]
    fn plot_area_series_ignores_inherited_foreign_plot_aliases() {
        let xml = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:x="urn:producer"><c:chart><c:plotArea><x:barChart><x:ser><x:idx val="9"/><x:order val="9"/><x:val><x:numRef><x:f>foreign</x:f><x:numCache><x:formatCode>General</x:formatCode><x:ptCount val="0"/></x:numCache></x:numRef></x:val></x:ser></x:barChart><c:barChart><q:ser><q:idx val="1"/><q:order val="0"/><q:marker><x:data/></q:marker><q:val><q:numRef><q:f>Sheet1!$B$2</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="1"/><q:pt idx="0"><q:v>3</q:v></q:pt></q:numCache></q:numRef></q:val></q:ser></c:barChart><c:pieChart/></c:plotArea></c:chart></c:chartSpace>"#;
        let chart = CT_ChartSpace::from_xml(xml).unwrap();
        let series = chart.chart.plot_area.series().unwrap();
        assert_eq!(series.len(), 1);
        assert_eq!(series[0].index, 1);
        let written = String::from_utf8(series[0].to_xml().unwrap()).unwrap();
        assert!(
            written.contains(r#"xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart""#)
        );
        assert!(written.contains(r#"xmlns:x="urn:producer""#));
        assert!(written.contains("<q:marker><x:data/></q:marker>"));
        assert_eq!(series[0], Series::from_xml(written.as_bytes()).unwrap());

        let conflicting = br#"<q:chartSpace xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:chart><q:plotArea><q:barChart xmlns:c="urn:foreign"><q:ser><q:idx val="0"/><q:order val="0"/><q:val><q:numRef><q:f>Sheet1!$A$1</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="0"/></q:numCache></q:numRef></q:val></q:ser></q:barChart><q:pieChart/></q:plotArea></q:chart></q:chartSpace>"#;
        let chart = CT_ChartSpace::from_xml(conflicting).unwrap();
        assert!(chart.chart.plot_area.series().is_err());
    }

    #[test]
    fn malformed_series_and_cache_values_return_errors_without_panicking() {
        let cases: &[&[u8]] = &[
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:idx val="1"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f></c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1:$A$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>NaN</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="urn:producer"><c:idx val="0"/><c:order val="0"/><a:marker/><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:tx><c:v>opaque</c:v></c:tx><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:f>S!$B$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:cat><c:multiLvlStrRef/></c:cat><c:cat><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:cat><c:val><c:numRef><c:f>S!$B$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>"#,
            br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$B$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val><c:bubbleSize><c:numLit/></c:bubbleSize><c:bubbleSize><c:numRef><c:f>S!$C$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:bubbleSize></c:ser>"#,
            br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:idx val="0"/><q:order val="0"/><q:val xmlns:c="urn:producer"><q:numRef><q:f>S!$A$1</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="0"/></q:numCache></q:numRef></q:val></q:ser>"#,
            br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:idx val="0"/><q:order val="0"/><q:val><q:numRef><q:f>S!$A$1</q:f><q:numCache xmlns:c="urn:producer"><q:formatCode>General</q:formatCode><q:ptCount val="0"/></q:numCache></q:numRef></q:val></q:ser>"#,
            br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:idx val="0"/><q:order val="0"/><q:val><q:numRef><q:f>S!$A$1</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="1"/><q:pt xmlns:c="urn:producer" idx="0"><q:v>1</q:v></q:pt></q:numCache></q:numRef></q:val></q:ser>"#,
            br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:idx val="0"/><q:order val="0"/><q:val><q:numRef><q:f>S!$A$1</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount xmlns:c="urn:producer" val="0"/></q:numCache></q:numRef></q:val></q:ser>"#,
            br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:idx val="0"/><q:order val="0"/><q:val><q:numRef><q:f xmlns:c="urn:producer">S!$A$1</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="0"/></q:numCache></q:numRef></q:val></q:ser>"#,
        ];
        for xml in cases {
            let result = std::panic::catch_unwind(|| Series::from_xml(xml));
            assert!(result.is_ok(), "series parser panicked");
            assert!(
                result.unwrap().is_err(),
                "malformed series parsed: {}",
                String::from_utf8_lossy(xml)
            );
        }
        assert!(
            NumericData::new(
                "S!$A$1".to_owned(),
                "General".to_owned(),
                vec![f64::INFINITY]
            )
            .is_err()
        );
    }

    #[test]
    fn chart_text_rejects_xml_forbidden_characters_and_escapes_metacharacters() {
        assert!(StringRef::new("S!$A$1\u{1}".to_owned(), Vec::new()).is_err());
        assert!(StringRef::new("S!$A$1".to_owned(), vec!["invalid\u{1}".to_owned()]).is_err());
        assert!(
            NumericData::new("S!$A$1\u{1}".to_owned(), "General".to_owned(), Vec::new()).is_err()
        );
        assert!(
            NumericData::new("S!$A$1".to_owned(), "General\u{1}".to_owned(), Vec::new()).is_err()
        );

        let mut strings = StringRef::new("S!$A$1".to_owned(), vec!["valid".to_owned()]).unwrap();
        strings.formula = "invalid\u{1}".to_owned();
        assert!(strings.to_xml().is_err());
        strings.formula = "S!$A$1".to_owned();
        strings.values[0] = "invalid\u{1}".to_owned();
        assert!(strings.to_xml().is_err());

        let mut numbers =
            NumericData::new("S!$A$1".to_owned(), "General".to_owned(), Vec::new()).unwrap();
        numbers.formula = "invalid\u{1}".to_owned();
        assert!(numbers.to_xml().is_err());
        numbers.formula = "S!$A$1".to_owned();
        numbers.format_code = "invalid\u{1}".to_owned();
        assert!(numbers.to_xml().is_err());

        let strings =
            StringRef::new("S!$A$1&".to_owned(), vec!["North < West & East".to_owned()]).unwrap();
        let written = String::from_utf8(strings.to_xml().unwrap()).unwrap();
        assert!(written.contains("S!$A$1&amp;"));
        assert!(written.contains("North &lt; West &amp; East"));
    }

    #[test]
    fn series_preserves_unmodelled_children_byte_for_byte() {
        let xml = br#"<q:ser xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:producer" x:keep="series"><!--before--><q:idx val="0" x:keep="idx"/><x:between/><q:order val="0"/><q:tx x:keep="tx"><q:strRef x:keep="ref"><q:f x:keep="formula">S!$B$1</q:f><q:strCache x:keep="cache"><q:ptCount val="1" x:keep="count"/><!--point--><q:pt idx="0" x:keep="point"><q:v x:keep="value">Revenue</q:v></q:pt><x:cacheExt/></q:strCache></q:strRef></q:tx><q:spPr><d:noFill/><x:shapeExt/></q:spPr><q:dPt x:id="one"><q:idx val="0"/></q:dPt><q:dLbls x:id="labels"/><q:cat><q:strRef><q:f>S!$A$2:$A$3</q:f><q:strCache><q:ptCount val="2"/><q:pt idx="0"><q:v>North</q:v></q:pt><q:pt idx="1"><q:v>West</q:v></q:pt></q:strCache></q:strRef></q:cat><q:trendline x:id="trend"/><q:val><q:numRef><q:f>S!$B$2:$B$3</q:f><q:numCache><q:formatCode>0.0</q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>1.5</q:v></q:pt><q:pt idx="1"><q:v>2.5</q:v></q:pt></q:numCache></q:numRef></q:val><q:extLst><q:ext uri="keep"><x:data/></q:ext></q:extLst></q:ser>"#;
        let parsed = Series::from_xml(xml).unwrap();
        let written = parsed.to_xml().unwrap();
        for raw in [
            br#"<!--before-->"#.as_slice(),
            br#"<x:between/>"#.as_slice(),
            br#"<q:dPt x:id="one"><q:idx val="0"/></q:dPt>"#.as_slice(),
            br#"<q:trendline x:id="trend"/>"#.as_slice(),
            br#"<q:extLst><q:ext uri="keep"><x:data/></q:ext></q:extLst>"#.as_slice(),
            br#"<!--point-->"#.as_slice(),
            br#"<x:cacheExt/>"#.as_slice(),
        ] {
            assert!(
                written.windows(raw.len()).any(|window| window == raw),
                "preserved series bytes changed: {}",
                String::from_utf8_lossy(raw)
            );
        }
        let written = String::from_utf8(written.clone()).unwrap();
        assert!(written.contains(r#"x:keep="series""#));
        assert!(written.contains(r#"x:keep="formula""#));
        assert!(written.contains("<c:dLbls"));
        assert!(written.contains(r#"x:id="labels""#));
        assert!(parsed.data_labels.is_some());
        assert_eq!(parsed, Series::from_xml(written.as_bytes()).unwrap());
    }

    #[test]
    fn public_series_edits_do_not_duplicate_or_drop_preserved_payloads() {
        let opaque_xml = br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:idx val="0"/><c:order val="0"/><c:tx><c:v>opaque</c:v></c:tx><c:cat><c:multiLvlStrRef/></c:cat><c:val><c:numRef><c:f>S!$A$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val><c:bubbleSize><c:numLit/></c:bubbleSize></c:ser>"#;
        let parsed = Series::from_xml(opaque_xml).unwrap();

        let mut edited = parsed.clone();
        edited.name = Some(StringRef::new("S!$A$1".to_owned(), Vec::new()).unwrap());
        assert!(edited.to_xml().is_err());

        let mut edited = parsed.clone();
        edited.categories = Some(AxisData::Numeric(
            NumericData::new("S!$A$1".to_owned(), "General".to_owned(), Vec::new()).unwrap(),
        ));
        assert!(edited.to_xml().is_err());

        let mut edited = parsed;
        edited.bubble_size =
            Some(NumericData::new("S!$A$1".to_owned(), "General".to_owned(), Vec::new()).unwrap());
        assert!(edited.to_xml().is_err());

        let cache_xml = br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:x="urn:producer"><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1:$A$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:extLst><c:ext uri="keep"><x:data/></c:ext></c:extLst></c:numCache></c:numRef></c:val></c:ser>"#;
        let parsed = Series::from_xml(cache_xml).unwrap();
        let tail = "<c:extLst><c:ext uri=\"keep\"><x:data/></c:ext></c:extLst>";

        let mut shortened = parsed.clone();
        shortened.values.values.truncate(1);
        let written = String::from_utf8(shortened.to_xml().unwrap()).unwrap();
        assert!(!written.contains("<c:pt idx=\"1\""));
        assert!(written.find("<c:pt idx=\"0\"").unwrap() < written.find(tail).unwrap());
        assert!(Series::from_xml(written.as_bytes()).is_ok());

        let mut grown = parsed;
        grown.values.values.push(3.0);
        let written = String::from_utf8(grown.to_xml().unwrap()).unwrap();
        assert!(written.find("<c:pt idx=\"2\"").unwrap() < written.find(tail).unwrap());
        assert!(Series::from_xml(written.as_bytes()).is_ok());

        let ordered_xml = br#"<c:ser xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:idx val="0"/><c:order val="0"/><c:marker><c:symbol val="circle"/></c:marker><c:val><c:numRef><c:f>S!$B$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val><c:extLst><c:ext uri="keep"/></c:extLst></c:ser>"#;
        let mut edited = Series::from_xml(ordered_xml).unwrap();
        edited.name = Some(StringRef::new("S!$B$1".to_owned(), Vec::new()).unwrap());
        edited.sp_pr = Some(CT_ShapeProperties::from_xml(br#"<a:spPr/>"#).unwrap());
        edited.categories = Some(AxisData::String(
            StringRef::new("S!$A$1".to_owned(), Vec::new()).unwrap(),
        ));
        edited.bubble_size =
            Some(NumericData::new("S!$C$1".to_owned(), "General".to_owned(), Vec::new()).unwrap());
        let written = String::from_utf8(edited.to_xml().unwrap()).unwrap();
        let positions: Vec<_> = [
            "<c:tx>",
            "<c:spPr",
            "<c:marker>",
            "<c:cat>",
            "<c:val>",
            "<c:bubbleSize>",
            "<c:extLst>",
        ]
        .iter()
        .map(|tag| written.find(tag).unwrap())
        .collect();
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        assert!(Series::from_xml(written.as_bytes()).is_ok());
    }

    #[test]
    fn every_corpus_series_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut series_count = 0usize;
        let mut chart_parts = 0usize;
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path))
                .unwrap_or_else(|error| panic!("{path}: open failed: {error}"));
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let chart = CT_ChartSpace::from_xml(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: parse failed: {error}"));
                let parsed_series =
                    chart.chart.plot_area.series().unwrap_or_else(|error| {
                        panic!("{path} {part}: series parse failed: {error}")
                    });
                for series in parsed_series {
                    let written = series.to_xml().unwrap_or_else(|error| {
                        panic!("{path} {part}: series write failed: {error}")
                    });
                    let reparsed = Series::from_xml(&written).unwrap_or_else(|error| {
                        panic!("{path} {part}: written series parse failed: {error}")
                    });
                    assert_eq!(series, reparsed, "{path} {part}: series model changed");
                    series_count += 1;
                }
                chart_parts += 1;
            }
        }
        assert!(
            series_count > 0,
            "the pinned corpus contained no supported series"
        );
        eprintln!(
            "ChartML series corpus gate checked {series_count} series across {chart_parts} chart parts"
        );
    }

    #[test]
    fn chart_space_reads_aliases_and_writes_fixed_prefixes_in_schema_order() {
        let xml = br#"<ch:chartSpace xmlns:ch="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x="urn:producer"><x:before/><ch:chart><ch:plotVisOnly val="0"/><ch:legend><x:legend/></ch:legend><ch:title><x:title/></ch:title><ch:plotArea><x:plot/></ch:plotArea><ch:dispBlanksAs val="span"/></ch:chart><ch:txPr><d:bodyPr/><d:p/></ch:txPr><ch:spPr><d:solidFill><d:srgbClr val="112233"/></d:solidFill></ch:spPr><x:after/></ch:chartSpace>"#;
        let parsed = CT_ChartSpace::from_xml(xml).unwrap();
        assert!(!parsed.chart.auto_title_deleted);
        assert!(!parsed.chart.plot_vis_only);
        assert_eq!(parsed.chart.disp_blanks_as, DispBlanksAs::Span);
        assert!(parsed.chart.title.is_some());
        assert!(parsed.chart.legend.is_some());
        assert!(parsed.sp_pr.as_ref().unwrap().fill.is_some());
        assert!(parsed.tx_pr.is_some());

        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert!(written.starts_with(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
        ));
        for tag in [
            "<c:chart>",
            "<c:title>",
            "<c:plotArea>",
            "<c:legend>",
            "<c:plotVisOnly",
            "<c:dispBlanksAs",
            "<c:spPr>",
            "<c:txPr",
        ] {
            assert!(written.contains(tag), "missing fixed-prefix tag {tag}");
        }
        let positions: Vec<_> = [
            "<c:title>",
            "<c:plotArea>",
            "<c:legend>",
            "<c:plotVisOnly",
            "<c:dispBlanksAs",
            "<c:spPr>",
            "<c:txPr",
        ]
        .iter()
        .map(|tag| written.find(tag).unwrap())
        .collect();
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        assert!(written.contains("<a:solidFill><a:srgbClr"));
        assert!(written.contains("<d:bodyPr/><d:p"));
        assert!(written.contains(&format!("xmlns:d=\"{A_NS}\"")));
        assert_eq!(parsed, CT_ChartSpace::from_xml(written.as_bytes()).unwrap());
    }

    #[test]
    fn public_core_edits_keep_preserved_children_in_their_schema_slots() {
        let xml = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:pivotFmts><c:pivotFmt/></c:pivotFmts><c:plotArea/></c:chart><c:externalData r:id="rId1"/></c:chartSpace>"#;
        let mut parsed = CT_ChartSpace::from_xml(xml).unwrap();
        parsed.chart.auto_title_deleted = true;
        parsed.sp_pr = Some(CT_ShapeProperties::from_xml(br#"<a:spPr/>"#).unwrap());
        parsed.tx_pr =
            Some(CT_TextBody::from_xml(br#"<a:txBody><a:bodyPr/><a:p/></a:txBody>"#).unwrap());
        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        let positions: Vec<_> = [
            "<c:autoTitleDeleted",
            "<c:pivotFmts>",
            "<c:plotArea",
            "<c:spPr",
            "<c:txPr",
            "<c:externalData",
        ]
        .iter()
        .map(|tag| written.find(tag).unwrap())
        .collect();
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        assert!(CT_ChartSpace::from_xml(written.as_bytes()).is_ok());
    }

    #[test]
    fn malformed_core_chart_values_return_errors_without_panicking() {
        let cases: &[&[u8]] = &[
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/><c:plotArea/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:autoTitleDeleted val="yes"/><c:plotArea/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/><c:dispBlanksAs val="empty"/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="urn:wrong"><c:chart><c:plotArea/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:x="urn:foreign"><x:chart><x:plotArea/></x:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/></c:chart><c:chart><c:plotArea/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:title/><c:title/><c:plotArea/></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/><c:plotVisOnly><c:child/></c:plotVisOnly></c:chart></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:foreign"><c:chart><c:plotArea/></c:chart><c:txPr><x:bodyPr/><a:p/></c:txPr></c:chartSpace>"#,
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:foreign"><c:chart><c:plotArea/></c:chart><c:spPr><a:solidFill><x:srgbClr val="112233"/></a:solidFill></c:spPr></c:chartSpace>"#,
        ];
        for xml in cases {
            let result = std::panic::catch_unwind(|| CT_ChartSpace::from_xml(xml));
            assert!(result.is_ok(), "ChartML parser panicked");
            assert!(
                result.unwrap().is_err(),
                "malformed ChartML parsed: {}",
                String::from_utf8_lossy(xml)
            );
        }
    }

    #[test]
    fn fx215_chart_text_adapter_preserves_qualified_and_foreign_owners() {
        for (prefix, declarations) in [
            ("d:", format!("xmlns:d=\"{A_NS}\"")),
            ("", format!("xmlns=\"{A_NS}\"")),
        ] {
            let opaque = "<x:r><x:t>foreign</x:t></x:r>";
            let xml = format!(
                "<c:chartSpace xmlns:c=\"{C_NS}\" {declarations} xmlns:x=\"urn:foreign\"><c:chart><c:plotArea/></c:chart><c:txPr><{prefix}bodyPr/><{prefix}p>{opaque}<{prefix}r><{prefix}t>owned</{prefix}t></{prefix}r></{prefix}p></c:txPr></c:chartSpace>"
            );
            let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
            let text = chart.tx_pr.as_ref().unwrap();
            assert_eq!(text.paragraphs().len(), 1);
            assert_eq!(text.paragraphs()[0].runs.len(), 1);
            let written = chart.to_xml().unwrap();
            assert!(std::str::from_utf8(&written).unwrap().contains(opaque));
            let reopened = CT_ChartSpace::from_xml(&written).unwrap();
            assert_eq!(
                reopened.tx_pr.as_ref().unwrap().paragraphs()[0].runs.len(),
                1
            );
            assert_eq!(
                text.body_properties,
                reopened.tx_pr.as_ref().unwrap().body_properties
            );
            for body in [text, reopened.tx_pr.as_ref().unwrap()] {
                let oxml_drawing::text::TextRun::Run(run) = &body.paragraphs()[0].runs[0] else {
                    panic!("qualified text must remain a regular run");
                };
                assert_eq!(run.text.value, "owned");
            }
        }
        let xml = format!(
            "<c:chartSpace xmlns:c=\"{C_NS}\" xmlns:a=\"{A_NS}\" xmlns:x=\"urn:foreign\"><c:chart><c:plotArea/></c:chart><c:txPr><a:bodyPr/><a:p><x:r><x:t>foreign</x:t></x:r></a:p></c:txPr></c:chartSpace>"
        );
        let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        assert!(
            chart.tx_pr.as_ref().unwrap().paragraphs()[0]
                .runs
                .is_empty()
        );
        let saved = chart.to_xml().unwrap();
        assert!(
            std::str::from_utf8(&saved)
                .unwrap()
                .contains("<x:r><x:t>foreign</x:t></x:r>")
        );
        assert_eq!(chart, CT_ChartSpace::from_xml(&saved).unwrap());
    }

    #[test]
    fn point_label_overrides_render_without_changing_preserved_xml() {
        let raw_overrides = r#"<q:dLbl><q:idx val="1"/><q:numFmt formatCode="0.0" sourceLinked="0"/><q:dLblPos val="r"/><q:showVal val="1"/><q:showCatName val="1"/><q:separator> / </q:separator><q:extLst><x:point/></q:extLst></q:dLbl>"#;
        let plot = bar_plot("").replace(
            r#"<q:dLbls><q:showVal val="1"/></q:dLbls>"#,
            &format!(
                r#"<q:dLbls>{raw_overrides}<q:numFmt formatCode="0" sourceLinked="0"/><q:showVal val="1"/><q:showCatName val="1"/><q:separator>, </q:separator></q:dLbls>"#
            ),
        );
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let Plot::Bar { data_labels, .. } = plot else {
            panic!("expected bar plot");
        };
        let labels = data_labels.as_ref().unwrap();
        let written = labels.to_xml().unwrap();
        assert!(
            written
                .windows(raw_overrides.len())
                .any(|window| window == raw_overrides.as_bytes())
        );
        let overrides = super::point_label_overrides(labels).unwrap();
        assert_eq!(overrides.keys().copied().collect::<Vec<_>>(), vec![1]);

        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let mut rendered = Vec::new();
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut rendered,
        )
        .unwrap();
        let labels: Vec<_> = rendered
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run),
                _ => None,
            })
            .collect();
        assert_eq!(labels.len(), 2);
        assert_eq!(labels[0].text, "North, 1");
        assert_eq!(labels[1].text, "South / 2.0");
        assert_point_near(labels[0].origin, Point { x: 50.0, y: 105.0 });
        assert_point_near(labels[1].origin, Point { x: 158.0, y: 70.0 });
        assert_eq!(
            CT_DLbls::from_xml(&written).unwrap().to_xml().unwrap(),
            written
        );
    }

    #[test]
    fn malformed_point_label_overrides_return_contextual_errors() {
        let cases = [
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:showVal val="1"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="0"/><q:idx val="1"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="point"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="0"/><q:showVal val="maybe"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="0"/><q:dLblPos val="middle"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="0"/><q:showVal val="1"/><q:dLblPos val="r"/></q:dLbl></q:dLbls>"#,
            r#"<q:dLbls xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart"><q:dLbl><q:idx val="0"/></q:dLbl><q:dLbl><q:idx val="0"/></q:dLbl></q:dLbls>"#,
        ];
        for xml in cases {
            let labels = CT_DLbls::from_xml(xml.as_bytes()).unwrap();
            let result = std::panic::catch_unwind(|| super::point_label_overrides(&labels));
            assert!(result.is_ok(), "point-label parser panicked for {xml}");
            assert!(
                result.unwrap().is_err(),
                "malformed point labels parsed: {xml}"
            );
        }

        let foreign = format!(
            r#"<q:dLbls xmlns:q="{C_NS}" xmlns:x="urn:foreign"><x:dLbl><x:idx val="0"/></x:dLbl></q:dLbls>"#
        );
        let labels = CT_DLbls::from_xml(foreign.as_bytes()).unwrap();
        assert!(super::point_label_overrides(&labels).unwrap().is_empty());
    }

    #[test]
    fn percentage_label_aggregation_rejects_nonfinite_totals() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![f64::MAX, f64::MAX];
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut Vec::new(),
        )
        .expect("value-only labels do not need a percentage total");
        let Plot::Bar { data_labels, .. } = plot else {
            panic!("expected bar plot");
        };
        data_labels.as_mut().unwrap().show_percent = true;
        let error = super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut Vec::new(),
        )
        .unwrap_err();
        assert!(error.to_string().contains("data-label percentage total"));

        let overrides = r#"<q:dLbl><q:idx val="0"/><q:showPercent val="0"/></q:dLbl><q:dLbl><q:idx val="1"/><q:showPercent val="0"/></q:dLbl>"#;
        let plot_xml = bar_plot("").replace(
            r#"<q:dLbls><q:showVal val="1"/></q:dLbls>"#,
            &format!(
                r#"<q:dLbls>{overrides}<q:showVal val="1"/><q:showPercent val="1"/></q:dLbls>"#
            ),
        );
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&plot_xml).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar { series, .. } = plot else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![f64::MAX, f64::MAX];
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut Vec::new(),
        )
        .expect("effective point overrides disable percentage aggregation");
    }

    #[test]
    fn percentage_labels_use_effective_number_format_precision() {
        let mut chart = CT_ChartSpace::from_xml(chart_with_plot(&bar_plot("")).as_bytes()).unwrap();
        let plot = &mut chart.chart.plot_area.plots_mut().unwrap()[0];
        let Plot::Bar {
            series,
            data_labels,
            ..
        } = plot
        else {
            panic!("expected bar plot");
        };
        series[0].values.values = vec![1.0, 2.0];
        let labels = data_labels.as_mut().unwrap();
        labels.show_value = false;
        labels.show_percent = true;
        labels.number_format = Some(NumberFormat::new("0.00%".to_owned(), false).unwrap());
        let mut fonts = FontManager::new_deterministic().expect("deterministic fonts");
        let mut rendered = Vec::new();
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut rendered,
        )
        .unwrap();
        let text: Vec<_> = rendered
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(text, vec!["33.33%", "66.67%"]);

        let point_override = r#"<q:dLbl><q:idx val="0"/><q:numFmt formatCode="0.00%" sourceLinked="0"/><q:showPercent val="1"/></q:dLbl>"#;
        let plot_xml = bar_plot("").replace(
            r#"<q:dLbls><q:showVal val="1"/></q:dLbls>"#,
            &format!(
                r#"<q:dLbls>{point_override}<q:numFmt formatCode="0%" sourceLinked="0"/><q:showPercent val="1"/></q:dLbls>"#
            ),
        );
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot_xml).as_bytes()).unwrap();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let mut rendered = Vec::new();
        super::render_data_labels(
            plot,
            chart_bounds(),
            DispBlanksAs::Gap,
            super::GeometryOptions::default(),
            &mut fonts,
            &mut rendered,
        )
        .unwrap();
        let text: Vec<_> = rendered
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(text, vec!["33.33%", "67%"]);
    }

    #[test]
    fn core_chart_shells_preserve_unmodelled_children_byte_for_byte() {
        let preserved = [
            br#"<x:root x:id="1"><x:nested>one &amp; two</x:nested><!--root--></x:root>"#
                .as_slice(),
            br#"<x:title x:id="2"><x:nested><![CDATA[title]]></x:nested></x:title>"#.as_slice(),
            br#"<x:plot x:id="3"><x:nested>plot</x:nested></x:plot>"#.as_slice(),
            br#"<x:legend x:id="4"><x:nested>legend</x:nested></x:legend>"#.as_slice(),
            br#"<x:extension x:id="5"><x:nested>extension</x:nested></x:extension>"#.as_slice(),
            br#"<!--space-comment-->"#.as_slice(),
            br#"<?space processing?>"#.as_slice(),
            br#"<!--chart-comment-->"#.as_slice(),
            br#"<?title processing?>"#.as_slice(),
            br#"<!--flag-comment-->"#.as_slice(),
            br#"<?flag processing?>"#.as_slice(),
            br#"<x:producerShape/>"#.as_slice(),
            br#"<x:producerText/>"#.as_slice(),
        ];
        let xml = br#"<q:chartSpace xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:producer"><!--space-comment--><?space processing?><x:root x:id="1"><x:nested>one &amp; two</x:nested><!--root--></x:root><q:chart><!--chart-comment--><q:autoTitleDeleted val="0" x:keep="one &amp; two"><!--flag-comment--><?flag processing?></q:autoTitleDeleted><q:title data="keep"><?title processing?><x:title x:id="2"><x:nested><![CDATA[title]]></x:nested></x:title></q:title><q:plotArea data="keep"><x:plot x:id="3"><x:nested>plot</x:nested></x:plot></q:plotArea><q:legend data="keep"><x:legend x:id="4"><x:nested>legend</x:nested></x:legend></q:legend><x:extension x:id="5"><x:nested>extension</x:nested></x:extension></q:chart><q:spPr><x:producerShape/></q:spPr><q:txPr><a:bodyPr/><a:p><x:producerText/></a:p></q:txPr></q:chartSpace>"#;
        let parsed = CT_ChartSpace::from_xml(xml).unwrap();
        let written = parsed.to_xml().unwrap();
        for raw in preserved {
            assert!(
                written.windows(raw.len()).any(|window| window == raw),
                "preserved subtree changed: {}",
                String::from_utf8_lossy(raw)
            );
        }
        let written_text = String::from_utf8(written.clone()).unwrap();
        assert!(written_text.contains(r#"x:keep="one &amp; two""#));
        assert_eq!(parsed, CT_ChartSpace::from_xml(&written).unwrap());
    }

    #[test]
    fn every_corpus_chart_part_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut chart_parts = 0usize;
        let mut decks_with_charts = HashSet::new();
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path))
                .unwrap_or_else(|error| panic!("{path}: open failed: {error}"));
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let parsed = CT_ChartSpace::from_xml(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: parse failed: {error}"));
                let written = parsed
                    .to_xml()
                    .unwrap_or_else(|error| panic!("{path} {part}: write failed: {error}"));
                let original_preserved = preserved_chartml_regions(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: original scan failed: {error}"));
                let written_preserved = preserved_chartml_regions(&written)
                    .unwrap_or_else(|error| panic!("{path} {part}: written scan failed: {error}"));
                assert_eq!(
                    original_preserved.len(),
                    written_preserved.len(),
                    "{path} {part}: preserved ChartML region count changed"
                );
                for (index, (original, written)) in original_preserved
                    .iter()
                    .zip(&written_preserved)
                    .enumerate()
                {
                    assert_eq!(
                        original.parent_path, written.parent_path,
                        "{path} {part}: preserved region {index} parent changed"
                    );
                    assert_eq!(
                        original.boundary, written.boundary,
                        "{path} {part}: preserved region {index} boundary changed"
                    );
                    assert_eq!(
                        original.sibling_order, written.sibling_order,
                        "{path} {part}: preserved region {index} order changed"
                    );
                    assert_eq!(
                        original.xml, written.xml,
                        "{path} {part}: preserved region {index} bytes changed"
                    );
                }
                let reparsed = CT_ChartSpace::from_xml(&written)
                    .unwrap_or_else(|error| panic!("{path} {part}: written parse failed: {error}"));
                assert_eq!(parsed, reparsed, "{path} {part}: core model changed");
                chart_parts += 1;
                decks_with_charts.insert(path);
            }
        }
        assert!(
            chart_parts > 0,
            "the pinned corpus contained no chart parts"
        );
        eprintln!(
            "ChartML corpus gate checked {chart_parts} chart parts across {} decks",
            decks_with_charts.len()
        );
    }

    #[derive(Debug, Eq, PartialEq)]
    struct PreservedChartRegion {
        parent_path: Vec<Vec<u8>>,
        boundary: usize,
        sibling_order: usize,
        xml: Vec<u8>,
    }

    struct PreservationFrame {
        local_name: Vec<u8>,
        boundary: usize,
        next_sibling: usize,
    }

    fn preserved_chartml_regions(xml: &[u8]) -> Result<Vec<PreservedChartRegion>, String> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        let mut parents: Vec<PreservationFrame> = Vec::new();
        let mut preserved = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer) {
                Ok(Event::Start(element)) => {
                    let child = local_name(element.name().as_ref()).to_vec();
                    if parents.is_empty() && child == b"chartSpace" {
                        parents.push(PreservationFrame {
                            local_name: child,
                            boundary: 0,
                            next_sibling: 0,
                        });
                    } else if let Some(parent) = parents.last()
                        && is_opaque_chartml_child(&parent.local_name, &child)
                    {
                        let boundary =
                            preserved_child_boundary(&parent.local_name, &child, parent.boundary);
                        let xml = capture_element(&mut reader, &element)
                            .map_err(|error| error.to_string())?;
                        record_preserved_region(&mut parents, &mut preserved, boundary, xml);
                        advance_preservation_boundary(&mut parents, &child);
                    } else {
                        advance_preservation_boundary(&mut parents, &child);
                        if is_chartml_preservation_parent(&child) {
                            parents.push(PreservationFrame {
                                local_name: child,
                                boundary: 0,
                                next_sibling: 0,
                            });
                        } else {
                            capture_element(&mut reader, &element)
                                .map_err(|error| error.to_string())?;
                        }
                    }
                }
                Ok(Event::Empty(element)) => {
                    let name = element.name();
                    let child = local_name(name.as_ref()).to_vec();
                    if let Some(parent) = parents.last()
                        && is_opaque_chartml_child(&parent.local_name, &child)
                    {
                        let boundary =
                            preserved_child_boundary(&parent.local_name, &child, parent.boundary);
                        let xml =
                            capture_empty_element(&element).map_err(|error| error.to_string())?;
                        record_preserved_region(&mut parents, &mut preserved, boundary, xml);
                    }
                    advance_preservation_boundary(&mut parents, &child);
                }
                Ok(
                    event @ (Event::Comment(_)
                    | Event::PI(_)
                    | Event::CData(_)
                    | Event::GeneralRef(_)),
                ) if !parents.is_empty() => {
                    let boundary = parents.last().expect("preservation parent").boundary;
                    let xml = capture_event(event).map_err(|error| error.to_string())?;
                    record_preserved_region(&mut parents, &mut preserved, boundary, xml);
                }
                Ok(Event::End(_)) => {
                    parents.pop();
                }
                Ok(Event::Eof) => break,
                Ok(_) => {}
                Err(error) => return Err(error.to_string()),
            }
            buffer.clear();
        }
        Ok(preserved)
    }

    fn record_preserved_region(
        parents: &mut [PreservationFrame],
        preserved: &mut Vec<PreservedChartRegion>,
        boundary: usize,
        xml: Vec<u8>,
    ) {
        let sibling_order = parents.last().expect("preservation parent").next_sibling;
        parents
            .last_mut()
            .expect("preservation parent")
            .next_sibling += 1;
        preserved.push(PreservedChartRegion {
            parent_path: parents
                .iter()
                .map(|parent| parent.local_name.clone())
                .collect(),
            boundary,
            sibling_order,
            xml,
        });
    }

    fn advance_preservation_boundary(parents: &mut [PreservationFrame], child: &[u8]) {
        let Some(parent) = parents.last_mut() else {
            return;
        };
        parent.boundary = parent
            .boundary
            .max(preserved_boundary_after(&parent.local_name, child));
    }

    fn preserved_child_boundary(parent: &[u8], child: &[u8], current: usize) -> usize {
        match parent {
            b"chartSpace" => match child {
                b"date1904" => 0,
                b"lang" => 1,
                b"roundedCorners" => 2,
                b"style" => 3,
                b"clrMapOvr" => 4,
                b"pivotSource" => 5,
                b"protection" => 6,
                b"externalData" => 10,
                b"printSettings" => 11,
                b"userShapes" => 12,
                b"extLst" => 13,
                _ => current,
            },
            b"chart" => match child {
                b"pivotFmts" => 2,
                b"view3D" => 3,
                b"floor" => 4,
                b"sideWall" => 5,
                b"backWall" => 6,
                b"showDLblsOverMax" | b"extLst" => 11,
                _ => current,
            },
            _ => current,
        }
    }

    fn preserved_boundary_after(parent: &[u8], child: &[u8]) -> usize {
        match parent {
            b"chartSpace" => match child {
                b"date1904" => 1,
                b"lang" => 2,
                b"roundedCorners" => 3,
                b"style" => 4,
                b"clrMapOvr" => 5,
                b"pivotSource" => 6,
                b"protection" => 7,
                b"chart" => 8,
                b"spPr" => 9,
                b"txPr" => 10,
                b"externalData" => 11,
                b"printSettings" => 12,
                b"userShapes" => 13,
                b"extLst" => 14,
                _ => 0,
            },
            b"chart" => match child {
                b"title" => 1,
                b"autoTitleDeleted" => 2,
                b"pivotFmts" => 3,
                b"view3D" => 4,
                b"floor" => 5,
                b"sideWall" => 6,
                b"backWall" => 7,
                b"plotArea" => 8,
                b"legend" => 9,
                b"plotVisOnly" => 10,
                b"dispBlanksAs" => 11,
                b"showDLblsOverMax" | b"extLst" => 11,
                _ => 0,
            },
            b"pieChart" => match child {
                b"ser" => 1,
                b"dLbls" => 2,
                b"firstSliceAng" => 3,
                _ => 0,
            },
            b"doughnutChart" => match child {
                b"ser" => 1,
                b"dLbls" => 2,
                b"firstSliceAng" => 3,
                b"holeSize" => 4,
                _ => 0,
            },
            b"areaChart" => match child {
                b"grouping" => 1,
                b"ser" => 2,
                b"dLbls" => 3,
                b"axId" => 4,
                _ => 0,
            },
            b"scatterChart" | b"radarChart" => match child {
                b"scatterStyle" | b"radarStyle" => 1,
                b"ser" => 2,
                b"dLbls" => 3,
                b"axId" => 4,
                _ => 0,
            },
            _ => 0,
        }
    }

    fn is_opaque_chartml_child(parent: &[u8], child: &[u8]) -> bool {
        match parent {
            b"chartSpace" => !matches!(child, b"chart" | b"spPr" | b"txPr"),
            b"chart" => !matches!(
                child,
                b"title"
                    | b"autoTitleDeleted"
                    | b"plotArea"
                    | b"legend"
                    | b"plotVisOnly"
                    | b"dispBlanksAs"
            ),
            b"plotArea" => !matches!(
                child,
                b"barChart"
                    | b"lineChart"
                    | b"pieChart"
                    | b"doughnutChart"
                    | b"areaChart"
                    | b"scatterChart"
                    | b"radarChart"
                    | b"catAx"
                    | b"valAx"
                    | b"dateAx"
                    | b"serAx"
            ),
            b"pieChart" => !matches!(child, b"ser" | b"dLbls" | b"firstSliceAng"),
            b"doughnutChart" => {
                !matches!(child, b"ser" | b"dLbls" | b"firstSliceAng" | b"holeSize")
            }
            b"areaChart" => !matches!(child, b"grouping" | b"ser" | b"dLbls" | b"axId"),
            b"scatterChart" => !matches!(child, b"scatterStyle" | b"ser" | b"dLbls" | b"axId"),
            b"radarChart" => !matches!(child, b"radarStyle" | b"ser" | b"dLbls" | b"axId"),
            b"title" | b"legend" => true,
            _ => false,
        }
    }

    fn is_chartml_preservation_parent(parent: &[u8]) -> bool {
        matches!(
            parent,
            b"chartSpace"
                | b"chart"
                | b"title"
                | b"plotArea"
                | b"pieChart"
                | b"doughnutChart"
                | b"areaChart"
                | b"scatterChart"
                | b"radarChart"
                | b"legend"
                | b"autoTitleDeleted"
                | b"plotVisOnly"
                | b"dispBlanksAs"
        )
    }

    #[test]
    fn oxml_chart_is_an_explicit_publication_candidate() {
        let manifest = include_str!("../Cargo.toml");
        assert!(manifest.contains("name = \"oxml-chart\""));
        assert!(manifest.contains("version = \"0.17.1\""));
        assert!(manifest.contains("publish = true"));
        for dependency in [
            "oxml-core.workspace",
            "oxml-drawing.workspace",
            "quick-xml.workspace",
        ] {
            assert!(manifest.contains(dependency));
        }
        assert!(!manifest.contains("rpptx.workspace"));
        assert!(!manifest.contains("rdocx.workspace"));
    }

    fn first_series_xml(xml: &[u8]) -> Option<Vec<u8>> {
        let mut reader = Reader::from_reader(xml);
        let mut buffer = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).ok()? {
                Event::Start(element) if matches_local_name(element.name().as_ref(), b"ser") => {
                    return capture_element(&mut reader, &element).ok();
                }
                Event::Empty(element) if matches_local_name(element.name().as_ref(), b"ser") => {
                    return capture_empty_element(&element).ok();
                }
                Event::Eof => return None,
                _ => {}
            }
            buffer.clear();
        }
    }

    fn replace_once(haystack: &[u8], needle: &[u8], replacement: &[u8]) -> Vec<u8> {
        let offset = haystack
            .windows(needle.len())
            .position(|window| window == needle)
            .expect("serialized source series occurs in chart part");
        assert!(
            !haystack[offset + needle.len()..]
                .windows(needle.len())
                .any(|window| window == needle),
            "source series unexpectedly occurs more than once"
        );
        let mut result = Vec::with_capacity(haystack.len() - needle.len() + replacement.len());
        result.extend_from_slice(&haystack[..offset]);
        result.extend_from_slice(replacement);
        result.extend_from_slice(&haystack[offset + needle.len()..]);
        result
    }

    fn assert_command_version(program: &str, arguments: &[&str], expected: &str) {
        let output = Command::new(program)
            .args(arguments)
            .output()
            .unwrap_or_else(|error| panic!("run {program} version check: {error}"));
        assert!(
            output.status.success(),
            "{program} version check failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        let stdout = String::from_utf8(output.stdout).expect("version stdout is UTF-8");
        let stderr = String::from_utf8(output.stderr).expect("version stderr is UTF-8");
        let actual = if stdout.trim().is_empty() {
            stderr.trim()
        } else {
            stdout.trim()
        };
        assert_eq!(
            actual.lines().next(),
            Some(expected),
            "{program} version drift"
        );
    }

    fn sha256(path: &Path) -> String {
        let output = Command::new("shasum")
            .args(["-a", "256"])
            .arg(path)
            .output()
            .unwrap_or_else(|error| panic!("{}: run shasum: {error}", path.display()));
        assert!(
            output.status.success(),
            "{}: shasum failed: {}",
            path.display(),
            String::from_utf8_lossy(&output.stderr)
        );
        String::from_utf8(output.stdout)
            .expect("shasum output is UTF-8")
            .split_whitespace()
            .next()
            .expect("shasum digest")
            .to_owned()
    }

    fn workspace_root() -> PathBuf {
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../..")
    }

    fn corpus_dir() -> PathBuf {
        std::env::var_os("RDOCX_PPTX_CORPUS_DIR")
            .map(PathBuf::from)
            .unwrap_or_else(|| workspace_root().join("corpus/pptx"))
    }

    fn require_or_skip_corpus() -> Option<PathBuf> {
        let corpus = corpus_dir();
        if corpus.is_dir() {
            return Some(corpus);
        }
        assert_ne!(
            std::env::var_os("RDOCX_PPTX_CORPUS_REQUIRED").as_deref(),
            Some(std::ffi::OsStr::new("1")),
            "the pinned corpus is required but {} does not exist",
            corpus.display()
        );
        eprintln!(
            "ChartML corpus gate skipped because {} is absent",
            corpus.display()
        );
        None
    }

    fn verify_fetched_corpus(corpus: &Path) {
        let status = Command::new("python3")
            .arg(workspace_root().join("scripts/fetch_pptx_corpus.py"))
            .arg("--check")
            .env("RDOCX_PPTX_CORPUS_DIR", corpus)
            .status()
            .expect("run corpus verifier");
        assert!(status.success(), "pinned corpus verification failed");
    }

    fn manifest_paths() -> Vec<&'static str> {
        let mut lines = MANIFEST.lines();
        assert_eq!(lines.next(), Some("path\tproducer\tsha256\turl"));
        let paths: Vec<_> = lines
            .map(|line| line.split('\t').next().expect("manifest path"))
            .collect();
        assert_eq!(paths.len(), EXPECTED_DECKS);
        paths
    }

    fn is_chart_part(part: &str) -> bool {
        let Some(stem) = part
            .strip_prefix("/ppt/charts/chart")
            .and_then(|name| name.strip_suffix(".xml"))
        else {
            return false;
        };
        !stem.is_empty() && stem.bytes().all(|byte| byte.is_ascii_digit())
    }

    fn plot_series(index: u32) -> String {
        format!(
            r#"<q:ser><q:idx val="{index}"/><q:order val="{index}"/><q:cat><q:strRef><q:f>Sheet1!$A$2:$A$3</q:f><q:strCache><q:ptCount val="2"/><q:pt idx="0"><q:v>North</q:v></q:pt><q:pt idx="1"><q:v>South</q:v></q:pt></q:strCache></q:strRef></q:cat><q:val><q:numRef><q:f>Sheet1!$B$2:$B$3</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>1</q:v></q:pt><q:pt idx="1"><q:v>2</q:v></q:pt></q:numCache></q:numRef></q:val></q:ser>"#
        )
    }

    fn sparse_category_series() -> &'static str {
        r#"<q:ser><q:idx val="0"/><q:order val="0"/><q:cat><q:strRef><q:f>Sheet1!$A$2:$A$4</q:f><q:strCache><q:ptCount val="3"/><q:pt idx="0"><q:v>North</q:v></q:pt><q:pt idx="2"><q:v>West</q:v></q:pt></q:strCache></q:strRef></q:cat><q:val><q:numRef><q:f>Sheet1!$B$2:$B$4</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="3"/><q:pt idx="0"><q:v>1</q:v></q:pt><q:pt idx="2"><q:v>2</q:v></q:pt></q:numCache></q:numRef></q:val></q:ser>"#
    }

    fn sparse_scatter_series() -> &'static str {
        r#"<q:ser><q:idx val="0"/><q:order val="0"/><q:xVal><q:numRef><q:f>Sheet1!$A$2:$A$5</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="4"/><q:pt idx="0"><q:v>10</q:v></q:pt><q:pt idx="2"><q:v>30</q:v></q:pt><q:pt idx="3"><q:v>40</q:v></q:pt></q:numCache></q:numRef></q:xVal><q:yVal><q:numRef><q:f>Sheet1!$B$2:$B$5</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="4"/><q:pt idx="0"><q:v>100</q:v></q:pt><q:pt idx="1"><q:v>200</q:v></q:pt><q:pt idx="3"><q:v>400</q:v></q:pt></q:numCache></q:numRef></q:yVal></q:ser>"#
    }

    fn chart_with_plot(plot: &str) -> String {
        format!(
            r#"<q:chartSpace xmlns:q="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:x="urn:producer"><q:chart><q:plotArea>{plot}<q:catAx><q:axId val="-1884094432"/><q:scaling/><q:axPos val="b"/><q:crossAx val="-1884097184"/></q:catAx><q:valAx><q:axId val="-1884097184"/><q:scaling/><q:axPos val="l"/><q:crossAx val="-1884094432"/></q:valAx></q:plotArea></q:chart></q:chartSpace>"#
        )
    }

    fn chart_with_optional_axes(plot: &str, axes: bool) -> String {
        let axis_xml = if axes {
            r#"<q:catAx><q:axId val="-1884094432"/><q:scaling/><q:axPos val="b"/><q:crossAx val="-1884097184"/></q:catAx><q:valAx><q:axId val="-1884097184"/><q:scaling/><q:axPos val="l"/><q:crossAx val="-1884094432"/></q:valAx>"#
        } else {
            ""
        };
        format!(
            r#"<q:chartSpace xmlns:q="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:x="urn:producer"><q:chart><q:plotArea>{plot}{axis_xml}</q:plotArea></q:chart></q:chartSpace>"#
        )
    }

    fn numeric_plot_series(index: u32) -> String {
        format!(
            r#"<q:ser><q:idx val="{index}"/><q:order val="{index}"/><q:xVal><q:numRef><q:f>Sheet1!$A$2:$A$3</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>1</q:v></q:pt><q:pt idx="1"><q:v>2</q:v></q:pt></q:numCache></q:numRef></q:xVal><q:yVal><q:numRef><q:f>Sheet1!$B$2:$B$3</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>4</q:v></q:pt><q:pt idx="1"><q:v>8</q:v></q:pt></q:numCache></q:numRef></q:yVal></q:ser>"#
        )
    }

    fn scatter_without_x(index: u32) -> String {
        format!(
            r#"<q:ser><q:idx val="{index}"/><q:order val="{index}"/><q:yVal><q:numRef><q:f>Sheet1!$B$2</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="1"/><q:pt idx="0"><q:v>4</q:v></q:pt></q:numCache></q:numRef></q:yVal></q:ser>"#
        )
    }

    fn scatter_without_y(index: u32) -> String {
        format!(
            r#"<q:ser><q:idx val="{index}"/><q:order val="{index}"/><q:xVal><q:numRef><q:f>Sheet1!$A$2</q:f><q:numCache><q:formatCode>General</q:formatCode><q:ptCount val="1"/><q:pt idx="0"><q:v>1</q:v></q:pt></q:numCache></q:numRef></q:xVal></q:ser>"#
        )
    }

    fn remaining_plot_fixtures() -> Vec<(&'static str, String, bool)> {
        let series = plot_series(0);
        let scatter = numeric_plot_series(0);
        vec![
            (
                "pieChart",
                format!(
                    r#"<q:pieChart x:keep="pie"><q:varyColors val="1"/>{series}<q:dLbls><q:showVal val="1"/></q:dLbls><q:firstSliceAng val="30"/><q:extLst><x:pie/></q:extLst></q:pieChart>"#
                ),
                false,
            ),
            (
                "doughnutChart",
                format!(
                    r#"<q:doughnutChart x:keep="doughnut"><q:varyColors val="1"/>{series}<q:dLbls><q:showPercent val="1"/></q:dLbls><q:firstSliceAng val="45"/><q:holeSize val="60"/><q:extLst><x:doughnut/></q:extLst></q:doughnutChart>"#
                ),
                false,
            ),
            (
                "areaChart",
                format!(
                    r#"<q:areaChart x:keep="area"><q:grouping val="standard"/><q:varyColors val="0"/>{series}<q:dLbls><q:showVal val="1"/></q:dLbls><q:dropLines><x:line/></q:dropLines><q:axId val="-1884094432"/><q:axId val="-1884097184"/><q:extLst><x:area/></q:extLst></q:areaChart>"#
                ),
                true,
            ),
            (
                "scatterChart",
                format!(
                    r#"<q:scatterChart x:keep="scatter"><q:scatterStyle val="marker"/><q:varyColors val="0"/>{scatter}<q:dLbls><q:showVal val="1"/></q:dLbls><q:axId val="-1884094432"/><q:axId val="-1884097184"/><q:extLst><x:scatter/></q:extLst></q:scatterChart>"#
                ),
                true,
            ),
            (
                "radarChart",
                format!(
                    r#"<q:radarChart x:keep="radar"><q:radarStyle val="marker"/><q:varyColors val="0"/>{series}<q:dLbls><q:showVal val="1"/></q:dLbls><q:axId val="-1884094432"/><q:axId val="-1884097184"/><q:extLst><x:radar/></q:extLst></q:radarChart>"#
                ),
                true,
            ),
        ]
    }

    fn bar_plot(extra: &str) -> String {
        format!(
            r#"<q:barChart x:keep="bar"><q:barDir val="col"/><q:grouping val="clustered"/><q:varyColors val="1"/>{}<q:dLbls><q:showVal val="1"/></q:dLbls><q:gapWidth val="150"/><q:overlap val="0"/><q:serLines><x:line/></q:serLines><q:axId val="-1884094432"/><q:axId val="-1884097184"/>{extra}</q:barChart>"#,
            plot_series(0)
        )
    }

    fn line_plot(extra: &str) -> String {
        format!(
            r#"<q:lineChart x:keep="line"><q:grouping val="standard"/><q:varyColors val="0"/>{}<q:dLbls><q:showVal val="1"/></q:dLbls><q:dropLines><x:line/></q:dropLines><q:marker val="1"/><q:smooth val="0"/><q:axId val="-1884094432"/><q:axId val="-1884097184"/>{extra}</q:lineChart>"#,
            plot_series(0)
        )
    }

    #[test]
    fn bar_and_line_plots_round_trip_and_render() {
        for (xml, is_bar) in [
            (chart_with_plot(&bar_plot("")), true),
            (chart_with_plot(&line_plot("")), false),
        ] {
            let parsed = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
            let plots = parsed.chart.plot_area.plots().unwrap();
            assert_eq!(plots.len(), 1);
            assert_eq!(matches!(plots[0], Plot::Bar { .. }), is_bar);
            assert_eq!(matches!(plots[0], Plot::Line { .. }), !is_bar);
            assert_eq!(parsed.chart.plot_area.axes().unwrap().len(), 2);
            let written = parsed.to_xml().unwrap();
            let reparsed = CT_ChartSpace::from_xml(&written).unwrap();
            assert_eq!(parsed, reparsed);
        }
        if let Some(corpus) = require_or_skip_corpus() {
            verify_bar_and_line_viewer_gate(&corpus);
        }
    }

    #[test]
    fn ppm_parser_preserves_whitespace_valued_first_pixels() {
        for first_pixel in *b" \n\r\t" {
            let mut ppm = b"P6\n1 1\n255\n".to_vec();
            ppm.extend_from_slice(&[first_pixel, 0x7f, 0xff]);
            let (width, height, pixels) = ppm_pixels(&ppm);
            assert_eq!((width, height), (1, 1));
            assert_eq!(pixels, [first_pixel, 0x7f, 0xff]);
        }

        let ppm = b"P6\r\n1 1\r\n255\r\n\x7f\xff";
        assert_eq!(ppm_pixels(ppm).2, [b'\n', 0x7f, 0xff]);
    }

    #[test]
    fn bar_and_line_plots_write_fixed_prefixes_in_schema_order() {
        for xml in [
            chart_with_plot(&bar_plot(r#"<q:extLst><x:bar-tail/></q:extLst>"#)),
            chart_with_plot(&line_plot(r#"<q:extLst><x:line-tail/></q:extLst>"#)),
        ] {
            let parsed = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
            let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(written.contains("<c:barChart") || written.contains("<c:lineChart"));
            assert!(!written.contains("<q:barChart"));
            assert!(!written.contains("<q:lineChart"));
            if written.contains("<c:barChart") {
                let positions: Vec<_> = [
                    "<c:barDir",
                    "<c:grouping",
                    "<q:varyColors",
                    "<c:ser",
                    "<c:dLbls",
                    "<c:gapWidth",
                    "<c:overlap",
                    "<q:serLines",
                    "<c:axId",
                    "<q:extLst",
                ]
                .iter()
                .map(|tag| written.find(tag).unwrap())
                .collect();
                assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
            } else {
                let positions: Vec<_> = [
                    "<c:grouping",
                    "<q:varyColors",
                    "<c:ser",
                    "<c:dLbls",
                    "<q:dropLines",
                    "<c:marker",
                    "<c:smooth",
                    "<c:axId",
                    "<q:extLst",
                ]
                .iter()
                .map(|tag| written.find(tag).unwrap())
                .collect();
                assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
            }
            assert!(CT_ChartSpace::from_xml(written.as_bytes()).is_ok());
        }

        for plot in [bar_plot(""), line_plot("")] {
            let first = plot_series(0);
            let with_series_boundary = plot.replacen(
                &first,
                &format!(
                    "{first}<!--between-series--><?series-boundary?>\n  {}",
                    plot_series(1)
                ),
                1,
            );
            let with_axis_boundary = with_series_boundary.replacen(
                r#"<q:axId val="-1884094432"/><q:axId val="-1884097184"/>"#,
                r#"<q:axId val="-1884094432"/><!--between-axis-ids--><?axis-boundary?>
  <q:axId val="-1884097184"/>"#,
                1,
            );
            let parsed =
                CT_ChartSpace::from_xml(chart_with_plot(&with_axis_boundary).as_bytes()).unwrap();
            let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(written.contains("</c:ser><!--between-series--><?series-boundary?>\n  <c:ser"));
            assert!(written.contains(
                r#"<c:axId val="-1884094432"/><!--between-axis-ids--><?axis-boundary?>
  <c:axId val="-1884097184"/>"#
            ));
            assert_eq!(parsed, CT_ChartSpace::from_xml(written.as_bytes()).unwrap());
        }
    }

    #[test]
    fn malformed_bar_and_line_plots_return_errors_without_panicking() {
        let valid_series = plot_series(0);
        let cases = [
            format!(r#"<q:barChart><q:grouping val="clustered"/>{valid_series}<q:axId val="1"/><q:axId val="2"/></q:barChart>"#),
            format!(r#"<q:barChart><q:barDir val="diagonal"/><q:grouping val="clustered"/>{valid_series}<q:axId val="1"/><q:axId val="2"/></q:barChart>"#),
            format!(r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{valid_series}<q:gapWidth val="501"/><q:axId val="1"/><q:axId val="2"/></q:barChart>"#),
            format!(r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{valid_series}<q:overlap val="-101"/><q:axId val="1"/><q:axId val="2"/></q:barChart>"#),
            format!(r#"<q:lineChart><q:grouping val="clustered"/>{valid_series}<q:axId val="1"/><q:axId val="2"/></q:lineChart>"#),
            format!(r#"<q:lineChart><q:grouping val="standard"/>{valid_series}<q:marker val="maybe"/><q:axId val="1"/><q:axId val="2"/></q:lineChart>"#),
            r#"<q:lineChart><q:grouping val="standard"/><q:axId val="1"/><q:axId val="2"/></q:lineChart>"#.to_owned(),
            format!(r#"<q:lineChart><q:grouping val="standard"/>{valid_series}<q:axId val="1"/><q:axId val="1"/></q:lineChart>"#),
            format!(r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/><q:grouping val="stacked"/>{valid_series}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:barChart>"#),
            format!(r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{valid_series}<q:axId val="1"/><q:axId val="2"/></q:barChart>"#),
        ];
        for plot in cases {
            let xml = chart_with_plot(&plot);
            let result = std::panic::catch_unwind(|| CT_ChartSpace::from_xml(xml.as_bytes()));
            assert!(result.is_ok(), "plot parser panicked for {plot}");
            assert!(result.unwrap().is_err(), "malformed plot parsed: {plot}");
        }

        let missing_axis = format!(
            r#"<q:chartSpace xmlns:q="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><q:chart><q:plotArea>{}<q:catAx><q:axId val="-1884094432"/><q:scaling/><q:axPos val="b"/><q:crossAx val="-1884097184"/></q:catAx></q:plotArea></q:chart></q:chartSpace>"#,
            bar_plot("")
        );
        assert!(CT_ChartSpace::from_xml(missing_axis.as_bytes()).is_err());

        let values =
            NumericData::new("S!$A$1".to_owned(), "General".to_owned(), vec![1.0]).unwrap();
        let series = vec![Series::new(0, 0, values)];
        let ids = [AxisId::new(1).unwrap(), AxisId::new(2).unwrap()];
        let mut invalid =
            Plot::bar(BarDirection::Column, BarGrouping::Clustered, series, ids).unwrap();
        if let Plot::Bar { gap_width, .. } = &mut invalid {
            *gap_width = 501;
        }
        assert!(invalid.validate().is_err());
    }

    #[test]
    fn unsupported_and_combo_plots_remain_byte_preserved() {
        let bar = bar_plot("");
        let line = line_plot("");
        let combo = chart_with_plot(&format!("<!--before-->{bar}<?between?>{line}<!--after-->"));
        let parsed = CT_ChartSpace::from_xml(combo.as_bytes()).unwrap();
        assert!(parsed.chart.plot_area.plots().is_err());
        let written = parsed.to_xml().unwrap();
        for raw in [
            bar.as_bytes(),
            line.as_bytes(),
            br#"<!--before-->"#.as_slice(),
            br#"<?between?>"#.as_slice(),
            br#"<!--after-->"#.as_slice(),
        ] {
            assert!(written.windows(raw.len()).any(|window| window == raw));
        }

        let unsupported = chart_with_plot(
            r#"<q:bar3DChart x:keep="three"><q:barDir val="col"/><q:ser><x:opaque/></q:ser></q:bar3DChart>"#,
        );
        let parsed = CT_ChartSpace::from_xml(unsupported.as_bytes()).unwrap();
        assert!(parsed.chart.plot_area.plots().is_err());
        assert!(
            String::from_utf8(parsed.to_xml().unwrap())
                .unwrap()
                .contains(r#"<q:bar3DChart x:keep="three">"#)
        );
    }

    #[test]
    fn public_plot_edits_preserve_axes_and_unselected_payloads() {
        let xml = chart_with_plot(&bar_plot(
            r#"<q:extLst><q:ext uri="keep"><x:tail/></q:ext></q:extLst>"#,
        ));
        let mut parsed = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        let axes_before = parsed.chart.plot_area.axes().unwrap();
        match &mut parsed.chart.plot_area.plots_mut().unwrap()[0] {
            Plot::Bar {
                gap_width,
                overlap,
                series,
                ..
            } => {
                *gap_width = 225;
                *overlap = -25;
                series[0].index = 7;
                series[0].values.values[0] = 9.0;
            }
            _ => panic!("expected bar plot"),
        }
        let written = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert!(written.contains(r#"<c:gapWidth val="225"/>"#));
        assert!(written.contains(r#"<c:overlap val="-25"/>"#));
        assert!(written.contains("<c:v>9</c:v>"));
        assert!(written.contains("<q:varyColors val=\"1\"/>"));
        assert!(written.find("<q:varyColors").unwrap() < written.find("<c:ser").unwrap());
        assert!(written.contains("<q:serLines><x:line/></q:serLines>"));
        assert!(written.contains(r#"<q:extLst><q:ext uri="keep"><x:tail/></q:ext></q:extLst>"#));
        let reparsed = CT_ChartSpace::from_xml(written.as_bytes()).unwrap();
        assert_eq!(axes_before, reparsed.chart.plot_area.axes().unwrap());

        let first = plot_series(0);
        let colliding_series =
            bar_plot("").replacen(&first, &format!("{first}{}", plot_series(1)), 1);
        let mut collision =
            CT_ChartSpace::from_xml(chart_with_plot(&colliding_series).as_bytes()).unwrap();
        if let Plot::Bar { series, .. } = &mut collision.chart.plot_area.plots_mut().unwrap()[0] {
            series[0].index = series[1].index;
            series[0].order = series[1].order;
        }
        let collision = String::from_utf8(collision.to_xml().unwrap()).unwrap();
        assert!(collision.find("<q:varyColors").unwrap() < collision.find("<c:ser").unwrap());

        let mut inserted = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        if let Plot::Bar { series, .. } = &mut inserted.chart.plot_area.plots_mut().unwrap()[0] {
            let mut new_series = series[0].clone();
            new_series.index = 99;
            new_series.order = 99;
            series.insert(0, new_series);
        }
        let inserted = String::from_utf8(inserted.to_xml().unwrap()).unwrap();
        assert!(inserted.find("<q:varyColors").unwrap() < inserted.find("<c:ser").unwrap());

        let axis_payload = bar_plot("").replacen(
            r#"<q:axId val="-1884094432"/><q:axId val="-1884097184"/>"#,
            r#"<q:axId val="-1884094432" x:slot="category"/><!--axis-anchor--><q:axId val="-1884097184" x:slot="value"/>"#,
            1,
        );
        let mut swapped =
            CT_ChartSpace::from_xml(chart_with_plot(&axis_payload).as_bytes()).unwrap();
        if let Plot::Bar { axis_ids, .. } = &mut swapped.chart.plot_area.plots_mut().unwrap()[0] {
            axis_ids.swap(0, 1);
        }
        let swapped = String::from_utf8(swapped.to_xml().unwrap()).unwrap();
        let anchor = swapped.find("<!--axis-anchor-->").unwrap();
        let value_axis = swapped
            .find(r#"<c:axId val="-1884097184" x:slot="value"/>"#)
            .unwrap();
        let category_axis = swapped
            .find(r#"<c:axId val="-1884094432" x:slot="category"/>"#)
            .unwrap();
        let series_lines = swapped.find("<q:serLines").unwrap();
        assert!(series_lines < value_axis && series_lines < category_axis);
        assert!(anchor < value_axis && value_axis < category_axis);

        let mut replaced = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        let Plot::Bar {
            series, axis_ids, ..
        } = &replaced.chart.plot_area.plots().unwrap()[0]
        else {
            panic!("expected bar plot");
        };
        let line = Plot::line(Grouping::Standard, series.clone(), *axis_ids).unwrap();
        replaced.chart.plot_area.plots_mut().unwrap()[0] = line;
        assert!(replaced.to_xml().is_err());
    }

    #[test]
    fn every_corpus_bar_and_line_plot_round_trips_structurally() {
        let Some(corpus) = require_or_skip_corpus() else {
            return;
        };
        verify_fetched_corpus(&corpus);
        let mut typed_bar_count = 0usize;
        let mut typed_line_count = 0usize;
        let mut opaque_bar_count = 0usize;
        let mut opaque_line_count = 0usize;
        let mut opaque_combo_count = 0usize;
        for path in manifest_paths() {
            let package = OpcPackage::open(corpus.join(path))
                .unwrap_or_else(|error| panic!("{path}: open failed: {error}"));
            for (part, xml) in &package.parts {
                if !is_chart_part(part) {
                    continue;
                }
                let chart = CT_ChartSpace::from_xml(xml)
                    .unwrap_or_else(|error| panic!("{path} {part}: parse failed: {error}"));
                match chart.chart.plot_area.plots() {
                    Ok(plots) => {
                        for plot in plots {
                            match plot {
                                Plot::Bar { .. } => typed_bar_count += 1,
                                Plot::Line { .. } => typed_line_count += 1,
                                _ => {}
                            }
                        }
                    }
                    Err(_) => {
                        let mut preserved_plot_count = 0usize;
                        for raw in chart.chart.plot_area.raw_children.at(0) {
                            if let Ok(Some(local)) = super::chart_root_local(
                                raw,
                                &chart.chart.plot_area.namespace_bindings,
                            ) {
                                match local.as_slice() {
                                    b"barChart" => {
                                        opaque_bar_count += 1;
                                        preserved_plot_count += 1;
                                    }
                                    b"lineChart" => {
                                        opaque_line_count += 1;
                                        preserved_plot_count += 1;
                                    }
                                    _ => {}
                                }
                            }
                        }
                        if preserved_plot_count > 1 {
                            opaque_combo_count += 1;
                        }
                    }
                }
                let written = chart
                    .to_xml()
                    .unwrap_or_else(|error| panic!("{path} {part}: chart write failed: {error}"));
                let reparsed = CT_ChartSpace::from_xml(&written).unwrap_or_else(|error| {
                    panic!("{path} {part}: written chart parse failed: {error}")
                });
                assert_eq!(chart, reparsed, "{path} {part}: chart model changed");
            }
        }
        assert_eq!(typed_bar_count, 11, "typed corpus bar coverage changed");
        assert_eq!(typed_line_count, 2, "typed corpus line coverage changed");
        assert_eq!(opaque_bar_count, 1, "preserved combo bar coverage changed");
        assert_eq!(
            opaque_line_count, 1,
            "preserved combo line coverage changed"
        );
        assert_eq!(opaque_combo_count, 1, "preserved combo coverage changed");
        assert_eq!(typed_bar_count + opaque_bar_count, 12);
        assert_eq!(typed_line_count + opaque_line_count, 3);
        eprintln!(
            "ChartML plot corpus gate checked {typed_bar_count} typed bar, {typed_line_count} typed line, and one preserved bar-line combination"
        );
    }

    fn verify_remaining_plot_viewer_gate(corpus: &Path) {
        verify_fetched_corpus(corpus);
        assert_command_version("soffice", &["--version"], LIBREOFFICE_VERSION);
        assert_command_version("pdftoppm", &["-v"], PDFTOPPM_VERSION);
        let source = corpus.join("bar-chart.pptx");
        let source_sha = sha256(&source);
        let temp_root = std::env::temp_dir().join(format!(
            "oxml-chart-f122-viewer-gate-{}",
            std::process::id()
        ));
        if temp_root.exists() {
            fs::remove_dir_all(&temp_root).expect("remove stale F-122 evidence");
        }
        fs::create_dir_all(&temp_root).expect("create F-122 evidence root");

        for (kind, plot, axes) in remaining_plot_fixtures() {
            let mut package = OpcPackage::open(&source).expect("open F-122 viewer source");
            package.set_part(
                "/ppt/charts/chart1.xml",
                CT_ChartSpace::from_xml(chart_with_optional_axes(&plot, axes).as_bytes())
                    .expect("parse F-122 viewer chart")
                    .to_xml()
                    .expect("serialize F-122 viewer chart"),
            );
            let unbound = temp_root.join(format!("{kind}-candidate.pptx"));
            package.save(&unbound).expect("save F-122 viewer candidate");
            let candidate_sha = sha256(&unbound);
            let evidence = temp_root.join(format!("{source_sha}-{candidate_sha}"));
            fs::create_dir(&evidence).expect("create SHA-bound F-122 evidence directory");
            let candidate = evidence.join(format!("{kind}-candidate.pptx"));
            fs::rename(&unbound, &candidate).expect("bind F-122 candidate to SHA");
            assert_eq!(sha256(&candidate), candidate_sha);
            let render = render_deck_to_ppm(&candidate, &evidence, kind, "candidate");
            let bytes = fs::read(&render).expect("read F-122 viewer PPM");
            let (width, height, pixels) = ppm_pixels(&bytes);
            let left = width / 5;
            let right = width * 4 / 5;
            let top = height * 3 / 20;
            let bottom = height * 17 / 20;
            let mut nonblank = 0usize;
            for y in top..bottom {
                for x in left..right {
                    let offset = (y * width + x) * 3;
                    if pixels[offset..offset + 3]
                        .iter()
                        .any(|channel| *channel < 245)
                    {
                        nonblank += 1;
                    }
                }
            }
            const CHART_RECTANGLE_NONBLANK_THRESHOLD: usize = 1_000;
            assert!(
                nonblank >= CHART_RECTANGLE_NONBLANK_THRESHOLD,
                "{kind}: chart rectangle [{left},{top}) to [{right},{bottom}) contains {nonblank} nonblank pixels, below {CHART_RECTANGLE_NONBLANK_THRESHOLD}"
            );
            eprintln!(
                "F-122 {kind} viewer gate source deck {source_sha}, candidate deck {candidate_sha}, render {}, chart rectangle [{left},{top}) to [{right},{bottom}), RGB<245 nonblank pixels {nonblank} >= {CHART_RECTANGLE_NONBLANK_THRESHOLD}",
                sha256(&render)
            );
        }
        fs::remove_dir_all(&temp_root).expect("remove F-122 viewer evidence");
    }

    fn verify_bar_and_line_viewer_gate(corpus: &Path) {
        verify_fetched_corpus(corpus);
        assert_command_version("soffice", &["--version"], LIBREOFFICE_VERSION);
        assert_command_version("pdftoppm", &["-v"], PDFTOPPM_VERSION);
        let temp_root = std::env::temp_dir().join(format!(
            "oxml-chart-f121-viewer-gate-{}",
            std::process::id()
        ));
        if temp_root.exists() {
            fs::remove_dir_all(&temp_root).expect("remove stale F-121 evidence");
        }
        fs::create_dir_all(&temp_root).expect("create F-121 evidence root");

        for (kind, deck) in [("bar", "bar-chart.pptx"), ("line", "line-chart.pptx")] {
            let source = corpus.join(deck);
            let original_sha = sha256(&source);
            let mut package = OpcPackage::open(&source)
                .unwrap_or_else(|error| panic!("{deck}: open viewer source: {error}"));
            let chart_part = "/ppt/charts/chart1.xml";
            let original_parts = package.parts.clone();
            let parsed = CT_ChartSpace::from_xml(
                package
                    .get_part(chart_part)
                    .unwrap_or_else(|| panic!("{deck}: missing {chart_part}")),
            )
            .unwrap_or_else(|error| panic!("{deck}: parse viewer chart: {error}"));
            assert!(
                parsed.chart.plot_area.plots().is_ok(),
                "{deck}: plot is opaque"
            );
            package.set_part(
                chart_part,
                parsed
                    .to_xml()
                    .unwrap_or_else(|error| panic!("{deck}: serialize viewer chart: {error}")),
            );
            for (part, bytes) in &original_parts {
                if part == chart_part {
                    assert_ne!(package.parts[part], *bytes, "{deck}: chart did not rewrite");
                } else {
                    assert_eq!(package.parts[part], *bytes, "{deck}: changed part {part}");
                }
            }

            let unbound = temp_root.join(format!("{kind}-candidate.pptx"));
            package
                .save(&unbound)
                .unwrap_or_else(|error| panic!("{deck}: save viewer candidate: {error}"));
            let candidate_sha = sha256(&unbound);
            let evidence = temp_root.join(format!("{original_sha}-{candidate_sha}"));
            fs::create_dir(&evidence).expect("create SHA-bound F-121 evidence directory");
            let original = evidence.join(format!("{kind}-original.pptx"));
            let candidate = evidence.join(format!("{kind}-candidate.pptx"));
            fs::copy(&source, &original).expect("copy SHA-bound viewer original");
            fs::rename(&unbound, &candidate).expect("bind viewer candidate to SHA");
            assert_eq!(sha256(&original), original_sha);
            assert_eq!(sha256(&candidate), candidate_sha);

            let original_render = render_deck_to_ppm(&original, &evidence, kind, "original");
            let candidate_render = render_deck_to_ppm(&candidate, &evidence, kind, "candidate");
            let original_bytes = fs::read(&original_render).expect("read original PPM");
            let candidate_bytes = fs::read(&candidate_render).expect("read candidate PPM");
            let normalized_mae = normalized_ppm_mae(&original_bytes, &candidate_bytes);
            assert!(
                normalized_mae <= PLOT_RENDER_NORMALIZED_MAE_THRESHOLD,
                "{deck}: normalized RGB MAE {normalized_mae:.8} exceeds {:.8}",
                PLOT_RENDER_NORMALIZED_MAE_THRESHOLD
            );
            eprintln!(
                "F-121 {kind} viewer gate original deck {original_sha}, candidate deck {candidate_sha}, original render {}, candidate render {}, normalized RGB MAE {normalized_mae:.8} <= {:.8}",
                sha256(&original_render),
                sha256(&candidate_render),
                PLOT_RENDER_NORMALIZED_MAE_THRESHOLD
            );
        }
        fs::remove_dir_all(&temp_root).expect("remove F-121 viewer evidence");
    }

    fn render_deck_to_ppm(deck: &Path, evidence: &Path, kind: &str, side: &str) -> PathBuf {
        let profile = std::env::temp_dir().join(format!(
            "oxml-chart-f121-{kind}-{side}-profile-{}",
            std::process::id()
        ));
        if profile.exists() {
            fs::remove_dir_all(&profile).expect("remove stale F-121 viewer profile");
        }
        let profile_argument = format!("-env:UserInstallation=file://{}", profile.display());
        let conversion = Command::new("soffice")
            .args([
                "--headless",
                &profile_argument,
                "--convert-to",
                "pdf:impress_pdf_Export",
                "--outdir",
            ])
            .arg(evidence)
            .arg(deck)
            .output()
            .expect("run pinned LibreOffice F-121 viewer gate");
        assert!(
            conversion.status.success(),
            "{}: LibreOffice conversion failed: {}",
            deck.display(),
            String::from_utf8_lossy(&conversion.stderr)
        );
        let pdf = deck.with_extension("pdf");
        assert!(
            pdf.is_file(),
            "LibreOffice did not create {}",
            pdf.display()
        );
        let prefix = evidence.join(format!("{kind}-{side}"));
        let raster = Command::new("pdftoppm")
            .args(["-f", "1", "-singlefile", "-r", "150"])
            .arg(&pdf)
            .arg(&prefix)
            .output()
            .expect("run pinned Poppler F-121 raster gate");
        assert!(
            raster.status.success(),
            "{}: pdftoppm failed: {}",
            pdf.display(),
            String::from_utf8_lossy(&raster.stderr)
        );
        if profile.exists() {
            fs::remove_dir_all(&profile).expect("remove F-121 viewer profile");
        }
        prefix.with_extension("ppm")
    }

    fn normalized_ppm_mae(left: &[u8], right: &[u8]) -> f64 {
        let (left_width, left_height, left_pixels) = ppm_pixels(left);
        let (right_width, right_height, right_pixels) = ppm_pixels(right);
        assert_eq!((left_width, left_height), (right_width, right_height));
        assert_eq!(left_pixels.len(), right_pixels.len());
        let difference: u64 = left_pixels
            .iter()
            .zip(right_pixels)
            .map(|(left, right)| u64::from(left.abs_diff(*right)))
            .sum();
        difference as f64 / (left_pixels.len() as f64 * 255.0)
    }

    fn ppm_pixels(bytes: &[u8]) -> (usize, usize, &[u8]) {
        let mut cursor = 0usize;
        let mut tokens = Vec::new();
        while tokens.len() < 4 {
            while cursor < bytes.len() && bytes[cursor].is_ascii_whitespace() {
                cursor += 1;
            }
            if cursor < bytes.len() && bytes[cursor] == b'#' {
                while cursor < bytes.len() && bytes[cursor] != b'\n' {
                    cursor += 1;
                }
                continue;
            }
            let start = cursor;
            while cursor < bytes.len() && !bytes[cursor].is_ascii_whitespace() {
                cursor += 1;
            }
            tokens.push(std::str::from_utf8(&bytes[start..cursor]).expect("PPM header UTF-8"));
        }
        assert_eq!(tokens[0], "P6");
        let width = tokens[1].parse::<usize>().expect("PPM width");
        let height = tokens[2].parse::<usize>().expect("PPM height");
        assert_eq!(tokens[3], "255");
        assert!(
            cursor < bytes.len() && bytes[cursor].is_ascii_whitespace(),
            "PPM header must end with whitespace"
        );
        cursor += 1;
        let pixels = &bytes[cursor..];
        assert_eq!(pixels.len(), width * height * 3, "PPM pixel length");
        (width, height, pixels)
    }
    #[test]
    fn fx253_invalid_selected_metadata_is_distinct_from_valid_unsupported_styles() {
        for (plot, scalar, valid, expected) in [
            ("scatterChart", "scatterStyle", "smoothMarker", None),
            ("radarChart", "radarStyle", "filled", None),
            ("lineChart", "grouping", "standard", Some(65)),
        ] {
            let shell = format!(
                r#"<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea><c:{plot}><c:{scalar} val="{valid}"/></c:{plot}></c:plotArea></c:chart></c:chartSpace>"#
            );
            assert_eq!(super::read_chart_type(shell.as_bytes()).unwrap(), expected);
            let invalid = shell.replace(&format!("val=\"{valid}\""), "val=\"garbage\"");
            assert!(super::read_chart_type(invalid.as_bytes()).is_err());
        }
        for symbol in ["none", "circle", "auto", "garbage"] {
            let shell = format!(
                r#"<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea><c:lineChart><c:ser><c:marker><c:symbol val="{symbol}"/></c:marker></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#
            );
            let actual = super::read_chart_type(shell.as_bytes());
            if symbol == "garbage" {
                assert!(actual.is_err());
            } else {
                assert_eq!(actual.unwrap(), Some(if symbol == "none" { 4 } else { 65 }));
            }
        }
    }

    #[test]
    fn fx253_many_sparse_series_fit_the_linear_metadata_work_budget() {
        let series = "<c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:marker><c:symbol val=\"none\"/></c:marker></c:ser>".repeat(10_000);
        let xml = format!(
            r#"<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/>{series}</c:lineChart></c:plotArea></c:chart></c:chartSpace>"#
        );
        // The getter has an explicit four-visits-per-node metadata budget.
        // Global rescans for each series exhaust it instead of hiding quadratic work.
        assert_eq!(super::read_chart_type(xml.as_bytes()).unwrap(), Some(4));
        let nodes = super::chart_source_nodes(xml.as_bytes()).unwrap();
        let mut children = vec![Vec::new(); nodes.len()];
        for (index, node) in nodes.iter().enumerate() {
            if let Some(parent) = node.parent {
                children[parent].push(index);
            }
        }
        assert!(super::chart_optional_child_node(&nodes, &children, 0, b"chart", &mut 0).is_err());
    }

    #[test]
    fn fx253_imported_chart_types_use_direct_qualified_metadata() {
        let data = ChartData {
            categories: vec!["1".into(), "2".into()],
            series: vec![ChartSeries::new("Series", vec![1.0, 2.0])],
            ..ChartData::default()
        };
        for (kind, expected) in [
            (ChartKind::Bar, 51),
            (ChartKind::Line, 65),
            (ChartKind::Pie, 5),
            (ChartKind::Doughnut, -4120),
            (ChartKind::Area, 1),
            (ChartKind::Scatter, 74),
            (ChartKind::Radar, 81),
        ] {
            let (xml, _) = authored_chart_parts(kind, &data, "rIdWorkbook").unwrap();
            let source = String::from_utf8(xml).unwrap();
            assert_eq!(
                super::read_chart_type(source.as_bytes()).unwrap(),
                Some(expected)
            );
            let changed = match kind {
                ChartKind::Bar => source
                    .replace("val=\"col\"", "val=\"bar\"")
                    .replace("val=\"clustered\"", "val=\"stacked\""),
                ChartKind::Line => source.replace(
                    "</c:ser>",
                    "<c:marker><c:symbol val=\"none\"/></c:marker></c:ser>",
                ),
                ChartKind::Pie => source.replace("</c:ser>", "<c:explosion val=\"0\"/></c:ser>"),
                _ => continue,
            };
            let expected = match kind {
                ChartKind::Bar => 58,
                ChartKind::Line => 4,
                _ => 69,
            };
            assert_eq!(
                super::read_chart_type(changed.as_bytes()).unwrap(),
                Some(expected)
            );
            if kind == ChartKind::Bar {
                let column = changed.replace("val=\"bar\"", "val=\"col\"");
                assert_eq!(super::read_chart_type(column.as_bytes()).unwrap(), Some(52));
            }
            let alias = changed.replace("xmlns:c=", "xmlns:q=").replace("c:", "q:");
            assert_eq!(
                super::read_chart_type(alias.as_bytes()).unwrap(),
                Some(expected)
            );
            let foreign = changed
                .replace("<c:marker>", "<c:marker xmlns:c=\"urn:foreign\">")
                .replace("<c:explosion ", "<c:explosion xmlns:c=\"urn:foreign\" ");
            if kind != ChartKind::Bar {
                assert_eq!(
                    super::read_chart_type(foreign.as_bytes()).unwrap(),
                    Some(if kind == ChartKind::Line { 65 } else { 5 })
                );
                let nested = source.replace("</c:ser>", "<c:extLst><c:ext uri=\"control\"><c:marker><c:symbol val=\"none\"/></c:marker><c:explosion val=\"0\"/></c:ext></c:extLst></c:ser>");
                assert_eq!(
                    super::read_chart_type(nested.as_bytes()).unwrap(),
                    Some(if kind == ChartKind::Line { 65 } else { 5 })
                );
            }
        }
        let shell = format!(
            "<c:chartSpace xmlns:c=\"{C_NS}\"><c:chart><c:plotArea><c:bubbleChart/></c:plotArea></c:chart></c:chartSpace>"
        );
        assert_eq!(super::read_chart_type(shell.as_bytes()).unwrap(), None);
        assert!(super::read_chart_type(b"<c:chartSpace").is_err());
        let mixed = shell.replace("<c:bubbleChart/>", "<c:pieChart/><c:barChart/>");
        assert_eq!(super::read_chart_type(mixed.as_bytes()).unwrap(), None);
        let foreign = shell
            .replace("xmlns:c=", "xmlns:foreign=")
            .replace("c:", "foreign:")
            .replace(C_NS, "urn:foreign");
        assert!(super::read_chart_type(foreign.as_bytes()).is_err());
        let invalid = shell.replace(
            "<c:bubbleChart/>",
            "<c:barChart><c:barDir val=\"invalid\"/></c:barChart>",
        );
        assert!(super::read_chart_type(invalid.as_bytes()).is_err());
        let duplicate = invalid
            .replace("val=\"invalid\"", "val=\"col\"")
            .replace("</c:barChart>", "<c:barDir val=\"bar\"/></c:barChart>");
        assert!(super::read_chart_type(duplicate.as_bytes()).is_err());
    }

    #[test]
    fn fx215_existing_chart_data_projection() {
        let data = ChartData {
            categories: vec!["1".into(), "2".into()],
            series: vec![ChartSeries::new("Revenue & margin", vec![1.25, 2.5])],
            number_format: Some("0.00".into()),
            ..ChartData::default()
        };
        for kind in [
            ChartKind::Bar,
            ChartKind::Line,
            ChartKind::Pie,
            ChartKind::Doughnut,
            ChartKind::Area,
            ChartKind::Scatter,
            ChartKind::Radar,
        ] {
            let (xml, _) = authored_chart_parts(kind, &data, "rIdWorkbook").unwrap();
            let original = xml.clone();
            let (actual_kind, actual) = read_chart_data(&xml).unwrap();
            assert_eq!(actual_kind, kind);
            assert_eq!(actual.categories, data.categories);
            assert_eq!(actual.series, data.series);
            assert_eq!(actual.number_format, data.number_format);
            assert_eq!(xml, original);
            assert_eq!(
                chart_workbook_relationship_id(&xml).unwrap().as_deref(),
                Some("rIdWorkbook")
            );
        }
    }

    #[test]
    fn fx215_workbook_relationship_ignores_foreign_id_and_accepts_alias() {
        let data = ChartData {
            categories: vec!["One".into()],
            series: vec![ChartSeries::new("Values", vec![2.0])],
            ..ChartData::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Bar, &data, "rIdWorkbook").unwrap();
        let xml = String::from_utf8(xml)
            .unwrap()
            .replace("r:id=", "rr:id=")
            .replace(
                "<c:externalData",
                &format!(
                    "<c:externalData xmlns:rr=\"{R_NS}\" xmlns:f=\"urn:foreign\" f:id=\"wrong\""
                ),
            );
        assert_eq!(
            chart_workbook_relationship_id(xml.as_bytes())
                .unwrap()
                .as_deref(),
            Some("rIdWorkbook")
        );
        let foreign = xml.replace(&format!("xmlns:rr=\"{R_NS}\""), "xmlns:rr=\"urn:foreign\"");
        assert!(chart_workbook_relationship_id(foreign.as_bytes()).is_err());
    }

    #[test]
    fn fx215_replace_data_updates_cache_formula_and_workbook() {
        let original = ChartData {
            categories: vec!["North".into(), "South".into()],
            series: vec![
                ChartSeries::new("Revenue", vec![1.0, 2.0]),
                ChartSeries::new("Cost", vec![0.5, 1.0]),
            ],
            ..ChartData::default()
        };
        for kind in [ChartKind::Bar, ChartKind::Line] {
            let (xml, workbook) = authored_chart_parts(kind, &original, "rIdWorkbook").unwrap();
            for series in [
                vec![ChartSeries::new("New revenue", vec![8.0, 9.0, 10.0])],
                vec![
                    ChartSeries::new("New revenue", vec![8.0, 9.0, 10.0]),
                    ChartSeries::new("New cost", vec![1.0, 2.0, 3.0]),
                    ChartSeries::new("Profit", vec![7.0, 7.0, 7.0]),
                ],
            ] {
                let data = ChartData {
                    categories: vec!["East".into(), "West".into(), "Central".into()],
                    series,
                    ..ChartData::default()
                };
                let (chart, book) = replace_chart_data(&xml, &workbook, &data).unwrap();
                assert_eq!(read_chart_data(&chart).unwrap().1.series, data.series);
                assert_eq!(
                    read_chart_data(&chart).unwrap().1.categories,
                    data.categories
                );
                let package = OpcPackage::from_reader(std::io::Cursor::new(book)).unwrap();
                let sheet = String::from_utf8(
                    package
                        .get_part("/xl/worksheets/sheet1.xml")
                        .unwrap()
                        .to_vec(),
                )
                .unwrap();
                assert!(sheet.contains("<v>8</v>"));
                assert!(sheet.contains("<v>10</v>"));
                assert!(sheet.contains("East"));
            }
        }
    }

    #[test]
    fn fx215_surviving_series_and_workbook_opaque_payload() {
        let original = ChartData {
            categories: vec!["North".into(), "South".into()],
            series: vec![ChartSeries::new("Revenue", vec![1.0, 2.0])],
            ..ChartData::default()
        };
        let (xml, workbook) =
            authored_chart_parts(ChartKind::Bar, &original, "rIdWorkbook").unwrap();
        let source=String::from_utf8(xml).unwrap().replace("<c:chartSpace ","<c:chartSpace xmlns:f=\"urn:foreign\" f:keep='root' ").replace("<c:ser ","<c:ser f:keep='series' ").replace("<c:idx", "<f:opaque data='exact'/><c:idx").replace("</c:ser>","<c:extLst><c:ext uri='producer'><f:payload value='retain'/></c:ext></c:extLst></c:ser>");
        assert!(source.contains("f:keep='series'"));
        assert!(source.contains("<f:opaque data='exact'/>"));
        let data = ChartData {
            categories: vec!["West".into()],
            series: vec![ChartSeries::new("Changed", vec![9.0])],
            ..ChartData::default()
        };
        let (changed, _) = replace_chart_data(source.as_bytes(), &workbook, &data).unwrap();
        let changed = String::from_utf8(changed).unwrap();
        for exact in [
            "f:keep='root'",
            "f:keep='series'",
            "<f:opaque data='exact'/>",
            "<c:extLst><c:ext uri='producer'><f:payload value='retain'/></c:ext></c:extLst>",
        ] {
            assert!(changed.contains(exact), "{exact}");
        }
        let space = CT_ChartSpace::from_xml(changed.as_bytes()).unwrap();
        assert_eq!(space.chart.plot_area.series().unwrap()[0].index, 0);
        let no_op = replace_chart_data(source.as_bytes(), &workbook, &original).unwrap();
        assert_eq!(no_op.0, source.as_bytes());
        assert_eq!(no_op.1, workbook);
    }

    #[test]
    fn fx215_all_seven_families_replace_data_without_changing_kind() {
        let original = ChartData {
            categories: vec!["1".into(), "2".into()],
            series: vec![ChartSeries::new("Old", vec![1.0, 2.0])],
            ..ChartData::default()
        };
        let data = ChartData {
            categories: vec!["3".into(), "4".into(), "5".into()],
            series: vec![ChartSeries::new("New", vec![0.25, 0.5, 0.75])],
            number_format: Some("0.0%".into()),
            ..ChartData::default()
        };
        for kind in [
            ChartKind::Bar,
            ChartKind::Line,
            ChartKind::Pie,
            ChartKind::Doughnut,
            ChartKind::Area,
            ChartKind::Scatter,
            ChartKind::Radar,
        ] {
            let (chart, book) = authored_chart_parts(kind, &original, "rIdWorkbook").unwrap();
            let (updated, workbook) = replace_chart_data(&chart, &book, &data).unwrap();
            let (actual, projected) = read_chart_data(&updated).unwrap();
            assert_eq!(actual, kind);
            assert_eq!(projected.categories, data.categories);
            assert_eq!(projected.series, data.series);
            assert_eq!(projected.number_format, data.number_format);
            let package = OpcPackage::from_reader(std::io::Cursor::new(workbook)).unwrap();
            let styles =
                String::from_utf8(package.get_part("/xl/styles.xml").unwrap().to_vec()).unwrap();
            assert!(styles.contains("formatCode=\"0.0%\""));
        }
    }
    #[test]
    fn fx215_qualified_corpus_replacement_cardinalities() {
        let corpus = corpus_dir();
        assert!(corpus.is_dir(), "F-X215 required corpus is missing");
        for deck in ["bar-chart.pptx", "line-chart.pptx", "chart-picture-bg.pptx"] {
            let path = corpus.join(deck);
            let expected = MANIFEST
                .lines()
                .find(|line| line.starts_with(&format!("{deck}\t")))
                .unwrap()
                .split('\t')
                .nth(2)
                .unwrap();
            assert_eq!(sha256(&path), expected);
            let package = OpcPackage::open(&path).unwrap();
            let chart_part = "/ppt/charts/chart1.xml";
            let chart = package.get_part(chart_part).unwrap();
            let (kind, original) = read_chart_data(chart).unwrap();
            let workbook_id = chart_workbook_relationship_id(chart).unwrap().unwrap();
            let rel = package
                .get_part_rels(chart_part)
                .unwrap()
                .items
                .iter()
                .find(|rel| rel.id == workbook_id)
                .unwrap();
            assert_eq!(rel.rel_type, oxml_opc::relationship::rel_types::PACKAGE);
            assert_ne!(rel.target_mode.as_deref(), Some("External"));
            let workbook_part = OpcPackage::resolve_rel_target(chart_part, &rel.target);
            let workbook = package.get_part(&workbook_part).unwrap();
            let mut variants = Vec::new();
            if original.series.len() > 1 {
                let mut fewer = original.clone();
                fewer.series.pop();
                variants.push(("fewer", fewer));
            }
            let mut more = original.clone();
            more.series.push(ChartSeries::new(
                "Added exact values",
                (0..more.categories.len())
                    .map(|index| 100.0 + index as f64)
                    .collect(),
            ));
            variants.push(("more", more));
            let mut categories = original.clone();
            categories.categories.push("Added category".into());
            for entry in &mut categories.series {
                entry.values.push(777.0);
            }
            variants.push(("categories", categories));
            for (label, data) in variants {
                let (changed, book) = replace_chart_data(chart, workbook, &data)
                    .unwrap_or_else(|error| panic!("{deck}/{label}: {error}"));
                let (actual, projection) = read_chart_data(&changed).unwrap();
                assert_eq!(actual, kind);
                assert_eq!(projection.categories, data.categories);
                assert_eq!(projection.series, data.series);
                let mut candidate = package.clone();
                candidate.set_part(chart_part, changed);
                candidate.set_part(&workbook_part, book);
                let mut bytes = std::io::Cursor::new(Vec::new());
                candidate.write_to(&mut bytes).unwrap();
                if let Some(directory) = std::env::var_os("RDOCX_FX215_CANDIDATES_DIR") {
                    let directory = PathBuf::from(directory);
                    fs::create_dir_all(&directory).unwrap();
                    fs::write(
                        directory.join(format!("{deck}-{label}.pptx")),
                        bytes.get_ref(),
                    )
                    .unwrap();
                }
                let reopened =
                    OpcPackage::from_reader(std::io::Cursor::new(bytes.into_inner())).unwrap();
                for (part, source) in &package.parts {
                    if part != chart_part && part != &workbook_part {
                        assert_eq!(
                            reopened.get_part(part).unwrap(),
                            source.as_slice(),
                            "{deck}/{label}: {part}"
                        );
                    }
                }
                for (owner, relationships) in &package.part_rels {
                    assert_eq!(
                        reopened.get_part_rels(owner).unwrap().to_xml().unwrap(),
                        relationships.to_xml().unwrap()
                    );
                }
                let old_book = OpcPackage::from_reader(std::io::Cursor::new(workbook)).unwrap();
                let new_book = OpcPackage::from_reader(std::io::Cursor::new(
                    reopened.get_part(&workbook_part).unwrap(),
                ))
                .unwrap();
                for (part, source) in &old_book.parts {
                    if part != "/xl/worksheets/sheet1.xml" && part != "/xl/styles.xml" {
                        assert_eq!(
                            new_book.get_part(part).unwrap(),
                            source.as_slice(),
                            "{deck}/{label}: workbook {part}"
                        );
                    }
                }
                eprintln!("F-X215 corpus {deck}/{label} qualified cache and workbook candidate");
            }
        }
    }
    #[test]
    fn fx215_sparse_cache_projection_retains_missing_values() {
        let plot = format!(
            r#"<q:barChart><q:barDir val="col"/><q:grouping val="clustered"/>{}<q:axId val="-1884094432"/><q:axId val="-1884097184"/></q:barChart>"#,
            sparse_category_series()
        );
        let xml = chart_with_plot(&plot);
        let (_, data) = read_chart_data(xml.as_bytes()).unwrap();
        assert_eq!(data.categories, vec!["North", "", "West"]);
        assert_eq!(data.series[0].values[0], 1.0);
        assert!(data.series[0].values[1].is_nan());
        assert_eq!(data.series[0].values[2], 2.0);
    }

    #[test]
    fn fx215_invalid_data_and_external_formula_preserve_inputs() {
        let original = ChartData {
            categories: vec!["North".into(), "South".into()],
            series: vec![ChartSeries::new("Revenue", vec![1.0, 2.0])],
            ..ChartData::default()
        };
        let (xml, book) = authored_chart_parts(ChartKind::Bar, &original, "rIdWorkbook").unwrap();
        let chart_source = xml.clone();
        let book_source = book.clone();
        let invalid = ChartData {
            categories: original.categories.clone(),
            series: vec![ChartSeries::new("Bad", vec![f64::NAN, 1.0])],
            ..ChartData::default()
        };
        assert!(replace_chart_data(&xml, &book, &invalid).is_err());
        assert_eq!(xml, chart_source);
        assert_eq!(book, book_source);
        let external = String::from_utf8(xml.clone())
            .unwrap()
            .replace("Sheet1!", "'[1]Sheet1'!");
        let changed = ChartData {
            categories: original.categories.clone(),
            series: vec![ChartSeries::new("New", vec![8.0, 9.0])],
            ..ChartData::default()
        };
        let error = replace_chart_data(external.as_bytes(), &book, &changed).unwrap_err();
        assert!(error.to_string().contains("external workbook formula"));
        assert_eq!(book, book_source);
    }
    #[test]
    fn fx246_legend_position_reserves_measured_plot_space() {
        let mut outputs = Vec::new();
        for position in ["r", "b", "l"] {
            let xml = chart_with_plot(&bar_plot("")).replace(
                "</q:plotArea></q:chart>",
                &format!("</q:plotArea><q:legend><q:legendPos val=\"{position}\"/><q:overlay val=\"0\"/></q:legend></q:chart>"),
            );
            let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
            let mut fonts = FontManager::new_deterministic().unwrap();
            outputs.push(format!(
                "{:?}",
                render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap()
            ));
        }
        assert_ne!(
            outputs[0], outputs[1],
            "right and bottom legends must differ"
        );
        assert_ne!(outputs[0], outputs[2], "right and left legends must differ");
    }

    #[test]
    fn fx246_legend_mutation_preserves_opaque_source_and_order() {
        let base = chart_with_plot(&bar_plot(""));
        let payload = "<x:legendPos xmlns:x='urn:foreign' val='unknown'/><!--keep exact--><x:opaque xmlns:x='urn:foreign' literal='a &amp; b'/>";
        let xml=base.replace("</q:plotArea></q:chart>",&format!("</q:plotArea><q:legend xmlns:c='urn:foreign' producer='keep'>{payload}<q:layout/><q:overlay val='false' untouched='yes'/><q:extLst/></q:legend></q:chart>"));
        let settings = super::chart_legend_settings(xml.as_bytes()).unwrap();
        assert_eq!(
            settings,
            super::LegendSettings {
                visible: true,
                ..Default::default()
            }
        );
        let parsed = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        assert_eq!(parsed.chart.legend.as_ref().unwrap().settings, settings);
        assert_eq!(
            super::set_chart_legend(
                xml.as_bytes(),
                None,
                Some(super::LegendPosition::Right),
                Some(false)
            )
            .unwrap(),
            xml.as_bytes()
        );
        let changed = super::set_chart_legend(
            xml.as_bytes(),
            None,
            Some(super::LegendPosition::Bottom),
            Some(true),
        )
        .unwrap();
        let text = String::from_utf8(changed.clone()).unwrap();
        assert!(text.contains(payload));
        assert!(text.contains("untouched=\"yes\""));
        assert!(text.find("<c:legendPos").unwrap() < text.find("<q:layout").unwrap());
        assert!(text.find("<q:overlay").unwrap() < text.find("<q:extLst").unwrap());
        assert_eq!(
            super::chart_legend_settings(&changed).unwrap(),
            super::LegendSettings {
                visible: true,
                position: super::LegendPosition::Bottom,
                overlay: true
            }
        );
        assert!(
            super::chart_legend_settings(
                xml.replace(
                    "<q:layout/>",
                    "<q:legendPos val='l'/><q:legendPos val='r'/>"
                )
                .as_bytes()
            )
            .is_err()
        );
        assert!(
            super::chart_legend_settings(xml.replace("val='false'", "val='maybe'").as_bytes())
                .is_err()
        );
        let hidden = super::set_chart_legend(&changed, Some(false), None, None).unwrap();
        assert!(!super::chart_legend_settings(&hidden).unwrap().visible);
        assert_eq!(
            super::set_chart_legend(&hidden, None, Some(super::LegendPosition::Left), Some(true))
                .unwrap(),
            hidden
        );
        let shown = super::set_chart_legend(
            &hidden,
            Some(true),
            Some(super::LegendPosition::Top),
            Some(true),
        )
        .unwrap();
        assert_eq!(
            super::chart_legend_settings(&shown).unwrap(),
            super::LegendSettings {
                visible: true,
                position: super::LegendPosition::Top,
                overlay: true
            }
        );
    }

    #[test]
    fn fx246_overlay_and_absent_legends_keep_the_correct_plot() {
        use super::{CT_Legend, LegendPosition as P, LegendSettings};
        let mut chart = labelled_bar_chart();
        let bounds = chart_bounds();
        let full = super::geometry_plot_bounds(bounds).unwrap();
        let plot = chart.chart.plot_area.plots().unwrap()[0].clone();
        let mut fonts = FontManager::new_deterministic().unwrap();
        for position in [P::Right, P::Left, P::Top, P::Bottom, P::TopRight] {
            chart.chart.legend = Some(CT_Legend {
                settings: LegendSettings {
                    visible: true,
                    position,
                    overlay: false,
                },
                ..Default::default()
            });
            let layout = super::layout_legend(&chart.chart, &plot, bounds, &mut fonts).unwrap();
            for (key, label) in layout.keys.iter().zip(&layout.labels) {
                let right = label.origin.x + label.advances.iter().sum::<f64>();
                assert!(key.x >= bounds.x && right <= bounds.x + bounds.width);
                let outside = key.x + key.width <= layout.plot.x
                    || key.x >= layout.plot.x + layout.plot.width
                    || key.y + key.height <= layout.plot.y
                    || key.y >= layout.plot.y + layout.plot.height;
                assert!(outside, "non-overlay {position:?}");
                assert!(label.origin.y >= bounds.y && label.origin.y <= bounds.y + bounds.height);
            }
            chart.chart.legend.as_mut().unwrap().settings.overlay = true;
            let overlay = super::layout_legend(&chart.chart, &plot, bounds, &mut fonts).unwrap();
            assert_eq!(overlay.plot, full);
            assert!(
                overlay.keys.iter().any(|key| key.x < full.x + full.width
                    && key.x + key.width > full.x
                    && key.y < full.y + full.height
                    && key.y + key.height > full.y),
                "negative control moved inside the plot must be rejected by the non-overlap observer"
            );
        }
        chart.chart.legend = None;
        let absent = super::layout_legend(&chart.chart, &plot, bounds, &mut fonts).unwrap();
        assert_eq!(absent.plot, full);
        assert!(absent.keys.is_empty());
    }

    #[test]
    fn fx246_legend_labels_fit_bounded_chart_geometry() {
        let mut chart = labelled_bar_chart();
        if let Plot::Bar { series, .. } = &mut chart.chart.plot_area.plots_mut().unwrap()[0] {
            series[0].name.as_mut().unwrap().values[0] =
                "A legend considerably wider than fifty eight points".into();
        }
        let mut fonts = FontManager::new_deterministic().unwrap();
        assert!(
            render_chart(&chart.chart, chart_bounds(), &mut fonts).is_err(),
            "a chart too narrow for its label refuses explicitly"
        );
        let wide = Rect {
            width: 600.0,
            ..chart_bounds()
        };
        let group = render_chart(&chart.chart, wide, &mut fonts).unwrap();
        assert!(format!("{group:?}").contains("considerably wider"));
    }
    #[test]
    fn fx246_legend_scalar_defaults_and_local_shadows_are_qualified() {
        let base = chart_with_plot(&bar_plot(""));
        for (children, overlay) in [
            ("<q:legendPos/><q:overlay/>", true),
            (
                "<q:legendPos xmlns:q='urn:foreign' val='not owned'/><q:overlay val='0'/>",
                false,
            ),
            (
                "<c:legendPos xmlns:c='urn:foreign' val='not owned'/>",
                false,
            ),
        ] {
            let xml = base.replace(
                "</q:plotArea></q:chart>",
                &format!("</q:plotArea><q:legend>{children}</q:legend></q:chart>"),
            );
            let settings = super::chart_legend_settings(xml.as_bytes()).unwrap();
            assert_eq!(settings.position, super::LegendPosition::Right);
            assert_eq!(settings.overlay, overlay);
            assert_eq!(
                CT_ChartSpace::from_xml(xml.as_bytes())
                    .unwrap()
                    .chart
                    .legend
                    .unwrap()
                    .settings,
                settings
            );
        }
    }
    #[test]
    fn fx246_legend_entrypoints_require_one_well_formed_xml_document() {
        let source = chart_with_plot(&bar_plot(""));
        for invalid in [
            format!("{source}NOT_XML_DOCUMENT_CONTENT"),
            format!("NOT_XML_DOCUMENT_CONTENT{source}"),
            format!("{source}<![CDATA[tail]]>"),
            format!("{source}&amp;"),
            format!("{source}{source}"),
            format!("<!--prefix--><?xml version='1.0'?>{source}"),
            source.replace("</q:chartSpace>", "<u:opaque/></q:chartSpace>"),
            source.replace(
                "</q:chartSpace>",
                "<x:opaque xmlns:z='urn:producer' x:a='1' z:a='2'/></q:chartSpace>",
            ),
        ] {
            assert!(
                super::chart_legend_settings(invalid.as_bytes()).is_err(),
                "getter admitted {invalid}"
            );
            assert!(
                super::set_chart_legend(
                    invalid.as_bytes(),
                    Some(true),
                    Some(super::LegendPosition::Left),
                    None
                )
                .is_err(),
                "setter admitted {invalid}"
            );
        }
        let valid = format!(
            "<?xml version='1.0'?><!--prolog-->{source}\n<!--tail--><?producer preserved?>"
        );
        assert_eq!(
            super::set_chart_legend(valid.as_bytes(), None, None, None).unwrap(),
            valid.as_bytes()
        );
    }

    #[test]
    fn fx246_nominal_legend_metrics_match_independent_native_components() {
        let chart = labelled_bar_chart();
        let plot = &chart.chart.plot_area.plots().unwrap()[0];
        let mut fonts = FontManager::new_deterministic().unwrap();
        let layout = super::layout_legend(&chart.chart, plot, chart_bounds(), &mut fonts).unwrap();
        // Frozen Word16.113.2 and PowerPoint16.113.4, explicit Aptos9pt
        // legend controls. Absolute position and cropped paint are separately
        // qualified from actual PDFs with the same one-point bound.
        assert!((layout.keys[0].width - 4.9433).abs() <= 1.0);
        assert!((layout.labels[0].origin.x - layout.keys[0].x - 7.0399).abs() <= 1.0);
        assert!((layout.keys[0].height - 4.9433).abs() <= 1.0);
        let mut multiple = four_series_bar_chart();
        multiple.chart.legend = Some(super::CT_Legend::default());
        let plot = &multiple.chart.plot_area.plots().unwrap()[0];
        let layout =
            super::layout_legend(&multiple.chart, plot, chart_bounds(), &mut fonts).unwrap();
        for pair in layout.keys.windows(2) {
            assert!((pair[1].y - pair[0].y - 16.875).abs() <= 1.0);
        }
    }
    #[test]
    fn fx281_number_format_approved_literals_and_grouping() {
        for (code, expected) in [
            ("#,##0", "1,820"),
            ("$#,##0", "$1,820"),
            ("\"EUR \"#,##0", "EUR 1,820"),
            ("# ##0", "1 820"),
        ] {
            assert_eq!(
                NumberFormat::new(code.to_owned(), false)
                    .unwrap()
                    .format_value(1820.0)
                    .unwrap(),
                expected
            );
        }
    }
    #[test]
    fn fx281_extra_axis_ids_remain_raw_after_two_typed_ids() {
        for extra in [
            r#"<q:axId val="99999"/>"#,
            r#"<q:axId val="-1884094432"/><q:axId val="99999"/>"#,
        ] {
            let series = plot_series(0);
            let area = format!(
                r#"<q:areaChart><q:grouping val="standard"/>{series}<q:axId val="-1884094432"/><q:axId val="-1884097184"/>{extra}</q:areaChart>"#
            );
            for plot in [bar_plot(extra), line_plot(extra), area] {
                let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
                let written = String::from_utf8(chart.to_xml().unwrap()).unwrap();
                assert!(written.contains(extra), "{written}");
                assert_eq!(chart, CT_ChartSpace::from_xml(written.as_bytes()).unwrap());
            }
        }
    }
    #[test]
    fn fx281_number_format_sections_tokens_refusals_and_painter_fallback() {
        for (code, value, expected) in [
            ("0 \"A/P\"", 1.0, "1 A/P"),
            ("General", 1820.0, "1820"),
            ("#,##0.0", 1820.0, "1,820.0"),
            ("0.0%", 0.256, "25.6%"),
            ("0.0#", -12.64, "-12.64"),
            ("0.00", -12.645, "-12.64"),
            ("0;[rEd](0);\"zero\"", 0.0, "zero"),
            ("0;[Red](0);\"zero\"", -12.0, "(12)"),
            ("0;-0", -2.0, "-2"),
            ("0\\;0", 12.0, "1;2"),
            ("\"a;b\"0", 1.0, "a;b1"),
            ("\"A\"\"B\"0", 1.0, "A\"B1"),
            ("[$USD-409]0", 1.0, "USD1"),
            ("[$US-Dollar]0", 1.0, "US-Dollar1"),
            ("0,,.0", 1_820_000.0, "1.8"),
            ("#,##,##0", 1_234_567.0, "1,234,567"),
            ("0.##", 1.2, "1.2"),
            ("0.??", 1.0, "1"),
            ("0_)*x", 1.0, "1 "),
            ("0;", -1.0, ""),
            ("#,##0;(#,##0);0;\"text\"", 1820.0, "1,820"),
        ] {
            assert_eq!(
                NumberFormat::new(code.into(), false)
                    .unwrap()
                    .format_value(value)
                    .unwrap(),
                expected,
                "code={code},value={value}"
            );
        }
        assert!(
            NumberFormat::new(String::new(), false)
                .unwrap()
                .format_value(1820.0)
                .is_err()
        );
        for code in [
            "0 A/P",
            "yyyy-mm-dd",
            "0.00E+00",
            "# ?/?",
            "[>1000]#,##0",
            "@",
            "0;0;0;@;0",
            "0;General",
            "[Color1]0",
            "0..0",
            "\"unterminated",
        ] {
            let format = NumberFormat::new(code.into(), false).unwrap();
            assert!(format.format_value(1820.0).is_err(), "{code}");
            assert_eq!(super::format_or_general(&format, 1820.0).unwrap(), "1820");
            assert!(super::format_or_general(&format, f64::NAN).is_err());
        }
        let plot=bar_plot("").replace("<q:dLbls><q:showVal val=\"1\"/></q:dLbls>","<q:dLbls><q:numFmt formatCode=\"yyyy\" sourceLinked=\"0\"/><q:showVal val=\"1\"/></q:dLbls>");
        let xml = chart_with_plot(&plot);
        let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        let before = chart.to_xml().unwrap();
        let mut fonts = FontManager::new_deterministic().unwrap();
        render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        assert_eq!(
            super::unsupported_number_formats(&chart.chart).unwrap(),
            ["yyyy"]
        );
        assert_eq!(before, chart.to_xml().unwrap());
    }
    #[test]
    fn fx281_refused_format_diagnostics_keep_labels_categories_physical_points_axes_order() {
        let labels = r#"<q:dLbls><q:dLbl><q:idx val="9"/><q:numFmt formatCode="hh" sourceLinked="0"/></q:dLbl><q:dLbl><q:idx val="1"/><q:numFmt formatCode="dd" sourceLinked="0"/></q:dLbl><q:numFmt formatCode="yyyy" sourceLinked="0"/><q:showVal val="1"/></q:dLbls>"#;
        let mut plot = bar_plot("").replace("<q:dLbls><q:showVal val=\"1\"/></q:dLbls>", labels);
        plot = plot.replace(
            "</q:ser>",
            r#"<q:dLbls><q:numFmt formatCode="mm" sourceLinked="0"/></q:dLbls></q:ser>"#,
        );
        let a = plot.find("<q:cat>").unwrap();
        let b = plot[a..].find("</q:cat>").unwrap() + a + 8;
        plot.replace_range(a..b,r#"<q:cat><q:numRef><q:f>Sheet1!$A$2:$A$3</q:f><q:numCache><q:formatCode>0E+00</q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>1</q:v></q:pt><q:pt idx="1"><q:v>2</q:v></q:pt></q:numCache></q:numRef></q:cat>"#);
        let xml = chart_with_plot(&plot).replace(
            r#"<q:crossAx val="-1884094432"/>"#,
            r#"<q:numFmt formatCode="ss" sourceLinked="0"/><q:crossAx val="-1884094432"/>"#,
        );
        let chart = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
        assert_eq!(
            super::unsupported_number_formats(&chart.chart).unwrap(),
            ["yyyy", "mm", "0E+00", "hh", "dd", "ss"]
        );
    }
    #[test]
    fn fx281_title_reader_resolves_complete_part_paths_aliases_shadowing_and_empty_rich() {
        let rich = r#"<q:rich><d:p><d:r><d:t>Qua&amp;</d:t></d:r><d:fld><d:t><![CDATA[R]]></d:t></d:fld></d:p></q:rich>"#;
        let cache = r#"<q:strRef><q:strCache><q:pt idx="9"><q:v>Cache</q:v></q:pt><q:pt idx="1"><q:v>Next</q:v></q:pt></q:strCache></q:strRef>"#;
        for (tx, expected) in [
            (format!("{cache}{rich}"), Some("Qua&R")),
            (cache.into(), Some("CacheNext")),
            (format!("{cache}<q:rich/>"), None),
            (
                format!(
                    "{cache}<q:rich><d:p><x:opaque><d:r><d:t>wrong</d:t></d:r></x:opaque></d:p></q:rich>"
                ),
                None,
            ),
            (
                "<q:rich><d:p><d:r><d:t> </d:t></d:r></d:p></q:rich>".into(),
                Some(" "),
            ),
            (
                format!(
                    "{cache}<q:rich xmlns:q=\"urn:foreign\"><d:p><d:r><d:t>wrong</d:t></d:r></d:p></q:rich>"
                ),
                Some("CacheNext"),
            ),
        ] {
            let title = format!(
                "<q:title><q:tx>{tx}</q:tx><q:extLst><d:t>wrong</d:t></q:extLst></q:title>"
            );
            let xml = chart_with_plot(&bar_plot(""))
                .replace("<q:chart>", &format!("<q:chart xmlns:d=\"{A_NS}\">{title}"));
            let source = xml.as_bytes().to_vec();
            let chart = CT_ChartSpace::from_xml(&source).unwrap();
            let before = chart.to_xml().unwrap();
            assert_eq!(
                super::chart_plain_title(&source).unwrap().as_deref(),
                expected
            );
            assert_eq!(source, xml.as_bytes());
            assert_eq!(before, chart.to_xml().unwrap());
        }
        assert_eq!(
            super::chart_plain_title(chart_with_plot(&bar_plot("")).as_bytes()).unwrap(),
            None
        );
        assert!(super::chart_plain_title(b"<q:chartSpace").is_err());
    }
    #[test]
    fn fx281_checked_chart_data_refuses_empty_without_rejecting_stored_fallbacks() {
        let mut data = ChartData {
            categories: vec!["North".to_owned()],
            series: vec![ChartSeries::new("Revenue".to_owned(), vec![1820.0])],
            ..ChartData::default()
        };
        let (original, workbook) = authored_chart_parts(ChartKind::Bar, &data, "rId1").unwrap();
        data.number_format = Some(String::new());
        assert!(authored_chart_parts(ChartKind::Bar, &data, "rId1").is_err());
        assert!(replace_chart_data(&original, &workbook, &data).is_err());
        assert_eq!(read_chart_data(&original).unwrap().1.number_format, None);
        for format in [None, Some("General"), Some("yyyy-mm-dd")] {
            data.number_format = format.map(str::to_owned);
            let (xml, _) = authored_chart_parts(ChartKind::Bar, &data, "rId1").unwrap();
            let chart = CT_ChartSpace::from_xml(&xml).unwrap();
            let mut fonts = FontManager::new_deterministic().unwrap();
            render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
            let expected = if format == Some("yyyy-mm-dd") {
                vec!["yyyy-mm-dd"]
            } else {
                Vec::new()
            };
            assert_eq!(
                super::unsupported_number_formats(&chart.chart).unwrap(),
                expected
            );
            assert!(replace_chart_data(&original, &workbook, &data).is_ok());
        }
    }

    #[test]
    fn fx281_empty_format_is_stored_but_projection_refuses_and_chart_uses_general() {
        let plot=bar_plot("").replace("<q:dLbls><q:showVal val=\"1\"/></q:dLbls>","<q:dLbls><q:numFmt formatCode=\"\" sourceLinked=\"0\"/><q:showVal val=\"1\"/></q:dLbls>");
        let xml = chart_with_plot(&plot);
        let chart = CT_ChartSpace::from_xml(xml.as_bytes())
            .expect("an explicitly empty stored formatCode must reach the fallback painter");
        for plot in chart.chart.plot_area.plots().unwrap() {
            plot.validate().unwrap();
        }
        assert!(
            NumberFormat::new(String::new(), false)
                .unwrap()
                .format_value(1820.0)
                .is_err()
        );
        let mut fonts = FontManager::new_deterministic().unwrap();
        render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        assert_eq!(
            super::unsupported_number_formats(&chart.chart).unwrap(),
            [""]
        );
        let saved = chart.to_xml().unwrap();
        assert!(
            std::str::from_utf8(&saved)
                .unwrap()
                .contains("formatCode=\"\"")
        );
        let reopened = CT_ChartSpace::from_xml(&saved).unwrap();
        for plot in reopened.chart.plot_area.plots().unwrap() {
            plot.validate().unwrap();
        }
        assert_eq!(
            super::unsupported_number_formats(&reopened.chart).unwrap(),
            [""]
        );
        assert_eq!(saved, reopened.to_xml().unwrap());
        let mut plot = bar_plot("");
        let a = plot.find("<q:cat>").unwrap();
        let b = plot[a..].find("</q:cat>").unwrap() + a + 8;
        plot.replace_range(a..b,r#"<q:cat><q:numRef><q:f>Sheet1!$A$2:$A$3</q:f><q:numCache><q:formatCode></q:formatCode><q:ptCount val="2"/><q:pt idx="0"><q:v>1</q:v></q:pt><q:pt idx="1"><q:v>2</q:v></q:pt></q:numCache></q:numRef></q:cat>"#);
        let chart = CT_ChartSpace::from_xml(chart_with_plot(&plot).as_bytes()).unwrap();
        for plot in chart.chart.plot_area.plots().unwrap() {
            plot.validate().unwrap();
        }
        render_chart(&chart.chart, chart_bounds(), &mut fonts).unwrap();
        assert_eq!(
            super::unsupported_number_formats(&chart.chart).unwrap(),
            [""]
        );
        let saved = chart.to_xml().unwrap();
        let reopened = CT_ChartSpace::from_xml(&saved).unwrap();
        assert_eq!(
            super::unsupported_number_formats(&reopened.chart).unwrap(),
            [""]
        );
        assert_eq!(saved, reopened.to_xml().unwrap());
    }

    #[test]
    fn chart_log_axis_authoring_round_trips_and_renders_natively() {
        let data = ChartData {
            categories: vec!["1".into(), "10".into(), "100".into()],
            series: vec![ChartSeries::new("Curve", vec![1.0, 10.0, 100.0])],
            x_log_base: Some(10.0),
            y_log_base: Some(10.0),
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Scatter, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert_eq!(
            text.matches(r#"<c:logBase val="10"/>"#).count(),
            2,
            "{text}"
        );

        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let geom = render_geometry(&parsed.chart, chart_bounds()).unwrap();
        assert!(!geom.elements.is_empty());

        // Check equidistant log10 coordinate mapping for 1, 10, 100.
        let bounds = chart_bounds();
        let domain = Domain {
            min: 1.0,
            max: 100.0,
        };
        let y1 = super::map_y_scaled(1.0, domain, bounds, Orientation::MinMax, Some(10.0)).unwrap();
        let y10 =
            super::map_y_scaled(10.0, domain, bounds, Orientation::MinMax, Some(10.0)).unwrap();
        let y100 =
            super::map_y_scaled(100.0, domain, bounds, Orientation::MinMax, Some(10.0)).unwrap();
        assert!(((y1 - y10) - (y10 - y100)).abs() < 1e-6);

        // Invalid log base (< 2.0 or NaN) and x_log_base on non-Scatter fail validation.
        for bad in [1.0, 0.5, 1001.0, f64::NAN] {
            let invalid = ChartData {
                categories: vec!["A".into()],
                series: vec![ChartSeries::new("S", vec![10.0])],
                y_log_base: Some(bad),
                ..Default::default()
            };
            assert!(authored_chart_parts(ChartKind::Line, &invalid, "rId1").is_err());
        }
        let wrong_kind = ChartData {
            categories: vec!["A".into()],
            series: vec![ChartSeries::new("S", vec![10.0])],
            x_log_base: Some(10.0),
            ..Default::default()
        };
        assert!(authored_chart_parts(ChartKind::Bar, &wrong_kind, "rId1").is_err());
    }

    #[test]
    fn chart_crosses_min_serializes_once_and_claims_on_parse() {
        let data = ChartData {
            categories: vec!["Q1".into(), "Q2".into()],
            series: vec![ChartSeries::new("Loss", vec![-10.0, -25.0])],
            crosses_x_axis: Some(Crosses::Min),
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Bar, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert_eq!(
            text.matches(r#"<c:crosses val="min"/>"#).count(),
            1,
            "{text}"
        );

        // Round-trip must keep exactly one c:crosses (claimed into typed Axis::crosses).
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let axes = parsed.chart.plot_area.axes().unwrap();
        assert_eq!(axes[1].crosses, Some(Crosses::Min));
        let resaved = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert_eq!(
            resaved.matches(r#"<c:crosses val="min"/>"#).count(),
            1,
            "{resaved}"
        );
    }

    #[test]
    fn chart_rounded_corners_emits_before_chart_in_schema_order() {
        let default_data = ChartData {
            categories: vec!["A".into()],
            series: vec![ChartSeries::new("S", vec![1.0])],
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Bar, &default_data, "rId1").unwrap();
        let text = String::from_utf8(xml).unwrap();
        let rc_pos = text
            .find(r#"<c:roundedCorners val="0"/>"#)
            .expect("default roundedCorners val=0");
        let chart_pos = text.find("<c:chart>").expect("c:chart");
        assert!(
            rc_pos < chart_pos,
            "roundedCorners must precede c:chart: {text}"
        );

        let opt_in = ChartData {
            rounded_corners: Some(true),
            ..default_data
        };
        let (xml_true, _) = authored_chart_parts(ChartKind::Bar, &opt_in, "rId1").unwrap();
        let text_true = String::from_utf8(xml_true).unwrap();
        assert!(
            text_true.contains(r#"<c:roundedCorners val="1"/>"#),
            "{text_true}"
        );
    }

    #[test]
    fn chart_fonts_serialize_into_title_axes_and_legend_txpr() {
        let data = ChartData {
            categories: vec!["A".into(), "B".into()],
            series: vec![
                ChartSeries::new("S1", vec![1.0, 2.0]),
                ChartSeries::new("S2", vec![2.0, 3.0]),
            ],
            category_axis_title: Some("X Title".into()),
            value_axis_title: Some("Y Title".into()),
            axis_title_font: Some(ChartFont {
                name: Some("Calibri".into()),
                size_pt: Some(10.0),
                color: Some(RgbColor::new(0x11, 0x22, 0x33)),
            }),
            tick_label_font: Some(ChartFont {
                name: Some("Arial".into()),
                size_pt: Some(8.5),
                color: Some(RgbColor::new(0x44, 0x55, 0x66)),
            }),
            legend_font: Some(ChartFont {
                name: Some("Georgia".into()),
                size_pt: Some(9.0),
                color: Some(RgbColor::new(0x77, 0x88, 0x99)),
            }),
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Line, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert!(text.contains(r#"sz="1000""#), "{text}");
        assert!(text.contains(r#"typeface="Calibri""#), "{text}");
        assert!(text.contains(r#"val="112233""#), "{text}");
        assert!(text.contains(r#"sz="850""#), "{text}");
        assert!(text.contains(r#"typeface="Arial""#), "{text}");
        assert!(text.contains(r#"sz="900""#), "{text}");
        assert!(text.contains(r#"typeface="Georgia""#), "{text}");
        // Round-trips cleanly.
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        assert!(parsed.to_xml().is_ok());
    }

    #[test]
    fn chart_legend_position_emits_overlay_zero_and_reserves_space() {
        let data = ChartData {
            categories: vec!["A".into(), "B".into()],
            series: vec![ChartSeries::new("OnlySeries", vec![5.0, 10.0])],
            legend_position: Some(LegendPosition::Bottom),
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Bar, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert!(
            text.contains(r#"<c:legendPos val="b"/><c:layout/><c:overlay val="0"/>"#),
            "{text}"
        );
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let plots_with = parsed.chart.plot_area.plots().unwrap();
        let mut fonts = FontManager::new_deterministic().unwrap();
        let legend_with =
            super::layout_legend(&parsed.chart, &plots_with[0], chart_bounds(), &mut fonts)
                .unwrap();
        render_chart(&parsed.chart, chart_bounds(), &mut fonts).unwrap();

        let no_legend = ChartData {
            legend_position: None,
            ..data
        };
        let (xml_no_leg, _) = authored_chart_parts(ChartKind::Bar, &no_legend, "rId1").unwrap();
        let parsed_no_leg = CT_ChartSpace::from_xml(&xml_no_leg).unwrap();
        let plots_without = parsed_no_leg.chart.plot_area.plots().unwrap();
        let legend_without = super::layout_legend(
            &parsed_no_leg.chart,
            &plots_without[0],
            chart_bounds(),
            &mut fonts,
        )
        .unwrap();
        assert!(
            legend_with.plot.height < legend_without.plot.height,
            "bottom legend with overlay=0 must reserve vertical space below plot"
        );
    }

    #[test]
    fn chart_series_style_emits_color_width_and_dash_in_sppr() {
        let data = ChartData {
            categories: vec!["Q1".into(), "Q2".into(), "Q3".into()],
            series: vec![ChartSeries {
                name: "Forecast".into(),
                values: vec![10.0, 20.0, 30.0],
                style: Some(SeriesStyle {
                    color: Some(RgbColor::new(0x1B, 0x36, 0x5D)),
                    line_width_pt: Some(2.5),
                    line_dash: Some(LineDash::Dash),
                    marker: None,
                }),
                trendline: None,
            }],
            palette: vec![RgbColor::new(0xFF, 0x00, 0x00)],
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Line, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert!(text.contains(r#"w="31750""#), "{text}");
        assert!(text.contains(r#"<a:prstDash val="dash"/>"#), "{text}");
        assert!(text.contains(r#"val="1B365D""#), "{text}");
        assert!(
            !text.contains(r#"val="FF0000""#),
            "per-series color must override palette: {text}"
        );

        // Native rendering honors width and dash cleanly.
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let geom = render_geometry(&parsed.chart, chart_bounds()).unwrap();
        assert!(!geom.elements.is_empty());

        // Invalid line_width_pt fails validation.
        let bad = ChartData {
            categories: vec!["Q1".into()],
            series: vec![ChartSeries {
                name: "Bad".into(),
                values: vec![1.0],
                style: Some(SeriesStyle {
                    line_width_pt: Some(-1.0),
                    ..Default::default()
                }),
                trendline: None,
            }],
            ..Default::default()
        };
        assert!(authored_chart_parts(ChartKind::Line, &bad, "rId1").is_err());
    }

    #[test]
    fn chart_series_marker_distinguishes_none_symbol_from_absent() {
        let data = ChartData {
            categories: vec!["1".into(), "2".into()],
            series: vec![
                ChartSeries::new("Default", vec![1.0, 2.0]),
                ChartSeries {
                    name: "Hidden".into(),
                    values: vec![2.0, 3.0],
                    style: Some(SeriesStyle {
                        marker: Some(MarkerStyle {
                            symbol: MarkerSymbol::None,
                            size_pt: None,
                            color: None,
                        }),
                        ..Default::default()
                    }),
                    trendline: None,
                },
                ChartSeries {
                    name: "Styled".into(),
                    values: vec![3.0, 4.0],
                    style: Some(SeriesStyle {
                        marker: Some(MarkerStyle {
                            symbol: MarkerSymbol::Circle,
                            size_pt: Some(6),
                            color: Some(RgbColor::new(0x11, 0xAA, 0x22)),
                        }),
                        ..Default::default()
                    }),
                    trendline: None,
                },
            ],
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Scatter, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert_eq!(text.matches("<c:marker>").count(), 2, "{text}");
        assert!(
            text.contains(r#"<c:marker><c:symbol val="none"/></c:marker>"#),
            "{text}"
        );
        assert!(
            text.contains(r#"<c:symbol val="circle"/><c:size val="6"/>"#),
            "{text}"
        );
        assert!(text.contains(r#"val="11AA22""#), "{text}");

        // Round-trip must claim typed markers and emit zero duplicates.
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let series = parsed.chart.plot_area.series().unwrap();
        assert_eq!(series[0].marker, None);
        assert_eq!(
            series[1].marker.as_ref().map(|m| m.symbol),
            Some(MarkerSymbol::None)
        );
        assert_eq!(series[2].marker.as_ref().map(|m| m.size_pt), Some(Some(6)));
        let resaved = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert_eq!(resaved.matches("<c:marker>").count(), 2, "{resaved}");

        // Out-of-range marker size (1 or 73) fails validation.
        for bad_size in [1u8, 73u8] {
            let bad = ChartData {
                categories: vec!["1".into()],
                series: vec![ChartSeries {
                    name: "Bad".into(),
                    values: vec![1.0],
                    style: Some(SeriesStyle {
                        marker: Some(MarkerStyle {
                            symbol: MarkerSymbol::Diamond,
                            size_pt: Some(bad_size),
                            color: None,
                        }),
                        ..Default::default()
                    }),
                    trendline: None,
                }],
                ..Default::default()
            };
            assert!(authored_chart_parts(ChartKind::Line, &bad, "rId1").is_err());
        }
    }

    #[test]
    fn chart_series_trendline_emits_in_schema_order_and_validates_order() {
        let data = ChartData {
            categories: vec!["1".into(), "2".into(), "3".into()],
            series: vec![
                ChartSeries {
                    name: "Lin".into(),
                    values: vec![1.0, 2.0, 3.0],
                    style: Some(SeriesStyle {
                        color: Some(RgbColor::new(0x11, 0x22, 0x33)),
                        marker: Some(MarkerStyle {
                            symbol: MarkerSymbol::Square,
                            size_pt: Some(5),
                            color: None,
                        }),
                        ..Default::default()
                    }),
                    trendline: Some(Trendline::Linear),
                },
                ChartSeries {
                    name: "Poly".into(),
                    values: vec![1.0, 4.0, 9.0],
                    style: None,
                    trendline: Some(Trendline::Polynomial(3)),
                },
            ],
            ..Default::default()
        };
        let (xml, _) = authored_chart_parts(ChartKind::Scatter, &data, "rId1").unwrap();
        let text = String::from_utf8(xml.clone()).unwrap();
        assert!(
            text.contains(r#"<c:trendline><c:trendlineType val="linear"/></c:trendline>"#),
            "{text}"
        );
        assert!(
            text.contains(
                r#"<c:trendline><c:trendlineType val="poly"/><c:order val="3"/></c:trendline>"#
            ),
            "{text}"
        );
        // Schema order inside first series: spPr < marker < trendline < xVal.
        let sp_pos = text.find("<c:spPr>").expect("spPr");
        let mk_pos = text.find("<c:marker>").expect("marker");
        let tl_pos = text.find("<c:trendline>").expect("trendline");
        let xv_pos = text.find("<c:xVal>").expect("xVal");
        assert!(
            sp_pos < mk_pos && mk_pos < tl_pos && tl_pos < xv_pos,
            "{text}"
        );

        // Round-trip claims typed trendlines without duplicating them.
        let parsed = CT_ChartSpace::from_xml(&xml).unwrap();
        let series = parsed.chart.plot_area.series().unwrap();
        assert_eq!(series[0].trendline, Some(Trendline::Linear));
        assert_eq!(series[1].trendline, Some(Trendline::Polynomial(3)));
        let resaved = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        assert_eq!(resaved.matches("<c:trendline>").count(), 2, "{resaved}");

        // Polynomial(1), Polynomial(7), and Pie trendlines fail validation.
        for bad_order in [1u8, 7u8] {
            let bad = ChartData {
                categories: vec!["A".into()],
                series: vec![ChartSeries {
                    name: "Bad".into(),
                    values: vec![1.0],
                    style: None,
                    trendline: Some(Trendline::Polynomial(bad_order)),
                }],
                ..Default::default()
            };
            assert!(authored_chart_parts(ChartKind::Line, &bad, "rId1").is_err());
        }
        let pie_trend = ChartData {
            categories: vec!["A".into()],
            series: vec![ChartSeries {
                name: "Slice".into(),
                values: vec![10.0],
                style: None,
                trendline: Some(Trendline::Linear),
            }],
            ..Default::default()
        };
        assert!(authored_chart_parts(ChartKind::Pie, &pie_trend, "rId1").is_err());
    }

    #[test]
    fn fx418_pptxgenjs_third_axid_renders_without_placeholder() {
        let mut fonts = FontManager::new();
        let series = plot_series(0);

        // pptxgenjs emits 3 <c:axId> children on barChart and lineChart where 2 match
        // declared axes and the 3rd is an undeclared trailing (or middle) series axis id.
        let valid_cases = [
            format!(
                r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{series}<c:axId val="-1884094432"/><c:axId val="-1884097184"/><c:axId val="999999"/></c:barChart>"#
            ),
            format!(
                r#"<c:lineChart><c:grouping val="standard"/>{series}<c:axId val="-1884094432"/><c:axId val="-1884097184"/><c:axId val="999999"/></c:lineChart>"#
            ),
            format!(
                r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{series}<c:axId val="-1884094432"/><c:axId val="999999"/><c:axId val="-1884097184"/></c:barChart>"#
            ),
        ];
        for plot_xml in valid_cases {
            let xml = chart_with_plot(&plot_xml);
            let parsed = CT_ChartSpace::from_xml(xml.as_bytes()).unwrap();
            let rendered = render_chart(&parsed.chart, chart_bounds(), &mut fonts).unwrap();
            let mut texts = Vec::new();
            let mut paths = 0usize;
            oxml_layout::walk(&rendered.children, &mut |element, _| match element {
                PositionedElement::Text(run) => texts.push(run.text.clone()),
                PositionedElement::Path(_) => paths += 1,
                _ => {}
            });
            assert!(
                !texts.iter().any(|t| t == "Unsupported chart"),
                "must not fall back to placeholder: {texts:?}"
            );
            assert!(paths > 0, "expected rendered bar/line geometry");
            let saved = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
            assert!(
                saved.contains(r#"<c:axId val="999999"/>"#),
                "raw 3rd axId must round-trip verbatim: {saved}"
            );
            assert_eq!(parsed, CT_ChartSpace::from_xml(saved.as_bytes()).unwrap());
        }

        // Negative controls (Test Matrix C1): missing declared axis in 2-axId or 3-axId chart still fails.
        let two_with_missing = chart_with_plot(&format!(
            r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{series}<c:axId val="-1884094432"/><c:axId val="999999"/></c:barChart>"#
        ));
        assert!(CT_ChartSpace::from_xml(two_with_missing.as_bytes()).is_err());

        let three_with_only_one_declared = chart_with_plot(&format!(
            r#"<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{series}<c:axId val="-1884094432"/><c:axId val="888888"/><c:axId val="999999"/></c:barChart>"#
        ));
        assert!(CT_ChartSpace::from_xml(three_with_only_one_declared.as_bytes()).is_err());
    }

    #[test]
    fn fx418_combo_bar_line_chart_renders_both_series() {
        let mut fonts = FontManager::new();
        let bar_ser = r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>60</c:v></c:pt><c:pt idx="2"><c:v>100</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#;
        let line_ser = r#"<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Margin</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>8</c:v></c:pt><c:pt idx="1"><c:v>9</c:v></c:pt><c:pt idx="2"><c:v>10</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#;

        // 1. Shared primary axes combo bar+line chart.
        let shared_xml = format!(
            r#"<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><c:chart><c:plotArea><!--keep-combo--><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{bar_ser}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/>{line_ser}<c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>"#
        );
        let shared_chart = CT_ChartSpace::from_xml(shared_xml.as_bytes()).unwrap();
        let rendered = render_chart(&shared_chart.chart, chart_bounds(), &mut fonts).unwrap();
        let plot_group = rendered
            .children
            .iter()
            .find_map(|el| match el {
                PositionedElement::Group(group) if group.clip.is_some() => Some(group),
                _ => None,
            })
            .expect("clipped plot group");
        let bar_indices: Vec<usize> = plot_group
            .children
            .iter()
            .enumerate()
            .filter_map(|(i, el)| match el {
                PositionedElement::Path(p) if p.fill.is_some() && p.stroke.is_none() => Some(i),
                _ => None,
            })
            .collect();
        let line_indices: Vec<usize> = plot_group
            .children
            .iter()
            .enumerate()
            .filter_map(|(i, el)| match el {
                PositionedElement::Path(p) if p.fill.is_none() && p.stroke.is_some() => Some(i),
                _ => None,
            })
            .collect();
        assert_eq!(bar_indices.len(), 3, "expected 3 bar rectangles");
        assert!(!line_indices.is_empty(), "expected line polyline");
        assert!(
            bar_indices.iter().max().unwrap() < line_indices.iter().min().unwrap(),
            "bars must render beneath lines"
        );
        let mut labels = Vec::new();
        oxml_layout::walk(&rendered.children, &mut |el, _| {
            if let PositionedElement::Text(run) = el {
                labels.push(run.text.clone());
            }
        });
        assert!(labels.iter().any(|l| l == "Revenue"), "{labels:?}");
        assert!(labels.iter().any(|l| l == "Margin"), "{labels:?}");
        assert!(!labels.iter().any(|l| l == "Unsupported chart"));
        let saved = String::from_utf8(shared_chart.to_xml().unwrap()).unwrap();
        assert!(
            saved.contains("<!--keep-combo-->"),
            "raw combo XML preserved"
        );

        // 2. Dual value-axis combo chart: bars on left axis (0..100), line on right axis (0..10).
        let dual_xml = format!(
            r#"<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{bar_ser}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/>{line_ser}<c:axId val="1"/><c:axId val="3"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx><c:valAx><c:axId val="3"/><c:scaling><c:min val="0"/><c:max val="10"/></c:scaling><c:axPos val="r"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>"#
        );
        let dual_chart = CT_ChartSpace::from_xml(dual_xml.as_bytes()).unwrap();
        let dual_rendered = render_chart(&dual_chart.chart, chart_bounds(), &mut fonts).unwrap();
        let dual_group = dual_rendered
            .children
            .iter()
            .find_map(|el| match el {
                PositionedElement::Group(group) if group.clip.is_some() => Some(group),
                _ => None,
            })
            .expect("clipped plot group");
        let line_y_coords: Vec<f64> = dual_group
            .children
            .iter()
            .filter_map(|el| match el {
                PositionedElement::Path(p) if p.fill.is_none() && p.stroke.is_some() => Some(p),
                _ => None,
            })
            .flat_map(|p| {
                p.path.commands.iter().filter_map(|cmd| match cmd {
                    PathCommand::MoveTo(pt) | PathCommand::LineTo(pt) => Some(pt.y),
                    _ => None,
                })
            })
            .collect();
        assert_eq!(line_y_coords.len(), 3);
        let plot_mid_y = chart_bounds().y + chart_bounds().height / 2.0;
        assert!(
            line_y_coords.iter().all(|&y| y < plot_mid_y),
            "secondary right-axis line values 8..10 on 0..10 scale must sit in top half of plot, got y={line_y_coords:?} (mid={plot_mid_y})"
        );
        let geom = render_geometry(&dual_chart.chart, chart_bounds()).unwrap();
        assert!(!geom.elements.is_empty());
        assert!(
            super::unsupported_number_formats(&dual_chart.chart)
                .unwrap()
                .is_empty()
        );
    }
}
