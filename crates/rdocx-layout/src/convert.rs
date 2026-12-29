//! Conversion from WordprocessingML flow values to shared layout values.

use oxml_layout::{
    Align, FontManager, FontMetrics, LayoutLine, LineBreakParams, LineItem, LineSpacing,
    PositionedElement, TabAlign, TabLeader, TabStop, TextDirection, Underline,
};
use rdocx_oxml::borders::CT_TabStop;
use rdocx_oxml::properties::CT_PPr;
use rdocx_oxml::shared::{ST_Jc, ST_TabJc, ST_TabLeader, ST_Underline};
use rdocx_oxml::units::Twips;

pub(crate) fn alignment(value: Option<ST_Jc>) -> Option<Align> {
    value.map(|value| match value {
        ST_Jc::Start | ST_Jc::Left => Align::Start,
        ST_Jc::Center => Align::Center,
        ST_Jc::End | ST_Jc::Right => Align::End,
        ST_Jc::Both => Align::Justify,
        ST_Jc::Distribute => Align::Distribute,
    })
}

pub(crate) fn alignment_for_direction(
    value: Option<ST_Jc>,
    direction: TextDirection,
    explicit_bidi: bool,
) -> Option<Align> {
    value.map(|value| match (value, direction) {
        (ST_Jc::Start, TextDirection::RightToLeft) => Align::End,
        (ST_Jc::End, TextDirection::RightToLeft) => Align::Start,
        // Word treats Transitional `left`/`right` as logical start/end only on
        // explicit `<w:bidi/>` paragraphs (ECMA-376 §17.3.1.13 / MS-OI29500).
        (ST_Jc::Left, TextDirection::RightToLeft) if explicit_bidi => Align::End,
        (ST_Jc::Right, TextDirection::RightToLeft) if explicit_bidi => Align::Start,
        (ST_Jc::Start | ST_Jc::Left, _) => Align::Start,
        (ST_Jc::End | ST_Jc::Right, _) => Align::End,
        (ST_Jc::Center, _) => Align::Center,
        (ST_Jc::Both, _) => Align::Justify,
        (ST_Jc::Distribute, _) => Align::Distribute,
    })
}

pub(crate) fn tab_stops(values: &[CT_TabStop]) -> Vec<TabStop> {
    values
        .iter()
        .filter_map(|value| {
            let align = match value.val {
                ST_TabJc::Left | ST_TabJc::Start => TabAlign::Left,
                ST_TabJc::Center => TabAlign::Center,
                ST_TabJc::Right | ST_TabJc::End => TabAlign::Right,
                ST_TabJc::Decimal => TabAlign::Decimal,
                // List tab stops apply only to the numbering marker's automatic tab
                // via `list_tab_stop`, never to ordinary body tabs or wrapped lines.
                ST_TabJc::Num | ST_TabJc::List => return None,
                ST_TabJc::Bar => TabAlign::Bar,
                ST_TabJc::Clear => return None,
            };
            let leader = value.leader.map(|leader| match leader {
                ST_TabLeader::None => TabLeader::None,
                ST_TabLeader::Dot => TabLeader::Dot,
                ST_TabLeader::Hyphen => TabLeader::Hyphen,
                ST_TabLeader::Underscore => TabLeader::Underscore,
                ST_TabLeader::Heavy => TabLeader::Heavy,
                ST_TabLeader::MiddleDot => TabLeader::MiddleDot,
            });
            Some(TabStop {
                pos_pt: value.pos.to_pt(),
                align,
                leader,
            })
        })
        .collect()
}

/// Return the explicit list tab stop (`w:tab w:val="num"` / `"list"`) position
/// in points, if present among the resolved paragraph tab stops.
pub(crate) fn list_tab_stop(values: &[CT_TabStop]) -> Option<f64> {
    values
        .iter()
        .rev()
        .find(|value| matches!(value.val, ST_TabJc::Num | ST_TabJc::List))
        .map(|value| value.pos.to_pt())
}

pub(crate) fn underline(value: Option<ST_Underline>) -> Option<Underline> {
    value.and_then(|value| match value {
        ST_Underline::None => None,
        ST_Underline::Single => Some(Underline::Single),
        ST_Underline::Words => Some(Underline::Words),
        ST_Underline::Double => Some(Underline::Double),
        ST_Underline::Thick => Some(Underline::Thick),
        ST_Underline::Dotted => Some(Underline::Dotted),
        ST_Underline::DottedHeavy => Some(Underline::DottedHeavy),
        ST_Underline::Dash => Some(Underline::Dash),
        ST_Underline::DashedHeavy => Some(Underline::DashedHeavy),
        ST_Underline::DashLong => Some(Underline::DashLong),
        ST_Underline::DashLongHeavy => Some(Underline::DashLongHeavy),
        ST_Underline::DotDash => Some(Underline::DotDash),
        ST_Underline::DashDotHeavy => Some(Underline::DashDotHeavy),
        ST_Underline::DotDotDash => Some(Underline::DotDotDash),
        ST_Underline::DashDotDotHeavy => Some(Underline::DashDotDotHeavy),
        ST_Underline::Wave => Some(Underline::Wave),
        ST_Underline::WavyHeavy => Some(Underline::WavyHeavy),
        ST_Underline::WavyDouble => Some(Underline::WavyDouble),
    })
}

/// Optional dash pattern `(dash_on, dash_off)` for newly added dashed
/// `ST_Underline` variants. Existing pre-F-X553 variants keep `None` to
/// preserve established deterministic rendering baselines.
pub(crate) fn underline_dash_pattern(style: Underline, thickness: f64) -> Option<(f64, f64)> {
    let t = thickness.max(0.5);
    match style {
        Underline::DottedHeavy => Some((t, t)),
        Underline::DashedHeavy => Some((3.0 * t, 2.0 * t)),
        Underline::DashLong | Underline::DashLongHeavy => Some((6.0 * t, 2.0 * t)),
        Underline::DashDotHeavy | Underline::DashDotDotHeavy => Some((3.0 * t, t)),
        _ => None,
    }
}

/// The stroke width of an underline of `style` on text of `font_size`
/// points and, for a double underline, how far below the first line the
/// second one lies. Keep at least 1.2 points between stroke centres so small
/// text remains visibly double. The small-font gap follows the 10 and 12
/// point controls. At larger sizes it follows the 24 and 36 point controls.
pub(crate) fn underline_strokes(style: Underline, font_size: f64) -> (f64, Option<f64>) {
    match style {
        Underline::Thick
        | Underline::DottedHeavy
        | Underline::DashedHeavy
        | Underline::DashLongHeavy
        | Underline::DashDotHeavy
        | Underline::DashDotDotHeavy
        | Underline::WavyHeavy => (font_size / 12.0, None),
        Underline::Double | Underline::WavyDouble => {
            let small_gap = (font_size * 0.144).max(1.2);
            let scaled_gap = (font_size / 12.0).max(12.0 * 0.144);
            (font_size / 24.0, Some(small_gap.min(scaled_gap)))
        }
        _ => (font_size / 18.0, None),
    }
}

/// Resolve Word's underline baseline offset, stroke thickness and optional
/// second-stroke gap from the face's TrueType `post` table when available,
/// falling back to `baseline + descent * 0.3` and [`underline_strokes`].
pub(crate) fn underline_geometry(
    style: Underline,
    font_id: oxml_layout::FontId,
    font_size: f64,
    descent: f64,
    baseline: f64,
    fm: Option<&oxml_layout::FontManager>,
) -> (f64, f64, Option<f64>) {
    if let Some((center_below, post_thickness)) =
        fm.and_then(|fm| fm.word_underline_metrics(font_id, font_size))
    {
        let ul_y = baseline + center_below;
        return match style {
            Underline::Thick
            | Underline::DottedHeavy
            | Underline::DashedHeavy
            | Underline::DashLongHeavy
            | Underline::DashDotHeavy
            | Underline::DashDotDotHeavy
            | Underline::WavyHeavy => (ul_y, (post_thickness * 1.5).max(font_size / 12.0), None),
            Underline::Double | Underline::WavyDouble => {
                let (thickness, gap) = underline_strokes(style, font_size);
                (
                    (ul_y - font_size * 0.08).max(baseline + 0.35),
                    thickness,
                    gap,
                )
            }
            _ => (ul_y, post_thickness, None),
        };
    }
    let (thickness, second) = underline_strokes(style, font_size);
    let ul_y = baseline + descent * 0.3;
    let y = match style {
        Underline::Double | Underline::WavyDouble => (ul_y - font_size * 0.08).max(baseline + 0.35),
        _ => ul_y,
    };
    (y, thickness, second)
}

/// Resolve Word's strikethrough center y coordinate, stroke thickness, and
/// optional second-stroke y coordinate (for `dstrike`) from the face's
/// OpenType `OS/2` table (`yStrikeoutPosition`, `yStrikeoutSize`), falling
/// back to `baseline - ascent * 0.3` and `font_size / 24.0`.
pub(crate) fn strikeout_geometry(
    dstrike: bool,
    font_id: oxml_layout::FontId,
    font_size: f64,
    ascent: f64,
    baseline: f64,
    fm: Option<&oxml_layout::FontManager>,
) -> (f64, f64, Option<f64>) {
    let (center_y, thickness) = if let Some((center_above, os2_thickness)) =
        fm.and_then(|fm| fm.word_strikeout_metrics(font_id, font_size))
    {
        (baseline - center_above, os2_thickness)
    } else {
        (baseline - ascent * 0.3, font_size / 24.0)
    };
    if dstrike {
        let gap = thickness * 2.0;
        (center_y - gap * 0.5, thickness, Some(center_y + gap * 0.5))
    } else {
        (center_y, thickness, None)
    }
}

pub(crate) fn line_spacing(properties: &CT_PPr) -> LineSpacing {
    match (properties.line_spacing, properties.line_rule.as_deref()) {
        (Some(spacing), Some("exact")) => LineSpacing::Exact(spacing.to_pt()),
        (Some(spacing), Some("atLeast")) => LineSpacing::AtLeast(spacing.to_pt()),
        (Some(spacing), _) => LineSpacing::Multiple(spacing.0 as f64 / 240.0),
        (None, _) => LineSpacing::Single,
    }
}

/// Points between implicit tab stops, from the document `w:defaultTabStop`.
///
/// An absent or zero setting reproduces Word's half-inch default exactly.
pub(crate) fn default_tab_interval_pt(default_tab_stop: Option<Twips>) -> f64 {
    default_tab_stop
        .filter(|value| value.0 > 0)
        .map_or(36.0, |value| value.to_pt())
}

/// How close to a whole grid row a line may be and still take that row.
///
/// Line height is a sum of font metrics, so a line that is arithmetically a
/// whole number of grid rows can land just above one. Without this it would
/// take an extra row. The value is an absolute tolerance on the row count,
/// which is a small number for any real pitch and height.
pub(crate) const GRID_ROW_TOLERANCE: f64 = 1e-9;

pub(crate) fn line_break_params(
    properties: &CT_PPr,
    available_width: f64,
    default_tab_stop: Option<Twips>,
) -> LineBreakParams {
    LineBreakParams {
        line_prefix_widths: Vec::new(),
        line_suffix_widths: Vec::new(),
        available_width,
        ind_left: properties.ind_left.map_or(0.0, |value| value.to_pt()),
        ind_right: properties.ind_right.map_or(0.0, |value| value.to_pt()),
        ind_first_line: properties.ind_first_line.map_or(0.0, |value| value.to_pt()),
        ind_hanging: properties.ind_hanging.map_or(0.0, |value| value.to_pt()),
        tab_stops: properties
            .tabs
            .as_ref()
            .map_or_else(Vec::new, |tabs| tab_stops(&tabs.tabs)),
        line_spacing: line_spacing(properties),
        jc: alignment(properties.jc),
        wrap: true,
        default_tab_interval_pt: default_tab_interval_pt(default_tab_stop),
        clamp_tabs_past_margin: false,
        break_overlong_words: true,
        rtl_indents: false,
        wp_justification: false,
        auto_space_de: properties.auto_space_de.unwrap_or(true),
        auto_space_dn: properties.auto_space_dn.unwrap_or(true),
    }
}

/// Restore Word line advance, optionally on a section character grid.
///
/// Word measures a line's text on the Windows metrics of each run's font
/// ([`FontManager::word_line_metrics`]) and puts the external leading above
/// the ascent, so a single line of Calibri is 2500/2048 em with its baseline
/// 1950/2048 em down, and a single line of Arial is 2355/2048 em. An inline
/// picture or chart stands on the baseline. Proportional (`auto`) spacing
/// adds `line / 240 - 1` times the height of the line's text, not of the
/// whole line, so a 400 point picture at 1.1 lines keeps its 400 points plus
/// a tenth of a text line. A line with no text takes that height from its
/// paragraph mark, `paragraph_mark`, the Word metrics of the mark's font,
/// is never shorter than one line of it, and adds none when the mark's font
/// did not resolve. A line with nothing
/// on it, left by a line break, is a line of the break's font, which is the
/// nearest text before it (after it when there is none before), and of the
/// paragraph mark when the paragraph holds no text. Only a line with none of
/// these falls back to 12 points. Exact spacing keeps the metrics the line
/// breaker measured, since its height and baseline are the author's.
///
/// A line grid carries its pitch and the qualified text policy, when one
/// applies. Ungridded lines keep their measured advances.
pub(crate) fn restore_word_line_heights(
    lines: &mut [LayoutLine],
    spacing: LineSpacing,
    line_grid: Option<(f64, Option<crate::block::WordLineGridPolicy>)>,
    fm: &FontManager,
    paragraph_mark: Option<FontMetrics>,
) {
    let mark = paragraph_mark.map(|mark| (mark.line_gap + mark.ascent, mark.descent));
    let carriers = lines
        .iter()
        .map(|line| last_text_extent(line, fm, mark.is_none()))
        .collect::<Vec<_>>();
    for (index, line) in lines.iter_mut().enumerate() {
        let empty_line = carriers[..index]
            .iter()
            .rev()
            .chain(&carriers[index + 1..])
            .find_map(|carrier| *carrier)
            .or(mark);
        let text_height = match spacing {
            LineSpacing::Exact(_) => 0.0,
            _ => measure_word_line(line, fm, mark, empty_line),
        };
        let natural = line.ascent + line.descent;
        let (natural, text_height) = if natural < 1.0 {
            (12.0, 12.0)
        } else {
            (natural, text_height)
        };
        line.line_gap = 0.0;
        line.height = match spacing {
            LineSpacing::Exact(points) => points,
            LineSpacing::AtLeast(points) => natural.max(points),
            LineSpacing::Multiple(factor) => natural + (factor - 1.0) * text_height,
            LineSpacing::Single => natural,
        };
        if let Some((pitch, policy)) = line_grid
            && pitch > 0.0
            && !matches!(spacing, LineSpacing::Exact(_))
            && !matches!(spacing, LineSpacing::AtLeast(points) if points <= 0.0)
        {
            let ordinary_text = policy.is_some_and(|policy| ordinary_grid_text(line, policy));
            if policy.is_some_and(|policy| {
                !(if ordinary_text {
                    policy.snap_text
                } else {
                    policy.snap_other
                })
            }) {
                continue;
            }
            // Word first makes room for the glyphs on whole rows, then
            // applies the proportional or minimum advance to plain text.
            let measured = if ordinary_text { natural } else { line.height };
            let rows = (measured / pitch - GRID_ROW_TOLERANCE).ceil().max(1.0);
            let floor = pitch * rows;
            line.height = match spacing {
                LineSpacing::Multiple(factor) if ordinary_text => floor.max(pitch * factor),
                LineSpacing::AtLeast(points) if ordinary_text => floor.max(points),
                _ => floor,
            };
        }
    }
}

pub(crate) fn ordinary_grid_text(
    line: &LayoutLine,
    policy: crate::block::WordLineGridPolicy,
) -> bool {
    !line.items.is_empty()
        && line.items.iter().all(|item| {
            let segment = match item {
                LineItem::Text(text) => text,
                LineItem::MultilingualText(text) => text.base(),
                _ => return false,
            };
            !segment.text.is_empty()
                && (segment.text.is_ascii()
                    || (!policy.snap_text
                        && segment.text.chars().all(|character| {
                            character.is_ascii() || matches!(character, '\u{2002}' | '“' | '”')
                        })))
                && segment.note.is_none()
                && segment.field_kind.is_none()
                && segment.field_source.is_none()
        })
}

/// The Word extent of the last text run on `line`, the run a line break
/// that ends it would carry. A list marker can supply fallback metrics
/// when the paragraph mark has no usable metrics.
fn last_text_extent(line: &LayoutLine, fm: &FontManager, allow_marker: bool) -> Option<(f64, f64)> {
    line.items
        .iter()
        .rev()
        .filter(|item| allow_marker || !matches!(item, LineItem::Marker(_)))
        .find_map(|item| match word_line_extent(item, fm) {
            Some(WordLineExtent::Text { ascent, descent }) => Some((ascent, descent)),
            _ => None,
        })
}

/// Measure `line` the way Word does, and return the height of its text.
///
/// The line's ascent and descent become the greater of its text and of the
/// inline objects standing on its baseline. A line of objects only takes its
/// text height from `mark`, and a line with neither stands on `empty_line`,
/// or keeps what the line breaker measured when that is `None`.
fn measure_word_line(
    line: &mut LayoutLine,
    fm: &FontManager,
    mark: Option<(f64, f64)>,
    empty_line: Option<(f64, f64)>,
) -> f64 {
    // An ordinary last line with only unpainted spaces takes the vertical
    // metrics of its paragraph mark. Preserve the positioned spaces and all
    // horizontal measurements.
    if let Some((ascent, descent)) = mark
        && line.is_last
        && line.forced_break_after.is_none()
        && !line.items.is_empty()
        && line.items.iter().all(|item| {
            let segment = match item {
                LineItem::Text(segment) => segment,
                LineItem::MultilingualText(segment) => segment.base(),
                _ => return false,
            };
            !segment.text.is_empty()
                && segment.text.bytes().all(|byte| byte == b' ')
                && segment.underline.is_none()
                && !segment.strike
                && !segment.dstrike
                && segment.highlight.is_none()
                && segment.hyperlink_url.is_none()
                && segment.field_kind.is_none()
                && segment.field_source.is_none()
                && segment.note.is_none()
                && segment.note_reference_source.is_none()
        })
    {
        line.ascent = ascent;
        line.descent = descent;
        return ascent + descent;
    }
    let mut text: Option<(f64, f64)> = None;
    let mut marker: Option<(f64, f64)> = None;
    let mut all_text_shifted = true;
    let mut all_text_whitespace = true;
    let mut object_ascent: Option<f64> = None;
    for item in &line.items {
        match word_line_extent(item, fm) {
            Some(WordLineExtent::Text { ascent, descent }) => {
                if matches!(item, LineItem::Marker(_)) {
                    let (marker_ascent, marker_descent) = marker.unwrap_or((0.0, 0.0));
                    marker = Some((marker_ascent.max(ascent), marker_descent.max(descent)));
                    continue;
                }
                let (is_shifted, is_ws) = match item {
                    LineItem::Text(segment) => (
                        segment.baseline_offset.abs() > 1e-6,
                        segment.text.trim().is_empty(),
                    ),
                    LineItem::MultilingualText(segment) => (
                        segment.base().baseline_offset.abs() > 1e-6,
                        segment.base().text.trim().is_empty(),
                    ),
                    _ => (false, false),
                };
                if !is_shifted {
                    all_text_shifted = false;
                }
                if !is_ws {
                    all_text_whitespace = false;
                }
                let (text_ascent, text_descent) = text.unwrap_or((0.0, 0.0));
                text = Some((text_ascent.max(ascent), text_descent.max(descent)));
            }
            Some(WordLineExtent::Object { height }) => {
                object_ascent = Some(object_ascent.unwrap_or(0.0).max(height));
            }
            None => {}
        }
    }
    if let Some((marker_ascent, marker_descent)) = marker {
        // A list marker can raise the baseline. The paragraph's text or
        // its empty paragraph mark still sets the depth below it.
        let (ascent, descent) = text.or(mark).unwrap_or((0.0, marker_descent));
        text = Some((ascent.max(marker_ascent), descent));
    }
    match (text, object_ascent) {
        (None, None) => {
            if let Some((ascent, descent)) = empty_line {
                line.ascent = ascent;
                line.descent = descent;
            }
            line.ascent + line.descent
        }
        (Some((mut ascent, mut descent)), object_ascent) => {
            // A line whose text runs are all superscript/subscript or
            // whitespace-only still carries the unscaled paragraph-mark line
            // height in Word.
            if (all_text_shifted || all_text_whitespace)
                && let Some((mark_ascent, mark_descent)) = mark
            {
                ascent = ascent.max(mark_ascent);
                descent = descent.max(mark_descent);
            }
            line.ascent = ascent.max(object_ascent.unwrap_or(0.0));
            line.descent = descent;
            ascent + descent
        }
        (None, Some(object_ascent)) => {
            // Word gives a line of objects at least the height of its
            // paragraph mark, with the objects on the bottom of the line.
            let mark_height = mark.map_or(0.0, |(ascent, descent)| ascent + descent);
            line.ascent = object_ascent.max(mark_height);
            line.descent = 0.0;
            mark_height
        }
    }
}

/// How one line item stands on a Word line.
enum WordLineExtent {
    /// Text, whose height proportional spacing scales.
    Text { ascent: f64, descent: f64 },
    /// An inline object resting on the baseline, which it does not scale.
    Object { height: f64 },
}

/// The extent of one line item on a Word line, or `None` when it takes none.
///
/// A text run takes the Word metrics of its font, with the external leading
/// counted into its ascent, which is where Word puts it. A run the engine
/// gave no extent, such as a bookmark target, stays without one, and a run
/// whose font the manager does not hold keeps the extent it was shaped
/// with. A group with a text baseline (an equation, a ruby or an East Asian
/// layout) keeps the extent it was measured with and counts as text, as it
/// always has. A picture, and a group drawn from its top such as a chart, is
/// an object.
fn word_line_extent(item: &LineItem, fm: &FontManager) -> Option<WordLineExtent> {
    let (segment, metric_size) = match item {
        LineItem::Text(segment) | LineItem::Marker(segment) => (segment, segment.font_size),
        LineItem::MultilingualText(segment) => (segment.base(), segment.nominal_font_size()),
        LineItem::Image { height, .. } => return Some(WordLineExtent::Object { height: *height }),
        LineItem::Group {
            height,
            baseline,
            group,
            ..
        } => {
            if group.clip.is_some()
                && matches!(group.children.as_slice(), [PositionedElement::Image { .. }])
            {
                return Some(WordLineExtent::Object { height: *height });
            }
            let baseline = baseline
                .filter(|baseline| baseline.is_finite() && height.is_finite())
                .map(|baseline| baseline.clamp(0.0, height.max(0.0)));
            return Some(match baseline {
                Some(baseline) => WordLineExtent::Text {
                    ascent: baseline,
                    descent: height - baseline,
                },
                None => WordLineExtent::Object { height: *height },
            });
        }
        LineItem::Figure { item, .. } => return word_line_extent(item, fm),
        _ => return None,
    };
    if segment.ascent + segment.descent <= 0.0 {
        return None;
    }
    let (ascent, descent) = fm.word_line_metrics(segment.font_id, metric_size).map_or(
        (segment.ascent, segment.descent),
        |metrics| {
            let ascent = metrics.line_gap + metrics.ascent;
            if matches!(item, LineItem::Marker(_)) && segment.ascent > ascent {
                (segment.ascent, segment.descent)
            } else {
                (ascent, metrics.descent)
            }
        },
    );
    Some(WordLineExtent::Text { ascent, descent })
}

// Optional physical metadata is borrowed from the already selected immutable face.
pub(crate) fn static_word_face(data: &oxml_layout::FontData) -> Option<ttf_parser::Face<'_>> {
    if !data.variations.is_empty() || data.synthetic_bold || data.synthetic_italic {
        return None;
    }
    let face = ttf_parser::Face::parse(data.data.as_ref(), data.face_index).ok()?;
    let raw = face.raw_face();
    let mut previous = None;
    for index in 0..raw.table_records.len() {
        let record = raw.table_records.get(index)?;
        if previous.is_some_and(|tag| record.tag <= tag) {
            return None;
        }
        previous = Some(record.tag);
        if [
            b"fvar", b"gvar", b"avar", b"HVAR", b"VVAR", b"MVAR", b"CFF2", b"STAT",
        ]
        .iter()
        .any(|tag| record.tag == ttf_parser::Tag::from_bytes(tag))
        {
            return None;
        }
        let start = usize::try_from(record.offset).ok()?;
        let end = start.checked_add(usize::try_from(record.length).ok()?)?;
        raw.data.get(start..end)?;
    }
    let head = raw.table(ttf_parser::Tag::from_bytes(b"head"))?;
    if head.get(..4)? != [0, 1, 0, 0]
        || head.len() < 54
        || head.get(12..16)? != [0x5f, 0x0f, 0x3c, 0xf5]
        || u16::from_be_bytes(head.get(18..20)?.try_into().ok()?) != face.units_per_em()
    {
        return None;
    }
    let hhea = raw.table(ttf_parser::Tag::from_bytes(b"hhea"))?;
    if hhea.get(..4)? != [0, 1, 0, 0] || hhea.len() < 36 {
        return None;
    }
    let os2 = raw.table(ttf_parser::Tag::from_bytes(b"OS/2"))?;
    let version = u16::from_be_bytes(os2.get(..2)?.try_into().ok()?);
    let minimum = match version {
        1 => 86,
        2..=4 => 96,
        5 => 100,
        _ => return None,
    };
    let os2_tbl = face.tables().os2?;
    let raw_use_typo = os2.len() >= 64
        && (u16::from_be_bytes([os2[62], os2[63]]) & 0x0080) != 0
        && os2_tbl.typographic_ascender() > 0
        && os2_tbl.typographic_descender() <= 0;
    if os2.len() < minimum
        || os2_tbl.use_typographic_metrics()
        || raw_use_typo
        || u32::from_be_bytes(os2.get(78..82)?.try_into().ok()?) & 0x001e0000 != 0
    {
        return None;
    }
    Some(face)
}

pub(crate) fn singleton_script_sizes(
    fm: &FontManager,
    font: oxml_layout::FontId,
    nominal: u32,
    text: &str,
) -> Option<(f64, f64)> {
    let data = fm.font_data(font).ok()?;
    let face = static_word_face(&data)?;
    if !text.chars().all(|character| {
        face.glyph_index(character)
            .is_some_and(|glyph| glyph.0 != 0)
    }) {
        return None;
    }
    let script = face.superscript_metrics()?;
    let upm = u64::from(face.units_per_em());
    if script.x_offset != 0
        || script.y_size <= 0
        || script.y_offset <= 0
        || upm == 0
        || u64::from(script.y_size as u16) >= upm
        || u64::from(script.y_offset as u16) >= upm
    {
        return None;
    }
    let display = u64::from(nominal).checked_mul(u64::from(script.y_size as u16))? / upm;
    let rise = u64::from(nominal).checked_mul(u64::from(script.y_offset as u16))? / upm;
    if display == 0 || rise == 0 || display >= u64::from(nominal) || rise >= u64::from(nominal) {
        return None;
    }
    Some((display as f64 / 2.0, rise as f64 / 2.0))
}

pub(crate) fn restore_singleton_script_mark(
    lines: &mut [LayoutLine],
    spacing: LineSpacing,
    mark: FontMetrics,
    recipe: (oxml_layout::FontId, f64, f64),
) -> bool {
    let above = mark.ascent + mark.line_gap;
    let natural = above + mark.descent;
    let height = match spacing {
        LineSpacing::Single => natural,
        LineSpacing::Multiple(factor) if factor.is_finite() && factor > 0.0 => {
            natural + (factor - 1.0) * natural
        }
        _ => return false,
    };
    if lines.is_empty()
        || !above.is_finite()
        || above <= 0.0
        || !mark.descent.is_finite()
        || mark.descent < 0.0
        || !natural.is_finite()
        || natural < 1.0
        || !height.is_finite()
        || height <= 0.0
        || lines.iter().any(|line| {
            line.items.is_empty()
                || line.items.iter().any(|item| {
                    let base = match item {
                        LineItem::Text(base) => base,
                        LineItem::MultilingualText(base) => base.base(),
                        _ => return true,
                    };
                    base.font_id != recipe.0
                        || base.font_size != recipe.1
                        || base.baseline_offset != recipe.2
                        || base.hyperlink_url.is_some()
                        || base.field_kind.is_some()
                        || base.field_source.is_some()
                        || base.note.is_some()
                        || base.note_reference_source.is_some()
                })
        })
    {
        return false;
    }
    for line in lines {
        line.ascent = above;
        line.descent = mark.descent;
        line.line_gap = 0.0;
        line.height = height;
    }
    true
}

#[cfg(test)]
mod tests {
    #[test]
    fn issue290_script_halfpoint_floor_uses_actual_face_recommendations() {
        let mut manager = FontManager::new_deterministic().unwrap();
        let selected = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let original = manager.font_data(selected).unwrap();
        let face = ttf_parser::Face::parse(original.data.as_ref(), original.face_index).unwrap();
        let record = face
            .raw_face()
            .table_records
            .into_iter()
            .find(|record| record.tag == ttf_parser::Tag::from_bytes(b"OS/2"))
            .unwrap();
        let offset = record.offset as usize;
        let mut observed = Vec::new();
        for recommendation in [1303u16, 1304] {
            let mut bytes = original.data.to_vec();
            bytes[offset + 20..offset + 22].copy_from_slice(&recommendation.to_be_bytes());
            let mut physical = FontManager::new_with_fonts(vec![("Carlito".into(), bytes.clone())]);
            let font = physical
                .resolve_font(Some("Carlito"), false, false)
                .unwrap();
            assert_eq!(
                physical.font_data(font).unwrap().data.as_ref(),
                bytes.as_slice()
            );
            observed.push(
                singleton_script_sizes(&physical, font, 22, "Counterexample text")
                    .unwrap()
                    .0,
            );
            assert!(singleton_script_sizes(&physical, font, 0, "Counterexample text").is_none());
            assert!(singleton_script_sizes(&physical, font, 1, "Counterexample text").is_none());
        }
        assert_eq!(observed, [6.5, 7.0]);
        for (relative, replacement) in [(20, 0i16), (22, 1), (24, -1)] {
            let mut bytes = original.data.to_vec();
            bytes[offset + relative..offset + relative + 2]
                .copy_from_slice(&replacement.to_be_bytes());
            let mut physical = FontManager::new_with_fonts(vec![("Carlito".into(), bytes)]);
            let font = physical
                .resolve_font(Some("Carlito"), false, false)
                .unwrap();
            assert!(singleton_script_sizes(&physical, font, 22, "Counterexample text").is_none());
        }
    }

    #[test]
    fn issue290_static_metric_gate_declines_unknown_versions_and_selected_variation() {
        let mut manager = FontManager::new_deterministic().unwrap();
        let font = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let original = manager.font_data(font).unwrap();
        assert!(static_word_face(&original).is_some());
        for tag in [b"head", b"hhea", b"OS/2"] {
            let face =
                ttf_parser::Face::parse(original.data.as_ref(), original.face_index).unwrap();
            let record = face
                .raw_face()
                .table_records
                .into_iter()
                .find(|record| record.tag == ttf_parser::Tag::from_bytes(tag))
                .unwrap();
            let mut changed = original.clone();
            let mut bytes = changed.data.to_vec();
            bytes[record.offset as usize..record.offset as usize + 2]
                .copy_from_slice(&99u16.to_be_bytes());
            changed.data = bytes.into();
            assert!(static_word_face(&changed).is_none());
        }
        let mut changed = original.clone();
        changed.variations.push((*b"wght", 600.0));
        assert!(static_word_face(&changed).is_none());
        let mut changed = original.clone();
        changed.synthetic_italic = true;
        assert!(static_word_face(&changed).is_none());
    }

    use super::*;
    use oxml_layout::{Align, LineSpacing, TabAlign, TabLeader, Underline};

    #[test]
    fn every_word_alignment_maps_to_the_shared_alignment() {
        let cases = [
            (ST_Jc::Start, Align::Start),
            (ST_Jc::Left, Align::Start),
            (ST_Jc::Center, Align::Center),
            (ST_Jc::End, Align::End),
            (ST_Jc::Right, Align::End),
            (ST_Jc::Both, Align::Justify),
            (ST_Jc::Distribute, Align::Distribute),
        ];
        for (word, shared) in cases {
            assert_eq!(alignment(Some(word)), Some(shared));
        }
        assert_eq!(alignment(None), None);
    }

    #[test]
    fn logical_alignment_uses_the_paragraph_base_direction() {
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Start), TextDirection::RightToLeft, false),
            Some(Align::End)
        );
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::End), TextDirection::RightToLeft, false),
            Some(Align::Start)
        );
        // Explicit `<w:bidi/>` flips Transitional `left`/`right` to visual right/left.
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Left), TextDirection::RightToLeft, true),
            Some(Align::End)
        );
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Right), TextDirection::RightToLeft, true),
            Some(Align::Start)
        );
        // Inferred RTL (without explicit `<w:bidi/>`) keeps Transitional `left`/`right` physical.
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Left), TextDirection::RightToLeft, false),
            Some(Align::Start)
        );
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Right), TextDirection::RightToLeft, false),
            Some(Align::End)
        );
        assert_eq!(
            alignment_for_direction(Some(ST_Jc::Right), TextDirection::LeftToRight, false),
            Some(Align::End)
        );
    }

    #[test]
    fn every_word_tab_and_leader_maps_without_rounding_its_position() {
        let cases = [
            (ST_TabJc::Left, TabAlign::Left),
            (ST_TabJc::Center, TabAlign::Center),
            (ST_TabJc::Right, TabAlign::Right),
            (ST_TabJc::Decimal, TabAlign::Decimal),
            (ST_TabJc::Bar, TabAlign::Bar),
        ];
        let leaders = [
            (ST_TabLeader::None, TabLeader::None),
            (ST_TabLeader::Dot, TabLeader::Dot),
            (ST_TabLeader::Hyphen, TabLeader::Hyphen),
            (ST_TabLeader::Underscore, TabLeader::Underscore),
            (ST_TabLeader::Heavy, TabLeader::Heavy),
        ];

        for ((word_align, shared_align), (word_leader, shared_leader)) in
            cases.into_iter().zip(leaders)
        {
            let converted = tab_stops(&[CT_TabStop {
                val: word_align,
                pos: Twips(1),
                leader: Some(word_leader),
                source_occurrence: None,
            }]);
            assert_eq!(converted.len(), 1);
            assert_eq!(converted[0].align, shared_align);
            assert_eq!(converted[0].leader, Some(shared_leader));
            assert!((converted[0].pos_pt - 0.05).abs() < f64::EPSILON);
        }

        let middle_dot = tab_stops(&[CT_TabStop {
            val: ST_TabJc::Left,
            pos: Twips(1),
            leader: Some(ST_TabLeader::MiddleDot),
            source_occurrence: None,
        }]);
        assert_eq!(middle_dot.len(), 1);
        assert_eq!(middle_dot[0].leader, Some(TabLeader::MiddleDot));

        // Num/List stops are scoped to the numbering marker tab and excluded
        // from body tab stops.
        for list_jc in [ST_TabJc::Num, ST_TabJc::List] {
            let stop = CT_TabStop::new(list_jc, Twips(1));
            assert!(tab_stops(std::slice::from_ref(&stop)).is_empty());
            assert_eq!(list_tab_stop(std::slice::from_ref(&stop)), Some(0.05));
        }

        assert!(tab_stops(&[CT_TabStop::new(ST_TabJc::Clear, Twips(720))]).is_empty());
    }

    #[test]
    fn every_rendered_word_underline_maps_to_the_shared_style() {
        let cases = [
            (ST_Underline::Single, Underline::Single),
            (ST_Underline::Words, Underline::Words),
            (ST_Underline::Double, Underline::Double),
            (ST_Underline::Thick, Underline::Thick),
            (ST_Underline::Dotted, Underline::Dotted),
            (ST_Underline::Dash, Underline::Dash),
            (ST_Underline::DotDash, Underline::DotDash),
            (ST_Underline::DotDotDash, Underline::DotDotDash),
            (ST_Underline::Wave, Underline::Wave),
        ];
        for (word, shared) in cases {
            assert_eq!(underline(Some(word)), Some(shared));
        }
        assert_eq!(underline(Some(ST_Underline::None)), None);
        assert_eq!(underline(None), None);
    }

    #[test]
    fn every_word_line_spacing_rule_maps_exactly() {
        let cases = [
            (Some(Twips(1)), Some("exact"), LineSpacing::Exact(0.05)),
            (
                Some(Twips(480)),
                Some("atLeast"),
                LineSpacing::AtLeast(24.0),
            ),
            (Some(Twips(360)), Some("auto"), LineSpacing::Multiple(1.5)),
            (Some(Twips(240)), None, LineSpacing::Multiple(1.0)),
            (None, None, LineSpacing::Single),
        ];
        for (spacing, rule, expected) in cases {
            let properties = CT_PPr {
                line_spacing: spacing,
                line_rule: rule.map(str::to_owned),
                ..Default::default()
            };
            assert_eq!(line_spacing(&properties), expected);
        }
    }

    #[test]
    fn word_line_parameters_keep_wrap_enabled() {
        let params = line_break_params(&CT_PPr::default(), 321.0, None);
        assert_eq!(params.available_width, 321.0);
        assert!(params.wrap);
    }

    /// Calibri 11 as Word measures it: 1950, 550 and 0 units of 2048.
    const CALIBRI_11_MARK: FontMetrics = FontMetrics {
        ascent: 11.0 * 1950.0 / 2048.0,
        descent: 11.0 * 550.0 / 2048.0,
        line_gap: 0.0,
        units_per_em: 2048,
    };

    fn restore(lines: &mut [LayoutLine], properties: &CT_PPr, paragraph_mark: Option<FontMetrics>) {
        let fm = FontManager::new_deterministic().expect("bundled fonts load");
        restore_word_line_heights(lines, line_spacing(properties), None, &fm, paragraph_mark);
    }

    fn auto(line: i32) -> CT_PPr {
        CT_PPr {
            line_spacing: Some(Twips(line)),
            line_rule: Some("auto".to_string()),
            ..Default::default()
        }
    }

    fn line_of(items: Vec<LineItem>, ascent: f64, descent: f64) -> LayoutLine {
        LayoutLine {
            items,
            width: 0.0,
            ascent,
            descent,
            line_gap: 0.0,
            height: ascent + descent,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        }
    }

    #[test]
    fn fx464_text_opt_out_preserves_object_line_advance() {
        let fm = FontManager::new_deterministic().expect("bundled fonts load");
        let mut lines = [line_of(vec![picture(20.0)], 20.0, 0.0)];
        restore_word_line_heights(
            &mut lines,
            LineSpacing::Multiple(1.5),
            Some((
                15.6,
                Some(crate::block::WordLineGridPolicy {
                    snap_text: false,
                    snap_other: true,
                }),
            )),
            &fm,
            Some(CALIBRI_11_MARK),
        );
        assert!((lines[0].height - 31.2).abs() < 1e-9);
        assert_eq!((lines[0].ascent, lines[0].descent), (20.0, 0.0));
    }

    fn picture(height: f64) -> LineItem {
        LineItem::Image {
            width: height,
            height,
            media_id: oxml_layout::MediaId(0),
        }
    }

    /// Word keeps a 100 point picture alone on its line at 100 points plus
    /// the proportional share of its Calibri 11 paragraph mark: 101.34 at
    /// 1.1 lines, 106.71 at 1.5 and 113.43 at 2, measured in Word 16.
    #[test]
    fn a_picture_line_scales_only_the_text_height_of_its_paragraph_mark() {
        for (line, expected) in [(240, 100.0), (264, 101.34), (360, 106.71), (480, 113.43)] {
            let mut lines = vec![line_of(vec![picture(100.0)], 100.0, 0.0)];
            restore(&mut lines, &auto(line), Some(CALIBRI_11_MARK));
            assert!(
                (lines[0].height - expected).abs() < 0.01,
                "w:line {line}: {} against Word's {expected}",
                lines[0].height
            );
            assert_eq!((lines[0].ascent, lines[0].descent), (100.0, 0.0));
        }
    }

    /// A caption set in Arial 12 scales by its own 2355/2048 em line, and a
    /// figure wrapped in its alternative text stands exactly as the picture.
    #[test]
    fn a_picture_line_takes_its_text_height_from_the_paragraph_mark_font() {
        let arial_12 = FontMetrics {
            ascent: 12.0 * 1854.0 / 2048.0,
            descent: 12.0 * 434.0 / 2048.0,
            line_gap: 12.0 * 67.0 / 2048.0,
            units_per_em: 2048,
        };
        let figure = LineItem::Figure {
            item: Box::new(picture(100.0)),
            alternate_text: "A figure".to_owned(),
            structure_id: None,
        };
        let mut lines = vec![line_of(vec![figure], 100.0, 0.0)];
        restore(&mut lines, &auto(360), Some(arial_12));
        // Word 16: 106.90.
        assert!((lines[0].height - (100.0 + 0.5 * 12.0 * 2355.0 / 2048.0)).abs() < 1e-9);
        assert!((lines[0].height - 106.90).abs() < 0.01);
    }

    /// Exact and at-least spacing are not proportional, so a picture line
    /// under either keeps the rule it has always had.
    #[test]
    fn exact_and_at_least_spacing_keep_their_picture_line_rules() {
        for (spacing, rule, expected) in [
            (300, "exact", 15.0),
            (300, "atLeast", 100.0),
            (2400, "atLeast", 120.0),
        ] {
            let mut lines = vec![line_of(vec![picture(100.0)], 100.0, 0.0)];
            let properties = CT_PPr {
                line_spacing: Some(Twips(spacing)),
                line_rule: Some(rule.to_owned()),
                ..Default::default()
            };
            restore(&mut lines, &properties, Some(CALIBRI_11_MARK));
            assert_eq!(lines[0].height, expected, "{rule} {spacing}");
        }
    }

    #[test]
    fn fx458_oversized_list_marker_uses_body_or_paragraph_mark_descent() {
        let segment = |text: &str, ascent, descent| oxml_layout::TextSegment {
            text: text.to_owned(),
            direction: oxml_layout::TextDirection::Auto,
            source: None,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![],
            advances: vec![],
            width: 8.0,
            ascent,
            descent,
            line_gap: 0.0,
            color: oxml_layout::Color::BLACK,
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
        let marker = LineItem::Marker(segment("1", 11.2, 2.6));
        let body = LineItem::Text(segment("Sample", 8.0, 1.68));
        let mark = FontMetrics {
            ascent: 8.0,
            descent: 1.68,
            line_gap: 0.0,
            units_per_em: 2048,
        };
        let mut lines = [
            line_of(vec![marker.clone(), body], 11.2, 2.6),
            line_of(vec![marker.clone()], 11.2, 2.6),
            line_of(
                vec![marker.clone(), LineItem::Text(segment(" ", 7.4, 1.0))],
                11.2,
                2.6,
            ),
            line_of(
                vec![marker.clone(), LineItem::Text(segment("Tall", 12.0, 3.2))],
                12.0,
                3.2,
            ),
        ];
        restore(&mut lines, &auto(240), Some(mark));
        for (line, (ascent, descent)) in
            lines
                .iter()
                .zip([(11.2, 1.68), (11.2, 1.68), (11.2, 1.68), (12.0, 3.2)])
        {
            let expected = ascent + descent;
            assert!((line.ascent - ascent).abs() < 1e-9);
            assert!((line.descent - descent).abs() < 1e-9);
            assert!(
                (line.height - expected).abs() < 1e-9,
                "{} != {expected}",
                line.height
            );
        }

        let mut continuation = [
            line_of(vec![marker.clone()], 11.2, 2.6),
            line_of(Vec::new(), 8.0, 1.68),
        ];
        continuation[0].is_last = false;
        continuation[0].forced_break_after = Some(oxml_layout::ForcedBreakKind::Line);
        restore(&mut continuation, &auto(240), Some(mark));
        assert!(
            (continuation[1].height - 9.68).abs() < 1e-9,
            "empty continuation used {} instead of its paragraph mark",
            continuation[1].height
        );

        let mut missing_mark = [line_of(vec![marker.clone()], 11.2, 2.6)];
        restore(&mut missing_mark, &auto(240), None);
        assert!((missing_mark[0].height - 13.8).abs() < 1e-9);
        let exact = CT_PPr {
            line_spacing: Some(Twips(340)),
            line_rule: Some("exact".to_owned()),
            ..Default::default()
        };
        let mut fixed = [line_of(vec![marker], 11.2, 2.6)];
        restore(&mut fixed, &exact, Some(mark));
        assert_eq!(fixed[0].height, 17.0);
    }

    #[test]
    fn word_auto_spacing_uses_glyph_height_not_point_size() {
        let mut lines = vec![LayoutLine {
            items: Vec::new(),
            width: 0.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 2.0,
            height: 12.0,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        }];
        let properties = CT_PPr {
            line_spacing: Some(Twips(480)),
            line_rule: Some("auto".to_string()),
            ..Default::default()
        };
        restore(&mut lines, &properties, None);
        assert_eq!(lines[0].height, 26.0);
        assert_eq!(lines[0].line_gap, 0.0);
    }

    #[test]
    fn table_cell_line_advance_matches_measured_row_height() {
        let source = LayoutLine {
            items: Vec::new(),
            width: 0.0,
            ascent: 9.0,
            descent: 3.0,
            line_gap: 0.0,
            height: 12.0,
            indent_left: 0.0,
            available_width: 400.0,
            is_last: true,
            forced_break_after: None,
        };
        for (spacing, rule, expected) in [
            (None, None, 12.0),
            (Some(Twips(360)), Some("exact"), 18.0),
            (Some(Twips(400)), Some("atLeast"), 20.0),
        ] {
            let mut lines = vec![source.clone(); 3];
            let properties = CT_PPr {
                line_spacing: spacing,
                line_rule: rule.map(str::to_owned),
                ..Default::default()
            };
            restore(&mut lines, &properties, None);
            let row_height = 3.0 + lines.iter().map(|line| line.height).sum::<f64>() + 5.0;
            assert_eq!(row_height, 3.0 + 3.0 * expected + 5.0);
        }
    }

    #[test]
    fn fx536_at_least_zero_line_spacing_opts_out_of_doc_grid_pitch() {
        let mk_line = |ascent: f64, descent: f64| LayoutLine {
            items: Vec::new(),
            width: 0.0,
            ascent,
            descent,
            line_gap: 0.0,
            height: ascent + descent,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        };
        let fm = FontManager::new_deterministic().expect("bundled fonts load");
        let grid = Some((18.0, None));

        // line="0" lineRule="atLeast" opts out of 18pt docGrid snapping.
        let mut opt_out = vec![mk_line(22.0, 6.9), mk_line(13.0, 4.0)];
        let opt_out_props = CT_PPr {
            line_spacing: Some(Twips(0)),
            line_rule: Some("atLeast".to_string()),
            ..Default::default()
        };
        restore_word_line_heights(&mut opt_out, line_spacing(&opt_out_props), grid, &fm, None);
        assert!((opt_out[0].height - 28.9).abs() < 0.01);
        assert!((opt_out[1].height - 17.0).abs() < 0.01);

        // Negative control: positive atLeast and auto still snap to 18pt grid multiples.
        let mut auto_snap = vec![mk_line(22.0, 6.9), mk_line(13.0, 4.0)];
        let auto_props = CT_PPr {
            line_spacing: Some(Twips(240)),
            line_rule: Some("auto".to_string()),
            ..Default::default()
        };
        restore_word_line_heights(&mut auto_snap, line_spacing(&auto_props), grid, &fm, None);
        assert!((auto_snap[0].height - 36.0).abs() < 0.01);
        assert!((auto_snap[1].height - 18.0).abs() < 0.01);

        let mut pos_at_least = vec![mk_line(13.0, 4.0)];
        let pos_props = CT_PPr {
            line_spacing: Some(Twips(200)),
            line_rule: Some("atLeast".to_string()),
            ..Default::default()
        };
        restore_word_line_heights(&mut pos_at_least, line_spacing(&pos_props), grid, &fm, None);
        assert!((pos_at_least[0].height - 18.0).abs() < 0.01);
    }
}
