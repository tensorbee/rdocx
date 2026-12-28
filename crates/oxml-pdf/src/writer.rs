//! PDF document writer: assembles pages, fonts, images, metadata, and outlines.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use oxml_layout::{
    Color, FillRule, FontId, GradientStop, LayoutResult, LineCap, LineJoin, Paint, Path,
    PathCommand, PathElement, PositionedElement, Stroke, Transform, walk,
};
use pdf_writer::types::{
    ActionType, AnnotationFlags, AnnotationType, CheckBoxState, CidFontType, ColorSpaceOperand,
    FieldFlags, FieldType, FontFlags, FunctionShadingType, LineCapStyle, LineJoinStyle,
    OutputIntentSubtype, Predictor, SystemInfo, TabOrder, TextRenderingMode,
};
use pdf_writer::{Content, Filter, Finish, Name, Pdf, Rect, Ref, Str, TextStr};

use crate::font::{self, PreparedFont};
use crate::image;
use crate::structure::{
    FormTag, PreparedStructure, has_content_stream_output, has_marked_content, valid_structure,
};
use crate::{PdfConformance, PdfError, PdfFormField, PdfFormValue, conformance};

struct AlphaEntry {
    key: u32,
    alpha: f32,
    name: String,
    reference: Ref,
}

struct AlphaStates {
    entries: Vec<AlphaEntry>,
    by_key: HashMap<u32, usize>,
}

impl AlphaStates {
    fn new(pages: &[Arc<oxml_layout::PageFrame>], alloc: &mut impl FnMut() -> Ref) -> Self {
        let mut keys = BTreeSet::new();
        for page in pages {
            collect_page_alpha_keys(page, &mut keys);
        }

        let entries: Vec<AlphaEntry> = keys
            .into_iter()
            .enumerate()
            .map(|(index, key)| AlphaEntry {
                key,
                alpha: f32::from_bits(key),
                name: format!("GS{index}"),
                reference: alloc(),
            })
            .collect();
        let by_key = entries
            .iter()
            .enumerate()
            .map(|(index, entry)| (entry.key, index))
            .collect();
        Self { entries, by_key }
    }

    fn entry(&self, alpha: f64) -> Option<&AlphaEntry> {
        let key = alpha_key(alpha)?;
        self.by_key.get(&key).map(|index| &self.entries[*index])
    }

    fn page_entries(&self, page: &oxml_layout::PageFrame) -> Vec<&AlphaEntry> {
        let mut keys = BTreeSet::new();
        collect_page_alpha_keys(page, &mut keys);
        keys.into_iter()
            .filter_map(|key| self.by_key.get(&key).map(|index| &self.entries[*index]))
            .collect()
    }
}

fn alpha_key(alpha: f64) -> Option<u32> {
    let normalized = if alpha.is_finite() {
        alpha.clamp(0.0, 1.0) as f32
    } else {
        1.0
    };
    let normalized = if normalized == 0.0 { 0.0 } else { normalized };
    (normalized < 1.0).then(|| normalized.to_bits())
}

fn collect_page_alpha_keys(page: &oxml_layout::PageFrame, keys: &mut BTreeSet<u32>) {
    if let Some(paint) = &page.background {
        collect_paint_alpha(paint, keys);
    }
    collect_alpha_keys(&page.elements, keys);
}

fn collect_alpha_keys(elements: &[PositionedElement], keys: &mut BTreeSet<u32>) {
    for element in elements {
        match element {
            PositionedElement::Text(run) if !(run.text.is_empty() && run.glyph_ids.is_empty()) => {
                insert_alpha(keys, run.color.a)
            }
            PositionedElement::Text(_) => {}
            PositionedElement::MultilingualText(run)
                if !(run.logical_text.is_empty() && run.glyph_ids.is_empty()) =>
            {
                insert_alpha(keys, run.color.a)
            }
            PositionedElement::MultilingualText(_) => {}
            PositionedElement::Line { color, .. } | PositionedElement::FilledRect { color, .. } => {
                insert_alpha(keys, color.a)
            }
            PositionedElement::Path(path) => {
                if let Some(paint) = &path.fill {
                    collect_paint_alpha(paint, keys);
                }
                if let Some(stroke) = &path.stroke {
                    collect_paint_alpha(&stroke.paint, keys);
                }
            }
            PositionedElement::Group(group) => {
                insert_alpha(keys, group.opacity);
                collect_alpha_keys(&group.children, keys);
            }
            PositionedElement::MarkedContent { children, .. } => {
                collect_alpha_keys(children, keys);
            }
            _ => {}
        }
    }
}

fn collect_paint_alpha(paint: &Paint, keys: &mut BTreeSet<u32>) {
    match paint {
        Paint::Solid(color) => insert_alpha(keys, color.a),
        Paint::Grid { colors, .. } => {
            for color in colors {
                insert_alpha(keys, color.a);
            }
        }
        _ => {}
    }
}

fn insert_alpha(keys: &mut BTreeSet<u32>, alpha: f64) {
    if let Some(key) = alpha_key(alpha) {
        keys.insert(key);
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum GradientTarget {
    /// The page background, registered at leaf 0 of its page.
    Background,
    Fill,
    Stroke,
}

enum GradientGeometry {
    Linear([f32; 4]),
    Radial([f32; 6]),
    Grid {
        bounds: oxml_layout::Rect,
        columns: u16,
        rows: u16,
        colors: Vec<Color>,
    },
}

struct GradientEntry {
    page_idx: usize,
    name: String,
    pattern_ref: Ref,
    shading_ref: Ref,
    stitching_ref: Ref,
    interval_refs: Vec<Ref>,
    matrix: Transform,
    geometry: GradientGeometry,
    stops: Vec<GradientStop>,
    extend: [bool; 2],
}

struct GradientRegistry {
    entries: Vec<GradientEntry>,
    by_occurrence: HashMap<(usize, usize, GradientTarget), usize>,
}

impl GradientRegistry {
    fn new(pages: &[Arc<oxml_layout::PageFrame>], alloc: &mut impl FnMut() -> Ref) -> Self {
        let mut registry = Self {
            entries: Vec::new(),
            by_occurrence: HashMap::new(),
        };

        for (page_idx, page) in pages.iter().enumerate() {
            let mut leaf_idx = 0;
            let page_flip = Transform {
                a: 1.0,
                b: 0.0,
                c: 0.0,
                d: -1.0,
                e: 0.0,
                f: page.height,
            };
            if let Some(background) = &page.background {
                registry.collect(
                    background,
                    page_idx,
                    0,
                    GradientTarget::Background,
                    page_flip,
                    alloc,
                );
            }
            walk(&page.elements, &mut |element, transform| {
                let current_idx = leaf_idx;
                leaf_idx += 1;
                let PositionedElement::Path(path) = element else {
                    return;
                };
                if let Some(fill) = &path.fill {
                    registry.collect(
                        fill,
                        page_idx,
                        current_idx,
                        GradientTarget::Fill,
                        transform.then(page_flip),
                        alloc,
                    );
                }
                if let Some(stroke) = &path.stroke {
                    registry.collect(
                        &stroke.paint,
                        page_idx,
                        current_idx,
                        GradientTarget::Stroke,
                        transform.then(page_flip),
                        alloc,
                    );
                }
            });
        }

        registry
    }

    fn collect(
        &mut self,
        paint: &Paint,
        page_idx: usize,
        leaf_idx: usize,
        target: GradientTarget,
        matrix: Transform,
        alloc: &mut impl FnMut() -> Ref,
    ) {
        if let Paint::Grid {
            bounds,
            columns,
            rows,
            colors,
        } = paint
        {
            if Paint::grid(*bounds, *columns, *rows, colors.clone()).is_none() {
                return;
            }
            let index = self.entries.len();
            self.entries.push(GradientEntry {
                page_idx,
                name: format!("P{index}"),
                pattern_ref: alloc(),
                shading_ref: alloc(),
                stitching_ref: alloc(),
                interval_refs: Vec::new(),
                matrix,
                geometry: GradientGeometry::Grid {
                    bounds: *bounds,
                    columns: *columns,
                    rows: *rows,
                    colors: colors.clone(),
                },
                stops: Vec::new(),
                extend: [true, true],
            });
            self.by_occurrence
                .insert((page_idx, leaf_idx, target), index);
            return;
        }
        let (geometry, stops, extend) = match paint {
            Paint::Linear {
                start,
                end,
                stops,
                extend,
            } => (
                GradientGeometry::Linear([
                    start.x as f32,
                    start.y as f32,
                    end.x as f32,
                    end.y as f32,
                ]),
                stops,
                *extend,
            ),
            Paint::Radial {
                center,
                radius,
                focal,
                stops,
                extend,
            } => (
                GradientGeometry::Radial([
                    focal.x as f32,
                    focal.y as f32,
                    0.0,
                    center.x as f32,
                    center.y as f32,
                    finite_f32(*radius).max(0.0),
                ]),
                stops,
                *extend,
            ),
            Paint::Solid(_) | Paint::Tile { .. } | Paint::Grid { .. } => return,
        };

        let Some(stops) = normalize_gradient_stops(stops) else {
            return;
        };
        let stops = complete_gradient_domain(stops);
        let index = self.entries.len();
        let interval_refs = (1..stops.len()).map(|_| alloc()).collect();
        self.entries.push(GradientEntry {
            page_idx,
            name: format!("P{index}"),
            pattern_ref: alloc(),
            shading_ref: alloc(),
            stitching_ref: alloc(),
            interval_refs,
            matrix,
            geometry,
            stops,
            extend: [extend.0, extend.1],
        });
        self.by_occurrence
            .insert((page_idx, leaf_idx, target), index);
    }

    fn entry(
        &self,
        page_idx: usize,
        leaf_idx: usize,
        target: GradientTarget,
    ) -> Option<&GradientEntry> {
        self.by_occurrence
            .get(&(page_idx, leaf_idx, target))
            .map(|index| &self.entries[*index])
    }

    fn page_entries(&self, page_idx: usize) -> impl Iterator<Item = &GradientEntry> {
        self.entries
            .iter()
            .filter(move |entry| entry.page_idx == page_idx)
    }
}

fn normalize_gradient_stops(stops: &[GradientStop]) -> Option<Vec<GradientStop>> {
    let mut normalized: Vec<GradientStop> = stops
        .iter()
        .map(|stop| GradientStop {
            offset: normalized_offset(stop.offset),
            color: composite_stop_alpha(stop.color),
        })
        .collect();
    normalized.sort_by(|left, right| left.offset.total_cmp(&right.offset));

    let mut deduplicated: Vec<GradientStop> = Vec::with_capacity(normalized.len());
    for stop in normalized {
        if let Some(previous) = deduplicated.last_mut()
            && previous.offset == stop.offset
        {
            *previous = stop;
        } else {
            deduplicated.push(stop);
        }
    }

    match deduplicated.as_slice() {
        [] => None,
        [stop] => Some(vec![
            GradientStop {
                offset: 0.0,
                color: stop.color,
            },
            GradientStop {
                offset: 1.0,
                color: stop.color,
            },
        ]),
        _ => Some(deduplicated),
    }
}

fn complete_gradient_domain(mut stops: Vec<GradientStop>) -> Vec<GradientStop> {
    let first = stops[0];
    if first.offset > 0.0 {
        stops.insert(
            0,
            GradientStop {
                offset: 0.0,
                color: first.color,
            },
        );
    }

    let last = stops[stops.len() - 1];
    if last.offset < 1.0 {
        stops.push(GradientStop {
            offset: 1.0,
            color: last.color,
        });
    }
    stops
}

fn normalized_offset(offset: f64) -> f64 {
    if offset.is_nan() {
        0.0
    } else {
        offset.clamp(0.0, 1.0)
    }
}

fn composite_stop_alpha(color: Color) -> Color {
    let alpha = if color.a.is_finite() {
        color.a.clamp(0.0, 1.0)
    } else {
        1.0
    };
    Color {
        r: color.r * alpha + (1.0 - alpha),
        g: color.g * alpha + (1.0 - alpha),
        b: color.b * alpha + (1.0 - alpha),
        a: 1.0,
    }
}

fn finite_f32(value: f64) -> f32 {
    if value.is_finite() { value as f32 } else { 0.0 }
}

fn accessibility_xmp(title: &str) -> Vec<u8> {
    let title = title
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;");
    format!(
        r#"<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:pdfuaid="http://www.aiim.org/pdfua/ns/id/">
<dc:title><rdf:Alt><rdf:li xml:lang="x-default">{title}</rdf:li></rdf:Alt></dc:title>
<pdfuaid:part>1</pdfuaid:part>
</rdf:Description>
</rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>"#
    )
    .into_bytes()
}

struct PreparedField<'a> {
    source: &'a PdfFormField,
    name: String,
    tooltip: Option<&'a str>,
    appearance_text: &'a str,
    font: Option<usize>,
    reference: Option<Ref>,
    widgets: Vec<PreparedWidget>,
}

impl PreparedField<'_> {
    fn reference(&self) -> Ref {
        self.reference.expect("form object IDs allocated")
    }
}

struct PreparedWidget {
    page: usize,
    rect: Rect,
    owner: Option<oxml_layout::StructureId>,
    leaf_order: usize,
    appearance: FieldAppearance,
    references: Option<(Ref, Ref, Option<Ref>)>,
    struct_parent: Option<i32>,
}

impl PreparedWidget {
    fn reference(&self) -> Ref {
        self.references.expect("form widget IDs allocated").0
    }
}

struct PreparedFieldFont {
    font: font::FieldFont,
    shaper: Option<(oxml_layout::FontManager, FontId)>,
    references: Option<[Ref; 6]>,
}

impl PreparedFieldFont {
    fn references(&self) -> [Ref; 6] {
        self.references.expect("field font IDs allocated")
    }
}

#[derive(Default)]
struct FieldAppearance {
    size: f32,
    glyphs: Vec<FieldGlyph>,
}

struct FieldGlyph {
    cid: u16,
    x: f32,
    y: f32,
    scale: f32,
}

impl PreparedFieldFont {
    fn shape(&mut self, text: &str, rect: Rect, multiline: bool) -> Option<FieldAppearance> {
        use oxml_layout::{
            FontManager, InlineItem, LineBreakParams, LineItem, TextDirection, TextSegment,
            break_multilingual_into_lines,
        };

        let width = f64::from((rect.x2 - rect.x1 - 2.0).max(0.0));
        let height = f64::from(rect.y2 - rect.y1);
        let size = (height * 0.75).min(12.0);
        let mut appearance = FieldAppearance {
            size: size as f32,
            glyphs: Vec::new(),
        };
        if text.is_empty() {
            return Some(appearance);
        }
        if self.shaper.is_none() {
            let font = &self.font.data;
            let mut manager =
                FontManager::new_with_fonts(vec![(font.family.clone(), font.data.to_vec())]);
            let id = manager
                .resolve_font(Some(&font.family), font.bold, font.italic)
                .ok()?;
            if manager.font_data(id).ok()?.data != font.data {
                return None;
            }
            self.shaper = Some((manager, id));
        }
        let (manager, font_id) = self.shaper.as_mut()?;
        let metrics = manager.metrics(*font_id, size).ok()?;
        let text = text
            .replace("\r\n", "\n")
            .replace('\r', "\n")
            .replace('\t', " ");
        let text = if multiline {
            text
        } else {
            text.replace('\n', " ")
        };
        let params = LineBreakParams {
            available_width: width,
            wrap: multiline,
            ..Default::default()
        };
        let mut top = height;
        for paragraph in text.split('\n') {
            if paragraph.is_empty() {
                top -= metrics.ascent + metrics.descent + metrics.line_gap;
                continue;
            }
            let segment = TextSegment {
                text: paragraph.to_owned(),
                direction: TextDirection::Auto,
                source: None,
                font_id: *font_id,
                font_size: size,
                glyph_ids: Vec::new(),
                advances: Vec::new(),
                width: 0.0,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: self.font.data.bold,
                italic: self.font.data.italic,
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
            let items: Vec<_> = manager
                .shape_multilingual_text(segment, None, TextDirection::Auto, !multiline)
                .ok()?
                .into_iter()
                .map(InlineItem::MultilingualText)
                .collect();
            let mut lines =
                break_multilingual_into_lines(&items, &params, manager, TextDirection::Auto)
                    .ok()?;
            // The editable field can allow multiple lines even when its current
            // value was placed on a single Word line. A substitute field face
            // can wrap that value into a second line outside the widget.
            let fit_on_one_line = multiline
                && !text.contains('\n')
                && matches!(lines.as_slice(), [first, second, ..]
                    if first.height + second.baseline_offset() + second.descent > height);
            if fit_on_one_line {
                let one_line = LineBreakParams {
                    wrap: false,
                    ..params.clone()
                };
                lines =
                    break_multilingual_into_lines(&items, &one_line, manager, TextDirection::Auto)
                        .ok()?;
            }
            for line in lines {
                let baseline = top - line.baseline_offset();
                let scale = if (!multiline || fit_on_one_line) && line.width > width {
                    width / line.width
                } else {
                    1.0
                };
                let mut run_x = 0.0;
                for item in line.items {
                    let LineItem::MultilingualText(run) = item else {
                        return None;
                    };
                    if run.base().font_id != *font_id {
                        return None;
                    }
                    let chars: Vec<_> = run.text().chars().collect();
                    let mut advance_x = 0.0;
                    let mut advance_y = 0.0;
                    for (index, &glyph) in run.base().glyph_ids.iter().enumerate() {
                        let cluster =
                            run.clusters()
                                .get(run.clusters().partition_point(|cluster| {
                                    cluster.glyph_end as usize <= index
                                }))?;
                        let logical: String = chars
                            [cluster.char_start as usize..cluster.char_end as usize]
                            .iter()
                            .collect();
                        let cid = self.font.appearance_code(glyph, &logical)?;
                        appearance.glyphs.push(FieldGlyph {
                            cid,
                            x: (1.0 + (run_x + advance_x + run.x_offsets()[index]) * scale) as f32,
                            y: (baseline + advance_y + run.y_offsets()[index]) as f32,
                            scale: scale as f32,
                        });
                        advance_x += run.x_advances()[index];
                        advance_y += run.y_advances()[index];
                    }
                    run_x += run.width();
                }
                top -= line.height;
            }
        }
        Some(appearance)
    }
}

#[derive(Clone, Default)]
struct FormPageLeaves {
    values: BTreeMap<usize, (usize, usize)>,
    anchors: BTreeMap<usize, Vec<(usize, usize, bool)>>,
    unanchored_fields: Vec<usize>,
}

pub(crate) struct PreparedForm<'a> {
    fields: Vec<PreparedField<'a>>,
    fonts: Vec<PreparedFieldFont>,
}

impl<'a> PreparedForm<'a> {
    pub(crate) fn new(
        layout: &LayoutResult,
        fields: &'a [PdfFormField],
    ) -> Result<(LayoutResult, Self), PdfError> {
        let mut form = Self {
            fields: Vec::new(),
            fonts: Vec::new(),
        };
        let mut source_fonts = BTreeMap::new();
        let mut names = BTreeSet::new();
        let mut page_leaves = vec![FormPageLeaves::default(); layout.pages.len()];
        let mut fallback_font = None;
        for field in fields {
            let error = |reason: &str| invalid_field(field, reason);
            let name = field.name.replace('%', "%25").replace('.', "%2E");
            if name.trim().is_empty() || !names.insert(name.clone()) {
                return Err(error("field name must be nonblank and unique"));
            }
            if field.occurrences.is_empty() {
                return Err(error("no placed occurrence"));
            }
            if matches!(field.value, PdfFormValue::Signature) && field.occurrences.len() != 1 {
                return Err(error(
                    "a signature field requires exactly one placed widget",
                ));
            }
            let mut widgets = Vec::new();
            for (index, occurrence) in field.occurrences.iter().enumerate() {
                let [widget] = occurrence.as_slice() else {
                    let pages: Vec<_> = occurrence
                        .iter()
                        .map(|widget| widget.page_index.saturating_add(1))
                        .collect();
                    return Err(error(&format!(
                        "a complete occurrence must occupy one page, found {pages:?}"
                    )));
                };
                let Some(page) = layout.pages.get(widget.page_index) else {
                    return Err(error("widget is outside the layout page range"));
                };
                let r = widget.rect;
                let [left, bottom, right, top] = [
                    r.x as f32,
                    (page.height - r.y - r.height) as f32,
                    (r.x + r.width) as f32,
                    (page.height - r.y) as f32,
                ];
                let width = right - left;
                let height = top - bottom;
                if ![left, bottom, right, top, width, height]
                    .into_iter()
                    .all(f32::is_finite)
                    || width <= 0.0
                    || height <= 0.0
                {
                    return Err(error("widget rectangle must be finite with positive area"));
                }
                let leaves = &mut page_leaves[widget.page_index];
                let field_index = form.fields.len();
                if let Some((leaf, after)) = widget.reading_order_anchor {
                    if !widget.value_leaf_indices.is_empty() {
                        return Err(error(
                            "reading-order anchor is incompatible with value paint",
                        ));
                    }
                    leaves
                        .anchors
                        .entry(leaf)
                        .or_default()
                        .push((field_index, index, after));
                } else if widget.value_leaf_indices.is_empty() {
                    leaves.unanchored_fields.push(field_index);
                }
                for leaf in &widget.value_leaf_indices {
                    if leaves.values.insert(*leaf, (field_index, index)).is_some() {
                        return Err(error("a value paint leaf has multiple owners"));
                    }
                }
                widgets.push(PreparedWidget {
                    page: widget.page_index,
                    rect: Rect::new(left, bottom, right, top),
                    owner: None,
                    leaf_order: if widget.value_leaf_indices.is_empty() {
                        0
                    } else {
                        usize::MAX
                    },
                    appearance: FieldAppearance::default(),
                    references: None,
                    struct_parent: None,
                });
            }
            let (appearance_text, font) = match &field.value {
                PdfFormValue::CheckBox { .. } | PdfFormValue::Signature => ("", None),
                value => {
                    let source = field.occurrences[0][0].font_id;
                    let prepared = *source_fonts.entry(source).or_insert_with(|| {
                        let source = layout
                            .fonts
                            .iter()
                            .rev()
                            .find(|font| Some(font.id) == source)?;
                        let font = font::FieldFont::new(source)?;
                        let index = form.fonts.len();
                        form.fonts.push(PreparedFieldFont {
                            font,
                            shaper: None,
                            references: None,
                        });
                        Some(index)
                    });
                    let index = match prepared.or(fallback_font) {
                        Some(index) => index,
                        None => {
                            let mut manager = oxml_layout::font::FontManager::new_deterministic()
                                .map_err(|_| {
                                error("bundled editable field font unavailable")
                            })?;
                            let id = manager
                                .resolve_font(Some("Liberation Sans"), false, false)
                                .map_err(|_| error("bundled editable field font unavailable"))?;
                            let data = manager
                                .font_data(id)
                                .map_err(|_| error("bundled editable field font unavailable"))?;
                            let font = font::FieldFont::new(&data)
                                .ok_or_else(|| error("bundled editable field font unavailable"))?;
                            let index = form.fonts.len();
                            form.fonts.push(PreparedFieldFont {
                                font,
                                shaper: None,
                                references: None,
                            });
                            fallback_font = Some(index);
                            index
                        }
                    };
                    let verify = |value: &str| {
                        if let Some(ch) = appearance_chars(value)
                            .find(|ch| !form.fonts[index].font.codes.contains_key(ch))
                        {
                            return Err(error(&format!(
                                "editable font cannot represent U+{:04X}",
                                ch as u32
                            )));
                        }
                        Ok(())
                    };
                    let text = match value {
                        PdfFormValue::Text { value, .. } => value.as_str(),
                        PdfFormValue::Choice {
                            editable,
                            options,
                            selected,
                        } => {
                            for (_, label) in options {
                                verify(label)?;
                            }
                            match selected {
                                Some(value) => {
                                    match options.iter().find(|(export, _)| export == value) {
                                        Some((_, label)) => label,
                                        None if *editable => value,
                                        None => {
                                            return Err(error(
                                                "selected value is absent from the choice options",
                                            ));
                                        }
                                    }
                                }
                                None => "",
                            }
                        }
                        PdfFormValue::CheckBox { .. } | PdfFormValue::Signature => {
                            unreachable!("this field has no shaped text appearance")
                        }
                    };
                    verify(text)?;
                    (text, Some(index))
                }
            };
            if let Some(index) = font {
                let multiline = matches!(
                    field.value,
                    PdfFormValue::Text {
                        multiline: true,
                        ..
                    }
                );
                for widget in &mut widgets {
                    widget.appearance = form.fonts[index]
                        .shape(appearance_text, widget.rect, multiline)
                        .ok_or_else(|| {
                            error("current value could not be shaped with its editable font")
                        })?;
                }
            }
            form.fields.push(PreparedField {
                source: field,
                name,
                tooltip: field
                    .tooltip
                    .as_deref()
                    .filter(|tip| !tip.trim().is_empty()),
                appearance_text,
                font,
                reference: None,
                widgets,
            });
        }
        let mut filtered = layout.clone();
        let tagged = layout
            .structure
            .as_ref()
            .is_some_and(|structure| valid_structure(structure, &layout.pages));
        for (page_index, (page, leaves)) in filtered.pages.iter_mut().zip(page_leaves).enumerate() {
            if tagged
                && let Some(&field) = leaves.unanchored_fields.first()
                && has_marked_content(&page.elements)
            {
                return Err(invalid_field(
                    form.fields[field].source,
                    "widget without value paint requires a reading-order anchor on this tagged page",
                ));
            }
            if leaves.values.is_empty() && leaves.anchors.is_empty() {
                continue;
            }
            let page = Arc::make_mut(page);
            let mut original = 0;
            let mut kept = 0;
            filter_value_leaves(
                &mut page.elements,
                None,
                &leaves,
                &mut form.fields,
                &mut original,
                &mut kept,
            )?;
            if let Some((_, &(field, _))) = leaves.values.range(original..).next() {
                return Err(invalid_field(
                    form.fields[field].source,
                    "value paint leaf is outside its page",
                ));
            }
            if let Some((_, anchors)) = leaves.anchors.range(original..).next() {
                return Err(invalid_field(
                    form.fields[anchors[0].0].source,
                    "reading-order anchor is outside its page",
                ));
            }
            if tagged {
                let mut cuts = BTreeMap::<_, BTreeSet<_>>::new();
                for widget in form.widgets_on_page(page_index) {
                    if let Some(owner) = widget.owner {
                        cuts.entry(owner).or_default().insert(widget.leaf_order);
                    }
                }
                let mut splitter = FormMarkSplitter {
                    cuts: &cuts,
                    cursor: 0,
                };
                page.elements = splitter.elements(std::mem::take(&mut page.elements));
            }
        }
        for font in &mut form.fonts {
            font.shaper = None;
        }
        Ok((filtered, form))
    }

    fn allocate(&mut self, alloc: &mut impl FnMut() -> Ref) {
        for font in &mut self.fonts {
            font.references = Some(std::array::from_fn(|_| alloc()));
        }
        for field in &mut self.fields {
            field.reference = Some(alloc());
            for widget in &mut field.widgets {
                let off =
                    matches!(field.source.value, PdfFormValue::CheckBox { .. }).then(&mut *alloc);
                widget.references = Some((alloc(), alloc(), off));
            }
        }
    }

    fn widgets_on_page(&self, page: usize) -> impl Iterator<Item = &PreparedWidget> {
        self.fields
            .iter()
            .flat_map(|field| &field.widgets)
            .filter(move |widget| widget.page == page)
    }

    fn date_formats(&self) -> Vec<(&str, &str)> {
        self.fields
            .iter()
            .filter_map(|field| {
                if let PdfFormValue::Text {
                    date_format: Some(format),
                    ..
                } = &field.source.value
                {
                    Some((field.name.as_str(), format.as_str()))
                } else {
                    None
                }
            })
            .collect()
    }

    fn add_tags(&mut self, structure: &mut PreparedStructure<'_>, alloc: &mut impl FnMut() -> Ref) {
        for field in &mut self.fields {
            for widget in &mut field.widgets {
                let alt = field.tooltip.is_none().then(|| field.name.clone());
                widget.struct_parent = Some(structure.add_form(FormTag {
                    reference: alloc(),
                    annotation: widget.reference(),
                    page: widget.page,
                    leaf_order: widget.leaf_order,
                    owner: widget.owner,
                    alt,
                }));
            }
        }
    }

    fn write(&self, pdf: &mut Pdf, pages: &[Ref]) {
        for font in &self.fonts {
            write_field_font(pdf, font);
        }
        for field in &self.fields {
            let mut dictionary = pdf.form_field(field.reference());
            dictionary.partial_name(TextStr(&field.name));
            dictionary.children(field.widgets.iter().map(PreparedWidget::reference));
            if let Some(tooltip) = field.tooltip {
                dictionary.alternate_name(TextStr(tooltip));
            }
            if let Some(index) = field.font {
                let appearance = format!("/{} 0 Tf 0 g", field_font_name(index));
                dictionary.vartext_default_appearance(Str(appearance.as_bytes()));
            }
            let state = match &field.source.value {
                PdfFormValue::Signature => {
                    dictionary.field_type(FieldType::Signature);
                    None
                }
                PdfFormValue::Text {
                    value, multiline, ..
                } => {
                    dictionary
                        .field_type(FieldType::Text)
                        .text_value(TextStr(value));
                    if *multiline {
                        dictionary.field_flags(FieldFlags::MULTILINE);
                    }
                    None
                }
                PdfFormValue::CheckBox { checked } => {
                    let state = if *checked {
                        CheckBoxState::Yes
                    } else {
                        CheckBoxState::Off
                    };
                    dictionary
                        .field_type(FieldType::Button)
                        .checkbox_value(state);
                    Some(if *checked { Name(b"Yes") } else { Name(b"Off") })
                }
                PdfFormValue::Choice {
                    editable,
                    options,
                    selected,
                } => {
                    let flags = FieldFlags::COMBO
                        | if *editable {
                            FieldFlags::EDIT
                        } else {
                            FieldFlags::empty()
                        };
                    dictionary.field_type(FieldType::Choice).field_flags(flags);
                    dictionary.choice_options().exports(
                        options
                            .iter()
                            .map(|(export, label)| (TextStr(label), TextStr(export))),
                    );
                    if let Some(value) = selected {
                        dictionary.choice_value(Some(TextStr(value)));
                    }
                    None
                }
            };
            dictionary.finish();
            for widget in &field.widgets {
                let (reference, normal, off) =
                    widget.references.expect("form widget IDs allocated");
                let mut annotation = pdf.annotation(reference);
                annotation
                    .subtype(AnnotationType::Widget)
                    .parent(field.reference())
                    .page(pages[widget.page])
                    .rect(widget.rect)
                    .flags(AnnotationFlags::PRINT);
                if let Some(parent) = widget.struct_parent {
                    annotation.struct_parent(parent);
                }
                if let (Some(state), Some(off)) = (state, off) {
                    annotation.appearance_state(state);
                    annotation
                        .appearance()
                        .normal()
                        .streams()
                        .pair(Name(b"Off"), off)
                        .pair(Name(b"Yes"), normal);
                } else {
                    annotation.appearance().normal().stream(normal);
                }
                annotation.finish();
                if let Some(off) = off {
                    write_widget_appearance(pdf, off, widget.rect, None, false);
                }
                let text = field.font.map(|index| {
                    (
                        index,
                        &self.fonts[index],
                        field.appearance_text,
                        &widget.appearance,
                    )
                });
                write_widget_appearance(pdf, normal, widget.rect, text, state.is_some());
            }
        }
    }
}

fn invalid_field(field: &PdfFormField, reason: &str) -> PdfError {
    PdfError::InvalidFormField {
        field: field.name.clone(),
        reason: reason.to_owned(),
    }
}

fn appearance_chars(text: &str) -> impl Iterator<Item = char> {
    text.chars()
        .filter(|ch| *ch != '\r' && *ch != '\n')
        .map(|ch| if ch == '\t' { ' ' } else { ch })
}

fn filter_value_leaves(
    elements: &mut Vec<PositionedElement>,
    owner: Option<oxml_layout::StructureId>,
    leaves: &FormPageLeaves,
    fields: &mut [PreparedField<'_>],
    original: &mut usize,
    kept: &mut usize,
) -> Result<(), PdfError> {
    let mut output = Vec::with_capacity(elements.len());
    for mut element in std::mem::take(elements) {
        match &mut element {
            PositionedElement::Group(group) => {
                filter_value_leaves(&mut group.children, owner, leaves, fields, original, kept)?;
            }
            PositionedElement::MarkedContent {
                structure,
                children,
            } => {
                filter_value_leaves(
                    children,
                    structure.or(owner),
                    leaves,
                    fields,
                    original,
                    kept,
                )?;
            }
            leaf => {
                let index = *original;
                *original += 1;
                let value_widget = leaves.values.get(&index);
                if let Some(anchors) = leaves.anchors.get(&index) {
                    for &(field, widget, after) in anchors {
                        let widget = &mut fields[field].widgets[widget];
                        widget.owner = owner;
                        widget.leaf_order = *kept + usize::from(after && value_widget.is_none());
                    }
                }
                if let Some(&(field, widget)) = value_widget {
                    if !matches!(
                        leaf,
                        PositionedElement::Text(_)
                            | PositionedElement::MultilingualText(_)
                            | PositionedElement::Line { .. }
                            | PositionedElement::FilledRect { .. }
                    ) {
                        return Err(invalid_field(
                            fields[field].source,
                            "value paint index is not text or a text decoration",
                        ));
                    }
                    let widget = &mut fields[field].widgets[widget];
                    if widget.leaf_order == usize::MAX {
                        widget.owner = owner;
                        widget.leaf_order = *kept;
                    }
                    continue;
                }
                *kept += 1;
            }
        }
        output.push(element);
    }
    *elements = output;
    Ok(())
}

// Turn nested layout marks into sibling MCID runs under the nearest owner.
// Groups keep their graphics state intact. A group needing an internal split
// carries its inherited mark into its children.
struct FormMarkSplitter<'a> {
    cuts: &'a BTreeMap<oxml_layout::StructureId, BTreeSet<usize>>,
    cursor: usize,
}

impl FormMarkSplitter<'_> {
    fn elements(&mut self, input: Vec<PositionedElement>) -> Vec<PositionedElement> {
        let mut output = Vec::with_capacity(input.len());
        for element in input {
            self.element(element, &mut output);
        }
        output
    }

    fn element(&mut self, mut element: PositionedElement, output: &mut Vec<PositionedElement>) {
        match &mut element {
            PositionedElement::Group(group) => {
                group.children = self.elements(std::mem::take(&mut group.children));
            }
            PositionedElement::MarkedContent {
                structure: Some(owner),
                children,
            } => {
                output.extend(self.marked(*owner, std::mem::take(children)));
                return;
            }
            _ => self.cursor += count_paint_leaves(std::slice::from_ref(&element)),
        }
        output.push(element);
    }

    fn marked(
        &mut self,
        owner: oxml_layout::StructureId,
        children: Vec<PositionedElement>,
    ) -> Vec<PositionedElement> {
        let cuts = self.cuts.get(&owner);
        let mut output = Vec::new();
        let mut pending = Vec::new();
        let flush = |output: &mut Vec<_>, pending: &mut Vec<_>| {
            if !pending.is_empty() {
                output.push(PositionedElement::MarkedContent {
                    structure: Some(owner),
                    children: std::mem::take(pending),
                });
            }
        };
        for mut child in children {
            if cuts.is_some_and(|cuts| cuts.contains(&self.cursor)) {
                flush(&mut output, &mut pending);
            }
            match &mut child {
                PositionedElement::MarkedContent { .. } => {
                    // An emptied semantic child can still own a Form at this boundary.
                    flush(&mut output, &mut pending);
                    self.element(child, &mut output);
                }
                PositionedElement::Group(group) => {
                    let end = self.cursor + count_paint_leaves(&group.children);
                    let internal_cut = end > self.cursor
                        && cuts.is_some_and(|cuts| {
                            use std::ops::Bound::Excluded;
                            cuts.range((Excluded(self.cursor), Excluded(end)))
                                .next()
                                .is_some()
                        });
                    if internal_cut || contains_mark_wrapper(&group.children) {
                        flush(&mut output, &mut pending);
                        group.children = self.marked(owner, std::mem::take(&mut group.children));
                        output.push(child);
                    } else {
                        self.cursor = end;
                        pending.push(child);
                    }
                }
                _ => {
                    self.cursor += 1;
                    pending.push(child);
                }
            }
        }
        flush(&mut output, &mut pending);
        output
    }
}

fn contains_mark_wrapper(elements: &[PositionedElement]) -> bool {
    elements.iter().any(|element| match element {
        PositionedElement::MarkedContent { .. } => true,
        PositionedElement::Group(group) => contains_mark_wrapper(&group.children),
        _ => false,
    })
}

fn count_paint_leaves(elements: &[PositionedElement]) -> usize {
    let mut count = 0;
    walk(elements, &mut |_, _| count += 1);
    count
}

fn field_font_name(index: usize) -> String {
    format!("FF{index}")
}

fn write_field_font(pdf: &mut Pdf, prepared: &PreparedFieldFont) {
    let [type0, cid, descriptor, bytes, unicode, mapping] = prepared.references();
    let font = &prepared.font;
    let base = Name(font.postscript_name.as_bytes());
    pdf.type0_font(type0)
        .base_font(base)
        .encoding_predefined(Name(b"Identity-H"))
        .descendant_font(cid)
        .to_unicode(unicode);
    let mut child = pdf.cid_font(cid);
    child
        .subtype(CidFontType::Type2)
        .base_font(base)
        .system_info(SystemInfo {
            registry: Str(b"Adobe"),
            ordering: Str(b"Identity"),
            supplement: 0,
        })
        .font_descriptor(descriptor)
        .cid_to_gid_map_stream(mapping);
    child.widths().consecutive(1, font.widths.iter().copied());
    child.finish();
    let metrics = font::get_font_metrics(&font.data).expect("checked static field font");
    let mut description = pdf.font_descriptor(descriptor);
    description
        .name(base)
        .flags(
            FontFlags::NON_SYMBOLIC
                | if font.data.italic {
                    FontFlags::ITALIC
                } else {
                    FontFlags::empty()
                },
        )
        .bbox(Rect::new(
            metrics.bbox[0] as f32,
            metrics.bbox[1] as f32,
            metrics.bbox[2] as f32,
            metrics.bbox[3] as f32,
        ))
        .italic_angle(metrics.italic_angle as f32)
        .ascent(metrics.ascent as f32)
        .descent(metrics.descent as f32)
        .cap_height(metrics.cap_height as f32)
        .stem_v(metrics.stem_v as f32)
        .font_file2(bytes);
    description.finish();
    let compressed = deflate_job(&font.data.data, 0);
    let mut stream = pdf.stream(bytes, &compressed);
    stream.filter(Filter::FlateDecode);
    stream.pair(Name(b"Length1"), font.data.data.len() as i32);
    stream.finish();
    let cmap = font.unicode_cmap();
    for (reference, content) in [(unicode, &cmap), (mapping, &font.cid_to_gid)] {
        let compressed = deflate_job(content, 0);
        pdf.stream(reference, &compressed)
            .filter(Filter::FlateDecode);
    }
}

fn write_widget_appearance(
    pdf: &mut Pdf,
    reference: Ref,
    rect: Rect,
    text: Option<(usize, &PreparedFieldFont, &str, &FieldAppearance)>,
    checked: bool,
) {
    let width = rect.x2 - rect.x1;
    let height = rect.y2 - rect.y1;
    let mut content = Content::new();
    if let Some((index, _, value, text)) = text {
        let name = field_font_name(index);
        content
            .save_state()
            .rect(0.0, 0.0, width, height)
            .clip_nonzero()
            .end_path()
            .begin_marked_content(Name(b"Tx"));
        if !text.glyphs.is_empty() {
            content
                .begin_marked_content_with_properties(Name(b"Span"))
                .properties()
                .actual_text(TextStr(value));
            content
                .begin_text()
                .set_font(Name(name.as_bytes()), text.size)
                .set_fill_gray(0.0);
            for glyph in &text.glyphs {
                content
                    .set_text_matrix([glyph.scale, 0.0, 0.0, 1.0, glyph.x, glyph.y])
                    .show(Str(&glyph.cid.to_be_bytes()));
            }
            content.end_text().end_marked_content();
        }
        content.end_marked_content().restore_state();
    } else {
        let stroke = width.min(height) * 0.06;
        content
            .set_stroke_gray(0.0)
            .set_line_width(stroke)
            .rect(stroke, stroke, width - 2.0 * stroke, height - 2.0 * stroke)
            .stroke();
        if checked {
            content
                .move_to(width * 0.2, height * 0.52)
                .line_to(width * 0.43, height * 0.2)
                .line_to(width * 0.8, height * 0.8)
                .stroke();
        }
    }
    let contents = content.finish();
    let mut appearance = pdf.form_xobject(reference, &contents);
    appearance.bbox(Rect::new(0.0, 0.0, width, height));
    let mut resources = appearance.resources();
    if let Some((index, font, _, _)) = text {
        resources.fonts().pair(
            Name(field_font_name(index).as_bytes()),
            font.references()[0],
        );
    }
}

/// Write a complete PDF document from layout results.
pub(crate) fn write_pdf(layout: &LayoutResult) -> Vec<u8> {
    let Ok(prepared_fonts) = font::prepare_fonts(layout) else {
        return Vec::new();
    };
    write_pdf_impl(layout, None, prepared_fonts, None)
}

pub(crate) fn write_pdf_impl(
    layout: &LayoutResult,
    profile: Option<PdfConformance>,
    prepared_fonts: BTreeMap<FontId, PreparedFont>,
    mut form: Option<PreparedForm<'_>>,
) -> Vec<u8> {
    let mut pdf = Pdf::new();
    if profile.is_some() {
        pdf.set_file_id((
            conformance::FILE_IDENTIFIER.to_vec(),
            conformance::FILE_IDENTIFIER.to_vec(),
        ));
    }

    // ── Reference ID allocation ──────────────────────────────────────
    let mut next_id = 1;
    let mut alloc = || {
        let r = Ref::new(next_id);
        next_id += 1;
        r
    };

    let catalog_id = alloc();
    let page_tree_id = alloc();
    let info_id = alloc();
    let outline_root_id = alloc();

    // Pre-allocate page IDs
    let page_ids: Vec<Ref> = layout.pages.iter().map(|_| alloc()).collect();
    let content_ids: Vec<Ref> = layout.pages.iter().map(|_| alloc()).collect();

    // ── Font preparation ─────────────────────────────────────────────
    // Preparation and failure checking completed before allocating output.
    // Preserve successful layout font order for stable existing PDF object IDs.
    let mut font_refs: BTreeMap<FontId, (Ref, Ref, Ref, Ref, Ref)> = BTreeMap::new();
    for source in &layout.fonts {
        if prepared_fonts.contains_key(&source.id) {
            font_refs.insert(source.id, (alloc(), alloc(), alloc(), alloc(), alloc()));
        }
    }
    // Resource names are dense ordinals in first layout order of the prepared
    // fonts. Layout font IDs stay references into this layout's font data.
    let mut font_names: BTreeMap<FontId, String> = BTreeMap::new();
    for source in &layout.fonts {
        if prepared_fonts.contains_key(&source.id) && !font_names.contains_key(&source.id) {
            let name = format!("F{}", font_names.len());
            font_names.insert(source.id, name);
        }
    }

    // ── Image collection ─────────────────────────────────────────────
    // One XObject per exact image identity, in first successful occurrence
    // order. Every occurrence keeps its own name and maps to its owner.
    let mut image_entries: Vec<ImageEntry> = Vec::new();
    let mut image_index: ImageIndex = Some(HashMap::new());
    // Map from (page_index, element_index) to image_entries index
    let mut image_map: HashMap<(usize, usize), usize> = HashMap::new();

    // A serial site passes `None` and looks the identity up before decoding.
    // A window pair passes both finished decodes and looks up afterwards.
    // References are allocated only for a new successful identity, in source
    // order, so a failed decode or a repeat consumes no IDs.
    let mut record = |page_idx: usize,
                      current_idx: usize,
                      encoded: &Arc<[u8]>,
                      content_type: &str,
                      decoded: Option<Option<image::DecodedImage>>| {
        let digest = image_index.as_ref().map(|_| image_digest(encoded));
        let found = |entries: &[ImageEntry], index: &ImageIndex| {
            find_image(entries, index, digest, encoded, content_type)
        };
        let (owner, decoded) = match decoded {
            None => match found(&image_entries, &image_index) {
                Some(owner) => (Some(owner), None),
                None => (
                    None,
                    decode_job(
                        page_idx,
                        (current_idx, &**encoded, content_type),
                        &layout.fonts,
                    ),
                ),
            },
            Some(decoded) => {
                let owner = decoded
                    .as_ref()
                    .and_then(|_| found(&image_entries, &image_index));
                (owner, decoded)
            }
        };
        if let Some(owner) = owner {
            image_map.insert((page_idx, current_idx), owner);
        } else if let Some(decoded) = decoded {
            let png_stream = image::try_pdf_png_stream(encoded, &decoded);
            let xobject_ref = alloc();
            let smask_ref = if decoded.alpha.is_some() {
                Some(alloc())
            } else {
                None
            };
            let idx = image_entries.len();
            image_entries.push(ImageEntry {
                decoded,
                png_stream,
                xobject_ref,
                smask_ref,
                encoded: Arc::clone(encoded),
                content_type: content_type.to_owned(),
                route: image::image_decode_route(encoded, content_type),
            });
            image_map.insert((page_idx, current_idx), idx);
            if let Some(digest) = digest {
                enroll_image(&mut image_index, digest, idx);
            }
        }
        #[cfg(test)]
        crate::fx305_consumed("image-decode", (page_idx << 16) | current_idx);
    };

    let window = crate::two_job_window();
    for (page_idx, page) in layout.pages.iter().enumerate() {
        if window && direct_decode_page(&page.elements) {
            // A flat page's slice order is the walker's identity-transformed
            // leaf order. At most one earlier occurrence waits for a partner.
            let mut pending: Option<(usize, &Arc<[u8]>, &str)> = None;
            let mut elem_idx = 0;
            for element in &page.elements {
                if matches!(element, PositionedElement::Text(run) if run.text.is_empty() && run.glyph_ids.is_empty())
                {
                    continue;
                }
                let current_idx = elem_idx;
                elem_idx += 1;
                let PositionedElement::Image {
                    data, content_type, ..
                } = element
                else {
                    continue;
                };
                if data.is_empty() {
                    continue;
                }
                let Some(earlier) = pending.take() else {
                    pending = Some((current_idx, data, content_type));
                    continue;
                };
                let later = (current_idx, &**data, content_type.as_str());
                match decode_pair(
                    page_idx,
                    (earlier.0, &**earlier.1, earlier.2),
                    later,
                    &layout.fonts,
                ) {
                    Some((decoded, later_decoded)) => {
                        record(page_idx, earlier.0, earlier.1, earlier.2, Some(decoded));
                        let later_decoded = later_decoded
                            .unwrap_or_else(|payload| std::panic::resume_unwind(payload));
                        record(
                            page_idx,
                            current_idx,
                            data,
                            content_type,
                            Some(later_decoded),
                        );
                    }
                    None => {
                        // Worker creation failed before either decode started.
                        record(page_idx, earlier.0, earlier.1, earlier.2, None);
                        record(page_idx, current_idx, data, content_type, None);
                    }
                }
            }
            if let Some(last) = pending {
                record(page_idx, last.0, last.1, last.2, None);
            }
            continue;
        }
        let mut elem_idx = 0;
        walk(&page.elements, &mut |element, _| {
            if matches!(element, PositionedElement::Text(run) if run.text.is_empty() && run.glyph_ids.is_empty())
            {
                return;
            }
            let current_idx = elem_idx;
            elem_idx += 1;
            if let PositionedElement::Image {
                data, content_type, ..
            } = element
            {
                if data.is_empty() {
                    return;
                }
                record(page_idx, current_idx, data, content_type, None);
            }
        });
    }

    // ── Group shadow XObjects (Effect::OuterShadow / GaussianRectShadow) ──
    struct ShadowEntry {
        page_idx: usize,
        group_idx: usize,
        name: String,
        rect: oxml_layout::Rect,
        decoded: image::DecodedImage,
        xobject_ref: Ref,
        smask_ref: Option<Ref>,
    }
    let mut shadow_entries: Vec<ShadowEntry> = Vec::new();
    fn collect_group_shadows(
        page_idx: usize,
        elements: &[PositionedElement],
        fonts: &[oxml_layout::FontData],
        accumulated_transform: oxml_layout::Transform,
        group_idx: &mut usize,
        alloc: &mut impl FnMut() -> Ref,
        entries: &mut Vec<ShadowEntry>,
    ) {
        for element in elements {
            match element {
                PositionedElement::Group(group) => {
                    let current = *group_idx;
                    *group_idx += 1;
                    let group_world = group.transform.then(accumulated_transform);
                    if let Some((rect, decoded)) =
                        crate::raster::render_group_shadow_for_pdf(group, fonts, group_world)
                    {
                        let xobject_ref = alloc();
                        let smask_ref = decoded.alpha.is_some().then(&mut *alloc);
                        entries.push(ShadowEntry {
                            page_idx,
                            group_idx: current,
                            name: format!("ImS{page_idx}_{current}"),
                            rect,
                            decoded,
                            xobject_ref,
                            smask_ref,
                        });
                    }
                    collect_group_shadows(
                        page_idx,
                        &group.children,
                        fonts,
                        group_world,
                        group_idx,
                        alloc,
                        entries,
                    );
                }
                PositionedElement::MarkedContent { children, .. } => {
                    collect_group_shadows(
                        page_idx,
                        children,
                        fonts,
                        accumulated_transform,
                        group_idx,
                        alloc,
                        entries,
                    );
                }
                _ => {}
            }
        }
    }
    for (page_idx, page) in layout.pages.iter().enumerate() {
        let mut group_idx = 0usize;
        collect_group_shadows(
            page_idx,
            &page.elements,
            &layout.fonts,
            oxml_layout::Transform::IDENTITY,
            &mut group_idx,
            &mut alloc,
            &mut shadow_entries,
        );
    }

    // ── Annotation refs ──────────────────────────────────────────────
    let mut annotation_refs: HashMap<(usize, usize), Ref> = HashMap::new();
    for (page_idx, page) in layout.pages.iter().enumerate() {
        let mut elem_idx = 0;
        walk(&page.elements, &mut |element, _| {
            let current_idx = elem_idx;
            elem_idx += 1;
            if let PositionedElement::LinkAnnotation { .. } = element {
                annotation_refs.insert((page_idx, current_idx), alloc());
            }
        });
    }

    let alpha_states = AlphaStates::new(&layout.pages, &mut alloc);
    let gradients = GradientRegistry::new(&layout.pages, &mut alloc);

    // ── Outline item refs ────────────────────────────────────────────
    let outline_item_ids: Vec<Ref> = layout.outlines.iter().map(|_| alloc()).collect();
    if let Some(form) = form.as_mut() {
        form.allocate(&mut alloc);
    }
    let mut tagged = layout
        .structure
        .as_ref()
        .and_then(|structure| PreparedStructure::new(structure, &layout.pages, &mut alloc));
    if let (Some(form), Some(tagged)) = (form.as_mut(), tagged.as_mut()) {
        form.add_tags(tagged, &mut alloc);
    }
    let declares_pdfua = tagged.is_some() && !layout_uses_notdef(layout);
    let dates = form
        .as_ref()
        .map_or_else(Vec::new, PreparedForm::date_formats);
    let metadata_id = (declares_pdfua || profile.is_some() || !dates.is_empty()).then(&mut alloc);
    let icc_profile_id = profile.map(|_| alloc());

    // ── Write catalog ────────────────────────────────────────────────
    {
        let mut cat = pdf.catalog(catalog_id);
        cat.pages(page_tree_id);
        if !layout.outlines.is_empty() {
            cat.outlines(outline_root_id);
        }
        if let Some(tagged) = tagged.as_ref() {
            cat.pair(Name(b"StructTreeRoot"), tagged.root_ref);
            cat.mark_info().marked(true).suspects(false);
            cat.lang(TextStr("und"));
            cat.viewer_preferences().display_doc_title(true);
            if let Some(metadata_id) = metadata_id {
                cat.metadata(metadata_id);
            }
        } else if let Some(metadata_id) = metadata_id {
            cat.metadata(metadata_id);
        }
        if let Some(form) = form.as_ref() {
            let mut acro = cat.form();
            acro.fields(form.fields.iter().map(|field| field.reference()));
            if !form.fonts.is_empty() {
                acro.default_appearance(Str(b"/FF0 0 Tf 0 g"));
                let mut resources = acro.default_resources();
                let mut fonts = resources.fonts();
                for (index, font) in form.fonts.iter().enumerate() {
                    fonts.pair(
                        Name(field_font_name(index).as_bytes()),
                        font.references()[0],
                    );
                }
            }
        }
        if let Some(icc_profile_id) = icc_profile_id {
            let mut intents = cat.output_intents();
            let mut intent = intents.push();
            intent
                .subtype(OutputIntentSubtype::PDFA)
                .output_condition(TextStr("sRGB IEC61966-2.1"))
                .output_condition_identifier(TextStr("sRGB2014"))
                .registry_name(TextStr("https://registry.color.org"))
                .info(TextStr("sRGB2014"))
                .dest_output_profile(icc_profile_id);
            intent.finish();
            intents.finish();
        }
    }

    // ── Write page tree ──────────────────────────────────────────────
    {
        let mut pages = pdf.pages(page_tree_id);
        pages.count(layout.pages.len() as i32);
        pages.kids(page_ids.iter().copied());
    }

    // ── Write document info ──────────────────────────────────────────
    if let Some(meta) = &layout.metadata {
        let mut info = pdf.document_info(info_id);
        if let Some(title) = meta
            .title
            .as_deref()
            .or_else(|| (tagged.is_some() || profile.is_some()).then_some("Untitled document"))
        {
            info.title(TextStr(title));
        }
        if let Some(author) = &meta.author {
            info.author(TextStr(author));
        }
        if let Some(subject) = &meta.subject {
            info.subject(TextStr(subject));
        }
        if let Some(keywords) = &meta.keywords {
            info.keywords(TextStr(keywords));
        }
        if let Some(creator) = &meta.creator {
            info.creator(TextStr(creator));
        }
        info.producer(TextStr("rdocx-pdf"));
    } else if tagged.is_some() || profile.is_some() {
        let mut info = pdf.document_info(info_id);
        info.title(TextStr("Untitled document"));
        info.producer(TextStr("rdocx-pdf"));
    }

    if let Some(metadata_id) = metadata_id {
        let xmp = if let Some(profile) = profile {
            conformance::archival_xmp(layout, profile, declares_pdfua)
        } else {
            let title = layout
                .metadata
                .as_ref()
                .and_then(|meta| meta.title.as_deref())
                .unwrap_or("Untitled document");
            if declares_pdfua {
                accessibility_xmp(title)
            } else {
                conformance::passive_xmp()
            }
        };
        let xmp = conformance::form_date_xmp(xmp, &dates, profile.is_some());
        pdf.metadata(metadata_id, &xmp).finish();
    }

    if let Some(icc_profile_id) = icc_profile_id {
        let mut icc = pdf.icc_profile(icc_profile_id, conformance::SRGB2014);
        icc.n(3);
        icc.alternate().device_rgb();
        icc.finish();
    }

    // ── Write fonts ──────────────────────────────────────────────────
    for (font_id, prepared) in &prepared_fonts {
        let (type0_ref, cid_ref, descriptor_ref, stream_ref, cmap_ref) = font_refs[font_id];

        let source_face = font::instanced_face(&prepared.font_data)
            .expect("contributing font was prepared before PDF allocation");
        let mut base_name = sanitize_font_name(
            &prepared.font_data.family,
            source_face.is_bold(),
            source_face.is_italic(),
        );
        for (tag, value) in &prepared.font_data.variations {
            base_name.push('-');
            base_name.extend(
                tag.iter()
                    .copied()
                    .filter(u8::is_ascii_alphanumeric)
                    .map(char::from),
            );
            base_name.push_str(&value.to_string().replace('-', "m").replace('.', "p"));
        }
        if prepared.font_data.synthetic_bold {
            base_name.push_str("-SyntheticBold");
        }
        if prepared.font_data.synthetic_italic {
            base_name.push_str("-SyntheticItalic");
        }

        // Type0 font (composite font)
        let mut type0 = pdf.type0_font(type0_ref);
        type0
            .base_font(Name(base_name.as_bytes()))
            .encoding_predefined(Name(b"Identity-H"))
            .descendant_font(cid_ref)
            .to_unicode(cmap_ref);
        type0.finish();

        // CID font
        let mut cid = pdf.cid_font(cid_ref);
        cid.subtype(CidFontType::Type2);
        cid.base_font(Name(base_name.as_bytes()));
        cid.system_info(SystemInfo {
            registry: Str(b"Adobe"),
            ordering: Str(b"Identity"),
            supplement: 0,
        });
        cid.font_descriptor(descriptor_ref);
        cid.default_width(0.0);
        cid.cid_to_gid_map_predefined(Name(b"Identity"));

        // Write widths
        if !prepared.widths.is_empty() {
            let mut widths = cid.widths();
            // Group consecutive glyph IDs for the W array
            let mut i = 0;
            while i < prepared.widths.len() {
                let start_gid = prepared.widths[i].0;
                let mut consecutive_widths = vec![prepared.widths[i].1 as f32];
                let mut j = i + 1;
                while j < prepared.widths.len()
                    && prepared.widths[j].0 == start_gid + (j - i) as u16
                {
                    consecutive_widths.push(prepared.widths[j].1 as f32);
                    j += 1;
                }
                widths.consecutive(start_gid, consecutive_widths.iter().copied());
                i = j;
            }
            widths.finish();
        }
        cid.finish();

        // Font descriptor
        if let Some(metrics) = font::get_font_metrics(&prepared.font_data) {
            let mut desc = pdf.font_descriptor(descriptor_ref);
            desc.name(Name(base_name.as_bytes()));

            let mut flags = FontFlags::empty();
            if source_face.is_italic()
                || prepared.font_data.synthetic_italic
                || prepared.font_data.variations.iter().any(|(tag, value)| {
                    (*tag == *b"ital" && *value != 0.0) || (*tag == *b"slnt" && *value != 0.0)
                })
            {
                flags |= FontFlags::ITALIC;
            }
            // Most text fonts are not fixed pitch and not symbolic
            flags |= FontFlags::NON_SYMBOLIC;
            desc.flags(flags);

            desc.bbox(Rect::new(
                metrics.bbox[0] as f32,
                metrics.bbox[1] as f32,
                metrics.bbox[2] as f32,
                metrics.bbox[3] as f32,
            ));
            desc.italic_angle(metrics.italic_angle as f32);
            desc.ascent(metrics.ascent as f32);
            desc.descent(metrics.descent as f32);
            desc.cap_height(metrics.cap_height as f32);
            desc.stem_v(metrics.stem_v as f32);
            desc.font_file2(stream_ref);
            desc.finish();
        }

        // Font stream (subset TrueType data). Its compression may pair with
        // this same font's CMap compression, never with a later font.
        let paired = if window {
            deflate_pair(&prepared.subset_bytes, &prepared.cmap_bytes)
        } else {
            None
        };
        let (compressed, paired_cmap) = match paired {
            Some((compressed, cmap)) => (compressed, Some(cmap)),
            None => (deflate_job(&prepared.subset_bytes, 0), None),
        };
        let mut stream = pdf.stream(stream_ref, &compressed);
        stream.filter(Filter::FlateDecode);
        stream.pair(Name(b"Length1"), prepared.subset_bytes.len() as i32);
        stream.finish();
        #[cfg(test)]
        crate::fx305_consumed("deflate", 0);

        // ToUnicode CMap stream
        let compressed_cmap = match paired_cmap {
            Some(cmap) => cmap.unwrap_or_else(|payload| std::panic::resume_unwind(payload)),
            None => deflate_job(&prepared.cmap_bytes, 1),
        };
        let mut cmap_stream = pdf.stream(cmap_ref, &compressed_cmap);
        cmap_stream.filter(Filter::FlateDecode);
        cmap_stream.finish();
        #[cfg(test)]
        crate::fx305_consumed("deflate", 1);
    }

    // ── Write image XObjects ─────────────────────────────────────────
    for entry in &image_entries {
        let dec = &entry.decoded;

        if let Some(stream) = &entry.png_stream {
            // Qualified PNG: its unchanged zlib stream and row filters, read
            // through the PDF PNG predictor. No alpha, so no soft mask.
            let mut img = pdf.image_xobject(entry.xobject_ref, &stream.idat);
            img.filter(Filter::FlateDecode);
            img.decode_parms()
                .predictor(Predictor::PngOptimum)
                .colors(i32::from(stream.colors))
                .bits_per_component(8)
                .columns(stream.width as i32);
            img.width(stream.width as i32);
            img.height(stream.height as i32);
            set_color_space(&mut img, dec.color_space);
            img.bits_per_component(8);
            img.finish();
        } else if dec.is_jpeg {
            // JPEG pass-through
            let mut img = pdf.image_xobject(entry.xobject_ref, &dec.data);
            img.filter(Filter::DctDecode);
            img.width(dec.width as i32);
            img.height(dec.height as i32);
            set_color_space(&mut img, dec.color_space);
            img.bits_per_component(8);
            if dec.invert_cmyk {
                img.decode([1.0, 0.0, 1.0, 0.0, 1.0, 0.0, 1.0, 0.0]);
            }
            img.finish();
        } else {
            // Raw pixel data, compress with Deflate. Color may pair with this
            // same entry's alpha compression when a soft mask is written.
            let mask = match (&dec.alpha, entry.smask_ref) {
                (Some(alpha), Some(smask_ref)) => Some((alpha, smask_ref)),
                _ => None,
            };
            let paired = match mask {
                Some((alpha, _)) if window => deflate_pair(&dec.data, alpha),
                _ => None,
            };
            let (compressed, paired_alpha) = match paired {
                Some((compressed, alpha)) => (compressed, Some(alpha)),
                None => (deflate_job(&dec.data, 0), None),
            };
            let mut img = pdf.image_xobject(entry.xobject_ref, &compressed);
            img.filter(Filter::FlateDecode);
            img.width(dec.width as i32);
            img.height(dec.height as i32);
            set_color_space(&mut img, dec.color_space);
            img.bits_per_component(8);
            if let Some(smask_ref) = entry.smask_ref {
                img.s_mask(smask_ref);
            }
            img.finish();
            #[cfg(test)]
            crate::fx305_consumed("deflate", 0);

            // Write soft mask (alpha channel) if present
            if let Some((alpha, smask_ref)) = mask {
                let compressed_alpha = match paired_alpha {
                    Some(alpha) => {
                        alpha.unwrap_or_else(|payload| std::panic::resume_unwind(payload))
                    }
                    None => deflate_job(alpha, 1),
                };
                let mut mask = pdf.image_xobject(smask_ref, &compressed_alpha);
                mask.filter(Filter::FlateDecode);
                mask.width(dec.width as i32);
                mask.height(dec.height as i32);
                mask.color_space().device_gray();
                mask.bits_per_component(8);
                mask.finish();
                #[cfg(test)]
                crate::fx305_consumed("deflate", 1);
            }
        }
    }

    for entry in &shadow_entries {
        let dec = &entry.decoded;
        let compressed = deflate_job(&dec.data, 0);
        let mut img = pdf.image_xobject(entry.xobject_ref, &compressed);
        img.filter(Filter::FlateDecode);
        img.width(dec.width as i32);
        img.height(dec.height as i32);
        set_color_space(&mut img, dec.color_space);
        img.bits_per_component(8);
        if let Some(smask_ref) = entry.smask_ref {
            img.s_mask(smask_ref);
        }
        img.finish();

        if let (Some(alpha), Some(smask_ref)) = (&dec.alpha, entry.smask_ref) {
            let compressed_alpha = deflate_job(alpha, 1);
            let mut mask = pdf.image_xobject(smask_ref, &compressed_alpha);
            mask.filter(Filter::FlateDecode);
            mask.width(dec.width as i32);
            mask.height(dec.height as i32);
            mask.color_space().device_gray();
            mask.bits_per_component(8);
            mask.finish();
        }
    }

    for entry in &alpha_states.entries {
        let mut state = pdf.ext_graphics(entry.reference);
        state.stroking_alpha(entry.alpha);
        state.non_stroking_alpha(entry.alpha);
        state.finish();
    }

    write_gradient_objects(&mut pdf, &gradients, &alpha_states);

    // ── Write pages ──────────────────────────────────────────────────
    let shadow_draw_map: HashMap<(usize, usize), (String, oxml_layout::Rect)> = shadow_entries
        .iter()
        .map(|entry| {
            (
                (entry.page_idx, entry.group_idx),
                (entry.name.clone(), entry.rect),
            )
        })
        .collect();
    let content_resources = PageContentResources {
        prepared_fonts: &prepared_fonts,
        font_names: &font_names,
        image_map: &image_map,
        shadow_map: &shadow_draw_map,
        alpha_states: &alpha_states,
        gradients: &gradients,
        structure: tagged.as_ref(),
    };
    // The original serial consumer of one page's compressed content: its
    // stream, page dictionary, resources and annotation references.
    let write_page =
        |pdf: &mut Pdf, page_idx: usize, page: &oxml_layout::PageFrame, compressed: &[u8]| {
            let page_id = page_ids[page_idx];
            let content_id = content_ids[page_idx];
            let mut stream = pdf.stream(content_id, compressed);
            stream.filter(Filter::FlateDecode);
            stream.finish();

            // Write page dictionary
            let mut page_dict = pdf.page(page_id);
            page_dict.parent(page_tree_id);
            page_dict.media_box(Rect::new(0.0, 0.0, page.width as f32, page.height as f32));
            page_dict.contents(content_id);
            if tagged.is_some() {
                page_dict.struct_parents(page_idx as i32);
            }

            // Resources: fonts + images
            let mut resources = page_dict.resources();

            // Font resources
            if !prepared_fonts.is_empty() {
                let mut font_dict = resources.fonts();
                for (font_id, (type0_ref, _, _, _, _)) in &font_refs {
                    font_dict.pair(Name(font_names[font_id].as_bytes()), *type0_ref);
                }
                font_dict.finish();
            }

            // Image XObject resources
            // Sorted by element index. `image_map` is hashed, and its iteration
            // order reached the /XObject dictionary, so the same page named its
            // images in a different order on every run.
            let mut page_images: Vec<(usize, usize)> = image_map
                .iter()
                .filter(|((pi, _), _)| *pi == page_idx)
                .map(|((_, ei), img_idx)| (*ei, *img_idx))
                .collect();
            page_images.sort_unstable();
            let mut page_image_names: Vec<(String, Ref)> = page_images
                .into_iter()
                .map(|(ei, img_idx)| {
                    (
                        format!("Im{}_{}", page_idx, ei),
                        image_entries[img_idx].xobject_ref,
                    )
                })
                .collect();
            for entry in shadow_entries.iter().filter(|e| e.page_idx == page_idx) {
                page_image_names.push((entry.name.clone(), entry.xobject_ref));
            }

            if !page_image_names.is_empty() {
                let mut xobjects = resources.x_objects();
                for (name, xobj_ref) in &page_image_names {
                    xobjects.pair(Name(name.as_bytes()), *xobj_ref);
                }
                xobjects.finish();
            }

            let page_alpha_states = alpha_states.page_entries(page);
            if !page_alpha_states.is_empty() {
                let mut states = resources.ext_g_states();
                for entry in page_alpha_states {
                    states.pair(Name(entry.name.as_bytes()), entry.reference);
                }
                states.finish();
            }

            let page_gradients: Vec<_> = gradients.page_entries(page_idx).collect();
            if !page_gradients.is_empty() {
                let mut patterns = resources.patterns();
                for entry in page_gradients {
                    patterns.pair(Name(entry.name.as_bytes()), entry.pattern_ref);
                }
                patterns.finish();
            }

            resources.finish();

            // Annotations (hyperlinks)
            let mut page_annotations = Vec::new();
            let mut elem_idx = 0;
            walk(&page.elements, &mut |element, _| {
                let current_idx = elem_idx;
                elem_idx += 1;
                if matches!(element, PositionedElement::LinkAnnotation { .. })
                    && let Some(reference) = annotation_refs.get(&(page_idx, current_idx))
                {
                    page_annotations.push(*reference);
                }
            });

            if let Some(form) = form.as_ref() {
                page_annotations.extend(
                    form.widgets_on_page(page_idx)
                        .map(PreparedWidget::reference),
                );
                if tagged.is_some() && !page_annotations.is_empty() {
                    page_dict.tab_order(TabOrder::StructureOrder);
                }
            }
            if !page_annotations.is_empty() {
                page_dict.annotations(page_annotations.iter().copied());
            }

            page_dict.finish();
            #[cfg(test)]
            crate::fx305_consumed("page", page_idx);
        };
    let mut page_idx = 0;
    while let Some(page) = layout.pages.get(page_idx) {
        let later = layout
            .pages
            .get(page_idx + 1)
            .filter(|later| window && flat_page_content(page) && flat_page_content(later));
        let Some(later_page) = later else {
            write_page(
                &mut pdf,
                page_idx,
                page,
                &page_content_job(page_idx, page, content_resources),
            );
            page_idx += 1;
            continue;
        };
        match page_content_pair(
            (page_idx, page),
            (page_idx + 1, later_page),
            content_resources,
        ) {
            Some((compressed, later)) => {
                write_page(&mut pdf, page_idx, page, &compressed);
                drop(compressed);
                let later = later.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
                write_page(&mut pdf, page_idx + 1, later_page, &later);
            }
            None => {
                // Worker creation failed before either page job started.
                let compressed = page_content_job(page_idx, page, content_resources);
                write_page(&mut pdf, page_idx, page, &compressed);
                drop(compressed);
                let later = page_content_job(page_idx + 1, later_page, content_resources);
                write_page(&mut pdf, page_idx + 1, later_page, &later);
            }
        }
        page_idx += 2;
    }

    // ── Write link annotations ───────────────────────────────────────
    for (page_idx, page) in layout.pages.iter().enumerate() {
        let mut elem_idx = 0;
        walk(&page.elements, &mut |element, transform| {
            let current_idx = elem_idx;
            elem_idx += 1;
            if let PositionedElement::LinkAnnotation { rect, url } = element
                && let Some(&annot_ref) = annotation_refs.get(&(page_idx, current_idx))
            {
                let rect = transform.transform_rect_bbox(*rect);
                let page_height = page.height;
                let mut annot = pdf.annotation(annot_ref);
                annot.subtype(AnnotationType::Link);
                annot.rect(Rect::new(
                    rect.x as f32,
                    (page_height - rect.y - rect.height) as f32,
                    (rect.x + rect.width) as f32,
                    (page_height - rect.y) as f32,
                ));
                annot.border(0.0, 0.0, 0.0, None);
                if profile.is_some() {
                    annot.flags(AnnotationFlags::PRINT);
                }
                annot
                    .action()
                    .action_type(ActionType::Uri)
                    .uri(Str(url.as_bytes()));
                annot.finish();
            }
        });
    }

    if let Some(form) = form.as_ref() {
        form.write(&mut pdf, &page_ids);
    }

    // ── Write outlines/bookmarks ─────────────────────────────────────
    if !layout.outlines.is_empty() {
        write_outlines(
            &mut pdf,
            outline_root_id,
            &layout.outlines,
            &outline_item_ids,
            &page_ids,
            layout,
        );
    }

    if let Some(tagged) = tagged.as_ref() {
        tagged.write(&mut pdf, &page_ids);
    }

    pdf.finish()
}

fn layout_uses_notdef(layout: &LayoutResult) -> bool {
    layout.pages.iter().any(|page| {
        let mut found = false;
        walk(&page.elements, &mut |element, _| {
            if let PositionedElement::Text(run) = element
                && run.glyph_ids.contains(&0)
            {
                found = true;
            }
            if let PositionedElement::MultilingualText(run) = element
                && run.glyph_ids.contains(&0)
            {
                found = true;
            }
        });
        found
    })
}

fn write_gradient_objects(pdf: &mut Pdf, gradients: &GradientRegistry, alpha_states: &AlphaStates) {
    for entry in &gradients.entries {
        if let GradientGeometry::Grid {
            bounds,
            columns,
            rows,
            colors,
        } = &entry.geometry
        {
            let mut content = Content::new();
            let dx = bounds.width / f64::from(*columns);
            let dy = bounds.height / f64::from(*rows);
            // Merge only identical adjacent source samples, retaining every colour and alpha.
            for row in 0..usize::from(*rows) {
                let mut col = 0;
                while col < usize::from(*columns) {
                    let color = colors[row * usize::from(*columns) + col];
                    let mut end = col + 1;
                    while end < usize::from(*columns)
                        && colors[row * usize::from(*columns) + end] == color
                    {
                        end += 1;
                    }
                    content.save_state();
                    set_fill_color(&mut content, color, alpha_states);
                    content.rect(
                        (bounds.x + col as f64 * dx) as f32,
                        (bounds.y + row as f64 * dy) as f32,
                        ((end - col) as f64 * dx) as f32,
                        dy as f32,
                    );
                    content.fill_nonzero();
                    content.restore_state();
                    col = end;
                }
            }
            let bytes = content.finish();
            let mut pattern = pdf.tiling_pattern(entry.pattern_ref, &bytes);
            pattern.paint_type(pdf_writer::types::PaintType::Colored);
            pattern.tiling_type(pdf_writer::types::TilingType::ConstantSpacing);
            pattern.bbox(Rect::new(
                bounds.x as f32,
                bounds.y as f32,
                (bounds.x + bounds.width) as f32,
                (bounds.y + bounds.height) as f32,
            ));
            pattern.x_step(bounds.width as f32);
            pattern.y_step(bounds.height as f32);
            pattern.matrix([
                entry.matrix.a as f32,
                entry.matrix.b as f32,
                entry.matrix.c as f32,
                entry.matrix.d as f32,
                entry.matrix.e as f32,
                entry.matrix.f as f32,
            ]);
            let mut resources = pattern.resources();
            let mut states = resources.ext_g_states();
            for state in &alpha_states.entries {
                states.pair(Name(state.name.as_bytes()), state.reference);
            }
            states.finish();
            resources.finish();
            pattern.finish();
            continue;
        }
        let mut pattern = pdf.shading_pattern(entry.pattern_ref);
        pattern.shading_ref(entry.shading_ref);
        pattern.matrix([
            entry.matrix.a as f32,
            entry.matrix.b as f32,
            entry.matrix.c as f32,
            entry.matrix.d as f32,
            entry.matrix.e as f32,
            entry.matrix.f as f32,
        ]);
        pattern.finish();

        let mut shading = pdf.function_shading(entry.shading_ref);
        match &entry.geometry {
            GradientGeometry::Linear(coords) => {
                shading.shading_type(FunctionShadingType::Axial);
                shading.coords(*coords);
            }
            GradientGeometry::Radial(coords) => {
                shading.shading_type(FunctionShadingType::Radial);
                shading.coords(*coords);
            }
            GradientGeometry::Grid { .. } => unreachable!("handled above"),
        }
        shading.color_space().device_rgb();
        shading
            .insert(Name(b"Domain"))
            .array()
            .items([0.0_f32, 1.0_f32]);
        shading.extend(entry.extend);
        shading.function(entry.stitching_ref);
        shading.finish();

        let mut stitching = pdf.stitching_function(entry.stitching_ref);
        stitching.domain([0.0, 1.0]);
        stitching.functions(entry.interval_refs.iter().copied());
        stitching.bounds(
            entry.stops[1..entry.stops.len() - 1]
                .iter()
                .map(|stop| stop.offset as f32),
        );
        stitching.encode(entry.interval_refs.iter().flat_map(|_| [0.0_f32, 1.0_f32]));
        stitching.finish();

        for ((start, end), reference) in entry
            .stops
            .windows(2)
            .map(|pair| (&pair[0], &pair[1]))
            .zip(entry.interval_refs.iter())
        {
            let mut function = pdf.exponential_function(*reference);
            function.domain([0.0, 1.0]);
            function.c0([
                start.color.r as f32,
                start.color.g as f32,
                start.color.b as f32,
            ]);
            function.c1([end.color.r as f32, end.color.g as f32, end.color.b as f32]);
            function.n(1.0);
            function.finish();
        }
    }
}

/// One published image XObject and the complete exact identity that owns it.
struct ImageEntry {
    decoded: image::DecodedImage,
    /// The qualified unchanged PNG stream, proved once at publication.
    png_stream: Option<image::PngPredictorStream>,
    xobject_ref: Ref,
    smask_ref: Option<Ref>,
    /// The layout's own shared encoded bytes. No walk loan escapes.
    encoded: Arc<[u8]>,
    content_type: String,
    route: image::ImageDecodeRoute,
}

/// Digest buckets over every published entry, or `None` once a reservation
/// declined. `None` searches all entries in order, so it never misses.
type ImageIndex = Option<HashMap<u64, Vec<usize>>>;

/// A bucket hint only. Exact identity is decided by full comparison.
fn image_digest(encoded: &[u8]) -> u64 {
    #[cfg(test)]
    if let Some(forced) = FX306_FORCE_DIGEST.with(std::cell::Cell::get) {
        return forced;
    }
    let mut hasher = std::hash::DefaultHasher::new();
    std::hash::Hasher::write(&mut hasher, encoded);
    std::hash::Hasher::finish(&hasher)
}

/// The first published entry with exactly this MIME, decoder route and
/// encoded bytes. Never by dimensions, `MediaId` or relationship.
fn find_image(
    entries: &[ImageEntry],
    index: &ImageIndex,
    digest: Option<u64>,
    encoded: &Arc<[u8]>,
    content_type: &str,
) -> Option<usize> {
    let route = image::image_decode_route(encoded, content_type);
    // The same immutable payload needs no byte comparison.
    let same = |entry: &ImageEntry| {
        entry.content_type == content_type
            && entry.route == route
            && (Arc::ptr_eq(&entry.encoded, encoded) || {
                #[cfg(test)]
                fx306_identity_work(FX306_FULL_COMPARISONS);
                *entry.encoded == **encoded
            })
    };
    match (index, digest) {
        (Some(index), Some(digest)) => {
            #[cfg(test)]
            fx306_identity_work(FX306_BUCKET_PROBES);
            index
                .get(&digest)?
                .iter()
                .copied()
                .find(|&candidate| same(&entries[candidate]))
        }
        _ => entries.iter().position(|entry| {
            #[cfg(test)]
            fx306_identity_work(FX306_LINEAR_CANDIDATES);
            same(entry)
        }),
    }
}

/// Add a published entry to its bucket. A declined reservation discards the
/// whole index, so no partial index can report a false miss.
fn enroll_image(index: &mut ImageIndex, digest: u64, entry: usize) {
    let Some(buckets) = index.as_mut() else {
        return;
    };
    #[cfg(test)]
    let declined = FX306_DECLINE_ENROLL.with(std::cell::Cell::get) == Some(entry);
    #[cfg(not(test))]
    let declined = false;
    let enrolled = !declined && buckets.try_reserve(1).is_ok() && {
        let bucket = buckets.entry(digest).or_default();
        bucket.try_reserve(1).is_ok() && {
            bucket.push(entry);
            true
        }
    };
    #[cfg(test)]
    fx306_identity_work(if enrolled {
        FX306_ENROLLMENTS
    } else {
        FX306_DECLINED_ENROLLMENTS
    });
    if !enrolled {
        *index = None;
    }
}

#[cfg(test)]
const FX306_LINEAR_CANDIDATES: usize = 0;
#[cfg(test)]
const FX306_BUCKET_PROBES: usize = 1;
#[cfg(test)]
const FX306_FULL_COMPARISONS: usize = 2;
#[cfg(test)]
const FX306_ENROLLMENTS: usize = 3;
#[cfg(test)]
const FX306_DECLINED_ENROLLMENTS: usize = 4;

#[cfg(test)]
thread_local! {
    /// Image identity work on this thread: linear candidates, bucket probes,
    /// full byte comparisons, enrollments and declined enrollments.
    static FX306_IDENTITY_WORK: std::cell::Cell<[usize; 5]> =
        const { std::cell::Cell::new([0; 5]) };
    /// Force every digest to one value, a deliberate collision.
    static FX306_FORCE_DIGEST: std::cell::Cell<Option<u64>> =
        const { std::cell::Cell::new(None) };
    /// Decline bucket enrollment of this entry index.
    static FX306_DECLINE_ENROLL: std::cell::Cell<Option<usize>> =
        const { std::cell::Cell::new(None) };
}

#[cfg(test)]
fn fx306_identity_work(slot: usize) {
    FX306_IDENTITY_WORK.with(|work| {
        let mut counts = work.get();
        counts[slot] += 1;
        work.set(counts);
    });
}

/// One page's complete content stream construction and its existing level 6
/// compression. Builds a separate `Content` and emit state from immutable
/// prepared resources. Never allocates a reference or writes the PDF.
fn page_content_job(
    page_idx: usize,
    page: &oxml_layout::PageFrame,
    resources: PageContentResources<'_>,
) -> Vec<u8> {
    #[cfg(test)]
    let job = crate::fx305_job("page", page_idx);
    let content_bytes = build_page_content(page_idx, page, resources);
    let compressed = miniz_oxide::deflate::compress_to_vec_zlib(&content_bytes, 6);
    #[cfg(test)]
    {
        job.workspace(content_bytes.capacity());
        job.done(compressed.capacity());
    }
    compressed
}

/// Build two pages' content, the later on the one worker.
///
/// `None` means the worker was not created and neither job started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has written the earlier page.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
fn page_content_pair(
    earlier: (usize, &oxml_layout::PageFrame),
    later: (usize, &oxml_layout::PageFrame),
    resources: PageContentResources<'_>,
) -> Option<(Vec<u8>, std::thread::Result<Vec<u8>>)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                page_content_job(later.0, later.1, resources)
            })
            .ok()?;
        let earlier = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            page_content_job(earlier.0, earlier.1, resources)
        }));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
fn page_content_pair(
    _: (usize, &oxml_layout::PageFrame),
    _: (usize, &oxml_layout::PageFrame),
    _: PageContentResources<'_>,
) -> Option<(Vec<u8>, std::thread::Result<Vec<u8>>)> {
    None
}

/// The existing level 6 zlib compression of one stream. `ordinal` names the
/// stream within its font or image for the test probe only.
fn deflate_job(data: &[u8], ordinal: usize) -> Vec<u8> {
    #[cfg(test)]
    let job = crate::fx305_job("deflate", ordinal);
    #[cfg(not(test))]
    let _ = ordinal;
    let compressed = miniz_oxide::deflate::compress_to_vec_zlib(data, 6);
    #[cfg(test)]
    job.done(compressed.capacity());
    compressed
}

/// Compress two streams of one font or one image, the later on the worker.
///
/// `None` means the worker was not created and neither job started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has written the earlier stream.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
fn deflate_pair(earlier: &[u8], later: &[u8]) -> Option<(Vec<u8>, std::thread::Result<Vec<u8>>)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                deflate_job(later, 1)
            })
            .ok()?;
        let earlier =
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| deflate_job(earlier, 0)));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
fn deflate_pair(_: &[u8], _: &[u8]) -> Option<(Vec<u8>, std::thread::Result<Vec<u8>>)> {
    None
}

/// Whether a page's content has no group or marked-content container.
///
/// Only such pages build content on the worker's fixed stack, so pairing never
/// adds recursion depth that the sequential route would run on the caller.
fn flat_page_content(page: &oxml_layout::PageFrame) -> bool {
    !page.elements.iter().any(|element| {
        matches!(
            element,
            PositionedElement::Group(_) | PositionedElement::MarkedContent { .. }
        )
    })
}

/// Whether a page's direct element slice can supply decode pairs.
///
/// The page must contain no group or marked-content container, so the slice
/// order equals the walker's leaf order, and every nonempty image must sniff as
/// PNG or JPEG. Any other page keeps the complete walker route.
fn direct_decode_page(elements: &[PositionedElement]) -> bool {
    elements.iter().all(|element| match element {
        PositionedElement::Image { data, .. } => {
            data.is_empty()
                || matches!(
                    oxml_media::ImageFormat::sniff(data),
                    Some(oxml_media::ImageFormat::Png | oxml_media::ImageFormat::Jpeg)
                )
        }
        PositionedElement::Text(_)
        | PositionedElement::MultilingualText(_)
        | PositionedElement::Line { .. }
        | PositionedElement::FilledRect { .. }
        | PositionedElement::LinkAnnotation { .. }
        | PositionedElement::Path(_) => true,
        _ => false,
    })
}

/// One image occurrence's complete existing decode. The page and leaf index
/// name the occurrence for the test probe only.
fn decode_job(
    page_idx: usize,
    (current_idx, data, content_type): (usize, &[u8], &str),
    fonts: &[oxml_layout::FontData],
) -> Option<image::DecodedImage> {
    #[cfg(test)]
    let job = crate::fx305_job("image-decode", (page_idx << 16) | current_idx);
    #[cfg(not(test))]
    let _ = (page_idx, current_idx);
    let decoded = image::decode_image_with_fonts(data, content_type, fonts);
    #[cfg(test)]
    job.done(decoded.as_ref().map_or(0, |decoded| {
        decoded.data.capacity() + decoded.alpha.as_ref().map_or(0, Vec::capacity)
    }));
    decoded
}

/// Decode two occurrences of one direct page, the later on the worker.
///
/// `None` means the worker was not created and neither decode started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has recorded the earlier occurrence.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
fn decode_pair(
    page_idx: usize,
    earlier: (usize, &[u8], &str),
    later: (usize, &[u8], &str),
    fonts: &[oxml_layout::FontData],
) -> Option<(
    Option<image::DecodedImage>,
    std::thread::Result<Option<image::DecodedImage>>,
)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                decode_job(page_idx, later, fonts)
            })
            .ok()?;
        let earlier = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            decode_job(page_idx, earlier, fonts)
        }));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
fn decode_pair(
    _: usize,
    _: (usize, &[u8], &str),
    _: (usize, &[u8], &str),
    _: &[oxml_layout::FontData],
) -> Option<(
    Option<image::DecodedImage>,
    std::thread::Result<Option<image::DecodedImage>>,
)> {
    None
}

/// Build the content stream for a single page.
#[derive(Clone, Copy)]
struct PageContentResources<'a> {
    prepared_fonts: &'a BTreeMap<FontId, PreparedFont>,
    font_names: &'a BTreeMap<FontId, String>,
    image_map: &'a HashMap<(usize, usize), usize>,
    shadow_map: &'a HashMap<(usize, usize), (String, oxml_layout::Rect)>,
    alpha_states: &'a AlphaStates,
    gradients: &'a GradientRegistry,
    structure: Option<&'a PreparedStructure<'a>>,
}

fn build_page_content(
    page_idx: usize,
    page: &oxml_layout::PageFrame,
    resources: PageContentResources<'_>,
) -> Vec<u8> {
    let mut content = Content::new();
    let page_height = page.height as f32;
    content.save_state();
    content.transform([1.0, 0.0, 0.0, -1.0, 0.0, page_height]);
    emit_background(&mut content, page_idx, page, resources);

    let mut state = EmitState {
        page_idx,
        page_height: page.height,
        prepared_fonts: resources.prepared_fonts,
        font_names: resources.font_names,
        image_map: resources.image_map,
        shadow_map: resources.shadow_map,
        alpha_states: resources.alpha_states,
        gradients: resources.gradients,
        leaf_index: 0,
        group_index: 0,
        structure: resources.structure,
        next_mcid: 0,
    };
    emit_elements(
        &mut content,
        &page.elements,
        &mut state,
        Transform::IDENTITY,
        None,
    );

    content.restore_state();
    content.finish().to_vec()
}

/// Paint the page background under every element, as the rasteriser does.
fn emit_background(
    content: &mut Content,
    page_idx: usize,
    page: &oxml_layout::PageFrame,
    resources: PageContentResources<'_>,
) {
    // Tile paint resolves to nothing, exactly as it does for a path fill.
    let Some(paint) = page.background.as_ref().and_then(|background| {
        resolve_paint(
            background,
            page_idx,
            0,
            GradientTarget::Background,
            resources.gradients,
        )
    }) else {
        return;
    };
    // A tagged page marks this decorative paint as an artifact.
    let tagged = resources.structure.is_some();
    if tagged {
        content.begin_marked_content(Name(b"Artifact"));
    }
    content.save_state();
    set_fill_paint(content, paint, resources.alpha_states);
    content.rect(0.0, 0.0, page.width as f32, page.height as f32);
    content.fill_nonzero();
    content.restore_state();
    if tagged {
        content.end_marked_content();
    }
}

struct EmitState<'a> {
    page_idx: usize,
    page_height: f64,
    prepared_fonts: &'a BTreeMap<FontId, PreparedFont>,
    font_names: &'a BTreeMap<FontId, String>,
    image_map: &'a HashMap<(usize, usize), usize>,
    shadow_map: &'a HashMap<(usize, usize), (String, oxml_layout::Rect)>,
    alpha_states: &'a AlphaStates,
    gradients: &'a GradientRegistry,
    leaf_index: usize,
    group_index: usize,
    structure: Option<&'a PreparedStructure<'a>>,
    next_mcid: i32,
}

fn emit_elements(
    content: &mut Content,
    elements: &[PositionedElement],
    state: &mut EmitState<'_>,
    accumulated_transform: Transform,
    inherited_actual_text: Option<&str>,
) {
    for element in elements {
        let actual_text = inherited_actual_text.or_else(|| {
            let run = match element {
                PositionedElement::MultilingualText(run) => Some(run),
                PositionedElement::MarkedContent { children, .. } if children.len() == 1 => {
                    match &children[0] {
                        PositionedElement::MultilingualText(run) => Some(run),
                        _ => None,
                    }
                }
                _ => None,
            }?;
            run.is_valid().then_some(run.logical_text.as_str())
        });
        if let PositionedElement::MarkedContent {
            structure,
            children,
        } = element
        {
            if state.structure.is_none() && structure.is_some() {
                emit_elements(content, children, state, accumulated_transform, actual_text);
                continue;
            }
            if !has_content_stream_output(children) {
                emit_elements(content, children, state, accumulated_transform, actual_text);
                continue;
            }
            match structure {
                Some(id) => {
                    let tag = state
                        .structure
                        .and_then(|prepared| prepared.role_name(*id))
                        .unwrap_or(b"Span");
                    content
                        .begin_marked_content_with_properties(Name(tag))
                        .properties()
                        .identify(state.next_mcid);
                    state.next_mcid += 1;
                }
                None => {
                    content.begin_marked_content(Name(b"Artifact"));
                }
            }
            emit_elements(content, children, state, accumulated_transform, actual_text);
            content.end_marked_content();
            continue;
        }
        let elem_idx = state.leaf_index;
        if !matches!(element, PositionedElement::Group(_))
            && !matches!(element, PositionedElement::Text(run) if run.text.is_empty() && run.glyph_ids.is_empty())
            && !matches!(element, PositionedElement::MultilingualText(run) if run.logical_text.is_empty() && run.glyph_ids.is_empty())
        {
            state.leaf_index += 1;
        }
        match element {
            PositionedElement::Text(run) if !(run.text.is_empty() && run.glyph_ids.is_empty()) => {
                if let Some(prepared) = state.prepared_fonts.get(&run.font_id)
                    && let Some(font_name) = state.font_names.get(&run.font_id)
                {
                    content.save_state();

                    // Set text color
                    content.set_fill_rgb(
                        run.color.r as f32,
                        run.color.g as f32,
                        run.color.b as f32,
                    );
                    apply_alpha(content, run.color.a, state.alpha_states);

                    apply_text_synthesis(
                        content,
                        &prepared.font_data,
                        run.font_size,
                        run.color,
                        run.origin.y,
                    );
                    content.begin_text();
                    content.set_font(Name(font_name.as_bytes()), run.font_size as f32);
                    let sx = run
                        .horizontal_scale
                        .filter(|s| s.is_finite() && *s > 0.0)
                        .unwrap_or(1.0);
                    if (sx - 1.0).abs() > 1e-6 {
                        content.set_horizontal_scaling((sx * 100.0) as f32);
                    }

                    // Cancel the page flip so glyphs remain upright.
                    content.set_text_matrix([
                        1.0,
                        0.0,
                        0.0,
                        -1.0,
                        run.origin.x as f32,
                        run.origin.y as f32,
                    ]);

                    // Remap glyph IDs and emit with TJ operator
                    emit_glyphs(
                        content,
                        &run.glyph_ids,
                        &run.advances,
                        run.font_size,
                        sx,
                        &prepared.remapper,
                        &prepared.width_by_new_gid,
                    );

                    content.end_text();
                    content.restore_state();
                }
            }
            PositionedElement::Text(_) => {}
            PositionedElement::MultilingualText(run) => {
                if let Some(prepared) = state.prepared_fonts.get(&run.font_id)
                    && let Some(font_name) = state.font_names.get(&run.font_id)
                {
                    content.save_state();
                    let page_flip = Transform {
                        a: 1.0,
                        b: 0.0,
                        c: 0.0,
                        d: -1.0,
                        e: 0.0,
                        f: state.page_height,
                    };
                    let current_pdf_transform = page_flip.then(accumulated_transform);
                    let text_matrix = Transform {
                        a: 1.0,
                        b: 0.0,
                        c: 0.0,
                        d: -1.0,
                        e: run.origin.x,
                        f: run.origin.y,
                    };
                    // Give ActualText page-oriented geometry, then restore the
                    // current transform before painting the unchanged run.
                    let corrected_actual_text =
                        if let Some(current_inverse) = inverse_transform(current_pdf_transform) {
                            content.transform(transform_array(current_inverse));
                            true
                        } else {
                            false
                        };
                    content
                        .begin_marked_content_with_properties(Name(b"Span"))
                        .properties()
                        .actual_text(TextStr(actual_text.unwrap_or(&run.logical_text)));
                    if corrected_actual_text {
                        content.transform(transform_array(current_pdf_transform));
                    }
                    content.set_fill_rgb(
                        run.color.r as f32,
                        run.color.g as f32,
                        run.color.b as f32,
                    );
                    apply_alpha(content, run.color.a, state.alpha_states);
                    apply_text_synthesis(
                        content,
                        &prepared.font_data,
                        run.font_size,
                        run.color,
                        run.origin.y,
                    );
                    content.begin_text();
                    content.set_font(Name(font_name.as_bytes()), run.font_size as f32);
                    let sx = run
                        .horizontal_scale
                        .filter(|s| s.is_finite() && *s > 0.0)
                        .unwrap_or(1.0);
                    if (sx - 1.0).abs() > 1e-6 {
                        content.set_horizontal_scaling((sx * 100.0) as f32);
                    }
                    emit_multilingual_glyphs(
                        content,
                        run,
                        transform_array(text_matrix),
                        sx,
                        &prepared.remapper,
                        &prepared.width_by_new_gid,
                    );
                    content.end_text();
                    content.end_marked_content();
                    content.restore_state();
                }
            }
            PositionedElement::Line {
                start,
                end,
                width,
                color,
                dash_pattern,
            } => {
                content.save_state();
                content.set_stroke_rgb(color.r as f32, color.g as f32, color.b as f32);
                apply_alpha(content, color.a, state.alpha_states);
                content.set_line_width(*width as f32);
                if let Some((on, off)) = dash_pattern {
                    content.set_dash_pattern([*on as f32, *off as f32], 0.0);
                }
                content.move_to(start.x as f32, start.y as f32);
                content.line_to(end.x as f32, end.y as f32);
                content.stroke();
                content.restore_state();
            }
            PositionedElement::FilledRect { rect, color } => {
                content.save_state();
                content.set_fill_rgb(color.r as f32, color.g as f32, color.b as f32);
                apply_alpha(content, color.a, state.alpha_states);
                content.rect(
                    rect.x as f32,
                    rect.y as f32,
                    rect.width as f32,
                    rect.height as f32,
                );
                content.fill_nonzero();
                content.restore_state();
            }
            PositionedElement::Image { rect, data, .. } => {
                if !data.is_empty() && state.image_map.contains_key(&(state.page_idx, elem_idx)) {
                    let img_name = format!("Im{}_{}", state.page_idx, elem_idx);

                    content.save_state();
                    // Cancel the page flip while preserving the image rectangle.
                    content.transform([
                        rect.width as f32,
                        0.0,
                        0.0,
                        -rect.height as f32,
                        rect.x as f32,
                        (rect.y + rect.height) as f32,
                    ]);
                    content.x_object(Name(img_name.as_bytes()));
                    content.restore_state();
                }
            }
            PositionedElement::LinkAnnotation { .. } => {
                // Link annotations are written separately, not in the content stream
            }
            PositionedElement::Path(path) => {
                emit_path(
                    content,
                    path,
                    state.page_idx,
                    elem_idx,
                    state.alpha_states,
                    state.gradients,
                );
            }
            PositionedElement::Group(group) => {
                let current_group = state.group_index;
                state.group_index += 1;
                content.save_state();
                content.transform([
                    group.transform.a as f32,
                    group.transform.b as f32,
                    group.transform.c as f32,
                    group.transform.d as f32,
                    group.transform.e as f32,
                    group.transform.f as f32,
                ]);
                apply_alpha(content, group.opacity, state.alpha_states);
                let clip_before_shadow = group
                    .effects
                    .iter()
                    .any(|e| matches!(e, oxml_layout::Effect::GaussianRectShadow { .. }));
                if clip_before_shadow && let Some(clip) = &group.clip {
                    emit_path_geometry(content, clip);
                    match clip.fill_rule {
                        FillRule::NonZero => content.clip_nonzero(),
                        FillRule::EvenOdd => content.clip_even_odd(),
                    };
                    content.end_path();
                }
                if let Some((shadow_name, srect)) =
                    state.shadow_map.get(&(state.page_idx, current_group))
                {
                    content.save_state();
                    content.transform([
                        srect.width as f32,
                        0.0,
                        0.0,
                        -srect.height as f32,
                        srect.x as f32,
                        (srect.y + srect.height) as f32,
                    ]);
                    content.x_object(Name(shadow_name.as_bytes()));
                    content.restore_state();
                }
                if !clip_before_shadow && let Some(clip) = &group.clip {
                    emit_path_geometry(content, clip);
                    match clip.fill_rule {
                        FillRule::NonZero => content.clip_nonzero(),
                        FillRule::EvenOdd => content.clip_even_odd(),
                    };
                    content.end_path();
                }
                emit_elements(
                    content,
                    &group.children,
                    state,
                    group.transform.then(accumulated_transform),
                    actual_text,
                );
                content.restore_state();
            }
            _ => {
                // Later oxml-layout elements remain unsupported until assigned.
            }
        }
    }
}

fn apply_alpha(content: &mut Content, alpha: f64, states: &AlphaStates) {
    if let Some(entry) = states.entry(alpha) {
        content.set_parameters(Name(entry.name.as_bytes()));
    }
}

enum ResolvedPaint<'a> {
    Solid(Color),
    Gradient(&'a GradientEntry),
}

fn emit_path(
    content: &mut Content,
    element: &PathElement,
    page_idx: usize,
    leaf_idx: usize,
    alpha_states: &AlphaStates,
    gradients: &GradientRegistry,
) {
    let fill = element.fill.as_ref().and_then(|paint| {
        resolve_paint(paint, page_idx, leaf_idx, GradientTarget::Fill, gradients)
    });
    let stroke = element.stroke.as_ref().and_then(|stroke| {
        resolve_paint(
            &stroke.paint,
            page_idx,
            leaf_idx,
            GradientTarget::Stroke,
            gradients,
        )
        .map(|paint| (stroke, paint))
    });

    if fill.is_none() && stroke.is_none() {
        return;
    }

    content.save_state();

    match (fill, stroke) {
        (Some(ResolvedPaint::Solid(fill)), Some((stroke, ResolvedPaint::Solid(stroke_color))))
            if alpha_key(fill.a) == alpha_key(stroke_color.a) =>
        {
            set_fill_color(content, fill, alpha_states);
            emit_stroke_style(content, stroke, stroke_color);
            emit_path_geometry(content, &element.path);
            match element.path.fill_rule {
                FillRule::NonZero => content.fill_nonzero_and_stroke(),
                FillRule::EvenOdd => content.fill_even_odd_and_stroke(),
            };
        }
        (Some(fill), Some((stroke, stroke_paint))) => {
            content.save_state();
            set_fill_paint(content, fill, alpha_states);
            emit_path_geometry(content, &element.path);
            match element.path.fill_rule {
                FillRule::NonZero => content.fill_nonzero(),
                FillRule::EvenOdd => content.fill_even_odd(),
            };
            content.restore_state();
            content.save_state();
            emit_stroke_paint(content, stroke, stroke_paint, alpha_states);
            emit_path_geometry(content, &element.path);
            content.stroke();
            content.restore_state();
        }
        (Some(fill), None) => {
            set_fill_paint(content, fill, alpha_states);
            emit_path_geometry(content, &element.path);
            match element.path.fill_rule {
                FillRule::NonZero => content.fill_nonzero(),
                FillRule::EvenOdd => content.fill_even_odd(),
            };
        }
        (None, Some((stroke, stroke_paint))) => {
            emit_stroke_paint(content, stroke, stroke_paint, alpha_states);
            emit_path_geometry(content, &element.path);
            content.stroke();
        }
        (None, None) => {}
    }

    content.restore_state();
}

fn resolve_paint<'a>(
    paint: &Paint,
    page_idx: usize,
    leaf_idx: usize,
    target: GradientTarget,
    gradients: &'a GradientRegistry,
) -> Option<ResolvedPaint<'a>> {
    match paint {
        Paint::Solid(color) => Some(ResolvedPaint::Solid(*color)),
        Paint::Linear { .. } | Paint::Radial { .. } | Paint::Grid { .. } => gradients
            .entry(page_idx, leaf_idx, target)
            .map(ResolvedPaint::Gradient),
        Paint::Tile { .. } => None,
    }
}

fn set_fill_paint(content: &mut Content, paint: ResolvedPaint<'_>, alpha_states: &AlphaStates) {
    match paint {
        ResolvedPaint::Solid(color) => set_fill_color(content, color, alpha_states),
        ResolvedPaint::Gradient(entry) => {
            content.set_fill_color_space(ColorSpaceOperand::Pattern);
            content.set_fill_pattern([], Name(entry.name.as_bytes()));
        }
    }
}

fn emit_stroke_paint(
    content: &mut Content,
    stroke: &Stroke,
    paint: ResolvedPaint<'_>,
    alpha_states: &AlphaStates,
) {
    match paint {
        ResolvedPaint::Solid(color) => {
            emit_stroke_style(content, stroke, color);
            apply_alpha(content, color.a, alpha_states);
        }
        ResolvedPaint::Gradient(entry) => {
            emit_stroke_geometry_style(content, stroke);
            content.set_stroke_color_space(ColorSpaceOperand::Pattern);
            content.set_stroke_pattern([], Name(entry.name.as_bytes()));
        }
    }
}

fn set_fill_color(content: &mut Content, color: oxml_layout::Color, alpha_states: &AlphaStates) {
    content.set_fill_rgb(color.r as f32, color.g as f32, color.b as f32);
    apply_alpha(content, color.a, alpha_states);
}

fn emit_stroke_style(content: &mut Content, stroke: &Stroke, color: oxml_layout::Color) {
    emit_stroke_geometry_style(content, stroke);
    content.set_stroke_rgb(color.r as f32, color.g as f32, color.b as f32);
}

fn emit_stroke_geometry_style(content: &mut Content, stroke: &Stroke) {
    let width = if stroke.width.is_finite() {
        stroke.width.max(0.0) as f32
    } else {
        0.0
    };

    content.set_line_width(width);
    content.set_line_cap(match stroke.cap {
        LineCap::Butt => LineCapStyle::ButtCap,
        LineCap::Round => LineCapStyle::RoundCap,
        LineCap::Square => LineCapStyle::ProjectingSquareCap,
    });
    content.set_line_join(match stroke.join {
        LineJoin::Miter => LineJoinStyle::MiterJoin,
        LineJoin::Round => LineJoinStyle::RoundJoin,
        LineJoin::Bevel => LineJoinStyle::BevelJoin,
    });
    content.set_miter_limit(10.0);
    if let Some(dash) = &stroke.dash {
        content.set_dash_pattern(dash.iter().map(|value| *value as f32), 0.0);
    }
}

fn emit_path_geometry(content: &mut Content, path: &Path) {
    for command in &path.commands {
        match command {
            PathCommand::MoveTo(point) => {
                content.move_to(point.x as f32, point.y as f32);
            }
            PathCommand::LineTo(point) => {
                content.line_to(point.x as f32, point.y as f32);
            }
            PathCommand::CurveTo { c1, c2, to } => {
                content.cubic_to(
                    c1.x as f32,
                    c1.y as f32,
                    c2.x as f32,
                    c2.y as f32,
                    to.x as f32,
                    to.y as f32,
                );
            }
            PathCommand::Close => {
                content.close_path();
            }
        }
    }
}

/// Emit glyph IDs using the TJ operator with per-glyph positioning.
///
/// The TJ operator alternates between glyph strings and numeric adjustments.
/// After showing a glyph, PDF auto-advances by the glyph's declared width
/// (from the CID font's W table, in thousandths of text space).
/// The adjustment value is *subtracted* from the current position.
///
/// To achieve the shaped advance: adjustment = declared_width - (advance_pt / font_size * 1000)
fn emit_glyphs(
    content: &mut Content,
    glyph_ids: &[u16],
    advances: &[f64],
    font_size: f64,
    horizontal_scale: f64,
    remapper: &subsetter::GlyphRemapper,
    width_by_new_gid: &[f64],
) {
    if glyph_ids.is_empty() {
        return;
    }

    let mut positioned = content.show_positioned();
    let mut items = positioned.items();

    for (i, &gid) in glyph_ids.iter().enumerate() {
        let new_gid = remapper.get(gid).unwrap_or(0);

        // Encode glyph ID as 2-byte big-endian
        let bytes = new_gid.to_be_bytes();
        items.show(Str(&bytes));

        // Calculate adjustment for next glyph
        if i + 1 < glyph_ids.len() {
            let advance_pt = advances[i] / horizontal_scale;
            // declared_width is the width PDF will auto-advance by (in 1000ths of em)
            // default_width is 0.0, so glyphs not in W table get no auto-advance
            let declared_width = width_by_new_gid
                .get(usize::from(new_gid))
                .copied()
                .unwrap_or(0.0);
            // We want net advance = advance_pt (in unscaled text space, which Tz scales by horizontal_scale)
            // net = (declared_width - adjustment) / 1000 * font_size = advance_pt
            // => adjustment = declared_width - advance_pt / font_size * 1000
            let adjustment = (declared_width - advance_pt / font_size * 1000.0) as f32;
            items.adjust(adjustment);
        }
    }

    items.finish();
    positioned.finish();
}

fn emit_horizontally_positioned_multilingual_glyphs(
    content: &mut Content,
    run: &oxml_layout::output::MultilingualGlyphRun,
    horizontal_scale: f64,
    remapper: &subsetter::GlyphRemapper,
    width_by_new_gid: &[f64],
) {
    let mut positioned = content.show_positioned();
    let mut items = positioned.items();
    let mut advance = 0.0;
    let mut current = 0.0;
    for (index, &glyph_id) in run.glyph_ids.iter().enumerate() {
        let target = (advance + run.x_offsets[index]) / horizontal_scale;
        let adjustment = (current - target) / run.font_size * 1000.0;
        if adjustment != 0.0 {
            items.adjust(adjustment as f32);
        }
        let new_gid = remapper.get(glyph_id).unwrap_or(0);
        let bytes = new_gid.to_be_bytes();
        items.show(Str(&bytes));
        let declared_width = width_by_new_gid
            .get(usize::from(new_gid))
            .copied()
            .unwrap_or(0.0);
        current = target + declared_width / 1000.0 * run.font_size;
        advance += run.x_advances[index];
    }
    items.finish();
    positioned.finish();
}

fn transform_array(transform: Transform) -> [f32; 6] {
    [
        transform.a as f32,
        transform.b as f32,
        transform.c as f32,
        transform.d as f32,
        transform.e as f32,
        transform.f as f32,
    ]
}

fn inverse_transform(transform: Transform) -> Option<Transform> {
    let determinant = transform.a * transform.d - transform.b * transform.c;
    if !determinant.is_finite() || determinant == 0.0 {
        return None;
    }
    let inverse = Transform {
        a: transform.d / determinant,
        b: -transform.b / determinant,
        c: -transform.c / determinant,
        d: transform.a / determinant,
        e: (transform.c * transform.f - transform.d * transform.e) / determinant,
        f: (transform.b * transform.e - transform.a * transform.f) / determinant,
    };
    [
        inverse.a, inverse.b, inverse.c, inverse.d, inverse.e, inverse.f,
    ]
    .into_iter()
    .all(f64::is_finite)
    .then_some(inverse)
}

/// Emit a rich run at its shaped per-glyph positions.
fn apply_text_synthesis(
    content: &mut Content,
    font: &oxml_layout::FontData,
    size: f64,
    color: Color,
    baseline_y: f64,
) {
    if font.synthetic_italic {
        // Transform the complete painted run, including the centered stroke.
        // The text matrix stays upright and preserves all advance/offset math.
        let shear = 0.212_556_56;
        content.transform([
            1.0,
            0.0,
            -shear,
            1.0,
            (baseline_y * f64::from(shear)) as f32,
            0.0,
        ]);
    }
    if font.synthetic_bold {
        content.set_stroke_rgb(color.r as f32, color.g as f32, color.b as f32);
        content.set_line_width((size / 24.0) as f32);
        content.set_line_cap(LineCapStyle::RoundCap);
        content.set_line_join(LineJoinStyle::RoundJoin);
        content.set_text_rendering_mode(TextRenderingMode::FillStroke);
    }
}

fn emit_multilingual_glyphs(
    content: &mut Content,
    run: &oxml_layout::output::MultilingualGlyphRun,
    text_matrix: [f32; 6],
    horizontal_scale: f64,
    remapper: &subsetter::GlyphRemapper,
    width_by_new_gid: &[f64],
) {
    if !run.is_valid() {
        return;
    }
    content.set_text_matrix(text_matrix);
    if run.y_advances.iter().all(|value| *value == 0.0)
        && run.y_offsets.iter().all(|value| *value == 0.0)
    {
        emit_horizontally_positioned_multilingual_glyphs(
            content,
            run,
            horizontal_scale,
            remapper,
            width_by_new_gid,
        );
        return;
    }
    let mut advance_x = 0.0;
    let mut advance_y = 0.0;
    let mut positioned_x = 0.0;
    let mut positioned_y = 0.0;
    for (index, &glyph_id) in run.glyph_ids.iter().enumerate() {
        let target_x = advance_x + run.x_offsets[index];
        let target_y = advance_y + run.y_offsets[index];
        let delta_x = target_x - positioned_x;
        let delta_y = target_y - positioned_y;
        if delta_x != 0.0 || delta_y != 0.0 {
            content.next_line(delta_x as f32, delta_y as f32);
        }
        emit_glyphs(
            content,
            std::slice::from_ref(&glyph_id),
            std::slice::from_ref(&run.x_advances[index]),
            run.font_size,
            horizontal_scale,
            remapper,
            width_by_new_gid,
        );
        positioned_x = target_x;
        positioned_y = target_y;
        advance_x += run.x_advances[index];
        advance_y += run.y_advances[index];
    }
}

/// Write the outline tree (bookmarks) with hierarchical structure.
///
/// H2 entries become children of the preceding H1, H3 of the preceding H2, etc.
fn write_outlines(
    pdf: &mut Pdf,
    root_id: Ref,
    outlines: &[oxml_layout::OutlineEntry],
    item_ids: &[Ref],
    page_ids: &[Ref],
    layout: &LayoutResult,
) {
    if outlines.is_empty() {
        return;
    }

    // Build parent/children/prev/next relationships based on heading levels.
    // parent_idx[i] = index of this item's parent, or None if top-level
    // children[i] = indices of children of item i
    let n = outlines.len();
    let mut parent_idx: Vec<Option<usize>> = vec![None; n];
    let mut children: Vec<Vec<usize>> = vec![Vec::new(); n];

    // Stack tracks (index, level) of open ancestors
    let mut stack: Vec<(usize, u32)> = Vec::new();

    for (i, entry) in outlines.iter().enumerate() {
        // Pop entries that are at the same or deeper level
        while let Some(&(_, lvl)) = stack.last() {
            if lvl >= entry.level {
                stack.pop();
            } else {
                break;
            }
        }

        if let Some(&(parent, _)) = stack.last() {
            parent_idx[i] = Some(parent);
            children[parent].push(i);
        }
        // else: top-level child of root

        stack.push((i, entry.level));
    }

    // Identify top-level items (children of root)
    let top_level: Vec<usize> = (0..n).filter(|i| parent_idx[*i].is_none()).collect();

    // Write outline root
    if let (Some(&first), Some(&last)) = (top_level.first(), top_level.last()) {
        let mut root = pdf.outline(root_id);
        root.first(item_ids[first]);
        root.last(item_ids[last]);
        root.count(n as i32); // total count including descendants
        root.finish();
    }

    // Write each outline item
    for (i, entry) in outlines.iter().enumerate() {
        let mut item = pdf.outline_item(item_ids[i]);
        item.title(TextStr(&entry.title));

        // Parent
        let actual_parent = match parent_idx[i] {
            Some(pi) => item_ids[pi],
            None => root_id,
        };
        item.parent(actual_parent);

        // Siblings (prev/next among items sharing the same parent)
        let siblings: &[usize] = if let Some(pi) = parent_idx[i] {
            &children[pi]
        } else {
            &top_level
        };
        if let Some(pos) = siblings.iter().position(|&x| x == i) {
            if pos > 0 {
                item.prev(item_ids[siblings[pos - 1]]);
            }
            if pos + 1 < siblings.len() {
                item.next(item_ids[siblings[pos + 1]]);
            }
        }

        // First/last child
        if !children[i].is_empty() {
            item.first(item_ids[children[i][0]]);
            item.last(item_ids[*children[i].last().unwrap()]);
            item.count(children[i].len() as i32);
        }

        // Page destination
        let page_idx = entry.page_index.min(page_ids.len().saturating_sub(1));
        if page_idx < page_ids.len() {
            let page_height = layout
                .pages
                .get(page_idx)
                .map(|p| p.height)
                .unwrap_or(792.0);
            let pdf_y = page_height - entry.y_position;
            item.dest()
                .page(page_ids[page_idx])
                .xyz(0.0, pdf_y as f32, None);
        }

        item.finish();
    }
}

/// Set color space on an image XObject.
fn set_color_space(img: &mut pdf_writer::writers::ImageXObject<'_>, cs: &str) {
    match cs {
        "DeviceGray" => {
            img.color_space().device_gray();
        }
        "DeviceCMYK" => {
            img.color_space().device_cmyk();
        }
        _ => {
            img.color_space().device_rgb();
        }
    }
}

/// Create a sanitized PostScript font name.
fn sanitize_font_name(family: &str, bold: bool, italic: bool) -> String {
    let mut name = family
        .chars()
        .filter(|c| c.is_ascii_alphanumeric() || *c == '-')
        .collect::<String>();

    if name.is_empty() {
        name = "Font".to_string();
    }

    if bold && italic {
        name.push_str("-BoldItalic");
    } else if bold {
        name.push_str("-Bold");
    } else if italic {
        name.push_str("-Italic");
    }

    name
}

#[cfg(test)]
mod tests {

    fn fx243_widget(page_index: usize) -> crate::PdfFormWidget {
        crate::PdfFormWidget {
            page_index,
            rect: Rect {
                x: 72.0,
                y: 100.0,
                width: 80.0,
                height: 20.0,
            },
            font_id: None,
            value_leaf_indices: Vec::new(),
            reading_order_anchor: None,
        }
    }

    fn fx243_text(name: &str, widget: crate::PdfFormWidget) -> PdfFormField {
        PdfFormField {
            name: name.to_owned(),
            tooltip: None,
            value: PdfFormValue::Text {
                value: String::new(),
                multiline: false,
                date_format: None,
            },
            occurrences: vec![vec![widget]],
        }
    }

    fn fx243_object(pdf: &[u8], reference: usize) -> &[u8] {
        let start = format!("\n{reference} 0 obj\n");
        let offset = pdf
            .windows(start.len())
            .position(|window| window == start.as_bytes())
            .unwrap();
        let object = &pdf[offset + start.len()..];
        let end = object
            .windows(7)
            .position(|window| window == b"\nendobj")
            .unwrap();
        &object[..end]
    }

    fn fx243_dictionary(pdf: &[u8], reference: usize) -> &str {
        let object = fx243_object(pdf, reference);
        let end = object
            .windows(8)
            .position(|window| window == b"\nstream\n")
            .unwrap_or(object.len());
        std::str::from_utf8(&object[..end]).unwrap()
    }

    fn fx243_reference(dictionary: &str, name: &str) -> usize {
        let mut entries = dictionary.split_whitespace();
        while let Some(entry) = entries.next() {
            if entry == name {
                let id = entries.next().unwrap().parse().unwrap();
                assert_eq!(entries.next(), Some("0"));
                assert_eq!(entries.next(), Some("R"));
                return id;
            }
        }
        panic!("missing {name} in {dictionary}");
    }

    fn fx243_array_refs(dictionary: &str, name: &str) -> Vec<usize> {
        let (_, array) = dictionary.split_once(name).unwrap();
        let array = array
            .trim_start()
            .strip_prefix('[')
            .unwrap()
            .split(']')
            .next()
            .unwrap();
        let values: Vec<_> = array.split_whitespace().collect();
        assert_eq!(values.len() % 3, 0);
        values
            .chunks_exact(3)
            .map(|item| {
                assert_eq!(&item[1..], &["0", "R"]);
                item[0].parse().unwrap()
            })
            .collect()
    }

    fn fx243_stream(pdf: &[u8], reference: usize) -> Vec<u8> {
        let object = fx243_object(pdf, reference);
        let header = fx243_dictionary(pdf, reference);
        let length: usize = header
            .split_once("/Length ")
            .unwrap()
            .1
            .split_whitespace()
            .next()
            .unwrap()
            .parse()
            .unwrap();
        let bytes = &object[header.len() + 8..][..length];
        if header.contains("/FlateDecode") {
            miniz_oxide::inflate::decompress_to_vec_zlib(bytes).unwrap()
        } else {
            bytes.to_vec()
        }
    }

    #[test]
    fn fx243_form_widgets_bind_fields_and_pages() {
        let layout = LayoutResult::new(
            vec![
                Arc::new(page_with(vec![PositionedElement::LinkAnnotation {
                    rect: fx243_widget(0).rect,
                    url: "https://example.test/".to_owned(),
                }])),
                Arc::new(PageFrame::new(2, 700.0, 900.0, vec![])),
            ],
            vec![],
            None,
            vec![],
        );
        let mut text = fx243_text("date.with%characters", fx243_widget(0));
        text.value = PdfFormValue::Text {
            value: "ABC".into(),
            multiline: true,
            date_format: None,
        };
        text.occurrences.push(vec![fx243_widget(1)]);
        let mut button = fx243_text("enabled", fx243_widget(0));
        button.value = PdfFormValue::CheckBox { checked: true };
        let mut choice = fx243_text("country", fx243_widget(1));
        choice.value = PdfFormValue::Choice {
            editable: true,
            options: vec![("export-A".into(), "Label A".into())],
            selected: Some("export-A".into()),
        };
        let fields = [text, button, choice];
        let pdf = crate::render_to_pdf_with_form_fields(&layout, &fields, None).unwrap();
        let catalog = fx243_dictionary(&pdf, 1);
        let root = fx243_reference(catalog, "/Pages");
        let pages = fx243_array_refs(fx243_dictionary(&pdf, root), "/Kids");
        let form_fields = fx243_array_refs(catalog, "/Fields");
        let anns0 = fx243_array_refs(fx243_dictionary(&pdf, pages[0]), "/Annots");
        let anns1 = fx243_array_refs(fx243_dictionary(&pdf, pages[1]), "/Annots");
        assert_eq!(
            (pages.len(), form_fields.len(), anns0.len(), anns1.len()),
            (2, 3, 3, 2)
        );
        assert!(fx243_dictionary(&pdf, anns0[0]).contains("/Subtype /Link"));
        let expected = [
            (
                "/FT /Tx",
                "/Ff 4096",
                vec![
                    (anns0[1], 0, "[72 672 152 692]"),
                    (anns1[0], 1, "[72 780 152 800]"),
                ],
            ),
            (
                "/FT /Btn",
                "/V /Yes",
                vec![(anns0[2], 0, "[72 672 152 692]")],
            ),
            (
                "/FT /Ch",
                "/Ff 393216",
                vec![(anns1[1], 1, "[72 780 152 800]")],
            ),
        ];
        for (reference, (kind, marker, expected_widgets)) in form_fields.into_iter().zip(expected) {
            let field = fx243_dictionary(&pdf, reference);
            assert!(field.contains(kind) && field.contains(marker), "{field}");
            let widgets = fx243_array_refs(field, "/Kids");
            assert_eq!(widgets.len(), expected_widgets.len());
            for (id, (expected_id, page, rect)) in widgets.into_iter().zip(expected_widgets) {
                assert_eq!(id, expected_id);
                let widget = fx243_dictionary(&pdf, id);
                assert_eq!(fx243_reference(widget, "/Parent"), reference);
                assert_eq!(fx243_reference(widget, "/P"), pages[page]);
                assert!(
                    widget.contains("/Subtype /Widget") && widget.contains(rect),
                    "{widget}"
                );
            }
        }
        let mut split = fields.clone();
        split[0].occurrences = vec![vec![fx243_widget(0), fx243_widget(1)]];
        let error = crate::render_to_pdf_with_form_fields(&layout, &split, None).unwrap_err();
        assert!(error.to_string().contains("date.with%characters"));
        assert!(error.to_string().contains("[1, 2]"));
        let mut bad_geometry = fields.clone();
        bad_geometry[0].occurrences[0][0].rect.width = f64::NAN;
        assert!(crate::render_to_pdf_with_form_fields(&layout, &bad_geometry, None).is_err());
        let mut overflow = fields.clone();
        overflow[1].occurrences[0][0].rect.x = -3e38;
        overflow[1].occurrences[0][0].rect.width = 6e38;
        let Err(error) = crate::render_to_pdf_with_form_fields(&layout, &overflow, None) else {
            panic!("overflow must refuse before output");
        };
        assert!(error.to_string().contains("enabled") && error.to_string().contains("rectangle"));
        overflow[1].occurrences[0][0].rect = fx243_widget(0).rect;
        overflow[1].occurrences[0][0].rect.y = -3e38;
        overflow[1].occurrences[0][0].rect.height = 6e38;
        let Err(error) = crate::render_to_pdf_with_form_fields(&layout, &overflow, None) else {
            panic!("overflow must refuse before output");
        };
        assert!(error.to_string().contains("enabled") && error.to_string().contains("rectangle"));
        let mut bad_index = fields;
        bad_index[0].occurrences[0][0].value_leaf_indices = vec![0];
        assert!(crate::render_to_pdf_with_form_fields(&layout, &bad_index, None).is_err());
    }

    #[test]
    fn fx244_form_initial_line_fits_its_widget() {
        let layout = LayoutResult::new(vec![Arc::new(page_with(vec![]))], vec![], None, vec![]);
        let text = |value: &str, multiline| PdfFormValue::Text {
            value: value.into(),
            multiline,
            date_format: None,
        };
        let mut fields = Vec::new();
        for (name, value, height, lines, glyphs) in [
            ("rich", text("Rich value", true), 14.49, 1, 10),
            ("single", text("Rich value", false), 14.49, 1, 10),
            (
                "choice",
                PdfFormValue::Choice {
                    editable: false,
                    options: vec![("picked".into(), "Rich value".into())],
                    selected: Some("picked".into()),
                },
                14.49,
                1,
                10,
            ),
            ("soft", text("Rich value", true), 36.0, 2, 10),
            ("explicit", text("Top\nBottom", true), 36.0, 2, 9),
        ] {
            let mut widget = fx243_widget(0);
            widget.rect.width = 45.43;
            widget.rect.height = height;
            let mut field = fx243_text(name, widget);
            field.value = value;
            fields.push((field, lines, glyphs));
        }
        let inputs: Vec<_> = fields.iter().map(|(field, _, _)| field.clone()).collect();
        let pdf = crate::render_to_pdf_with_form_fields(&layout, &inputs, None).unwrap();
        let refs = fx243_array_refs(fx243_dictionary(&pdf, 1), "/Fields");
        for ((field, expected_lines, expected_glyphs), reference) in fields.iter().zip(refs) {
            let field_object = fx243_dictionary(&pdf, reference);
            if matches!(
                field.value,
                PdfFormValue::Text {
                    multiline: true,
                    ..
                }
            ) {
                assert!(field_object.contains("/Ff 4096"), "{field_object}");
            }
            let widget = fx243_array_refs(field_object, "/Kids")[0];
            let normal = fx243_reference(fx243_dictionary(&pdf, widget), "/N");
            let appearance = fx243_dictionary(&pdf, normal);
            let bbox: Vec<f32> = appearance
                .split_once("/BBox [")
                .unwrap()
                .1
                .split(']')
                .next()
                .unwrap()
                .split_whitespace()
                .map(|value| value.parse().unwrap())
                .collect();
            let stream = fx243_stream(&pdf, normal);
            let stream = String::from_utf8_lossy(&stream);
            let matrices: Vec<[f32; 6]> = stream
                .lines()
                .filter_map(|line| {
                    let operands = line.strip_suffix(" Tm")?;
                    let values: Vec<f32> = operands
                        .split_ascii_whitespace()
                        .map(|value| value.parse().unwrap())
                        .collect();
                    Some(values.try_into().unwrap())
                })
                .collect();
            assert_eq!(matrices.len(), *expected_glyphs, "{}", field.name);
            assert!(
                matrices.iter().all(|[_, _, _, _, x, y]| *x >= bbox[0]
                    && *x < bbox[2]
                    && *y > bbox[1]
                    && *y < bbox[3]),
                "{}: glyph positions {matrices:?} outside {bbox:?}",
                field.name,
            );
            let baselines: std::collections::BTreeSet<_> =
                matrices.iter().map(|matrix| matrix[5].to_bits()).collect();
            assert_eq!(baselines.len(), *expected_lines, "{}", field.name);
            if *expected_lines == 1 {
                assert!(
                    matrices
                        .iter()
                        .all(|matrix| matrix[0] > 0.0 && matrix[0] < 1.0)
                );
            }
        }
    }

    #[test]
    fn fx243_form_appearances_match_values() {
        let mut manager = oxml_layout::font::FontManager::new_deterministic().unwrap();
        let id = manager
            .resolve_font(Some("Liberation Sans"), false, false)
            .unwrap();
        let font = manager.font_data(id).unwrap();
        let face = ttf_parser::Face::parse(&font.data, 0).unwrap();
        let text_run = |ch, x| {
            PositionedElement::Text(GlyphRun {
                origin: Point { x, y: 110.0 },
                font_id: id,
                font_size: 12.0,
                glyph_ids: vec![face.glyph_index(ch).unwrap().0],
                advances: vec![8.0],
                text: ch.to_string(),
                source: None,
                color: Color::BLACK,
                bold: false,
                italic: false,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
                horizontal_scale: None,
            })
        };
        let layout = LayoutResult::new(
            vec![Arc::new(page_with(vec![
                text_run('A', 72.0),
                text_run('B', 300.0),
            ]))],
            vec![font.clone()],
            None,
            vec![],
        );
        let mut widget = fx243_widget(0);
        widget.font_id = Some(id);
        widget.value_leaf_indices = vec![0];
        let mut date = fx243_text("date", widget);
        date.value = PdfFormValue::Text {
            value: "2026-12-16".into(),
            multiline: false,
            date_format: Some("yyyy/MM/dd".into()),
        };
        let mut plain = fx243_text("plain", fx243_widget(0));
        plain.occurrences[0][0].font_id = Some(id);
        let mut checked = fx243_text("checked", fx243_widget(0));
        checked.value = PdfFormValue::CheckBox { checked: true };
        let mut unchecked = checked.clone();
        unchecked.name = "unchecked".into();
        unchecked.value = PdfFormValue::CheckBox { checked: false };
        let mut choice = fx243_text("choice", fx243_widget(0));
        choice.value = PdfFormValue::Choice {
            editable: true,
            options: vec![("".into(), "Empty".into())],
            selected: None,
        };
        choice.occurrences[0][0].font_id = Some(id);
        let mut selected = choice.clone();
        selected.name = "selected".into();
        let PdfFormValue::Choice {
            selected: value, ..
        } = &mut selected.value
        else {
            unreachable!()
        };
        *value = Some(String::new());
        let mut rtl = fx243_text("rtl", fx243_widget(0));
        rtl.occurrences[0][0].font_id = Some(id);
        rtl.value = PdfFormValue::Text {
            value: "אב".into(),
            multiline: false,
            date_format: None,
        };
        let mut fields = [date, plain, checked, unchecked, choice, selected, rtl];
        let pdf =
            crate::render_to_pdf_with_form_fields(&layout, &fields, Some(PdfConformance::PdfA2b))
                .unwrap();
        let catalog = fx243_dictionary(&pdf, 1);
        assert!(!catalog.contains("/NeedAppearances"));
        let refs = fx243_array_refs(catalog, "/Fields");
        let date_field = fx243_dictionary(&pdf, refs[0]);
        assert!(date_field.contains("/V (2026-12-16)"));
        let normal = |field| {
            let widget = fx243_array_refs(fx243_dictionary(&pdf, field), "/Kids")[0];
            fx243_reference(fx243_dictionary(&pdf, widget), "/N")
        };
        let date_appearance = normal(refs[0]);
        let ap_font = fx243_reference(fx243_dictionary(&pdf, date_appearance), "/FF0");
        assert_eq!(fx243_reference(catalog, "/FF0"), ap_font);
        let font_dict = fx243_dictionary(&pdf, ap_font);
        let cid = fx243_array_refs(font_dict, "/DescendantFonts")[0];
        let cid_dict = fx243_dictionary(&pdf, cid);
        let descriptor = fx243_reference(cid_dict, "/FontDescriptor");
        let full_font = fx243_reference(fx243_dictionary(&pdf, descriptor), "/FontFile2");
        assert_eq!(fx243_stream(&pdf, full_font), *font.data);
        let cmap = fx243_stream(&pdf, fx243_reference(font_dict, "/ToUnicode"));
        let cmap = std::str::from_utf8(&cmap).unwrap();
        let entry = cmap
            .lines()
            .find(|line| line.ends_with("<00E9>") || line.ends_with("<00e9>"))
            .unwrap();
        let cid_hex = entry
            .split_ascii_whitespace()
            .next()
            .unwrap()
            .trim_matches(['<', '>']);
        let index = usize::from_str_radix(cid_hex, 16).unwrap();
        let mapped = fx243_stream(&pdf, fx243_reference(cid_dict, "/CIDToGIDMap"));
        let glyph = u16::from_be_bytes(mapped[2 * index..2 * index + 2].try_into().unwrap());
        assert_eq!(face.glyph_index('é').unwrap().0, glyph);
        let widths = cid_dict
            .split_once("/W [1 [")
            .unwrap()
            .1
            .split(']')
            .next()
            .unwrap();
        let width = widths
            .split_whitespace()
            .nth(index - 1)
            .unwrap()
            .parse::<f32>()
            .unwrap();
        let expected_width = f32::from(face.glyph_hor_advance(ttf_parser::GlyphId(glyph)).unwrap())
            * (1000.0 / f32::from(face.units_per_em()));
        assert!((width - expected_width).abs() < 0.001);
        let date_paint = fx243_stream(&pdf, date_appearance);
        assert!(date_paint.windows(7).any(|s| s == b"/Tx BMC"));
        let pages = fx243_array_refs(
            fx243_dictionary(&pdf, fx243_reference(catalog, "/Pages")),
            "/Kids",
        );
        let page = fx243_dictionary(&pdf, pages[0]);
        let main = fx243_stream(&pdf, fx243_reference(page, "/Contents"));
        let main = String::from_utf8_lossy(&main);
        assert!(main.contains("300 110 Tm"));
        assert!(!main.contains("72 110 Tm"));
        let meta = fx243_stream(&pdf, fx243_reference(catalog, "/Metadata"));
        let meta = String::from_utf8_lossy(&meta);
        assert!(meta.contains(">date=yyyy%2FMM%2Fdd<") && !meta.contains("plain="));
        assert!(meta.contains("<pdfaProperty:name>dateFormats</pdfaProperty:name>"));
        for (index, state) in [(2, "/Yes"), (3, "/Off")] {
            let field = fx243_dictionary(&pdf, refs[index]);
            let widget = fx243_dictionary(&pdf, fx243_array_refs(field, "/Kids")[0]);
            assert!(field.contains(&format!("/V {state}")));
            assert!(widget.contains(&format!("/AS {state}")));
            let (_, appearances) = widget.split_once("/AP").unwrap();
            let on = fx243_stream(&pdf, fx243_reference(appearances, "/Yes"));
            let off = fx243_stream(&pdf, fx243_reference(appearances, "/Off"));
            assert!(on.windows(2).any(|s| s == b" l") && !off.windows(2).any(|s| s == b" l"));
        }
        assert!(!fx243_dictionary(&pdf, refs[4]).contains("/V "));
        assert!(fx243_dictionary(&pdf, refs[5]).contains("/V ()"));
        assert!(fx243_dictionary(&pdf, normal(refs[1])).contains("/Subtype /Form"));
        let rtl_field = fx243_dictionary(&pdf, refs[6]);
        assert!(
            rtl_field.to_ascii_uppercase().contains("/V <FEFF05D005D1>"),
            "{rtl_field}"
        );
        let rtl_appearance = fx243_stream(&pdf, normal(refs[6]));
        let expected_text = |ch| {
            let cid = cmap
                .lines()
                .find(|line| {
                    line.to_ascii_uppercase()
                        .ends_with(&format!("<{:04X}>", ch as u32))
                })
                .unwrap()
                .split_whitespace()
                .next()
                .unwrap()
                .trim_matches(['<', '>']);
            let value = u16::from_str_radix(cid, 16).unwrap();
            let mut operation = Content::new();
            operation.show(Str(&value.to_be_bytes()));
            operation.finish()
        };
        let bet = expected_text('ב');
        let alef = expected_text('א');
        let bet = rtl_appearance
            .windows(bet.len())
            .position(|window| window == &*bet);
        let alef = rtl_appearance
            .windows(alef.len())
            .position(|window| window == &*alef);
        assert!(
            matches!((bet, alef), (Some(left), Some(right)) if left < right),
            "Hebrew Bet must paint left of Alef in the initial appearance"
        );
        let glyph_x = |offset| {
            let preceding = std::str::from_utf8(&rtl_appearance[..offset]).unwrap();
            let matrix = preceding
                .lines()
                .rev()
                .find(|line| line.ends_with(" Tm"))
                .unwrap();
            matrix
                .split_whitespace()
                .nth(4)
                .unwrap()
                .parse::<f32>()
                .unwrap()
        };
        assert!(glyph_x(bet.unwrap()) < glyph_x(alef.unwrap()));
        let PdfFormValue::Text { value, .. } = &mut fields[0].value else {
            unreachable!()
        };
        *value = String::from("\u{10FFFF}");
        assert!(
            crate::render_to_pdf_with_form_fields(&layout, &fields, None)
                .unwrap_err()
                .to_string()
                .contains("U+10FFFF")
        );
    }

    #[test]
    fn fx243_form_interleaves_between_static_runs_in_one_tag() {
        let root = StructureId::new(1).unwrap();
        let para = StructureId::new(2).unwrap();
        let mut manager = oxml_layout::FontManager::new_deterministic().unwrap();
        let id = manager
            .resolve_font(Some("Liberation Sans"), false, false)
            .unwrap();
        let font = manager.font_data(id).unwrap();
        let face = ttf_parser::Face::parse(&font.data, 0).unwrap();
        let text = |text: &str, x| {
            PositionedElement::Text(GlyphRun {
                origin: Point { x, y: 110.0 },
                font_id: id,
                font_size: 12.0,
                glyph_ids: text
                    .chars()
                    .map(|ch| face.glyph_index(ch).unwrap().0)
                    .collect(),
                advances: vec![8.0; text.len()],
                text: text.to_owned(),
                source: None,
                color: Color::BLACK,
                bold: false,
                italic: false,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
                horizontal_scale: None,
            })
        };
        for (grouped, empty) in [(false, false), (true, false), (false, true), (true, true)] {
            let mut children = vec![text("BEFORE", 10.0)];
            if !empty {
                children.push(text("FIELD", 72.0));
            }
            children.push(text("AFTER", 300.0));
            let children = if grouped {
                vec![PositionedElement::Group(GroupElement {
                    transform: Transform {
                        e: 3.0,
                        f: 7.0,
                        ..Transform::IDENTITY
                    },
                    clip: None,
                    opacity: 0.7,
                    effects: Vec::new(),
                    children,
                })]
            } else {
                children
            };
            let mut layout = LayoutResult::new(
                vec![Arc::new(page_with(vec![
                    PositionedElement::MarkedContent {
                        structure: Some(para),
                        children,
                    },
                ]))],
                vec![font.clone()],
                None,
                vec![],
            );
            layout.structure = Some(DocumentStructure {
                root,
                nodes: vec![
                    StructureNode {
                        id: root,
                        role: StructureRole::Document,
                        children: vec![para],
                        alternate_text: None,
                    },
                    StructureNode {
                        id: para,
                        role: StructureRole::Paragraph,
                        children: vec![],
                        alternate_text: None,
                    },
                ],
            });
            let mut field = fx243_text("middle", fx243_widget(0));
            if empty {
                field.occurrences[0][0].reading_order_anchor =
                    Some(if grouped { (0, true) } else { (1, false) });
            } else {
                field.occurrences[0][0].value_leaf_indices = vec![1];
                field.value = PdfFormValue::Text {
                    value: "FIELD".into(),
                    multiline: false,
                    date_format: None,
                };
            }
            let pdf = crate::render_to_pdf_with_form_fields(&layout, &[field], None).unwrap();
            let catalog = fx243_dictionary(&pdf, 1);
            let tree = fx243_dictionary(&pdf, fx243_reference(catalog, "/StructTreeRoot"));
            let refs: Vec<_> = tree
                .split_once("/Nums [")
                .unwrap()
                .1
                .split(']')
                .next()
                .unwrap()
                .split_whitespace()
                .collect();
            let mcids_ref: usize = refs[1].parse().unwrap();
            let form_ref: usize = refs[5].parse().unwrap();
            let form = fx243_dictionary(&pdf, form_ref);
            let para = fx243_reference(form, "/P");
            let paragraph = fx243_dictionary(&pdf, para);
            let kids = paragraph
                .split_once("/K [")
                .unwrap()
                .1
                .split(']')
                .next()
                .unwrap();
            let before = kids.find("/MCID 0").unwrap();
            let form_position = kids.find(&format!("{form_ref} 0 R")).unwrap();
            let after = kids.find("/MCID 1").expect("separate after MCR");
            assert!(before < form_position && form_position < after, "{kids}");
            let page_array = fx243_dictionary(&pdf, mcids_ref)
                .split_whitespace()
                .collect::<Vec<_>>();
            assert_eq!(page_array.join(" "), format!("[{para} 0 R {para} 0 R]"));
            let page = fx243_reference(form, "/Pg");
            let page_dict = fx243_dictionary(&pdf, page);
            let content = fx243_stream(&pdf, fx243_reference(page_dict, "/Contents"));
            let content = String::from_utf8_lossy(&content);
            let start = content.find("/MCID 0").unwrap();
            let end = content.find("/MCID 1").unwrap();
            assert!(content[start..end].contains("10 110 Tm"));
            assert!(content[end..].contains("300 110 Tm"));
            assert!(!content.contains("72 110 Tm"));
            if grouped {
                assert_eq!(content.matches("1 0 0 1 3 7 cm").count(), 1, "{content}");
            }
        }
    }

    #[test]
    fn fx243_list_body_orders_direct_marks_and_forms() {
        let root = StructureId::new(1).unwrap();
        let list = StructureId::new(2).unwrap();
        let item = StructureId::new(3).unwrap();
        let para = StructureId::new(4).unwrap();

        for (descendant_form, nested, remove_value, grouped) in [
            (false, false, false, false),
            (true, false, false, false),
            (true, true, false, false),
            (true, true, true, true),
        ] {
            let paint = |x| PositionedElement::FilledRect {
                rect: Rect {
                    x,
                    y: 100.0,
                    width: 5.0,
                    height: 10.0,
                },
                color: Color::BLACK,
            };
            let mark = |owner, children| PositionedElement::MarkedContent {
                structure: Some(owner),
                children,
            };
            let sibling = StructureId::new(if descendant_form { 5 } else { 4 }).unwrap();
            let mut elements = if nested {
                let children = vec![paint(17.0), mark(para, vec![paint(37.0)]), paint(57.0)];
                let children = if grouped {
                    vec![PositionedElement::Group(GroupElement {
                        transform: Transform {
                            e: 3.0,
                            f: 7.0,
                            ..Transform::IDENTITY
                        },
                        clip: None,
                        opacity: 0.7,
                        effects: Vec::new(),
                        children,
                    })]
                } else {
                    children
                };
                vec![mark(item, children)]
            } else if descendant_form {
                vec![
                    mark(item, vec![paint(17.0)]),
                    mark(para, vec![paint(37.0)]),
                    mark(item, vec![paint(57.0)]),
                ]
            } else {
                vec![mark(item, vec![paint(17.0), paint(57.0)])]
            };
            elements.push(mark(sibling, vec![paint(77.0)]));
            elements.push(PositionedElement::Group(GroupElement {
                transform: Transform::IDENTITY,
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children: vec![PositionedElement::MarkedContent {
                    structure: None,
                    children: vec![paint(97.0)],
                }],
            }));
            let mut layout =
                LayoutResult::new(vec![Arc::new(page_with(elements))], vec![], None, vec![]);
            let mut nodes = vec![
                structure_node(1, StructureRole::Document, vec![list]),
                structure_node(2, StructureRole::List, vec![item, sibling]),
                structure_node(
                    3,
                    StructureRole::ListItem,
                    if descendant_form { vec![para] } else { vec![] },
                ),
            ];
            if descendant_form {
                nodes.push(structure_node(4, StructureRole::Paragraph, vec![]));
            }
            nodes.push(structure_node(
                sibling.get(),
                StructureRole::ListItem,
                vec![],
            ));
            layout.structure = Some(DocumentStructure { root, nodes });

            let mut field = fx243_text("inside-list", fx243_widget(0));
            let widget = &mut field.occurrences[0][0];
            if remove_value {
                widget.value_leaf_indices = vec![1];
            } else {
                widget.reading_order_anchor = Some((1, false));
            }
            let pdf = crate::render_to_pdf_with_form_fields(&layout, &[field], None).unwrap();
            let catalog = fx243_dictionary(&pdf, 1);
            let tree = fx243_dictionary(&pdf, fx243_reference(catalog, "/StructTreeRoot"));
            let doc_ref = fx243_reference(tree, "/K");
            let doc = fx243_dictionary(&pdf, doc_ref);
            let list_ref = fx243_array_refs(doc, "/K")[0];
            let list_items = fx243_array_refs(fx243_dictionary(&pdf, list_ref), "/K");
            let [item_ref, sibling_ref] = list_items[..] else {
                panic!("expected the form-bearing list item and its unaffected sibling");
            };
            let list_item = fx243_dictionary(&pdf, item_ref);
            let body_ref = list_item
                .split_once("/K [")
                .unwrap()
                .1
                .split_whitespace()
                .next()
                .unwrap()
                .parse()
                .unwrap();
            let body = fx243_dictionary(&pdf, body_ref);
            assert!(body.contains("/S /LBody"));
            assert_eq!(fx243_reference(body, "/P"), item_ref);

            let entries: Vec<_> = tree
                .split_once("/Nums [")
                .unwrap()
                .1
                .split(']')
                .next()
                .unwrap()
                .split_whitespace()
                .collect();
            let page_parents: usize = entries[1].parse().unwrap();
            assert_eq!(entries[4], "1");
            let form_ref: usize = entries[5].parse().unwrap();
            let form = fx243_dictionary(&pdf, form_ref);
            assert!(form.contains("/S /Form") && form.contains("/Type /OBJR"));
            let page_ref = fx243_reference(form, "/Pg");
            let page = fx243_dictionary(&pdf, page_ref);
            let widget_ref = fx243_reference(form, "/Obj");
            assert_eq!(fx243_array_refs(page, "/Annots"), [widget_ref]);
            let widget = fx243_dictionary(&pdf, widget_ref);
            assert!(widget.contains("/StructParent 1"));
            assert_eq!(fx243_reference(widget, "/P"), page_ref);

            let form_parent = fx243_reference(form, "/P");
            let middle_ref = if descendant_form {
                form_parent
            } else {
                form_ref
            };
            let body_kids = body
                .split_once("/K [")
                .unwrap()
                .1
                .split(']')
                .next()
                .unwrap();
            let before = body_kids.find("/MCID 0").expect("leading list-body MCR");
            let middle = body_kids.find(&format!("{middle_ref} 0 R")).unwrap();
            let painted_para = descendant_form && !remove_value;
            let trailing_mcid = if painted_para { 2 } else { 1 };
            let after = body_kids
                .find(&format!("/MCID {trailing_mcid}"))
                .unwrap_or_else(|| panic!("missing trailing list-body MCR for nested={nested}, removed={remove_value}: {body_kids}"));
            assert!(before < middle && middle < after, "{body_kids}");
            assert_eq!(fx243_array_refs(list_item, "/K"), [body_ref]);
            let sibling_mcid = trailing_mcid + 1;
            let sibling_item = fx243_dictionary(&pdf, sibling_ref);
            assert!(sibling_item.contains(&format!("/MCID {sibling_mcid}")));

            let page_parents = fx243_dictionary(&pdf, page_parents)
                .split_whitespace()
                .collect::<Vec<_>>()
                .join(" ");
            if descendant_form {
                let paragraph = fx243_dictionary(&pdf, form_parent);
                assert!(paragraph.contains("/S /P"));
                assert!(paragraph.contains(&format!("/P {body_ref} 0 R")));
                let kids = paragraph.split_once("/K [").unwrap().1;
                if painted_para {
                    assert!(
                        kids.find(&format!("{form_ref} 0 R")).unwrap()
                            < kids.find("/MCID 1").unwrap()
                    );
                    assert_eq!(
                        page_parents,
                        format!(
                            "[{body_ref} 0 R {form_parent} 0 R {body_ref} 0 R {sibling_ref} 0 R]"
                        )
                    );
                } else {
                    assert_eq!(fx243_array_refs(paragraph, "/K"), [form_ref]);
                    assert_eq!(
                        page_parents,
                        format!("[{body_ref} 0 R {body_ref} 0 R {sibling_ref} 0 R]")
                    );
                }
            } else {
                assert_eq!(form_parent, body_ref);
                assert_eq!(
                    page_parents,
                    format!("[{body_ref} 0 R {body_ref} 0 R {sibling_ref} 0 R]")
                );
            }

            let stream = fx243_stream(&pdf, fx243_reference(page, "/Contents"));
            let stream = String::from_utf8_lossy(&stream);
            let stream = stream.split_whitespace().collect::<Vec<_>>().join(" ");
            let mut marked_content = Vec::new();
            let mut has_mcid = false;
            for token in stream.split_whitespace() {
                match token {
                    "/MCID" => has_mcid = true,
                    "BDC" => {
                        if has_mcid {
                            assert!(!marked_content.contains(&true), "nested MCIDs: {stream}");
                        }
                        marked_content.push(std::mem::take(&mut has_mcid));
                    }
                    "BMC" => marked_content.push(false),
                    "EMC" => assert!(marked_content.pop().is_some()),
                    _ => {}
                }
            }
            assert!(marked_content.is_empty());
            assert!(stream.contains("/Artifact BMC"));
            assert!(stream.contains("97 100 5 10 re"));
            if grouped {
                assert_eq!(stream.matches("1 0 0 1 3 7 cm").count(), 1);
            }
            let find_mark = |tag, mcid| {
                stream
                    .find(&format!("/{tag} << /MCID {mcid} >> BDC"))
                    .unwrap_or_else(|| panic!("missing {tag} MCID {mcid} in {stream}"))
            };
            let leading = find_mark("LBody", 0);
            let trailing = find_mark("LBody", trailing_mcid);
            let sibling_mark = find_mark("LI", sibling_mcid);
            assert!(trailing < sibling_mark);
            assert!(
                stream[sibling_mark..].contains("77 100 5 10 re"),
                "{stream}"
            );
            assert!(
                stream[leading..trailing].contains("17 100 5 10 re"),
                "{stream}"
            );
            assert!(stream[trailing..].contains("57 100 5 10 re"), "{stream}");
            if painted_para {
                let paragraph = find_mark("P", 1);
                assert!(leading < paragraph && paragraph < trailing);
                assert!(
                    stream[paragraph..trailing].contains("37 100 5 10 re"),
                    "{stream}"
                );
            }
            if remove_value {
                assert!(!stream.contains("37 100 5 10 re"));
            }
            assert_eq!(
                crate::render_to_pdf_with_form_fields(&layout, &[], None).unwrap(),
                crate::render_to_pdf_checked(&layout).unwrap()
            );
        }
    }

    #[test]
    fn fx243_form_structure_owns_widget_references() {
        let root = StructureId::new(1).unwrap();
        let para = StructureId::new(2).unwrap();
        let mut layout = LayoutResult::new(
            vec![
                Arc::new(page_with(vec![PositionedElement::MarkedContent {
                    structure: Some(para),
                    children: vec![PositionedElement::FilledRect {
                        rect: fx243_widget(0).rect,
                        color: Color::BLACK,
                    }],
                }])),
                Arc::new(PageFrame::new(2, 612.0, 792.0, vec![])),
            ],
            vec![],
            None,
            vec![],
        );
        layout.structure = Some(DocumentStructure {
            root,
            nodes: vec![
                StructureNode {
                    id: root,
                    role: StructureRole::Document,
                    children: vec![para],
                    alternate_text: None,
                },
                StructureNode {
                    id: para,
                    role: StructureRole::Paragraph,
                    children: vec![],
                    alternate_text: None,
                },
            ],
        });
        let mut first = fx243_text("first", fx243_widget(0));
        first.tooltip = Some("First label".into());
        first.occurrences[0][0].reading_order_anchor = Some((0, false));
        let mut second = fx243_text("second", fx243_widget(0));
        second.occurrences[0][0].reading_order_anchor = Some((0, false));
        second.occurrences.push(vec![fx243_widget(1)]);
        let mut blank = fx243_text("blank", fx243_widget(1));
        blank.tooltip = Some(" \t\n ".into());
        let fields = [first, second, blank];
        let tagged_page = &fields[..1];
        for (anchor, leaves, expected) in [
            (None, vec![], "requires a reading-order anchor"),
            (Some((1, false)), vec![], "anchor is outside its page"),
            (Some((0, false)), vec![0], "incompatible with value paint"),
        ] {
            let mut invalid = tagged_page.to_vec();
            let widget = &mut invalid[0].occurrences[0][0];
            widget.reading_order_anchor = anchor;
            widget.value_leaf_indices = leaves;
            assert!(matches!(
                crate::render_to_pdf_with_form_fields(&layout, &invalid, None),
                Err(PdfError::InvalidFormField { field, reason })
                    if field == "first" && reason.contains(expected)
            ));
        }

        let mut untagged = layout.clone();
        untagged.structure = None;
        let mut unanchored = tagged_page.to_vec();
        unanchored[0].occurrences[0][0].reading_order_anchor = None;
        assert!(crate::render_to_pdf_with_form_fields(&untagged, &unanchored, None).is_ok());

        let pdf = crate::render_to_pdf_with_form_fields(&layout, &fields, None).unwrap();
        let catalog = fx243_dictionary(&pdf, 1);
        let root = fx243_dictionary(&pdf, fx243_reference(catalog, "/StructTreeRoot"));
        assert!(root.contains("/ParentTreeNextKey 6"));
        let array = root
            .split_once("/Nums [")
            .unwrap()
            .1
            .split(']')
            .next()
            .unwrap();
        let values = array.split_whitespace().collect::<Vec<_>>();
        let parents: BTreeMap<usize, usize> = values
            .chunks_exact(4)
            .map(|items| {
                assert_eq!(&items[2..], &["0", "R"]);
                (items[0].parse().unwrap(), items[1].parse().unwrap())
            })
            .collect();
        assert_eq!(parents.len(), 6);
        let first_form = fx243_dictionary(&pdf, parents[&2]);
        let paragraph = fx243_dictionary(&pdf, fx243_reference(first_form, "/P"));
        let first = paragraph.find(&format!("{} 0 R", parents[&2])).unwrap();
        let second = paragraph.find(&format!("{} 0 R", parents[&3])).unwrap();
        assert!(first < second && second < paragraph.find("/MCID 0").unwrap());

        let document = fx243_dictionary(&pdf, fx243_reference(root, "/K"));
        let children = fx243_array_refs(document, "/K");
        assert_eq!(
            children,
            vec![fx243_reference(first_form, "/P"), parents[&4], parents[&5]]
        );
        let pages = fx243_array_refs(
            fx243_dictionary(&pdf, fx243_reference(catalog, "/Pages")),
            "/Kids",
        );
        let refs = fx243_array_refs(catalog, "/Fields");
        assert!(fx243_dictionary(&pdf, refs[0]).contains("/TU (First label)"));
        assert!(!fx243_dictionary(&pdf, refs[1]).contains("/TU"));
        assert!(!fx243_dictionary(&pdf, refs[2]).contains("/TU"));
        let mut expected_parent = 2;
        for (page_index, page) in pages.into_iter().enumerate() {
            let page_dict = fx243_dictionary(&pdf, page);
            assert!(page_dict.contains("/Tabs /S"));
            for widget in fx243_array_refs(page_dict, "/Annots") {
                let widget_dict = fx243_dictionary(&pdf, widget);
                let parent: usize = widget_dict
                    .split_once("/StructParent ")
                    .unwrap()
                    .1
                    .split_whitespace()
                    .next()
                    .unwrap()
                    .parse()
                    .unwrap();
                assert_eq!(parent, expected_parent);
                let form = fx243_dictionary(&pdf, parents[&parent]);
                let storage_parent = fx243_reference(form, "/P");
                let storage = fx243_dictionary(&pdf, storage_parent);
                assert!(storage.contains(&format!("{} 0 R", parents[&parent])));
                assert!(form.contains("/S /Form") && form.contains("/Type /OBJR"));
                assert_eq!(fx243_reference(form, "/Obj"), widget);
                assert_eq!(fx243_reference(form, "/Pg"), page);
                let field = match expected_parent {
                    2 => {
                        assert!(!form.contains("/Alt"));
                        0
                    }
                    3 | 4 => {
                        assert!(form.contains("/Alt (second)"));
                        1
                    }
                    5 => {
                        assert!(form.contains("/Alt (blank)"));
                        2
                    }
                    _ => panic!("unexpected widget structure key"),
                };
                assert_eq!(fx243_reference(widget_dict, "/Parent"), refs[field]);
                assert_eq!(page_index, usize::from(expected_parent >= 4));
                expected_parent += 1;
            }
        }
        let plain = crate::render_to_pdf_checked(&layout).unwrap();
        assert_eq!(
            crate::render_to_pdf_with_form_fields(&layout, &[], None).unwrap(),
            plain
        );
        for profile in [PdfConformance::PdfA2b, PdfConformance::PdfA3b] {
            let ordinary =
                crate::render_to_pdf_with_options(&layout, crate::PdfOptions::new(profile))
                    .unwrap();
            assert_eq!(
                crate::render_to_pdf_with_form_fields(&layout, &[], Some(profile)).unwrap(),
                ordinary
            );
        }
    }

    use super::*;
    use oxml_layout::{
        Color, DocumentStructure, Effect, FillRule, FontData, GlyphCluster, GlyphRun, GradientStop,
        GroupElement, LineCap, LineJoin, MediaId, MultilingualGlyphRun, PageFrame, Paint, Path,
        PathCommand, PathElement, Point, Rect, Stroke, StructureId, StructureNode, StructureRole,
        TextDirection, TextScript, Transform,
    };

    fn page_with(elements: Vec<PositionedElement>) -> PageFrame {
        PageFrame::new(1, 612.0, 792.0, elements)
    }

    fn content_for(elements: Vec<PositionedElement>) -> String {
        content_for_page(page_with(elements), None)
    }

    fn content_for_page(page: PageFrame, structure: Option<&DocumentStructure>) -> String {
        let mut next_ref = 100;
        let page = Arc::new(page);
        let alpha_states = AlphaStates::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let gradients = GradientRegistry::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let structure = structure.and_then(|structure| {
            PreparedStructure::new(structure, std::slice::from_ref(&page), &mut || {
                let reference = Ref::new(next_ref);
                next_ref += 1;
                reference
            })
        });
        let mut shadow_map: HashMap<(usize, usize), (String, oxml_layout::Rect)> = HashMap::new();
        fn collect_test_shadows(
            elements: &[PositionedElement],
            accumulated_transform: oxml_layout::Transform,
            group_idx: &mut usize,
            map: &mut HashMap<(usize, usize), (String, oxml_layout::Rect)>,
        ) {
            for element in elements {
                match element {
                    PositionedElement::Group(group) => {
                        let current = *group_idx;
                        *group_idx += 1;
                        let group_world = group.transform.then(accumulated_transform);
                        if let Some((rect, _)) =
                            crate::raster::render_group_shadow_for_pdf(group, &[], group_world)
                        {
                            map.insert((0, current), (format!("ImS0_{current}"), rect));
                        }
                        collect_test_shadows(&group.children, group_world, group_idx, map);
                    }
                    PositionedElement::MarkedContent { children, .. } => {
                        collect_test_shadows(children, accumulated_transform, group_idx, map);
                    }
                    _ => {}
                }
            }
        }
        let mut group_idx = 0usize;
        collect_test_shadows(
            &page.elements,
            oxml_layout::Transform::IDENTITY,
            &mut group_idx,
            &mut shadow_map,
        );
        String::from_utf8(build_page_content(
            0,
            &page,
            PageContentResources {
                prepared_fonts: &BTreeMap::new(),
                font_names: &BTreeMap::new(),
                image_map: &HashMap::new(),
                shadow_map: &shadow_map,
                alpha_states: &alpha_states,
                gradients: &gradients,
                structure: structure.as_ref(),
            },
        ))
        .expect("PDF content operators are ASCII")
    }

    fn path_element(
        fill_rule: FillRule,
        fill: Option<Paint>,
        stroke: Option<Stroke>,
    ) -> PositionedElement {
        PositionedElement::Path(PathElement {
            path: Path {
                commands: vec![
                    PathCommand::MoveTo(Point { x: 10.0, y: 20.0 }),
                    PathCommand::LineTo(Point { x: 30.0, y: 40.0 }),
                    PathCommand::CurveTo {
                        c1: Point { x: 50.0, y: 60.0 },
                        c2: Point { x: 70.0, y: 80.0 },
                        to: Point { x: 90.0, y: 100.0 },
                    },
                    PathCommand::Close,
                ],
                fill_rule,
            },
            fill,
            stroke,
        })
    }

    fn multilingual_run(
        text: &str,
        logical_index: usize,
        origin: Point,
        source: Option<oxml_layout::SourceSpan>,
    ) -> MultilingualGlyphRun {
        let glyph_count = text.chars().count();
        MultilingualGlyphRun {
            origin,
            font_id: FontId(9),
            font_size: 12.0,
            glyph_ids: (1..=u16::try_from(glyph_count).unwrap()).collect(),
            x_advances: vec![6.0; glyph_count],
            y_advances: vec![0.0; glyph_count],
            x_offsets: vec![0.0; glyph_count],
            y_offsets: vec![0.0; glyph_count],
            clusters: vec![GlyphCluster {
                glyph_start: 0,
                glyph_end: u32::try_from(glyph_count).unwrap(),
                char_start: 0,
                char_end: u32::try_from(glyph_count).unwrap(),
            }],
            logical_text: text.to_owned(),
            logical_index,
            source,
            script: TextScript::Hebrew,
            language: Some("he".to_owned()),
            direction: TextDirection::LeftToRight,
            bidi_level: 0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
            horizontal_scale: None,
        }
    }

    fn content_for_multilingual_runs(elements: Vec<PositionedElement>) -> String {
        let font_id = FontId(9);
        let mut remapper = subsetter::GlyphRemapper::new();
        for glyph_id in 1..=64 {
            remapper.remap(glyph_id);
        }
        let prepared = PreparedFont {
            font_data: FontData {
                id: font_id,
                family: "Test".to_owned(),
                data: Vec::new().into(),
                face_index: 0,
                bold: false,
                italic: false,
                variations: vec![],
                synthetic_bold: false,
                synthetic_italic: false,
            },
            subset_bytes: Vec::new(),
            remapper,
            cmap_bytes: Vec::new(),
            widths: (1..=64).map(|glyph_id| (glyph_id, 500.0)).collect(),
            width_by_new_gid: crate::font::build_width_by_new_gid(
                &(1..=64)
                    .map(|glyph_id| (glyph_id, 500.0))
                    .collect::<Vec<_>>(),
            ),
        };
        let page = Arc::new(page_with(elements));
        let prepared_fonts = BTreeMap::from([(font_id, prepared)]);
        let font_names = BTreeMap::from([(font_id, "F0".to_owned())]);
        let mut next_ref = 100;
        let alpha_states = AlphaStates::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let gradients = GradientRegistry::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        String::from_utf8(build_page_content(
            0,
            &page,
            PageContentResources {
                prepared_fonts: &prepared_fonts,
                font_names: &font_names,
                image_map: &HashMap::new(),
                shadow_map: &HashMap::new(),
                alpha_states: &alpha_states,
                gradients: &gradients,
                structure: None,
            },
        ))
        .expect("PDF content operators are ASCII")
    }

    #[test]
    fn multilingual_run_uses_one_positioned_text_object() {
        let mut run = multilingual_run("אב", 0, Point { x: 10.0, y: 20.0 }, None);
        run.glyph_ids = vec![2, 1];
        run.direction = TextDirection::RightToLeft;
        run.bidi_level = 1;
        assert!(run.is_valid());
        let mut invalid = run.clone();
        invalid.x_offsets.clear();
        assert!(!invalid.is_valid());

        let content = content_for_multilingual_runs(vec![PositionedElement::MultilingualText(run)]);

        assert!(content.contains("/ActualText <FEFF05D005D1>"), "{content}");
        assert!(content.contains("/Span <<"), "{content}");
        assert!(content.contains("1 0 0 -1 10 20 Tm"), "{content}");
        assert_eq!(content.matches(" Tm\n").count(), 1, "{content}");
    }

    #[test]
    fn same_line_actual_text_uses_logical_source_order_without_repainting() {
        let source_node = oxml_layout::SourceNodeId::new(1).unwrap();
        let right = multilingual_run(
            "right",
            1,
            Point { x: 70.0, y: 20.0 },
            Some(oxml_layout::SourceSpan {
                node: source_node,
                char_start: 5,
                char_end: 10,
            }),
        );
        let left = multilingual_run(
            "left ",
            0,
            Point { x: 10.0, y: 20.0 },
            Some(oxml_layout::SourceSpan {
                node: source_node,
                char_start: 0,
                char_end: 5,
            }),
        );
        let content = content_for_multilingual_runs(vec![
            PositionedElement::MultilingualText(right),
            PositionedElement::Line {
                start: Point { x: 70.0, y: 22.0 },
                end: Point { x: 100.0, y: 22.0 },
                width: 1.0,
                color: Color::BLACK,
                dash_pattern: None,
            },
            PositionedElement::MultilingualText(left),
        ]);

        assert_eq!(content.matches("/ActualText").count(), 2, "{content}");
        assert!(content.contains("/ActualText (right)"), "{content}");
        assert!(content.contains("/ActualText (left )"), "{content}");
        let right_matrix = content.find("1 0 0 -1 70 20 Tm").unwrap();
        let underline = content.find("70 22 m").unwrap();
        let left_matrix = content.find("1 0 0 -1 10 20 Tm").unwrap();
        assert!(
            right_matrix < underline && underline < left_matrix,
            "{content}"
        );
    }

    #[test]
    fn logical_line_coalescing_respects_owner_and_baseline_boundaries() {
        let first_node = oxml_layout::SourceNodeId::new(1).unwrap();
        let second_node = oxml_layout::SourceNodeId::new(2).unwrap();
        let first_owner = oxml_layout::StructureId::new(1).unwrap();
        let second_owner = oxml_layout::StructureId::new(2).unwrap();
        let sourced = |text, logical_index, x, y, node, start, end| {
            PositionedElement::MultilingualText(multilingual_run(
                text,
                logical_index,
                Point { x, y },
                Some(oxml_layout::SourceSpan {
                    node,
                    char_start: start,
                    char_end: end,
                }),
            ))
        };
        let content = content_for_multilingual_runs(vec![
            sourced("one ", 0, 10.0, 20.0, first_node, 0, 4),
            sourced("two", 1, 34.0, 20.0, first_node, 4, 7),
            sourced("owner", 2, 60.0, 20.0, second_node, 7, 12),
            sourced("baseline", 3, 10.0, 40.0, first_node, 7, 15),
            PositionedElement::MultilingualText(multilingual_run(
                "ambiguous",
                4,
                Point { x: 70.0, y: 40.0 },
                None,
            )),
            PositionedElement::MultilingualText(multilingual_run(
                "gap",
                6,
                Point { x: 125.0, y: 40.0 },
                None,
            )),
            PositionedElement::MarkedContent {
                structure: Some(first_owner),
                children: vec![sourced("owned ", 0, 10.0, 60.0, first_node, 0, 6)],
            },
            PositionedElement::MarkedContent {
                structure: Some(second_owner),
                children: vec![sourced("boundary", 1, 46.0, 60.0, first_node, 6, 14)],
            },
        ]);

        assert_eq!(content.matches("/ActualText").count(), 8, "{content}");
        for own in [
            "one ",
            "two",
            "owner",
            "baseline",
            "ambiguous",
            "gap",
            "owned ",
            "boundary",
        ] {
            assert!(
                content.contains(&format!("/ActualText ({own})")),
                "{content}"
            );
        }
        assert!(!content.contains("/ActualText ()"));
        assert!(
            !content.contains("/ActualText (owned boundary)"),
            "{content}"
        );
    }

    fn solid_stroke() -> Stroke {
        Stroke {
            paint: Paint::Solid(Color::BLACK),
            width: 2.0,
            cap: LineCap::Round,
            join: LineJoin::Bevel,
            dash: Some(vec![3.0, 4.0]),
        }
    }

    fn has_operator(content: &str, operator: &str) -> bool {
        content.lines().any(|line| line == operator)
    }

    #[test]
    fn path_fill_only_emits_f() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Solid(Color::BLACK)),
            None,
        )]);

        assert!(has_operator(&content, "f"), "{content}");
    }

    #[test]
    fn path_stroke_only_emits_s() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            None,
            Some(solid_stroke()),
        )]);

        assert!(has_operator(&content, "S"), "{content}");
    }

    #[test]
    fn path_fill_and_stroke_emit_b() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Solid(Color::BLACK)),
            Some(solid_stroke()),
        )]);

        assert!(has_operator(&content, "B"), "{content}");
        assert_eq!(content.lines().filter(|line| *line == "q").count(), 2);
        assert_eq!(content.lines().filter(|line| *line == "Q").count(), 2);
    }

    #[test]
    fn even_odd_paths_use_starred_operators() {
        let fill = content_for(vec![path_element(
            FillRule::EvenOdd,
            Some(Paint::Solid(Color::BLACK)),
            None,
        )]);
        let both = content_for(vec![path_element(
            FillRule::EvenOdd,
            Some(Paint::Solid(Color::BLACK)),
            Some(solid_stroke()),
        )]);

        assert!(has_operator(&fill, "f*"), "{fill}");
        assert!(has_operator(&both, "B*"), "{both}");
    }

    #[test]
    fn path_geometry_preserves_command_order() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Solid(Color::BLACK)),
            None,
        )]);

        assert!(
            content.contains("10 20 m\n30 40 l\n50 60 70 80 90 100 c\nh\nf"),
            "{content}"
        );
    }

    #[test]
    fn stroke_state_maps_cap_join_miter_and_dash() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            None,
            Some(solid_stroke()),
        )]);

        assert!(content.contains("2 w"), "{content}");
        assert!(content.contains("1 J"), "{content}");
        assert!(content.contains("2 j"), "{content}");
        assert!(content.contains("10 M"), "{content}");
        assert!(content.contains("[3 4] 0 d"), "{content}");
    }

    fn gradient_stops() -> Vec<GradientStop> {
        vec![
            GradientStop {
                offset: 0.0,
                color: Color {
                    r: 1.0,
                    g: 0.0,
                    b: 0.0,
                    a: 1.0,
                },
            },
            GradientStop {
                offset: 1.0,
                color: Color {
                    r: 0.0,
                    g: 0.0,
                    b: 1.0,
                    a: 1.0,
                },
            },
        ]
    }

    fn linear_gradient() -> Paint {
        Paint::Linear {
            start: Point { x: 10.0, y: 20.0 },
            end: Point { x: 90.0, y: 20.0 },
            stops: gradient_stops(),
            extend: (true, false),
        }
    }

    #[test]
    fn linear_gradient_writes_pattern_shading_and_stitching_resources() {
        let pdf = pdf_for(vec![path_element(
            FillRule::NonZero,
            Some(linear_gradient()),
            None,
        )]);

        assert!(pdf.contains("/PatternType 2"), "{pdf}");
        assert!(pdf.contains("/ShadingType 2"), "{pdf}");
        assert!(pdf.contains("/FunctionType 3"), "{pdf}");
        assert!(pdf.contains("/FunctionType 2"), "{pdf}");
    }

    #[test]
    fn radial_gradient_writes_type_three_shading() {
        let pdf = pdf_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Radial {
                center: Point { x: 50.0, y: 50.0 },
                radius: 40.0,
                focal: Point { x: 40.0, y: 45.0 },
                stops: gradient_stops(),
                extend: (false, true),
            }),
            None,
        )]);

        assert!(pdf.contains("/ShadingType 3"), "{pdf}");
        assert!(pdf.contains("/Coords [40 45 0 50 50 40]"), "{pdf}");
        assert!(pdf.contains("/Extend [false true]"), "{pdf}");
    }

    #[test]
    fn gradient_stops_are_sorted_deduplicated_and_clamped() {
        let stops = vec![
            GradientStop {
                offset: 2.0,
                color: Color::WHITE,
            },
            GradientStop {
                offset: -1.0,
                color: Color::BLACK,
            },
            GradientStop {
                offset: 0.5,
                color: Color::BLACK,
            },
            GradientStop {
                offset: 0.5,
                color: Color::WHITE,
            },
        ];
        let normalized = normalize_gradient_stops(&stops).expect("non-empty gradient");
        assert_eq!(
            normalized
                .iter()
                .map(|stop| stop.offset)
                .collect::<Vec<_>>(),
            vec![0.0, 0.5, 1.0]
        );
        assert_eq!(normalized[1].color, Color::WHITE);
        let pdf = pdf_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Linear {
                start: Point { x: 0.0, y: 0.0 },
                end: Point { x: 100.0, y: 0.0 },
                stops,
                extend: (false, false),
            }),
            None,
        )]);

        assert!(pdf.contains("/Domain [0 1]"), "{pdf}");
        assert!(pdf.contains("/Bounds [0.5]"), "{pdf}");
        assert!(pdf.contains("/Encode [0 1 0 1]"), "{pdf}");
    }

    #[test]
    fn partial_range_gradient_holds_endpoint_colours_over_full_axis() {
        let red = Color {
            r: 1.0,
            g: 0.0,
            b: 0.0,
            a: 1.0,
        };
        let blue = Color {
            r: 0.0,
            g: 0.0,
            b: 1.0,
            a: 1.0,
        };
        let pdf = pdf_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Linear {
                start: Point { x: 0.0, y: 0.0 },
                end: Point { x: 100.0, y: 0.0 },
                stops: vec![
                    GradientStop {
                        offset: 0.25,
                        color: red,
                    },
                    GradientStop {
                        offset: 0.75,
                        color: blue,
                    },
                ],
                extend: (false, false),
            }),
            None,
        )]);

        assert!(pdf.contains("/Domain [0 1]"), "{pdf}");
        assert!(pdf.contains("/Bounds [0.25 0.75]"), "{pdf}");
        assert!(pdf.contains("/Encode [0 1 0 1 0 1]"), "{pdf}");
        assert_eq!(pdf.matches("/FunctionType 2").count(), 3, "{pdf}");
        assert!(pdf.contains("/C0 [1 0 0]\n  /C1 [1 0 0]"), "{pdf}");
        assert!(pdf.contains("/C0 [0 0 1]\n  /C1 [0 0 1]"), "{pdf}");
    }

    #[test]
    fn gradient_fill_and_solid_stroke_both_render() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(linear_gradient()),
            Some(solid_stroke()),
        )]);

        assert!(content.contains("/Pattern cs"), "{content}");
        assert!(has_operator(&content, "f"), "{content}");
        assert!(has_operator(&content, "S"), "{content}");
    }

    #[test]
    fn gradient_stroke_uses_pattern_stroke_operators() {
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            None,
            Some(Stroke {
                paint: linear_gradient(),
                ..solid_stroke()
            }),
        )]);

        assert!(content.contains("/Pattern CS"), "{content}");
        assert!(content.contains("/P0 SCN"), "{content}");
        assert!(has_operator(&content, "S"), "{content}");
    }

    #[test]
    fn page_patterns_include_only_gradients_used_on_that_page() {
        let first = page_with(vec![path_element(
            FillRule::NonZero,
            Some(linear_gradient()),
            None,
        )]);
        let second = PageFrame::new(
            2,
            612.0,
            792.0,
            vec![path_element(
                FillRule::NonZero,
                Some(Paint::Radial {
                    center: Point { x: 50.0, y: 50.0 },
                    radius: 40.0,
                    focal: Point { x: 50.0, y: 50.0 },
                    stops: gradient_stops(),
                    extend: (false, false),
                }),
                None,
            )],
        );
        let layout = LayoutResult::new(
            vec![first.into(), second.into()],
            Vec::new(),
            None,
            Vec::new(),
        );
        let pdf = String::from_utf8_lossy(&write_pdf(&layout)).into_owned();

        let pattern_resources: Vec<_> = pdf
            .split("/Pattern <<")
            .skip(1)
            .map(|tail| tail.split(">>").next().expect("pattern dictionary end"))
            .collect();
        assert_eq!(pattern_resources.len(), 2, "{pdf}");
        assert!(pattern_resources[0].contains("/P0"), "{pdf}");
        assert!(!pattern_resources[0].contains("/P1"), "{pdf}");
        assert!(pattern_resources[1].contains("/P1"), "{pdf}");
        assert!(!pattern_resources[1].contains("/P0"), "{pdf}");
    }

    #[test]
    fn rotated_linear_gradient_renders_with_its_axis_rotated() {
        let gradient_path = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 20.0,
                y: 40.0,
                width: 80.0,
                height: 40.0,
            }),
            fill: Some(Paint::Linear {
                start: Point { x: 20.0, y: 60.0 },
                end: Point { x: 100.0, y: 60.0 },
                stops: gradient_stops(),
                extend: (false, false),
            }),
            stroke: None,
        });
        let rotated = group(
            Transform::rotate_about(90.0, 60.0, 60.0),
            vec![gradient_path],
        );
        let pdf = write_pdf(&LayoutResult::new(
            vec![PageFrame::new(1, 120.0, 120.0, vec![rotated]).into()],
            Vec::new(),
            None,
            Vec::new(),
        ));
        let base = std::env::temp_dir().join(format!("oxml-pdf-f043-{}", std::process::id()));
        let pdf_path = base.with_extension("pdf");
        let png_path = base.with_extension("png");
        std::fs::write(&pdf_path, pdf).expect("write PDF fixture");
        let version = std::process::Command::new("pdftoppm")
            .arg("-v")
            .output()
            .expect("pdftoppm is required for the F-043 gate");
        let version = String::from_utf8_lossy(&version.stderr);
        assert!(version.starts_with("pdftoppm version 26.01.0"), "{version}");
        let status = std::process::Command::new("pdftoppm")
            .args(["-png", "-r", "72", "-f", "1", "-singlefile"])
            .arg(&pdf_path)
            .arg(&base)
            .status()
            .expect("rasterise F-043 fixture");
        assert!(status.success());
        let pixmap = tiny_skia::Pixmap::load_png(&png_path).expect("decode raster fixture");
        let top = pixmap.pixel(60, 30).expect("top sample");
        let bottom = pixmap.pixel(60, 90).expect("bottom sample");
        assert_eq!(
            (top.red(), top.green(), top.blue(), top.alpha()),
            (223, 0, 32, 255)
        );
        assert_eq!(
            (bottom.red(), bottom.green(), bottom.blue(), bottom.alpha()),
            (32, 0, 223, 255)
        );
        let _ = std::fs::remove_file(pdf_path);
        let _ = std::fs::remove_file(png_path);
    }

    fn alpha_rect(alpha: f64) -> PositionedElement {
        PositionedElement::FilledRect {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            color: Color {
                r: 0.0,
                g: 0.0,
                b: 0.0,
                a: alpha,
            },
        }
    }

    fn pdf_for(elements: Vec<PositionedElement>) -> String {
        let layout = LayoutResult::new(
            vec![page_with(elements).into()],
            Vec::new(),
            None,
            Vec::new(),
        );
        String::from_utf8_lossy(&write_pdf(&layout)).into_owned()
    }

    fn tagged_pdf(elements: Vec<PositionedElement>, nodes: Vec<StructureNode>) -> String {
        String::from_utf8_lossy(&tagged_pdf_bytes(elements, nodes)).into_owned()
    }

    fn tagged_pdf_bytes(elements: Vec<PositionedElement>, nodes: Vec<StructureNode>) -> Vec<u8> {
        let mut layout = LayoutResult::new(
            vec![page_with(elements).into()],
            Vec::new(),
            None,
            Vec::new(),
        );
        layout.structure = Some(DocumentStructure {
            root: StructureId::new(1).expect("non-zero root"),
            nodes,
        });
        write_pdf(&layout)
    }

    fn structure_node(
        value: u32,
        role: StructureRole,
        children: Vec<StructureId>,
    ) -> StructureNode {
        StructureNode {
            id: StructureId::new(value).expect("non-zero structure id"),
            role,
            children,
            alternate_text: None,
        }
    }

    #[test]
    fn tagged_pdf_preserves_heading_and_nested_list_structure() {
        let headings = (2..=7)
            .map(|value| StructureId::new(value).unwrap())
            .collect::<Vec<_>>();
        let list = StructureId::new(8).unwrap();
        let item = StructureId::new(9).unwrap();
        let paragraph = StructureId::new(10).unwrap();
        let nested_list = StructureId::new(11).unwrap();
        let nested_item = StructureId::new(12).unwrap();
        let nested_paragraph = StructureId::new(13).unwrap();
        let mut elements = headings
            .iter()
            .copied()
            .map(|structure| PositionedElement::MarkedContent {
                structure: Some(structure),
                children: vec![alpha_rect(1.0)],
            })
            .collect::<Vec<_>>();
        elements.extend([paragraph, nested_paragraph].map(|structure| {
            PositionedElement::MarkedContent {
                structure: Some(structure),
                children: vec![alpha_rect(1.0)],
            }
        }));
        let mut root_children = headings.clone();
        root_children.push(list);
        let pdf = tagged_pdf(
            elements,
            vec![
                structure_node(1, StructureRole::Document, root_children),
                structure_node(2, StructureRole::Heading(1), Vec::new()),
                structure_node(3, StructureRole::Heading(2), Vec::new()),
                structure_node(4, StructureRole::Heading(3), Vec::new()),
                structure_node(5, StructureRole::Heading(4), Vec::new()),
                structure_node(6, StructureRole::Heading(5), Vec::new()),
                structure_node(7, StructureRole::Heading(6), Vec::new()),
                structure_node(8, StructureRole::List, vec![item]),
                structure_node(9, StructureRole::ListItem, vec![paragraph, nested_list]),
                structure_node(10, StructureRole::Paragraph, Vec::new()),
                structure_node(11, StructureRole::List, vec![nested_item]),
                structure_node(12, StructureRole::ListItem, vec![nested_paragraph]),
                structure_node(13, StructureRole::Paragraph, Vec::new()),
            ],
        );

        assert!(pdf.contains("/StructTreeRoot"), "{pdf}");
        assert!(pdf.contains("/ParentTree"), "{pdf}");
        for level in 1..=6 {
            assert!(pdf.contains(&format!("/S /H{level}")), "{pdf}");
        }
        assert_eq!(pdf.matches("/S /L\n").count(), 2, "{pdf}");
        assert!(pdf.contains("/S /LI"), "{pdf}");
        assert!(pdf.contains("/StructParents 0"), "{pdf}");
    }

    #[test]
    fn tagged_pdf_marks_table_headers_and_cells() {
        let table = StructureId::new(2).unwrap();
        let row = StructureId::new(3).unwrap();
        let header = StructureId::new(4).unwrap();
        let data = StructureId::new(5).unwrap();
        let pdf = tagged_pdf(
            vec![
                PositionedElement::MarkedContent {
                    structure: Some(header),
                    children: vec![alpha_rect(1.0)],
                },
                PositionedElement::MarkedContent {
                    structure: Some(data),
                    children: vec![alpha_rect(1.0)],
                },
            ],
            vec![
                structure_node(1, StructureRole::Document, vec![table]),
                structure_node(2, StructureRole::Table, vec![row]),
                structure_node(3, StructureRole::TableRow, vec![header, data]),
                structure_node(4, StructureRole::TableHeaderCell, Vec::new()),
                structure_node(5, StructureRole::TableCell, Vec::new()),
            ],
        );

        assert!(pdf.contains("/S /Table"), "{pdf}");
        assert!(pdf.contains("/S /TR"), "{pdf}");
        assert!(pdf.contains("/S /TH"), "{pdf}");
        assert!(pdf.contains("/S /TD"), "{pdf}");
        assert!(pdf.contains("/O /Table"), "{pdf}");
        assert!(pdf.contains("/Scope /Column"), "{pdf}");
    }

    #[test]
    fn tagged_pdf_carries_figure_alternate_text() {
        let figure = StructureId::new(2).unwrap();
        let mut figure_node = structure_node(2, StructureRole::Figure, Vec::new());
        figure_node.alternate_text = Some("A chart of quarterly revenue".to_owned());
        let pdf = tagged_pdf(
            vec![
                PositionedElement::MarkedContent {
                    structure: Some(figure),
                    children: vec![alpha_rect(1.0)],
                },
                PositionedElement::MarkedContent {
                    structure: None,
                    children: vec![alpha_rect(1.0)],
                },
            ],
            vec![
                structure_node(1, StructureRole::Document, vec![figure]),
                figure_node,
            ],
        );

        assert!(pdf.contains("/S /Figure"), "{pdf}");
        assert!(pdf.contains("A chart of quarterly revenue"), "{pdf}");
        assert!(pdf.contains("/MarkInfo <<\n    /Marked true"), "{pdf}");
        assert!(pdf.contains("/Lang (und)"), "{pdf}");
        assert!(pdf.contains("pdfuaid:part"), "{pdf}");
        let artifact = content_for(vec![PositionedElement::MarkedContent {
            structure: None,
            children: vec![alpha_rect(1.0)],
        }]);
        assert!(artifact.contains("/Artifact BMC"), "{artifact}");
    }

    #[test]
    fn tagged_pdf_with_notdef_does_not_claim_pdfua() {
        let paragraph = StructureId::new(2).unwrap();
        let text = PositionedElement::Text(GlyphRun {
            origin: Point { x: 10.0, y: 10.0 },
            font_id: FontId(1),
            font_size: 12.0,
            glyph_ids: vec![0],
            advances: vec![6.0],
            text: "missing".to_owned(),
            source: None,
            color: Color::BLACK,
            bold: false,
            italic: false,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
            tab_aligned: None,
            horizontal_scale: None,
        });
        let mut layout = LayoutResult::new(
            vec![
                page_with(vec![PositionedElement::MarkedContent {
                    structure: Some(paragraph),
                    children: vec![text],
                }])
                .into(),
            ],
            Vec::new(),
            None,
            Vec::new(),
        );
        layout.structure = Some(DocumentStructure {
            root: StructureId::new(1).unwrap(),
            nodes: vec![
                structure_node(1, StructureRole::Document, vec![paragraph]),
                structure_node(2, StructureRole::Paragraph, Vec::new()),
            ],
        });
        assert!(matches!(
            crate::render_to_pdf_checked(&layout),
            Err(crate::PdfError::MissingEmbeddedFont { font_id: 1 })
        ));
        let font_bytes = include_bytes!("../../oxml-layout/fonts/Carlito-Regular.ttf");
        let face = ttf_parser::Face::parse(font_bytes, 0).expect("valid licensed Carlito fixture");
        assert!(
            face.number_of_glyphs() > 0,
            "glyph zero must exist as .notdef"
        );
        layout.fonts.push(FontData {
            id: FontId(1),
            family: "Carlito".to_owned(),
            data: Arc::from(font_bytes.as_slice()),
            face_index: 0,
            bold: false,
            italic: false,
            variations: Vec::new(),
            synthetic_bold: false,
            synthetic_italic: false,
        });
        let bytes =
            crate::render_to_pdf_checked(&layout).expect("valid font must isolate .notdef tagging");
        assert!(bytes.starts_with(b"%PDF"));
        let pdf = String::from_utf8_lossy(&bytes);

        assert!(pdf.contains("/StructTreeRoot"), "{pdf}");
        assert!(!pdf.contains("pdfuaid:part"), "{pdf}");
        assert!(!pdf.contains("/Type /Metadata"), "{pdf}");
    }

    #[test]
    fn rejected_structure_graph_emits_no_orphan_mcid() {
        let root = StructureId::new(1).unwrap();
        let paragraph = StructureId::new(2).unwrap();
        let elements = vec![PositionedElement::MarkedContent {
            structure: Some(paragraph),
            children: vec![alpha_rect(1.0)],
        }];
        let pdf = tagged_pdf(
            elements.clone(),
            vec![
                structure_node(1, StructureRole::Document, vec![paragraph]),
                structure_node(2, StructureRole::Paragraph, vec![root]),
            ],
        );
        let content = content_for(elements);

        assert!(!pdf.contains("/StructTreeRoot"), "{pdf}");
        assert!(!content.contains("/MCID"), "{content}");
        assert!(!content.contains("BDC"), "{content}");
    }

    #[test]
    fn untagged_metadata_without_title_keeps_the_existing_info_shape() {
        let mut layout = LayoutResult::new(
            vec![page_with(vec![alpha_rect(1.0)]).into()],
            Vec::new(),
            Some(oxml_layout::DocumentMetadata {
                author: Some("An author".to_owned()),
                ..oxml_layout::DocumentMetadata::default()
            }),
            Vec::new(),
        );
        layout.structure = None;
        let pdf = String::from_utf8_lossy(&write_pdf(&layout)).into_owned();

        assert!(pdf.contains("/Author (An author)"), "{pdf}");
        assert!(pdf.contains("/Producer (rdocx-pdf)"), "{pdf}");
        assert!(!pdf.contains("/Title"), "{pdf}");
        assert!(!pdf.contains("/StructTreeRoot"), "{pdf}");
    }

    #[test]
    #[ignore = "requires pinned veraPDF 1.30.2"]
    fn pdfa_2b_and_3b_pass_verapdf() {
        let verapdf =
            std::env::var_os("VERAPDF_BIN").expect("VERAPDF_BIN must point to veraPDF 1.30.2");
        let version = std::process::Command::new(&verapdf)
            .arg("--version")
            .output()
            .expect("veraPDF version command runs");
        let version_text = String::from_utf8_lossy(&version.stdout);
        assert!(version.status.success(), "{version_text}");
        assert!(version_text.contains("veraPDF 1.30.2"), "{version_text}");

        let paragraph = StructureId::new(2).expect("non-zero paragraph");
        let (family, font_bytes) = oxml_layout::bundled_fonts::bundled_font_data()[0];
        let face = ttf_parser::Face::parse(font_bytes, 0).expect("parse bundled oracle font");
        let glyph_id = face
            .glyph_index('A')
            .expect("bundled oracle font contains A")
            .0;
        let mut layout = LayoutResult::new(
            vec![
                page_with(vec![PositionedElement::MarkedContent {
                    structure: Some(paragraph),
                    children: vec![PositionedElement::Text(GlyphRun {
                        origin: Point { x: 72.0, y: 72.0 },
                        font_id: FontId(1),
                        font_size: 12.0,
                        glyph_ids: vec![glyph_id],
                        advances: vec![8.0],
                        text: "A".to_owned(),
                        source: None,
                        color: Color::BLACK,
                        bold: false,
                        italic: false,
                        field_kind: None,
                        field_source: None,
                        note: None,
                        note_reference_source: None,
                        tab_aligned: None,
                        horizontal_scale: None,
                    })],
                }])
                .into(),
            ],
            vec![FontData {
                id: FontId(1),
                family: family.to_owned(),
                data: Arc::from(font_bytes),
                face_index: 0,
                bold: false,
                italic: false,
                variations: vec![],
                synthetic_bold: false,
                synthetic_italic: false,
            }],
            None,
            Vec::new(),
        );
        layout.structure = Some(DocumentStructure {
            root: StructureId::new(1).expect("non-zero root"),
            nodes: vec![
                structure_node(1, StructureRole::Document, vec![paragraph]),
                structure_node(2, StructureRole::Paragraph, Vec::new()),
            ],
        });
        for (profile, flavour) in [
            (PdfConformance::PdfA2b, "2b"),
            (PdfConformance::PdfA3b, "3b"),
        ] {
            let pdf = crate::render_to_pdf_with_options(&layout, crate::PdfOptions::new(profile))
                .expect("render archival oracle fixture");
            let path = std::env::temp_dir().join(format!(
                "rdocx-f174-verapdf-{flavour}-{}.pdf",
                std::process::id()
            ));
            std::fs::write(&path, pdf).expect("write deterministic oracle fixture");
            for validation in [flavour, "ua1"] {
                let report = std::process::Command::new(&verapdf)
                    .args(["--format", "text", "--flavour", validation, "--verbose"])
                    .arg(&path)
                    .output()
                    .expect("veraPDF command runs");
                let stdout = String::from_utf8_lossy(&report.stdout);
                let stderr = String::from_utf8_lossy(&report.stderr);
                assert!(report.status.success(), "{stdout}\n{stderr}");
                assert!(
                    stdout.contains("PASS") && stdout.contains(validation),
                    "{stdout}"
                );
            }
            std::fs::remove_file(&path).expect("remove oracle fixture");
        }

        let link_layout = LayoutResult::new(
            vec![
                page_with(vec![PositionedElement::LinkAnnotation {
                    rect: Rect {
                        x: 72.0,
                        y: 72.0,
                        width: 72.0,
                        height: 12.0,
                    },
                    url: "https://example.com".to_owned(),
                }])
                .into(),
            ],
            Vec::new(),
            None,
            Vec::new(),
        );
        for (profile, flavour) in [
            (PdfConformance::PdfA2b, "2b"),
            (PdfConformance::PdfA3b, "3b"),
        ] {
            let pdf =
                crate::render_to_pdf_with_options(&link_layout, crate::PdfOptions::new(profile))
                    .expect("render archival link fixture");
            let path = std::env::temp_dir().join(format!(
                "rdocx-f174-verapdf-link-{flavour}-{}.pdf",
                std::process::id()
            ));
            std::fs::write(&path, pdf).expect("write archival link fixture");
            let report = std::process::Command::new(&verapdf)
                .args(["--format", "text", "--flavour", flavour, "--verbose"])
                .arg(&path)
                .output()
                .expect("veraPDF link command runs");
            std::fs::remove_file(&path).expect("remove archival link fixture");
            let stdout = String::from_utf8_lossy(&report.stdout);
            let stderr = String::from_utf8_lossy(&report.stderr);
            assert!(report.status.success(), "{stdout}\n{stderr}");
            assert!(
                stdout.contains("PASS") && stdout.contains(flavour),
                "{stdout}"
            );
        }
    }

    #[test]
    fn same_alpha_reuses_one_extgstate() {
        let pdf = pdf_for(vec![alpha_rect(0.5), alpha_rect(0.5)]);

        assert!(pdf.contains("/ExtGState"), "{pdf}");
        assert_eq!(pdf.matches("/CA 0.5").count(), 1, "{pdf}");
        assert_eq!(pdf.matches("/ca 0.5").count(), 1, "{pdf}");
    }

    #[test]
    fn distinct_alpha_values_create_distinct_states() {
        let pdf = pdf_for(vec![alpha_rect(0.5), alpha_rect(0.25)]);

        assert_eq!(pdf.matches("/CA ").count(), 2, "{pdf}");
        assert_eq!(pdf.matches("/ca ").count(), 2, "{pdf}");
    }

    #[test]
    fn opaque_elements_emit_no_alpha_state() {
        let pdf = pdf_for(vec![alpha_rect(1.0)]);

        assert!(!pdf.contains("/ExtGState"), "{pdf}");
        assert!(!pdf.contains("/CA "), "{pdf}");
        assert!(!pdf.contains("/ca "), "{pdf}");
    }

    #[test]
    fn alpha_state_sets_fill_and_stroke_constants() {
        let content = content_for(vec![alpha_rect(0.5)]);
        let pdf = pdf_for(vec![alpha_rect(0.5)]);

        assert!(content.contains("/GS0 gs"), "{content}");
        assert!(pdf.contains("/CA 0.5"), "{pdf}");
        assert!(pdf.contains("/ca 0.5"), "{pdf}");
    }

    #[test]
    fn solid_path_alpha_uses_shared_registry() {
        let half_black = Color {
            r: 0.0,
            g: 0.0,
            b: 0.0,
            a: 0.5,
        };
        let path = path_element(
            FillRule::NonZero,
            Some(Paint::Solid(half_black)),
            Some(Stroke {
                paint: Paint::Solid(half_black),
                ..solid_stroke()
            }),
        );
        let content = content_for(vec![alpha_rect(0.5), path]);
        let pdf = pdf_for(vec![
            alpha_rect(0.5),
            path_element(
                FillRule::NonZero,
                Some(Paint::Solid(half_black)),
                Some(Stroke {
                    paint: Paint::Solid(half_black),
                    ..solid_stroke()
                }),
            ),
        ]);

        assert_eq!(pdf.matches("/CA 0.5").count(), 1, "{pdf}");
        assert_eq!(content.matches("/GS0 gs").count(), 2, "{content}");
        assert!(has_operator(&content, "B"), "{content}");
    }

    #[test]
    fn different_fill_and_stroke_alpha_repeat_path_geometry() {
        let fill = Color {
            r: 0.0,
            g: 0.0,
            b: 0.0,
            a: 0.25,
        };
        let stroke = Color { a: 0.5, ..fill };
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Solid(fill)),
            Some(Stroke {
                paint: Paint::Solid(stroke),
                ..solid_stroke()
            }),
        )]);

        assert_eq!(content.matches("10 20 m").count(), 2, "{content}");
        assert!(has_operator(&content, "f"), "{content}");
        assert!(has_operator(&content, "S"), "{content}");
        assert!(!has_operator(&content, "B"), "{content}");
    }

    #[test]
    fn opaque_stroke_restores_after_transparent_fill() {
        let fill = Color {
            r: 0.0,
            g: 0.0,
            b: 0.0,
            a: 0.25,
        };
        let content = content_for(vec![path_element(
            FillRule::NonZero,
            Some(Paint::Solid(fill)),
            Some(Stroke {
                paint: Paint::Solid(Color::BLACK),
                ..solid_stroke()
            }),
        )]);

        assert_eq!(content.matches("/GS0 gs").count(), 1, "{content}");
        assert_eq!(content.lines().filter(|line| *line == "q").count(), 4);
        assert_eq!(content.lines().filter(|line| *line == "Q").count(), 4);
    }

    fn group(transform: Transform, children: Vec<PositionedElement>) -> PositionedElement {
        PositionedElement::Group(GroupElement {
            transform,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children,
        })
    }

    #[test]
    fn three_deep_groups_balance_graphics_state() {
        let content = content_for(vec![group(
            Transform::IDENTITY,
            vec![group(
                Transform::IDENTITY,
                vec![group(Transform::IDENTITY, vec![alpha_rect(1.0)])],
            )],
        )]);

        assert_eq!(
            content.lines().filter(|line| *line == "q").count(),
            content.lines().filter(|line| *line == "Q").count(),
            "{content}"
        );
        assert_eq!(content.lines().filter(|line| *line == "q").count(), 5);
    }

    #[test]
    fn group_emits_transform_before_children() {
        let transform = Transform {
            a: 1.0,
            b: 2.0,
            c: 3.0,
            d: 4.0,
            e: 5.0,
            f: 6.0,
        };
        let content = content_for(vec![group(transform, vec![alpha_rect(1.0)])]);

        let matrix = content.find("1 2 3 4 5 6 cm").expect("group matrix");
        let child = content.find("0 0 10 10 re").expect("child rectangle");
        assert!(matrix < child, "{content}");
    }

    #[test]
    fn group_clip_uses_declared_fill_rule() {
        let mut nonzero = match group(Transform::IDENTITY, Vec::new()) {
            PositionedElement::Group(group) => group,
            _ => unreachable!(),
        };
        nonzero.clip = Some(Path::rect(Rect {
            x: 0.0,
            y: 0.0,
            width: 10.0,
            height: 10.0,
        }));
        let mut even_odd = nonzero.clone();
        even_odd.clip.as_mut().expect("clip").fill_rule = FillRule::EvenOdd;
        let content = content_for(vec![
            PositionedElement::Group(nonzero),
            PositionedElement::Group(even_odd),
        ]);

        assert!(content.contains("W\nn"), "{content}");
        assert!(content.contains("W*\nn"), "{content}");
    }

    #[test]
    fn group_opacity_uses_registered_graphics_state() {
        let mut transparent = match group(Transform::IDENTITY, vec![alpha_rect(1.0)]) {
            PositionedElement::Group(group) => group,
            _ => unreachable!(),
        };
        transparent.opacity = 0.5;
        let content = content_for(vec![PositionedElement::Group(transparent)]);

        let alpha = content.find("/GS0 gs").expect("group opacity state");
        let child = content.find("0 0 10 10 re").expect("child rectangle");
        assert!(alpha < child, "{content}");
    }

    #[test]
    fn group_outer_shadow_emits_soft_masked_xobject_before_children() {
        let plain = group(Transform::IDENTITY, vec![alpha_rect(1.0)]);
        let mut with_effect = match plain.clone() {
            PositionedElement::Group(group) => group,
            _ => unreachable!(),
        };
        with_effect.effects.push(Effect::OuterShadow {
            dx: 2.0,
            dy: 3.0,
            blur: 2.0,
            color: Color {
                r: 0.0,
                g: 0.0,
                b: 0.0,
                a: 0.5,
            },
        });

        let content = content_for(vec![PositionedElement::Group(with_effect.clone())]);
        let shadow_do = content
            .find("/ImS0_0 Do")
            .expect("outer shadow XObject must be drawn in PDF stream");
        let child_rect = content
            .find("0 0 10 10 re")
            .expect("child rectangle must still be drawn");
        assert!(
            shadow_do < child_rect,
            "outer shadow XObject must render underneath group children: {content}"
        );

        let scene = oxml_layout::LayoutResult::new(
            vec![std::sync::Arc::new(page_with(vec![
                PositionedElement::Group(with_effect),
            ]))],
            vec![],
            None,
            vec![],
        );
        let pdf = write_pdf(&scene);
        let text = String::from_utf8_lossy(&pdf);
        assert!(
            text.contains("/ImS0_0 "),
            "page /XObject dictionary must register shadow XObject"
        );
        assert!(
            text.contains("/SMask "),
            "outer shadow XObject must carry an alpha /SMask"
        );

        let mut gaussian_group = match plain {
            PositionedElement::Group(group) => group,
            _ => unreachable!(),
        };
        gaussian_group.effects.push(Effect::GaussianRectShadow {
            bounds: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            dx: 2.0,
            dy: 3.0,
            blur: 2.0,
            color: Color {
                r: 0.0,
                g: 0.0,
                b: 0.0,
                a: 0.4,
            },
            rotate_with_shape: false,
        });
        let gaussian_content = content_for(vec![PositionedElement::Group(gaussian_group.clone())]);
        let g_do = gaussian_content
            .find("/ImS0_0 Do")
            .expect("gaussian rect shadow XObject must be drawn");
        let g_rect = gaussian_content
            .find("0 0 10 10 re")
            .expect("child rectangle must still be drawn");
        assert!(
            g_do < g_rect,
            "gaussian rect shadow must render underneath group children: {gaussian_content}"
        );
        let g_scene = oxml_layout::LayoutResult::new(
            vec![std::sync::Arc::new(page_with(vec![
                PositionedElement::Group(gaussian_group),
            ]))],
            vec![],
            None,
            vec![],
        );
        let g_pdf = write_pdf(&g_scene);
        let g_text = String::from_utf8_lossy(&g_pdf);
        assert!(g_text.contains("/ImS0_0 "), "{g_text}");
        assert!(g_text.contains("/SMask "), "{g_text}");

        // D1: GaussianRectShadow with rotate_with_shape=false on a 90-deg rotated group keeps
        // slide-axis offset (dx=0, dy=+4 -> local (+4, 0) so M*(+4, 0) = (0, +4)).
        let rotated_gaussian = GroupElement {
            transform: Transform::rotate_about(90.0, 50.0, 50.0),
            clip: None,
            opacity: 1.0,
            effects: vec![Effect::GaussianRectShadow {
                bounds: Rect {
                    x: 40.0,
                    y: 40.0,
                    width: 20.0,
                    height: 20.0,
                },
                dx: 0.0,
                dy: 4.0,
                blur: 0.0,
                color: Color {
                    r: 0.0,
                    g: 0.0,
                    b: 0.0,
                    a: 0.5,
                },
                rotate_with_shape: false,
            }],
            children: vec![alpha_rect(1.0)],
        };
        let (rot_rect, _) = crate::raster::render_group_shadow_for_pdf(
            &rotated_gaussian,
            &[],
            rotated_gaussian.transform,
        )
        .expect("rotated gaussian shadow");
        let world_center = rotated_gaussian.transform.apply(Point {
            x: rot_rect.x + rot_rect.width * 0.5,
            y: rot_rect.y + rot_rect.height * 0.5,
        });
        assert!(
            (world_center.x - 50.0).abs() < 1.0 && (world_center.y - 54.0).abs() < 1.0,
            "rotate_with_shape=false must keep slide-axis +Y offset after 90-deg rotation: world_center={world_center:?}, local_rect={rot_rect:?}"
        );

        // N3: zero-opacity group emits no shadow XObject.
        let mut hidden_shadow = match group(Transform::IDENTITY, vec![alpha_rect(1.0)]) {
            PositionedElement::Group(g) => g,
            _ => unreachable!(),
        };
        hidden_shadow.opacity = 0.0;
        hidden_shadow.effects.push(Effect::OuterShadow {
            dx: 2.0,
            dy: 3.0,
            blur: 2.0,
            color: Color {
                r: 0.0,
                g: 0.0,
                b: 0.0,
                a: 0.5,
            },
        });
        assert!(
            crate::raster::render_group_shadow_for_pdf(
                &hidden_shadow,
                &[],
                hidden_shadow.transform
            )
            .is_none(),
            "zero-opacity group must not rasterize or embed a shadow XObject"
        );
    }

    #[test]
    fn grouped_text_is_included_in_font_subsetting() {
        let font_id = FontId(42);
        let text = PositionedElement::Text(GlyphRun {
            origin: Point { x: 0.0, y: 0.0 },
            font_id,
            font_size: 12.0,
            glyph_ids: vec![7],
            advances: vec![6.0],
            text: "A".to_owned(),
            source: None,
            color: Color::BLACK,
            bold: false,
            italic: false,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
            tab_aligned: None,
            horizontal_scale: None,
        });
        let layout = LayoutResult::new(
            vec![page_with(vec![group(Transform::IDENTITY, vec![text])]).into()],
            Vec::new(),
            None,
            Vec::new(),
        );

        assert!(font::collect_glyph_usage(&layout).contains_key(&font_id));
    }

    /// Pages 0 to 2 are direct with PNG A twice, page 3 nests A in a Group
    /// and page 4 is direct with A once. Every occurrence shares one source.
    fn fx301_repeated_image_layout() -> (LayoutResult, Arc<[u8]>) {
        use crate::tests::fx305_rgba_png;
        let png: Arc<[u8]> = fx305_rgba_png(6, 5, 41).into();
        let image = |x: f64| PositionedElement::Image {
            rect: Rect {
                x,
                y: 40.0,
                width: 30.0,
                height: 20.0,
            },
            data: Arc::clone(&png),
            content_type: "image/png".to_owned(),
            media_id: MediaId::from_bytes(&png),
        };
        let pages = vec![
            vec![image(5.0), image(60.0)],
            vec![image(5.0), image(60.0)],
            vec![image(5.0), image(60.0)],
            vec![PositionedElement::Group(oxml_layout::GroupElement {
                transform: Transform::IDENTITY,
                clip: None,
                opacity: 1.0,
                effects: vec![],
                children: vec![image(10.0)],
            })],
            vec![image(5.0)],
        ];
        let layout = LayoutResult::new(
            pages
                .into_iter()
                .enumerate()
                .map(|(index, elements)| PageFrame::new(index + 1, 200.0, 150.0, elements).into())
                .collect(),
            vec![],
            None,
            vec![],
        );
        (layout, png)
    }

    fn fx301_pdf_fnv(bytes: &[u8]) -> u64 {
        bytes.iter().fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
            (hash ^ u64::from(*byte)).wrapping_mul(0x0000_0100_0000_01b3)
        })
    }

    /// The F-X306-alone render of this fixture at cfcdd9eb, before it
    /// composed with F-X301, in every mode. F-X301 alone gave
    /// 12577948115270441739, one XObject and soft mask per occurrence.
    const FX301_REPEATED_IMAGE_PDF_DIGEST: u64 = 12420348219406111857;

    #[test]
    fn fx301_decoded_images_share_records_keep_occurrence_objects() {
        use crate::tests::{fx305_expect_parallel, fx305_run, fx306_pages};
        use crate::{Fx305Probe, render_to_pdf_checked};
        let (layout, png) = fx301_repeated_image_layout();
        let decodes = |probe: &Fx305Probe| {
            probe
                .state
                .lock()
                .unwrap()
                .completed
                .iter()
                .filter(|(stage, _, _)| *stage == "image-decode")
                .count()
        };
        // Each page's content as the integrated F-X301 writer drew it.
        let pair = |page: usize| {
            format!(
                "q\n1 0 0 -1 0 150 cm\nq\n30 0 0 -20 5 60 cm\n/Im{page}_0 Do\nQ\nq\n30 0 0 -20 60 60 cm\n/Im{page}_1 Do\nQ\nQ"
            )
        };
        let contents = vec![
            pair(0),
            pair(1),
            pair(2),
            "q\n1 0 0 -1 0 150 cm\nq\n1 0 0 1 0 0 cm\nq\n30 0 0 -20 10 60 cm\n/Im3_0 Do\nQ\nQ\nQ"
                .to_owned(),
            "q\n1 0 0 -1 0 150 cm\nq\n30 0 0 -20 5 60 cm\n/Im4_0 Do\nQ\nQ".to_owned(),
        ];
        let parallel = fx305_expect_parallel();
        let mut outputs = Vec::new();
        // With the window on, the three page pairs each decode both members,
        // and page 3 and page 4 resolve the published identity first.
        for (name, probe, expected_decodes) in [
            (
                "window off",
                Fx305Probe {
                    force_sequential: true,
                    ..Fx305Probe::default()
                },
                1,
            ),
            (
                "default",
                Fx305Probe::default(),
                if parallel { 6 } else { 1 },
            ),
            (
                "fail spawn",
                Fx305Probe {
                    fail_spawn: true,
                    ..Fx305Probe::default()
                },
                1,
            ),
        ] {
            let (pdf, probe) = fx305_run(probe, || render_to_pdf_checked(&layout).unwrap());
            // Every occurrence keeps its own name and paint and maps to the
            // one A XObject and its one soft mask.
            let text = String::from_utf8_lossy(&pdf);
            for image in [
                "/Im0_0 ", "/Im0_1 ", "/Im1_0 ", "/Im1_1 ", "/Im2_0 ", "/Im2_1 ", "/Im3_0 ",
                "/Im4_0 ",
            ] {
                assert!(text.contains(image), "{name}: missing {image}");
            }
            assert_eq!(text.matches("/SMask ").count(), 1, "{name}");
            assert_eq!(text.matches("/Subtype /Image").count(), 2, "{name}");
            let (pages, colour, masks, raw, predictor) = fx306_image_structure(&pdf);
            assert_eq!((colour, masks, raw, predictor), (1, 1, 2, 0), "{name}");
            let owners = pages.iter().flatten().map(|(_, reference)| *reference);
            assert_eq!(owners.collect::<BTreeSet<_>>().len(), 1, "{name}");
            let drawn = fx306_pages(&pdf)
                .into_iter()
                .map(|(content, _)| content)
                .collect::<Vec<_>>();
            assert_eq!(drawn, contents, "{name}");
            assert_eq!(
                fx301_pdf_fnv(&pdf),
                FX301_REPEATED_IMAGE_PDF_DIGEST,
                "{name}"
            );
            outputs.push(pdf);
            assert_eq!(decodes(&probe), expected_decodes, "{name}");
        }
        assert!(outputs.iter().all(|pdf| *pdf == outputs[0]));
        // The identity keys dropped before return, the layout keeps its own
        // source edges.
        assert_eq!(Arc::strong_count(&png), 9);
    }

    #[test]
    fn grouped_image_registers_and_uses_xobject() {
        let png = tiny_skia::Pixmap::new(1, 1)
            .expect("one-pixel pixmap")
            .encode_png()
            .expect("encode fixture");
        let image = PositionedElement::Image {
            rect: Rect {
                x: 1.0,
                y: 2.0,
                width: 3.0,
                height: 4.0,
            },
            data: png.into(),
            content_type: "image/png".to_owned(),
            media_id: MediaId(9),
        };
        let pdf = pdf_for(vec![group(Transform::IDENTITY, vec![image])]);

        assert!(pdf.contains("/Subtype /Image"), "{pdf}");
        assert!(pdf.contains("/Im0_0"), "{pdf}");
    }

    #[test]
    fn grouped_link_emits_transformed_annotation() {
        let transform = Transform {
            e: 10.0,
            f: 20.0,
            ..Transform::IDENTITY
        };
        let link = PositionedElement::LinkAnnotation {
            rect: Rect {
                x: 1.0,
                y: 2.0,
                width: 3.0,
                height: 4.0,
            },
            url: "https://example.com".to_owned(),
        };
        let pdf = pdf_for(vec![group(transform, vec![link])]);

        assert!(pdf.contains("/Annots ["), "{pdf}");
        assert!(pdf.contains("/Rect [11 766 14 770]"), "{pdf}");
    }

    #[test]
    fn nested_leaf_ordinals_match_content_order() {
        let png = tiny_skia::Pixmap::new(1, 1)
            .expect("one-pixel pixmap")
            .encode_png()
            .expect("encode fixture");
        let image = PositionedElement::Image {
            rect: Rect {
                x: 1.0,
                y: 2.0,
                width: 3.0,
                height: 4.0,
            },
            data: png.into(),
            content_type: "image/png".to_owned(),
            media_id: MediaId(10),
        };
        let elements = vec![alpha_rect(1.0), group(Transform::IDENTITY, vec![image])];
        let pdf = pdf_for(elements.clone());
        let page = page_with(elements);
        let image_map = HashMap::from([((0, 1), 0)]);
        let mut next_ref = 100;
        let page = Arc::new(page);
        let alpha_states = AlphaStates::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let gradients = GradientRegistry::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let content = String::from_utf8(build_page_content(
            0,
            &page,
            PageContentResources {
                prepared_fonts: &BTreeMap::new(),
                font_names: &BTreeMap::new(),
                image_map: &image_map,
                shadow_map: &HashMap::new(),
                alpha_states: &alpha_states,
                gradients: &gradients,
                structure: None,
            },
        ))
        .expect("PDF content operators are ASCII");

        assert!(pdf.contains("/Im0_1"), "{pdf}");
        assert!(content.contains("/Im0_1 Do"), "{content}");
    }

    #[test]
    fn top_level_collection_output_remains_stable() {
        let link = PositionedElement::LinkAnnotation {
            rect: Rect {
                x: 72.0,
                y: 100.0,
                width: 100.0,
                height: 15.0,
            },
            url: "https://example.com".to_owned(),
        };
        let pdf = pdf_for(vec![link]);

        assert!(pdf.contains("/Rect [72 677 172 692]"), "{pdf}");
        assert_eq!(pdf.matches("/Subtype /Link").count(), 1, "{pdf}");
    }

    fn page_with_background(background: Paint) -> PageFrame {
        let mut page = page_with(vec![alpha_rect(1.0)]);
        page.background = Some(background);
        page
    }

    fn radial_gradient() -> Paint {
        Paint::Radial {
            center: Point { x: 50.0, y: 50.0 },
            radius: 40.0,
            focal: Point { x: 50.0, y: 50.0 },
            stops: gradient_stops(),
            extend: (false, false),
        }
    }

    #[test]
    fn solid_page_background_fills_the_page_before_its_content() {
        let red = Color {
            r: 1.0,
            g: 0.0,
            b: 0.0,
            a: 1.0,
        };
        let content = content_for_page(page_with_background(Paint::Solid(red)), None);

        assert!(
            content.starts_with("q\n1 0 0 -1 0 792 cm\nq\n1 0 0 rg\n0 0 612 792 re\nf\nQ\n"),
            "{content}"
        );
        let background = content
            .find("0 0 612 792 re")
            .expect("background rectangle");
        let child = content.find("0 0 10 10 re").expect("child rectangle");
        assert!(background < child, "{content}");
    }

    #[test]
    fn gradient_page_background_fills_the_page_with_its_pattern_first() {
        for (background, shading) in [
            (linear_gradient(), "/ShadingType 2"),
            (radial_gradient(), "/ShadingType 3"),
        ] {
            let content = content_for_page(page_with_background(background.clone()), None);
            assert!(
                content.starts_with(
                    "q\n1 0 0 -1 0 792 cm\nq\n/Pattern cs\n/P0 scn\n0 0 612 792 re\nf\nQ\n"
                ),
                "{content}"
            );

            let layout = LayoutResult::new(
                vec![page_with_background(background).into()],
                Vec::new(),
                None,
                Vec::new(),
            );
            let pdf = String::from_utf8_lossy(&write_pdf(&layout)).into_owned();
            assert!(pdf.contains("/Pattern <<\n      /P0"), "{pdf}");
            assert!(pdf.contains("/Matrix [1 0 0 -1 0 792]"), "{pdf}");
            assert!(pdf.contains(shading), "{pdf}");
        }
    }

    #[test]
    fn translucent_page_background_selects_a_registered_alpha_state() {
        let background = Paint::Solid(Color {
            r: 0.0,
            g: 0.0,
            b: 1.0,
            a: 0.5,
        });
        let content = content_for_page(page_with_background(background.clone()), None);
        assert!(
            content.starts_with("q\n1 0 0 -1 0 792 cm\nq\n0 0 1 rg\n/GS0 gs\n0 0 612 792 re"),
            "{content}"
        );

        let layout = LayoutResult::new(
            vec![page_with_background(background).into()],
            Vec::new(),
            None,
            Vec::new(),
        );
        let pdf = String::from_utf8_lossy(&write_pdf(&layout)).into_owned();
        assert!(pdf.contains("/GS0"), "{pdf}");
        assert!(pdf.contains("/ca 0.5"), "{pdf}");
    }

    #[test]
    fn tile_page_background_leaves_the_content_unchanged() {
        let tile = Paint::Tile {
            image: MediaId(1),
            tile: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            transform: Transform::IDENTITY,
        };

        assert_eq!(
            content_for_page(page_with_background(tile), None),
            content_for(vec![alpha_rect(1.0)])
        );
    }

    #[test]
    fn tagged_page_background_is_an_artifact() {
        let paragraph = StructureId::new(2).unwrap();
        let mut page = page_with(vec![PositionedElement::MarkedContent {
            structure: Some(paragraph),
            children: vec![alpha_rect(1.0)],
        }]);
        page.background = Some(Paint::Solid(Color::WHITE));
        let structure = DocumentStructure {
            root: StructureId::new(1).unwrap(),
            nodes: vec![
                structure_node(1, StructureRole::Document, vec![paragraph]),
                structure_node(2, StructureRole::Paragraph, Vec::new()),
            ],
        };
        let content = content_for_page(page, Some(&structure));

        assert!(
            content.starts_with(
                "q\n1 0 0 -1 0 792 cm\n/Artifact BMC\nq\n1 1 1 rg\n0 0 612 792 re\nf\nQ\nEMC\n"
            ),
            "{content}"
        );
        assert!(content.contains("/MCID 0"), "{content}");
    }

    #[test]
    fn page_content_uses_one_global_flip() {
        let content = content_for(Vec::new());

        assert_eq!(content.matches("1 0 0 -1 0 792 cm").count(), 1);
        assert!(content.starts_with("q\n1 0 0 -1 0 792 cm\n"));
        assert!(content.ends_with('Q'));
    }

    #[test]
    fn text_and_images_cancel_the_outer_flip() {
        let font_id = FontId(7);
        let mut remapper = subsetter::GlyphRemapper::new();
        remapper.remap(1);
        let prepared = PreparedFont {
            font_data: FontData {
                id: font_id,
                family: "Test".to_owned(),
                data: Vec::new().into(),
                face_index: 0,
                bold: false,
                italic: false,
                variations: vec![],
                synthetic_bold: false,
                synthetic_italic: false,
            },
            subset_bytes: Vec::new(),
            remapper,
            cmap_bytes: Vec::new(),
            widths: vec![(0, 500.0)],
            width_by_new_gid: vec![500.0],
        };
        let elements = vec![
            PositionedElement::Text(GlyphRun {
                origin: Point { x: 30.0, y: 40.0 },
                font_id,
                font_size: 12.0,
                glyph_ids: vec![1],
                advances: vec![6.0],
                text: "A".to_owned(),
                source: None,
                color: Color::BLACK,
                bold: false,
                italic: false,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
                horizontal_scale: None,
            }),
            PositionedElement::Image {
                rect: Rect {
                    x: 50.0,
                    y: 60.0,
                    width: 70.0,
                    height: 80.0,
                },
                data: vec![1].into(),
                content_type: "image/png".to_owned(),
                media_id: MediaId(1),
            },
        ];
        let page = page_with(elements);
        let prepared_fonts = BTreeMap::from([(font_id, prepared)]);
        let font_names = BTreeMap::from([(font_id, "F0".to_owned())]);
        let image_map = HashMap::from([((0, 1), 0)]);
        let mut next_ref = 100;
        let page = Arc::new(page);
        let alpha_states = AlphaStates::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let gradients = GradientRegistry::new(std::slice::from_ref(&page), &mut || {
            let reference = Ref::new(next_ref);
            next_ref += 1;
            reference
        });
        let content = String::from_utf8(build_page_content(
            0,
            &page,
            PageContentResources {
                prepared_fonts: &prepared_fonts,
                font_names: &font_names,
                image_map: &image_map,
                shadow_map: &HashMap::new(),
                alpha_states: &alpha_states,
                gradients: &gradients,
                structure: None,
            },
        ))
        .expect("PDF content operators are ASCII");

        assert!(content.contains("1 0 0 -1 30 40 Tm"));
        assert!(content.contains("70 0 0 -80 50 140 cm"));
    }

    #[test]
    fn lines_and_rectangles_use_top_left_coordinates() {
        let content = content_for(vec![
            PositionedElement::Line {
                start: Point { x: 72.0, y: 73.0 },
                end: Point { x: 540.0, y: 74.0 },
                width: 1.0,
                color: Color::BLACK,
                dash_pattern: None,
            },
            PositionedElement::FilledRect {
                rect: Rect {
                    x: 75.0,
                    y: 101.0,
                    width: 468.0,
                    height: 20.0,
                },
                color: Color::WHITE,
            },
        ]);

        assert!(content.contains("72 73 m"));
        assert!(content.contains("540 74 l"));
        assert!(content.contains("75 101 468 20 re"));
    }

    #[test]
    fn annotations_remain_outside_the_content_transform() {
        let layout = LayoutResult::new(
            vec![
                page_with(vec![PositionedElement::LinkAnnotation {
                    rect: Rect {
                        x: 72.0,
                        y: 100.0,
                        width: 100.0,
                        height: 15.0,
                    },
                    url: "https://example.com".to_owned(),
                }])
                .into(),
            ],
            Vec::new(),
            None,
            Vec::new(),
        );
        let pdf = String::from_utf8_lossy(&write_pdf(&layout)).into_owned();

        assert!(pdf.contains("/Rect [72 677 172 692]"), "{pdf}");
    }
    #[test]
    fn fx205_colour_grid_pdf_has_owned_tiling_colour_and_alpha_resources() {
        let paint = Paint::grid(
            oxml_layout::Rect {
                x: 0.0,
                y: 0.0,
                width: 8.0,
                height: 8.0,
            },
            2,
            1,
            vec![
                Color {
                    r: 1.0,
                    g: 0.0,
                    b: 0.0,
                    a: 1.0,
                },
                Color {
                    r: 0.0,
                    g: 0.0,
                    b: 1.0,
                    a: 0.5,
                },
            ],
        )
        .unwrap();
        let pdf = pdf_for(vec![path_element(FillRule::NonZero, Some(paint), None)]);
        assert!(pdf.contains("/PatternType 1"));
        assert!(pdf.contains("/XStep 8"));
        assert!(pdf.contains("/YStep 8"));
        assert!(pdf.contains("/ca 0.5"));
        assert!(pdf.contains("1 0 0 rg"));
        assert!(pdf.contains("0 0 1 rg"));
        assert!(pdf.contains("/ExtGState"));
    }

    #[test]
    fn linear_opacity_mask_is_ignored_by_pdf_but_checked_conformance_refuses() {
        let plain = group(Transform::IDENTITY, vec![alpha_rect(1.0)]);
        let PositionedElement::Group(mut masked) = plain.clone() else {
            unreachable!()
        };
        masked.effects.push(Effect::LinearOpacityMask {
            bounds: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            start: Point { x: 0.0, y: 0.0 },
            end: Point { x: 10.0, y: 0.0 },
            stops: vec![
                GradientStop {
                    offset: 0.0,
                    color: Color::WHITE,
                },
                GradientStop {
                    offset: 1.0,
                    color: Color {
                        a: 0.0,
                        ..Color::BLACK
                    },
                },
            ],
        });
        assert_eq!(
            content_for(vec![plain]),
            content_for(vec![PositionedElement::Group(masked.clone())])
        );
        let scene = oxml_layout::LayoutResult::new(
            vec![std::sync::Arc::new(page_with(vec![
                PositionedElement::Group(masked),
            ]))],
            vec![],
            None,
            vec![],
        );
        assert!(crate::conformance::preflight(&scene).is_err());
    }
    #[test]
    fn fx281_ltr_spans_keep_own_actual_text_and_text_matrices() {
        let content = content_for_multilingual_runs(vec![
            PositionedElement::MultilingualText(multilingual_run(
                "Alpha",
                0,
                Point { x: 10.0, y: 20.0 },
                None,
            )),
            PositionedElement::MultilingualText(multilingual_run(
                " ",
                1,
                Point { x: 50.0, y: 20.0 },
                None,
            )),
            PositionedElement::MultilingualText(multilingual_run(
                "beta",
                2,
                Point { x: 60.0, y: 20.0 },
                None,
            )),
        ]);
        for text in ["Alpha", " ", "beta"] {
            assert!(
                content.contains(&format!("/ActualText ({text})")),
                "{content}"
            );
        }
        assert!(!content.contains("/ActualText ()"));
        for x in [10, 50, 60] {
            assert!(content.contains(&format!("1 0 0 -1 {x} 20 Tm")));
        }
    }

    #[test]
    fn fx305_error_index_and_atomic_output() {
        use crate::tests::{fx305_expect_parallel, fx305_layout, fx305_panic, fx305_run};
        use crate::{Fx305Probe, render_to_pdf_checked};
        let layout = fx305_layout();
        let (expected, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || render_to_pdf_checked(&layout).unwrap(),
        );
        let (pdf, probe) = fx305_run(Fx305Probe::default(), || {
            render_to_pdf_checked(&layout).unwrap()
        });
        // Leaf indices, skips, XObject and mask allocation and exact bytes
        // precede the decode activation predicate.
        assert!(pdf == expected);
        let text = String::from_utf8_lossy(&pdf);
        for name in [
            "/Im0_4 ", "/Im0_6 ", "/Im0_7 ", "/Im1_2 ", "/Im1_3 ", "/Im2_0 ", "/Im3_2 ",
        ] {
            assert!(text.contains(name), "missing {name}");
        }
        for skipped in ["/Im0_5 ", "/Im0_8 "] {
            assert!(!text.contains(skipped), "{skipped} must stay skipped");
        }
        let decoded = |ordinal: usize, worker: bool| {
            probe
                .state
                .lock()
                .unwrap()
                .completed
                .contains(&("image-decode", ordinal, worker))
        };
        // Direct page 0 pairs leaves 4 with 5 and 6 with 7. Page 2 is nested.
        assert_eq!(decoded(5, true), fx305_expect_parallel());
        assert_eq!(decoded(7, true), fx305_expect_parallel());
        // Page 2 leaf 0 repeats page 0 leaf 4. The nested walker resolves
        // that published identity without a decode job, in every mode.
        assert!(
            !decoded(2 << 16, false),
            "the nested walker resolves page 0 leaf 4's identity without decoding"
        );

        // Whole-frontier selection for pages, compression and decode.
        let cases: [(&str, usize, usize); 3] =
            [("page", 0, 1), ("deflate", 0, 1), ("image-decode", 4, 5)];
        for (stage, earlier, later) in cases {
            for force_sequential in [true, false] {
                let probe = Fx305Probe {
                    force_sequential,
                    panic_job: vec![(stage, later)],
                    panic_consumer: vec![(stage, earlier)],
                    ..Fx305Probe::default()
                };
                let (message, probe) = fx305_panic(probe, || render_to_pdf_checked(&layout));
                assert_eq!(
                    message,
                    Some(format!("fx305 injected consumer panic {stage} {earlier}")),
                    "{stage} sequential={force_sequential}"
                );
                if !force_sequential && fx305_expect_parallel() {
                    assert!(
                        probe
                            .state
                            .lock()
                            .unwrap()
                            .completed
                            .contains(&(stage, later, true)),
                        "the later {stage} job really ran and its panic was dropped"
                    );
                }
                // A later panic alone is raised after the earlier frontier.
                let probe = Fx305Probe {
                    force_sequential,
                    panic_job: vec![(stage, later)],
                    ..Fx305Probe::default()
                };
                let (message, probe) = fx305_panic(probe, || render_to_pdf_checked(&layout));
                assert_eq!(
                    message,
                    Some(format!("fx305 injected job panic {stage} {later}"))
                );
                let state = probe.state.lock().unwrap();
                assert!(state.consumed.contains(&(stage, earlier)));
                assert!(!state.consumed.contains(&(stage, later)));
            }
        }
    }

    #[test]
    fn fx305_group_page_content_stays_on_caller() {
        use crate::tests::{fx305_expect_parallel, fx305_layout, fx305_run};
        use crate::{Fx305Probe, render_to_pdf_checked};
        // Page 2 holds a group and marked content. The reordered layout puts
        // that page where it would be the later job of the first pair.
        let natural = fx305_layout();
        let mut reordered = natural.clone();
        reordered.pages = [0, 2, 1, 3]
            .into_iter()
            .map(|index| natural.pages[index].clone())
            .collect();
        reordered.outlines.clear();
        // A page whose only container is marked content, without a group.
        let marked_only = &natural.pages[2].elements[1];
        assert!(matches!(
            marked_only,
            PositionedElement::MarkedContent { .. }
        ));
        let mut marked = reordered.clone();
        marked.pages[1] = Arc::new(PageFrame::new(2, 200.0, 150.0, vec![marked_only.clone()]));
        for (layout, group_page) in [(&natural, 2), (&reordered, 1), (&marked, 1)] {
            let (expected, _) = fx305_run(
                Fx305Probe {
                    force_sequential: true,
                    ..Fx305Probe::default()
                },
                || render_to_pdf_checked(layout).unwrap(),
            );
            let (pdf, probe) = fx305_run(Fx305Probe::default(), || {
                render_to_pdf_checked(layout).unwrap()
            });
            assert!(pdf == expected, "exact bytes before the pairing predicate");
            let pages = probe
                .state
                .lock()
                .unwrap()
                .completed
                .iter()
                .filter(|(stage, _, _)| *stage == "page")
                .map(|(_, ordinal, worker)| (*ordinal, *worker))
                .collect::<BTreeSet<_>>();
            let parallel = fx305_expect_parallel();
            // A group page and its would-be partner complete on the caller.
            assert!(pages.contains(&(group_page, false)), "{pages:?}");
            assert!(!pages.contains(&(group_page, true)), "{pages:?}");
            let expected_pages = if group_page == 2 {
                // Flat pages 0 and 1 pair. Page 3's only partner is page 2.
                BTreeSet::from([(0, false), (1, parallel), (2, false), (3, false)])
            } else {
                // Page 0's partner is the group page. Flat pages 2 and 3 pair.
                BTreeSet::from([(0, false), (1, false), (2, false), (3, parallel)])
            };
            assert_eq!(pages, expected_pages);
        }
    }

    /// Two real Carlito faces on every text carrier: direct and grouped
    /// `Text`, `MultilingualText` direct and inside marked content, an empty
    /// run and a second page. Layout IDs are relabelled to `regular`/`bold`.
    fn fx306_carrier_layout(regular: FontId, bold: FontId, fonts: Vec<FontData>) -> LayoutResult {
        let mut manager = oxml_layout::FontManager::new_deterministic().unwrap();
        let shaping_regular = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let shaping_bold = manager.resolve_font(Some("Carlito"), true, false).unwrap();
        let text = |label: FontId, value: &str, y: f64| {
            let source = if label == regular {
                shaping_regular
            } else {
                shaping_bold
            };
            let shaped = manager.shape_text(source, value, 10.0).unwrap();
            PositionedElement::Text(GlyphRun {
                origin: Point { x: 8.0, y },
                font_id: label,
                font_size: 10.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text: value.into(),
                source: None,
                color: Color::BLACK,
                bold: label == bold,
                italic: false,
                field_kind: None,
                field_source: None,
                tab_aligned: None,
                horizontal_scale: None,
                note: None,
                note_reference_source: None,
            })
        };
        let mut rich = multilingual_run("Rich", 0, Point { x: 8.0, y: 60.0 }, None);
        rich.font_id = bold;
        let mut deep = multilingual_run("Deep", 0, Point { x: 8.0, y: 80.0 }, None);
        deep.font_id = regular;
        let mut empty = text(regular, "", 90.0);
        if let PositionedElement::Text(run) = &mut empty {
            run.glyph_ids.clear();
            run.advances.clear();
        }
        let page0 = vec![
            group(
                Transform::IDENTITY,
                vec![
                    text(regular, "Alpha", 20.0),
                    PositionedElement::MarkedContent {
                        structure: None,
                        children: vec![text(bold, "Bravo", 40.0)],
                    },
                ],
            ),
            PositionedElement::MultilingualText(rich),
            empty,
        ];
        let page1 = vec![
            PositionedElement::MarkedContent {
                structure: None,
                children: vec![PositionedElement::MultilingualText(deep)],
            },
            text(bold, "Charlie", 30.0),
        ];
        LayoutResult::new(
            vec![page_with(page0).into(), page_with(page1).into()],
            fonts,
            None,
            Vec::new(),
        )
    }

    #[test]
    fn fx306_dense_names_bind_every_text_carrier() {
        use crate::tests::{fx306_pages, fx306_tf_names};
        let mut manager = oxml_layout::FontManager::new_deterministic().unwrap();
        let regular = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let bold = manager.resolve_font(Some("Carlito"), true, false).unwrap();
        let data = manager.all_font_data();
        let font = |id: FontId, label: u32| {
            let mut font = data.iter().find(|font| font.id == id).unwrap().clone();
            font.id = FontId(label);
            font
        };
        let broken = |label: u32| FontData {
            id: FontId(label),
            family: "Broken".to_owned(),
            data: Arc::from(&b"not a font"[..]),
            face_index: 0,
            bold: false,
            italic: false,
            variations: vec![],
            synthetic_bold: false,
            synthetic_italic: false,
        };
        // Content with each resource name replaced by the font it binds.
        let painted = |pages: &[(String, Vec<(String, String)>)]| {
            pages
                .iter()
                .map(|(content, fonts)| {
                    content
                        .split_whitespace()
                        .map(|token| {
                            fonts
                                .iter()
                                .find(|(name, _)| name == token)
                                .map_or(token, |(_, base)| base.as_str())
                        })
                        .collect::<Vec<_>>()
                        .join(" ")
                })
                .collect::<Vec<_>>()
        };
        let render = |layout: &LayoutResult| crate::render_to_pdf_checked(layout);

        // IDs already equal to their layout order, so old and dense names agree.
        let dense =
            fx306_carrier_layout(FontId(0), FontId(1), vec![font(regular, 0), font(bold, 1)]);
        let expected = fx306_pages(&render(&dense).unwrap());
        assert_eq!(painted(&expected).len(), 2);
        let sparse = fx306_carrier_layout(
            FontId(42),
            FontId(9),
            vec![font(regular, 42), font(bold, 9)],
        );
        // An earlier invalid 42 shadowed by a valid last source allocates
        // duplicate references, and an unused invalid 7 is not an error.
        let duplicate = fx306_carrier_layout(
            FontId(42),
            FontId(9),
            vec![broken(42), font(bold, 9), font(regular, 42), broken(7)],
        );
        for (label, layout) in [("sparse", &sparse), ("duplicate", &duplicate)] {
            let pdf = render(layout).unwrap();
            let pages = fx306_pages(&pdf);
            // Semantic success first: every Tf name is bound on its page, and
            // each binding paints the same glyphs with the same face.
            for (content, fonts) in &pages {
                let names = fx306_tf_names(content);
                assert!(!names.is_empty(), "{label}");
                for name in names {
                    assert!(
                        fonts.iter().any(|(bound, _)| *bound == name),
                        "{label} {name} is unbound"
                    );
                }
            }
            assert_eq!(painted(&pages), painted(&expected), "{label} paint");
            // Dense names in first layout order, bound in both dictionaries
            // and both emitters exactly as the dense layout binds them.
            for ((content, fonts), (expected_content, expected_fonts)) in
                pages.iter().zip(&expected)
            {
                let mut fonts = fonts.clone();
                fonts.sort();
                let mut expected_fonts = expected_fonts.clone();
                expected_fonts.sort();
                assert_eq!(fonts, expected_fonts, "{label} dictionary");
                assert_eq!(
                    fonts,
                    vec![
                        ("/F0".to_owned(), "Carlito".to_owned()),
                        ("/F1".to_owned(), "Carlito-Bold".to_owned())
                    ],
                    "{label}"
                );
                assert_eq!(content, expected_content, "{label} content");
            }
        }

        // Old source selection and first-error order stay ahead of naming.
        let selected_invalid = fx306_carrier_layout(
            FontId(42),
            FontId(9),
            vec![font(regular, 42), font(bold, 9), broken(42)],
        );
        assert!(matches!(
            render(&selected_invalid),
            Err(crate::PdfError::MissingEmbeddedFont { font_id: 42 })
        ));
        let missing = fx306_carrier_layout(FontId(42), FontId(9), vec![font(regular, 42)]);
        assert!(matches!(
            render(&missing),
            Err(crate::PdfError::MissingEmbeddedFont { font_id: 9 })
        ));
        assert!(crate::render_to_pdf(&missing).is_empty());
    }

    /// Per page `/Im` names and references, then colour XObjects, soft masks,
    /// raw image streams and predictor streams.
    type Fx306Structure = (Vec<Vec<(String, u32)>>, usize, usize, usize, usize);

    /// Mode name, whether the window was on, the PDF, completed decode and
    /// deflate jobs, identity work and predictor proof work.
    type Fx306Run = (
        &'static str,
        bool,
        Vec<u8>,
        usize,
        usize,
        [usize; 5],
        [usize; 4],
    );

    /// Image structure of a complete PDF: per page, each `/Im` name and the
    /// XObject reference it resolves to, then the counts of colour XObjects,
    /// soft masks, raw FlateDecode image streams and predictor streams.
    fn fx306_image_structure(pdf: &[u8]) -> Fx306Structure {
        use crate::tests::{fx306_pdf_objects, fx306_refs};
        let objects = fx306_pdf_objects(pdf);
        let masks = objects
            .values()
            .filter_map(|(dict, _)| dict.split("/SMask ").nth(1).map(fx306_refs))
            .map(|refs| refs[0])
            .collect::<BTreeSet<_>>();
        let images = objects
            .iter()
            .filter(|(_, (dict, _))| dict.contains("/Subtype /Image"))
            .collect::<Vec<_>>();
        let colour = images
            .iter()
            .filter(|(number, _)| !masks.contains(number))
            .count();
        let raw = images
            .iter()
            .filter(|(_, (dict, _))| {
                dict.contains("/FlateDecode") && !dict.contains("/DecodeParms")
            })
            .count();
        let predictor = images
            .iter()
            .filter(|(_, (dict, _))| dict.contains("/Predictor 15"))
            .count();
        let tree = objects
            .values()
            .find(|(dict, _)| dict.contains("/Type /Pages"))
            .unwrap();
        let kids = tree.0.split("/Kids").nth(1).unwrap();
        let pages = fx306_refs(&kids[..kids.find(']').unwrap()])
            .into_iter()
            .map(|page| {
                let dict = &objects[&page].0;
                let Some(xobjects) = dict.split("/XObject <<").nth(1) else {
                    return Vec::new();
                };
                let xobjects = &xobjects[..xobjects.find(">>").unwrap()];
                let tokens = xobjects.split_whitespace().collect::<Vec<_>>();
                tokens
                    .chunks(4)
                    .map(|entry| (entry[0].to_owned(), entry[1].parse().unwrap()))
                    .collect()
            })
            .collect();
        (pages, colour, masks.len(), raw, predictor)
    }

    /// Render in each mode: window off, the default probe and worker creation
    /// failure.
    fn fx306_modes(layout: &LayoutResult) -> Vec<Fx306Run> {
        use crate::Fx305Probe;
        use crate::tests::{fx305_expect_parallel, fx305_run};
        let parallel = fx305_expect_parallel();
        [
            (
                "window off",
                Fx305Probe {
                    force_sequential: true,
                    ..Fx305Probe::default()
                },
                false,
            ),
            ("window on", Fx305Probe::default(), parallel),
            (
                "fail spawn",
                Fx305Probe {
                    fail_spawn: true,
                    ..Fx305Probe::default()
                },
                false,
            ),
        ]
        .into_iter()
        .map(|(name, probe, window_on)| {
            FX306_IDENTITY_WORK.with(|work| work.set([0; 5]));
            image::FX306_PROOF_WORK.with(|work| work.set([0; 4]));
            let (pdf, probe) = fx305_run(probe, || crate::render_to_pdf_checked(layout).unwrap());
            let state = probe.state.lock().unwrap();
            let jobs = |stage: &str| {
                state
                    .completed
                    .iter()
                    .filter(|(done, _, _)| *done == stage)
                    .count()
            };
            (
                name,
                window_on,
                pdf,
                jobs("image-decode"),
                jobs("deflate"),
                FX306_IDENTITY_WORK.with(std::cell::Cell::get),
                image::FX306_PROOF_WORK.with(std::cell::Cell::get),
            )
        })
        .collect()
    }

    fn fx306_image(
        x: f64,
        data: impl Into<Arc<[u8]>>,
        content_type: &str,
        id: Option<u64>,
    ) -> PositionedElement {
        let data = data.into();
        PositionedElement::Image {
            rect: Rect {
                x,
                y: 40.0,
                width: 30.0,
                height: 20.0,
            },
            media_id: id.map_or_else(|| MediaId::from_bytes(&data), MediaId),
            data,
            content_type: content_type.to_owned(),
        }
    }

    #[test]
    fn fx306_image_dedup_is_exact() {
        use crate::tests::{fx305_broken_png, fx305_rgba_png};
        let a = fx305_rgba_png(5, 4, 3);
        // Same dimensions, different bytes.
        let b = fx305_rgba_png(5, 4, 4);
        // One MediaId on two different payloads.
        let (c1, c2) = (fx305_rgba_png(3, 3, 21), fx305_rgba_png(3, 3, 22));
        let broken = fx305_broken_png();
        let pages = vec![
            // Direct: A, B, a first-invalid occurrence, A under another MediaId.
            vec![
                fx306_image(5.0, a.clone(), "image/png", None),
                fx306_image(40.0, b.clone(), "image/png", None),
                fx306_image(75.0, broken.clone(), "image/png", None),
                fx306_image(110.0, a.clone(), "image/png", Some(901)),
            ],
            // Direct: A under another MIME, then C1 and C2 sharing MediaId 77,
            // then the invalid image again.
            vec![
                fx306_image(5.0, a.clone(), "image/x-png", None),
                fx306_image(40.0, c1.clone(), "image/png", Some(77)),
                fx306_image(75.0, c2.clone(), "image/png", Some(77)),
                fx306_image(110.0, broken.clone(), "image/png", None),
            ],
            // Nested: repeats of A and C1 on the walker.
            vec![group(
                Transform::IDENTITY,
                vec![
                    fx306_image(5.0, a.clone(), "image/png", None),
                    fx306_image(40.0, c1.clone(), "image/png", Some(77)),
                ],
            )],
            // Direct: an empty image, then A alone as the last unpaired.
            vec![
                fx306_image(5.0, Vec::new(), "image/png", None),
                fx306_image(40.0, a.clone(), "image/png", None),
            ],
        ];
        let layout = LayoutResult::new(
            pages
                .into_iter()
                .map(|elements| page_with(elements).into())
                .collect(),
            Vec::new(),
            None,
            Vec::new(),
        );
        let runs = fx306_modes(&layout);
        let expected = runs[0].2.clone();
        for (name, window_on, pdf, decodes, _, work, _) in &runs {
            // Exact output and placements first.
            assert!(*pdf == expected, "{name} output equals window off");
            let (pages, colour, masks, raw, _) = fx306_image_structure(pdf);
            let name_of = |page: usize, image: &str| {
                pages[page]
                    .iter()
                    .find(|(bound, _)| bound == image)
                    .map(|(_, reference)| *reference)
            };
            let names = pages
                .iter()
                .map(|page| {
                    page.iter()
                        .map(|(image, _)| image.clone())
                        .collect::<Vec<_>>()
                })
                .collect::<Vec<_>>();
            assert_eq!(
                names,
                vec![
                    vec!["/Im0_0", "/Im0_1", "/Im0_3"],
                    vec!["/Im1_0", "/Im1_1", "/Im1_2"],
                    vec!["/Im2_0", "/Im2_1"],
                    vec!["/Im3_1"],
                ],
                "{name} every successful placement keeps its own name"
            );
            let first_a = name_of(0, "/Im0_0");
            for (page, image) in [(0, "/Im0_3"), (2, "/Im2_0"), (3, "/Im3_1")] {
                assert_eq!(name_of(page, image), first_a, "{name} {image} is A");
            }
            assert_eq!(name_of(2, "/Im2_1"), name_of(1, "/Im1_1"), "{name} C1");
            let distinct = [
                first_a,
                name_of(0, "/Im0_1"),
                name_of(1, "/Im1_0"),
                name_of(1, "/Im1_1"),
                name_of(1, "/Im1_2"),
            ]
            .into_iter()
            .collect::<BTreeSet<_>>();
            assert_eq!(distinct.len(), 5, "{name} A, B, A as x-png, C1 and C2");
            assert_eq!((colour, masks, raw), (5, 5, 10), "{name}");
            // Then the work: the invalid image decodes at both occurrences,
            // repeats decode only on window pairs, one full comparison per
            // exact repeat. Every occurrence here owns a new allocation.
            let expected_decodes = if *window_on { 8 } else { 7 };
            assert_eq!(*decodes, expected_decodes, "{name} decodes");
            assert_eq!(work[FX306_FULL_COMPARISONS], 4, "{name} {work:?}");
            assert_eq!(work[FX306_ENROLLMENTS], 5, "{name} {work:?}");
            assert_eq!(work[FX306_DECLINED_ENROLLMENTS], 0, "{name} {work:?}");
            assert_eq!(work[FX306_LINEAR_CANDIDATES], 0, "{name} {work:?}");
        }

        // A forced digest collision still separates every identity by full
        // comparison and produces the same bytes.
        FX306_FORCE_DIGEST.with(|digest| digest.set(Some(7)));
        let collided = fx306_modes(&layout);
        FX306_FORCE_DIGEST.with(|digest| digest.set(None));
        for (name, _, pdf, _, _, _, _) in &collided {
            assert!(*pdf == expected, "{name} collision output");
        }
        assert_eq!(collided[0].5[FX306_FULL_COMPARISONS], 18);

        // Declining the first owner's enrollment discards the whole index.
        // Other identities interleave, then A repeats. Every later lookup
        // searches all entries in order, finds A first and decodes nothing
        // extra, so a partial index cannot report a false miss.
        FX306_DECLINE_ENROLL.with(|entry| entry.set(Some(0)));
        let declined = fx306_modes(&layout);
        FX306_DECLINE_ENROLL.with(|entry| entry.set(None));
        for ((name, _, pdf, decodes, _, work, _), enabled) in declined.iter().zip(&runs) {
            assert!(*pdf == expected, "{name} declined index output");
            assert_eq!(*decodes, enabled.3, "{name} no decode for enrollment");
            assert_eq!(work[FX306_DECLINED_ENROLLMENTS], 1, "{name} {work:?}");
            assert_eq!(work[FX306_ENROLLMENTS], 0, "{name} {work:?}");
            assert!(work[FX306_LINEAR_CANDIDATES] > 0, "{name} {work:?}");
            // Linear search compares every same-MIME, same-route entry, so it
            // can do more work than the buckets. It is not a constant-time claim.
            assert!(work[FX306_FULL_COMPARISONS] > 4, "{name} {work:?}");
        }
        assert_eq!(declined[0].5[FX306_FULL_COMPARISONS], 18);

        // A repeat that shares the owner's encoded Arc hits with no byte
        // comparison. Equal bytes in a new allocation hit after exactly one.
        let shared: Arc<[u8]> = a.clone().into();
        let layout = LayoutResult::new(
            vec![
                page_with(vec![
                    fx306_image(5.0, Arc::clone(&shared), "image/png", None),
                    fx306_image(40.0, Arc::clone(&shared), "image/png", None),
                    fx306_image(75.0, a.clone(), "image/png", None),
                ])
                .into(),
            ],
            Vec::new(),
            None,
            Vec::new(),
        );
        let runs = fx306_modes(&layout);
        for (name, _, pdf, _, _, work, _) in &runs {
            assert!(*pdf == runs[0].2, "{name} Arc leg output equals window off");
            let (pages, colour, masks, _, _) = fx306_image_structure(pdf);
            let owners = pages[0].iter().map(|(_, reference)| *reference);
            assert_eq!(owners.collect::<BTreeSet<_>>().len(), 1, "{name}");
            assert_eq!((pages[0].len(), colour, masks), (3, 1, 1), "{name}");
            assert_eq!(work[FX306_FULL_COMPARISONS], 1, "{name} {work:?}");
        }
    }

    /// A qualified 8-bit RGB PNG, filter 0 rows, whose pixels depend on `seed`.
    fn fx306_rgb_png(width: u32, height: u32, seed: u8) -> Vec<u8> {
        let chunk = |png: &mut Vec<u8>, kind: &[u8; 4], body: &[u8]| {
            png.extend_from_slice(&(body.len() as u32).to_be_bytes());
            png.extend_from_slice(kind);
            png.extend_from_slice(body);
            png.extend_from_slice(&[0, 0, 0, 0]);
        };
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&width.to_be_bytes());
        ihdr.extend_from_slice(&height.to_be_bytes());
        ihdr.extend_from_slice(&[8, 2, 0, 0, 0]);
        let mut raw = Vec::new();
        for y in 0..height {
            raw.push(0);
            for x in 0..width {
                let base = seed.wrapping_add((x * 13 + y * 7) as u8);
                raw.extend_from_slice(&[base, base.wrapping_mul(5), 200 - (x as u8 % 100)]);
            }
        }
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        chunk(&mut png, b"IHDR", &ihdr);
        chunk(
            &mut png,
            b"IDAT",
            &miniz_oxide::deflate::compress_to_vec_zlib(&raw, 6),
        );
        chunk(&mut png, b"IEND", &[]);
        png
    }

    #[test]
    fn fx306_count_real_completed_work() {
        use crate::tests::fx305_layout;
        // Each leg checks its output and placements first, then records its
        // work. The work of every leg is compared once at the end, so an old
        // source shows each leg's counts rather than stopping at the first.
        let mut observed = Vec::new();
        let mut expected = Vec::new();

        // The F-X305 fixture: A, a broken PNG, JPEG 9 and B on direct page 0,
        // B and JPEG 40 on direct page 1, A nested on page 2, A alone on
        // direct page 3. Seven drawn placements, four identities in every mode.
        let runs = fx306_modes(&fx305_layout());
        for (name, window_on, pdf, decodes, _, _, _) in &runs {
            assert!(*pdf == runs[0].2, "F-X305 {name} output equals window off");
            let (pages, colour, masks, raw, predictor) = fx306_image_structure(pdf);
            assert_eq!(
                pages.iter().map(Vec::len).sum::<usize>(),
                7,
                "F-X305 {name} placements"
            );
            let images = String::from_utf8_lossy(pdf)
                .matches("/Subtype /Image")
                .count();
            // XObjects, soft masks, raw image compressions, predictor streams,
            // image objects and completed decodes.
            observed.push(format!(
                "F-X305 {name} {:?}",
                (colour, masks, raw, predictor, images, *decodes)
            ));
            let decodes = if *window_on { 6 } else { 5 };
            expected.push(format!("F-X305 {name} {:?}", (4, 2, 4, 0, 6, decodes)));
        }

        // The repeated logo: one qualified RGB PNG drawn twice on each of four
        // direct pages and once nested on a fifth. No text, so every deflate
        // job is an image compression.
        let logo = fx306_rgb_png(12, 6, 9);
        let image = |x: f64| fx306_image(x, logo.clone(), "image/png", None);
        let mut pages = (0..4)
            .map(|_| page_with(vec![image(5.0), image(60.0)]).into())
            .collect::<Vec<_>>();
        pages.push(page_with(vec![group(Transform::IDENTITY, vec![image(10.0)])]).into());
        let layout = LayoutResult::new(pages, Vec::new(), None, Vec::new());
        let runs = fx306_modes(&layout);
        for (name, window_on, pdf, decodes, deflates, _, proofs) in &runs {
            assert!(*pdf == runs[0].2, "logo {name} output equals window off");
            let (pages, colour, masks, raw, predictor) = fx306_image_structure(pdf);
            assert_eq!(
                pages.iter().map(Vec::len).sum::<usize>(),
                9,
                "logo {name} placements"
            );
            // XObjects, soft masks, raw image compressions read from the
            // structure and from the deflate jobs, predictor streams,
            // completed decodes, then proof attempts, qualified proofs,
            // inflated bytes and reconstructed rows.
            observed.push(format!(
                "logo {name} {:?}",
                (colour, masks, raw, *deflates, predictor, *decodes, *proofs)
            ));
            let decodes = if *window_on { 8 } else { 1 };
            expected.push(format!(
                "logo {name} {:?}",
                (1, 0, 0, 0, 1, decodes, [1, 1, 6 * (1 + 12 * 3), 6])
            ));
        }
        assert_eq!(observed, expected);
    }

    #[test]
    fn fx554_horizontal_scale_emits_tz_and_omits_when_default() {
        let make_text = |horizontal_scale: Option<f64>| {
            PositionedElement::Text(GlyphRun {
                origin: Point { x: 10.0, y: 20.0 },
                font_id: FontId(9),
                font_size: 12.0,
                glyph_ids: vec![1, 2],
                advances: vec![3.0, 3.0],
                color: Color::BLACK,
                bold: false,
                italic: false,
                text: "ab".to_owned(),
                source: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
                horizontal_scale,
            })
        };

        let unscaled = content_for_multilingual_runs(vec![make_text(None)]);
        assert!(
            !unscaled.contains("Tz"),
            "default None scale must omit Tz: {unscaled}"
        );

        let identity = content_for_multilingual_runs(vec![make_text(Some(1.0))]);
        assert!(
            !identity.contains("Tz"),
            "unit 1.0 scale must omit Tz: {identity}"
        );

        let scaled = content_for_multilingual_runs(vec![make_text(Some(0.5)), make_text(None)]);
        assert_eq!(
            scaled.matches("50 Tz").count(),
            1,
            "50% scale must emit 50 Tz inside its own q/Q state: {scaled}"
        );
        assert!(
            scaled.contains("[(\\000\\001) 0 (\\000\\002)] TJ")
                || scaled.contains("(\\000\\001\\000\\002) Tj"),
            "scaled advances should match scaled natural glyph width with zero kerning: {scaled}"
        );

        let mut ml_scaled = multilingual_run("ab", 0, Point { x: 10.0, y: 40.0 }, None);
        ml_scaled.x_advances = vec![3.0, 3.0];
        ml_scaled.horizontal_scale = Some(0.5);
        let ml_content =
            content_for_multilingual_runs(vec![PositionedElement::MultilingualText(ml_scaled)]);
        assert_eq!(
            ml_content.matches("50 Tz").count(),
            1,
            "multilingual 50% scale must emit 50 Tz: {ml_content}"
        );
    }
}
