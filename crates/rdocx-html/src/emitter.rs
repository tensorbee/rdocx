//! HTML element generation from OXML types.

use std::borrow::Cow;
use std::collections::HashMap;

use rdocx_oxml::document::CT_Body;
use rdocx_oxml::numbering::CT_Numbering;
use rdocx_oxml::properties::{CT_PPr, CT_RPr};
use rdocx_oxml::shared::ST_Jc;
use rdocx_oxml::styles::CT_Styles;
use rdocx_oxml::table::{CT_Row, CT_Tbl, VMerge};
use rdocx_oxml::text::{BreakType, CT_P, CT_R, Field, RunContent, SpecialCharacter};

use crate::css;
use crate::sanitize::{escape_html, escape_html_attr, safe_url};
use crate::{Block, HtmlOptions, ImageData, body_blocks, cell_blocks};

/// Prepare one current cached-result tree without changing its source owner.
pub(crate) fn prepare_field_display(field: &Field) -> Option<Field> {
    let wanted = field.effective_display().into_owned();
    let mut stack = vec![(field, Vec::<usize>::new())];
    let mut nodes = Vec::new();
    let mut count = 0usize;
    while let Some((node, path)) = stack.pop() {
        count = count.checked_add(1)?;
        if path.len().checked_add(1)? > 256 {
            return None;
        }
        let display = node.effective_display().into_owned();
        for (index, child) in node
            .cached_fields_in_source_order()
            .into_iter()
            .enumerate()
            .rev()
        {
            let mut child_path = path.clone();
            child_path.push(index);
            stack.push((child, child_path));
        }
        nodes.push((path, display));
    }
    let mut prepared = field.clone();
    #[cfg(test)]
    crate::tests::FX349_ROOT_CLONES.set(crate::tests::FX349_ROOT_CLONES.get() + 1);
    for (path, display) in nodes.into_iter().rev() {
        let mut node = &mut prepared;
        for index in path {
            node = node.cached_field_mut(index)?;
        }
        if node.cached_result != display {
            node.refresh_cached_field_projection();
            if node.cached_result != display {
                return None;
            }
        }
        #[cfg(test)]
        crate::tests::FX349_NORMALIZATION_VISITS
            .set(crate::tests::FX349_NORMALIZATION_VISITS.get() + 1);
        node.normalize_cached_result_owner().ok()?;
        if node.effective_display() != display {
            return None;
        }
    }
    (prepared.effective_display() == wanted).then_some(prepared)
}

/// Emit the full body content as HTML.
pub(crate) fn emit_body(
    body: &CT_Body,
    styles: &CT_Styles,
    numbering: Option<&CT_Numbering>,
    images: &HashMap<String, ImageData>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
    charts: &HashMap<String, crate::ChartTable>,
) -> String {
    let images = &mut InlineImageEncoding::new(images);
    let mut out = String::new();
    let mut list_stack: Vec<ListState> = Vec::new();

    for block in body_blocks(body, false) {
        match block {
            Block::Paragraph(p, _) => {
                let list_info = detect_list(&p, numbering);

                // Close lists that are no longer active
                while let Some(top) = list_stack.last() {
                    if let Some((_, level)) = &list_info {
                        if *level <= top.level && top.level > 0 {
                            close_list(&mut out, &mut list_stack);
                        } else {
                            break;
                        }
                    } else {
                        close_list(&mut out, &mut list_stack);
                    }
                }

                if let Some((is_ordered, level)) = list_info {
                    // Open new list levels if needed
                    let current_depth = list_stack.len() as u32;
                    if current_depth <= level {
                        for _ in current_depth..=level {
                            let tag = if is_ordered { "ol" } else { "ul" };
                            out.push_str(&format!("<{tag}>\n"));
                            list_stack.push(ListState {
                                ordered: is_ordered,
                                level,
                            });
                        }
                    }
                    out.push_str("<li>");
                    emit_paragraph_content(&mut out, &p, styles, images, hyperlink_urls, options);
                    out.push_str("</li>\n");
                } else {
                    // Close all remaining lists
                    while !list_stack.is_empty() {
                        close_list(&mut out, &mut list_stack);
                    }
                    emit_paragraph(&mut out, &p, styles, images, hyperlink_urls, options);
                }
                for id in crate::paragraph_chart_ids(&p) {
                    if let Some(chart) = charts.get(&id) {
                        while !list_stack.is_empty() {
                            close_list(&mut out, &mut list_stack);
                        }
                        emit_chart_table(&mut out, chart);
                    }
                }
            }
            Block::Table(tbl) => {
                while !list_stack.is_empty() {
                    close_list(&mut out, &mut list_stack);
                }
                emit_table(&mut out, tbl, styles, images, hyperlink_urls, options);
            }
        }
    }

    // Close remaining lists
    while !list_stack.is_empty() {
        close_list(&mut out, &mut list_stack);
    }

    out
}

struct ListState {
    ordered: bool,
    level: u32,
}

fn close_list(out: &mut String, stack: &mut Vec<ListState>) {
    if let Some(state) = stack.pop() {
        let tag = if state.ordered { "ol" } else { "ul" };
        out.push_str(&format!("</{tag}>\n"));
    }
}

/// Detect heading level from paragraph style.
fn detect_heading_level(ppr: Option<&CT_PPr>, styles: &CT_Styles) -> Option<u32> {
    let ppr = ppr?;

    // Check outline_lvl directly
    if let Some(lvl) = ppr.outline_lvl {
        return Some(lvl + 1); // outline_lvl is 0-based, headings are 1-based
    }

    // Check style_id
    let style_id = ppr.style_id.as_deref()?;
    if let Some(level) = style_id.strip_prefix("Heading")
        && let Ok(n) = level.parse::<u32>()
        && (1..=6).contains(&n)
    {
        return Some(n);
    }

    // Check style's outline level
    if let Some(style) = styles.get_by_id(style_id)
        && let Some(spr) = &style.ppr
        && let Some(lvl) = spr.outline_lvl
    {
        return Some(lvl + 1);
    }

    None
}

/// Detect if a paragraph is a list item.
fn detect_list(para: &CT_P, numbering: Option<&CT_Numbering>) -> Option<(bool, u32)> {
    let ppr = para.properties.as_ref()?;
    let num_id = ppr.num_id?;
    let ilvl = ppr.num_ilvl.unwrap_or(0);

    if num_id == 0 {
        return None;
    }

    let numbering = numbering?;

    // Look up the numbering definition to determine if ordered or bullet
    let abstract_id = numbering
        .nums
        .iter()
        .find(|n| n.num_id == num_id)
        .map(|n| n.abstract_num_id)?;

    let abstract_num = numbering
        .abstract_nums
        .iter()
        .find(|a| a.abstract_num_id == abstract_id)?;

    let level = abstract_num.levels.iter().find(|l| l.ilvl == ilvl)?;

    use rdocx_oxml::numbering::ST_NumberFormat;
    let is_ordered = match level.num_fmt.as_ref() {
        Some(ST_NumberFormat::Bullet) => false,
        None
        | Some(
            ST_NumberFormat::Decimal
            | ST_NumberFormat::UpperRoman
            | ST_NumberFormat::LowerRoman
            | ST_NumberFormat::UpperLetter
            | ST_NumberFormat::LowerLetter
            | ST_NumberFormat::Ordinal
            | ST_NumberFormat::None,
        ) => true,
        Some(_) => return None,
    };

    Some((is_ordered, ilvl))
}

/// Emit a complete paragraph element.
fn emit_paragraph(
    out: &mut String,
    para: &CT_P,
    styles: &CT_Styles,
    images: &mut InlineImageEncoding<'_>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
) {
    let heading_level = detect_heading_level(para.properties.as_ref(), styles);

    let tag = match heading_level {
        Some(1) => "h1",
        Some(2) => "h2",
        Some(3) => "h3",
        Some(4) => "h4",
        Some(5) => "h5",
        Some(6) => "h6",
        _ => "p",
    };

    let style = css::paragraph_style(para.properties.as_ref());
    if style.is_empty() {
        out.push_str(&format!("<{tag}>"));
    } else {
        out.push_str(&format!("<{tag} style=\"{}\">", escape_html_attr(&style)));
    }

    emit_paragraph_content(out, para, styles, images, hyperlink_urls, options);

    out.push_str(&format!("</{tag}>\n"));
}

/// Emit the inner content of a paragraph (the runs of its accepted view and
/// hyperlinks).
fn emit_paragraph_content(
    out: &mut String,
    para: &CT_P,
    styles: &CT_Styles,
    images: &mut InlineImageEncoding<'_>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
) {
    // The runs the text readers read, those of content controls, tracked
    // insertions, smart tags and custom XML included, deleted ones left out.
    let para = &para.accepted_view();

    // Build a map of which runs are inside hyperlinks
    let mut hyperlink_map: HashMap<usize, &str> = HashMap::new();
    for hl in &para.hyperlinks {
        // A target with an unsafe scheme yields no <a> at all, so the run text
        // still renders but cannot become a script trigger.
        if let Some(rel_id) = &hl.rel_id
            && let Some(url) = hyperlink_urls
                .get(rel_id)
                .map(String::as_str)
                .and_then(safe_url)
        {
            for i in hl.run_start..hl.run_end {
                hyperlink_map.insert(i, url);
            }
        }
    }

    let mut current_link: Option<&str> = None;

    for (run_idx, run) in para.runs.iter().enumerate() {
        let in_link = hyperlink_map.get(&run_idx).copied();

        // Open/close link tags as needed
        match (current_link, in_link) {
            (None, Some(url)) => {
                out.push_str(&format!("<a href=\"{}\">", escape_html_attr(url)));
                current_link = Some(url);
            }
            (Some(_), None) => {
                out.push_str("</a>");
                current_link = None;
            }
            (Some(old), Some(new)) if old != new => {
                out.push_str("</a>");
                out.push_str(&format!("<a href=\"{}\">", escape_html_attr(new)));
                current_link = Some(new);
            }
            _ => {}
        }

        emit_run(
            out,
            run,
            styles,
            images,
            hyperlink_urls,
            options,
            FieldContext {
                prepared: false,
                properties: None,
                enclosing_link: current_link,
            },
        );
    }

    // Close any open link
    if current_link.is_some() {
        out.push_str("</a>");
    }
}

/// Inherited state for the current Field result, scoped to its actual caller.
#[derive(Clone, Copy)]
struct FieldContext<'a> {
    prepared: bool,
    properties: Option<&'a CT_RPr>,
    enclosing_link: Option<&'a str>,
}

/// Emit a single run.
fn emit_run(
    out: &mut String,
    run: &CT_R,
    styles: &CT_Styles,
    images: &mut InlineImageEncoding<'_>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
    context: FieldContext<'_>,
) {
    let properties = match (context.properties, run.properties.as_ref()) {
        (Some(parent), Some(child)) => {
            let mut effective = parent.clone();
            effective.merge_from(child);
            Cow::Owned(effective)
        }
        (_, Some(child)) => Cow::Borrowed(child),
        (Some(parent), None) => Cow::Borrowed(parent),
        (None, None) => Cow::Owned(CT_RPr::default()),
    };
    let mut wrappers = None;
    for content in &run.content {
        if let RunContent::Field(field) = content {
            if let Some((tags, has_style)) = wrappers.take() {
                emit_run_end(out, tags, has_style);
            }
            let prepared = (!context.prepared)
                .then(|| prepare_field_display(field))
                .flatten();
            let selected = if context.prepared {
                Some(field)
            } else {
                prepared.as_ref()
            };
            let field_context = FieldContext {
                prepared: true,
                properties: Some(&properties),
                enclosing_link: context.enclosing_link,
            };
            if !selected.is_some_and(|selected| {
                emit_prepared_field(
                    out,
                    selected,
                    styles,
                    images,
                    hyperlink_urls,
                    options,
                    field_context,
                )
            }) {
                for (text, child_properties, _) in field.effective_display_field_segments() {
                    let mut effective = properties.as_ref().clone();
                    if let Some(child_properties) = child_properties {
                        effective.merge_from(child_properties);
                    }
                    emit_field_display(out, &text, Some(&effective));
                }
            }
            continue;
        }
        if let RunContent::Ruby(ruby) = content {
            if let Some((tags, has_style)) = wrappers.take() {
                emit_run_end(out, tags, has_style);
            }
            out.push_str("<ruby>");
            let child_context = FieldContext {
                properties: Some(&properties),
                ..context
            };
            for base in ruby.base_runs() {
                emit_run(
                    out,
                    base,
                    styles,
                    images,
                    hyperlink_urls,
                    options,
                    child_context,
                );
            }
            out.push_str("<rt>");
            for annotation in ruby.ruby_text() {
                emit_run(
                    out,
                    annotation,
                    styles,
                    images,
                    hyperlink_urls,
                    options,
                    child_context,
                );
            }
            out.push_str("</rt></ruby>");
            continue;
        }
        if wrappers.is_none() {
            wrappers = Some(emit_run_start(out, Some(&properties)));
        }
        match content {
            RunContent::Ruby(_) => unreachable!("Ruby dispatched before run wrappers"),
            RunContent::DeletedText(_) if context.prepared => {}
            RunContent::Text(t) | RunContent::DeletedText(t) => {
                if context.prepared {
                    emit_field_display(out, &t.text, None);
                } else {
                    out.push_str(&escape_html(&t.text));
                }
            }
            RunContent::Tab => {
                out.push_str("&emsp;");
            }
            RunContent::Break(bt) => match bt {
                BreakType::Line | BreakType::LineClear(_) => out.push_str("<br>"),
                BreakType::Page => out.push_str("<hr>"),
                BreakType::Column => out.push_str("<br>"),
            },
            RunContent::Drawing(drawing) => {
                if options.inline_images {
                    // Try to find image data
                    let embed_id = drawing
                        .inline
                        .as_ref()
                        .map(|i| i.embed_id.as_str())
                        .or_else(|| drawing.anchor.as_ref().map(|a| a.embed_id.as_str()));

                    if let Some(eid) = embed_id
                        && let Some((img_data, base64)) = images.image(eid)
                    {
                        emit_image(out, img_data, &base64);
                    }
                }
            }
            RunContent::Field(_) => unreachable!("Field dispatched before run wrappers"),
            // A symbol is font-encoded rather than Unicode, so there is no
            // portable HTML spelling for it.
            RunContent::Symbol { .. } => {}
            RunContent::SpecialCharacter(character) => match character {
                SpecialCharacter::CarriageReturn => out.push_str("<br>"),
                SpecialCharacter::NoBreakHyphen => out.push_str("&#8209;"),
                SpecialCharacter::SoftHyphen => out.push_str("&shy;"),
                SpecialCharacter::PositionalTab { .. } => out.push_str("&emsp;"),
            },
            RunContent::FootnoteRef { .. }
            | RunContent::EndnoteRef { .. }
            | RunContent::CommentReference { .. } => {}
        }
    }

    if run.content.is_empty() {
        wrappers = Some(emit_run_start(out, Some(&properties)));
    }
    if let Some((tags, has_style)) = wrappers {
        emit_run_end(out, tags, has_style);
    }
}

fn emit_run_start(out: &mut String, properties: Option<&CT_RPr>) -> (css::RunTags, bool) {
    let tags = css::run_tags(properties);
    let style = css::run_style(properties);
    let has_style = !style.is_empty();
    if has_style {
        out.push_str(&format!("<span style=\"{}\">", escape_html_attr(&style)));
    }
    if tags.bold {
        out.push_str("<strong>");
    }
    if tags.italic {
        out.push_str("<em>");
    }
    if tags.underline {
        out.push_str("<u>");
    }
    if tags.strike {
        out.push_str("<s>");
    }
    if tags.superscript {
        out.push_str("<sup>");
    }
    if tags.subscript {
        out.push_str("<sub>");
    }

    (tags, has_style)
}

fn emit_run_end(out: &mut String, tags: css::RunTags, has_style: bool) {
    if tags.subscript {
        out.push_str("</sub>");
    }
    if tags.superscript {
        out.push_str("</sup>");
    }
    if tags.strike {
        out.push_str("</s>");
    }
    if tags.underline {
        out.push_str("</u>");
    }
    if tags.italic {
        out.push_str("</em>");
    }
    if tags.bold {
        out.push_str("</strong>");
    }
    if has_style {
        out.push_str("</span>");
    }
}

fn emit_prepared_field(
    out: &mut String,
    field: &Field,
    styles: &CT_Styles,
    images: &mut InlineImageEncoding<'_>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
    context: FieldContext<'_>,
) -> bool {
    let owner = match field.cached_result_owner_projection() {
        Ok(owner) => owner,
        Err(_) => return false,
    };
    let view = owner
        .as_ref()
        .map(|owner| owner.accepted_view_with_field_owners().0);
    let (runs, hyperlinks) = if let Some(view) = &view {
        let paths = view.accepted_run_paths();
        let Some(runs) = paths
            .iter()
            .map(|path| view.accepted_run(path))
            .collect::<Option<Vec<_>>>()
        else {
            return false;
        };
        (runs, view.hyperlinks.as_slice())
    } else {
        let Some(runs) = field.cached_result_runs() else {
            return false;
        };
        if field.cached_result != field.effective_display() {
            return false;
        }
        (runs.iter().collect(), &[][..])
    };
    let mut current_link = None;
    let mut emitted = String::new();
    for (index, run) in runs.into_iter().enumerate() {
        let link = context
            .enclosing_link
            .is_none()
            .then(|| {
                hyperlinks.iter().find_map(|link| {
                    (link.run_start <= index && index < link.run_end)
                        .then_some(link.rel_id.as_ref())
                        .flatten()
                        .and_then(|id| hyperlink_urls.get(id))
                        .map(String::as_str)
                        .and_then(safe_url)
                })
            })
            .flatten();
        emitted.clear();
        emit_run(
            &mut emitted,
            run,
            styles,
            images,
            hyperlink_urls,
            options,
            FieldContext {
                prepared: true,
                properties: context.properties,
                enclosing_link: context.enclosing_link.or(link),
            },
        );
        if emitted.is_empty() {
            continue;
        }
        if link != current_link {
            if current_link.is_some() {
                out.push_str("</a>");
            }
            if let Some(link) = link {
                out.push_str(&format!("<a href=\"{}\">", escape_html_attr(link)));
            }
            current_link = link;
        }
        out.push_str(&emitted);
    }
    if current_link.is_some() {
        out.push_str("</a>");
    }
    true
}

fn emit_field_display(out: &mut String, text: &str, properties: Option<&CT_RPr>) {
    let (tags, has_style) = emit_run_start(out, properties);
    for character in text.chars() {
        match character {
            '\t' => out.push_str("&emsp;"),
            '\n' | '\u{000b}' => out.push_str("<br>"),
            '\u{000c}' => out.push_str("<hr>"),
            character => out.push_str(&escape_html(&character.to_string())),
        }
    }
    emit_run_end(out, tags, has_style);
}

/// Emit an inline image as a base64 data URI.
fn emit_image(out: &mut String, img: &ImageData, base64: &str) {
    // `content_type` is a public field, so it is not necessarily one of the
    // literals rdocx derives from the part name.
    out.push_str(&format!(
        "<img src=\"data:{};base64,{}\" style=\"max-width:100%\">",
        escape_html_attr(&img.content_type),
        base64
    ));
}

/// Emit a table.
fn emit_table(
    out: &mut String,
    tbl: &CT_Tbl,
    styles: &CT_Styles,
    images: &mut InlineImageEncoding<'_>,
    hyperlink_urls: &HashMap<String, String>,
    options: &HtmlOptions,
) {
    if tbl.accepted_view_removes() {
        return;
    }
    let mut table_style = String::new();

    if let Some(props) = &tbl.properties {
        // Table alignment
        if let Some(jc) = &props.jc {
            match jc {
                ST_Jc::Center => table_style.push_str("margin-left:auto;margin-right:auto;"),
                ST_Jc::Right => table_style.push_str("margin-left:auto;"),
                _ => {}
            }
        }

        // Table borders
        if let Some(borders) = &props.borders
            && (borders.top.is_some()
                || borders.bottom.is_some()
                || borders.left.is_some()
                || borders.right.is_some()
                || borders.inside_h.is_some()
                || borders.inside_v.is_some())
        {
            table_style.push_str("border:1px solid #000;");
        }
    }

    if table_style.is_empty() {
        out.push_str("<table>\n");
    } else {
        out.push_str(&format!(
            "<table style=\"{}\">\n",
            escape_html_attr(&table_style)
        ));
    }

    // Rows and cells that content controls wrap are written in place.
    let rows = tbl
        .rows()
        .into_iter()
        .filter(|row| !row.accepted_view_removes())
        .collect::<Vec<_>>();
    for (row_idx, row) in rows.iter().enumerate() {
        out.push_str("<tr>\n");
        for (col_idx, cell) in row.cells().into_iter().enumerate() {
            // Skip vmerge continue cells
            if let Some(props) = &cell.properties
                && matches!(props.v_merge, Some(VMerge::Continue))
            {
                continue;
            }

            let mut td_attrs = String::new();
            let mut td_style = String::new();

            if let Some(props) = &cell.properties {
                // Column span
                if let Some(span) = props.grid_span
                    && span > 1
                {
                    td_attrs.push_str(&format!(" colspan=\"{span}\""));
                }

                // Row span (count consecutive vmerge continue cells below)
                if matches!(props.v_merge, Some(VMerge::Restart)) {
                    let rowspan = count_vmerge_span(&rows[row_idx + 1..], col_idx);
                    if rowspan > 1 {
                        td_attrs.push_str(&format!(" rowspan=\"{rowspan}\""));
                    }
                }

                // Vertical alignment
                if let Some(va) = &props.v_align {
                    // `both` distributes vertically in Word. HTML has no
                    // equivalent on a cell, and top is what this workspace
                    // already lays it out as.
                    let css_va = match va {
                        rdocx_oxml::table::ST_VerticalJc::Center => "middle",
                        rdocx_oxml::table::ST_VerticalJc::Bottom => "bottom",
                        rdocx_oxml::table::ST_VerticalJc::Top | _ => "top",
                    };
                    td_style.push_str(&format!("vertical-align:{css_va};"));
                }

                // Cell shading
                if let Some(shd) = &props.shading
                    && let Some(fill) = &shd.fill
                    && fill != "FFFFFF"
                    && let Some(color) = crate::sanitize::hex_color(fill)
                {
                    td_style.push_str(&format!("background-color:{color};"));
                }

                // Cell borders
                if let Some(borders) = &props.borders
                    && (borders.top.is_some()
                        || borders.bottom.is_some()
                        || borders.left.is_some()
                        || borders.right.is_some())
                {
                    td_style.push_str("border:1px solid #000;");
                }
            }

            if td_style.is_empty() {
                out.push_str(&format!("<td{td_attrs}>"));
            } else {
                out.push_str(&format!(
                    "<td{td_attrs} style=\"{}\">",
                    escape_html_attr(&td_style)
                ));
            }

            for block in cell_blocks(cell) {
                match block {
                    Block::Paragraph(p, _) => {
                        emit_paragraph(out, &p, styles, images, hyperlink_urls, options);
                    }
                    Block::Table(nested) => {
                        emit_table(out, nested, styles, images, hyperlink_urls, options);
                    }
                }
            }

            out.push_str("</td>\n");
        }
        out.push_str("</tr>\n");
    }

    out.push_str("</table>\n");
}

/// Count the rowspan for a vmerge restart cell in column `col_idx`, from the
/// rows below it.
fn count_vmerge_span(rows_below: &[&CT_Row], col_idx: usize) -> u32 {
    let mut span = 1;
    for row in rows_below {
        if let Some(next_cell) = row.cells().get(col_idx)
            && let Some(props) = &next_cell.properties
            && matches!(props.v_merge, Some(VMerge::Continue))
        {
            span += 1;
            continue;
        }
        break;
    }

    span
}

/// One public operation's base64 text per demanded image-map row. Each row
/// is selected from the operation's immutable input map, so its key cannot
/// resolve to other bytes while the owner lives.
pub(crate) struct InlineImageEncoding<'a> {
    images: &'a HashMap<String, ImageData>,
    encoded: HashMap<&'a str, String>,
}

impl<'a> InlineImageEncoding<'a> {
    pub(crate) fn new(images: &'a HashMap<String, ImageData>) -> Self {
        Self {
            images,
            encoded: HashMap::new(),
        }
    }

    /// The selected row and its base64 text, encoded on first demand. A
    /// declined optional reservation returns the produced text unstored.
    pub(crate) fn image<'m>(
        &'m mut self,
        relationship: &str,
    ) -> Option<(&'a ImageData, Cow<'m, str>)> {
        let (key, image) = self.images.get_key_value(relationship)?;
        if self.encoded.contains_key(key.as_str()) {
            return Some((image, Cow::Borrowed(self.encoded[key.as_str()].as_str())));
        }
        let text = base64_encode(&image.data);
        #[cfg(test)]
        let declined = crate::tests::FX301_DECLINE_ENCODING_RESERVE.with(std::cell::Cell::get);
        #[cfg(not(test))]
        let declined = false;
        if declined || self.encoded.try_reserve(1).is_err() {
            return Some((image, Cow::Owned(text)));
        }
        let stored = self.encoded.entry(key.as_str()).or_insert(text);
        Some((image, Cow::Borrowed(stored.as_str())))
    }
}

/// Simple base64 encoding.
pub(crate) fn base64_encode(data: &[u8]) -> String {
    #[cfg(test)]
    crate::tests::FX301_BASE64_ENCODED_BYTES.with(|bytes| bytes.set(bytes.get() + data.len()));
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

    let mut result = String::with_capacity(data.len().div_ceil(3) * 4);
    let chunks = data.chunks(3);

    for chunk in chunks {
        let b0 = chunk[0] as u32;
        let b1 = if chunk.len() > 1 { chunk[1] as u32 } else { 0 };
        let b2 = if chunk.len() > 2 { chunk[2] as u32 } else { 0 };

        let n = (b0 << 16) | (b1 << 8) | b2;

        result.push(ALPHABET[((n >> 18) & 63) as usize] as char);
        result.push(ALPHABET[((n >> 12) & 63) as usize] as char);

        if chunk.len() > 1 {
            result.push(ALPHABET[((n >> 6) & 63) as usize] as char);
        } else {
            result.push('=');
        }

        if chunk.len() > 2 {
            result.push(ALPHABET[(n & 63) as usize] as char);
        } else {
            result.push('=');
        }
    }

    result
}

fn emit_chart_table(out: &mut String, chart: &crate::ChartTable) {
    if let Some(title) = chart.title.as_ref().filter(|title| !title.is_empty()) {
        out.push_str(&format!(
            "<p class=\"chart-title\">{}</p>\n",
            escape_html(title)
        ));
    }
    out.push_str("<table class=\"chart-data\">\n");
    for (index, row) in chart.rows().iter().enumerate() {
        out.push_str("<tr>");
        let tag = if index == 0 { "th" } else { "td" };
        for cell in row {
            out.push_str(&format!("<{tag}>{}</{tag}>", escape_html(cell)));
        }
        out.push_str("</tr>\n");
    }
    out.push_str("</table>\n");
}
