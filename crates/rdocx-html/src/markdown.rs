//! Markdown generation from OXML types (GFM-compatible).

use std::borrow::Cow;
use std::cmp::Reverse;
use std::collections::HashMap;

use rdocx_oxml::numbering::CT_Numbering;
use rdocx_oxml::properties::CT_PPr;
use rdocx_oxml::styles::CT_Styles;
use rdocx_oxml::table::CT_Tbl;
use rdocx_oxml::text::{BreakType, CT_P, CT_R, RunContent, SpecialCharacter};

use crate::{Block, HtmlInput, body_blocks, cell_blocks};

/// Emit the full body content as Markdown.
pub(crate) fn emit_markdown(
    input: &HtmlInput,
    charts: &HashMap<String, crate::ChartTable>,
) -> String {
    let styles = &input.styles;
    let hyperlink_urls = &input.hyperlink_urls;
    let images = &mut crate::emitter::InlineImageEncoding::new(&input.images);
    let mut out = String::new();
    // The open list levels, each with the column its item text starts at.
    let mut list_levels: Vec<(u32, usize, u32)> = Vec::new();

    let mut previous_quote_owner = None;
    for block in body_blocks(&input.document.body, true) {
        let style_id = match &block {
            Block::Paragraph(p, _) => p.properties.as_ref().and_then(|p| p.style_id.as_deref()),
            Block::Table(t) => t.properties.as_ref().and_then(|p| p.style_id.as_deref()),
        };
        let owner = quote_owner(style_id, styles);
        let shared_depth =
            owner
                .zip(previous_quote_owner)
                .map_or(0, |(current, previous): (&str, &str)| {
                    current
                        .split('.')
                        .zip(previous.split('.'))
                        .take_while(|(a, b)| a == b)
                        .count()
                });
        if shared_depth > 0 && out.ends_with("\n\n") {
            out.pop();
            let path = container_path(style_id, styles).unwrap_or_default();
            if !path.starts_with('q')
                && let Some((_, column, _)) = list_levels.last()
            {
                out.push_str(&" ".repeat(*column));
            }
            out.push_str(&"> ".repeat(shared_depth));
            out.push('\n');
        }
        if previous_quote_owner.is_some() && owner != previous_quote_owner && shared_depth == 0 {
            leave_list(&mut out, &mut list_levels);
            if !out.ends_with("\n\n") {
                out.push('\n');
            }
        }
        previous_quote_owner = owner;
        match block {
            Block::Paragraph(p, boundaries) => {
                emit_paragraph(&mut out, &p, &boundaries, input, images, &mut list_levels);
                for id in crate::paragraph_chart_ids(&p) {
                    if let Some(chart) = charts.get(&id) {
                        leave_list(&mut out, &mut list_levels);
                        emit_chart_table(&mut out, chart);
                    }
                }
            }
            Block::Table(tbl) => {
                let mut table = String::new();
                emit_table(&mut table, tbl, styles, hyperlink_urls, images);
                if !table.is_empty() {
                    let path = container_path(
                        tbl.properties.as_ref().and_then(|p| p.style_id.as_deref()),
                        styles,
                    )
                    .unwrap_or_default();
                    let outer_prefix = "> ".repeat(path.chars().take_while(|&c| c == 'q').count());
                    if path.contains('q') {
                        let prefix = "> ".repeat(path.chars().filter(|&c| c == 'q').count());
                        table = table
                            .lines()
                            .map(|line| {
                                if line.is_empty() {
                                    String::new()
                                } else {
                                    format!("{prefix}{line}")
                                }
                            })
                            .collect::<Vec<_>>()
                            .join("\n")
                            + "\n";
                    }
                    if tbl
                        .properties
                        .as_ref()
                        .and_then(|properties| properties.indent.as_ref())
                        .is_some_and(|indent| indent.width_type == "dxa" && indent.w > 0)
                        && let Some((_, column, _)) = list_levels.last()
                    {
                        if !out.ends_with("\n\n") {
                            out.push_str(&outer_prefix);
                            out.push('\n');
                        }
                        for line in table.lines() {
                            let line = line.strip_prefix(&outer_prefix).unwrap_or(line);
                            out.push_str(&format!("{outer_prefix}{}{line}\n", " ".repeat(*column)));
                        }
                        out.push_str(&outer_prefix);
                        out.push('\n');
                    } else {
                        leave_quoted_list(&mut out, &mut list_levels, &outer_prefix);
                        out.push_str(&table);
                    }
                }
            }
        }
    }

    out
}

/// End an open list before another kind of block.
///
/// A list item ends in a single newline, and a block that follows it without
/// a blank line is read as a lazy continuation of the last item.
fn leave_list(out: &mut String, list_levels: &mut Vec<(u32, usize, u32)>) {
    if !list_levels.is_empty() && !out.ends_with("\n\n") {
        out.push('\n');
    }
    list_levels.clear();
}

fn leave_quoted_list(out: &mut String, list_levels: &mut Vec<(u32, usize, u32)>, prefix: &str) {
    if !list_levels.is_empty() && !out.ends_with("\n\n") {
        out.push_str(prefix);
        out.push('\n');
    }
    list_levels.clear();
}

/// Detect heading level from paragraph properties/style.
fn detect_heading_level(ppr: Option<&CT_PPr>, styles: &CT_Styles) -> Option<u32> {
    let ppr = ppr?;

    if let Some(lvl) = ppr.outline_lvl {
        return Some(lvl + 1);
    }

    let style_id = ppr.style_id.as_deref()?;
    if let Some(level) = style_id.strip_prefix("Heading")
        && let Ok(n) = level.parse::<u32>()
        && (1..=6).contains(&n)
    {
        return Some(n);
    }

    if let Some(style) = styles.get_by_id(style_id)
        && let Some(spr) = &style.ppr
        && let Some(lvl) = spr.outline_lvl
    {
        return Some(lvl + 1);
    }

    None
}

/// Detect if a paragraph is a list item. Returns (is_ordered, ilvl).
fn detect_list(para: &CT_P, numbering: Option<&CT_Numbering>) -> Option<(bool, u32, u32, u32)> {
    let ppr = para.properties.as_ref()?;
    let num_id = ppr.num_id?;
    let ilvl = ppr.num_ilvl.unwrap_or(0);

    if num_id == 0 {
        return None;
    }

    let numbering = numbering?;

    let instance = numbering.nums.iter().find(|n| n.num_id == num_id)?;
    let abstract_id = instance.abstract_num_id;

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

    let start = instance
        .level_overrides
        .iter()
        .find(|item| item.ilvl == ilvl)
        .and_then(|item| item.start_override)
        .or(level.start)
        .unwrap_or(1);
    Some((is_ordered, ilvl, num_id, start))
}

/// Emit a paragraph as Markdown.
fn emit_paragraph(
    out: &mut String,
    para: &CT_P,
    boundaries: &[usize],
    input: &HtmlInput,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    list_levels: &mut Vec<(u32, usize, u32)>,
) {
    let styles = &input.styles;
    let numbering = input.numbering.as_ref();
    let hyperlink_urls = &input.hyperlink_urls;
    let mut heading_level = detect_heading_level(para.properties.as_ref(), styles);
    let list_info = detect_list(para, numbering);

    let style_id = para
        .properties
        .as_ref()
        .and_then(|properties| properties.style_id.as_deref());
    let compound_quote = quote_owner(style_id, styles).is_some();
    let container_path = container_path(style_id, styles).unwrap_or_default();
    let outer_quotes = container_path.chars().take_while(|&c| c == 'q').count();
    let style_id = style_id.and_then(|id| {
        styles
            .get_by_id(id)
            .filter(|_| !container_path.is_empty())
            .and_then(|style| style.based_on.as_deref())
            .or(Some(id))
    });
    let style_name = style_id
        .and_then(|id| styles.get_by_id(id))
        .and_then(|style| style.name.as_deref());
    let role = |id: &str, name: &str| {
        style_id == Some(id)
            || style_name.is_some_and(|existing| existing.eq_ignore_ascii_case(name))
    };
    let quoted_pre = role("HTMLQuotedPreformatted", "HTML Quoted Preformatted");
    let mut text = if role("HTMLThematicBreak", "HTML Thematic Break") {
        "---".to_owned()
    } else if role("HTMLPreformatted", "HTML Preformatted") || quoted_pre {
        let (accepted, _) = para.accepted_view_with_field_owners();
        let (code, _) = raw_runs_reading(accepted.runs(), true, false);
        let code = code.strip_suffix('\n').unwrap_or(&code);
        let length = code
            .split(|character| character != '`')
            .map(str::len)
            .max()
            .unwrap_or(0);
        let fence = "`".repeat((length + 1).max(3));
        format!("{fence}\n{code}\n{fence}")
    } else {
        collect_paragraph_text(
            para,
            styles,
            hyperlink_urls,
            images,
            boundaries,
            heading_level.is_none() && list_info.is_none(),
        )
    };
    let inner_quotes = container_path
        .rsplit('l')
        .next()
        .unwrap_or("")
        .chars()
        .filter(|&c| c == 'q')
        .count()
        .saturating_sub(if !container_path.contains('l') {
            outer_quotes
        } else {
            0
        });
    let item_quotes =
        container_path.chars().filter(|&c| c == 'q').count() - outer_quotes - inner_quotes;
    let item_quote_prefix = "> ".repeat(item_quotes);
    if inner_quotes > 0 || ((role("Quote", "Quote") || quoted_pre) && container_path.is_empty()) {
        if let Some(level) = heading_level.take() {
            text = format!(
                "{} {}",
                "#".repeat(level.min(6) as usize),
                heading_line(&text)
            );
        }
        let depth = para
            .properties
            .as_ref()
            .and_then(|properties| properties.ind_left)
            .map_or(1, |indent| (indent.0 / 360).clamp(1, 256) as usize);
        let prefix = "> ".repeat(if container_path.is_empty() {
            depth
        } else {
            inner_quotes
        });
        text = text
            .split('\n')
            .map(|line| format!("{prefix}{line}"))
            .collect::<Vec<_>>()
            .join("\n");
    }

    if let Some(level) = heading_level
        && (list_info.is_some()
            || para
                .properties
                .as_ref()
                .is_some_and(|p| p.num_id == Some(0)))
    {
        text = format!(
            "{} {}",
            "#".repeat(level.min(6) as usize),
            heading_line(&text)
        );
        heading_level = None;
    }
    let quote_prefix = "> ".repeat(outer_quotes);

    if para
        .properties
        .as_ref()
        .is_some_and(|properties| properties.num_id == Some(0))
        && let Some(level) = para
            .properties
            .as_ref()
            .and_then(|properties| properties.num_ilvl)
        && let Some(index) = list_levels
            .iter()
            .position(|&(current, _, _)| current == level)
    {
        let indent = list_levels[index].1;
        let blank_prefix = if quote_prefix.is_empty() && inner_quotes > 0 && compound_quote {
            format!("{}> ", " ".repeat(indent))
        } else {
            quote_prefix.clone()
        };
        list_levels.truncate(index + 1);
        if !out.ends_with("\n\n") && !out.ends_with("> \n") {
            out.push_str(&blank_prefix);
            out.push('\n');
        }
        for line in text.lines() {
            out.push_str(&format!("{quote_prefix}{}{line}\n", " ".repeat(indent)));
        }
        out.push_str(&blank_prefix);
        out.push('\n');
        return;
    }

    // Skip empty paragraphs (but still emit blank line for spacing)
    if text.is_empty() && heading_level.is_none() && list_info.is_none() {
        out.push('\n');
        return;
    }

    if let Some(level) = heading_level {
        // Heading
        leave_quoted_list(out, list_levels, &quote_prefix);
        // An ATX heading is one line, so a line break is an HTML one.
        let hashes = "#".repeat(level.min(6) as usize);
        out.push_str(&quote_prefix);
        out.push_str(&hashes);
        out.push(' ');
        out.push_str(&heading_line(&text));
        out.push_str("\n\n");
    } else if let Some((is_ordered, ilvl, num_id, start)) = list_info {
        if item_quotes > 0 && !list_levels.is_empty() && !out.ends_with("\n\n") {
            out.push('\n');
        }
        // A nested item is indented to the text column of its parent item,
        // which is three columns after `1. ` and two after `- `.
        let continued = list_levels
            .iter()
            .any(|&(level, _, id)| level == ilvl && id == num_id);
        while list_levels
            .last()
            .is_some_and(|&(level, _, _)| level >= ilvl)
        {
            list_levels.pop();
        }
        let indent = list_levels.last().map_or(0, |&(_, column, _)| column);
        let marker = if is_ordered {
            format!("{}. ", if continued { 1 } else { start })
        } else {
            "- ".to_owned()
        };
        list_levels.push((
            ilvl,
            indent + item_quote_prefix.len() + marker.len(),
            num_id,
        ));
        // A page break the item starts with would put its `---` after the
        // marker, a thematic break in place of the item, so it is trimmed
        // with the item's leading line breaks. Document text never starts
        // the item with a bare `---`, because its marker is escaped.
        let mut body = text.as_str();
        while let Some(rest) = body
            .trim_start_matches(|c: char| c.is_ascii_whitespace())
            .strip_prefix(PAGE_BREAK.trim_start())
        {
            body = rest;
        }
        let mut lines = body.trim_matches(|c: char| c.is_ascii_whitespace()).lines();
        out.push_str(&format!(
            "{quote_prefix}{}{item_quote_prefix}{marker}{}\n",
            " ".repeat(indent),
            lines.next().unwrap_or("")
        ));
        for line in lines {
            out.push_str(&format!(
                "{quote_prefix}{}{line}\n",
                " ".repeat(indent + item_quote_prefix.len() + marker.len())
            ));
        }
    } else {
        // Retain original edge whitespace and terminal hard-break spelling.
        leave_quoted_list(out, list_levels, &quote_prefix);
        if outer_quotes > 0 {
            for line in text.split('\n') {
                out.push_str(&quote_prefix);
                out.push_str(line);
                out.push('\n');
            }
            out.push('\n');
        } else {
            out.push_str(&text);
            out.push_str("\n\n");
        }
    }
}

fn container_path<'a>(id: Option<&str>, styles: &'a CT_Styles) -> Option<&'a str> {
    let style = styles.get_by_id(id?)?;
    if !style.style_id.starts_with("RDOCXHTMLContainers") {
        return None;
    }
    let path = style
        .name
        .as_deref()?
        .strip_prefix("RDOCX HTML containers ")?
        .split('|')
        .next()?;
    (!path.is_empty() && path.len() <= 256 && path.bytes().all(|b| matches!(b, b'q' | b'l')))
        .then_some(path)
}

fn quote_owner<'a>(id: Option<&str>, styles: &'a CT_Styles) -> Option<&'a str> {
    let style = styles.get_by_id(id?)?;
    if !style.style_id.starts_with("RDOCXHTMLContainers") {
        return None;
    }
    let owner = style
        .name
        .as_deref()?
        .strip_prefix("RDOCX HTML containers ")?
        .split_once('|')?
        .1;
    (!owner.is_empty()
        && owner
            .split('.')
            .all(|id| !id.is_empty() && id.bytes().all(|b| b.is_ascii_digit())))
    .then_some(owner)
}

/// Escape the character that would start a block on each line of `text`.
/// CommonMark ends a line at a line feed, a carriage return or both together,
/// so each of them starts a new line here and is kept as written. `opens`
/// says whether the first line opens a block. A later line opens one when
/// the line before it is empty or whitespace only.
fn escape_block_starts(text: &str, opens: bool) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    let mut opens = opens;
    loop {
        let end = rest.find(['\r', '\n']).unwrap_or(rest.len());
        escape_line_start(&mut out, &rest[..end], opens);
        opens = rest[..end].trim_matches([' ', '\t']).is_empty();
        if end == rest.len() {
            return out;
        }
        let ending = if rest[end..].starts_with("\r\n") {
            2
        } else {
            1
        };
        out.push_str(&rest[end..end + ending]);
        rest = &rest[end + ending..];
    }
}

/// Append `line` with a backslash before a heading, quote, list, setext or
/// thematic break marker it starts with after any spaces and tabs. A line
/// that could be a table delimiter row, only pipes, hyphens, colons, spaces
/// and tabs with at least one pipe and one hyphen, has its first
/// non-whitespace character escaped, so no pipe row above it can become a
/// table. A line that opens a block with whitespace reaching four columns, a
/// tab advancing to the next multiple of four, would be code, so its first
/// whitespace character is written as a character reference instead.
///
/// The marker is escaped however far it is indented, because the writer can
/// put the line where its indentation counts for less: after a list item's
/// content column or a quote's `> `, where a tab advances fewer columns, or
/// after a list or heading marker, once the item or heading is trimmed.
fn escape_line_start(out: &mut String, line: &str, opens: bool) {
    let rest = line.trim_start_matches([' ', '\t']);
    if opens && !rest.is_empty() && indent_columns(line) >= 4 {
        out.push_str(indent_reference(line));
        out.push_str(&line[1..]);
        return;
    }
    let offset = line.len() - rest.len();
    let escaped = if rest.starts_with(['#', '>', '+', '-', '=']) {
        Some(offset)
    } else {
        let digits = rest.bytes().take_while(u8::is_ascii_digit).count();
        (digits > 0
            && digits <= 9
            && rest
                .as_bytes()
                .get(digits)
                .is_some_and(|b| matches!(b, b'.' | b')')))
        .then_some(offset + digits)
    };
    let escaped = escaped.or_else(|| {
        (rest.contains('|')
            && rest.contains('-')
            && rest
                .chars()
                .all(|character| matches!(character, '|' | '-' | ':' | ' ' | '\t')))
        .then_some(offset)
    });
    match escaped {
        Some(at) => {
            out.push_str(&line[..at]);
            out.push('\\');
            out.push_str(&line[at..]);
        }
        None => out.push_str(line),
    }
}

/// The columns the leading spaces and tabs of `line` reach, a tab advancing
/// to the next multiple of four.
fn indent_columns(line: &str) -> usize {
    let mut columns = 0;
    for character in line.chars() {
        match character {
            ' ' => columns += 1,
            '\t' => columns = columns / 4 * 4 + 4,
            _ => break,
        }
    }
    columns
}

/// The character reference for the first character of an indented line.
fn indent_reference(line: &str) -> &'static str {
    if line.starts_with('\t') {
        "&#9;"
    } else {
        "&#32;"
    }
}

/// Write the first whitespace character of the last line of `out` as a
/// reference, when that line opens a block, holds only whitespace reaching
/// four columns and is about to gain content, as when a paragraph starts with
/// a tab and then a hyperlink. `opens` says whether the paragraph's first line
/// opens a block. A later line opens one after a blank line, also inside a
/// heading or list item. Only the trailing whitespace of `out` is read, so a
/// long line is not searched again for each segment written on it. That
/// whitespace is the whole last line when `out` holds nothing else, or when
/// what comes before it ends in a line ending, which `opens_block` requires.
fn escape_open_indent(out: &mut String, opens: bool) {
    let start = out.trim_end_matches([' ', '\t']).len();
    let line = &out[start..];
    if ((start == 0 && opens) || (start > 0 && opens_block(&out[..start])))
        && !line.is_empty()
        && indent_columns(line) >= 4
    {
        let reference = indent_reference(line);
        out.replace_range(start..start + 1, reference);
    }
}

/// Whether `&` followed by `rest` starts a CommonMark entity or numeric
/// character reference, which a renderer would decode: `&#` and 1 to 7
/// digits, `&#x` or `&#X` and 1 to 6 hex digits, or `&`, a letter and more
/// letters or digits, each ending in `;`.
fn starts_reference(rest: &str) -> bool {
    let ends = |body: &str, digit: fn(&u8) -> bool, most: usize| {
        let count = body.bytes().take_while(digit).count();
        (1..=most).contains(&count) && body[count..].starts_with(';')
    };
    if let Some(hex) = rest.strip_prefix("#x").or_else(|| rest.strip_prefix("#X")) {
        ends(hex, u8::is_ascii_hexdigit, 6)
    } else if let Some(decimal) = rest.strip_prefix('#') {
        ends(decimal, u8::is_ascii_digit, 7)
    } else {
        rest.starts_with(|character: char| character.is_ascii_alphabetic())
            && ends(rest, u8::is_ascii_alphanumeric, usize::MAX)
    }
}

/// The longest text after `&` that can complete a reference CommonMark
/// decodes: the longest HTML5 entity name, 31 letters, and its `;`.
const REFERENCE_REACH: usize = 32;

/// Escape plain text as the body writer escapes document text: each character
/// that would start emphasis, a code span, a link, raw HTML or strikethrough,
/// then a block marker at the start of any line. For callers in this
/// workspace that write other text beside a converted body, not a stable
/// interface.
#[doc(hidden)]
pub fn escape_markdown_text(text: &str) -> String {
    let mut escaped = String::with_capacity(text.len());
    push_escaped_text(&mut escaped, text, "");
    escape_block_starts(&escaped, true)
}

/// A hard line break inside a paragraph.
const LINE_BREAK: &str = "  \n";

/// Trim `text` and write each hard line break, and each line feed or carriage
/// return the document text holds, as an HTML line break, for a heading or a
/// table row, which must stay on one line. A page break there is a space,
/// trimmed with the other edge whitespace.
fn one_line(text: &str) -> String {
    text.replace(PAGE_BREAK, " ")
        .trim()
        .replace(LINE_BREAK, "<br>")
        .replace("\r\n", "<br>")
        .replace(['\r', '\n'], "<br>")
}

/// The text of an ATX heading, on one line. A `#` run at its end after a
/// space or tab would be read as the closing sequence and dropped, so the
/// run's first `#` is escaped. A `#` that starts the heading text is already
/// escaped as a block marker, so the run always follows other text.
fn heading_line(text: &str) -> String {
    let mut line = one_line(text);
    let content = line.trim_end_matches('#');
    if content.len() < line.len() && content.ends_with([' ', '\t']) {
        line.insert(content.len(), '\\');
    }
    line
}

/// A page break, written as a thematic break between blank lines. Without
/// the blank line before it, `---` turns the line above into a heading.
const PAGE_BREAK: &str = "\n\n---\n\n";

/// The run formatting Markdown can spell.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Mark {
    Strike,
    Bold,
    Italic,
}

impl Mark {
    /// Every mark, outermost first when several start and end together.
    /// Strikethrough goes innermost, next to the text, because cmark-gfm
    /// reads a `~` beside a `*` run as a letter rather than punctuation.
    const ALL: [Mark; 3] = [Mark::Bold, Mark::Italic, Mark::Strike];

    fn delimiter(self) -> &'static str {
        match self {
            Mark::Strike => "~~",
            Mark::Bold => "**",
            Mark::Italic => "*",
        }
    }

    fn tag(self) -> &'static str {
        match self {
            Mark::Strike => "del",
            Mark::Bold => "strong",
            Mark::Italic => "em",
        }
    }
}

/// The set of marks a stretch of text carries.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
struct Marks {
    strike: bool,
    bold: bool,
    italic: bool,
    /// The stretch is a code run's raw text, written as a code span only
    /// once the code runs that touch are joined.
    code: bool,
}

impl Marks {
    fn from_rpr(rpr: Option<&rdocx_oxml::properties::CT_RPr>) -> Self {
        Marks {
            strike: rpr.is_some_and(|r| r.strike == Some(true) || r.dstrike == Some(true)),
            bold: rpr.is_some_and(|r| r.bold == Some(true)),
            italic: rpr.is_some_and(|r| r.italic == Some(true)),
            code: false,
        }
    }

    fn overlay(self, properties: Option<&rdocx_oxml::properties::CT_RPr>) -> Self {
        let Some(properties) = properties else {
            return self;
        };
        Marks {
            strike: properties
                .strike
                .or(properties.dstrike)
                .unwrap_or(self.strike),
            bold: properties.bold.unwrap_or(self.bold),
            italic: properties.italic.unwrap_or(self.italic),
            code: self.code,
        }
    }

    fn has(self, mark: Mark) -> bool {
        match mark {
            Mark::Strike => self.strike,
            Mark::Bold => self.bold,
            Mark::Italic => self.italic,
        }
    }
}

/// Collect all text from the accepted view of a paragraph, applying inline
/// formatting. `opens` says whether the text is written where it opens a
/// block, as a plain or quoted paragraph is, rather than after a heading or
/// list marker or inside a table cell.
fn collect_paragraph_text(
    para: &CT_P,
    styles: &CT_Styles,
    hyperlink_urls: &HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    boundaries: &[usize],
    opens: bool,
) -> String {
    let segments =
        collect_paragraph_segments(para, styles, hyperlink_urls, images, boundaries, None);
    let mut out = String::new();
    for (link, pieces) in &segments {
        push_inline(&mut out, pieces, *link, opens);
    }
    out
}

type MarkedPieces = Vec<(String, Marks)>;

fn collect_paragraph_segments<'a>(
    para: &CT_P,
    styles: &CT_Styles,
    hyperlink_urls: &'a HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    boundaries: &[usize],
    prepared_context: Option<(Marks, &str)>,
) -> Vec<(Option<&'a str>, MarkedPieces)> {
    let (inherited, outer_following, prepared_fields) = prepared_context
        .map_or((Marks::default(), "", false), |(marks, following)| {
            (marks, following, true)
        });
    // The runs the text readers read, those of content controls, tracked
    // insertions, smart tags and custom XML included, deleted ones left out.
    let (view, projected_boundaries) = para.accepted_view_with_field_owners();
    let para = &view;

    // Build hyperlink map
    let mut hyperlink_map: HashMap<usize, &str> = HashMap::new();
    for hl in &para.hyperlinks {
        // Markdown renderers turn `[text](javascript:...)` into a live link too,
        // so the same scheme allowlist applies here.
        if let Some(rel_id) = &hl.rel_id
            && let Some(url) = hyperlink_urls
                .get(rel_id)
                .map(String::as_str)
                .and_then(crate::sanitize::safe_url)
        {
            for i in hl.run_start..hl.run_end {
                hyperlink_map.insert(i, url);
            }
        }
    }

    // Consecutive runs in the same link are written as one link, and the
    // formatting inside and outside each link is rendered as a whole. A link
    // whose text writes nothing writes no brackets either, so the text on
    // either side of it would meet: it stays in that text as an owner
    // boundary, an empty piece, rather than a segment of its own.
    let mut segments = vec![(None::<&str>, Vec::<(String, Marks)>::new())];

    for (run_idx, run) in para.runs.iter().enumerate() {
        if boundaries.contains(&run_idx) || projected_boundaries.contains(&run_idx) {
            let (_, pieces) = segments.last_mut().expect("segments is never empty");
            pieces.push((String::new(), Marks::default()));
        }
        // A reference may continue into the runs after this one.
        let following = if (run_idx + 1 < para.runs.len() || !outer_following.is_empty())
            && run_has_ampersand(run, prepared_fields)
        {
            reference_ahead(
                para.runs[run_idx + 1..].iter().flat_map(|run| &run.content),
                outer_following,
                prepared_fields,
            )
        } else {
            String::new()
        };
        let outer_link = hyperlink_map.get(&run_idx).copied();
        let collected = collect_run_segments(
            run,
            styles,
            hyperlink_urls,
            images,
            &following,
            inherited,
            prepared_fields,
        );
        for (field_link, mut collected_pieces) in collected {
            let in_link = outer_link.or(field_link);
            let (current_link, pieces) = segments.last().expect("segments is never empty");
            if in_link != *current_link {
                if current_link.is_some() && pieces.iter().all(|(text, _)| text.is_empty()) {
                    segments.pop();
                }
                match segments.last_mut() {
                    Some((link, pieces)) if *link == in_link => {
                        pieces.push((String::new(), Marks::default()));
                    }
                    _ => segments.push((in_link, Vec::new())),
                }
            }
            let (_, pieces) = segments.last_mut().expect("segments is never empty");
            pieces.append(&mut collected_pieces);
        }
    }
    segments
}

/// Append formatted pieces to `out`, as the text of a link when `link` is set.
fn push_inline(out: &mut String, pieces: &[(String, Marks)], link: Option<&str>, opens: bool) {
    let mut start = 0;
    for (index, (text, marks)) in pieces.iter().enumerate() {
        if text == PAGE_BREAK && !marks.code {
            push_inline_segment(out, &pieces[start..index], link, opens);
            out.push_str(PAGE_BREAK);
            start = index + 1;
        }
    }
    push_inline_segment(out, &pieces[start..], link, opens);
}

fn push_inline_segment(
    out: &mut String,
    pieces: &[(String, Marks)],
    link: Option<&str>,
    opens: bool,
) {
    let text = render_inline(pieces);
    if text.is_empty() {
        return;
    }
    // Link text follows its `[`, so only plain text can open a block. The
    // paragraph's first line opens one when `opens` says so, and a later line,
    // after a page break, when it follows a blank line, also in a list item.
    let opens_here = link.is_none()
        && if out.is_empty() {
            opens
        } else {
            opens_block(out)
        };
    let text = escape_block_starts(&text, opens_here);
    // Whitespace already written at the start of the line becomes code once
    // this segment puts content after it.
    if link.is_some()
        || text
            .split(['\r', '\n'])
            .next()
            .is_some_and(|line| !line.trim_matches([' ', '\t']).is_empty())
    {
        escape_open_indent(out, opens);
    }
    match link {
        Some(url) => {
            // `![` would start an image.
            if out.ends_with('!') {
                out.pop();
                out.push_str("\\!");
            }
            out.push('[');
            out.push_str(&text);
            out.push_str("](");
            push_link_destination(out, url);
            out.push(')');
        }
        None => out.push_str(&text),
    }
}

/// Whether text written after `before` starts a line that opens a block:
/// nothing comes before it, or it follows a line ending after an empty or
/// whitespace-only line.
fn opens_block(before: &str) -> bool {
    let Some(rest) = before
        .strip_suffix("\r\n")
        .or_else(|| before.strip_suffix(['\r', '\n']))
    else {
        return before.is_empty();
    };
    rest.rsplit(['\r', '\n'])
        .next()
        .unwrap_or("")
        .trim_matches([' ', '\t'])
        .is_empty()
}

/// Write a URL as a link destination. A space or control character ends a
/// destination and an unbalanced parenthesis ends the link, so those are
/// percent-encoded or escaped.
fn push_link_destination(out: &mut String, url: &str) {
    for (index, character) in url.char_indices() {
        match character {
            '&' if starts_reference(&url[index + 1..]) => out.push_str("\\&"),
            ' ' => out.push_str("%20"),
            character if character.is_ascii_control() => {
                out.push_str(&format!("%{:02X}", u32::from(character)));
            }
            '(' | ')' | '<' | '>' | '\\' => {
                out.push('\\');
                out.push(character);
            }
            character => out.push(character),
        }
    }
}

/// Append `text` with `marks`, merged into the previous piece when its marks
/// are the same.
fn push_piece(pieces: &mut Vec<(String, Marks)>, text: &str, marks: Marks) {
    if text.is_empty() {
        return;
    }
    match pieces.last_mut() {
        Some((last, last_marks)) if !last.is_empty() && *last_marks == marks => last.push_str(text),
        _ => pieces.push((text.to_owned(), marks)),
    }
}

/// Whether run properties name the code style, `HTMLCode` or a style named
/// "HTML Code".
fn is_code(properties: Option<&rdocx_oxml::properties::CT_RPr>, styles: &CT_Styles) -> bool {
    properties
        .and_then(|properties| properties.style_id.as_deref())
        .is_some_and(|id| {
            id == "HTMLCode"
                || styles
                    .get_by_id(id)
                    .and_then(|style| style.name.as_deref())
                    .is_some_and(|name| name.eq_ignore_ascii_case("HTML Code"))
        })
}

/// A field result's text as code: each line, column or page break as one
/// space, as a code span shows a line ending, and the rest as held.
fn code_text(text: &str) -> String {
    text.replace(['\u{000b}', '\u{000c}'], " ")
}

/// Write a code run's raw text as one code span: a backtick string longer
/// than any in the text, a space of padding inside it where the text starts
/// or ends with a backtick or has a space at both ends and other characters,
/// and each line ending as one space.
fn code_span(raw: &str) -> String {
    let delimiter = "`".repeat(
        raw.split(|character| character != '`')
            .map(str::len)
            .max()
            .unwrap_or(0)
            + 1,
    );
    let pad = raw.starts_with('`')
        || raw.ends_with('`')
        || (raw.starts_with(' ')
            && raw.ends_with(' ')
            && !raw.chars().all(|character| character == ' '));
    let padding = if pad { " " } else { "" };
    // A code span renders each line ending in it as a space. Writing it as
    // one keeps the span on one line, so no block escape lands inside the
    // span, where a backslash would show. The padding is decided on the text
    // as held, so the span renders as it did before.
    let raw = raw.replace("\r\n", " ").replace(['\r', '\n'], " ");
    format!("{delimiter}{padding}{raw}{padding}{delimiter}")
}

/// Append a character of document text, escaping the punctuation that would
/// otherwise start emphasis, a code span, a link, raw HTML or strikethrough,
/// and an `&` that `rest`, the text after it, would make a reference.
fn push_escaped(text: &mut String, character: char, rest: &str) {
    if matches!(character, '\\' | '`' | '*' | '_' | '[' | ']' | '<' | '~')
        || (character == '&' && starts_reference(rest))
    {
        text.push('\\');
    }
    text.push(character);
}

/// Append document `text` escaped, its last `&` judged with the `following`
/// text that comes after it. A reference holds no `&`, so an earlier `&` is
/// decided within `text`, and the rest of the text is copied once at most.
fn push_escaped_text(out: &mut String, text: &str, following: &str) {
    let last = if following.is_empty() {
        None
    } else {
        text.rfind('&')
    };
    for (index, character) in text.char_indices() {
        let rest = &text[index + character.len_utf8()..];
        if Some(index) == last {
            push_escaped(out, character, &format!("{rest}{following}"));
        } else {
            push_escaped(out, character, rest);
        }
    }
}

fn format_ruby_reading(base: String, rt: String) -> String {
    if rt.is_empty() {
        base
    } else if base.is_empty() {
        format!("({rt})")
    } else {
        format!("{base} ({rt})")
    }
}

fn raw_runs_reading<'a>(
    runs: impl IntoIterator<Item = &'a CT_R>,
    block: bool,
    prepared_fields: bool,
) -> (String, bool) {
    let mut text = String::new();
    let mut has_ruby = false;
    for run in runs {
        for content in &run.content {
            let (piece, content_has_ruby) = raw_content_reading(content, block, prepared_fields);
            text.push_str(&piece);
            has_ruby |= content_has_ruby;
        }
    }
    (text, has_ruby)
}

fn raw_field_reading(
    field: &rdocx_oxml::text::Field,
    block: bool,
    prepared_fields: bool,
) -> (String, bool) {
    let prepared = (!prepared_fields)
        .then(|| crate::emitter::prepare_field_display(field))
        .flatten();
    let selected = if prepared_fields {
        Some(field)
    } else {
        prepared.as_ref()
    };
    if let Some(candidate) = selected {
        match candidate.cached_result_owner_projection() {
            Ok(Some(owner)) => {
                let (accepted, _) = owner.accepted_view_with_field_owners();
                let (text, has_ruby) = raw_runs_reading(accepted.runs(), block, true);
                if !block || prepared_fields || has_ruby {
                    return (text, has_ruby);
                }
            }
            Ok(None) if candidate.cached_result == candidate.effective_display() => {
                if let Some(runs) = candidate.cached_result_runs() {
                    let (text, has_ruby) = raw_runs_reading(runs.iter(), block, true);
                    if !block || prepared_fields || has_ruby {
                        return (text, has_ruby);
                    }
                }
            }
            Ok(None) | Err(_) => {}
        }
    }
    let fallback = if block && !prepared_fields {
        field
            .effective_projected_text()
            .map(Cow::into_owned)
            .unwrap_or_default()
    } else {
        field.effective_display().into_owned()
    };
    (fallback, false)
}

fn raw_content_reading(
    content: &RunContent,
    block: bool,
    prepared_fields: bool,
) -> (Cow<'_, str>, bool) {
    match content {
        RunContent::Text(text) => (Cow::Borrowed(&text.text), false),
        RunContent::DeletedText(_) if prepared_fields => (Cow::Borrowed(""), false),
        RunContent::DeletedText(text) => (Cow::Borrowed(&text.text), false),
        RunContent::Field(field) => {
            let (text, has_ruby) = raw_field_reading(field, block, prepared_fields);
            (Cow::Owned(text), has_ruby)
        }
        RunContent::Ruby(ruby) => {
            let (base, _) = raw_runs_reading(ruby.base_runs(), block, prepared_fields);
            let (rt, _) = raw_runs_reading(ruby.ruby_text(), block, prepared_fields);
            (Cow::Owned(format_ruby_reading(base, rt)), true)
        }
        RunContent::Tab => (Cow::Borrowed("\t"), false),
        RunContent::Break(_) | RunContent::SpecialCharacter(SpecialCharacter::CarriageReturn) => {
            (Cow::Borrowed("\n"), false)
        }
        RunContent::SpecialCharacter(SpecialCharacter::PositionalTab { .. }) => {
            (Cow::Borrowed(if block { "" } else { "\t" }), false)
        }
        RunContent::SpecialCharacter(SpecialCharacter::NoBreakHyphen) => {
            (Cow::Borrowed(if block { "" } else { "\u{2011}" }), false)
        }
        RunContent::SpecialCharacter(SpecialCharacter::SoftHyphen) => {
            (Cow::Borrowed(if block { "" } else { "\u{00ad}" }), false)
        }
        RunContent::FootnoteRef { custom_mark, .. }
        | RunContent::EndnoteRef { custom_mark, .. } => (
            Cow::Borrowed(if block {
                custom_mark.as_deref().unwrap_or("")
            } else {
                ""
            }),
            false,
        ),
        RunContent::Drawing(_)
        | RunContent::Symbol { .. }
        | RunContent::CommentReference { .. } => (Cow::Borrowed(""), false),
    }
}

/// The text a content item writes, as far as a reference crossing into it can
/// tell: run text, a field's current display (including ruby reading text),
/// the character a tab, break or special character writes, and nothing for an
/// item that writes nothing, so the text on either side of it joins. A drawing
/// writes an image only when its bytes resolve, so it counts as writing
/// nothing, which can only escape an `&` that did not need it.
fn reference_text(content: &RunContent, prepared_fields: bool) -> Cow<'_, str> {
    raw_content_reading(content, false, prepared_fields).0
}

/// The text `contents` write, then `following`, as far as a reference can
/// reach.
fn reference_ahead<'a>(
    contents: impl Iterator<Item = &'a RunContent>,
    following: &str,
    prepared_fields: bool,
) -> String {
    let mut ahead = String::new();
    for content in contents {
        if ahead.chars().count() >= REFERENCE_REACH {
            break;
        }
        ahead.push_str(&reference_text(content, prepared_fields));
    }
    ahead.push_str(following);
    ahead.chars().take(REFERENCE_REACH).collect()
}

fn content_has_ampersand(content: &RunContent, prepared_fields: bool) -> bool {
    match content {
        RunContent::Text(text) => text.text.contains('&'),
        RunContent::DeletedText(_) if prepared_fields => false,
        RunContent::DeletedText(text) => text.text.contains('&'),
        RunContent::Field(field) => field.effective_display().contains('&'),
        RunContent::Ruby(ruby) => ruby
            .base_runs()
            .iter()
            .any(|run| run_has_ampersand(run, prepared_fields)),
        RunContent::Tab
        | RunContent::Break(_)
        | RunContent::SpecialCharacter(_)
        | RunContent::Drawing(_)
        | RunContent::Symbol { .. }
        | RunContent::FootnoteRef { .. }
        | RunContent::EndnoteRef { .. }
        | RunContent::CommentReference { .. } => false,
    }
}

fn run_has_ampersand(run: &CT_R, prepared_fields: bool) -> bool {
    run.content
        .iter()
        .any(|content| content_has_ampersand(content, prepared_fields))
}

fn segments_have_content(segments: &[(Option<&str>, MarkedPieces)]) -> bool {
    segments
        .iter()
        .any(|(_, pieces)| pieces.iter().any(|(text, _)| !text.is_empty()))
}

fn collect_ruby_segments<'a>(
    ruby: &rdocx_oxml::ruby::CT_Ruby,
    styles: &CT_Styles,
    hyperlink_urls: &'a HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    following: &str,
    marks: Marks,
    prepared_fields: bool,
) -> Vec<(Option<&'a str>, MarkedPieces)> {
    let mut rt_segments = Vec::new();
    let rt_runs = ruby.ruby_text();
    for (rt_index, rt_run) in rt_runs.iter().enumerate() {
        let rt_ahead = if run_has_ampersand(rt_run, prepared_fields) {
            reference_ahead(
                rt_runs[rt_index + 1..].iter().flat_map(|run| &run.content),
                ")",
                prepared_fields,
            )
        } else {
            String::new()
        };
        rt_segments.append(&mut collect_run_segments(
            rt_run,
            styles,
            hyperlink_urls,
            images,
            &rt_ahead,
            marks,
            prepared_fields,
        ));
    }
    let has_rt = segments_have_content(&rt_segments);
    let base_tail = if has_rt { " (" } else { following };
    let mut base_segments = Vec::new();
    let base_runs = ruby.base_runs();
    for (base_index, base_run) in base_runs.iter().enumerate() {
        let base_ahead = if (base_index + 1 < base_runs.len() || !base_tail.is_empty())
            && run_has_ampersand(base_run, prepared_fields)
        {
            reference_ahead(
                base_runs[base_index + 1..]
                    .iter()
                    .flat_map(|run| &run.content),
                base_tail,
                prepared_fields,
            )
        } else {
            String::new()
        };
        base_segments.append(&mut collect_run_segments(
            base_run,
            styles,
            hyperlink_urls,
            images,
            &base_ahead,
            marks,
            prepared_fields,
        ));
    }
    let has_base = segments_have_content(&base_segments);
    let mut segments = Vec::new();
    if has_base {
        segments.append(&mut base_segments);
    }
    if has_rt {
        let open = if has_base { " (" } else { "(" };
        segments.push((None, vec![(open.to_owned(), marks)]));
        segments.append(&mut rt_segments);
        segments.push((None, vec![(")".to_owned(), marks)]));
    }
    segments
}

/// Collect the text of a single run as formatted pieces. `following` is the
/// text of the paragraph's later runs, as far as a reference can reach.
fn collect_run_segments<'a>(
    run: &CT_R,
    styles: &CT_Styles,
    hyperlink_urls: &'a HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    following: &str,
    inherited: Marks,
    prepared_fields: bool,
) -> Vec<(Option<&'a str>, MarkedPieces)> {
    if !run
        .content
        .iter()
        .any(|content| matches!(content, RunContent::Field(_) | RunContent::Ruby(_)))
    {
        let mut pieces = Vec::new();
        collect_run_pieces(
            run,
            styles,
            hyperlink_urls,
            images,
            &mut pieces,
            following,
            inherited,
            prepared_fields,
        );
        return vec![(None, pieces)];
    }
    let base_marks = if inherited == Marks::default() {
        Marks::from_rpr(run.properties.as_ref())
    } else {
        inherited.overlay(run.properties.as_ref())
    };
    let marks = Marks {
        code: inherited.code || is_code(run.properties.as_ref(), styles),
        ..base_marks
    };
    let mut segments = Vec::new();
    for (index, content) in run.content.iter().enumerate() {
        if prepared_fields && matches!(content, RunContent::DeletedText(_)) {
            continue;
        }
        let ahead = if (index + 1 < run.content.len() || !following.is_empty())
            && content_has_ampersand(content, prepared_fields)
        {
            reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
        } else {
            String::new()
        };
        if let RunContent::Ruby(ruby) = content {
            segments.append(&mut collect_ruby_segments(
                ruby,
                styles,
                hyperlink_urls,
                images,
                &ahead,
                marks,
                prepared_fields,
            ));
        } else if let RunContent::Field(field) = content {
            segments.push((None, vec![(String::new(), Marks::default())]));
            let prepared = (!prepared_fields)
                .then(|| crate::emitter::prepare_field_display(field))
                .flatten();
            let selected = if prepared_fields {
                Some(field)
            } else {
                prepared.as_ref()
            };
            let mut current = collect_field_segments(
                field,
                selected,
                styles,
                hyperlink_urls,
                images,
                &ahead,
                marks,
            );
            segments.append(&mut current);
            segments.push((None, vec![(String::new(), Marks::default())]));
        } else {
            let mut leaf = CT_R::new("");
            leaf.properties = run.properties.clone();
            leaf.content = vec![content.clone()];
            let mut pieces = Vec::new();
            collect_run_pieces(
                &leaf,
                styles,
                hyperlink_urls,
                images,
                &mut pieces,
                &ahead,
                inherited,
                prepared_fields,
            );
            segments.push((None, pieces));
        }
    }
    segments
}

fn collect_field_segments<'a>(
    original: &rdocx_oxml::text::Field,
    prepared: Option<&rdocx_oxml::text::Field>,
    styles: &CT_Styles,
    hyperlink_urls: &'a HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    following: &str,
    marks: Marks,
) -> Vec<(Option<&'a str>, MarkedPieces)> {
    if let Some(field) = prepared {
        match field.cached_result_owner_projection() {
            Ok(Some(owner)) => {
                return collect_paragraph_segments(
                    &owner,
                    styles,
                    hyperlink_urls,
                    images,
                    &[],
                    Some((marks, following)),
                );
            }
            Ok(None) if field.cached_result == field.effective_display() => {
                if let Some(runs) = field.cached_result_runs() {
                    let mut segments = Vec::new();
                    for (index, run) in runs.iter().enumerate() {
                        let ahead = if (index + 1 < runs.len() || !following.is_empty())
                            && run_has_ampersand(run, true)
                        {
                            reference_ahead(
                                runs[index + 1..].iter().flat_map(|run| &run.content),
                                following,
                                true,
                            )
                        } else {
                            String::new()
                        };
                        segments.append(&mut collect_run_segments(
                            run,
                            styles,
                            hyperlink_urls,
                            images,
                            &ahead,
                            marks,
                            true,
                        ));
                    }
                    return segments;
                }
            }
            Ok(None) | Err(_) => {}
        }
    }
    let mut pieces = vec![(String::new(), Marks::default())];
    append_scalar_field_pieces(original, styles, &mut pieces, following, marks);
    vec![(None, pieces)]
}

fn append_scalar_field_pieces(
    field: &rdocx_oxml::text::Field,
    styles: &CT_Styles,
    pieces: &mut Vec<(String, Marks)>,
    following: &str,
    marks: Marks,
) {
    let segments = field
        .effective_display_field_segments()
        .into_iter()
        .map(|(text, properties, _)| (text, properties))
        .collect::<Vec<_>>();
    for (segment, (text, properties)) in segments.iter().enumerate() {
        let field_marks = marks.overlay(*properties);
        // A result run in the code style stays code, as it does
        // in a simple field.
        if marks.code || is_code(*properties, styles) {
            push_piece(
                pieces,
                &code_text(text),
                Marks {
                    code: true,
                    ..field_marks
                },
            );
            continue;
        }
        // A reference from the segment's last `&` may continue
        // into its later segments and the content after the
        // field. It reads letters, digits and `#` up to one other
        // character, so the later text is gathered only that far.
        let last = text.rfind('&');
        let mut ahead = String::new();
        if last.is_some() {
            let mut ended = false;
            for (later, _) in &segments[segment + 1..] {
                ahead.push_str(later);
                ended = later.contains(|character: char| {
                    !character.is_ascii_alphanumeric() && character != '#'
                });
                if ended {
                    break;
                }
            }
            if !ended {
                ahead.push_str(following);
            }
        }
        let mut display = String::new();
        for (at, character) in text.char_indices() {
            match character {
                '\t' => display.push('\t'),
                '\n' | '\u{000b}' => {
                    push_piece(pieces, &std::mem::take(&mut display), field_marks);
                    pieces.push((String::new(), Marks::default()));
                    pieces.push((LINE_BREAK.to_owned(), Marks::default()));
                    pieces.push((String::new(), Marks::default()));
                }
                '\u{000c}' => {
                    push_piece(pieces, &std::mem::take(&mut display), field_marks);
                    pieces.push((String::new(), Marks::default()));
                    pieces.push((PAGE_BREAK.to_owned(), Marks::default()));
                    pieces.push((String::new(), Marks::default()));
                }
                '&' if Some(at) == last => {
                    push_escaped(&mut display, '&', &format!("{}{ahead}", &text[at + 1..]))
                }
                character => {
                    push_escaped(&mut display, character, &text[at + character.len_utf8()..])
                }
            }
        }
        push_piece(pieces, &display, field_marks);
    }
    pieces.push((String::new(), Marks::default()));
}

#[allow(clippy::too_many_arguments)]
fn collect_run_pieces(
    run: &CT_R,
    styles: &CT_Styles,
    hyperlink_urls: &HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    pieces: &mut Vec<(String, Marks)>,
    following: &str,
    inherited: Marks,
    prepared_fields: bool,
) {
    let marks = if inherited == Marks::default() {
        Marks::from_rpr(run.properties.as_ref())
    } else {
        inherited.overlay(run.properties.as_ref())
    };
    let mut raw = String::new();
    if inherited.code || is_code(run.properties.as_ref(), styles) {
        let code_marks = Marks {
            code: true,
            ..marks
        };
        for (index, content) in run.content.iter().enumerate() {
            if prepared_fields && matches!(content, RunContent::DeletedText(_)) {
                continue;
            }
            match content {
                RunContent::Text(text) | RunContent::DeletedText(text) => raw.push_str(&text.text),
                RunContent::Tab
                | RunContent::SpecialCharacter(SpecialCharacter::PositionalTab { .. }) => {
                    raw.push('\t');
                }
                // A code span shows each line ending in it as one space, so
                // a break or carriage return is written as one.
                RunContent::Break(_)
                | RunContent::SpecialCharacter(SpecialCharacter::CarriageReturn) => raw.push(' '),
                RunContent::SpecialCharacter(SpecialCharacter::NoBreakHyphen) => raw.push('-'),
                RunContent::SpecialCharacter(SpecialCharacter::SoftHyphen) => raw.push('\u{00ad}'),
                RunContent::Ruby(ruby) => {
                    push_piece(pieces, &std::mem::take(&mut raw), code_marks);
                    let ahead = if (index + 1 < run.content.len() || !following.is_empty())
                        && content_has_ampersand(content, prepared_fields)
                    {
                        reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
                    } else {
                        String::new()
                    };
                    for (_, mut seg_pieces) in collect_ruby_segments(
                        ruby,
                        styles,
                        hyperlink_urls,
                        images,
                        &ahead,
                        code_marks,
                        prepared_fields,
                    ) {
                        pieces.append(&mut seg_pieces);
                    }
                }
                RunContent::Field(field) => {
                    push_piece(pieces, &std::mem::take(&mut raw), code_marks);
                    pieces.push((String::new(), Marks::default()));
                    let ahead = if (index + 1 < run.content.len() || !following.is_empty())
                        && content_has_ampersand(content, prepared_fields)
                    {
                        reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
                    } else {
                        String::new()
                    };
                    let prepared = (!prepared_fields)
                        .then(|| crate::emitter::prepare_field_display(field))
                        .flatten();
                    let selected = if prepared_fields {
                        Some(field)
                    } else {
                        prepared.as_ref()
                    };
                    for (_, mut seg_pieces) in collect_field_segments(
                        field,
                        selected,
                        styles,
                        hyperlink_urls,
                        images,
                        &ahead,
                        code_marks,
                    ) {
                        pieces.append(&mut seg_pieces);
                    }
                    pieces.push((String::new(), Marks::default()));
                }
                RunContent::Drawing(_)
                | RunContent::Symbol { .. }
                | RunContent::FootnoteRef { .. }
                | RunContent::EndnoteRef { .. }
                | RunContent::CommentReference { .. } => {}
            }
        }
        // The raw text joins the code runs before it, and `render_inline`
        // writes the span. An empty code run writes nothing.
        push_piece(pieces, &raw, code_marks);
        return;
    }

    for (index, content) in run.content.iter().enumerate() {
        if prepared_fields && matches!(content, RunContent::DeletedText(_)) {
            continue;
        }
        match content {
            RunContent::Text(t) | RunContent::DeletedText(t) => {
                let following = if t.text.contains('&') {
                    reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
                } else {
                    String::new()
                };
                push_escaped_text(&mut raw, &t.text, &following);
            }
            RunContent::Drawing(drawing) => {
                let picture = drawing
                    .inline
                    .as_ref()
                    .map(|inline| (inline.embed_id.as_str(), inline.description.as_deref()))
                    .or_else(|| {
                        drawing
                            .anchor
                            .as_ref()
                            .map(|anchor| (anchor.embed_id.as_str(), anchor.description.as_deref()))
                    });
                if let Some((relationship, description)) = picture
                    && let Some((image, base64)) = images.image(relationship)
                {
                    let mut alt = String::new();
                    push_escaped_text(&mut alt, description.unwrap_or(""), "");
                    raw.push_str(&format!(
                        "![{alt}](data:{};base64,{base64})",
                        image.content_type,
                    ));
                }
            }
            RunContent::Tab => raw.push('\t'),
            RunContent::Break(bt) => match bt {
                BreakType::Line | BreakType::LineClear(_) | BreakType::Column => {
                    push_piece(pieces, &std::mem::take(&mut raw), marks);
                    pieces.push((String::new(), Marks::default()));
                    pieces.push((LINE_BREAK.to_owned(), Marks::default()));
                    pieces.push((String::new(), Marks::default()));
                }
                BreakType::Page => {
                    push_piece(pieces, &std::mem::take(&mut raw), marks);
                    pieces.push((String::new(), Marks::default()));
                    pieces.push((PAGE_BREAK.to_owned(), Marks::default()));
                    pieces.push((String::new(), Marks::default()));
                }
            },
            RunContent::Field(field) => {
                push_piece(pieces, &std::mem::take(&mut raw), marks);
                pieces.push((String::new(), Marks::default()));
                let ahead = if (index + 1 < run.content.len() || !following.is_empty())
                    && content_has_ampersand(content, prepared_fields)
                {
                    reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
                } else {
                    String::new()
                };
                let prepared = (!prepared_fields)
                    .then(|| crate::emitter::prepare_field_display(field))
                    .flatten();
                let selected = if prepared_fields {
                    Some(field)
                } else {
                    prepared.as_ref()
                };
                for (_, mut seg_pieces) in collect_field_segments(
                    field,
                    selected,
                    styles,
                    hyperlink_urls,
                    images,
                    &ahead,
                    marks,
                ) {
                    pieces.append(&mut seg_pieces);
                }
                pieces.push((String::new(), Marks::default()));
            }
            RunContent::SpecialCharacter(character) => match character {
                SpecialCharacter::CarriageReturn => {
                    push_piece(pieces, &std::mem::take(&mut raw), marks);
                    pieces.push((String::new(), Marks::default()));
                    pieces.push((LINE_BREAK.to_owned(), Marks::default()));
                    pieces.push((String::new(), Marks::default()));
                }
                SpecialCharacter::NoBreakHyphen => raw.push('\u{2011}'),
                SpecialCharacter::SoftHyphen => raw.push('\u{00ad}'),
                SpecialCharacter::PositionalTab { .. } => raw.push('\t'),
            },
            RunContent::Ruby(ruby) => {
                push_piece(pieces, &std::mem::take(&mut raw), marks);
                let ahead = if (index + 1 < run.content.len() || !following.is_empty())
                    && content_has_ampersand(content, prepared_fields)
                {
                    reference_ahead(run.content[index + 1..].iter(), following, prepared_fields)
                } else {
                    String::new()
                };
                for (_, mut seg_pieces) in collect_ruby_segments(
                    ruby,
                    styles,
                    hyperlink_urls,
                    images,
                    &ahead,
                    marks,
                    prepared_fields,
                ) {
                    pieces.append(&mut seg_pieces);
                }
            }
            // A symbol is font-encoded rather than Unicode, so there is no
            // portable Markdown spelling for it.
            RunContent::Symbol { .. }
            | RunContent::FootnoteRef { .. }
            | RunContent::EndnoteRef { .. }
            | RunContent::CommentReference { .. } => {}
        }
    }

    push_piece(pieces, &raw, marks);
}

/// One emphasis, strikethrough or bold span between two boundaries.
struct Span {
    mark: Mark,
    /// The boundaries it opens and closes at.
    open: usize,
    close: usize,
    /// How it is written. A span starts with `*` delimiters and moves to
    /// `_` and then to an HTML element when CommonMark would not read its
    /// delimiters at one of its boundaries as intended.
    form: Form,
}

/// The ways a span can be written, in the order they are tried.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Form {
    Star,
    Underscore,
    Html,
}

impl Span {
    fn delimiter(&self) -> &'static str {
        match (self.form, self.mark) {
            (Form::Underscore, Mark::Bold) => "__",
            (Form::Underscore, Mark::Italic) => "_",
            _ => self.mark.delimiter(),
        }
    }

    /// The character its delimiters are written with, or `<` for an HTML
    /// element.
    fn delimiter_character(&self) -> char {
        match (self.form, self.mark) {
            (Form::Html, _) => '<',
            (_, Mark::Strike) => '~',
            (Form::Underscore, _) => '_',
            _ => '*',
        }
    }

    /// The next form to try. Strikethrough has only `~~`.
    fn escalate(&mut self) {
        self.form = match self.form {
            Form::Star if self.mark != Mark::Strike => Form::Underscore,
            _ => Form::Html,
        };
    }
}

/// Render formatted pieces as CommonMark inline text.
///
/// Whitespace at the edge of a piece is written outside the delimiters,
/// because a delimiter next to whitespace on its inner side does not open or
/// close. A piece of whitespace alone takes no delimiters. Marks are opened
/// and closed only where they change, so neighbouring pieces with the same
/// marks share one pair of delimiters, and spans nest. A span whose `*`
/// delimiters CommonMark would read as literal text at a boundary, next to
/// punctuation inside a word for example, is written with `_` delimiters,
/// and where those would read as literal text too, as an HTML element.
///
/// An empty piece is a physical owner boundary, not empty source text: the
/// edge of a field, a simple field, a content control, a tracked insertion,
/// a smart tag, a custom XML element, a hyperlink whose text writes nothing,
/// or a break. Every span closes there, so equal marks do not cross that owner,
/// but its delimiters are judged with the characters and delimiters written
/// on the other side, which a reader sees next to them.
fn render_inline(pieces: &[(String, Marks)]) -> String {
    // The text between whitespace, and the whitespace before, between and
    // after it. `gaps` has one more entry than `cores`, and so has `hard`,
    // which marks the boundaries an empty piece lies at.
    let mut cores: Vec<(String, Marks)> = Vec::new();
    let mut gaps = vec![String::new()];
    let mut hard = vec![false];
    for (text, marks) in pieces {
        if text.is_empty() {
            *hard.last_mut().expect("hard is never empty") = true;
            continue;
        }
        if marks.code {
            // Code text is written inside its span as it stands, so it is
            // never trimmed. Two code runs with nothing written between them
            // would touch, and their backticks would run together, so they
            // share one span: in one owner whenever their marks are equal,
            // and across a hard boundary when neither carries emphasis or
            // strikethrough, since no delimiter is written there.
            let split = *hard.last().expect("hard is never empty");
            let gap = gaps.last().expect("gaps is never empty");
            match cores.last_mut() {
                Some((last, last_marks))
                    if gap.is_empty()
                        && last_marks == marks
                        && (!split
                            || *marks
                                == Marks {
                                    code: true,
                                    ..Marks::default()
                                }) =>
                {
                    last.push_str(text);
                }
                _ => {
                    cores.push((text.clone(), *marks));
                    gaps.push(String::new());
                    hard.push(false);
                }
            }
            continue;
        }
        let core = text.trim();
        if core.is_empty() {
            gaps.last_mut().expect("gaps is never empty").push_str(text);
            continue;
        }
        let start = text.len() - text.trim_start().len();
        let gap = gaps.last_mut().expect("gaps is never empty");
        gap.push_str(&text[..start]);
        let split = *hard.last().expect("hard is never empty");
        match cores.last_mut() {
            Some((last, last_marks)) if gap.is_empty() && !split && last_marks == marks => {
                last.push_str(core);
            }
            _ => {
                cores.push((core.to_owned(), *marks));
                gaps.push(String::new());
                hard.push(false);
            }
        }
        gaps.last_mut()
            .expect("gaps is never empty")
            .push_str(&text[start + core.len()..]);
    }

    // A code core is written as its span, which delimiters then flank.
    for (core, marks) in &mut cores {
        if marks.code {
            *core = code_span(core);
        }
    }

    // Boundary `b` lies before core `b`, and the last boundary after every
    // core. Each lists the spans it closes, innermost first, those that stay
    // open across it, then those it opens, outermost first. Each mark is
    // open at most once, so none of these lists is longer than three.
    let boundaries = cores.len() + 1;
    let mut spans: Vec<Span> = Vec::new();
    let mut closes: Vec<Vec<usize>> = vec![Vec::new(); boundaries];
    let mut encloses: Vec<Vec<usize>> = vec![Vec::new(); boundaries];
    let mut opens: Vec<Vec<usize>> = vec![Vec::new(); boundaries];
    let mut stack: Vec<usize> = Vec::new();
    for boundary in 0..boundaries {
        let wanted = cores
            .get(boundary)
            .map_or(Marks::default(), |(_, marks)| *marks);
        // Spans nest, so a mark that ends closes every span opened after it,
        // and a hard boundary or nonempty gap closes them all.
        let ending = if hard[boundary] || !gaps[boundary].is_empty() {
            Some(0)
        } else {
            stack.iter().position(|&span| !wanted.has(spans[span].mark))
        };
        if let Some(depth) = ending {
            for span in stack.drain(depth..).rev() {
                spans[span].close = boundary;
                closes[boundary].push(span);
            }
        }
        encloses[boundary].clone_from(&stack);
        let mut starting: Vec<Mark> = Mark::ALL
            .into_iter()
            .filter(|&mark| wanted.has(mark) && !stack.iter().any(|&span| spans[span].mark == mark))
            .collect();
        // The longest lasting mark goes outermost, so it need not be closed
        // and reopened when a shorter one ends. Every mark ends at the next
        // hard boundary or nonempty gap.
        starting.sort_by_key(|&mark| {
            Reverse(
                cores[boundary..]
                    .iter()
                    .enumerate()
                    .take_while(|&(at, (_, marks))| {
                        marks.has(mark)
                            && (at == 0 || (!hard[boundary + at] && gaps[boundary + at].is_empty()))
                    })
                    .count(),
            )
        });
        for mark in starting {
            stack.push(spans.len());
            opens[boundary].push(spans.len());
            spans.push(Span {
                mark,
                open: boundary,
                close: boundaries,
                form: Form::Star,
            });
        }
    }

    // A span moves to its next form when one of its boundaries fails, which
    // changes the delimiters its other boundary and the boundaries inside it
    // see, so those are checked again. Boundaries are checked from the left,
    // so a run of spans across field boundaries alternates `**` and `__`.
    let mut pending: Vec<usize> = (0..boundaries).rev().collect();
    while let Some(boundary) = pending.pop() {
        let before = boundary
            .checked_sub(1)
            .and_then(|core| cores[core].0.chars().last());
        let after = cores
            .get(boundary)
            .and_then(|(core, _)| core.chars().next());
        let closing: Vec<(&Span, bool)> = closes[boundary]
            .iter()
            .map(|&span| (&spans[span], false))
            .collect();
        let opening: Vec<(&Span, bool)> = opens[boundary]
            .iter()
            .map(|&span| (&spans[span], true))
            .collect();
        let enclosed: Vec<char> = encloses[boundary]
            .iter()
            .map(|&span| spans[span].delimiter_character())
            .collect();
        let gap = &gaps[boundary];
        let holds = if gap.is_empty() {
            delimiters_hold(before, &[closing, opening].concat(), after, &enclosed)
        } else {
            delimiters_hold(before, &closing, gap.chars().next(), &enclosed)
                && delimiters_hold(gap.chars().last(), &opening, after, &enclosed)
        };
        if holds {
            continue;
        }
        // The spans that open here move first, which leaves the closing
        // delimiters in place, and the closing ones only when every opening
        // one is already HTML.
        let movable = |list: &Vec<usize>| -> Vec<usize> {
            list.iter()
                .copied()
                .filter(|&span| spans[span].form != Form::Html)
                .collect()
        };
        let mut moving = movable(&opens[boundary]);
        if moving.is_empty() {
            moving = movable(&closes[boundary]);
        }
        // A new delimiter character changes what the boundaries inside the
        // span see enclosing them, so all of them are checked again.
        for span in moving {
            spans[span].escalate();
            pending.extend(spans[span].open..=spans[span].close);
        }
    }

    let mut out = String::new();
    for boundary in 0..boundaries {
        for &span in &closes[boundary] {
            if spans[span].form == Form::Html {
                out.push_str(&format!("</{}>", spans[span].mark.tag()));
            } else {
                out.push_str(spans[span].delimiter());
            }
        }
        out.push_str(&gaps[boundary]);
        for &span in &opens[boundary] {
            if spans[span].form == Form::Html {
                out.push_str(&format!("<{}>", spans[span].mark.tag()));
            } else {
                out.push_str(spans[span].delimiter());
            }
        }
        if let Some((core, _)) = cores.get(boundary) {
            out.push_str(core);
        }
    }
    out
}

/// How a delimiter run sees the character on one side of it.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Flank {
    Whitespace,
    Punctuation,
    Other,
}

impl Flank {
    /// The readings of a character. `None` is the edge of the inline text,
    /// which counts as whitespace. cmark-gfm does not count `~` as
    /// punctuation, unlike the CommonMark spec, and CommonMark versions
    /// differ on which other Unicode symbols are, so those are read both ways.
    /// So are the line tabulation, next line, line separator and paragraph
    /// separator, whitespace to pulldown-cmark but not to cmark-gfm, and the
    /// circled and squared Latin letters, symbols to pulldown-cmark but
    /// letters to cmark-gfm.
    fn of(character: Option<char>) -> &'static [Flank] {
        match character {
            None => &[Flank::Whitespace],
            Some('\u{b}' | '\u{85}' | '\u{2028}' | '\u{2029}') => {
                &[Flank::Whitespace, Flank::Other]
            }
            Some(c) if c.is_whitespace() => &[Flank::Whitespace],
            Some(
                '\u{24b6}'..='\u{24e9}'
                | '\u{1f130}'..='\u{1f149}'
                | '\u{1f150}'..='\u{1f169}'
                | '\u{1f170}'..='\u{1f189}',
            ) => &[Flank::Punctuation, Flank::Other],
            Some(c) if c.is_alphanumeric() => &[Flank::Other],
            Some(c) if c.is_ascii_punctuation() && c != '~' => &[Flank::Punctuation],
            Some(_) => &[Flank::Punctuation, Flank::Other],
        }
    }
}

/// Whether CommonMark reads each delimiter in `tokens`, written between the
/// characters `before` and `after`, as the opener or closer it is meant to
/// be. `enclosed` holds the delimiter character of each span that stays open
/// across the boundary.
///
/// Neighbouring delimiters of the same character form one delimiter run. A
/// run that closes must be right-flanking and one that opens left-flanking.
/// A run that is both could close an enclosing span of its character, or
/// one opened by an earlier run that also closed at the same boundary,
/// instead of opening, and past three characters the rule of three can pair
/// it differently. A `~` run must be exactly `~~`. Every reading of a
/// neighbouring character must hold.
fn delimiters_hold(
    before: Option<char>,
    tokens: &[(&Span, bool)],
    after: Option<char>,
    enclosed: &[char],
) -> bool {
    // A neighbouring token is an HTML tag or a delimiter of the other character.
    let neighbour = |span: &Span| Flank::of(Some(span.delimiter_character()));
    // The characters of runs that closed and opened earlier at this
    // boundary. An HTML tag splits the delimiters here into several runs,
    // and a later run of the same character can close what such a run
    // opened, because the rule of three lets a run of length 3 pair with one
    // of length 1 or 2. A run that only opens holds the other mark of its
    // character, and the rule of three refuses that pair.
    let mut opened: Vec<char> = Vec::new();

    let mut start = 0;
    while start < tokens.len() {
        let (span, _) = tokens[start];
        if span.form == Form::Html {
            start += 1;
            continue;
        }
        let delimiter = span.delimiter_character();
        let mut end = start;
        while end < tokens.len()
            && tokens[end].0.form != Form::Html
            && tokens[end].0.delimiter_character() == delimiter
        {
            end += 1;
        }
        let run = &tokens[start..end];
        let previous = start
            .checked_sub(1)
            .map_or(Flank::of(before), |index| neighbour(tokens[index].0));
        let next = tokens
            .get(end)
            .map_or(Flank::of(after), |(span, _)| neighbour(span));
        let length: usize = run.iter().map(|(span, _)| span.delimiter().len()).sum();
        let closes = run.iter().any(|&(_, opens)| !opens);
        let opens = run.iter().any(|&(_, opens)| opens);
        // A mark that closes and opens again within one run, at a field
        // boundary, leaves a run that both closes and opens, which the rule
        // of three can refuse to pair with its opener, as in `*x**y*`.
        if run.iter().any(|&(closing, opening)| {
            !opening
                && run
                    .iter()
                    .any(|&(other, again)| again && other.mark == closing.mark)
        }) {
            return false;
        }
        for &previous in previous {
            for &next in next {
                let left = next != Flank::Whitespace
                    && (next != Flank::Punctuation || previous != Flank::Other);
                let right = previous != Flank::Whitespace
                    && (previous != Flank::Punctuation || next != Flank::Other);
                // `_` also may not open or close inside a word.
                let can_open =
                    left && (delimiter != '_' || !right || previous == Flank::Punctuation);
                let can_close = right && (delimiter != '_' || !left || next == Flank::Punctuation);
                if (closes && !can_close)
                    || (opens && !can_open)
                    || (opens
                        && can_close
                        && delimiter != '~'
                        && (enclosed.contains(&delimiter) || opened.contains(&delimiter)))
                    || (left && right && length > 3)
                    || (delimiter == '~' && length != 2)
                {
                    return false;
                }
            }
        }
        if opens && closes {
            opened.push(delimiter);
        }
        start = end;
    }
    true
}

/// Emit a table as a GFM pipe table.
fn emit_table(
    out: &mut String,
    tbl: &CT_Tbl,
    styles: &CT_Styles,
    hyperlink_urls: &HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
) {
    if tbl.rows().is_empty() {
        return;
    }

    // Collect all rows as cell text vectors
    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut max_cols = 0;

    // Rows and cells that content controls wrap are written in place.
    for row in tbl
        .rows()
        .into_iter()
        .filter(|row| !row.accepted_view_removes())
    {
        let mut cells: Vec<String> = Vec::new();
        for cell in row.cells() {
            let text = collect_cell_text(cell, styles, hyperlink_urls, images);
            cells.push(text);
        }
        if cells.len() > max_cols {
            max_cols = cells.len();
        }
        rows.push(cells);
    }

    if rows.is_empty() || max_cols == 0 {
        return;
    }

    // Pad rows to same length
    for row in &mut rows {
        while row.len() < max_cols {
            row.push(String::new());
        }
    }

    // Emit header row (first row)
    out.push('|');
    for cell in &rows[0] {
        out.push_str(&format!(" {} |", cell.trim()));
    }
    out.push('\n');

    // Emit separator
    out.push('|');
    let header_cells = tbl
        .rows()
        .into_iter()
        .find(|row| !row.accepted_view_removes())
        .map(|row| row.cells())
        .unwrap_or_default();
    for column in 0..max_cols {
        let alignment = header_cells
            .get(column)
            .and_then(|cell| cell.paragraphs().first().copied())
            .and_then(|paragraph| paragraph.properties.as_ref())
            .and_then(|properties| properties.jc);
        out.push_str(match alignment {
            Some(rdocx_oxml::shared::ST_Jc::Center) => " :---: |",
            Some(rdocx_oxml::shared::ST_Jc::Right | rdocx_oxml::shared::ST_Jc::End) => " ---: |",
            Some(rdocx_oxml::shared::ST_Jc::Left | rdocx_oxml::shared::ST_Jc::Start) => " :--- |",
            _ => " --- |",
        });
    }
    out.push('\n');

    // Emit data rows
    for row in rows.iter().skip(1) {
        out.push('|');
        for cell in row {
            out.push_str(&format!(" {} |", cell.trim()));
        }
        out.push('\n');
    }

    out.push('\n');
}

/// Collect text from a table cell.
fn collect_cell_text(
    cell: &rdocx_oxml::table::CT_Tc,
    styles: &CT_Styles,
    hyperlink_urls: &HashMap<String, String>,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
) -> String {
    let mut parts = Vec::new();

    for block in cell_blocks(cell) {
        match block {
            Block::Paragraph(p, boundaries) => {
                // A pipe table row is one line, so breaks inside a cell are
                // written as HTML line breaks. A pipe would end the cell, in
                // a link destination too, so every pipe is escaped, and GFM
                // removes the escape before it reads the cell's inlines.
                let text =
                    collect_paragraph_text(&p, styles, hyperlink_urls, images, &boundaries, false);
                let trimmed = one_line(&text).replace('|', "\\|");
                if !trimmed.is_empty() {
                    parts.push(trimmed);
                }
            }
            Block::Table(table) if table.accepted_view_removes() => {}
            Block::Table(_) => {
                parts.push("(nested table)".to_string());
            }
        }
    }

    parts.join(" ")
}

fn emit_chart_table(out: &mut String, chart: &crate::ChartTable) {
    let escaped = |text: &str| {
        let mut result = String::new();
        for (index, ch) in text.char_indices() {
            if ch == '|' {
                result.push('\\');
            }
            push_escaped(&mut result, ch, &text[index + ch.len_utf8()..]);
        }
        // A row is one line, as body cells are, so each line ending, a lone
        // carriage return included, is an HTML line break.
        result.replace("\r\n", "<br>").replace(['\r', '\n'], "<br>")
    };
    if let Some(title) = chart.title.as_ref().filter(|title| !title.is_empty()) {
        out.push_str(&escape_block_starts(&escaped(title), true));
        out.push_str("\n\n");
    }
    for (index, row) in chart.rows().iter().enumerate() {
        out.push('|');
        for cell in row {
            out.push_str(&format!(" {} |", escaped(cell)));
        }
        out.push('\n');
        if index == 0 {
            out.push('|');
            for _ in row {
                out.push_str(" --- |");
            }
            out.push('\n');
        }
    }
    out.push('\n');
}

#[cfg(test)]
#[test]
fn f370_plain_gaps_end_every_mark_before_their_exact_bytes() {
    fn marks(bits: u8) -> Marks {
        Marks {
            bold: bits & 1 != 0,
            italic: bits & 2 != 0,
            strike: bits & 4 != 0,
            code: false,
        }
    }
    let forms = [
        (0, "a", "b"),
        (1, "**a**", "**b**"),
        (2, "*a*", "*b*"),
        (3, "***a***", "***b***"),
        (4, "~~a~~", "~~b~~"),
        (5, "**~~a~~**", "**~~b~~**"),
        (6, "*~~a~~*", "*~~b~~*"),
        (7, "***~~a~~***", "***~~b~~***"),
    ];
    let mut wrong = Vec::new();
    for (bits, left, right) in forms {
        for gap in [" ", "  ", "\t", " \t "] {
            let actual = render_inline(&[
                ("a".into(), marks(bits)),
                (gap.into(), Marks::default()),
                ("b".into(), marks(bits)),
            ]);
            let expected = format!("{left}{gap}{right}");
            eprintln!(
                "F370_DIRECT bits={bits} gap={gap:?} expected={expected:?} actual={actual:?}"
            );
            if actual != expected {
                wrong.push((bits, gap, expected, actual));
            }
        }
    }
    let partial = render_inline(&[
        ("a".into(), marks(3)),
        (" ".into(), Marks::default()),
        ("b".into(), marks(6)),
    ]);
    eprintln!(
        "F370_PARTIAL actual={partial:?} expected={:?}",
        "***a*** *~~b~~*"
    );
    assert_eq!(partial, "***a*** *~~b~~*");
    assert!(wrong.is_empty(), "plain gap mark/byte mismatches {wrong:?}");
}

#[cfg(test)]
#[test]
fn f370_internal_code_empty_and_real_hard_boundaries_keep_their_contract() {
    let bold = Marks {
        bold: true,
        ..Marks::default()
    };
    let code = Marks {
        code: true,
        ..Marks::default()
    };
    for (name, pieces, expected) in [
        (
            "empty gap joins",
            vec![("a".into(), bold), ("b".into(), bold)],
            "**ab**",
        ),
        (
            "internal marked core",
            vec![("a b".into(), bold)],
            "**a b**",
        ),
        (
            "code internal bytes",
            vec![("a  b\tc".into(), code)],
            "`a  b\tc`",
        ),
        (
            "touching code",
            vec![("a".into(), code), ("b".into(), code)],
            "`ab`",
        ),
        (
            "code across real hard marker",
            vec![
                ("a".into(), code),
                (String::new(), Marks::default()),
                ("b".into(), code),
            ],
            "`ab`",
        ),
        (
            "actual hard marker",
            vec![
                ("a".into(), bold),
                (String::new(), Marks::default()),
                ("b".into(), bold),
            ],
            "**a**__b__",
        ),
        (
            "piece edge whitespace",
            vec![(" a ".into(), bold)],
            " **a** ",
        ),
        ("whitespace only", vec![(" \t".into(), bold)], " \t"),
    ] {
        let actual = render_inline(&pieces);
        eprintln!("F370_CONTROL {name} expected={expected:?} actual={actual:?}");
        assert_eq!(actual, expected, "{name}");
    }
}

#[cfg(test)]
mod fx345_ruby_tests {
    use super::*;
    use rdocx_oxml::document::CT_Document;
    use rdocx_oxml::drawing::{CT_Drawing, CT_Inline};
    use rdocx_oxml::properties::CT_RPr;
    use rdocx_oxml::ruby::{CT_Ruby, CT_RubyPr, ST_RubyAlign};
    use rdocx_oxml::styles::CT_Styles;
    use rdocx_oxml::text::{
        BreakType, CT_P, CT_R, Field, FieldForm, HyperlinkSpan, RunContent, SpecialCharacter,
    };
    use rdocx_oxml::units::HalfPoint;

    const W_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    fn complete_ruby_pr() -> CT_RubyPr {
        CT_RubyPr {
            align: Some(ST_RubyAlign::Center),
            hps: Some(HalfPoint(10)),
            hps_raise: Some(22),
            hps_base_text: Some(HalfPoint(22)),
            language: Some("ja-JP".to_owned()),
            dirty: None,
            raw_xml: Vec::new(),
        }
    }

    fn make_ruby(base: Vec<CT_R>, rt: Vec<CT_R>) -> CT_Ruby {
        CT_Ruby::from_parts(Some(complete_ruby_pr()), rt, base)
    }

    fn make_ruby_run(base: Vec<CT_R>, rt: Vec<CT_R>, rpr: Option<CT_RPr>) -> CT_R {
        let mut run = CT_R::new("");
        run.properties = rpr;
        run.content = vec![RunContent::Ruby(make_ruby(base, rt))];
        run
    }

    fn make_run(text: &str, rpr: Option<CT_RPr>) -> CT_R {
        let mut run = CT_R::new(text);
        run.properties = rpr;
        run
    }

    fn code_rpr() -> CT_RPr {
        CT_RPr {
            style_id: Some("HTMLCode".to_owned()),
            ..CT_RPr::default()
        }
    }

    fn bold_rpr(val: bool) -> CT_RPr {
        CT_RPr {
            bold: Some(val),
            ..CT_RPr::default()
        }
    }

    fn input_from_paragraphs(
        paragraphs: Vec<CT_P>,
        styles: CT_Styles,
        hyperlink_urls: HashMap<String, String>,
        images: HashMap<String, crate::ImageData>,
    ) -> HtmlInput {
        let mut document = CT_Document::new();
        for p in paragraphs {
            document.body.add_paragraph(p);
        }
        HtmlInput {
            document,
            styles,
            numbering: None,
            images,
            hyperlink_urls,
        }
    }

    fn styles_with_code_and_pre() -> CT_Styles {
        CT_Styles::new_default()
    }

    fn parse_paragraph(body_inner_xml: &str) -> CT_P {
        let xml = format!(r#"<w:p xmlns:w="{W_NS}">{body_inner_xml}</w:p>"#);
        CT_P::from_xml_fragment(xml.as_bytes()).expect("valid w:p XML fragment")
    }

    fn render_para(p: CT_P) -> String {
        let input = input_from_paragraphs(
            vec![p],
            styles_with_code_and_pre(),
            HashMap::new(),
            HashMap::new(),
        );
        crate::to_markdown(&input)
    }

    #[test]
    fn ruby_markdown_keeps_owned_reading_pieces() {
        // A1: Authored run-owned Ruby with surrounding L and R.
        let mut p = CT_P::new();
        p.runs.push(CT_R::new("L"));
        p.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![CT_R::new("READING")],
            None,
        ));
        p.runs.push(CT_R::new("R"));
        assert_eq!(
            p.text(),
            "LBASER",
            "provider base projection must already work"
        );
        assert_eq!(render_para(p), "LBASE (READING)R\n\n");

        // A1: Schema-valid imported run-owned Ruby.
        let imported = parse_paragraph(concat!(
            r#"<w:r><w:t>L</w:t></w:r>"#,
            r#"<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>READING</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>"#,
            r#"<w:r><w:t>R</w:t></w:r>"#,
        ));
        assert_eq!(imported.text(), "LBASER");
        assert_eq!(render_para(imported), "LBASE (READING)R\n\n");

        // A2: Mixed single outer run L / Ruby1 / M / Ruby2 / R and multi-run base & rt.
        let mut mixed = CT_P::new();
        let mut outer = CT_R::new("");
        outer.content = vec![
            RunContent::Text(rdocx_oxml::text::CT_Text::new("L")),
            RunContent::Ruby(make_ruby(
                vec![CT_R::new("B1"), CT_R::new("B2")],
                vec![CT_R::new("R1"), CT_R::new("R2")],
            )),
            RunContent::Text(rdocx_oxml::text::CT_Text::new("M")),
            RunContent::Ruby(make_ruby(vec![CT_R::new("C")], vec![CT_R::new("S")])),
            RunContent::Text(rdocx_oxml::text::CT_Text::new("R")),
        ];
        mixed.runs.push(outer);
        assert_eq!(render_para(mixed), "LB1B2 (R1R2)MC (S)R\n\n");

        // A2: Empty cases (zero rt runs, empty text rt, formatting-only rt, unresolved image rt,
        // empty base + nonempty rt, both empty, whitespace-only rt, break in rt, resolved image rt).
        let empty_cases: Vec<(&str, Vec<CT_R>, Vec<CT_R>, &str)> = vec![
            ("zero rt runs", vec![CT_R::new("BASE")], vec![], "BASE\n\n"),
            (
                "empty text rt",
                vec![CT_R::new("BASE")],
                vec![CT_R::new("")],
                "BASE\n\n",
            ),
            (
                "formatting-only rt",
                vec![CT_R::new("BASE")],
                vec![make_run("", Some(bold_rpr(true)))],
                "BASE\n\n",
            ),
            (
                "empty base nonempty rt",
                vec![],
                vec![CT_R::new("READING")],
                "(READING)\n\n",
            ),
            (
                "empty text base nonempty rt",
                vec![CT_R::new("")],
                vec![CT_R::new("READING")],
                "(READING)\n\n",
            ),
            ("both empty", vec![], vec![], "\n"),
            (
                "whitespace-only rt preserved",
                vec![CT_R::new("BASE")],
                vec![CT_R::new(" ")],
                "BASE ( )\n\n",
            ),
            (
                "empty base whitespace-only rt",
                vec![],
                vec![CT_R::new(" ")],
                "( )\n\n",
            ),
        ];
        for (name, base, rt, expected) in empty_cases {
            let mut para = CT_P::new();
            para.runs.push(make_ruby_run(base, rt, None));
            assert_eq!(render_para(para), expected, "empty case: {name}");
        }

        // Unresolved vs resolved image in rt.
        let mut inline_img = CT_Inline::new("rIdImg", 100, 100);
        inline_img.description = Some("pic".to_owned());
        let mut draw_run = CT_R::new("");
        draw_run.content = vec![RunContent::Drawing(CT_Drawing::inline(inline_img))];
        let mut para_missing_img = CT_P::new();
        para_missing_img.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![draw_run.clone()],
            None,
        ));
        assert_eq!(
            render_para(para_missing_img),
            "BASE\n\n",
            "unresolved image-only rt must not emit empty parentheses"
        );
        let mut images = HashMap::new();
        images.insert(
            "rIdImg".to_owned(),
            crate::ImageData {
                data: vec![1, 2, 3],
                content_type: "image/png".to_owned(),
            },
        );
        let mut para_resolved_img = CT_P::new();
        para_resolved_img
            .runs
            .push(make_ruby_run(vec![CT_R::new("BASE")], vec![draw_run], None));
        let resolved_input = input_from_paragraphs(
            vec![para_resolved_img],
            styles_with_code_and_pre(),
            HashMap::new(),
            images,
        );
        assert_eq!(
            crate::to_markdown(&resolved_input),
            "BASE (![pic](data:image/png;base64,AQID))\n\n"
        );

        // Break in rt: paragraph vs heading.
        let mut br_run = CT_R::new("");
        br_run.content = vec![RunContent::Break(BreakType::Line)];
        let mut para_br = CT_P::new();
        para_br.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![br_run.clone()],
            None,
        ));
        assert_eq!(render_para(para_br), "BASE (  \n)\n\n");

        let mut heading_br = CT_P::new();
        heading_br.properties = Some(CT_PPr {
            style_id: Some("Heading1".to_owned()),
            ..CT_PPr::default()
        });
        heading_br
            .runs
            .push(make_ruby_run(vec![CT_R::new("BASE")], vec![br_run], None));
        assert_eq!(render_para(heading_br), "# BASE (<br>)\n\n");

        // A3 & Q-S961-INT-2316: Row 19 (all-bold), Row 20 (bold rt only), Row 22 (outer bold, rt explicit false).
        let styles = styles_with_code_and_pre();
        let urls = HashMap::new();
        let empty_imgs = HashMap::new();
        let bold = Marks {
            bold: true,
            ..Marks::default()
        };

        // Row 19: outer bold, inherited base and rt -> 4 exact pieces + **BASE** **(READING)**
        let mut row19 = CT_P::new();
        row19.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![CT_R::new("READING")],
            Some(bold_rpr(true)),
        ));
        let mut enc19 = crate::emitter::InlineImageEncoding::new(&empty_imgs);
        let segs19 = collect_paragraph_segments(&row19, &styles, &urls, &mut enc19, &[], None);
        assert_eq!(
            segs19,
            vec![(
                None,
                vec![
                    ("BASE".to_owned(), bold),
                    (" (".to_owned(), bold),
                    ("READING".to_owned(), bold),
                    (")".to_owned(), bold),
                ]
            )]
        );
        assert_eq!(render_para(row19), "**BASE** **(READING)**\n\n");

        // Row 20: plain outer, bold rt -> BASE (**READING**)
        let mut row20 = CT_P::new();
        row20.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![make_run("READING", Some(bold_rpr(true)))],
            None,
        ));
        assert_eq!(render_para(row20), "BASE (**READING**)\n\n");

        // Row 22: outer bold, explicit bold=false on rt -> 4 exact pieces + **BASE** <strong>(</strong>READING<strong>)</strong>
        let mut row22 = CT_P::new();
        row22.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![make_run("READING", Some(bold_rpr(false)))],
            Some(bold_rpr(true)),
        ));
        let mut enc22 = crate::emitter::InlineImageEncoding::new(&empty_imgs);
        let segs22 = collect_paragraph_segments(&row22, &styles, &urls, &mut enc22, &[], None);
        assert_eq!(
            segs22,
            vec![(
                None,
                vec![
                    ("BASE".to_owned(), bold),
                    (" (".to_owned(), bold),
                    ("READING".to_owned(), Marks::default()),
                    (")".to_owned(), bold),
                ]
            )]
        );
        assert_eq!(
            render_para(row22),
            "**BASE** <strong>(</strong>READING<strong>)</strong>\n\n"
        );

        // No fabricated hard boundary before a Ruby run: bold L + bold Ruby + bold R stays merged on left & right.
        let mut merged_bold = CT_P::new();
        merged_bold.runs.push(make_run("L", Some(bold_rpr(true))));
        merged_bold.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![CT_R::new("READING")],
            Some(bold_rpr(true)),
        ));
        merged_bold.runs.push(make_run("R", Some(bold_rpr(true))));
        assert_eq!(render_para(merged_bold), "**LBASE** **(READING)R**\n\n");

        // Italic, bold+italic, strike, and explicit italic=false / strike=false overrides.
        let mut outer_all_marks = CT_P::new();
        outer_all_marks.runs.push(make_ruby_run(
            vec![make_run(
                "BASE",
                Some(CT_RPr {
                    italic: Some(false),
                    ..CT_RPr::default()
                }),
            )],
            vec![make_run(
                "READING",
                Some(CT_RPr {
                    strike: Some(false),
                    ..CT_RPr::default()
                }),
            )],
            Some(CT_RPr {
                bold: Some(true),
                italic: Some(true),
                strike: Some(true),
                ..CT_RPr::default()
            }),
        ));
        assert_eq!(
            render_para(outer_all_marks),
            "**~~BASE~~** ***<del>(</del>READING<del>)</del>***\n\n"
        );

        // A3: Hyperlink containing Ruby (and empty Ruby in hyperlink emits no link).
        let mut link_p = CT_P::new();
        link_p.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![CT_R::new("READING")],
            None,
        ));
        link_p.hyperlinks.push(HyperlinkSpan {
            rel_id: Some("rId1".to_owned()),
            anchor: None,
            tooltip: None,
            doc_location: None,
            run_start: 0,
            run_end: 1,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });
        let mut hurls = HashMap::new();
        hurls.insert("rId1".to_owned(), "https://example.com".to_owned());
        let link_in = input_from_paragraphs(
            vec![link_p],
            styles_with_code_and_pre(),
            hurls.clone(),
            HashMap::new(),
        );
        assert_eq!(
            crate::to_markdown(&link_in),
            "[BASE (READING)](https://example.com)\n\n"
        );

        let mut empty_link_p = CT_P::new();
        empty_link_p.runs.push(make_ruby_run(vec![], vec![], None));
        empty_link_p.hyperlinks.push(HyperlinkSpan {
            rel_id: Some("rId1".to_owned()),
            anchor: None,
            tooltip: None,
            doc_location: None,
            run_start: 0,
            run_end: 1,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });
        let empty_link_in = input_from_paragraphs(
            vec![empty_link_p],
            styles_with_code_and_pre(),
            hurls,
            HashMap::new(),
        );
        assert_eq!(crate::to_markdown(&empty_link_in), "\n");

        // A4: Outer code run with Ruby (raw reading form inside one code span, no Markdown escaping),
        // specials & breaks in outer code, and ordinary Ruby with child code runs.
        let mut outer_code = CT_P::new();
        let mut code_r = CT_R::new("");
        code_r.properties = Some(code_rpr());
        let mut nb_run = CT_R::new("a*b");
        nb_run.content.push(RunContent::SpecialCharacter(
            SpecialCharacter::NoBreakHyphen,
        ));
        nb_run
            .content
            .push(RunContent::Text(rdocx_oxml::text::CT_Text::new("c`d")));
        let mut rt_code_special = CT_R::new("x");
        rt_code_special
            .content
            .push(RunContent::Break(BreakType::Line));
        rt_code_special
            .content
            .push(RunContent::Text(rdocx_oxml::text::CT_Text::new(
                "y\u{2011}z",
            )));
        code_r.content = vec![
            RunContent::Text(rdocx_oxml::text::CT_Text::new("L")),
            RunContent::Ruby(make_ruby(vec![nb_run], vec![rt_code_special])),
            RunContent::Text(rdocx_oxml::text::CT_Text::new("R")),
        ];
        outer_code.runs.push(code_r.clone());
        assert_eq!(render_para(outer_code), "``La*b-c`d (x y\u{2011}z)R``\n\n");

        // Direct collect_run_pieces on code run with Ruby and Field (proves no wildcard drop).
        let mut direct_code = CT_R::new("");
        direct_code.properties = Some(code_rpr());
        let simple_f = Field::from_raw("PAGE", FieldForm::Complex, vec![CT_R::new("7")]).unwrap();
        direct_code.content = vec![
            RunContent::Ruby(make_ruby(vec![CT_R::new("B")], vec![CT_R::new("R")])),
            RunContent::Field(simple_f),
        ];
        let mut direct_pieces = Vec::new();
        let mut direct_enc = crate::emitter::InlineImageEncoding::new(&empty_imgs);
        collect_run_pieces(
            &direct_code,
            &styles,
            &urls,
            &mut direct_enc,
            &mut direct_pieces,
            "",
            Marks::default(),
            false,
        );
        assert_eq!(render_inline(&direct_pieces), "`B (R)7`");

        // Ordinary Ruby with separate child code runs in base and rt:
        // touching plain code runs join under F337, while distinct bold-code vs plain-code stay separate.
        let mut child_code = CT_P::new();
        child_code.runs.push(make_ruby_run(
            vec![
                make_run("a", Some(code_rpr())),
                make_run("b", Some(code_rpr())),
            ],
            vec![make_run("c*d", Some(code_rpr()))],
            None,
        ));
        assert_eq!(render_para(child_code), "`ab` (`c*d`)\n\n");

        let mut distinct_child_code = CT_P::new();
        distinct_child_code.runs.push(make_ruby_run(
            vec![
                make_run(
                    "a",
                    Some(CT_RPr {
                        bold: Some(true),
                        style_id: Some("HTMLCode".to_owned()),
                        ..CT_RPr::default()
                    }),
                ),
                make_run("b", Some(code_rpr())),
            ],
            vec![make_run("r", Some(code_rpr()))],
            None,
        ));
        assert_eq!(render_para(distinct_child_code), "**`a`**`b` (`r`)\n\n");

        // A5: Literal/entity boundary adversaries.
        let entity_cases: Vec<(&str, Vec<CT_R>, &str)> = vec![
            (
                "ampersand before ruby base completing entity",
                vec![
                    CT_R::new("&"),
                    make_ruby_run(vec![CT_R::new("amp;")], vec![CT_R::new("READING")], None),
                ],
                "\\&amp; (READING)\n\n",
            ),
            (
                "ampersand before ruby split by space-paren does not form entity",
                vec![
                    CT_R::new("&"),
                    make_ruby_run(vec![CT_R::new("am")], vec![CT_R::new("p;")], None),
                ],
                "&am (p;)\n\n",
            ),
            (
                "ampersand before ruby with empty rt continues into following run",
                vec![
                    CT_R::new("&"),
                    make_ruby_run(vec![CT_R::new("am")], vec![], None),
                    CT_R::new("p;"),
                ],
                "\\&amp;\n\n",
            ),
            (
                "ampersand before empty-base ruby blocked by open paren",
                vec![
                    CT_R::new("&"),
                    make_ruby_run(vec![], vec![CT_R::new("amp;")], None),
                ],
                "&(amp;)\n\n",
            ),
            (
                "ampersand at end of base with empty rt continues into following run",
                vec![
                    make_ruby_run(vec![CT_R::new("&am")], vec![], None),
                    CT_R::new("p;"),
                ],
                "\\&amp;\n\n",
            ),
            (
                "ampersand at end of base with nonempty rt blocked by space-paren",
                vec![make_ruby_run(
                    vec![CT_R::new("&am")],
                    vec![CT_R::new("p;")],
                    None,
                )],
                "&am (p;)\n\n",
            ),
            (
                "ampersand split across two rt runs escaped",
                vec![make_ruby_run(
                    vec![CT_R::new("BASE")],
                    vec![CT_R::new("&am"), CT_R::new("p;")],
                    None,
                )],
                "BASE (\\&amp;)\n\n",
            ),
            (
                "ampersand at end of rt blocked by close paren from following run",
                vec![
                    make_ruby_run(vec![CT_R::new("BASE")], vec![CT_R::new("&am")], None),
                    CT_R::new("p;"),
                ],
                "BASE (&am)p;\n\n",
            ),
            (
                "literal markup punctuation in base and rt escaped",
                vec![make_ruby_run(
                    vec![CT_R::new("[b](https://x)*_")],
                    vec![CT_R::new("![i](y)<b>~`")],
                    None,
                )],
                "\\[b\\](https://x)\\*\\_ (!\\[i\\](y)\\<b>\\~\\`)\n\n",
            ),
        ];
        for (name, runs, expected) in entity_cases {
            let mut para = CT_P::new();
            para.runs = runs;
            assert_eq!(render_para(para), expected, "entity case: {name}");
        }

        // A7: Quote, Table cell, HTMLPreformatted, HTMLQuotedPreformatted + Q-S961-INT-2310.
        let mut quote_p = CT_P::new();
        quote_p.properties = Some(CT_PPr {
            style_id: Some("Quote".to_owned()),
            ..CT_PPr::default()
        });
        quote_p.runs.push(make_ruby_run(
            vec![CT_R::new("BASE")],
            vec![CT_R::new("READING")],
            None,
        ));
        assert_eq!(render_para(quote_p), "> BASE (READING)\n\n");

        // Preformatted & QuotedPreformatted with raw Ruby (backticks, asterisks, no escaping).
        for (style_id, prefix) in [("HTMLPreformatted", ""), ("HTMLQuotedPreformatted", "> ")] {
            let mut pre = CT_P::new();
            pre.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            pre.runs.push(make_ruby_run(
                vec![CT_R::new("BASE*```")],
                vec![CT_R::new("READ_1")],
                None,
            ));
            assert_eq!(
                render_para(pre),
                format!("{prefix}````\n{prefix}BASE*``` (READ_1)\n{prefix}````\n\n"),
                "preformatted ruby in {style_id}"
            );

            // Q-S961-INT-2310: No-Ruby New Simple field must stay blank in fenced code block,
            // while mixed Ruby + unrelated New Simple + Complex keeps New Simple hidden!
            let new_simple = Field::from_raw(
                "MERGEFIELD Plain",
                FieldForm::Simple,
                vec![CT_R::new("HIDDEN")],
            )
            .unwrap();
            let mut simple_only = CT_P::new();
            simple_only.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            let mut sr = CT_R::new("");
            sr.content = vec![RunContent::Field(new_simple.clone())];
            simple_only.runs.push(sr.clone());
            assert_eq!(simple_only.text(), "", "old accepted.text for New Simple");
            assert_eq!(
                render_para(simple_only),
                format!("{prefix}```\n{prefix}\n{prefix}```\n\n"),
                "Q2310 no-Ruby New Simple must stay blank in {style_id}"
            );

            let complex_keep =
                Field::from_raw("PAGE", FieldForm::Complex, vec![CT_R::new("KEEP")]).unwrap();
            let mut cr = CT_R::new("");
            cr.content = vec![RunContent::Field(complex_keep)];
            let mut mixed_pre = CT_P::new();
            mixed_pre.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            mixed_pre.runs = vec![
                CT_R::new("L"),
                sr,
                CT_R::new("M"),
                make_ruby_run(vec![CT_R::new("BASE")], vec![CT_R::new("READING")], None),
                CT_R::new("N"),
                cr,
                CT_R::new("R"),
            ];
            assert_eq!(
                render_para(mixed_pre),
                format!("{prefix}```\n{prefix}LMBASE (READING)NKEEPR\n{prefix}```\n\n"),
                "Q2310 mixed Ruby + unrelated New Simple + Complex in {style_id}"
            );

            // Q-S961-INT-2310: Unchanged Parsed Simple keeps its expanded text in fenced block,
            // while Changed Parsed Simple stays blank per old accepted.text() visibility!
            let mut unchanged_parsed_simple = parse_paragraph(
                r#"<w:fldSimple w:instr=" MERGEFIELD Plain "><w:r><w:t>TEXT</w:t></w:r></w:fldSimple>"#,
            );
            unchanged_parsed_simple.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            assert_eq!(
                unchanged_parsed_simple
                    .accepted_view_with_field_owners()
                    .0
                    .text(),
                "TEXT"
            );
            assert_eq!(
                render_para(unchanged_parsed_simple),
                format!("{prefix}```\n{prefix}TEXT\n{prefix}```\n\n"),
                "Q2310 unchanged Parsed Simple keeps expanded text in {style_id}"
            );

            let mut changed_parsed_simple = parse_paragraph(
                r#"<w:fldSimple w:instr=" MERGEFIELD Plain "><w:ins w:id="1" w:author="a"><w:r><w:t>OLD</w:t></w:r></w:ins></w:fldSimple>"#,
            );
            changed_parsed_simple.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            if let RunContent::Field(ref mut f) = changed_parsed_simple.runs[0].content[0] {
                f.instruction.name = "DOCPROPERTY".to_owned();
            }
            assert_eq!(
                changed_parsed_simple
                    .accepted_view_with_field_owners()
                    .0
                    .text(),
                ""
            );
            assert_eq!(
                render_para(changed_parsed_simple),
                format!("{prefix}```\n{prefix}\n{prefix}```\n\n"),
                "Q2310 changed ordered Parsed Simple stays blank in {style_id}"
            );
        }
    }

    #[test]
    fn ruby_markdown_field_preparation_preserves_current_ruby_and_fallbacks() {
        // 1. Complex Field children inside BOTH base and rt, including edited child cache.
        let mut base_child =
            Field::from_raw("PAGE", FieldForm::Complex, vec![CT_R::new("B_OLD")]).unwrap();
        base_child.cached_result = "B_NEW".to_owned();
        let mut rt_child =
            Field::from_raw("PAGE", FieldForm::Complex, vec![CT_R::new("R_OLD")]).unwrap();
        rt_child.cached_result = "R_NEW".to_owned();
        let mut b_run = CT_R::new("");
        b_run.content = vec![RunContent::Field(base_child)];
        let mut r_run = CT_R::new("");
        r_run.content = vec![RunContent::Field(rt_child)];
        let mut p_inner_fields = CT_P::new();
        p_inner_fields
            .runs
            .push(make_ruby_run(vec![b_run], vec![r_run], None));
        assert_eq!(render_para(p_inner_fields), "B\\_NEW (R\\_NEW)\n\n");

        // 2. Ruby inside BOTH Simple and Complex OUTER Fields (including noncontiguous ordered revision runs),
        //    plus explicit parent scalar override and real locked refusal.
        for form in [FieldForm::Simple, FieldForm::Complex] {
            let ruby_r = make_ruby_run(vec![CT_R::new("BASE")], vec![CT_R::new("READING")], None);
            let outer_field = Field::from_raw("REF target", form, vec![ruby_r.clone()]).unwrap();
            let prepared = crate::emitter::prepare_field_display(&outer_field)
                .expect("valid Ruby outer field must prepare");
            assert!(
                prepared.cached_result_runs().is_some_and(|runs| runs
                    .iter()
                    .any(|r| r.content.iter().any(|c| matches!(c, RunContent::Ruby(_))))),
                "prepared {form:?} outer field must retain typed Ruby"
            );

            // Ordinary paragraph + reference lookahead before field!
            let mut p_outer = CT_P::new();
            let mut fr = CT_R::new("");
            fr.content = vec![RunContent::Field(outer_field.clone())];
            p_outer.runs = vec![CT_R::new("L"), fr.clone(), CT_R::new("R")];
            assert_eq!(
                render_para(p_outer),
                "LBASE (READING)R\n\n",
                "outer {form:?} field containing Ruby"
            );

            // Reference lookahead before Field containing Ruby:
            // & before Field(Ruby("amp;", "READING")) -> \&amp; (READING)
            let amp_ruby_field = Field::from_raw(
                "REF target",
                form,
                vec![make_ruby_run(
                    vec![CT_R::new("amp;")],
                    vec![CT_R::new("READING")],
                    None,
                )],
            )
            .unwrap();
            let mut p_ref = CT_P::new();
            let mut afr = CT_R::new("");
            afr.content = vec![RunContent::Field(amp_ruby_field)];
            p_ref.runs = vec![CT_R::new("&"), afr];
            assert_eq!(render_para(p_ref), "\\&amp; (READING)\n\n");

            // Explicit parent scalar override suppresses cached Ruby annotation.
            let mut overridden = outer_field.clone();
            overridden.cached_result = "CURRENT".to_owned();
            let mut p_over = CT_P::new();
            let mut or = CT_R::new("");
            or.content = vec![RunContent::Field(overridden.clone())];
            p_over.runs.push(or);
            assert_eq!(
                render_para(p_over),
                "CURRENT\n\n",
                "scalar override on {form:?} must not resurrect Ruby annotation"
            );

            // Fenced code blocks: valid Ruby outer field emits BASE (READING),
            // while scalar override uses old Simple blank / Complex CURRENT law!
            for (style_id, prefix) in [("HTMLPreformatted", ""), ("HTMLQuotedPreformatted", "> ")] {
                let mut pre_valid = CT_P::new();
                pre_valid.properties = Some(CT_PPr {
                    style_id: Some(style_id.to_owned()),
                    ..CT_PPr::default()
                });
                pre_valid.runs.push(fr.clone());
                assert_eq!(
                    render_para(pre_valid),
                    format!("{prefix}```\n{prefix}BASE (READING)\n{prefix}```\n\n"),
                    "{form:?} valid Ruby in {style_id}"
                );

                let mut pre_over = CT_P::new();
                pre_over.properties = Some(CT_PPr {
                    style_id: Some(style_id.to_owned()),
                    ..CT_PPr::default()
                });
                let mut over_run = CT_R::new("");
                over_run.content = vec![RunContent::Field(overridden.clone())];
                pre_over.runs.push(over_run);
                let expected_body = if form == FieldForm::Complex {
                    "CURRENT"
                } else {
                    ""
                };
                assert_eq!(
                    render_para(pre_over),
                    format!("{prefix}```\n{prefix}{expected_body}\n{prefix}```\n\n"),
                    "{form:?} scalar override in {style_id}"
                );
            }

            // Real locked normalization refusal on parsed ordered Simple and Complex owners
            // containing a Ruby and a locked nested field + parent scalar override.
            let locked_xml = if form == FieldForm::Complex {
                concat!(
                    r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
                    r#"<w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r>"#,
                    r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                    r#"<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
                    r#"<w:rt><w:r><w:t>READING</w:t></w:r></w:rt>"#,
                    r#"<w:rubyBase><w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:rubyBase></w:ruby></w:r>"#,
                    r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                )
            } else {
                concat!(
                    r#"<w:fldSimple w:instr=" REF target ">"#,
                    r#"<w:ins w:id="1" w:author="a"><w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
                    r#"<w:rt><w:r><w:t>READING</w:t></w:r></w:rt>"#,
                    r#"<w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r></w:ins>"#,
                    r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>"#,
                    r#"</w:fldSimple>"#,
                )
            };
            let locked_p = parse_paragraph(locked_xml);
            let RunContent::Field(mut locked_outer) = locked_p.runs[0].content[0].clone() else {
                panic!("expected parsed {form:?} outer field with locked descendant");
            };
            if form == FieldForm::Simple {
                locked_outer
                    .cached_field_mut(0)
                    .expect("nested child field in Simple outer")
                    .set_locked(Some(true));
            }
            locked_outer.cached_result = "REFUSED".to_owned();
            assert!(
                crate::emitter::prepare_field_display(&locked_outer).is_none(),
                "locked descendant + parent override must fail preparation for {form:?}"
            );
            let before_locked = locked_outer.clone();
            let mut p_locked = CT_P::new();
            let mut lr = CT_R::new("");
            lr.content = vec![RunContent::Field(locked_outer.clone())];
            p_locked.runs.push(lr.clone());
            assert_eq!(render_para(p_locked), "REFUSED\n\n");
            assert_eq!(
                locked_outer, before_locked,
                "fallback must not mutate field"
            );
            for (style_id, prefix) in [("HTMLPreformatted", ""), ("HTMLQuotedPreformatted", "> ")] {
                let mut pre_locked = CT_P::new();
                pre_locked.properties = Some(CT_PPr {
                    style_id: Some(style_id.to_owned()),
                    ..CT_PPr::default()
                });
                pre_locked.runs.push(lr.clone());
                let expected_refused = if form == FieldForm::Complex {
                    "REFUSED"
                } else {
                    ""
                };
                assert_eq!(
                    render_para(pre_locked),
                    format!("{prefix}```\n{prefix}{expected_refused}\n{prefix}```\n\n"),
                    "{form:?} locked refusal in {style_id}"
                );
            }
        }

        // 3. Genuine noncontiguous revision-owned ordered Ruby inside a parsed Complex outer Field.
        let ordered_rev_p = parse_paragraph(concat!(
            r#"<w:r><w:t>L</w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            r#"<w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:del w:id="1" w:author="a"><w:r><w:delText>GONE</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="2" w:author="a"><w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>READING</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r></w:ins>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            r#"<w:r><w:t>R</w:t></w:r>"#,
        ));
        let RunContent::Field(ordered_f) = &ordered_rev_p.runs[1].content[0] else {
            panic!("expected parsed complex field");
        };
        let ordered_prepared = crate::emitter::prepare_field_display(ordered_f)
            .expect("noncontiguous ordered revision Ruby field must prepare");
        let owner = ordered_prepared
            .cached_result_owner_projection()
            .expect("projection succeeds")
            .expect("ordered owner exists");
        assert!(
            owner
                .accepted_run_paths()
                .iter()
                .filter_map(|path| owner.accepted_run(path))
                .any(|run| run.content.iter().any(|c| matches!(c, RunContent::Ruby(_)))),
            "projected ordered owner must retain typed Ruby"
        );
        assert_eq!(render_para(ordered_rev_p), "LBASE (READING)R\n\n");

        // 4. Q2310 nested Simple INNER inside Ruby-containing outer Field vs no-Ruby outer Simple.
        let inner_simple =
            Field::from_raw("PAGE", FieldForm::Simple, vec![CT_R::new("INNER")]).unwrap();
        let mut inner_s_run = CT_R::new("");
        inner_s_run.content = vec![RunContent::Field(inner_simple)];
        let outer_simple_with_ruby = Field::from_raw(
            "IF",
            FieldForm::Simple,
            vec![
                inner_s_run.clone(),
                make_ruby_run(vec![CT_R::new("BASE")], vec![CT_R::new("READING")], None),
            ],
        )
        .unwrap();
        let outer_simple_no_ruby =
            Field::from_raw("IF", FieldForm::Simple, vec![inner_s_run]).unwrap();
        for (style_id, prefix) in [("HTMLPreformatted", ""), ("HTMLQuotedPreformatted", "> ")] {
            let mut pre_with = CT_P::new();
            pre_with.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            let mut wr = CT_R::new("");
            wr.content = vec![RunContent::Field(outer_simple_with_ruby.clone())];
            pre_with.runs.push(wr);
            assert_eq!(
                render_para(pre_with),
                format!("{prefix}```\n{prefix}INNERBASE (READING)\n{prefix}```\n\n"),
                "nested Simple inside Ruby-containing outer Simple in {style_id}"
            );

            let mut pre_without = CT_P::new();
            pre_without.properties = Some(CT_PPr {
                style_id: Some(style_id.to_owned()),
                ..CT_PPr::default()
            });
            let mut wor = CT_R::new("");
            wor.content = vec![RunContent::Field(outer_simple_no_ruby.clone())];
            pre_without.runs.push(wor);
            assert_eq!(
                render_para(pre_without),
                format!("{prefix}```\n{prefix}\n{prefix}```\n\n"),
                "nested Simple inside no-Ruby outer Simple stays blank in {style_id}"
            );
        }
    }
}
