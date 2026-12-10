#![doc = include_str!("../README.md")]

mod css;
mod emitter;
mod markdown;
mod sanitize;

pub use markdown::escape_markdown_text;

use std::borrow::Cow;
use std::collections::HashMap;

use rdocx_oxml::content_control::{CT_Sdt, SdtContent};
use rdocx_oxml::document::{BodyContent, CT_Body, CT_Document};
use rdocx_oxml::numbering::CT_Numbering;
use rdocx_oxml::styles::CT_Styles;
use rdocx_oxml::table::{CT_Tbl, CT_Tc, CellContent};
use rdocx_oxml::text::CT_P;

/// Options for HTML conversion.
#[derive(Debug, Clone)]
pub struct HtmlOptions {
    /// Whether to inline images as base64 data URIs (default: true).
    pub inline_images: bool,
}

impl Default for HtmlOptions {
    fn default() -> Self {
        Self {
            inline_images: true,
        }
    }
}

/// Input for HTML conversion.
pub struct HtmlInput {
    pub document: CT_Document,
    pub styles: CT_Styles,
    pub numbering: Option<CT_Numbering>,
    /// Images keyed by embed/relationship ID.
    pub images: HashMap<String, ImageData>,
    /// Hyperlink URLs keyed by relationship ID.
    pub hyperlink_urls: HashMap<String, String>,
}

/// Image data for HTML embedding.
pub struct ImageData {
    pub data: Vec<u8>,
    pub content_type: String,
}

/// A semantic chart projection from the current chart part.
pub struct ChartTable {
    pub title: Option<String>,
    pub categories: Vec<String>,
    pub series: Vec<(String, Vec<f64>)>,
}

impl ChartTable {
    /// Header followed by category rows, with absent or non-finite values blank.
    pub fn rows(&self) -> Vec<Vec<String>> {
        let mut header = vec![String::new()];
        header.extend(self.series.iter().map(|(name, _)| name.clone()));
        let count = self
            .series
            .iter()
            .map(|(_, values)| values.len())
            .chain(std::iter::once(self.categories.len()))
            .max()
            .unwrap_or(0);
        let mut rows = vec![header];
        for index in 0..count {
            let mut row = vec![self.categories.get(index).cloned().unwrap_or_default()];
            row.extend(self.series.iter().map(|(_, values)| {
                values
                    .get(index)
                    .filter(|value| value.is_finite())
                    .map(ToString::to_string)
                    .unwrap_or_default()
            }));
            rows.push(row);
        }
        rows
    }
}

/// Convert a DOCX document to a complete HTML document string.
pub fn to_html_document(input: &HtmlInput, options: &HtmlOptions) -> String {
    to_html_document_with_charts(input, options, &HashMap::new())
}

/// Convert a DOCX document with current chart tables to complete HTML.
pub fn to_html_document_with_charts(
    input: &HtmlInput,
    options: &HtmlOptions,
    charts: &HashMap<String, ChartTable>,
) -> String {
    let body = to_html_fragment_with_charts(input, options, charts);
    let css = css::generate_base_css();
    format!(
        "<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"UTF-8\">\n<style>\n{css}\n</style>\n</head>\n<body>\n{body}\n</body>\n</html>"
    )
}

/// Convert a DOCX document to an HTML fragment (body content only).
pub fn to_html_fragment(input: &HtmlInput, options: &HtmlOptions) -> String {
    to_html_fragment_with_charts(input, options, &HashMap::new())
}

/// Convert body content with current chart tables to an HTML fragment.
pub fn to_html_fragment_with_charts(
    input: &HtmlInput,
    options: &HtmlOptions,
    charts: &HashMap<String, ChartTable>,
) -> String {
    emitter::emit_body(
        &input.document.body,
        &input.styles,
        input.numbering.as_ref(),
        &input.images,
        &input.hyperlink_urls,
        options,
        charts,
    )
}

/// Convert a DOCX document to Markdown.
pub fn to_markdown(input: &HtmlInput) -> String {
    to_markdown_with_charts(input, &HashMap::new())
}

/// Convert body content with current chart tables to Markdown.
pub fn to_markdown_with_charts(input: &HtmlInput, charts: &HashMap<String, ChartTable>) -> String {
    markdown::emit_markdown(input, charts)
}

fn paragraph_chart_ids(paragraph: &CT_P) -> Vec<String> {
    let paragraph = paragraph.accepted_view();
    paragraph
        .runs
        .iter()
        .flat_map(|run| &run.content)
        .filter_map(|content| {
            if let rdocx_oxml::text::RunContent::Drawing(drawing) = content {
                Some(drawing)
            } else {
                None
            }
        })
        .flat_map(|drawing| {
            drawing
                .inline
                .as_ref()
                .and_then(|inline| inline.chart_rel_id.as_ref())
                .into_iter()
                .chain(
                    drawing
                        .anchor
                        .as_ref()
                        .and_then(|anchor| anchor.chart_rel_id.as_ref()),
                )
        })
        .cloned()
        .collect()
}

/// A paragraph or a table that the emitters write as one block.
enum Block<'a> {
    Paragraph(Box<Cow<'a, CT_P>>, Vec<usize>),
    Table(&'a CT_Tbl),
}

/// The paragraphs and tables of a body in document order. A block content
/// control is transparent: what it wraps, nested controls included, is
/// written as if the control were not there, which is what `Paragraph.text`
/// and `Document::text` read.
fn body_blocks(body: &CT_Body, preserve_field_owners: bool) -> Vec<Block<'_>> {
    let mut blocks = Vec::new();
    let mut carried: Option<(CT_P, Vec<usize>)> = None;
    for (index, item) in body.content.iter().enumerate() {
        match item.as_ref() {
            BodyContent::Paragraph(paragraph) => {
                let (paragraph, boundaries) = match carried.take() {
                    Some(prefix) => {
                        let (joined, boundaries) =
                            join_accepted_paragraphs(prefix, paragraph, preserve_field_owners);
                        (Cow::Owned(joined), boundaries)
                    }
                    None => (Cow::Borrowed(paragraph.as_ref()), Vec::new()),
                };
                if body.accepted_paragraph_joins_next(index) {
                    carried = Some(if preserve_field_owners {
                        let (view, mut projected) = paragraph.accepted_view_with_field_owners();
                        projected.extend(boundaries);
                        (view.into_owned(), projected)
                    } else {
                        (paragraph.accepted_view().into_owned(), Vec::new())
                    });
                } else {
                    blocks.push(Block::Paragraph(Box::new(paragraph), boundaries));
                }
            }
            BodyContent::Table(table) => blocks.push(Block::Table(table.as_ref())),
            BodyContent::ContentControl(control) => push_control_blocks(control, &mut blocks),
            BodyContent::RawXml(_) => {}
        }
    }
    blocks
}

fn join_accepted_paragraphs(
    prefix: (CT_P, Vec<usize>),
    paragraph: &CT_P,
    preserve_field_owners: bool,
) -> (CT_P, Vec<usize>) {
    let (prefix, mut boundaries) = prefix;
    let (mut result, projected) = if preserve_field_owners {
        let (view, boundaries) = paragraph.accepted_view_with_field_owners();
        (view.into_owned(), boundaries)
    } else {
        (paragraph.accepted_view().into_owned(), Vec::new())
    };
    let offset = prefix.runs.len();
    boundaries.extend(projected.into_iter().map(|at| offset + at));
    for hyperlink in &mut result.hyperlinks {
        hyperlink.run_start += offset;
        hyperlink.run_end += offset;
    }
    let mut hyperlinks = prefix.hyperlinks;
    hyperlinks.extend(result.hyperlinks);
    result.hyperlinks = hyperlinks;
    let mut runs = prefix.runs;
    runs.extend(result.runs);
    result.runs = runs;
    (result, boundaries)
}

/// The paragraphs and nested tables of a table cell, as [`body_blocks`]
/// reads a body.
fn cell_blocks(cell: &CT_Tc) -> Vec<Block<'_>> {
    let mut blocks = Vec::new();
    for item in &cell.content {
        match item {
            CellContent::Paragraph(paragraph) => blocks.push(Block::Paragraph(
                Box::new(Cow::Borrowed(paragraph)),
                Vec::new(),
            )),
            CellContent::Table(table) => blocks.push(Block::Table(table)),
            CellContent::ContentControl(control) => push_control_blocks(control, &mut blocks),
        }
    }
    blocks
}

fn push_control_blocks<'a>(control: &'a CT_Sdt, blocks: &mut Vec<Block<'a>>) {
    for item in &control.content {
        match item {
            SdtContent::Paragraph(paragraph) => blocks.push(Block::Paragraph(
                Box::new(Cow::Borrowed(paragraph)),
                Vec::new(),
            )),
            SdtContent::Table(table) => blocks.push(Block::Table(table)),
            SdtContent::ContentControl(nested) => push_control_blocks(nested, blocks),
            // A control around a paragraph or a table holds no rows, cells or
            // runs of its own. Those around rows, cells and runs are read
            // through `CT_Tbl::rows`, `CT_Row::cells` and `CT_P::accepted_view`.
            SdtContent::Row(_) | SdtContent::Cell(_) | SdtContent::Run(_) => {}
            SdtContent::RawXml(_) => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use rdocx_oxml::document::{BodyContent, CT_Document};
    use rdocx_oxml::styles::CT_Styles;
    use rdocx_oxml::text::CT_P;
    use std::cell::Cell;

    thread_local! {
        pub(crate) static FX349_ROOT_CLONES: Cell<usize> = const { Cell::new(0) };
        pub(crate) static FX349_NORMALIZATION_VISITS: Cell<usize> = const { Cell::new(0) };
        /// Payload bytes passed to the base64 encoder in this test thread.
        pub(crate) static FX301_BASE64_ENCODED_BYTES: Cell<usize> = const { Cell::new(0) };
        /// Force the optional encoded-text reservation to decline.
        pub(crate) static FX301_DECLINE_ENCODING_RESERVE: Cell<bool> = const { Cell::new(false) };
    }

    fn fx301_picture(relationship: &str, description: &str) -> CT_P {
        use rdocx_oxml::drawing::{CT_Drawing, CT_Inline};
        use rdocx_oxml::text::RunContent;
        let mut inline = CT_Inline::new(relationship, 914400, 914400);
        inline.description = Some(description.to_owned());
        let mut paragraph = CT_P::new();
        paragraph.add_run("").content = vec![RunContent::Drawing(CT_Drawing::inline(inline))];
        paragraph
    }

    /// Logo three times, in two body paragraphs and a table cell, a second
    /// image once and one missing relationship.
    fn fx301_repeated_image_input() -> HtmlInput {
        let mut doc = CT_Document::new();
        doc.body
            .add_paragraph(fx301_picture("rIdLogo", "first <logo>"));
        doc.body.add_paragraph(fx301_picture("rIdOther", "other"));
        doc.body
            .add_paragraph(fx301_picture("rIdLogo", "second | logo"));
        doc.body
            .add_paragraph(fx301_picture("rIdMissing", "missing"));
        let mut table = rdocx_oxml::table::CT_Tbl::new();
        let mut row = rdocx_oxml::table::CT_Row::new();
        let mut cell = rdocx_oxml::table::CT_Tc::new();
        cell.content = vec![rdocx_oxml::table::CellContent::Paragraph(fx301_picture(
            "rIdLogo",
            "cell logo",
        ))];
        row.cells.push(cell);
        table.rows.push(row);
        doc.body.add_table(table);
        HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::from([
                (
                    "rIdLogo".to_owned(),
                    ImageData {
                        data: (0..=200).collect(),
                        content_type: "image/png".to_owned(),
                    },
                ),
                (
                    "rIdOther".to_owned(),
                    ImageData {
                        data: b"other image bytes".to_vec(),
                        content_type: "image/gif".to_owned(),
                    },
                ),
            ]),
            hyperlink_urls: HashMap::new(),
        }
    }

    fn fx301_fnv(text: &str) -> u64 {
        text.bytes().fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
            (hash ^ u64::from(byte)).wrapping_mul(0x0000_0100_0000_01b3)
        })
    }

    fn fx301_encoded() -> usize {
        FX301_BASE64_ENCODED_BYTES.with(|bytes| bytes.replace(0))
    }

    const FX301_HTML_DIGEST: u64 = 4151427654705880133;
    const FX301_MARKDOWN_DIGEST: u64 = 11231842691600941805;

    #[test]
    fn fx301_inline_encoding_uses_current_map_row() {
        fx301_encoded();
        FX301_DECLINE_ENCODING_RESERVE.with(|decline| decline.set(false));
        let input = fx301_repeated_image_input();
        let logo = input.images["rIdLogo"].data.len();
        let other = input.images["rIdOther"].data.len();
        let html = to_html_fragment(&input, &HtmlOptions::default());
        let markdown = to_markdown(&input);
        // Complete output first: every occurrence keeps its own element and
        // alternate text, and the missing relationship stays omitted.
        assert_eq!(html.matches("<img src=\"data:image/png;base64,").count(), 3);
        assert_eq!(html.matches("<img src=\"data:image/gif;base64,").count(), 1);
        assert_eq!(markdown.matches("](data:image/png;base64,").count(), 3);
        for alt in ["![first \\<logo>]", "![second | logo]", "![cell logo]"] {
            assert!(markdown.contains(alt), "{alt} in {markdown}");
        }
        assert_eq!(fx301_fnv(&html), FX301_HTML_DIGEST);
        assert_eq!(fx301_fnv(&markdown), FX301_MARKDOWN_DIGEST);
        fx301_encoded();

        // Old work encoded the selected payload at every occurrence.
        to_html_fragment(&input, &HtmlOptions::default());
        assert_eq!(fx301_encoded(), logo + other);
        to_markdown(&input);
        assert_eq!(fx301_encoded(), logo + other);

        // Disabled inline images never look a row up or encode it.
        let disabled = HtmlOptions {
            inline_images: false,
        };
        assert!(!to_html_fragment(&input, &disabled).contains("<img"));
        assert_eq!(fx301_encoded(), 0);

        // A declined reservation keeps the complete output and encodes again.
        FX301_DECLINE_ENCODING_RESERVE.with(|decline| decline.set(true));
        assert_eq!(
            fx301_fnv(&to_html_fragment(&input, &HtmlOptions::default())),
            FX301_HTML_DIGEST
        );
        assert_eq!(fx301_encoded(), 3 * logo + other);
        FX301_DECLINE_ENCODING_RESERVE.with(|decline| decline.set(false));

        // A changed input of a later call cannot reuse an earlier operation.
        let mut changed = fx301_repeated_image_input();
        changed.images.get_mut("rIdLogo").unwrap().data[0] ^= 1;
        let changed_html = to_html_fragment(&changed, &HtmlOptions::default());
        assert_ne!(changed_html, html);
        assert_eq!(fx301_encoded(), logo + other);
    }

    fn simple_input(text: &str) -> HtmlInput {
        let mut doc = CT_Document::new();
        let mut p = CT_P::new();
        p.add_run(text);
        doc.body.add_paragraph(p);

        HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        }
    }

    #[test]
    fn html_document_basic() {
        let input = simple_input("Hello, World!");
        let html = to_html_document(&input, &HtmlOptions::default());
        assert!(html.contains("<!DOCTYPE html>"));
        assert!(html.contains("Hello, World!"));
        assert!(html.contains("<p"));
    }

    #[test]
    fn html_fragment_basic() {
        let input = simple_input("Test paragraph");
        let html = to_html_fragment(&input, &HtmlOptions::default());
        assert!(html.contains("Test paragraph"));
        assert!(html.contains("<p"));
        assert!(!html.contains("<!DOCTYPE"));
    }

    #[test]
    fn markdown_basic() {
        let input = simple_input("Test paragraph");
        let md = to_markdown(&input);
        assert!(md.contains("Test paragraph"));
    }

    #[test]
    fn fx395_simple_field_inner_link_reaches_real_html_and_markdown_consumers() {
        use rdocx_oxml::text::{FieldForm, RunContent};
        let mut failures = Vec::new();
        let mut reached = 0;
        for form in [FieldForm::Simple, FieldForm::Complex] {
            for (mapping, url) in [
                ("safe", Some("https://example.invalid/")),
                ("missing", None),
                ("unsafe", Some("javascript:alert(1)")),
            ] {
                let result = r#"<w:del w:id="40" w:author="Prior"><w:r><w:delText>gone</w:delText></w:r></w:del><w:r><w:t>!</w:t></w:r><w:hyperlink r:id="rId1" w:tooltip="tip"><w:r><w:t>x</w:t></w:r></w:hyperlink>"#;
                let field = if form == FieldForm::Simple {
                    format!(r#"<w:fldSimple w:instr=" PAGE ">{result}</w:fldSimple>"#)
                } else {
                    format!(
                        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                    )
                };
                let xml = format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p>{field}</w:p></w:body></w:document>"#
                );
                let mut input = simple_input("");
                input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();
                if let Some(url) = url {
                    input
                        .hyperlink_urls
                        .insert("rId1".to_owned(), url.to_owned());
                }
                let paragraph = input.document.body.paragraphs().next().unwrap();
                let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
                    panic!("{form:?}/{mapping}: actual parsed Field")
                };
                assert_eq!(field.form(), form);
                assert!(field.source_replacement().unwrap().is_some());
                assert_eq!(field.effective_display(), "!x");
                let owner = field
                    .cached_result_owner_projection()
                    .unwrap()
                    .expect("actual admitted source owner");
                let selected = owner.accepted_view();
                assert_eq!(selected.hyperlinks.len(), 1);
                assert_eq!(selected.hyperlinks[0].rel_id.as_deref(), Some("rId1"));
                assert!(crate::emitter::prepare_field_display(field).is_some());
                let before = input.document.clone();
                let html = to_html_fragment(&input, &HtmlOptions::default());
                let markdown = to_markdown(&input);
                let expected_html = if mapping == "safe" {
                    "<p>!<a href=\"https://example.invalid/\">x</a></p>\n"
                } else {
                    "<p>!x</p>\n"
                };
                let expected_markdown = if mapping == "safe" {
                    "\\![x](https://example.invalid/)\n\n"
                } else {
                    "!x\n\n"
                };
                if html != expected_html {
                    failures.push(format!(
                        "{form:?}/{mapping} HTML: expected {expected_html:?}, got {html:?}"
                    ));
                }
                if markdown != expected_markdown {
                    failures.push(format!("{form:?}/{mapping} Markdown: expected {expected_markdown:?}, got {markdown:?}"));
                }
                assert_eq!(input.document, before);
                reached += 1;
            }
        }
        assert_eq!(reached, 6);
        assert!(failures.is_empty(), "{}", failures.join("\n"));
    }

    #[test]
    fn fx349_field_html_overlays_inherited_properties_before_markup() {
        use rdocx_oxml::properties::CT_RPr;
        use rdocx_oxml::text::{CT_R, FieldForm, RunContent};
        let mut failures = Vec::new();
        let mut reached = 0;
        for form in [FieldForm::Simple, FieldForm::Complex] {
            for (name, properties, marked) in [
                ("inherit", "", true),
                (
                    "clear",
                    r#"<w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:strike w:val="0"/></w:rPr>"#,
                    false,
                ),
                ("true", "<w:rPr><w:b/><w:i/><w:strike/></w:rPr>", true),
            ] {
                for nested in [false, true] {
                    let result = format!("<w:r>{properties}<w:noBreakHyphen/><w:t>x</w:t></w:r>");
                    let result = if nested {
                        format!(r#"<w:fldSimple w:instr=" CHILD ">{result}</w:fldSimple>"#)
                    } else {
                        result
                    };
                    let field_xml = match form {
                        FieldForm::Simple => {
                            format!(r#"<w:fldSimple w:instr=" ROOT ">{result}</w:fldSimple>"#)
                        }
                        FieldForm::Complex => format!(
                            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ROOT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                        ),
                    };
                    let xml = format!(
                        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{field_xml}</w:p></w:body></w:document>"#
                    );
                    let document = CT_Document::from_xml(xml.as_bytes()).unwrap();
                    let paragraph = document.body.paragraphs().next().unwrap();
                    let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
                        panic!("{form:?}/{name}/{nested}: actual parsed Field")
                    };
                    assert_eq!(field.form(), form);
                    assert_eq!(
                        field.cached_fields_in_source_order().len(),
                        usize::from(nested)
                    );
                    assert!(crate::emitter::prepare_field_display(field).is_some());
                    let mut input = simple_input("");
                    let mut run = CT_R::new("L");
                    run.properties = Some(CT_RPr {
                        bold: Some(true),
                        italic: Some(true),
                        strike: Some(true),
                        ..CT_RPr::default()
                    });
                    run.content.push(RunContent::Field(field.clone()));
                    run.content.extend(CT_R::new("R").content);
                    input.document.body = rdocx_oxml::document::CT_Body::new();
                    let mut paragraph = CT_P::new();
                    paragraph.runs = vec![CT_R::new("before"), run, CT_R::new("after")];
                    input.document.body.add_paragraph(paragraph);
                    let before = input.document.clone();
                    let field_html = if marked {
                        "<strong><em><s>&#8209;x</s></em></strong>"
                    } else {
                        "&#8209;x"
                    };
                    let expected = format!(
                        "<p>before<strong><em><s>L</s></em></strong>{field_html}<strong><em><s>R</s></em></strong>after</p>\n"
                    );
                    let actual = to_html_fragment(&input, &HtmlOptions::default());
                    if actual != expected {
                        failures.push(format!(
                            "{form:?}/{name}/nested={nested}: expected {expected:?}, got {actual:?}"
                        ));
                    }
                    assert_eq!(input.document, before);
                    reached += 1;
                }
            }
        }
        // This normal parsed ordered owner refuses only after a real locked
        // child is reached by an explicit current parent replacement.
        for (name, properties, marked) in [
            ("inherit", "", true),
            (
                "clear",
                r#"<w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:strike w:val="0"/></w:rPr>"#,
                false,
            ),
        ] {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ROOT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>{properties}<w:t>prefix</w:t></w:r><w:ins w:id="4" w:author="Ada"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> CHILD </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>{properties}<w:noBreakHyphen/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>"#
            );
            let document = CT_Document::from_xml(xml.as_bytes()).unwrap();
            let paragraph = document.body.paragraphs().next().unwrap();
            let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
                panic!("actual parsed fallback owner")
            };
            let mut field = field.clone();
            assert!(field.cached_result_owner_projection().unwrap().is_some());
            assert_eq!(field.cached_fields_in_source_order().len(), 1);
            field.cached_field_mut(0).unwrap().set_locked(Some(true));
            field.cached_result = "\u{2011}current".into();
            assert!(crate::emitter::prepare_field_display(&field).is_none());
            let segments = field.effective_display_field_segments();
            assert_eq!(
                segments
                    .iter()
                    .map(|(s, _, _)| s.as_ref())
                    .collect::<String>(),
                "\u{2011}current"
            );
            if name == "clear" {
                assert!(segments[0].1.is_some_and(|p| p.bold == Some(false)
                    && p.italic == Some(false)
                    && p.strike == Some(false)));
            }
            let mut input = simple_input("");
            let BodyContent::Paragraph(paragraph) =
                std::sync::Arc::make_mut(&mut input.document.body.content[0])
            else {
                panic!("actual host")
            };
            let mut run = CT_R::new("L");
            run.properties = Some(CT_RPr {
                bold: Some(true),
                italic: Some(true),
                strike: Some(true),
                ..CT_RPr::default()
            });
            run.content.push(RunContent::Field(field));
            run.content.extend(CT_R::new("R").content);
            paragraph.runs = vec![run];
            let before = input.document.clone();
            let middle = if marked {
                "<strong><em><s>\u{2011}current</s></em></strong>"
            } else {
                "\u{2011}current"
            };
            let expected = format!(
                "<p><strong><em><s>L</s></em></strong>{middle}<strong><em><s>R</s></em></strong></p>\n"
            );
            let actual = to_html_fragment(&input, &HtmlOptions::default());
            if actual != expected {
                failures.push(format!(
                    "fallback/{name}: expected {expected:?}, got {actual:?}"
                ));
            }
            assert_eq!(input.document, before);
            reached += 1;
        }
        assert_eq!(reached, 14);
        assert!(failures.is_empty(), "{}", failures.join("\n"));
    }

    #[test]
    fn fx349_field_html_keeps_actual_enclosing_paragraph_link() {
        use rdocx_oxml::text::{FieldForm, RunContent};
        let mut failures = Vec::new();
        let mut reached = 0;
        for outer in [false, true] {
            for empty in [false, true] {
                let text = if empty { "" } else { "label" };
                let field = format!(
                    r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF Outer </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>L</w:t></w:r><w:hyperlink r:id="inner"><w:r><w:t>{text}</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>old-child</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink><w:r><w:t>R</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                );
                let field_xml = format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p>{field}</w:p></w:body></w:document>"#
                );
                let parsed = CT_Document::from_xml(field_xml.as_bytes()).unwrap();
                let paragraph = parsed.body.paragraphs().next().unwrap();
                let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
                    panic!("actual independently parsed ordered Field")
                };
                let mut field = field.clone();
                assert_eq!(
                    field.cached_fields_in_source_order().len(),
                    1,
                    "genuine ordered child"
                );
                assert!(field.cached_result_owner_projection().unwrap().is_some());
                field.cached_field_mut(0).unwrap().cached_result.clear();
                let placeholder = "<w:r><w:t>placeholder</w:t></w:r>";
                let selected = if outer {
                    format!(r#"<w:hyperlink r:id="outer">{placeholder}</w:hyperlink>"#)
                } else {
                    placeholder.to_owned()
                };
                let xml = format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>before</w:t></w:r>{selected}<w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#
                );
                let mut input = simple_input("");
                input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();
                {
                    let BodyContent::Paragraph(paragraph) =
                        std::sync::Arc::make_mut(&mut input.document.body.content[0])
                    else {
                        panic!("actual parsed link paragraph")
                    };
                    assert_eq!(paragraph.runs.len(), 3);
                    assert_eq!(paragraph.runs[1].text(), "placeholder");
                    paragraph.runs[1].content = vec![RunContent::Field(field)];
                }
                input
                    .hyperlink_urls
                    .insert("inner".into(), "https://inner.example/?a=1&b=2".into());
                input
                    .hyperlink_urls
                    .insert("outer".into(), "https://outer.example/?x=1&y=2".into());
                let paragraph = input.document.body.paragraphs().next().unwrap();
                let paths = paragraph.accepted_run_paths();
                let owners = paths
                    .iter()
                    .filter_map(|p| paragraph.accepted_run(p))
                    .flat_map(|r| &r.content)
                    .filter_map(|c| {
                        if let RunContent::Field(f) = c {
                            Some(f)
                        } else {
                            None
                        }
                    })
                    .collect::<Vec<_>>();
                assert_eq!(owners.len(), 1, "actual current outer Field");
                assert_eq!(owners[0].form(), FieldForm::Complex);
                assert_eq!(owners[0].cached_fields_in_source_order().len(), 1);
                assert_eq!(
                    owners[0].cached_fields_in_source_order()[0].effective_display(),
                    ""
                );
                let owner = owners[0].cached_result_owner_projection().unwrap().unwrap();
                assert_eq!(owner.hyperlinks.len(), 1, "actual accepted inner hyperlink");
                assert_eq!(owner.hyperlinks[0].rel_id.as_deref(), Some("inner"));
                assert_eq!(
                    paragraph.hyperlinks.len(),
                    usize::from(outer),
                    "actual paragraph hyperlink"
                );
                if outer {
                    assert_eq!(paragraph.hyperlinks[0].rel_id.as_deref(), Some("outer"));
                }
                assert!(crate::emitter::prepare_field_display(owners[0]).is_some());
                let before = input.document.clone();
                let target = if outer {
                    "https://outer.example/?x=1&amp;y=2"
                } else {
                    "https://inner.example/?a=1&amp;b=2"
                };
                let middle = if outer {
                    format!("<a href=\"{target}\">L{text}R</a>")
                } else if !empty {
                    format!("L<a href=\"{target}\">{text}</a>R")
                } else {
                    "LR".to_owned()
                };
                let expected = format!("<p>before{middle}after</p>\n");
                let actual = to_html_fragment(&input, &HtmlOptions::default());
                if actual != expected {
                    failures.push(format!(
                        "outer={outer}/empty={empty}: expected {expected:?}, got {actual:?}"
                    ));
                }
                let markdown_target = if outer {
                    "https://outer.example/?x=1&y=2"
                } else {
                    "https://inner.example/?a=1&b=2"
                };
                let markdown_middle = if outer {
                    format!("[L{text}R]({markdown_target})")
                } else if !empty {
                    format!("L[{text}]({markdown_target})R")
                } else {
                    "LR".to_owned()
                };
                let expected_markdown = format!("before{markdown_middle}after\n\n");
                let actual_markdown = to_markdown(&input);
                if actual_markdown != expected_markdown {
                    failures.push(format!(
                        "Markdown outer={outer}/empty={empty}: expected {expected_markdown:?}, got {actual_markdown:?}"
                    ));
                }
                assert_eq!(input.document, before);
                reached += 1;
            }
        }
        assert_eq!(reached, 4);
        assert!(failures.is_empty(), "{}", failures.join("\n"));
    }

    #[test]
    fn fx349_prepared_field_links_follow_actual_emitted_payload_once() {
        use rdocx_oxml::text::{FieldForm, RunContent};
        let mut reached = 0;
        for (name, before_child, after_child, linked_html) in [
            ("empty-only", "", "", ""),
            ("before", "<w:r><w:t>before</w:t></w:r>", "", "before"),
            ("after", "", "<w:r><w:t>after</w:t></w:r>", "after"),
            (
                "both",
                "<w:r><w:t>before</w:t></w:r>",
                "<w:r><w:t>after</w:t></w:r>",
                "beforeafter",
            ),
            (
                "whitespace",
                "",
                "<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>",
                " ",
            ),
            ("break", "", "<w:r><w:br/></w:r>", "<br>"),
            (
                "style-only",
                "",
                "<w:r><w:rPr><w:b/></w:rPr></w:r>",
                "<strong></strong>",
            ),
            ("special", "", "<w:r><w:noBreakHyphen/></w:r>", "&#8209;"),
        ] {
            let child = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>old</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF Outer </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>L</w:t></w:r><w:hyperlink r:id="link">{before_child}{child}{after_child}</w:hyperlink><w:r><w:t>R</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>"#
            );
            let mut input = simple_input("");
            input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();
            input
                .hyperlink_urls
                .insert("link".to_owned(), "https://example.com/?a=1&b=2".to_owned());
            {
                let BodyContent::Paragraph(paragraph) =
                    std::sync::Arc::make_mut(&mut input.document.body.content[0])
                else {
                    panic!("{name}: actual parsed paragraph")
                };
                assert_eq!(paragraph.runs.len(), 1, "{name}: genuine outer owner");
                let RunContent::Field(field) = &mut paragraph.runs[0].content[0] else {
                    panic!("{name}: actual parsed outer Field")
                };
                assert_eq!(field.cached_fields_in_source_order().len(), 1, "{name}");
                assert_eq!(
                    field.cached_fields_in_source_order()[0].form(),
                    FieldForm::Complex,
                    "{name}"
                );
                field
                    .cached_field_mut(0)
                    .unwrap()
                    .set_cached_runs(Vec::new())
                    .unwrap();
                assert_eq!(
                    field.cached_fields_in_source_order()[0].effective_display(),
                    "",
                    "{name}: real current empty child"
                );
                let before = field.clone();
                let prepared = crate::emitter::prepare_field_display(field).expect(name);
                assert_eq!(*field, before, "{name}: preparation does not mutate input");
                let owner = prepared
                    .cached_result_owner_projection()
                    .unwrap()
                    .expect("actual prepared owner");
                let paths = owner.accepted_run_paths();
                let mut actual_empty_linked_fields = 0;
                for (index, path) in paths.iter().enumerate() {
                    let run = owner.accepted_run(path).unwrap();
                    if owner
                        .hyperlinks
                        .iter()
                        .any(|link| link.run_start <= index && index < link.run_end)
                    {
                        for content in &run.content {
                            if let RunContent::Field(child) = content {
                                assert_eq!(
                                    child.effective_display(),
                                    "",
                                    "{name}: actual linked Field is empty"
                                );
                                actual_empty_linked_fields += 1;
                            }
                        }
                    }
                }
                assert_eq!(
                    actual_empty_linked_fields, 1,
                    "{name}: cannot replace real empty Field with text emptiness guess"
                );
            }
            let before = input.document.clone();
            let output = to_html_fragment(&input, &HtmlOptions::default());
            let expected = if linked_html.is_empty() {
                "<p>LR</p>\n".to_owned()
            } else {
                format!("<p>L<a href=\"https://example.com/?a=1&amp;b=2\">{linked_html}</a>R</p>\n")
            };
            assert_eq!(
                output, expected,
                "{name}: actual emitted payload determines wrapper"
            );
            assert_eq!(input.document, before, "{name}: emitter does not publish");
            reached += 1;
        }
        assert_eq!(reached, 8);
    }

    #[test]
    fn fx349_parsed_ordered_owners_keep_current_kind_authority_and_link_context() {
        use rdocx_oxml::properties::CT_RPr;
        use rdocx_oxml::text::{
            CT_P, CT_R, FieldArgument, FieldForm, RunContent, SpecialCharacter,
        };
        let code_run = |literal: bool| {
            let mut run = CT_R::new(if literal { "a\u{2011}b" } else { "a" });
            run.properties = Some(CT_RPr {
                style_id: Some("HTMLCode".to_owned()),
                ..CT_RPr::default()
            });
            if !literal {
                run.content.push(RunContent::SpecialCharacter(
                    SpecialCharacter::NoBreakHyphen,
                ));
                run.content.extend(CT_R::new("b").content);
            }
            run
        };
        let select_outer = |paragraph: &CT_P, name: &str, stage: &str, original_xml: &str| {
            let mut candidates = Vec::new();
            let paths = paragraph.accepted_run_paths();
            for path in &paths {
                let run = paragraph
                    .accepted_run(path)
                    .unwrap_or_else(|| panic!("{name}: actual accepted path did not resolve"));
                for (slot, content) in run.content.iter().enumerate() {
                    if matches!(content, RunContent::Field(_)) {
                        candidates.push((path.clone(), slot));
                    }
                }
            }
            if stage == "original-pre-edit" && candidates.len() != 1 {
                eprintln!(
                    "{name}: failed selector stage={stage}; already evaluated accepted paths={paths:?}; candidate Field slots={candidates:?}"
                );
                eprintln!(
                    "{name}: stage={stage}; exact original fixture XML (not current/reopened serialization)={original_xml}"
                );
                eprintln!("{name}: stage={stage}; actual stored CT_P={paragraph:#?}");
            }
            assert_eq!(
                candidates.len(),
                1,
                "{name}: unique actual paragraph-level outer Field"
            );
            candidates.pop().unwrap()
        };
        let mut reached = 0;
        for outer in [FieldForm::Simple, FieldForm::Complex] {
            for wrapper in ["insertion", "control", "hyperlink"] {
                // Imported Simple-field inner hyperlink metadata is F395's separate debt.
                if outer == FieldForm::Simple && wrapper == "hyperlink" {
                    continue;
                }
                for (kind, middle, semantic, written) in [
                    ("no-break", "<w:noBreakHyphen/>", "\u{2011}", "-"),
                    ("soft", "<w:softHyphen/>", "\u{00ad}", "\u{00ad}"),
                    (
                        "tab",
                        r#"<w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/>"#,
                        "\t",
                        "\t",
                    ),
                    ("literal", "<w:t>\u{2011}</w:t>", "\u{2011}", "\u{2011}"),
                ] {
                    let child = format!(
                        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rStyle w:val="HTMLCode"/></w:rPr><w:t>a</w:t>{middle}<w:t>b</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                    );
                    let wrapped = match wrapper {
                        "insertion" => format!(r#"<w:ins w:id="4" w:author="Ada">{child}</w:ins>"#),
                        "control" => format!(
                            r#"<w:sdt><w:sdtPr/><w:sdtContent>{child}</w:sdtContent></w:sdt>"#
                        ),
                        "hyperlink" => {
                            format!(r#"<w:hyperlink r:id="rIdLink">{child}</w:hyperlink>"#)
                        }
                        _ => unreachable!(),
                    };
                    let prefix = if wrapper == "hyperlink" { "!" } else { "P" };
                    let result = format!(
                        r#"<w:r><w:t>{prefix}</w:t></w:r>{wrapped}<w:del w:id="6" w:author="Ada"><w:r><w:delText>DELETED</w:delText></w:r></w:del><w:r><w:t>S</w:t></w:r>"#
                    );
                    let root = if outer == FieldForm::Simple {
                        format!(r#"<w:fldSimple w:instr=" REF Outer ">{result}</w:fldSimple>"#)
                    } else {
                        format!(
                            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF Outer </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                        )
                    };
                    let xml = format!(
                        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p>{root}</w:p></w:body></w:document>"#
                    );
                    let original = CT_Document::from_xml(xml.as_bytes()).unwrap();
                    for operation in [
                        "unchanged",
                        "child-literal",
                        "child-special",
                        "parent-scalar",
                        "both",
                        "empty-child",
                    ] {
                        let name = format!("{outer:?}/{wrapper}/{kind}/{operation}");
                        let mut input = simple_input("");
                        input.document = original.clone();
                        input
                            .hyperlink_urls
                            .insert("rIdLink".to_owned(), "https://example.com/".to_owned());
                        let (wanted, child_written) = {
                            let BodyContent::Paragraph(paragraph) =
                                std::sync::Arc::make_mut(&mut input.document.body.content[0])
                            else {
                                panic!("actual root paragraph")
                            };
                            let (path, slot) =
                                select_outer(paragraph, &name, "original-pre-edit", &xml);
                            let mut selected_run = paragraph
                                .accepted_run(&path)
                                .unwrap_or_else(|| panic!("{name}: selected original run"))
                                .clone();
                            let RunContent::Field(field) = &mut selected_run.content[slot] else {
                                panic!("{name}: selected original outer Field slot")
                            };
                            assert_eq!(field.form(), outer, "{name}: actual outer form");
                            let original_instruction = field.effective_instruction();
                            assert_eq!(
                                original_instruction.name, "REF",
                                "{name}: actual outer instruction"
                            );
                            assert_eq!(
                                original_instruction.arguments,
                                [FieldArgument::Text("Outer".to_owned())],
                                "{name}: outer rather than PAGE child"
                            );
                            assert!(
                                field.cached_result_owner_projection().unwrap().is_some(),
                                "{name}"
                            );
                            assert_eq!(
                                field.cached_fields_in_source_order().len(),
                                1,
                                "{name}: genuine child before edit"
                            );
                            assert_eq!(
                                field.cached_fields_in_source_order()[0].form(),
                                FieldForm::Complex,
                                "{name}"
                            );
                            let (current, code) = match operation {
                                "child-literal" => {
                                    field
                                        .cached_field_mut(0)
                                        .unwrap()
                                        .set_cached_runs(vec![code_run(true)])
                                        .unwrap();
                                    ("\u{2011}", "\u{2011}")
                                }
                                "child-special" | "both" => {
                                    field
                                        .cached_field_mut(0)
                                        .unwrap()
                                        .set_cached_runs(vec![code_run(false)])
                                        .unwrap();
                                    ("\u{2011}", "-")
                                }
                                "empty-child" => {
                                    field
                                        .cached_field_mut(0)
                                        .unwrap()
                                        .set_cached_runs(Vec::new())
                                        .unwrap();
                                    ("", "")
                                }
                                _ => (semantic, written),
                            };
                            if matches!(operation, "parent-scalar" | "both") {
                                field.cached_result = "\u{2011}parent".to_owned();
                            }
                            let wanted = if matches!(operation, "parent-scalar" | "both") {
                                "\u{2011}parent".to_owned()
                            } else if operation == "empty-child" {
                                format!("{prefix}S")
                            } else {
                                format!("{prefix}a{current}bS")
                            };
                            assert_eq!(
                                field.effective_display(),
                                wanted,
                                "{name}: actual current authority"
                            );
                            if operation != "unchanged" {
                                // A direct path installs the pending run. An admitted
                                // revision path may publish/reparse through this real API.
                                let replacement =
                                    paragraph.replace_accepted_run(&path, selected_run);
                                eprintln!(
                                    "{name}: checked owner-preserving replacement path={path:?}, Result={replacement:?}"
                                );
                                assert!(
                                    replacement.unwrap_or_else(|error| {
                                        panic!("{name}: checked replacement failed: {error:?}")
                                    }),
                                    "{name}: original accepted path was not replaced"
                                );
                            }
                            let (current_path, current_slot) =
                                select_outer(paragraph, &name, "current-post-edit", &xml);
                            let current_run = paragraph
                                .accepted_run(&current_path)
                                .unwrap_or_else(|| panic!("{name}: rediscovered current run"));
                            let RunContent::Field(field) = &current_run.content[current_slot]
                            else {
                                panic!("{name}: rediscovered current outer Field slot")
                            };
                            assert_eq!(field.form(), outer, "{name}: current outer form");
                            assert_eq!(
                                field.effective_instruction(),
                                original_instruction,
                                "{name}: current outer instruction"
                            );
                            assert_eq!(
                                field.effective_display(),
                                wanted,
                                "{name}: actual installed current authority"
                            );
                            let before = field.clone();
                            let prepared = crate::emitter::prepare_field_display(field);
                            if matches!(operation, "parent-scalar" | "both") {
                                assert_eq!(
                                    field.cached_result, wanted,
                                    "{name}: explicit parent scalar"
                                );
                                if let Some(prepared) = prepared {
                                    assert_eq!(
                                        prepared.effective_display(),
                                        wanted,
                                        "{name}: prepared scalar authority"
                                    );
                                }
                            } else {
                                let prepared = prepared.expect(&name);
                                assert_eq!(
                                    prepared.effective_display(),
                                    wanted,
                                    "{name}: valid typed input cannot silently fall back"
                                );
                                assert!(
                                    prepared.cached_result_owner_projection().unwrap().is_some(),
                                    "{name}: selected accepted owner"
                                );
                            }
                            assert_eq!(*field, before, "{name}: original pending model unchanged");
                            (
                                wanted,
                                if operation == "empty-child" {
                                    String::new()
                                } else {
                                    format!("`a{code}b`")
                                },
                            )
                        };
                        let model = input.document.clone();
                        let markdown = to_markdown(&input);
                        let expected = if matches!(operation, "parent-scalar" | "both") {
                            "\u{2011}parent\n\n".to_owned()
                        } else if wrapper == "hyperlink" && !child_written.is_empty() {
                            format!("\\![{child_written}](https://example.com/)S\n\n")
                        } else {
                            format!("{prefix}{child_written}S\n\n")
                        };
                        assert_eq!(markdown, expected, "{name}");
                        let html = to_html_fragment(&input, &HtmlOptions::default());
                        assert!(!html.contains("DELETED"), "{name}");
                        if matches!(operation, "parent-scalar" | "both") {
                            assert_eq!(
                                html, "<p>\u{2011}parent</p>\n",
                                "{name}: literal scalar, no stale child or ASCII guess"
                            );
                        }
                        if wrapper == "hyperlink"
                            && !matches!(operation, "parent-scalar" | "both" | "empty-child")
                        {
                            assert!(
                                html.contains("<a href=\"https://example.com/\">"),
                                "{name}: actual accepted hyperlink"
                            );
                        }
                        assert_eq!(input.document, model, "{name}: no consumer publication");
                        let snapshot_serialization = model.to_xml();
                        eprintln!(
                            "{name}: pre-export snapshot serialization: {:?}",
                            snapshot_serialization.as_ref().map(|xml| xml.len())
                        );
                        let live_serialization = input.document.to_xml();
                        eprintln!(
                            "{name}: live post-export serialization: {:?}",
                            live_serialization.as_ref().map(|xml| xml.len())
                        );
                        let original_serialization = original.to_xml();
                        eprintln!(
                            "{name}: untouched original parsed fixture serialization: {:?}",
                            original_serialization.as_ref().map(|xml| xml.len())
                        );
                        let before_xml = snapshot_serialization.unwrap_or_else(|error| {
                            panic!("{name}: pre-export snapshot serialization failed: {error:?}")
                        });
                        assert_eq!(
                            live_serialization.unwrap_or_else(|error| {
                                panic!("{name}: live post-export serialization failed: {error:?}")
                            }),
                            before_xml,
                            "{name}: exact checked serialization of pre-export snapshot"
                        );
                        let reopened = CT_Document::from_xml(&before_xml).unwrap();
                        let reopened_paragraph = reopened.body.paragraphs().next().unwrap();
                        let (reopened_path, reopened_slot) =
                            select_outer(reopened_paragraph, &name, "reopened", &xml);
                        let reopened_run = reopened_paragraph
                            .accepted_run(&reopened_path)
                            .unwrap_or_else(|| panic!("{name}: rediscovered reopened run"));
                        let RunContent::Field(reopened_field) =
                            &reopened_run.content[reopened_slot]
                        else {
                            panic!("{name}: rediscovered reopened outer Field slot")
                        };
                        assert_eq!(reopened_field.form(), outer, "{name}: reopened outer form");
                        assert_eq!(
                            reopened_field.effective_instruction().name,
                            "REF",
                            "{name}: reopened outer instruction"
                        );
                        assert_eq!(
                            reopened_field.effective_instruction().arguments,
                            [FieldArgument::Text("Outer".to_owned())],
                            "{name}: reopened actual outer"
                        );
                        assert_eq!(
                            reopened_field.effective_display(),
                            wanted,
                            "{name}: reopened actual current value"
                        );
                        assert_eq!(
                            reopened_paragraph.accepted_text(),
                            wanted,
                            "{name}: save/reopen accepted text"
                        );
                        reached += 1;
                    }
                }
            }
        }
        assert_eq!(reached, 120);
    }

    #[test]
    fn fx349_current_cache_preparation_preserves_twenty_three_authority_states() {
        use rdocx_oxml::text::{CT_R, Field, FieldForm, RunContent, SpecialCharacter};
        let mut cases = Vec::new();
        for form in [FieldForm::Simple, FieldForm::Complex] {
            for (kind, character, html, special) in [
                (
                    "no-break",
                    '\u{2011}',
                    "&#8209;",
                    SpecialCharacter::NoBreakHyphen,
                ),
                ("soft", '\u{00ad}', "&shy;", SpecialCharacter::SoftHyphen),
                (
                    "tab",
                    '\t',
                    "&emsp;",
                    SpecialCharacter::PositionalTab {
                        alignment: rdocx_oxml::text::ST_PTabAlignment::Left,
                        relative_to: rdocx_oxml::text::ST_PTabRelativeTo::Margin,
                        leader: rdocx_oxml::text::ST_PTabLeader::None,
                    },
                ),
            ] {
                let mut run = CT_R::new("a");
                run.content.push(RunContent::SpecialCharacter(special));
                run.content.extend(CT_R::new("b").content);
                let field = Field::from_raw("PAGE", form, vec![run]).unwrap();
                cases.push((
                    format!("{form:?} {kind}"),
                    field,
                    format!("a{character}b"),
                    format!("<p>a{html}b</p>\n"),
                    1,
                    false,
                    false,
                ));
            }
            let literal = "a\u{2011}b";
            cases.push((
                format!("{form:?} literal"),
                Field::from_raw("PAGE", form, vec![CT_R::new(literal)]).unwrap(),
                literal.to_owned(),
                format!("<p>{literal}</p>\n"),
                1,
                false,
                false,
            ));
        }
        for parent_form in [FieldForm::Simple, FieldForm::Complex] {
            for child_form in [FieldForm::Simple, FieldForm::Complex] {
                for change in ["child", "parent", "both"] {
                    let child =
                        Field::from_raw("PAGE", child_form, vec![CT_R::new("old")]).unwrap();
                    let mut run = CT_R::new("");
                    run.content = vec![RunContent::Field(child)];
                    let mut parent = Field::from_raw("IF", parent_form, vec![run]).unwrap();
                    if change != "parent" {
                        parent.cached_field_mut(0).unwrap().cached_result =
                            "child-current".to_owned();
                    }
                    if change != "child" {
                        parent.cached_result = "parent-current".to_owned();
                    }
                    let expected = if change == "child" {
                        "child-current"
                    } else {
                        "parent-current"
                    };
                    cases.push((
                        format!("{parent_form:?}/{child_form:?} {change}"),
                        parent,
                        expected.to_owned(),
                        format!("<p>{expected}</p>\n"),
                        2,
                        change == "child",
                        change != "child",
                    ));
                }
            }
        }
        let mut run = CT_R::new("");
        run.content = vec![RunContent::Field(
            Field::from_raw("PAGE", FieldForm::Simple, vec![CT_R::new("old")]).unwrap(),
        )];
        let mut empty_parent =
            Field::from_raw("IF", FieldForm::Complex, vec![run.clone()]).unwrap();
        empty_parent.cached_result.clear();
        cases.push((
            "explicit empty parent".to_owned(),
            empty_parent,
            String::new(),
            "<p></p>\n".to_owned(),
            2,
            false,
            true,
        ));
        let mut same_parent = Field::from_raw("IF", FieldForm::Complex, vec![run]).unwrap();
        same_parent.cached_result = "old".to_owned();
        cases.push((
            "current equals derived".to_owned(),
            same_parent,
            "old".to_owned(),
            "<p>old</p>\n".to_owned(),
            2,
            false,
            false,
        ));
        cases.push((
            "empty cache".to_owned(),
            Field::from_raw("PAGE", FieldForm::Complex, Vec::new()).unwrap(),
            String::new(),
            "<p></p>\n".to_owned(),
            1,
            false,
            false,
        ));
        assert_eq!(cases.len(), 23);
        for (name, field, expected, html, nodes, derived, scalar) in cases {
            let before = field.clone();
            assert_eq!(
                field.effective_display(),
                expected,
                "{name}: selected original semantics"
            );
            FX349_ROOT_CLONES.set(0);
            FX349_NORMALIZATION_VISITS.set(0);
            let prepared = crate::emitter::prepare_field_display(&field).expect(&name);
            assert_eq!(FX349_ROOT_CLONES.get(), 1, "{name}");
            assert_eq!(FX349_NORMALIZATION_VISITS.get(), nodes, "{name}");
            assert_eq!(prepared.effective_display(), expected, "{name}");
            assert_eq!(prepared.cached_result, expected, "{name}");
            if derived {
                assert!(
                    prepared.cached_result_runs().is_some(),
                    "{name}: actual typed route"
                );
            }
            if scalar {
                assert!(
                    prepared.cached_result_runs().is_none(),
                    "{name}: explicit scalar authority"
                );
            }
            assert_eq!(field, before, "{name}: preparation cannot publish");
            let mut input = simple_input("");
            input.document = CT_Document::new();
            let mut paragraph = CT_P::new();
            paragraph.add_run("").content = vec![RunContent::Field(field)];
            input.document.body.add_paragraph(paragraph);
            let source = input.document.to_xml().unwrap();
            assert_eq!(
                to_html_fragment(&input, &HtmlOptions::default()),
                html,
                "{name}"
            );
            let markdown = if expected.is_empty() {
                "\n".to_owned()
            } else {
                format!("{expected}\n\n")
            };
            assert_eq!(to_markdown(&input), markdown, "{name}");
            assert_eq!(input.document.to_xml().unwrap(), source, "{name}");
        }
    }

    #[test]
    fn fx349_preparation_walk_visits_actual_cached_nodes_not_instruction_operands() {
        use rdocx_oxml::text::{
            CT_R, Field, FieldArgument, FieldForm, FieldInstruction, RunContent,
        };
        let leaf = || Field::from_raw("PAGE", FieldForm::Complex, vec![CT_R::new("leaf")]).unwrap();
        let mut one_run = CT_R::new("");
        one_run.content = vec![RunContent::Field(leaf())];
        let one = Field::from_raw("IF", FieldForm::Complex, vec![one_run]).unwrap();
        let mut wide_runs = Vec::new();
        for _ in 0..8 {
            let mut run = CT_R::new("");
            run.content = vec![RunContent::Field(leaf())];
            wide_runs.push(run);
        }
        let wide = Field::from_raw("IF", FieldForm::Complex, wide_runs).unwrap();
        let mut deep = leaf();
        for _ in 0..8 {
            let mut run = CT_R::new("");
            run.content = vec![RunContent::Field(deep)];
            deep = Field::from_raw("IF", FieldForm::Complex, vec![run]).unwrap();
        }
        let instruction = FieldInstruction::new(
            "IF",
            vec![
                FieldArgument::Nested(Box::new(leaf())),
                FieldArgument::Text("=".to_owned()),
                FieldArgument::Text("x".to_owned()),
                FieldArgument::Text("yes".to_owned()),
                FieldArgument::Text("no".to_owned()),
            ],
            Vec::new(),
        )
        .unwrap();
        let operand =
            Field::from_instruction(instruction, FieldForm::Complex, vec![CT_R::new("result")])
                .unwrap();
        assert_eq!(operand.nested_fields_in_source_order().len(), 1);
        assert!(operand.cached_fields_in_source_order().is_empty());
        for (name, field, nodes) in [
            ("no child", leaf(), 1),
            ("one child", one, 2),
            ("wide", wide, 9),
            ("deep", deep, 9),
            ("instruction-only child", operand, 1),
        ] {
            let before = field.clone();
            FX349_ROOT_CLONES.set(0);
            FX349_NORMALIZATION_VISITS.set(0);
            let prepared = crate::emitter::prepare_field_display(&field).expect(name);
            assert_eq!(FX349_ROOT_CLONES.get(), 1, "{name}");
            assert_eq!(FX349_NORMALIZATION_VISITS.get(), nodes, "{name}");
            assert_eq!(
                prepared.effective_display(),
                before.effective_display(),
                "{name}"
            );
            assert_eq!(field, before, "{name}");
        }
    }

    #[test]
    fn fx349_refused_child_only_edit_keeps_current_derived_fallback() {
        use rdocx_oxml::properties::CT_RPr;
        use rdocx_oxml::text::{CT_R, FieldForm, RunContent};
        let begin = r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="0"/></w:r>"#;
        let separate = r#"<w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>"#;
        let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let grandchild = r#"<w:ins w:id="45" w:author="Prior"><w:sdt><w:sdtPr/><w:sdtContent><w:fldSimple w:instr=" INNER "><w:r><w:t>stored</w:t></w:r></w:fldSimple></w:sdtContent></w:sdt></w:ins><w:del w:id="46" w:author="Prior"><w:r><w:delText>prior</w:delText></w:r></w:del>"#;
        let child = format!(
            r#"{begin}<w:r><w:instrText xml:space="preserve"> CHILD </w:instrText></w:r>{separate}{grandchild}{end}"#
        );
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{begin}<w:r><w:instrText xml:space="preserve"> ROOT </w:instrText></w:r>{separate}{child}{end}</w:p></w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).unwrap();
        let paragraph = document.body.paragraphs().next().unwrap();
        let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
            panic!("actual parsed outer owner")
        };
        let mut field = field.clone();
        assert_eq!(field.form(), FieldForm::Complex);
        assert_eq!(field.effective_instruction().name, "ROOT");
        assert!(field.cached_result_owner_projection().unwrap().is_some());
        assert_eq!(field.cached_fields_in_source_order().len(), 1);
        let parsed_child = field.cached_fields_in_source_order()[0];
        assert_eq!(parsed_child.form(), FieldForm::Complex);
        assert_eq!(parsed_child.effective_instruction().name, "CHILD");
        assert!(
            parsed_child
                .cached_result_owner_projection()
                .unwrap()
                .is_some()
        );
        assert_eq!(parsed_child.cached_fields_in_source_order().len(), 1);
        let parsed_grandchild = parsed_child.cached_fields_in_source_order()[0];
        assert_eq!(parsed_grandchild.form(), FieldForm::Simple);
        assert_eq!(parsed_grandchild.effective_instruction().name, "INNER");
        assert_eq!(parsed_grandchild.effective_display(), "stored");
        assert_eq!(parsed_grandchild.locked(), None);
        let parent_scalar = field.cached_result.clone();
        let child = field.cached_field_mut(0).unwrap();
        child.cached_result = "\u{2011}child-current".to_owned();
        child.cached_field_mut(0).unwrap().set_locked(Some(true));
        assert_eq!(
            child.cached_fields_in_source_order()[0].locked(),
            Some(true)
        );
        assert_eq!(
            field.cached_result, parent_scalar,
            "only actual child scalar and grandchild lock edited"
        );
        assert_ne!(
            field.cached_result, "\u{2011}child-current",
            "stored parent cache must be a stale discriminator"
        );
        assert_eq!(field.effective_display(), "\u{2011}child-current");
        assert_eq!(
            field
                .effective_display_field_segments()
                .iter()
                .map(|(text, _, _)| text.as_ref())
                .collect::<String>(),
            "\u{2011}child-current"
        );
        let before = field.clone();
        let mut refused = field.clone();
        let error = refused
            .normalize_cached_result_owner()
            .expect_err("actual locked-owner normalization refusal");
        assert!(
            matches!(error, rdocx_oxml::OxmlError::InvalidValue(ref message) if message == "ordered text override reaches a locked nested field owner"),
            "actual child override must reach the real locked grandchild: {error:?}"
        );
        assert!(
            crate::emitter::prepare_field_display(&field).is_none(),
            "actual optional preparation refuses"
        );
        assert_eq!(field, before, "refusal cannot mutate actual input");
        let mut input = simple_input("");
        let BodyContent::Paragraph(paragraph) =
            std::sync::Arc::make_mut(&mut input.document.body.content[0])
        else {
            panic!("actual host paragraph")
        };
        let mut run = CT_R::new("");
        run.properties = Some(CT_RPr {
            style_id: Some("HTMLCode".to_owned()),
            ..CT_RPr::default()
        });
        run.content = vec![RunContent::Field(field)];
        paragraph.runs = vec![run];
        let before = input.document.clone();
        assert_eq!(to_markdown(&input), "`\u{2011}child-current`\n\n");
        assert_eq!(
            to_html_fragment(&input, &HtmlOptions::default()),
            "<p>\u{2011}child-current</p>\n"
        );
        assert_eq!(input.document, before, "fallback reads cannot publish");
    }

    #[test]
    fn fx349_prepared_unwrapped_deleted_text_stays_hidden_but_ordinary_code_keeps_policy() {
        use rdocx_oxml::properties::CT_RPr;
        use rdocx_oxml::text::{CT_R, Field, FieldForm, RunContent};
        let mut reached = 0;
        for form in [FieldForm::Simple, FieldForm::Complex] {
            for code in [false, true] {
                let name = format!("{form:?}/code={code}");
                let mut run = CT_R::new("keep");
                let RunContent::Text(deleted) = CT_R::new("GONE").content.remove(0) else {
                    unreachable!()
                };
                run.content.push(RunContent::DeletedText(deleted));
                if code {
                    run.properties = Some(CT_RPr {
                        style_id: Some("HTMLCode".to_owned()),
                        ..CT_RPr::default()
                    });
                }
                let field = Field::from_raw("PAGE", form, vec![run.clone()])
                    .expect("normal typed cache factory");
                assert_eq!(
                    field.cached_result, "keepGONE",
                    "{name}: actual factory scalar, no fabricated acceptance"
                );
                let before = field.clone();
                let prepared = crate::emitter::prepare_field_display(&field).expect(&name);
                let selected = prepared
                    .cached_result_runs()
                    .expect("actual selected typed run");
                assert!(selected.iter().flat_map(|run| &run.content).any(|content| matches!(content, RunContent::DeletedText(text) if text.text == "GONE")), "{name}: normal preparation must really retain unwrapped typed payload before emitter");
                assert_eq!(field, before);
                let mut input = simple_input("");
                let BodyContent::Paragraph(paragraph) =
                    std::sync::Arc::make_mut(&mut input.document.body.content[0])
                else {
                    panic!("host paragraph")
                };
                paragraph.runs[0].content = vec![RunContent::Field(field)];
                let before = input.document.clone();
                assert_eq!(
                    to_html_fragment(&input, &HtmlOptions::default()),
                    "<p>keep</p>\n",
                    "{name}: accepted field HTML hides actual unwrapped deletion"
                );
                assert_eq!(
                    to_markdown(&input),
                    if code { "`keep`\n\n" } else { "keep\n\n" },
                    "{name}: accepted field Markdown hides actual unwrapped deletion"
                );
                assert_eq!(input.document, before);
                let mut ordinary = simple_input("");
                let BodyContent::Paragraph(paragraph) =
                    std::sync::Arc::make_mut(&mut ordinary.document.body.content[0])
                else {
                    panic!("ordinary paragraph")
                };
                paragraph.runs = vec![run];
                assert_eq!(
                    to_html_fragment(&ordinary, &HtmlOptions::default()),
                    "<p>keepGONE</p>\n",
                    "{name}: ordinary HTML policy unchanged"
                );
                assert_eq!(
                    to_markdown(&ordinary),
                    if code {
                        "`keepGONE`\n\n"
                    } else {
                        "keepGONE\n\n"
                    },
                    "{name}: ordinary code branch keeps its policy"
                );
                reached += 1;
            }
        }
        assert_eq!(reached, 4);
    }

    #[test]
    fn fx349_refused_owner_uses_current_literal_scalar_fallback_without_publication() {
        use rdocx_oxml::properties::CT_RPr;
        use rdocx_oxml::text::{CT_R, RunContent};
        let document = CT_Document::from_xml(br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr=" IF "><w:ins w:id="4" w:author="Ada"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins></w:fldSimple></w:p></w:body></w:document>"#).unwrap();
        let paragraph = document.body.paragraphs().next().unwrap();
        let RunContent::Field(field) = &paragraph.runs[0].content[0] else {
            panic!("actual parsed outer Field")
        };
        let mut field = field.clone();
        assert!(field.cached_result_owner_projection().unwrap().is_some());
        assert_eq!(field.cached_fields_in_source_order().len(), 1);
        field.cached_field_mut(0).unwrap().set_locked(Some(true));
        field.cached_result = "\u{2011}scalar".to_owned();
        let before = field.clone();
        assert_eq!(field.effective_display(), "\u{2011}scalar");
        assert!(crate::emitter::prepare_field_display(&field).is_none());
        assert_eq!(field, before);
        let mut input = simple_input("");
        input.document = CT_Document::new();
        let mut paragraph = CT_P::new();
        let mut run = CT_R::new("");
        run.properties = Some(CT_RPr {
            style_id: Some("HTMLCode".to_owned()),
            ..CT_RPr::default()
        });
        run.content = vec![RunContent::Field(field)];
        paragraph.runs.push(run);
        input.document.body.add_paragraph(paragraph);
        let before = input.document.clone();
        assert_eq!(to_markdown(&input), "`\u{2011}scalar`\n\n");
        assert_eq!(
            to_html_fragment(&input, &HtmlOptions::default()),
            "<p>\u{2011}scalar</p>\n"
        );
        assert_eq!(input.document, before);
    }

    #[test]
    fn fx349_field_specials_keep_actual_kind_in_html_and_markdown() {
        let mut failures = Vec::new();
        for (name, middle, html_middle, markdown_middle) in [
            ("no-break", "<w:noBreakHyphen/>", "&#8209;", "-"),
            ("soft", "<w:softHyphen/>", "&shy;", "\u{00ad}"),
            (
                "positional-tab",
                r#"<w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/>"#,
                "&emsp;",
                "\t",
            ),
            (
                "literal-no-break",
                "<w:t>\u{2011}</w:t>",
                "\u{2011}",
                "\u{2011}",
            ),
            (
                "literal-soft",
                "<w:t>\u{00ad}</w:t>",
                "\u{00ad}",
                "\u{00ad}",
            ),
            (
                "literal-tab",
                "<w:t xml:space=\"preserve\">\t</w:t>",
                "\t",
                "\t",
            ),
        ] {
            for simple in [false, true] {
                let result = format!(
                    r#"<w:r><w:rPr><w:rStyle w:val="HTMLCode"/></w:rPr><w:t>a</w:t>{middle}<w:t>b</w:t></w:r>"#
                );
                let field = if simple {
                    format!(r#"<w:fldSimple w:instr=" PAGE ">{result}</w:fldSimple>"#)
                } else {
                    format!(
                        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                    )
                };
                let xml = format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{field}</w:p></w:body></w:document>"#
                );
                let mut input = simple_input("");
                input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();
                let before = input.document.to_xml().unwrap();
                assert!(String::from_utf8_lossy(&before).contains(middle));
                let html = to_html_fragment(&input, &HtmlOptions::default());
                let expected_html_middle = if name == "literal-tab" && !simple {
                    "&emsp;"
                } else {
                    html_middle
                };
                if !html.contains(&format!("a{expected_html_middle}b")) {
                    failures.push(format!("{name} simple={simple} HTML: {html:?}"));
                }
                let markdown = to_markdown(&input);
                let expected = format!("`a{markdown_middle}b`\n\n");
                if markdown != expected {
                    failures.push(format!(
                        "{name} simple={simple} Markdown: expected {expected:?}, got {markdown:?}"
                    ));
                }
                assert_eq!(input.document.to_xml().unwrap(), before);
            }
        }
        assert!(failures.is_empty(), "{}", failures.join("\n"));
    }

    #[test]
    fn complex_field_cached_display_reaches_html_and_markdown() {
        let document = CT_Document::from_xml(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>DATE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t><w:tab/><w:t>two</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:br/><w:t>three</w:t><w:br w:type="page"/><w:t>four</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>"#,
        )
        .unwrap();
        let input = HtmlInput {
            document,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        };

        let html = to_html_fragment(&input, &HtmlOptions::default());
        assert!(
            html.contains("<strong>one&emsp;two</strong><em><br>three<hr>four</em>"),
            "{html}"
        );
        let markdown = to_markdown(&input);
        assert_eq!(markdown, "**one\ttwo**  \n*three*\n\n---\n\n*four*\n\n");
    }

    #[test]
    fn controls_revisions_and_wrappers_are_transparent_to_lists_links_and_merged_rows() {
        let input = |wrap: bool| {
            let control = |content: &str| {
                if wrap {
                    format!(
                        "<w:sdt><w:sdtPr><w:tag w:val=\"c\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"
                    )
                } else {
                    content.to_owned()
                }
            };
            let tracked = |kind: &str, content: &str| {
                if wrap {
                    format!(r#"<w:{kind} w:id="1" w:author="a">{content}</w:{kind}>"#)
                } else if kind == "ins" {
                    content.to_owned()
                } else {
                    String::new()
                }
            };
            let smart_tag = |content: &str| {
                if wrap {
                    format!(r#"<w:smartTag w:uri="u" w:element="e">{content}</w:smartTag>"#)
                } else {
                    content.to_owned()
                }
            };
            let item = |text: &str| {
                format!(
                    r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
                )
            };
            let body = [
                item("one"),
                control(&item("two")),
                item("three"),
                format!(
                    r#"<w:p><w:hyperlink r:id="rId1"><w:r><w:t>link</w:t></w:r>{}</w:hyperlink>{}{}{}</w:p>"#,
                    tracked("ins", r#"<w:r><w:t xml:space="preserve"> more</w:t></w:r>"#),
                    control(r#"<w:r><w:t xml:space="preserve"> wrapped</w:t></w:r>"#),
                    tracked("del", r#"<w:r><w:delText> gone</w:delText></w:r>"#),
                    smart_tag(r#"<w:r><w:t xml:space="preserve"> tagged</w:t></w:r>"#)
                ),
                format!(
                    r#"<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>merged</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr>{}</w:tbl>"#,
                    control(
                        r#"<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>"#
                    )
                ),
            ]
            .concat();
            let document = CT_Document::from_xml(
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
                )
                .as_bytes(),
            )
            .unwrap();
            let numbering = CT_Numbering::from_xml(
                br#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
            )
            .unwrap();
            HtmlInput {
                document,
                styles: CT_Styles::new_default(),
                numbering: Some(numbering),
                images: HashMap::new(),
                hyperlink_urls: HashMap::from([(
                    "rId1".to_owned(),
                    "https://example.com/".to_owned(),
                )]),
            }
        };
        let (wrapped, plain) = (input(true), input(false));

        let html = to_html_fragment(&wrapped, &HtmlOptions::default());
        assert_eq!(html, to_html_fragment(&plain, &HtmlOptions::default()));
        assert!(
            html.contains("<ol>\n<li>one</li>\n<li>two</li>\n<li>three</li>\n</ol>"),
            "{html}"
        );
        assert!(
            html.contains("<p><a href=\"https://example.com/\">link more</a> wrapped tagged</p>"),
            "{html}"
        );
        assert!(html.contains("<td rowspan=\"2\"><p>merged</p>"), "{html}");
        assert!(html.contains("<td><p>b</p>"), "{html}");

        let markdown = to_markdown(&wrapped);
        assert_eq!(markdown, to_markdown(&plain));
        assert!(
            markdown.contains("1. one\n1. two\n1. three\n"),
            "{markdown}"
        );
        assert!(
            markdown.contains("[link more](https://example.com/) wrapped tagged"),
            "{markdown}"
        );
        assert!(markdown.contains("|  | b |"), "{markdown}");
    }

    #[test]
    fn html_heading() {
        let mut doc = CT_Document::new();
        let mut p = CT_P::new();
        p.add_run("Chapter 1");
        p.properties = Some(rdocx_oxml::properties::CT_PPr {
            style_id: Some("Heading1".to_string()),
            ..Default::default()
        });
        doc.body.add_paragraph(p);

        let input = HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        };

        let html = to_html_fragment(&input, &HtmlOptions::default());
        assert!(html.contains("<h1"));
        assert!(html.contains("Chapter 1"));
    }

    #[test]
    fn html_table() {
        let mut doc = CT_Document::new();
        let mut tbl = rdocx_oxml::table::CT_Tbl::new();
        let mut row = rdocx_oxml::table::CT_Row::new();
        let mut cell = rdocx_oxml::table::CT_Tc::new();
        let mut p = CT_P::new();
        p.add_run("Cell text");
        cell.content = vec![rdocx_oxml::table::CellContent::Paragraph(p)];
        row.cells.push(cell);
        tbl.rows.push(row);
        doc.body
            .content
            .push(std::sync::Arc::new(BodyContent::Table(Box::new(tbl))));

        let input = HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        };

        let html = to_html_fragment(&input, &HtmlOptions::default());
        assert!(html.contains("<table"));
        assert!(html.contains("<td"));
        assert!(html.contains("Cell text"));
    }

    #[test]
    fn markdown_heading() {
        let mut doc = CT_Document::new();
        let mut p = CT_P::new();
        p.add_run("Title");
        p.properties = Some(rdocx_oxml::properties::CT_PPr {
            style_id: Some("Heading1".to_string()),
            ..Default::default()
        });
        doc.body.add_paragraph(p);

        let input = HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        };

        let md = to_markdown(&input);
        assert!(md.contains("# Title"));
    }

    #[test]
    fn html_bold_italic() {
        let mut doc = CT_Document::new();
        let mut p = CT_P::new();
        let mut r = rdocx_oxml::text::CT_R::new("bold text");
        r.properties = Some(rdocx_oxml::properties::CT_RPr {
            bold: Some(true),
            italic: Some(true),
            ..Default::default()
        });
        p.runs.push(r);
        doc.body.add_paragraph(p);

        let input = HtmlInput {
            document: doc,
            styles: CT_Styles::new_default(),
            numbering: None,
            images: HashMap::new(),
            hyperlink_urls: HashMap::new(),
        };

        let html = to_html_fragment(&input, &HtmlOptions::default());
        assert!(html.contains("<strong"));
        assert!(html.contains("<em"));
        assert!(html.contains("bold text"));
    }

    #[test]
    fn fx203_markdown_preserves_literal_whitespace_field_break_and_source_boundaries() {
        let cases = [
            (r#"<w:p><w:r><w:t xml:space="preserve"> \t </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> bold </w:t><w:br/></w:r></w:p>"#.replace("\\t", "\t"), "&#32;\t  **bold**   \n\n\n"),
            (r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>left</w:t></w:r><w:fldSimple w:instr=" AUTHOR "><w:r><w:rPr><w:b/></w:rPr><w:t>field</w:t></w:r></w:fldSimple><w:r><w:rPr><w:b/></w:rPr><w:t>right</w:t></w:r></w:p>"#.into(), "**left**__field__**right**\n\n"),
            (r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>left</w:t></w:r><w:customXml><w:fldSimple w:instr=" AUTHOR "><w:r><w:rPr><w:b/></w:rPr><w:t>field</w:t></w:r></w:fldSimple></w:customXml><w:r><w:rPr><w:b/></w:rPr><w:t>right</w:t></w:r></w:p>"#.into(), "**left**__field__**right**\n\n"),
            (r#"<w:p><w:hyperlink r:id="rId1"><w:r><w:rPr><w:b/></w:rPr><w:t>before</w:t><w:br w:type="page"/><w:t>after</w:t></w:r></w:hyperlink></w:p>"#.into(), "[**before**](https://example.com/a)\n\n---\n\n[**after**](https://example.com/a)\n\n"),
            (r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> \t </w:t></w:r></w:p>"#.replace("\\t", "\t"), " \t \n\n"),
            (r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>left</w:t></w:r><w:sdt><w:sdtContent><w:r><w:rPr><w:b/></w:rPr><w:t>control</w:t></w:r></w:sdtContent></w:sdt><w:ins w:id="1"><w:r><w:rPr><w:b/></w:rPr><w:t>inserted</w:t></w:r></w:ins><w:r><w:rPr><w:b/></w:rPr><w:t>right</w:t></w:r></w:p>"#.into(), "**left**__control__**inserted**__right__\n\n"),
            (r#"<w:p><w:fldSimple w:instr=" AUTHOR "><w:r><w:rPr><w:b/></w:rPr><w:t>before</w:t><w:br/><w:t>after</w:t><w:br w:type="column"/><w:t>end</w:t></w:r></w:fldSimple></w:p>"#.into(), "**before**  \n**after**  \n**end**\n\n"),
            (r#"<w:p><w:fldSimple w:instr=" AUTHOR "><w:r><w:rPr><w:b/></w:rPr><w:t>before</w:t><w:br/><w:t>after</w:t><w:br w:type="page"/><w:t>end</w:t></w:r></w:fldSimple></w:p>"#.into(), "**before**  \n**after**\n\n---\n\n**end**\n\n"),
            (r#"<w:p><w:sdt><w:sdtContent><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:sdt><w:sdtContent><w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t></w:r></w:sdtContent></w:sdt><w:ins w:id="2" w:author="Ada"><w:r><w:rPr><w:b/></w:rPr><w:t>C</w:t></w:r></w:ins><w:r><w:rPr><w:b/></w:rPr><w:t>D</w:t></w:r></w:sdtContent></w:sdt></w:p>"#.into(), "**A**__B__**C**__D__\n\n"),
        ];
        for (body, expected) in cases {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:q="urn:opaque"><w:body>{body}</w:body></w:document>"#
            );
            let input = HtmlInput {
                document: CT_Document::from_xml(xml.as_bytes()).unwrap(),
                styles: CT_Styles::new_default(),
                numbering: None,
                images: HashMap::new(),
                hyperlink_urls: HashMap::from([("rId1".into(), "https://example.com/a".into())]),
            };
            let before = input.document.to_xml().unwrap();
            if body.contains("fldSimple") {
                let BodyContent::Paragraph(paragraph) = input.document.body.content[0].as_ref()
                else {
                    panic!("the field fixture owns one paragraph");
                };
                assert!(paragraph.accepted_view().runs.iter().all(|run| {
                    run.content
                        .iter()
                        .all(|content| !matches!(content, rdocx_oxml::text::RunContent::Field(_)))
                }));
                let (accepted, boundaries) = paragraph.accepted_view_with_field_owners();
                assert!(!boundaries.is_empty());
                assert!(boundaries.iter().all(|at| *at <= accepted.runs.len()));
                if body.contains(r#"<w:br w:type="column"/>"#)
                    || body.contains(r#"<w:br w:type="page"/>"#)
                {
                    let (expected_field_text, expected_break) =
                        if body.contains(r#"<w:br w:type="column"/>"#) {
                            ("before\nafter\u{b}end", rdocx_oxml::text::BreakType::Column)
                        } else {
                            ("before\nafter\u{c}end", rdocx_oxml::text::BreakType::Page)
                        };
                    // `paragraph.accepted_text()` uses Field display, which preserves
                    // typed page (\u{c}) and column (\u{b}) breaks. Flattened
                    // `accepted.accepted_text()` maps every run break to `\n`.
                    assert_eq!(paragraph.accepted_text(), expected_field_text);
                    assert_eq!(accepted.accepted_text(), "before\nafter\nend");
                    let content = accepted
                        .runs
                        .iter()
                        .flat_map(|run| &run.content)
                        .collect::<Vec<_>>();
                    assert_eq!(content.len(), 5);
                    assert!(
                        matches!(content[0], rdocx_oxml::text::RunContent::Text(text) if text.text == "before")
                    );
                    assert!(matches!(
                        content[1],
                        rdocx_oxml::text::RunContent::Break(rdocx_oxml::text::BreakType::Line)
                    ));
                    assert!(
                        matches!(content[2], rdocx_oxml::text::RunContent::Text(text) if text.text == "after")
                    );
                    assert!(matches!(
                        content[3],
                        rdocx_oxml::text::RunContent::Break(kind) if *kind == expected_break
                    ));
                    assert!(
                        matches!(content[4], rdocx_oxml::text::RunContent::Text(text) if text.text == "end")
                    );
                } else {
                    assert_eq!(accepted.accepted_text(), paragraph.accepted_text());
                }
            }
            assert_eq!(to_markdown(&input), expected, "{body}");
            assert_eq!(input.document.to_xml().unwrap(), before);
        }
    }

    #[test]
    fn fx395_two_inner_destinations_outer_precedence_and_sdt_code_properties() {
        use rdocx_oxml::content_control::SdtContent;
        use rdocx_oxml::properties::CT_RPr;
        let ordinary = simple_input("ordinary");
        assert!(matches!(
            ordinary
                .document
                .body
                .paragraphs()
                .next()
                .unwrap()
                .accepted_view(),
            std::borrow::Cow::Borrowed(_)
        ));
        let mut completed = 0;
        for mode in [
            "inner", "outer", "sdt-code", "joined", "cell", "block", "authored",
        ] {
            let result = r#"<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>U</w:t></w:r><w:hyperlink r:id="one"><w:r><w:t>x</w:t></w:r></w:hyperlink><w:r><w:t>V</w:t></w:r><w:hyperlink r:id="two"><w:r><w:t>x</w:t></w:r></w:hyperlink><w:hyperlink r:id="empty"/>"#;
            let field = format!(r#"<w:fldSimple w:instr="DATE">{result}</w:fldSimple>"#);
            let content = match mode {
                "outer" => format!(
                    r#"<w:hyperlink r:id="outer"><w:ins w:id="8" w:author="Ada">{field}</w:ins></w:hyperlink>"#
                ),
                "sdt-code" => format!("<w:sdt><w:sdtContent>{field}</w:sdtContent></w:sdt>"),
                _ => field,
            };
            let ppr = if mode == "joined" {
                r#"<w:pPr><w:rPr><w:del w:id="9" w:author="Ada"/></w:rPr></w:pPr>"#
            } else {
                ""
            };
            let paragraph_xml =
                format!("<w:p>{ppr}<w:r><w:t>P</w:t></w:r>{content}<w:r><w:t>Z</w:t></w:r></w:p>");
            let body = if mode == "block" {
                format!("<w:sdt><w:sdtContent>{paragraph_xml}</w:sdtContent></w:sdt>")
            } else {
                paragraph_xml
            };
            let following = if mode == "joined" {
                "<w:p><w:r><w:t>Q</w:t></w:r></w:p>"
            } else {
                ""
            };
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}{following}</w:body></w:document>"#
            );
            let mut input = simple_input("");
            input.document = CT_Document::from_xml(xml.as_bytes()).unwrap();
            if mode == "outer" {
                let BodyContent::Paragraph(paragraph) =
                    std::sync::Arc::make_mut(&mut input.document.body.content[0])
                else {
                    panic!("actual parsed paragraph")
                };
                assert_eq!(paragraph.hyperlinks.len(), 1);
                let descriptor = &paragraph.hyperlinks[0];
                assert_eq!(descriptor.rel_id.as_deref(), Some("outer"));
                assert_eq!(
                    descriptor.run_start, descriptor.run_end,
                    "revision-backed collapsed physical run span"
                );
                assert!(
                    descriptor.preserved_raw_before.is_some(),
                    "actual revision-backed source descriptor"
                );
                assert_eq!(paragraph.revisions.len(), 1);
                assert_eq!(
                    paragraph.revisions[0].0, descriptor.run_start,
                    "same real paragraph boundary"
                );
                assert_eq!(
                    rdocx_oxml::text::hyperlink_revision_index(paragraph.revisions[0].1),
                    Some(0),
                    "actual enclosing-link association"
                );
                let materialized = paragraph.revisions[0]
                    .2
                    .physical_content_paragraph_mut()
                    .unwrap()
                    .expect("real parsed revision materialization");
                assert_eq!(materialized.runs.len(), 1);
                let [rdocx_oxml::text::RunContent::Field(field)] =
                    materialized.runs[0].content.as_slice()
                else {
                    panic!("actual semantic Field")
                };
                assert!(field.source_owner_id().is_some());
                assert_eq!(field.cached_result, "UxVx");
                let result = field
                    .stored_ordered_result()
                    .expect("real ordered Field result");
                assert_eq!(
                    result
                        .hyperlinks
                        .iter()
                        .filter(|link| link.run_start < link.run_end)
                        .filter_map(|link| link.rel_id.as_deref())
                        .collect::<Vec<_>>(),
                    ["one", "two"]
                );
                assert_eq!(result.accepted_text(), "UxVx");
            }
            for (id, target) in [
                ("one", "one"),
                ("two", "two"),
                ("outer", "outer"),
                ("empty", "empty"),
            ] {
                input
                    .hyperlink_urls
                    .insert(id.into(), format!("https://example.invalid/{target}"));
            }
            if mode == "authored" {
                use rdocx_oxml::text::{CT_R, Field, FieldForm, RunContent};
                let field =
                    Field::from_raw("DATE", FieldForm::Simple, vec![CT_R::new("scalar")]).unwrap();
                assert!(field.source_owner_id().is_none());
                let mut carrier = CT_R::new("");
                carrier.content = vec![RunContent::Field(field)];
                let mut paragraph = CT_P::new();
                paragraph.runs = vec![CT_R::new("P"), carrier, CT_R::new("Z")];
                input.document = CT_Document::new();
                input.document.body.add_paragraph(paragraph);
            }
            if mode == "cell" {
                use rdocx_oxml::table::{CT_Row, CT_Tbl, CT_Tc, CellContent};
                let paragraph = input.document.body.paragraphs().next().unwrap().clone();
                let mut table = CT_Tbl::new();
                let mut row = CT_Row::new();
                let mut cell = CT_Tc::new();
                cell.content = vec![CellContent::Paragraph(paragraph)];
                row.cells.push(cell);
                table.rows.push(row);
                input.document.body.content =
                    vec![std::sync::Arc::new(BodyContent::Table(Box::new(table)))];
            }
            if mode == "joined" {
                assert!(input.document.body.accepted_paragraph_joins_next(0));
            }
            if mode == "sdt-code" {
                let BodyContent::Paragraph(paragraph) =
                    std::sync::Arc::make_mut(&mut input.document.body.content[0])
                else {
                    panic!("actual paragraph");
                };
                let SdtContent::Run(carrier) = &mut paragraph.content_controls[0].3.content[0]
                else {
                    panic!("actual SDT Field carrier");
                };
                carrier.properties = Some(CT_RPr {
                    style_id: Some("HTMLCode".into()),
                    bold: Some(true),
                    ..Default::default()
                });
            }
            let before = input.document.clone();
            let bytes = input.document.to_xml().unwrap();
            let paragraph: &CT_P = match input.document.body.content[0].as_ref() {
                BodyContent::Paragraph(paragraph) => paragraph,
                BodyContent::Table(table) => {
                    assert_eq!((table.rows.len(), table.rows[0].cells.len()), (1, 1));
                    let rdocx_oxml::table::CellContent::Paragraph(paragraph) =
                        &table.rows[0].cells[0].content[0]
                    else {
                        panic!("actual cell paragraph");
                    };
                    paragraph
                }
                BodyContent::ContentControl(control) => {
                    let SdtContent::Paragraph(paragraph) = &control.content[0] else {
                        panic!("actual block-control paragraph");
                    };
                    paragraph
                }
                _ => panic!("actual supported physical paragraph owner"),
            };
            let paths = paragraph.accepted_run_paths();
            let physical = paths
                .iter()
                .map(|path| paragraph.accepted_run(path).unwrap().clone())
                .collect::<Vec<_>>();
            for preserve in [false, true] {
                let view = if preserve {
                    paragraph.accepted_view_with_field_owners().0
                } else {
                    paragraph.accepted_view()
                };
                if mode == "authored" {
                    assert_eq!(
                        view.runs
                            .iter()
                            .map(rdocx_oxml::text::CT_R::text)
                            .collect::<String>(),
                        "PZ",
                        "generic lower text intentionally excludes source-none Simple Field display"
                    );
                    assert_eq!(view.runs.len(), 3);
                    assert_eq!(view.runs[0].text(), "P");
                    assert_eq!(view.runs[2].text(), "Z");
                    let [rdocx_oxml::text::RunContent::Field(field)] =
                        view.runs[1].content.as_slice()
                    else {
                        panic!("actual retained authored Field carrier")
                    };
                    assert_eq!(field.form(), rdocx_oxml::text::FieldForm::Simple);
                    assert!(field.source_owner_id().is_none());
                    assert!(field.source_replacement().unwrap().is_none());
                    assert_eq!(field.cached_result, "scalar");
                    assert_eq!(field.effective_display(), "scalar");
                    assert_eq!(
                        field
                            .cached_result_runs()
                            .expect("real authored typed cache")
                            .iter()
                            .map(rdocx_oxml::text::CT_R::text)
                            .collect::<String>(),
                        "scalar"
                    );
                    assert_eq!(
                        view.runs[1], paragraph.runs[1],
                        "view retains exact current authored Field and run"
                    );
                    assert_eq!(
                        paragraph.runs,
                        before.body.paragraphs().next().unwrap().runs,
                        "actual original physical authored run graph"
                    );
                    assert!(view.hyperlinks.is_empty());
                    continue;
                }
                assert_eq!(
                    view.runs
                        .iter()
                        .map(rdocx_oxml::text::CT_R::text)
                        .collect::<String>(),
                    "PUxVxZ"
                );
                let links = view
                    .hyperlinks
                    .iter()
                    .map(|link| {
                        (
                            link.rel_id.as_deref().unwrap(),
                            link.run_start,
                            link.run_end,
                        )
                    })
                    .collect::<Vec<_>>();
                if mode == "outer" {
                    assert_eq!(links, [("outer", 1, 5)]);
                } else {
                    assert_eq!(links, [("one", 2, 3), ("two", 4, 5)]);
                }
                if mode == "sdt-code" {
                    for run in &view.runs[1..5] {
                        assert_eq!(
                            run.properties.as_ref().unwrap().style_id.as_deref(),
                            Some("HTMLCode")
                        );
                    }
                    assert_eq!(view.runs[1].properties.as_ref().unwrap().bold, Some(false));
                    assert_eq!(view.runs[2].properties.as_ref().unwrap().bold, Some(true));
                }
            }
            let html = to_html_fragment(&input, &HtmlOptions::default());
            let markdown = to_markdown(&input);
            if mode == "authored" {
                assert_eq!(html, "<p>PscalarZ</p>\n");
                assert_eq!(markdown, "PscalarZ\n\n");
            } else if mode == "outer" {
                assert_eq!(
                    html,
                    "<p>P<a href=\"https://example.invalid/outer\">UxVx</a>Z</p>\n"
                );
                assert_eq!(markdown, "P[UxVx](https://example.invalid/outer)Z\n\n");
            } else if mode == "inner" || mode == "joined" {
                let suffix = if mode == "joined" { "Q" } else { "" };
                assert_eq!(
                    html,
                    format!(
                        "<p>PU<a href=\"https://example.invalid/one\">x</a>V<a href=\"https://example.invalid/two\">x</a>Z{suffix}</p>\n"
                    )
                );
                assert_eq!(
                    markdown,
                    format!(
                        "PU[x](https://example.invalid/one)V[x](https://example.invalid/two)Z{suffix}\n\n"
                    )
                );
            } else {
                if mode == "sdt-code" {
                    assert_eq!(
                        html,
                        "<p>PU<a href=\"https://example.invalid/one\"><strong>x</strong></a><strong>V</strong><a href=\"https://example.invalid/two\"><strong>x</strong></a>Z</p>\n",
                        "HTML uses existing direct formatting, with explicit false on U"
                    );
                    assert_eq!(
                        markdown,
                        "P`U`[**`x`**](https://example.invalid/one)**`V`**[**`x`**](https://example.invalid/two)Z\n\n",
                        "recognized HTMLCode preserves code inside each actual link and effective bold outside it"
                    );
                }
                if mode == "cell" {
                    assert!(html.contains("<table"));
                }
                for target in ["one", "two"] {
                    assert!(html.contains(&format!("href=\"https://example.invalid/{target}\"")));
                    assert!(markdown.contains(&format!("https://example.invalid/{target}")));
                }
            }
            assert_eq!(
                html.matches("<a ").count(),
                if mode == "authored" {
                    0
                } else if mode == "outer" {
                    1
                } else {
                    2
                }
            );
            assert!(!html.contains("https://example.invalid/empty"));
            assert_eq!(input.document, before);
            assert_eq!(input.document.to_xml().unwrap(), bytes);
            assert_eq!(paragraph.accepted_run_paths(), paths);
            assert_eq!(
                paths
                    .iter()
                    .map(|path| paragraph.accepted_run(path).unwrap().clone())
                    .collect::<Vec<_>>(),
                physical
            );
            completed += 1;
            eprintln!(
                "F395_LINKS mode={mode} exactdestinations/precedence/empty/code/physical/noMutation qualified"
            );
        }
        assert_eq!(completed, 7);
    }
}
