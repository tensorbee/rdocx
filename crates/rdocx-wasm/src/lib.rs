//! WebAssembly bindings for rdocx.
//!
//! Provides JavaScript-friendly API for creating, opening, and converting
//! DOCX documents entirely in the browser or Node.js — no server needed.

use wasm_bindgen::prelude::*;

/// A Word document (.docx) that can be created, modified, and exported.
#[wasm_bindgen]
pub struct WasmDocument {
    inner: rdocx::Document,
}

impl Default for WasmDocument {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl WasmDocument {
    /// Create a new, empty document.
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        Self {
            inner: rdocx::Document::new(),
        }
    }

    /// Open a document from DOCX bytes.
    #[wasm_bindgen(js_name = "fromBytes")]
    pub fn from_bytes(data: &[u8]) -> Result<WasmDocument, JsValue> {
        let inner = rdocx::Document::from_bytes(data).map_err(to_js_error)?;
        Ok(Self { inner })
    }

    /// Add a paragraph with the given text.
    #[wasm_bindgen(js_name = "addParagraph")]
    pub fn add_paragraph(&mut self, text: &str) {
        self.inner.add_paragraph(text);
    }

    /// Add a heading paragraph (level 1-6).
    #[wasm_bindgen(js_name = "addHeading")]
    pub fn add_heading(&mut self, text: &str, level: u32) {
        let level = level.clamp(1, 6);
        self.inner
            .add_paragraph(text)
            .set_style(&format!("Heading{level}"));
    }

    /// Add a paragraph with bold text.
    #[wasm_bindgen(js_name = "addBoldParagraph")]
    pub fn add_bold_paragraph(&mut self, text: &str) {
        self.inner.add_paragraph("").add_run(text).set_bold(true);
    }

    /// Add a simple table with the given number of rows and columns.
    #[wasm_bindgen(js_name = "addTable")]
    pub fn add_table(&mut self, rows: u32, cols: u32) {
        self.inner.add_table(rows as usize, cols as usize);
    }

    /// Get the text content of the entire document.
    #[wasm_bindgen(js_name = "getText")]
    pub fn get_text(&self) -> String {
        self.inner.text()
    }

    /// Get the number of paragraphs in the document.
    #[wasm_bindgen(js_name = "paragraphCount")]
    pub fn paragraph_count(&self) -> u32 {
        self.inner.paragraph_count() as u32
    }

    /// Export as DOCX bytes.
    #[wasm_bindgen(js_name = "toDocxBytes")]
    pub fn to_docx_bytes(&mut self) -> Result<Vec<u8>, JsValue> {
        self.inner.to_bytes().map_err(to_js_error)
    }

    /// Render the document as PDF bytes.
    #[cfg(feature = "render")]
    #[wasm_bindgen(js_name = "toPdf")]
    pub fn to_pdf(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.to_pdf().map_err(to_js_error)
    }

    /// Render the document as PDF bytes with optional revision view, revision
    /// style, and caller-supplied font `[familyName, Uint8Array]` pairs.
    #[cfg(feature = "render")]
    #[wasm_bindgen(js_name = "toPdfWithOptions")]
    pub fn to_pdf_with_options(
        &self,
        revision_view: Option<String>,
        revision_style: Option<String>,
        fonts: Option<js_sys::Array>,
    ) -> Result<Vec<u8>, JsValue> {
        let options =
            parse_wasm_render_options(revision_view.as_deref(), revision_style.as_deref())
                .map_err(|message| JsValue::from_str(&message))?;
        let owned_fonts = match fonts {
            Some(array) => decode_caller_fonts(&array)?,
            None => Vec::new(),
        };
        render_pdf_with_options_and_fonts(&self.inner, options, &owned_fonts).map_err(to_js_error)
    }

    /// Compare this document against `edited` and return redline DOCX bytes
    /// without mutating either document.
    #[wasm_bindgen(js_name = "compareToDocxBytes")]
    pub fn compare_to_docx_bytes(
        &self,
        edited: &WasmDocument,
        author: &str,
        timestamp: &str,
        granularity: Option<String>,
        best_effort: Option<bool>,
    ) -> Result<Vec<u8>, JsValue> {
        compare_to_docx_bytes_inner(
            &self.inner,
            &edited.inner,
            author,
            timestamp,
            granularity.as_deref(),
            best_effort.unwrap_or(false),
        )
        .map_err(|message| JsValue::from_str(&message))
    }

    /// Accept all tracked revisions in this document and return the count accepted.
    #[wasm_bindgen(js_name = "acceptAllRevisions")]
    pub fn accept_all_revisions(&mut self) -> Result<u32, JsValue> {
        let count = self.inner.accept_all().map_err(to_js_error)?;
        u32::try_from(count).map_err(|_| JsValue::from_str("revision count exceeds u32::MAX"))
    }

    /// Reject all tracked revisions in this document and return the count rejected.
    #[wasm_bindgen(js_name = "rejectAllRevisions")]
    pub fn reject_all_revisions(&mut self) -> Result<u32, JsValue> {
        let count = self.inner.reject_all().map_err(to_js_error)?;
        u32::try_from(count).map_err(|_| JsValue::from_str("revision count exceeds u32::MAX"))
    }

    /// Convert to a complete HTML document string.
    #[wasm_bindgen(js_name = "toHtml")]
    pub fn to_html(&self) -> String {
        self.inner.to_html()
    }

    /// Convert to an HTML fragment (body content only).
    #[wasm_bindgen(js_name = "toHtmlFragment")]
    pub fn to_html_fragment(&self) -> String {
        self.inner.to_html_fragment()
    }

    /// Convert to Markdown.
    #[wasm_bindgen(js_name = "toMarkdown")]
    pub fn to_markdown(&self) -> String {
        self.inner.to_markdown()
    }

    /// Replace all occurrences of a placeholder with a value.
    #[wasm_bindgen(js_name = "replacePlaceholder")]
    pub fn replace_placeholder(&mut self, placeholder: &str, value: &str) -> u32 {
        self.inner.replace_text(placeholder, value) as u32
    }
}

fn to_js_error(error: rdocx::Error) -> JsValue {
    JsValue::from_str(&error.to_string())
}

#[cfg(feature = "render")]
fn parse_wasm_render_options(
    revision_view: Option<&str>,
    revision_style: Option<&str>,
) -> Result<rdocx::RenderOptions, String> {
    let revision_view = match revision_view.unwrap_or("accepted") {
        "accepted" => rdocx::RevisionView::Accepted,
        "tracked" => rdocx::RevisionView::Tracked,
        other => {
            return Err(format!(
                "unknown revision view {other:?}, expected accepted or tracked"
            ));
        }
    };
    let revision_style = match revision_style.unwrap_or("plain") {
        "plain" => rdocx::RevisionStyle::Plain,
        "legal" => rdocx::RevisionStyle::Legal,
        "word" => rdocx::RevisionStyle::WordAuthors,
        other => {
            return Err(format!(
                "unknown revision style {other:?}, expected plain, legal, or word"
            ));
        }
    };
    if revision_style != rdocx::RevisionStyle::Plain
        && revision_view != rdocx::RevisionView::Tracked
    {
        return Err("revisionStyle applies only with revisionView=\"tracked\"".to_owned());
    }
    Ok(rdocx::RenderOptions {
        revision_view,
        revision_style,
        use_system_fonts: false,
    })
}

#[cfg(feature = "render")]
const MAX_CALLER_FONTS: u32 = 256;

#[cfg(feature = "render")]
fn decode_caller_fonts(array: &js_sys::Array) -> Result<Vec<(String, Vec<u8>)>, JsValue> {
    use wasm_bindgen::JsCast;

    if !js_sys::Array::is_array(array.as_ref()) {
        return Err(JsValue::from_str(
            "fonts must be an array of [familyName, Uint8Array] pairs",
        ));
    }
    let len = array.length();
    if len > MAX_CALLER_FONTS {
        return Err(JsValue::from_str(&format!(
            "fonts array length {len} exceeds maximum of {MAX_CALLER_FONTS}"
        )));
    }
    let mut fonts = Vec::new();
    for idx in 0..len {
        let entry = array.get(idx);
        if !js_sys::Array::is_array(&entry) {
            return Err(JsValue::from_str(&format!(
                "fonts[{idx}] must be a [familyName, Uint8Array] pair"
            )));
        }
        let pair: js_sys::Array = entry.unchecked_into();
        if pair.length() != 2 {
            return Err(JsValue::from_str(&format!(
                "fonts[{idx}] must have length 2 ([familyName, Uint8Array])"
            )));
        }
        let family = pair.get(0).as_string().ok_or_else(|| {
            JsValue::from_str(&format!("fonts[{idx}][0] family name must be a string"))
        })?;
        if family.trim().is_empty() {
            return Err(JsValue::from_str(&format!(
                "fonts[{idx}][0] family name must not be empty"
            )));
        }
        let bytes_array: js_sys::Uint8Array = pair.get(1).dyn_into().map_err(|_| {
            JsValue::from_str(&format!("fonts[{idx}][1] font data must be a Uint8Array"))
        })?;
        fonts.push((family, bytes_array.to_vec()));
    }
    Ok(fonts)
}

#[cfg(feature = "render")]
fn render_pdf_with_options_and_fonts(
    document: &rdocx::Document,
    options: rdocx::RenderOptions,
    fonts: &[(String, Vec<u8>)],
) -> rdocx::Result<Vec<u8>> {
    if fonts.is_empty() {
        document.to_pdf_with_options(options)
    } else {
        let font_refs: Vec<(&str, &[u8])> = fonts
            .iter()
            .map(|(family, data)| (family.as_str(), data.as_slice()))
            .collect();
        document.to_pdf_with_fonts_deterministic_and_options(&font_refs, options)
    }
}

fn parse_wasm_granularity(
    granularity: Option<&str>,
) -> Result<rdocx::ComparisonGranularity, String> {
    match granularity.unwrap_or("run") {
        "run" => Ok(rdocx::ComparisonGranularity::Run),
        "word" => Ok(rdocx::ComparisonGranularity::Word),
        "character" => Ok(rdocx::ComparisonGranularity::Character),
        other => Err(format!(
            "unknown granularity {other:?}, expected run, word, or character"
        )),
    }
}

fn compare_to_docx_bytes_inner(
    base: &rdocx::Document,
    edited: &rdocx::Document,
    author: &str,
    timestamp: &str,
    granularity: Option<&str>,
    best_effort: bool,
) -> Result<Vec<u8>, String> {
    let options = rdocx::ComparisonOptions {
        granularity: parse_wasm_granularity(granularity)?,
        ..rdocx::ComparisonOptions::default()
    };
    let mut candidate = base.clone_for_staging();
    if best_effort {
        candidate
            .compare_best_effort(edited, author, timestamp, &options)
            .map_err(|error| error.to_string())?;
    } else {
        candidate
            .compare_with_options(edited, author, timestamp, &options)
            .map_err(|error| error.to_string())?;
    }
    candidate.to_bytes().map_err(|error| error.to_string())
}

#[cfg(test)]
mod tests {
    use super::*;
    use oxml_opc::OpcPackage;
    use std::collections::BTreeSet;

    const DOCUMENT_CONTENT_TYPE: &str =
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    const STYLES_CONTENT_TYPE: &str =
        "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
    const PNG_1_BY_1: &[u8] = &[
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0xf8,
        0xcf, 0xc0, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01, 0xe2, 0x21, 0xbc, 0x33, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
    ];

    fn package_fixture() -> Vec<u8> {
        let mut document = rdocx::Document::new();
        document.add_paragraph("Before image");
        document.add_picture(
            PNG_1_BY_1,
            "pixel.png",
            rdocx::Length::inches(1.0),
            rdocx::Length::inches(1.0),
        );
        document.set_header("Preserved header");
        document.add_numbered_list_item("Numbered item", 0);
        document.to_bytes().expect("fixture should serialize")
    }

    fn assert_complete_package_round_trip(source: &[u8], output: &[u8]) {
        let source_package = OpcPackage::from_reader(std::io::Cursor::new(source)).unwrap();
        let output_package = OpcPackage::from_reader(std::io::Cursor::new(output)).unwrap();

        assert_eq!(
            source_package.parts.keys().collect::<BTreeSet<_>>(),
            output_package.parts.keys().collect::<BTreeSet<_>>(),
            "the complete part inventory must survive"
        );
        assert_eq!(
            source_package.content_types.defaults,
            output_package.content_types.defaults
        );
        assert_eq!(
            source_package.content_types.overrides,
            output_package.content_types.overrides
        );
        assert_eq!(
            source_package.package_rels.items,
            output_package.package_rels.items
        );
        assert_eq!(
            source_package.part_rels.keys().collect::<BTreeSet<_>>(),
            output_package.part_rels.keys().collect::<BTreeSet<_>>()
        );
        for (part_name, relationships) in &source_package.part_rels {
            assert_eq!(
                relationships.items, output_package.part_rels[part_name].items,
                "relationships for {part_name} must survive"
            );
        }

        for part_name in source_package.parts.keys().filter(|name| {
            !matches!(
                name.as_str(),
                "/word/document.xml"
                    | "/word/styles.xml"
                    | "/word/numbering.xml"
                    | "/docProps/core.xml"
                    | "/word/footnotes.xml"
            )
        }) {
            assert_eq!(
                source_package.parts[part_name], output_package.parts[part_name],
                "opaque part {part_name} must survive byte-identically"
            );
        }

        let reopened = rdocx::Document::from_bytes(output).expect("output should reopen");
        assert_eq!(reopened.header_text().as_deref(), Some("Preserved header"));
        assert_eq!(reopened.images().len(), 1);
        let numbered = reopened
            .paragraphs()
            .into_iter()
            .find(|paragraph| paragraph.text() == "Numbered item")
            .expect("numbered paragraph should survive");
        assert!(numbered.numbering().is_some());
    }

    #[test]
    fn document_with_images_headers_and_numbering_round_trips_every_part_intact() {
        let source = package_fixture();
        let mut document = WasmDocument::from_bytes(&source).expect("fixture should open");
        let output = document
            .to_docx_bytes()
            .expect("WASM document should serialize");

        assert_complete_package_round_trip(&source, &output);
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn wasm_round_trip_preserves_the_complete_package_in_node() {
        use js_sys::{Function, Reflect, Uint8Array};
        use wasm_bindgen::JsCast;

        let source = package_fixture();
        let probe = JsValue::from(WasmDocument::new());
        let constructor = Reflect::get(&probe, &JsValue::from_str("constructor"))
            .expect("generated class constructor should be visible");
        let from_bytes: Function = Reflect::get(&constructor, &JsValue::from_str("fromBytes"))
            .expect("generated fromBytes should be visible")
            .dyn_into()
            .expect("fromBytes should be callable");
        let input = Uint8Array::from(source.as_slice());
        let document = from_bytes
            .call1(&constructor, &input)
            .expect("fromBytes should accept Uint8Array");
        let to_docx_bytes: Function = Reflect::get(&document, &JsValue::from_str("toDocxBytes"))
            .expect("generated toDocxBytes should be visible")
            .dyn_into()
            .expect("toDocxBytes should be callable");
        let output = to_docx_bytes
            .call0(&document)
            .expect("toDocxBytes should return bytes");
        assert!(output.is_instance_of::<Uint8Array>());
        let output = Uint8Array::new(&output).to_vec();

        assert_complete_package_round_trip(&source, &output);
    }

    #[cfg(all(target_arch = "wasm32", feature = "render"))]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn to_pdf_in_node_returns_a_complete_pdf_with_an_embedded_bundled_font() {
        use js_sys::{Function, Reflect, Uint8Array};
        use wasm_bindgen::JsCast;

        let document = JsValue::from(WasmDocument::new());
        let add_paragraph: Function = Reflect::get(&document, &JsValue::from_str("addParagraph"))
            .expect("generated addParagraph should be visible")
            .dyn_into()
            .expect("addParagraph should be callable");
        add_paragraph
            .call1(
                &document,
                &JsValue::from_str("Bundled font PDF from WebAssembly"),
            )
            .expect("addParagraph should accept text");
        let to_pdf: Function = Reflect::get(&document, &JsValue::from_str("toPdf"))
            .expect("generated toPdf should be visible")
            .dyn_into()
            .expect("toPdf should be callable");
        let pdf = to_pdf.call0(&document).expect("toPdf should return bytes");
        assert!(pdf.is_instance_of::<Uint8Array>());
        let pdf = Uint8Array::new(&pdf).to_vec();
        let pdf_text = String::from_utf8_lossy(&pdf);

        assert!(pdf.starts_with(b"%PDF-"));
        assert!(pdf.ends_with(b"%%EOF"));
        assert!(pdf_text.contains("/Subtype /Type0"));
        assert!(pdf_text.contains("/FontFile2"));
        assert!(pdf_text.contains("/BaseFont /Carlito"));
    }

    #[test]
    fn wasm_new_document_uses_the_shared_word_package_setup() {
        let mut document = WasmDocument::new();
        let bytes = document.to_docx_bytes().unwrap();
        let package = OpcPackage::from_reader(std::io::Cursor::new(bytes)).unwrap();

        assert_eq!(
            package.main_document_part().as_deref(),
            Some("/word/document.xml")
        );
        assert_eq!(
            package.content_types.content_type_for("/word/document.xml"),
            Some(DOCUMENT_CONTENT_TYPE)
        );
        assert_eq!(
            package.content_types.content_type_for("/word/styles.xml"),
            Some(STYLES_CONTENT_TYPE)
        );
        assert!(package.get_part("/word/styles.xml").is_some());
        let styles = package
            .get_part_rels("/word/document.xml")
            .and_then(|rels| rels.get_by_type(oxml_opc::relationship::rel_types::STYLES))
            .expect("WASM document must relate its styles part");
        assert_eq!(styles.target, "styles.xml");
    }

    #[test]
    fn word_native_defaults_and_wasm_isolation_are_manifest_contracts() {
        let workspace_manifest = include_str!("../../../Cargo.toml");
        let layout_manifest = include_str!("../../rdocx-layout/Cargo.toml");
        let facade_manifest = include_str!("../../rdocx/Cargo.toml");
        let wasm_manifest = include_str!("../Cargo.toml");

        for dependency in [
            "oxml-layout = { path = \"crates/oxml-layout\", version = \"0.17.1\", default-features = false }",
            "rdocx = { path = \"crates/rdocx\", version = \"0.19.0\", default-features = false }",
            "rdocx-layout = { path = \"crates/rdocx-layout\", version = \"0.19.0\", default-features = false }",
        ] {
            assert!(
                workspace_manifest.contains(dependency),
                "workspace dependency must stay defaults-off: {dependency}"
            );
        }
        assert!(layout_manifest.contains(
            "[features]\ndefault = [\"system-fonts\"]\nsystem-fonts = [\"oxml-layout/system-fonts\"]"
        ));
        assert!(
            layout_manifest
                .contains("oxml-layout = { workspace = true, default-features = false }")
        );
        assert!(facade_manifest.contains(
            "[features]\ndefault = [\"system-fonts\", \"render\", \"html-import\"]\nsystem-fonts = [\"oxml-layout/system-fonts\", \"rdocx-layout/system-fonts\"]"
        ));
        assert!(
            facade_manifest
                .contains("rdocx-layout = { workspace = true, default-features = false }")
        );
        assert!(wasm_manifest.contains("rdocx = { workspace = true, default-features = false }"));
        assert!(!wasm_manifest.contains("rdocx/system-fonts"));
    }

    #[cfg(feature = "render")]
    #[test]
    fn fx505_parse_render_options_and_tracked_word_pdf_with_caller_fonts() {
        std::thread::Builder::new()
            .stack_size(16 * 1024 * 1024)
            .spawn(|| {
                assert_eq!(
                    parse_wasm_render_options(None, None).unwrap(),
                    rdocx::RenderOptions {
                        revision_view: rdocx::RevisionView::Accepted,
                        revision_style: rdocx::RevisionStyle::Plain,
                        use_system_fonts: false,
                    }
                );
                assert_eq!(
                    parse_wasm_render_options(Some("tracked"), Some("word")).unwrap(),
                    rdocx::RenderOptions {
                        revision_view: rdocx::RevisionView::Tracked,
                        revision_style: rdocx::RevisionStyle::WordAuthors,
                        use_system_fonts: false,
                    }
                );
                assert!(parse_wasm_render_options(Some("accepted"), Some("word")).is_err());
                assert!(parse_wasm_render_options(Some("final"), None).is_err());
                assert!(parse_wasm_render_options(Some("tracked"), Some("color")).is_err());

                let mut base = rdocx::Document::new();
                base.add_paragraph("Keep OLDWORD here.");
                let mut edited = rdocx::Document::new();
                edited.add_paragraph("Keep NEWWORD here.");
                let redline_bytes = compare_to_docx_bytes_inner(
                    &base,
                    &edited,
                    "Reviewer",
                    "2026-09-30T12:00:00Z",
                    Some("word"),
                    false,
                )
                .unwrap();
                let redline = rdocx::Document::from_bytes(&redline_bytes).unwrap();

                let plain = render_pdf_with_options_and_fonts(
                    &redline,
                    parse_wasm_render_options(Some("tracked"), Some("plain")).unwrap(),
                    &[],
                )
                .unwrap();
                let legal = render_pdf_with_options_and_fonts(
                    &redline,
                    parse_wasm_render_options(Some("tracked"), Some("legal")).unwrap(),
                    &[],
                )
                .unwrap();
                let word = render_pdf_with_options_and_fonts(
                    &redline,
                    parse_wasm_render_options(Some("tracked"), Some("word")).unwrap(),
                    &[],
                )
                .unwrap();
                assert!(word.starts_with(b"%PDF-"));
                assert_ne!(plain, word);
                assert_ne!(legal, word);

                let caller_font =
                    include_bytes!("../../oxml-layout/fonts/LiberationSans-Regular.ttf");
                let with_font = render_pdf_with_options_and_fonts(
                    &redline,
                    parse_wasm_render_options(Some("tracked"), Some("word")).unwrap(),
                    &[("Carlito".to_owned(), caller_font.to_vec())],
                )
                .unwrap();
                assert!(with_font.starts_with(b"%PDF-"));
                assert_ne!(word, with_font);
            })
            .expect("spawn render test thread")
            .join()
            .expect("render test thread should succeed");
    }

    #[test]
    fn fx505_compare_accept_and_reject_cover_strict_and_best_effort() {
        std::thread::Builder::new()
            .stack_size(16 * 1024 * 1024)
            .spawn(|| {
                assert_eq!(
                    parse_wasm_granularity(None).unwrap(),
                    rdocx::ComparisonGranularity::Run
                );
                assert_eq!(
                    parse_wasm_granularity(Some("word")).unwrap(),
                    rdocx::ComparisonGranularity::Word
                );
                assert_eq!(
                    parse_wasm_granularity(Some("character")).unwrap(),
                    rdocx::ComparisonGranularity::Character
                );
                assert!(parse_wasm_granularity(Some("sentence")).is_err());

                let mut base = rdocx::Document::new();
                base.add_paragraph("Clause one original.");
                let mut edited = rdocx::Document::new();
                edited.set_footer("Edited Footer");
                edited.add_paragraph("Clause one revised.");

                assert!(
                    compare_to_docx_bytes_inner(
                        &base,
                        &edited,
                        "Reviewer",
                        "2026-09-30T12:00:00Z",
                        Some("word"),
                        false,
                    )
                    .is_err(),
                    "strict compare must refuse structurally divergent footer shells"
                );

                let redline_bytes = compare_to_docx_bytes_inner(
                    &base,
                    &edited,
                    "Reviewer",
                    "2026-09-30T12:00:00Z",
                    Some("word"),
                    true,
                )
                .expect("best_effort compare must succeed on edited shell");
                // Verify base was not mutated.
                assert_eq!(base.footer_text(), None);
                assert_eq!(base.paragraphs()[0].text(), "Clause one original.");

                let mut accepted = rdocx::Document::from_bytes(&redline_bytes).unwrap();
                assert_eq!(accepted.footer_text().as_deref(), Some("Edited Footer"));
                assert!(accepted.accept_all().unwrap() >= 2);
                assert_eq!(accepted.paragraphs()[0].text(), "Clause one revised.");

                let mut rejected = rdocx::Document::from_bytes(&redline_bytes).unwrap();
                assert!(rejected.reject_all().unwrap() >= 2);
                assert_eq!(rejected.paragraphs()[0].text(), "Clause one original.");
            })
            .expect("spawn compare test thread")
            .join()
            .expect("compare test thread should succeed");
    }

    #[cfg(target_arch = "wasm32")]
    fn tracked_revision_fixture() -> Vec<u8> {
        let mut template = rdocx::Document::new();
        template.add_paragraph("placeholder");
        let base_bytes = template.to_bytes().unwrap();
        let mut pkg = OpcPackage::from_reader(std::io::Cursor::new(&base_bytes)).unwrap();
        let tracked_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t xml:space="preserve">Clause one </w:t></w:r>
      <w:del w:id="1" w:author="Reviewer" w:date="2026-09-30T12:00:00Z"><w:r><w:delText>original</w:delText></w:r></w:del>
      <w:ins w:id="2" w:author="Reviewer" w:date="2026-09-30T12:00:00Z"><w:r><w:t>revised</w:t></w:r></w:ins>
      <w:r><w:t>.</w:t></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
  </w:body>
</w:document>"#;
        pkg.set_part("/word/document.xml", tracked_xml.to_vec());
        let mut redline_bytes = Vec::new();
        pkg.write_to(std::io::Cursor::new(&mut redline_bytes))
            .unwrap();
        redline_bytes
    }

    #[cfg(all(target_arch = "wasm32", feature = "render"))]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn fx505_node_to_pdf_with_options_caller_fonts_and_validation() {
        use js_sys::{Array, Function, Object, Reflect, Uint8Array};
        use wasm_bindgen::JsCast;

        let redline_bytes = tracked_revision_fixture();
        let redline_js = JsValue::from(WasmDocument::from_bytes(&redline_bytes).unwrap());
        let to_pdf_opts: Function =
            Reflect::get(&redline_js, &JsValue::from_str("toPdfWithOptions"))
                .expect("toPdfWithOptions should be visible")
                .dyn_into()
                .expect("toPdfWithOptions should be callable");

        // Omitted options default to accepted/plain without error.
        let default_pdf = to_pdf_opts
            .call0(&redline_js)
            .expect("omitted options should render accepted PDF");
        assert!(default_pdf.is_instance_of::<Uint8Array>());
        assert!(Uint8Array::new(&default_pdf).to_vec().starts_with(b"%PDF-"));

        // Tracked Word-author PDF without caller fonts vs with caller font bytes must differ.
        let bundled_val = to_pdf_opts
            .call3(
                &redline_js,
                &JsValue::from_str("tracked"),
                &JsValue::from_str("word"),
                &JsValue::UNDEFINED,
            )
            .expect("bundled tracked word PDF should succeed");
        let bundled_pdf = Uint8Array::new(&bundled_val).to_vec();
        assert!(bundled_pdf.starts_with(b"%PDF-"));
        assert!(bundled_pdf.ends_with(b"%%EOF"));

        let caller_font = include_bytes!("../../oxml-layout/fonts/LiberationSans-Regular.ttf");
        let font_pair = Array::new();
        font_pair.push(&JsValue::from_str("Carlito"));
        font_pair.push(&Uint8Array::from(caller_font.as_slice()));
        let fonts = Array::new();
        fonts.push(&font_pair);
        let with_font_val = to_pdf_opts
            .call3(
                &redline_js,
                &JsValue::from_str("tracked"),
                &JsValue::from_str("word"),
                &fonts,
            )
            .expect("toPdfWithOptions should succeed with caller fonts");
        assert!(with_font_val.is_instance_of::<Uint8Array>());
        let with_font_pdf = Uint8Array::new(&with_font_val).to_vec();
        assert!(with_font_pdf.starts_with(b"%PDF-"));
        assert!(with_font_pdf.ends_with(b"%%EOF"));
        assert_ne!(
            bundled_pdf, with_font_pdf,
            "caller-supplied font bytes must change rendered PDF bytes"
        );

        // Invalid revision view/style combinations fail cleanly across JS boundary.
        assert!(
            to_pdf_opts
                .call3(
                    &redline_js,
                    &JsValue::from_str("accepted"),
                    &JsValue::from_str("word"),
                    &JsValue::UNDEFINED,
                )
                .is_err()
        );
        assert!(
            to_pdf_opts
                .call3(
                    &redline_js,
                    &JsValue::from_str("final"),
                    &JsValue::UNDEFINED,
                    &JsValue::UNDEFINED,
                )
                .is_err()
        );
        assert!(
            to_pdf_opts
                .call3(
                    &redline_js,
                    &JsValue::from_str("tracked"),
                    &JsValue::from_str("color"),
                    &JsValue::UNDEFINED,
                )
                .is_err()
        );

        // Non-array, sparse/oversized, and malformed fonts entries reject cleanly without panic.
        let non_array_inputs = [
            JsValue::from(Object::new()),
            JsValue::from_f64(42.0),
            JsValue::from_bool(true),
            JsValue::from(Uint8Array::new_with_length(0)),
            JsValue::from(Array::new_with_length(0x1000_0000)),
        ];
        for bad_fonts in non_array_inputs {
            assert!(
                to_pdf_opts
                    .call3(
                        &redline_js,
                        &JsValue::from_str("tracked"),
                        &JsValue::from_str("word"),
                        &bad_fonts,
                    )
                    .is_err()
            );
        }

        let non_array_pair = Array::new();
        non_array_pair.push(&JsValue::from_f64(123.0));
        let wrong_len_pair = Array::new();
        let short_pair = Array::new();
        short_pair.push(&JsValue::from_str("Carlito"));
        wrong_len_pair.push(&short_pair);
        let non_string_family = Array::new();
        let bad_fam_pair = Array::new();
        bad_fam_pair.push(&JsValue::from_f64(7.0));
        bad_fam_pair.push(&Uint8Array::from(caller_font.as_slice()));
        non_string_family.push(&bad_fam_pair);
        let blank_family = Array::new();
        let blank_pair = Array::new();
        blank_pair.push(&JsValue::from_str("   "));
        blank_pair.push(&Uint8Array::from(caller_font.as_slice()));
        blank_family.push(&blank_pair);
        let non_uint8_bytes = Array::new();
        let bad_bytes_pair = Array::new();
        bad_bytes_pair.push(&JsValue::from_str("Carlito"));
        bad_bytes_pair.push(&JsValue::from_str("not-bytes"));
        non_uint8_bytes.push(&bad_bytes_pair);

        for malformed in [
            non_array_pair,
            wrong_len_pair,
            non_string_family,
            blank_family,
            non_uint8_bytes,
        ] {
            assert!(
                to_pdf_opts
                    .call3(
                        &redline_js,
                        &JsValue::from_str("tracked"),
                        &JsValue::from_str("word"),
                        &malformed,
                    )
                    .is_err()
            );
        }
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn fx505_node_accept_reject_and_compare_boundary() {
        use js_sys::{Array, Function, Reflect};
        use wasm_bindgen::JsCast;

        let redline_bytes = tracked_revision_fixture();
        let redline_js = JsValue::from(WasmDocument::from_bytes(&redline_bytes).unwrap());
        let accept_fn: Function =
            Reflect::get(&redline_js, &JsValue::from_str("acceptAllRevisions"))
                .expect("acceptAllRevisions should be visible")
                .dyn_into()
                .expect("acceptAllRevisions should be callable");
        let accepted_count = accept_fn
            .call0(&redline_js)
            .expect("acceptAllRevisions should succeed");
        assert!(accepted_count.as_f64().unwrap_or(0.0) >= 2.0);
        let get_text: Function = Reflect::get(&redline_js, &JsValue::from_str("getText"))
            .unwrap()
            .dyn_into()
            .unwrap();
        let accepted_text = get_text.call0(&redline_js).unwrap().as_string().unwrap();
        assert!(accepted_text.contains("Clause one revised."));

        let reject_js = JsValue::from(WasmDocument::from_bytes(&redline_bytes).unwrap());
        let reject_fn: Function =
            Reflect::get(&reject_js, &JsValue::from_str("rejectAllRevisions"))
                .expect("rejectAllRevisions should be visible")
                .dyn_into()
                .expect("rejectAllRevisions should be callable");
        let rejected_count = reject_fn
            .call0(&reject_js)
            .expect("rejectAllRevisions should succeed");
        assert!(rejected_count.as_f64().unwrap_or(0.0) >= 2.0);
        let rejected_text = get_text.call0(&reject_js).unwrap().as_string().unwrap();
        assert!(rejected_text.contains("Clause one original."));

        // Validate compareToDocxBytes JS export and error path (positive end-to-end
        // compareToDocxBytes runs in fx505_node_release_compare_to_docx_bytes_end_to_end
        // under wasm-pack test --node --release and in native tests).
        let compare_fn: Function =
            Reflect::get(&reject_js, &JsValue::from_str("compareToDocxBytes"))
                .expect("compareToDocxBytes should be visible")
                .dyn_into()
                .expect("compareToDocxBytes should be callable");
        let bad_args = Array::new();
        bad_args.push(&redline_js);
        bad_args.push(&JsValue::from_str("Reviewer"));
        bad_args.push(&JsValue::from_str("2026-09-30T12:00:00Z"));
        bad_args.push(&JsValue::from_str("invalid"));
        bad_args.push(&JsValue::from_bool(true));
        assert!(compare_fn.apply(&reject_js, &bad_args).is_err());
    }

    #[cfg(all(target_arch = "wasm32", not(debug_assertions)))]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn fx505_node_release_compare_to_docx_bytes_end_to_end() {
        use js_sys::{Array, Function, Reflect, Uint8Array};
        use wasm_bindgen::JsCast;

        let mut base = WasmDocument::new();
        base.add_paragraph("Clause one original.");
        let mut edited = WasmDocument::new();
        edited.inner.set_footer("Edited Footer");
        edited.add_paragraph("Clause one revised.");

        let base_js = JsValue::from(base);
        let edited_js = JsValue::from(edited);
        let compare_fn: Function = Reflect::get(&base_js, &JsValue::from_str("compareToDocxBytes"))
            .expect("compareToDocxBytes should be visible")
            .dyn_into()
            .expect("compareToDocxBytes should be callable");
        let args = Array::new();
        args.push(&edited_js);
        args.push(&JsValue::from_str("Reviewer"));
        args.push(&JsValue::from_str("2026-09-30T12:00:00Z"));
        args.push(&JsValue::from_str("word"));
        args.push(&JsValue::from_bool(true));
        let redline_val = compare_fn
            .apply(&base_js, &args)
            .expect("best-effort compareToDocxBytes should succeed in release wasm");
        assert!(redline_val.is_instance_of::<Uint8Array>());
        let redline_bytes = Uint8Array::new(&redline_val).to_vec();

        let mut acc = WasmDocument::from_bytes(&redline_bytes).unwrap();
        assert!(acc.accept_all_revisions().unwrap() >= 2);
        assert!(acc.get_text().contains("Clause one revised."));

        let mut rej = WasmDocument::from_bytes(&redline_bytes).unwrap();
        assert!(rej.reject_all_revisions().unwrap() >= 2);
        assert!(rej.get_text().contains("Clause one original."));
    }
}
