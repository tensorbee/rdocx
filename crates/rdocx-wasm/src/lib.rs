//! WebAssembly bindings for rdocx.
//!
//! Provides JavaScript-friendly API for creating, opening, and converting
//! DOCX documents entirely in the browser or Node.js — no server needed.

use std::rc::Rc;
use wasm_bindgen::prelude::*;

/// A Word document (.docx) that can be created, modified, and exported.
#[wasm_bindgen]
pub struct WasmDocument {
    inner: rdocx::Document,
    story_generation: Rc<()>,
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
            story_generation: Rc::new(()),
        }
    }

    /// Open a document from DOCX bytes.
    #[wasm_bindgen(js_name = "fromBytes")]
    pub fn from_bytes(data: &[u8]) -> Result<WasmDocument, JsValue> {
        let inner = rdocx::Document::from_bytes(data).map_err(to_js_error)?;
        Ok(Self {
            inner,
            story_generation: Rc::new(()),
        })
    }

    /// Add a paragraph with the given text.
    #[wasm_bindgen(js_name = "addParagraph")]
    pub fn add_paragraph(&mut self, text: &str) {
        self.inner.add_paragraph(text);
        self.story_generation = Rc::new(());
    }

    /// Add a heading paragraph (level 1-6).
    #[wasm_bindgen(js_name = "addHeading")]
    pub fn add_heading(&mut self, text: &str, level: u32) {
        let level = level.clamp(1, 6);
        self.inner
            .add_paragraph(text)
            .set_style(&format!("Heading{level}"));
        self.story_generation = Rc::new(());
    }

    /// Add a paragraph with bold text.
    #[wasm_bindgen(js_name = "addBoldParagraph")]
    pub fn add_bold_paragraph(&mut self, text: &str) {
        self.inner.add_paragraph("").add_run(text).set_bold(true);
        self.story_generation = Rc::new(());
    }

    /// Add a simple table with the given number of rows and columns.
    #[wasm_bindgen(js_name = "addTable")]
    pub fn add_table(&mut self, rows: u32, cols: u32) {
        self.inner.add_table(rows as usize, cols as usize);
        self.story_generation = Rc::new(());
    }

    /// Enumerate checked paragraph handles in native story order.
    #[wasm_bindgen(js_name = storyParagraphs)]
    pub fn story_paragraphs(&self) -> Result<Vec<WasmStoryParagraph>, JsValue> {
        self.inner
            .story_range_paragraphs()
            .map_err(to_js_error)?
            .into_iter()
            .map(|(location, xml)| {
                Ok(WasmStoryParagraph {
                    location,
                    generation: Rc::clone(&self.story_generation),
                    run_count: rdocx::Document::story_paragraph_run_boundary_count(&xml)
                        .map_err(to_js_error)?,
                })
            })
            .collect()
    }

    /// Insert a picture at an accepted-run boundary in this document.
    #[wasm_bindgen(js_name = insertPictureAt)]
    pub fn insert_picture_at(
        &mut self,
        position: &WasmStoryRunPosition,
        data: &[u8],
        filename: &str,
        options: &WasmPictureOptions,
        appearance: Option<WasmPictureAppearance>,
    ) -> Result<(), JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &position.generation) {
            return Err(JsValue::from_str(
                "picture position is stale or belongs to another document",
            ));
        }
        self.inner
            .insert_styled_picture_at(
                &position.position,
                data,
                filename,
                options.0.clone(),
                appearance.map_or_else(rdocx::PictureAppearance::default, |value| value.0),
            )
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    /// Insert SVG and its PNG preview into the checked story.
    #[wasm_bindgen(js_name = insertSvgPictureAt)]
    pub fn insert_svg_picture_at(
        &mut self,
        position: &WasmStoryRunPosition,
        svg: &[u8],
        preview_png: &[u8],
        options: &WasmPictureOptions,
        appearance: Option<WasmPictureAppearance>,
    ) -> Result<(), JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &position.generation) {
            return Err(JsValue::from_str(
                "picture position is stale or belongs to another document",
            ));
        }
        self.inner
            .insert_svg_picture_at(
                &position.position,
                svg,
                preview_png,
                options.0.clone(),
                appearance.map_or_else(rdocx::PictureAppearance::default, |value| value.0),
            )
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    #[wasm_bindgen(js_name = setDrawingFallbackAt)]
    pub fn set_drawing_fallback_at(
        &mut self,
        paragraph: &WasmStoryParagraph,
        #[wasm_bindgen(unchecked_param_type = "number")] ordinal: JsValue,
        payload: &WasmDrawingPayload,
    ) -> Result<(), JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &paragraph.generation) {
            return Err(JsValue::from_str(
                "drawing paragraph is stale or belongs to another document",
            ));
        }
        let ordinal =
            checked_picture_integer(&ordinal, 0, i64::from(u32::MAX), "drawing ordinal")? as usize;
        let fallback = match &payload.0 {
            rdocx::DrawingPayload::Shape(shape) => rdocx::DrawingFallback::Shape(shape.clone()),
            rdocx::DrawingPayload::TextBox(text_box) => {
                rdocx::DrawingFallback::TextBox(text_box.clone())
            }
            _ => {
                return Err(JsValue::from_str(
                    "fallback requires a typed shape or text box",
                ));
            }
        };
        self.inner
            .set_drawing_fallback_at(&paragraph.location, ordinal, fallback)
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    #[wasm_bindgen(js_name = setCompatibleTextWatermarkFor)]
    pub fn set_compatible_text_watermark_for(
        &mut self,
        #[wasm_bindgen(unchecked_param_type = "number")] section: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmHeaderVariant")] variant: &str,
        text: &str,
        #[wasm_bindgen(unchecked_param_type = "WasmTextWatermarkOptions")] options: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingCompatibility")] compatibility: &str,
    ) -> Result<(), JsValue> {
        let width = drawing_emu(&js_member(&options, "width")?, 1, "watermark width")?;
        let height = drawing_emu(&js_member(&options, "height")?, 1, "watermark height")?;
        let font_size = drawing_emu(&js_member(&options, "fontSize")?, 1, "watermark font size")?;
        let options = rdocx::TextWatermarkOptions {
            width,
            height,
            color: js_string_member(&options, "color")?.unwrap_or_else(|| "D9D9D9".into()),
            font_family: js_string_member(&options, "fontFamily")?,
            rotation_degrees: watermark_number(&options, "rotation", 315.0)?,
            opacity: watermark_number(&options, "opacity", 0.5)?,
        };
        let section =
            checked_picture_integer(&section, 0, i64::from(u32::MAX), "section index")? as usize;
        self.inner
            .set_compatible_text_watermark_for(
                section,
                watermark_variant(variant)?,
                text,
                options,
                font_size,
                drawing_compatibility(compatibility)?,
            )
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    #[wasm_bindgen(js_name = setCompatibleImageWatermarkFor)]
    pub fn set_compatible_image_watermark_for(
        &mut self,
        #[wasm_bindgen(unchecked_param_type = "number")] section: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmHeaderVariant")] variant: &str,
        data: &[u8],
        filename: &str,
        #[wasm_bindgen(unchecked_param_type = "WasmImageWatermarkOptions")] options: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingCompatibility")] compatibility: &str,
    ) -> Result<(), JsValue> {
        let options = rdocx::ImageWatermarkOptions {
            width: drawing_emu(&js_member(&options, "width")?, 1, "watermark width")?,
            height: drawing_emu(&js_member(&options, "height")?, 1, "watermark height")?,
            rotation_degrees: watermark_number(&options, "rotation", 0.0)?,
            opacity: watermark_number(&options, "opacity", 0.5)?,
        };
        let section =
            checked_picture_integer(&section, 0, i64::from(u32::MAX), "section index")? as usize;
        self.inner
            .set_compatible_image_watermark_for(
                section,
                watermark_variant(variant)?,
                data,
                filename,
                options,
                drawing_compatibility(compatibility)?,
            )
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    /// Insert a typed Word drawing at an accepted-run boundary in this document.
    #[wasm_bindgen(js_name = insertDrawingAt)]
    pub fn insert_drawing_at(
        &mut self,
        position: &WasmStoryRunPosition,
        drawing: &WasmDrawingOptions,
    ) -> Result<(), JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &position.generation) {
            return Err(JsValue::from_str(
                "drawing position is stale or belongs to another document",
            ));
        }
        self.inner
            .insert_drawing_at(&position.position, drawing.0.clone())
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    #[wasm_bindgen(js_name = insertChartAt)]
    pub fn insert_chart_at(
        &mut self,
        position: &WasmStoryRunPosition,
        chart: &WasmChartOptions,
    ) -> Result<WasmChartOccurrence, JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &position.generation) {
            return Err(JsValue::from_str(
                "chart position is stale or belongs to another document",
            ));
        }
        let inner = self
            .inner
            .insert_chart_at(
                &position.position,
                chart.kind,
                chart.width,
                chart.height,
                &chart.data,
            )
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(WasmChartOccurrence {
            inner,
            generation: Rc::clone(&self.story_generation),
        })
    }

    #[wasm_bindgen(js_name = storyCharts)]
    pub fn story_charts(&self) -> Result<Vec<WasmChartOccurrence>, JsValue> {
        Ok(self
            .inner
            .story_charts()
            .map_err(to_js_error)?
            .into_iter()
            .map(|inner| WasmChartOccurrence {
                inner,
                generation: Rc::clone(&self.story_generation),
            })
            .collect())
    }

    #[wasm_bindgen(js_name = setStoryChartData)]
    pub fn set_story_chart_data(
        &mut self,
        occurrence: &WasmChartOccurrence,
        data: &WasmChartData,
    ) -> Result<WasmChartOccurrence, JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &occurrence.generation) {
            return Err(JsValue::from_str(
                "chart occurrence is stale or belongs to another document",
            ));
        }
        let inner = self
            .inner
            .set_chart_data(&occurrence.inner, &data.0)
            .map_err(to_js_error)?;
        if inner != occurrence.inner {
            self.story_generation = Rc::new(());
        }
        Ok(WasmChartOccurrence {
            inner,
            generation: Rc::clone(&self.story_generation),
        })
    }

    #[wasm_bindgen(js_name = insertAttachmentAt)]
    pub fn insert_attachment_at(
        &mut self,
        position: &WasmStoryRunPosition,
        attachment: &WasmAttachmentOptions,
    ) -> Result<WasmAttachmentRef, JsValue> {
        self.validate_attachment_generation(&position.generation)?;
        let inner = self
            .inner
            .insert_attachment_at(&position.position, attachment.0.clone())
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(self.attachment_ref(inner))
    }

    #[wasm_bindgen(js_name = insertAlternativeFormatAfter)]
    pub fn insert_alternative_format_after(
        &mut self,
        paragraph: &WasmStoryParagraph,
        options: &WasmAlternativeFormatOptions,
    ) -> Result<WasmAttachmentRef, JsValue> {
        self.validate_attachment_generation(&paragraph.generation)?;
        let inner = self
            .inner
            .insert_alternative_format_after(&paragraph.location, options.0.clone())
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(self.attachment_ref(inner))
    }

    pub fn attachments(&self) -> Result<Vec<WasmAttachmentRef>, JsValue> {
        Ok(self
            .inner
            .attachments()
            .map_err(to_js_error)?
            .into_iter()
            .map(|inner| self.attachment_ref(inner))
            .collect())
    }

    #[wasm_bindgen(js_name = extractAttachment)]
    pub fn extract_attachment(&self, attachment: &WasmAttachmentRef) -> Result<Vec<u8>, JsValue> {
        self.validate_attachment_generation(&attachment.generation)?;
        self.inner
            .extract_attachment(&attachment.inner)
            .map_err(to_js_error)
    }

    #[wasm_bindgen(js_name = replaceAttachment)]
    pub fn replace_attachment(
        &mut self,
        attachment: &WasmAttachmentRef,
        data: &[u8],
    ) -> Result<WasmAttachmentRef, JsValue> {
        self.validate_attachment_generation(&attachment.generation)?;
        let inner = self
            .inner
            .replace_attachment(&attachment.inner, data)
            .map_err(to_js_error)?;
        if inner != attachment.inner {
            self.story_generation = Rc::new(());
        }
        Ok(self.attachment_ref(inner))
    }

    #[wasm_bindgen(js_name = removeAttachment)]
    pub fn remove_attachment(&mut self, attachment: &WasmAttachmentRef) -> Result<(), JsValue> {
        self.validate_attachment_generation(&attachment.generation)?;
        self.inner
            .remove_attachment(&attachment.inner)
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(())
    }

    #[wasm_bindgen(js_name = insertDiagramAt)]
    pub fn insert_diagram_at(
        &mut self,
        position: &WasmStoryRunPosition,
        diagram: &WasmDiagramOptions,
    ) -> Result<WasmDiagramOccurrence, JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &position.generation) {
            return Err(JsValue::from_str(
                "diagram position is stale or belongs to another document",
            ));
        }
        let inner = self
            .inner
            .insert_diagram_at(&position.position, &diagram.0)
            .map_err(to_js_error)?;
        self.story_generation = Rc::new(());
        Ok(WasmDiagramOccurrence {
            inner,
            generation: Rc::clone(&self.story_generation),
        })
    }

    pub fn diagrams(&self) -> Result<Vec<WasmDiagramOccurrence>, JsValue> {
        Ok(self
            .inner
            .diagrams()
            .map_err(to_js_error)?
            .into_iter()
            .map(|inner| WasmDiagramOccurrence {
                inner,
                generation: Rc::clone(&self.story_generation),
            })
            .collect())
    }

    #[wasm_bindgen(js_name = diagramTemplate)]
    pub fn diagram_template(
        &self,
        occurrence: &WasmDiagramOccurrence,
    ) -> Result<WasmDiagramTemplate, JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &occurrence.generation) {
            return Err(JsValue::from_str(
                "diagram occurrence is stale or belongs to another document",
            ));
        }
        self.inner
            .diagram_template(&occurrence.inner)
            .map(WasmDiagramTemplate)
            .map_err(to_js_error)
    }

    #[wasm_bindgen(js_name = setDiagramNodeText)]
    pub fn set_diagram_node_text(
        &mut self,
        occurrence: &WasmDiagramOccurrence,
        node_id: &str,
        text: &str,
    ) -> Result<WasmDiagramOccurrence, JsValue> {
        if !Rc::ptr_eq(&self.story_generation, &occurrence.generation) {
            return Err(JsValue::from_str(
                "diagram occurrence is stale or belongs to another document",
            ));
        }
        let inner = self
            .inner
            .set_diagram_node_text(&occurrence.inner, node_id, text)
            .map_err(to_js_error)?;
        if inner != occurrence.inner {
            self.story_generation = Rc::new(());
        }
        Ok(WasmDiagramOccurrence {
            inner,
            generation: Rc::clone(&self.story_generation),
        })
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
        if count != 0 {
            self.story_generation = Rc::new(());
        }
        u32::try_from(count).map_err(|_| JsValue::from_str("revision count exceeds u32::MAX"))
    }

    /// Reject all tracked revisions in this document and return the count rejected.
    #[wasm_bindgen(js_name = "rejectAllRevisions")]
    pub fn reject_all_revisions(&mut self) -> Result<u32, JsValue> {
        let count = self.inner.reject_all().map_err(to_js_error)?;
        if count != 0 {
            self.story_generation = Rc::new(());
        }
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
        let count = self.inner.replace_text(placeholder, value);
        if count != 0 {
            self.story_generation = Rc::new(());
        }
        count as u32
    }
}

fn wasm_story_kind(kind: rdocx::StoryKind) -> String {
    match kind {
        rdocx::StoryKind::Body => "body",
        rdocx::StoryKind::TableCell => "table_cell",
        rdocx::StoryKind::Header => "header",
        rdocx::StoryKind::Footer => "footer",
        rdocx::StoryKind::Footnote => "footnote",
        rdocx::StoryKind::Endnote => "endnote",
        rdocx::StoryKind::TextBox => "text_box",
        rdocx::StoryKind::Comment => "comment",
        _ => "unknown",
    }
    .to_owned()
}

/// One document-scoped paragraph from the accepted story inventory.
#[wasm_bindgen]
pub struct WasmStoryParagraph {
    location: rdocx::ContentLocation,
    generation: Rc<()>,
    run_count: usize,
}

#[wasm_bindgen]
impl WasmStoryParagraph {
    #[wasm_bindgen(getter, js_name = storyKind)]
    pub fn story_kind(&self) -> String {
        wasm_story_kind(self.location.story().kind())
    }

    #[wasm_bindgen(getter, js_name = partName)]
    pub fn part_name(&self) -> String {
        self.location.story().part_name().to_owned()
    }

    #[wasm_bindgen(getter, js_name = ownerIndex)]
    pub fn owner_index(&self) -> Result<u32, JsValue> {
        u32::try_from(self.location.story().owner_index())
            .map_err(|_| JsValue::from_str("story owner index exceeds u32::MAX"))
    }

    #[wasm_bindgen(getter, js_name = indexPath)]
    pub fn index_path(&self) -> Result<Vec<u32>, JsValue> {
        self.location
            .index_path()
            .iter()
            .map(|&index| {
                u32::try_from(index)
                    .map_err(|_| JsValue::from_str("story index path exceeds u32::MAX"))
            })
            .collect()
    }

    #[wasm_bindgen(js_name = atRun)]
    pub fn at_run(
        &self,
        #[wasm_bindgen(unchecked_param_type = "number")] index: JsValue,
    ) -> Result<WasmStoryRunPosition, JsValue> {
        let index = checked_picture_integer(&index, 0, i64::from(u32::MAX), "run index")? as usize;
        if index > self.run_count {
            return Err(JsValue::from_str("run index is outside this paragraph"));
        }
        Ok(WasmStoryRunPosition {
            position: rdocx::StoryRunPosition {
                location: self.location.clone(),
                run_index: index,
            },
            generation: Rc::clone(&self.generation),
        })
    }
}

/// An opaque run boundary in the document that issued it.
#[wasm_bindgen]
pub struct WasmStoryRunPosition {
    position: rdocx::StoryRunPosition,
    generation: Rc<()>,
}

fn checked_picture_integer(
    value: &JsValue,
    minimum: i64,
    maximum: i64,
    name: &str,
) -> Result<i64, JsValue> {
    value
        .as_f64()
        .filter(|value| {
            value.is_finite()
                && value.fract() == 0.0
                && *value >= minimum as f64
                && *value <= maximum as f64
        })
        .map(|value| value as i64)
        .ok_or_else(|| {
            JsValue::from_str(&format!(
                "{name} must be an integer in {minimum}..={maximum}"
            ))
        })
}

#[wasm_bindgen(typescript_custom_section)]
const PICTURE_OPTIONS_TYPES: &str = r#"
export interface WasmPictureAnchor {
  horizontalFrame: "page" | "margin" | "column" | "character" | "left_margin" | "right_margin" | "inside_margin" | "outside_margin";
  verticalFrame: "page" | "margin" | "paragraph" | "line" | "top_margin" | "bottom_margin" | "inside_margin" | "outside_margin";
  horizontalOffset?: number;
  verticalOffset?: number;
  horizontalAlignment?: "left" | "center" | "right" | "inside" | "outside";
  verticalAlignment?: "top" | "center" | "bottom" | "inside" | "outside";
  wrap: "none" | "square" | "top_and_bottom" | "tight" | "through";
  distanceTop?: number;
  distanceRight?: number;
  distanceBottom?: number;
  distanceLeft?: number;
  relativeHeight?: number;
  behindText?: boolean;
}
export type WasmDrawingCompatibility = "modern_only" | "modern_with_fallback";
export type WasmHeaderVariant = "default" | "first" | "even";
export interface WasmImageWatermarkOptions {
  width: number;
  height: number;
  rotation?: number;
  opacity?: number;
}
export interface WasmTextWatermarkOptions extends WasmImageWatermarkOptions {
  fontSize: number;
  color?: string;
  fontFamily?: string;
}
export interface WasmPictureAppearanceOptions {
  rotation?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
  allowOverlap?: boolean;
  layoutInCell?: boolean;
  compatibility?: WasmDrawingCompatibility;
}
export interface WasmPictureShadowOptions {
  blurRadius?: number;
  distance?: number;
  direction?: number;
  scaleX?: number;
  scaleY?: number;
  skewX?: number;
  skewY?: number;
  alignment?: "tl" | "t" | "tr" | "l" | "ctr" | "r" | "bl" | "b" | "br";
  rotateWithShape?: boolean;
}
"#;

fn drawing_compatibility(mode: &str) -> Result<rdocx::DrawingCompatibility, JsValue> {
    match mode {
        "modern_only" => Ok(rdocx::DrawingCompatibility::ModernOnly),
        "modern_with_fallback" => Ok(rdocx::DrawingCompatibility::ModernWithFallback),
        _ => Err(JsValue::from_str("unknown drawing compatibility mode")),
    }
}

fn watermark_variant(value: &str) -> Result<rdocx::HdrFtrType, JsValue> {
    match value {
        "default" => Ok(rdocx::HdrFtrType::Default),
        "first" => Ok(rdocx::HdrFtrType::First),
        "even" => Ok(rdocx::HdrFtrType::Even),
        _ => Err(JsValue::from_str(
            "watermark variant must be default, first or even",
        )),
    }
}

fn watermark_number(options: &JsValue, name: &str, default: f64) -> Result<f64, JsValue> {
    let value = js_member(options, name)?;
    if value.is_undefined() {
        return Ok(default);
    }
    value
        .as_f64()
        .filter(|value| value.is_finite())
        .ok_or_else(|| invalid_picture_option(name))
}

fn js_member(value: &JsValue, name: &str) -> Result<JsValue, JsValue> {
    js_sys::Reflect::get(value, &JsValue::from_str(name))
}

fn picture_integer_member(
    value: &JsValue,
    name: &str,
    min: i64,
    max: i64,
) -> Result<Option<i64>, JsValue> {
    let value = js_member(value, name)?;
    if value.is_undefined() {
        return Ok(None);
    }
    checked_picture_integer(&value, min, max, name).map(Some)
}

fn js_bool_member(value: &JsValue, name: &str) -> Result<Option<bool>, JsValue> {
    let value = js_member(value, name)?;
    if value.is_undefined() {
        return Ok(None);
    }
    value
        .as_bool()
        .map(Some)
        .ok_or_else(|| JsValue::from_str(&format!("{name} must be boolean")))
}

fn js_string_member(value: &JsValue, name: &str) -> Result<Option<String>, JsValue> {
    let value = js_member(value, name)?;
    if value.is_undefined() {
        return Ok(None);
    }
    value
        .as_string()
        .map(Some)
        .ok_or_else(|| JsValue::from_str(&format!("{name} must be a string")))
}

fn invalid_picture_option(name: &str) -> JsValue {
    JsValue::from_str(&format!("invalid picture {name}"))
}

#[wasm_bindgen(typescript_custom_section)]
const CHART_TYPES: &str = r#"
export type WasmChartKind = "bar" | "line" | "pie" | "doughnut" | "area" | "scatter" | "radar";
export type WasmChartRgb = [number, number, number];
export interface WasmChartFont {
    name?: string;
    sizePt?: number;
    color?: WasmChartRgb;
}
export interface WasmChartSeries {
    name: string;
    values: number[];
    color?: WasmChartRgb;
    lineWidthPt?: number;
    dash?: "solid" | "dash" | "dot" | "dashDot" | "lgDash" | "sysDash" | "sysDot";
    marker?: {
        symbol: "none" | "circle" | "square" | "diamond" | "triangle" | "plus" | "star" | "x" | "dash" | "dot" | "auto";
        sizePt?: number;
        color?: WasmChartRgb;
    };
    trendline?: "linear" | { order: number };
}
export interface WasmChartDataOptions {
    numberFormat?: string;
    categoryAxisTitle?: string;
    valueAxisTitle?: string;
    palette?: WasmChartRgb[];
    xLogBase?: number;
    yLogBase?: number;
    crossesXAxis?: "autoZero" | "min" | "max";
    roundedCorners?: boolean;
    axisTitleFont?: WasmChartFont;
    tickLabelFont?: WasmChartFont;
    legendFont?: WasmChartFont;
    legendPosition?: "r" | "l" | "t" | "b" | "tr";
}
"#;

/// Checked geometry and data for inserting one inline chart.
#[wasm_bindgen]
pub struct WasmChartOptions {
    kind: rdocx::ChartKind,
    width: rdocx::Length,
    height: rdocx::Length,
    data: rdocx::ChartData,
}

#[wasm_bindgen]
impl WasmChartOptions {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "WasmChartKind")] kind: &str,
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] height: JsValue,
        data: &WasmChartData,
    ) -> Result<Self, JsValue> {
        use rdocx::ChartKind;
        let kind = match kind {
            "bar" => ChartKind::Bar,
            "line" => ChartKind::Line,
            "pie" => ChartKind::Pie,
            "doughnut" => ChartKind::Doughnut,
            "area" => ChartKind::Area,
            "scatter" => ChartKind::Scatter,
            "radar" => ChartKind::Radar,
            _ => return Err(JsValue::from_str("unknown chart kind")),
        };
        let dimension = |value: &JsValue| {
            let number = finite_chart_number(value)?;
            if number.fract() == 0.0 && (1.0..=9_007_199_254_740_991.0).contains(&number) {
                Ok(rdocx::Length::emu(number as i64))
            } else {
                Err(JsValue::from_str(
                    "chart dimension must be a positive EMU integer",
                ))
            }
        };
        Ok(Self {
            kind,
            width: dimension(&width)?,
            height: dimension(&height)?,
            data: data.0.clone(),
        })
    }
}

#[wasm_bindgen]
pub struct WasmChartData(rdocx::ChartData);

#[wasm_bindgen]
impl WasmChartData {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "string[]")] categories: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmChartSeries[]")] series: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmChartDataOptions")] options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        let categories = chart_array(&categories)?
            .iter()
            .map(|category| {
                category
                    .as_string()
                    .ok_or_else(|| JsValue::from_str("chart category must be a string"))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let series = chart_array(&series)?
            .iter()
            .map(read_wasm_chart_series)
            .collect::<Result<Vec<_>, _>>()?;
        let Some(options) = options else {
            return Ok(Self(rdocx::ChartData {
                categories,
                series,
                ..Default::default()
            }));
        };
        let palette = js_member(&options, "palette")?;
        let palette = if palette.is_undefined() {
            Vec::new()
        } else {
            chart_array(&palette)?
                .iter()
                .map(|color| read_wasm_chart_rgb(&color))
                .collect::<Result<Vec<_>, _>>()?
        };
        Ok(Self(rdocx::ChartData {
            categories,
            series,
            palette,
            number_format: js_string_member(&options, "numberFormat")?,
            category_axis_title: js_string_member(&options, "categoryAxisTitle")?,
            value_axis_title: js_string_member(&options, "valueAxisTitle")?,
            x_log_base: chart_number_member(&options, "xLogBase")?,
            y_log_base: chart_number_member(&options, "yLogBase")?,
            crosses_x_axis: js_string_member(&options, "crossesXAxis")?
                .map(|text| {
                    rdocx::Crosses::parse(&text)
                        .ok_or_else(|| JsValue::from_str("unknown chart crossing"))
                })
                .transpose()?,
            rounded_corners: js_bool_member(&options, "roundedCorners")?,
            axis_title_font: chart_font_member(&options, "axisTitleFont")?,
            tick_label_font: chart_font_member(&options, "tickLabelFont")?,
            legend_font: chart_font_member(&options, "legendFont")?,
            legend_position: js_string_member(&options, "legendPosition")?
                .map(|text| {
                    rdocx::LegendPosition::parse(&text)
                        .map_err(|error| JsValue::from_str(&error.to_string()))
                })
                .transpose()?,
        }))
    }
}

fn chart_array(value: &JsValue) -> Result<js_sys::Array, JsValue> {
    if js_sys::Array::is_array(value) {
        Ok(js_sys::Array::from(value))
    } else {
        Err(JsValue::from_str("chart data requires an array"))
    }
}

fn finite_chart_number(value: &JsValue) -> Result<f64, JsValue> {
    value
        .as_f64()
        .filter(|number| number.is_finite())
        .ok_or_else(|| JsValue::from_str("chart value must be a finite number"))
}

fn chart_byte(value: &JsValue) -> Result<u8, JsValue> {
    let number = finite_chart_number(value)?;
    if number.fract() == 0.0 && (0.0..=255.0).contains(&number) {
        Ok(number as u8)
    } else {
        Err(JsValue::from_str("chart component must be an integer byte"))
    }
}

fn read_wasm_chart_rgb(value: &JsValue) -> Result<rdocx::RgbColor, JsValue> {
    let components = chart_array(value)?;
    if components.length() != 3 {
        return Err(JsValue::from_str(
            "chart color requires exactly three bytes",
        ));
    }
    Ok(rdocx::RgbColor::new(
        chart_byte(&components.get(0))?,
        chart_byte(&components.get(1))?,
        chart_byte(&components.get(2))?,
    ))
}

fn chart_number_member(value: &JsValue, name: &str) -> Result<Option<f64>, JsValue> {
    let number = js_member(value, name)?;
    (!number.is_undefined())
        .then(|| finite_chart_number(&number))
        .transpose()
}

fn chart_color_member(value: &JsValue, name: &str) -> Result<Option<rdocx::RgbColor>, JsValue> {
    let color = js_member(value, name)?;
    (!color.is_undefined())
        .then(|| read_wasm_chart_rgb(&color))
        .transpose()
}

fn chart_font_member(value: &JsValue, name: &str) -> Result<Option<rdocx::ChartFont>, JsValue> {
    let font = js_member(value, name)?;
    if font.is_undefined() {
        return Ok(None);
    }
    Ok(Some(rdocx::ChartFont {
        name: js_string_member(&font, "name")?,
        size_pt: chart_number_member(&font, "sizePt")?,
        color: chart_color_member(&font, "color")?,
    }))
}

fn read_wasm_chart_series(item: JsValue) -> Result<rdocx::ChartSeries, JsValue> {
    let name = js_string_member(&item, "name")?
        .ok_or_else(|| JsValue::from_str("chart series requires a name"))?;
    let values = chart_array(&js_member(&item, "values")?)?
        .iter()
        .map(|value| finite_chart_number(&value))
        .collect::<Result<Vec<_>, _>>()?;
    let marker = js_member(&item, "marker")?;
    let marker = if marker.is_undefined() {
        None
    } else {
        let symbol = js_string_member(&marker, "symbol")?
            .and_then(|name| rdocx::MarkerSymbol::parse(&name))
            .ok_or_else(|| JsValue::from_str("unknown chart marker symbol"))?;
        let size = js_member(&marker, "sizePt")?;
        let size_pt = (!size.is_undefined())
            .then(|| chart_byte(&size))
            .transpose()?;
        Some(rdocx::MarkerStyle {
            symbol,
            size_pt,
            color: chart_color_member(&marker, "color")?,
        })
    };
    let style = rdocx::SeriesStyle {
        color: chart_color_member(&item, "color")?,
        line_width_pt: chart_number_member(&item, "lineWidthPt")?,
        line_dash: js_string_member(&item, "dash")?
            .map(|value| {
                rdocx::LineDash::parse(&value)
                    .ok_or_else(|| JsValue::from_str("unknown chart dash"))
            })
            .transpose()?,
        marker,
    };
    let trendline = js_member(&item, "trendline")?;
    let trendline = if trendline.is_undefined() {
        None
    } else if trendline.as_string().as_deref() == Some("linear") {
        Some(rdocx::Trendline::Linear)
    } else {
        Some(rdocx::Trendline::Polynomial(chart_byte(&js_member(
            &trendline, "order",
        )?)?))
    };
    Ok(rdocx::ChartSeries {
        name,
        values,
        style: (style != rdocx::SeriesStyle::default()).then_some(style),
        trendline,
    })
}

impl WasmDocument {
    fn validate_attachment_generation(&self, generation: &Rc<()>) -> Result<(), JsValue> {
        if !Rc::ptr_eq(&self.story_generation, generation) {
            return Err(JsValue::from_str(
                "attachment selector is stale or belongs to another document",
            ));
        }
        Ok(())
    }

    fn attachment_ref(&self, inner: rdocx::AttachmentRef) -> WasmAttachmentRef {
        WasmAttachmentRef {
            inner,
            generation: Rc::clone(&self.story_generation),
        }
    }
}

#[wasm_bindgen]
pub struct WasmAttachmentIcon(rdocx::AttachmentIcon);

#[wasm_bindgen]
impl WasmAttachmentIcon {
    #[wasm_bindgen(constructor)]
    pub fn new(data: &[u8], filename: String) -> Self {
        Self(rdocx::AttachmentIcon {
            data: data.to_vec(),
            filename,
        })
    }
}

#[wasm_bindgen]
pub struct WasmAttachmentOptions(rdocx::AttachmentOptions);

#[wasm_bindgen]
impl WasmAttachmentOptions {
    pub fn embedded(
        data: &[u8],
        filename: String,
        content_type: String,
        icon: Option<WasmAttachmentIcon>,
    ) -> Self {
        Self(rdocx::AttachmentOptions::Embedded {
            data: data.to_vec(),
            filename,
            content_type,
            icon: icon.map(|icon| icon.0),
        })
    }

    pub fn linked(target: String, display_name: String, icon: Option<WasmAttachmentIcon>) -> Self {
        Self(rdocx::AttachmentOptions::Linked {
            target,
            display_name,
            icon: icon.map(|icon| icon.0),
        })
    }
}

#[wasm_bindgen]
pub struct WasmAlternativeFormatOptions(rdocx::AlternativeFormatOptions);

#[wasm_bindgen]
impl WasmAlternativeFormatOptions {
    #[wasm_bindgen(constructor)]
    pub fn new(format: &str, data: &[u8]) -> Result<WasmAlternativeFormatOptions, JsValue> {
        let format = match format {
            "text" => rdocx::AlternativeFormat::Text,
            "html" => rdocx::AlternativeFormat::Html,
            _ => {
                return Err(JsValue::from_str(
                    "alternative format must be 'text' or 'html'",
                ));
            }
        };
        Ok(Self(rdocx::AlternativeFormatOptions {
            format,
            data: data.to_vec(),
        }))
    }
}

#[wasm_bindgen]
pub struct WasmAttachmentRef {
    inner: rdocx::AttachmentRef,
    generation: Rc<()>,
}

#[wasm_bindgen]
impl WasmAttachmentRef {
    #[wasm_bindgen(getter, js_name = sourcePart)]
    pub fn source_part(&self) -> String {
        self.inner.source_part.clone()
    }

    #[wasm_bindgen(getter, js_name = relationshipId)]
    pub fn relationship_id(&self) -> String {
        self.inner.relationship_id.clone()
    }

    #[wasm_bindgen(getter)]
    pub fn kind(&self) -> String {
        match self.inner.kind {
            rdocx::AttachmentKind::Embedded => "embedded",
            rdocx::AttachmentKind::Linked => "linked",
            rdocx::AttachmentKind::AlternativeFormat(_) => "alternative_format",
        }
        .to_owned()
    }

    #[wasm_bindgen(getter)]
    pub fn target(&self) -> String {
        self.inner.target.clone()
    }

    #[wasm_bindgen(getter, js_name = displayName)]
    pub fn display_name(&self) -> Option<String> {
        self.inner.display_name.clone()
    }

    #[wasm_bindgen(getter, js_name = contentType)]
    pub fn content_type(&self) -> Option<String> {
        self.inner.content_type.clone()
    }

    #[wasm_bindgen(getter, js_name = byteLen)]
    pub fn byte_len(&self) -> Option<usize> {
        self.inner.byte_len
    }

    #[wasm_bindgen(getter, js_name = iconPart)]
    pub fn icon_part(&self) -> Option<String> {
        self.inner.icon_part.clone()
    }
}

#[wasm_bindgen]
pub struct WasmChartOccurrence {
    inner: rdocx::ChartOccurrence,
    generation: Rc<()>,
}

#[wasm_bindgen]
impl WasmChartOccurrence {
    #[wasm_bindgen(getter, js_name = storyKind)]
    pub fn story_kind(&self) -> String {
        wasm_story_kind(self.inner.location.story().kind())
    }

    #[wasm_bindgen(getter, js_name = partName)]
    pub fn part_name(&self) -> String {
        self.inner.location.story().part_name().to_owned()
    }

    #[wasm_bindgen(getter, js_name = drawingId)]
    pub fn drawing_id(&self) -> u32 {
        self.inner.drawing_id
    }

    #[wasm_bindgen(getter, js_name = relationshipId)]
    pub fn relationship_id(&self) -> String {
        self.inner.relationship_id.clone()
    }

    #[wasm_bindgen(getter, js_name = chartPartName)]
    pub fn chart_part_name(&self) -> String {
        self.inner.chart_part_name.clone()
    }

    #[wasm_bindgen(getter, js_name = chartType)]
    pub fn chart_type(&self) -> Option<i32> {
        self.inner
            .chart_type
            .and_then(|value| i32::try_from(value).ok())
    }
}

#[wasm_bindgen]
pub struct WasmDiagramTemplate(rdocx::DiagramTemplate);

#[wasm_bindgen]
impl WasmDiagramTemplate {
    #[wasm_bindgen(js_name = fromParts)]
    pub fn from_parts(
        data: &[u8],
        layout: &[u8],
        quick_style: &[u8],
        colors: &[u8],
        drawing: &[u8],
    ) -> Result<Self, JsValue> {
        rdocx::DiagramTemplate::from_xml_parts(data, layout, quick_style, colors, drawing)
            .map(Self)
            .map_err(to_js_error)
    }

    #[wasm_bindgen(getter, js_name = nodeCount)]
    pub fn node_count(&self) -> usize {
        self.0.node_count()
    }
}

#[wasm_bindgen]
pub struct WasmDiagramOptions(rdocx::DiagramSpec);

#[wasm_bindgen]
impl WasmDiagramOptions {
    #[wasm_bindgen(constructor)]
    pub fn new(
        template: &WasmDiagramTemplate,
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] height: JsValue,
        #[wasm_bindgen(unchecked_param_type = "Array<[string, string]>")] nodes: JsValue,
    ) -> Result<Self, JsValue> {
        let dimension = |value, name| {
            checked_picture_integer(value, 1, i64::from(i32::MAX), name).map(rdocx::Length::emu)
        };
        if !js_sys::Array::is_array(&nodes) {
            return Err(JsValue::from_str(
                "diagram nodes must be an array of key/text pairs",
            ));
        }
        let array = js_sys::Array::from(&nodes);
        if array.length() as usize != template.0.node_count() {
            return Err(JsValue::from_str(
                "diagram nodes must match the template slot count",
            ));
        }
        let nodes = array
            .iter()
            .map(|pair| {
                if !js_sys::Array::is_array(&pair) {
                    return Err(JsValue::from_str("diagram node needs a key and text"));
                }
                let values = js_sys::Array::from(&pair);
                if values.length() != 2 {
                    return Err(JsValue::from_str("diagram node needs a key and text"));
                }
                let key = values.get(0).as_string();
                let text = values.get(1).as_string();
                key.zip(text)
                    .ok_or_else(|| JsValue::from_str("diagram keys and text must be strings"))
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self(rdocx::DiagramSpec {
            template: template.0.clone(),
            width: dimension(&width, "diagram width")?,
            height: dimension(&height, "diagram height")?,
            nodes,
        }))
    }
}

#[wasm_bindgen]
pub struct WasmDiagramOccurrence {
    inner: rdocx::DiagramOccurrence,
    generation: Rc<()>,
}

#[wasm_bindgen]
impl WasmDiagramOccurrence {
    #[wasm_bindgen(getter, js_name = storyKind)]
    pub fn story_kind(&self) -> String {
        wasm_story_kind(self.inner.location.story().kind())
    }

    #[wasm_bindgen(getter, js_name = partName)]
    pub fn part_name(&self) -> String {
        self.inner.location.story().part_name().to_owned()
    }

    #[wasm_bindgen(getter, js_name = drawingId)]
    pub fn drawing_id(&self) -> u32 {
        self.inner.drawing_id
    }

    #[wasm_bindgen(getter, js_name = relationshipId)]
    pub fn relationship_id(&self) -> String {
        self.inner.relationship_id.clone()
    }

    #[wasm_bindgen(getter, unchecked_return_type = "Array<[string, string]>")]
    pub fn nodes(&self) -> js_sys::Array {
        self.inner
            .nodes
            .iter()
            .map(|(key, text)| {
                js_sys::Array::of2(&JsValue::from_str(key), &JsValue::from_str(text))
            })
            .collect()
    }
}

/// Geometry and metadata for inline or anchored picture authoring.
#[wasm_bindgen]
pub struct WasmPictureOptions(rdocx::PictureOptions);

#[wasm_bindgen]
impl WasmPictureOptions {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] height: JsValue,
    ) -> Result<Self, JsValue> {
        let length = |value, name| {
            checked_picture_integer(value, 1, i64::from(i32::MAX), name).map(rdocx::Length::emu)
        };
        Ok(Self(rdocx::PictureOptions {
            width: length(&width, "width")?,
            height: length(&height, "height")?,
            crop: None,
            anchor: None,
            name: None,
            description: None,
            title: None,
            decorative: false,
        }))
    }

    #[wasm_bindgen(js_name = setCrop)]
    pub fn set_crop(
        &mut self,
        #[wasm_bindgen(unchecked_param_type = "number")] left: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] top: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] right: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] bottom: JsValue,
    ) -> Result<(), JsValue> {
        let edge =
            |value, name| checked_picture_integer(value, 0, 99_999, name).map(|value| value as i32);
        let crop = rdocx::PictureCrop {
            left: edge(&left, "left crop")?,
            top: edge(&top, "top crop")?,
            right: edge(&right, "right crop")?,
            bottom: edge(&bottom, "bottom crop")?,
        };
        if crop.left + crop.right >= 100_000 || crop.top + crop.bottom >= 100_000 {
            return Err(invalid_picture_option("opposing crop"));
        }
        self.0.crop = Some(crop);
        Ok(())
    }

    #[wasm_bindgen(js_name = setMetadata)]
    pub fn set_metadata(
        &mut self,
        name: Option<String>,
        description: Option<String>,
        title: Option<String>,
        decorative: bool,
    ) {
        self.0.name = name;
        self.0.description = description;
        self.0.title = title;
        self.0.decorative = decorative;
    }

    #[wasm_bindgen(js_name = setAnchor)]
    pub fn set_anchor(
        &mut self,
        #[wasm_bindgen(unchecked_param_type = "WasmPictureAnchor")] anchor: JsValue,
    ) -> Result<(), JsValue> {
        use rdocx::{
            DrawingHorizontalAlignment as HA, DrawingHorizontalRelativeFrom as H,
            DrawingVerticalAlignment as VA, DrawingVerticalRelativeFrom as V, DrawingWrap as W,
        };
        let horizontal_relative_from =
            match js_string_member(&anchor, "horizontalFrame")?.as_deref() {
                Some("page") => H::Page,
                Some("margin") => H::Margin,
                Some("column") => H::Column,
                Some("character") => H::Character,
                Some("left_margin") => H::LeftMargin,
                Some("right_margin") => H::RightMargin,
                Some("inside_margin") => H::InsideMargin,
                Some("outside_margin") => H::OutsideMargin,
                _ => return Err(invalid_picture_option("horizontal frame")),
            };
        let vertical_relative_from = match js_string_member(&anchor, "verticalFrame")?.as_deref() {
            Some("page") => V::Page,
            Some("margin") => V::Margin,
            Some("paragraph") => V::Paragraph,
            Some("line") => V::Line,
            Some("top_margin") => V::TopMargin,
            Some("bottom_margin") => V::BottomMargin,
            Some("inside_margin") => V::InsideMargin,
            Some("outside_margin") => V::OutsideMargin,
            _ => return Err(invalid_picture_option("vertical frame")),
        };
        let horizontal_alignment =
            match js_string_member(&anchor, "horizontalAlignment")?.as_deref() {
                None => None,
                Some("left") => Some(HA::Left),
                Some("center") => Some(HA::Center),
                Some("right") => Some(HA::Right),
                Some("inside") => Some(HA::Inside),
                Some("outside") => Some(HA::Outside),
                _ => return Err(invalid_picture_option("horizontal alignment")),
            };
        let vertical_alignment = match js_string_member(&anchor, "verticalAlignment")?.as_deref() {
            None => None,
            Some("top") => Some(VA::Top),
            Some("center") => Some(VA::Center),
            Some("bottom") => Some(VA::Bottom),
            Some("inside") => Some(VA::Inside),
            Some("outside") => Some(VA::Outside),
            _ => return Err(invalid_picture_option("vertical alignment")),
        };
        let wrap = match js_string_member(&anchor, "wrap")?.as_deref() {
            Some("none") => W::None,
            Some("square") => W::Square,
            Some("top_and_bottom") => W::TopAndBottom,
            Some("tight") => W::Tight,
            Some("through") => W::Through,
            _ => return Err(invalid_picture_option("wrap policy")),
        };
        let offset =
            |key| picture_integer_member(&anchor, key, i64::from(i32::MIN), i64::from(i32::MAX));
        let horizontal_offset = offset("horizontalOffset")?;
        let vertical_offset = offset("verticalOffset")?;
        if horizontal_offset.is_some() && horizontal_alignment.is_some()
            || vertical_offset.is_some() && vertical_alignment.is_some()
        {
            return Err(invalid_picture_option("conflicting offset and alignment"));
        }
        let unsigned = |key| {
            picture_integer_member(&anchor, key, 0, i64::from(u32::MAX))
                .map(Option::unwrap_or_default)
        };
        self.0.anchor = Some(rdocx::PictureAnchor {
            horizontal_relative_from,
            vertical_relative_from,
            horizontal_alignment,
            vertical_alignment,
            wrap,
            horizontal_offset: rdocx::Length::emu(horizontal_offset.unwrap_or_default()),
            vertical_offset: rdocx::Length::emu(vertical_offset.unwrap_or_default()),
            distance_top: rdocx::Length::emu(unsigned("distanceTop")?),
            distance_bottom: rdocx::Length::emu(unsigned("distanceBottom")?),
            distance_left: rdocx::Length::emu(unsigned("distanceLeft")?),
            distance_right: rdocx::Length::emu(unsigned("distanceRight")?),
            relative_height: unsigned("relativeHeight")? as u32,
            behind_text: js_bool_member(&anchor, "behindText")?.unwrap_or_default(),
        });
        Ok(())
    }
}

#[wasm_bindgen(typescript_custom_section)]
const DRAWING_OPTIONS_TYPES: &str = r#"
export interface WasmDrawingTransformOptions {
  rotation?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
}
export interface WasmDrawingRunOptions {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  font?: string;
  size?: number;
  color?: string;
}
"#;

fn drawing_emu(value: &JsValue, minimum: i64, name: &str) -> Result<rdocx::Length, JsValue> {
    checked_picture_integer(value, minimum, i64::from(i32::MAX), name).map(rdocx::Length::emu)
}

#[wasm_bindgen]
pub struct WasmDrawingTransform(rdocx::DrawingTransform);

#[wasm_bindgen]
impl WasmDrawingTransform {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "number")] x: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] y: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] height: JsValue,
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingTransformOptions")] options: Option<
            JsValue,
        >,
    ) -> Result<Self, JsValue> {
        let mut transform = rdocx::DrawingTransform::new(
            drawing_emu(&x, i64::from(i32::MIN), "drawing x")?,
            drawing_emu(&y, i64::from(i32::MIN), "drawing y")?,
            drawing_emu(&width, 0, "drawing width")?,
            drawing_emu(&height, 0, "drawing height")?,
        );
        if let Some(options) = options {
            transform.rotation = picture_integer_member(&options, "rotation", 0, 21_599_999)?
                .unwrap_or_default() as i32;
            transform.flip_horizontal =
                js_bool_member(&options, "flipHorizontal")?.unwrap_or_default();
            transform.flip_vertical = js_bool_member(&options, "flipVertical")?.unwrap_or_default();
        }
        Ok(Self(transform))
    }
}

#[wasm_bindgen]
pub struct WasmDrawingTextRun(rdocx::DrawingTextRun);

#[wasm_bindgen]
impl WasmDrawingTextRun {
    #[wasm_bindgen(constructor)]
    pub fn new(
        text: String,
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingRunOptions")] options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        Self::with_content(rdocx::DrawingText::Text(text), options)
    }

    pub fn tab(
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingRunOptions")] options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        Self::with_content(rdocx::DrawingText::Tab, options)
    }

    #[wasm_bindgen(js_name = lineBreak)]
    pub fn line_break(
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingRunOptions")] options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        Self::with_content(rdocx::DrawingText::LineBreak, options)
    }
}

impl WasmDrawingTextRun {
    fn with_content(
        content: rdocx::DrawingText,
        options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        let mut run = rdocx::DrawingTextRun::new(content);
        if let Some(options) = options {
            run.bold = js_bool_member(&options, "bold")?;
            run.italic = js_bool_member(&options, "italic")?;
            run.underline = js_bool_member(&options, "underline")?;
            run.font = js_string_member(&options, "font")?;
            run.size = picture_integer_member(&options, "size", 1, i64::from(i32::MAX))?
                .map(rdocx::Length::emu);
            run.color = js_string_member(&options, "color")?;
        }
        Ok(Self(run))
    }
}

#[wasm_bindgen]
pub struct WasmDrawingTextParagraph(rdocx::DrawingTextParagraph);

#[wasm_bindgen]
impl WasmDrawingTextParagraph {
    #[wasm_bindgen(constructor)]
    pub fn new(alignment: Option<String>) -> Result<Self, JsValue> {
        let alignment = match alignment.as_deref() {
            None => None,
            Some("left") => Some(rdocx::Alignment::Left),
            Some("center") => Some(rdocx::Alignment::Center),
            Some("right") => Some(rdocx::Alignment::Right),
            Some("justify") => Some(rdocx::Alignment::Justify),
            _ => return Err(JsValue::from_str("invalid drawing paragraph alignment")),
        };
        Ok(Self(rdocx::DrawingTextParagraph {
            alignment,
            runs: Vec::new(),
        }))
    }

    #[wasm_bindgen(js_name = addRun)]
    pub fn add_run(&mut self, run: &WasmDrawingTextRun) {
        self.0.runs.push(run.0.clone());
    }
}

#[wasm_bindgen]
pub struct WasmDrawingEndpoint(rdocx::DrawingEndpoint);

#[wasm_bindgen]
impl WasmDrawingEndpoint {
    #[wasm_bindgen(constructor)]
    pub fn new(
        key: String,
        #[wasm_bindgen(unchecked_param_type = "number")] site: JsValue,
    ) -> Result<Self, JsValue> {
        let site =
            checked_picture_integer(&site, 0, i64::from(u32::MAX), "drawing connection site")?
                as u32;
        Ok(Self(rdocx::DrawingEndpoint::new(key, site)))
    }
}

/// Typed constructors for every supported Word drawing payload.
#[wasm_bindgen]
pub struct WasmDrawingPayload(rdocx::DrawingPayload);

#[wasm_bindgen]
impl WasmDrawingPayload {
    pub fn shape(
        preset: &str,
        transform: &WasmDrawingTransform,
        key: Option<String>,
        appearance: Option<WasmPictureAppearance>,
    ) -> Result<Self, JsValue> {
        let preset = rdocx::DrawingPreset::new(preset)
            .map_err(|error| JsValue::from_str(&error.to_string()))?;
        let mut shape = rdocx::DrawingShape::new(preset, transform.0);
        shape.key = key;
        if let Some(appearance) = appearance {
            if appearance.0.rotation.is_some()
                || appearance.0.flip_horizontal
                || appearance.0.flip_vertical
                || appearance.0.allow_overlap.is_some()
                || appearance.0.layout_in_cell.is_some()
            {
                return Err(JsValue::from_str(
                    "drawing shape appearance accepts paint and effects",
                ));
            }
            shape.fill = appearance.0.fill;
            shape.line = appearance.0.line;
            shape.outer_shadow = appearance.0.outer_shadow;
        }
        Ok(Self(rdocx::DrawingPayload::shape(shape)))
    }

    #[wasm_bindgen(js_name = textBox)]
    pub fn text_box(transform: &WasmDrawingTransform) -> Self {
        Self(rdocx::DrawingPayload::TextBox(rdocx::DrawingTextBox {
            transform: transform.0,
            paragraphs: Vec::new(),
        }))
    }

    #[wasm_bindgen(js_name = addParagraph)]
    pub fn add_paragraph(&mut self, paragraph: &WasmDrawingTextParagraph) -> Result<(), JsValue> {
        let rdocx::DrawingPayload::TextBox(text_box) = &mut self.0 else {
            return Err(JsValue::from_str("drawing payload is not a text box"));
        };
        text_box.paragraphs.push(paragraph.0.clone());
        Ok(())
    }

    pub fn group(
        transform: &WasmDrawingTransform,
        #[wasm_bindgen(unchecked_param_type = "number")] child_x: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] child_y: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] child_width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] child_height: JsValue,
    ) -> Result<Self, JsValue> {
        Ok(Self(rdocx::DrawingPayload::Group(rdocx::DrawingGroup {
            transform: transform.0,
            child_x: drawing_emu(&child_x, i64::from(i32::MIN), "drawing child x")?,
            child_y: drawing_emu(&child_y, i64::from(i32::MIN), "drawing child y")?,
            child_width: drawing_emu(&child_width, 1, "drawing child width")?,
            child_height: drawing_emu(&child_height, 1, "drawing child height")?,
            children: Vec::new(),
        })))
    }

    #[wasm_bindgen(js_name = addChild)]
    pub fn add_child(&mut self, child: &WasmDrawingPayload) -> Result<(), JsValue> {
        let rdocx::DrawingPayload::Group(group) = &mut self.0 else {
            return Err(JsValue::from_str("drawing payload is not a group"));
        };
        group.children.push(child.0.clone());
        Ok(())
    }

    pub fn connector(
        preset: &str,
        transform: &WasmDrawingTransform,
        stroke: Option<WasmPictureLine>,
        start: Option<WasmDrawingEndpoint>,
        end: Option<WasmDrawingEndpoint>,
    ) -> Result<Self, JsValue> {
        let preset = rdocx::DrawingConnectorPreset::parse(preset)
            .ok_or_else(|| JsValue::from_str("invalid drawing connector preset"))?;
        let mut connector = rdocx::DrawingConnector::new(preset, transform.0);
        connector.stroke = stroke.map(|value| value.0);
        connector.start = start.map(|value| value.0);
        connector.end = end.map(|value| value.0);
        Ok(Self(rdocx::DrawingPayload::connector(connector)))
    }
}

#[wasm_bindgen]
pub struct WasmDrawingOptions(rdocx::DrawingOptions);

#[wasm_bindgen]
impl WasmDrawingOptions {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        #[wasm_bindgen(unchecked_param_type = "number")] height: JsValue,
        payload: &WasmDrawingPayload,
    ) -> Result<Self, JsValue> {
        let dimensions = WasmPictureOptions::new(width, height)?.0;
        Ok(Self(rdocx::DrawingOptions::new(
            dimensions.width,
            dimensions.height,
            payload.0.clone(),
        )))
    }

    #[wasm_bindgen(js_name = setCompatibility)]
    pub fn set_compatibility(
        &mut self,
        #[wasm_bindgen(unchecked_param_type = "WasmDrawingCompatibility")] mode: &str,
    ) -> Result<(), JsValue> {
        self.0.compatibility = Some(drawing_compatibility(mode)?);
        Ok(())
    }

    #[wasm_bindgen(js_name = setPlacement)]
    pub fn set_placement(&mut self, placement: &WasmPictureOptions) -> Result<(), JsValue> {
        if placement.0.crop.is_some() {
            return Err(JsValue::from_str(
                "drawing placement does not accept picture crop",
            ));
        }
        self.0.anchor = placement.0.anchor;
        self.0.name = placement.0.name.clone();
        self.0.description = placement.0.description.clone();
        self.0.title = placement.0.title.clone();
        self.0.decorative = placement.0.decorative;
        Ok(())
    }
}

/// Color and effects for picture authoring.
#[wasm_bindgen]
pub struct WasmPictureAppearance(rdocx::PictureAppearance);

#[wasm_bindgen]
impl WasmPictureAppearance {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "WasmPictureAppearanceOptions")] options: Option<
            JsValue,
        >,
    ) -> Result<Self, JsValue> {
        let mut appearance = rdocx::PictureAppearance::default();
        if let Some(options) = options {
            appearance.rotation = picture_integer_member(&options, "rotation", 0, 21_599_999)?
                .map(|value| value as i32);
            appearance.flip_horizontal =
                js_bool_member(&options, "flipHorizontal")?.unwrap_or_default();
            appearance.flip_vertical =
                js_bool_member(&options, "flipVertical")?.unwrap_or_default();
            appearance.allow_overlap = js_bool_member(&options, "allowOverlap")?;
            appearance.layout_in_cell = js_bool_member(&options, "layoutInCell")?;
            appearance.compatibility = js_string_member(&options, "compatibility")?
                .as_deref()
                .map(drawing_compatibility)
                .transpose()?;
        }
        Ok(Self(appearance))
    }

    #[wasm_bindgen(js_name = setFill)]
    pub fn set_fill(&mut self, fill: &WasmPictureFill) {
        self.0.fill = Some(fill.0.clone());
    }

    #[wasm_bindgen(js_name = setLine)]
    pub fn set_line(&mut self, line: &WasmPictureLine) {
        self.0.line = Some(line.0.clone());
    }

    #[wasm_bindgen(js_name = setOuterShadow)]
    pub fn set_outer_shadow(&mut self, shadow: &WasmPictureOuterShadow) {
        self.0.outer_shadow = Some(shadow.0.clone());
    }
}

fn picture_rgb(color: &str) -> Result<oxml_drawing::color::ColorChoice, JsValue> {
    oxml_drawing::color::RgbColor::parse(color)
        .map(oxml_drawing::color::ColorChoice::srgb)
        .map_err(|error| JsValue::from_str(&error.to_string()))
}

/// A typed picture fill.
#[wasm_bindgen]
pub struct WasmPictureFill(oxml_drawing::fill::Fill);

#[wasm_bindgen]
impl WasmPictureFill {
    #[wasm_bindgen(js_name = noFill)]
    pub fn no_fill() -> Self {
        Self(oxml_drawing::fill::Fill::NoFill(Default::default()))
    }

    pub fn solid(rgb: &str) -> Result<Self, JsValue> {
        let mut fill = oxml_drawing::fill::SolidFill::default();
        fill.color = Some(picture_rgb(rgb)?);
        Ok(Self(oxml_drawing::fill::Fill::Solid(fill)))
    }

    pub fn pattern(preset: &str, foreground: &str, background: &str) -> Result<Self, JsValue> {
        use oxml_drawing::fill::{Fill, PatternFill};
        if !PatternFill::supports_preset(preset) {
            return Err(invalid_picture_option("pattern preset"));
        }
        let mut fill = PatternFill::default();
        fill.preset = Some(preset.to_owned());
        fill.foreground = Some(picture_rgb(foreground)?);
        fill.background = Some(picture_rgb(background)?);
        Ok(Self(Fill::Pattern(fill)))
    }

    pub fn gradient(
        #[wasm_bindgen(unchecked_param_type = "number")] angle: JsValue,
        #[wasm_bindgen(unchecked_param_type = "Array<[number, string]>")] stops: js_sys::Array,
    ) -> Result<Self, JsValue> {
        use oxml_core::units::{Angle, Percent1000};
        use oxml_drawing::fill::{
            Fill, GradientFill, GradientGeometry, GradientStop, LinearGradient,
        };
        if stops.length() < 2 {
            return Err(invalid_picture_option("gradient stops"));
        }
        let mut fill = GradientFill::default();
        let mut geometry = LinearGradient::default();
        geometry.angle =
            Angle(checked_picture_integer(&angle, 0, 21_599_999, "gradient angle")? as i32);
        fill.geometry = Some(GradientGeometry::Linear(geometry));
        for value in stops.iter() {
            if !js_sys::Array::is_array(&value) {
                return Err(invalid_picture_option("gradient stop"));
            }
            let stop = js_sys::Array::from(&value);
            if stop.length() != 2 {
                return Err(invalid_picture_option("gradient stop"));
            }
            let position =
                checked_picture_integer(&stop.get(0), 0, 100_000, "gradient stop position")?;
            let color = stop
                .get(1)
                .as_string()
                .ok_or_else(|| invalid_picture_option("gradient color"))?;
            fill.stops.push(
                GradientStop::new(Percent1000(position as i32), picture_rgb(&color)?)
                    .map_err(|error| JsValue::from_str(&error.to_string()))?,
            );
        }
        Ok(Self(Fill::Gradient(fill)))
    }
}

/// Typed picture line paint and stroke options.
#[wasm_bindgen]
pub struct WasmPictureLine(oxml_drawing::line::CT_LineProperties);

#[wasm_bindgen]
impl WasmPictureLine {
    #[wasm_bindgen(constructor)]
    pub fn new(
        #[wasm_bindgen(unchecked_param_type = "number")] width: JsValue,
        cap: Option<String>,
        dash: Option<String>,
        join: Option<String>,
    ) -> Result<Self, JsValue> {
        use oxml_drawing::line::{
            CT_LineProperties, LineCap, LineDash, LineJoin, PresetDash, ST_PresetLineDashVal,
        };
        let mut line = CT_LineProperties::default();
        line.width =
            Some(checked_picture_integer(&width, 0, i64::from(u32::MAX), "line width")? as u32);
        line.cap = match cap.as_deref() {
            None => None,
            Some("rnd") => Some(LineCap::Round),
            Some("sq") => Some(LineCap::Square),
            Some("flat") => Some(LineCap::Flat),
            _ => return Err(invalid_picture_option("line cap")),
        };
        line.dash = dash
            .map(|dash| {
                ST_PresetLineDashVal::ALL
                    .into_iter()
                    .find(|value| value.as_str() == dash)
                    .map(|value| LineDash::Preset(PresetDash::new(value)))
                    .ok_or_else(|| invalid_picture_option("line dash"))
            })
            .transpose()?;
        line.join = match join.as_deref() {
            None => None,
            Some("round") => Some(LineJoin::round()),
            Some("bevel") => Some(LineJoin::bevel()),
            Some("miter") => {
                Some(LineJoin::miter(None).map_err(|_| invalid_picture_option("line miter"))?)
            }
            _ => return Err(invalid_picture_option("line join")),
        };
        Ok(Self(line))
    }

    #[wasm_bindgen(js_name = setFill)]
    pub fn set_fill(&mut self, fill: &WasmPictureFill) {
        self.0.fill = Some(fill.0.clone());
    }
}

/// Typed shadow parameters in DrawingML units.
#[wasm_bindgen]
pub struct WasmPictureOuterShadow(oxml_drawing::effect::CT_OuterShadowEffect);

#[wasm_bindgen]
impl WasmPictureOuterShadow {
    #[wasm_bindgen(constructor)]
    pub fn new(
        color: &str,
        #[wasm_bindgen(unchecked_param_type = "WasmPictureShadowOptions")] options: Option<JsValue>,
    ) -> Result<Self, JsValue> {
        use oxml_core::units::{Angle, Percent1000};
        use oxml_drawing::effect::{CT_OuterShadowEffect, RectAlignment};
        let mut shadow = CT_OuterShadowEffect::default();
        shadow.color = Some(picture_rgb(color)?);
        if let Some(options) = options {
            let signed = |name| {
                picture_integer_member(&options, name, i64::from(i32::MIN), i64::from(i32::MAX))
                    .map(|value| value.map(|value| value as i32))
            };
            shadow.blur_radius =
                picture_integer_member(&options, "blurRadius", 0, i64::from(i32::MAX))?;
            shadow.distance = picture_integer_member(&options, "distance", 0, i64::from(i32::MAX))?;
            shadow.direction = signed("direction")?.map(Angle);
            shadow.scale_x = signed("scaleX")?.map(Percent1000);
            shadow.scale_y = signed("scaleY")?.map(Percent1000);
            shadow.skew_x = signed("skewX")?.map(Angle);
            shadow.skew_y = signed("skewY")?.map(Angle);
            shadow.alignment = js_string_member(&options, "alignment")?
                .map(|value| {
                    RectAlignment::parse(&value)
                        .ok_or_else(|| invalid_picture_option("shadow alignment"))
                })
                .transpose()?;
            shadow.rotate_with_shape = js_bool_member(&options, "rotateWithShape")?;
        }
        Ok(Self(shadow))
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

    #[cfg(target_arch = "wasm32")]
    const RGBA_PNG_1_BY_1: &[u8] = &[
        137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6,
        0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73, 68, 65, 84, 120, 156, 99, 248, 207, 192, 240,
        31, 0, 5, 0, 1, 255, 137, 153, 61, 29, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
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
    fn word_drawing_binding_owns_group_and_rejects_stale_positions() {
        use js_sys::{Function, Reflect};
        use wasm_bindgen::JsCast;

        let emu = |value| JsValue::from_f64(value);
        let transform =
            WasmDrawingTransform::new(emu(0.0), emu(0.0), emu(406_400.0), emu(406_400.0), None)
                .unwrap();
        assert!(
            WasmDrawingTransform::new(
                JsValue::from_str("0"),
                emu(0.0),
                emu(406_400.0),
                emu(406_400.0),
                None,
            )
            .is_err()
        );
        assert!(
            WasmDrawingTransform::new(emu(2_147_483_648.0), emu(0.0), emu(1.0), emu(1.0), None,)
                .is_err()
        );
        assert!(
            WasmDrawingTransform::new(emu(0.0), emu(-2_147_483_649.0), emu(1.0), emu(1.0), None,)
                .is_err()
        );
        assert!(
            WasmDrawingTransform::new(
                emu(-2_147_483_648.0),
                emu(2_147_483_647.0),
                emu(1.0),
                emu(2_147_483_647.0),
                None,
            )
            .is_ok()
        );
        let mut paragraph = WasmDrawingTextParagraph::new(None).unwrap();
        paragraph.add_run(&WasmDrawingTextRun::new("box story".into(), None).unwrap());
        let mut text_box = WasmDrawingPayload::text_box(&transform);
        text_box.add_paragraph(&paragraph).unwrap();
        let shape =
            WasmDrawingPayload::shape("rect", &transform, Some("right-29".into()), None).unwrap();
        let connector = WasmDrawingPayload::connector(
            "line",
            &transform,
            None,
            None,
            Some(WasmDrawingEndpoint::new("right-29".into(), emu(1.0)).unwrap()),
        )
        .unwrap();
        let mut group = WasmDrawingPayload::group(
            &transform,
            emu(-1000.0),
            emu(0.0),
            emu(406_400.0),
            emu(406_400.0),
        )
        .unwrap();
        group.add_child(&text_box).unwrap();
        group.add_child(&connector).unwrap();
        for (width, height) in [(100_000.0, 0.0), (0.0, 90_000.0)] {
            let line_transform =
                WasmDrawingTransform::new(emu(0.0), emu(0.0), emu(width), emu(height), None)
                    .unwrap();
            let line =
                WasmDrawingPayload::connector("line", &line_transform, None, None, None).unwrap();
            group.add_child(&line).unwrap();
        }
        group.add_child(&shape).unwrap();
        let valid = WasmDrawingOptions::new(emu(406_400.0), emu(406_400.0), &group).unwrap();
        let unattached =
            WasmDrawingOptions::new(emu(406_400.0), emu(406_400.0), &connector).unwrap();

        fn seeded() -> JsValue {
            let mut doc = WasmDocument::new();
            doc.add_paragraph("body visible");
            doc.add_table(1, 1);
            JsValue::from(doc)
        }

        fn verify(bytes: &[u8]) {
            let reopened = rdocx::Document::from_bytes(bytes).unwrap();
            let story = reopened
                .stories()
                .unwrap()
                .into_iter()
                .find(|story| story.kind() == rdocx::StoryKind::TextBox)
                .unwrap();
            assert!(
                reopened
                    .story_items(&story)
                    .unwrap()
                    .iter()
                    .any(|item| { item.text().unwrap().as_deref() == Some("box story") })
            );
        }

        let method = |owner: &JsValue, name: &str| {
            Reflect::get(owner, &JsValue::from_str(name))
                .unwrap()
                .dyn_into::<Function>()
                .unwrap()
        };
        let serialized = |owner: &JsValue| {
            js_sys::Uint8Array::new(&method(owner, "toDocxBytes").call0(owner).unwrap()).to_vec()
        };
        let receiver = seeded();
        let paragraphs = js_sys::Array::from(
            &method(&receiver, "storyParagraphs")
                .call0(&receiver)
                .unwrap(),
        );
        let cell = paragraphs
            .iter()
            .find(|value| {
                Reflect::get(value, &JsValue::from_str("storyKind"))
                    .unwrap()
                    .as_string()
                    .as_deref()
                    == Some("table_cell")
            })
            .unwrap();
        let position = method(&cell, "atRun").call1(&cell, &emu(0.0)).unwrap();
        let drawing = JsValue::from(valid);
        let foreign = seeded();
        let before = serialized(&foreign);
        assert!(
            method(&foreign, "insertDrawingAt")
                .call2(&foreign, &position, &drawing)
                .is_err()
        );
        assert_eq!(serialized(&foreign), before);

        let operation = method(&receiver, "insertDrawingAt");
        let before = serialized(&receiver);
        assert!(
            operation
                .call2(&receiver, &position, &JsValue::from(unattached))
                .is_err()
        );
        assert!(
            operation
                .call2(&receiver, &position, &JsValue::NULL)
                .is_err()
        );
        assert_eq!(serialized(&receiver), before);
        operation.call2(&receiver, &position, &drawing).unwrap();
        assert!(operation.call2(&receiver, &position, &drawing).is_err());
        let bytes = serialized(&receiver);
        verify(&bytes);
        let package = OpcPackage::from_reader(std::io::Cursor::new(bytes)).unwrap();
        let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap()).unwrap();
        let cell = xml
            .split_once("<w:tc>")
            .unwrap()
            .1
            .split_once("</w:tc>")
            .unwrap()
            .0;
        assert!(cell.contains("box story") && !cell.contains("body visible"));
        assert!(cell.contains(r#"<a:ext cx="100000" cy="0""#));
        assert!(cell.contains(r#"<a:ext cx="0" cy="90000""#));
        let connector = cell.find("<wps:cNvCnPr").unwrap();
        assert!(cell.find("<wps:txbx>").unwrap() < connector);
        let shape = cell[connector..].rfind("<wps:cNvPr id=\"").unwrap() + connector;
        let shape_id = cell[shape..].split('"').nth(1).unwrap();
        assert!(cell.contains(&format!("<a:endCxn id=\"{shape_id}\" idx=\"1\"")));
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_compatibility_binding_pairs_svg_and_edits_only_legacy_source() {
        const SVG: &[u8] = br##"<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"><rect width="1" height="1" fill="#00FF00"/></svg>"##;
        const PNG: &[u8] = &[
            0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48,
            0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00,
            0x00, 0x1f, 0x15, 0xc4, 0x89, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x78,
            0x9c, 0x63, 0xf8, 0xcf, 0xc0, 0xf0, 0x1f, 0x00, 0x05, 0x00, 0x01, 0xff, 0x89, 0x99,
            0x3d, 0x1d, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
        ];
        let emu = |number| JsValue::from_f64(number);
        let mut native = rdocx::Document::new();
        native.add_paragraph("modern and legacy");
        native.set_header("SVG header");
        let mut document = WasmDocument::from_bytes(&native.to_bytes().unwrap()).unwrap();
        let header = document
            .story_paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.story_kind() == "header")
            .unwrap();
        let position = header.at_run(emu(1.0)).unwrap();
        let extent = 406_400.0;
        let options = WasmPictureOptions::new(emu(extent), emu(extent)).unwrap();
        let before = document.to_docx_bytes().unwrap();
        assert!(
            document
                .insert_svg_picture_at(&position, SVG, &[], &options, None)
                .is_err()
        );
        assert_eq!(document.to_docx_bytes().unwrap(), before);
        document
            .insert_svg_picture_at(&position, SVG, PNG, &options, None)
            .unwrap();
        assert!(
            document
                .insert_svg_picture_at(&position, SVG, PNG, &options, None)
                .is_err()
        );
        let package =
            OpcPackage::from_reader(std::io::Cursor::new(document.to_docx_bytes().unwrap()))
                .unwrap();
        let part = header.part_name();
        let xml = std::str::from_utf8(package.get_part(&part).unwrap()).unwrap();
        let (ordinary, extension) = xml.split_once("<asvg:svgBlip").unwrap();
        let embed = |value: &str| -> String {
            value
                .split_once("r:embed=\"")
                .unwrap()
                .1
                .split_once('"')
                .unwrap()
                .0
                .to_owned()
        };
        let relationships = package.get_part_rels(&part).unwrap();
        for (id, expected) in [(embed(ordinary), PNG), (embed(extension), SVG)] {
            let target = &relationships.get_by_id(&id).unwrap().target;
            assert_eq!(
                package
                    .get_part(&OpcPackage::resolve_rel_target(&part, target))
                    .unwrap(),
                expected
            );
        }

        let body = document
            .story_paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.story_kind() == "body")
            .unwrap();
        let frame =
            WasmDrawingTransform::new(emu(0.0), emu(0.0), emu(extent), emu(extent), None).unwrap();
        let text_box = |content: &str| {
            let mut box_ = WasmDrawingPayload::text_box(&frame);
            let mut paragraph = WasmDrawingTextParagraph::new(None).unwrap();
            paragraph.add_run(&WasmDrawingTextRun::new(content.into(), None).unwrap());
            box_.add_paragraph(&paragraph).unwrap();
            box_
        };
        let mut drawing =
            WasmDrawingOptions::new(emu(extent), emu(extent), &text_box("modern branch")).unwrap();
        assert!(drawing.set_compatibility("unknown").is_err());
        drawing.set_compatibility("modern_with_fallback").unwrap();
        document
            .insert_drawing_at(&body.at_run(emu(1.0)).unwrap(), &drawing)
            .unwrap();
        assert!(
            document
                .set_drawing_fallback_at(&body, emu(0.0), &text_box("legacy branch"))
                .is_err()
        );
        let body = document
            .story_paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.story_kind() == "body")
            .unwrap();
        let before = document.to_docx_bytes().unwrap();
        assert!(
            document
                .set_drawing_fallback_at(&body, emu(f64::NAN), &text_box("malformed"))
                .is_err()
        );
        assert_eq!(document.to_docx_bytes().unwrap(), before);
        document
            .set_drawing_fallback_at(&body, emu(0.0), &text_box("legacy branch"))
            .unwrap();
        let package =
            OpcPackage::from_reader(std::io::Cursor::new(document.to_docx_bytes().unwrap()))
                .unwrap();
        let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap()).unwrap();
        let (modern, legacy) = xml.split_once("<mc:Fallback").unwrap();
        assert!(modern.contains("modern branch") && !modern.contains("legacy branch"));
        assert!(legacy.contains("legacy branch"));
    }

    #[cfg(all(feature = "render", target_arch = "wasm32"))]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_composed_binding_renders_note_preview_and_decorative_picture() {
        let mut native = rdocx::Document::new();
        native.add_paragraph("NoteAnchor");
        let anchor = native.paragraph_story_location(0).unwrap().unwrap();
        native.create_footnote(&anchor, "NotePreview").unwrap();
        let source = native.to_bytes().unwrap();
        let mut document = WasmDocument::from_bytes(&source).unwrap();
        let note = document
            .story_paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.story_kind() == "footnote")
            .unwrap()
            .at_run(JsValue::from_f64(0.0))
            .unwrap();
        let preview = WasmAttachmentIcon::new(RGBA_PNG_1_BY_1, "preview.png".into());
        let attachment = WasmAttachmentOptions::linked(
            "Workbook.xlsx".into(),
            "Inert preview".into(),
            Some(preview),
        );
        let mut foreign = WasmDocument::from_bytes(&source).unwrap();
        assert!(foreign.insert_attachment_at(&note, &attachment).is_err());
        assert_eq!(foreign.to_docx_bytes().unwrap(), source);
        document.insert_attachment_at(&note, &attachment).unwrap();

        let body = document
            .story_paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.story_kind() == "body")
            .unwrap()
            .at_run(JsValue::from_f64(0.0))
            .unwrap();
        let extent = JsValue::from_f64(203_200.0);
        let mut photo = WasmPictureOptions::new(extent.clone(), extent).unwrap();
        photo.set_metadata(None, Some("Retained decorative label".into()), None, true);
        document
            .insert_picture_at(&body, RGBA_PNG_1_BY_1, "decoration.png", &photo, None)
            .unwrap();

        let bytes = document.to_docx_bytes().unwrap();
        let reopened = WasmDocument::from_bytes(&bytes).unwrap();
        let attachments = reopened.attachments().unwrap();
        assert_eq!(attachments.len(), 1);
        let owner = attachments[0].source_part();
        assert!(owner.ends_with("/footnotes.xml"));
        let layout = reopened.inner.layout_deterministic().unwrap();
        assert!(
            layout
                .picture_draw_owners()
                .iter()
                .any(|(_, part)| part.as_ref() == Some(&owner))
        );
        assert!(
            layout
                .picture_draw_owners()
                .iter()
                .any(|(_, part)| part.is_none())
        );
        let pdf = reopened.to_pdf().unwrap();
        let structure = String::from_utf8_lossy(&pdf);
        assert!(structure.contains("/Subtype /Image"));
        assert!(!structure.contains("/S /Figure"));
        assert_eq!(
            pdf,
            WasmDocument::from_bytes(&bytes).unwrap().to_pdf().unwrap()
        );
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_attachment_binding_preserves_owner_and_preview() {
        fn fixture() -> Vec<u8> {
            let mut native = rdocx::Document::new();
            native.add_paragraph("Body marker");
            native.try_set_header("Header object").unwrap();
            native.add_table(1, 1);
            native.to_bytes().unwrap()
        }

        fn item(document: &WasmDocument, kind: &str) -> WasmStoryParagraph {
            document
                .story_paragraphs()
                .unwrap()
                .into_iter()
                .find(|paragraph| paragraph.story_kind() == kind)
                .unwrap()
        }

        let bytes = fixture();
        let mut document = Box::new(WasmDocument::from_bytes(&bytes).unwrap());
        let mut foreign = Box::new(WasmDocument::from_bytes(&bytes).unwrap());
        let cell = item(&document, "table_cell")
            .at_run(JsValue::from_f64(0.0))
            .unwrap();
        let block = item(&document, "body");
        let chunk = WasmAlternativeFormatOptions::new("html", b"<p>benign marker</p>").unwrap();
        let mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        let opaque_payload = b"exact stored attachment bytes";
        let options = WasmAttachmentOptions::embedded(
            opaque_payload,
            "data.xlsx".into(),
            mime.into(),
            Some(WasmAttachmentIcon::new(
                RGBA_PNG_1_BY_1,
                "preview.png".into(),
            )),
        );
        assert!(foreign.insert_attachment_at(&cell, &options).is_err());
        assert!(
            foreign
                .insert_alternative_format_after(&block, &chunk)
                .is_err()
        );
        assert_eq!(foreign.to_docx_bytes().unwrap(), bytes);
        let cell_attachment = document.insert_attachment_at(&cell, &options).unwrap();
        assert!(document.insert_attachment_at(&cell, &options).is_err());
        assert!(
            document
                .insert_alternative_format_after(&block, &chunk)
                .is_err()
        );
        let header = item(&document, "header")
            .at_run(JsValue::from_f64(0.0))
            .unwrap();
        let header_attachment = document.insert_attachment_at(&header, &options).unwrap();
        assert_ne!(
            cell_attachment.source_part(),
            header_attachment.source_part()
        );
        assert!(header_attachment.icon_part().is_some());
        assert_eq!(cell_attachment.icon_part(), header_attachment.icon_part());
        assert!(document.extract_attachment(&cell_attachment).is_err());

        let attached_chunk = document
            .insert_alternative_format_after(&item(&document, "body"), &chunk)
            .unwrap();
        assert_eq!(attached_chunk.kind(), "alternative_format");
        let bytes = document.to_docx_bytes().unwrap();
        let mut reopened = Box::new(WasmDocument::from_bytes(&bytes).unwrap());
        let attachments = reopened.attachments().unwrap();
        assert_eq!(attachments.len(), 3);
        let cell = attachments
            .iter()
            .find(|item| item.target() == cell_attachment.target())
            .unwrap();
        let header = attachments
            .iter()
            .find(|item| item.target() == header_attachment.target())
            .unwrap();
        assert_eq!(reopened.extract_attachment(cell).unwrap(), opaque_payload);
        assert_eq!(reopened.extract_attachment(header).unwrap(), opaque_payload);
        let updated = reopened.replace_attachment(cell, b"replacement").unwrap();
        assert_eq!(
            reopened.extract_attachment(&updated).unwrap(),
            b"replacement"
        );
        reopened.remove_attachment(&updated).unwrap();
        let retained = reopened.attachments().unwrap();
        assert_eq!(retained.len(), 2);
        let header = retained
            .iter()
            .find(|item| item.target() == header_attachment.target())
            .unwrap();
        assert_eq!(header.icon_part(), header_attachment.icon_part());
        assert_eq!(reopened.extract_attachment(header).unwrap(), opaque_payload);
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_story_chart_checks_owner_and_updates_workbook() {
        use js_sys::JSON;

        fn fixture() -> (Box<WasmDocument>, Box<WasmDocument>) {
            let mut native = rdocx::Document::new();
            native.try_set_header("Chart header").unwrap();
            native.add_table(1, 1);
            let bytes = native.to_bytes().unwrap();
            (
                Box::new(WasmDocument::from_bytes(&bytes).unwrap()),
                Box::new(WasmDocument::from_bytes(&bytes).unwrap()),
            )
        }

        fn at(document: &WasmDocument, kind: &str) -> WasmStoryRunPosition {
            document
                .story_paragraphs()
                .unwrap()
                .into_iter()
                .find(|paragraph| paragraph.story_kind() == kind)
                .unwrap()
                .at_run(JsValue::from_f64(0.0))
                .unwrap()
        }

        fn data(values: &str) -> WasmChartData {
            WasmChartData::new(
                JSON::parse(r#"["A","B"]"#).unwrap(),
                JSON::parse(&format!(
                    r#"[{{"name":"Market","values":{values},"color":[20,80,130]}}]"#
                ))
                .unwrap(),
                None,
            )
            .unwrap()
        }

        let options = |values| {
            WasmChartOptions::new(
                "bar",
                JsValue::from_f64(1_841_500.0),
                JsValue::from_f64(927_100.0),
                &data(values),
            )
            .unwrap()
        };
        let (mut document, mut foreign) = fixture();
        let position = at(&document, "table_cell");
        let options_cell = options("[13,16]");
        let before = document.to_docx_bytes().unwrap();
        assert!(foreign.insert_chart_at(&position, &options_cell).is_err());
        assert_eq!(foreign.to_docx_bytes().unwrap(), before);
        assert!(
            document
                .insert_chart_at(&position, &options("[13]"))
                .is_err()
        );
        assert_eq!(document.to_docx_bytes().unwrap(), before);
        let cell = document.insert_chart_at(&position, &options_cell).unwrap();
        assert_eq!(cell.story_kind(), "table_cell");
        assert!(document.insert_chart_at(&position, &options_cell).is_err());
        let position = at(&document, "header");
        let header = document
            .insert_chart_at(&position, &options("[29,32]"))
            .unwrap();
        assert_eq!(header.story_kind(), "header");
        assert!(
            document
                .set_story_chart_data(&cell, &data("[37,40]"))
                .is_err()
        );
        let cell = document
            .story_charts()
            .unwrap()
            .into_iter()
            .find(|chart| chart.story_kind() == "table_cell")
            .unwrap();
        let before = document.to_docx_bytes().unwrap();
        assert!(document.set_story_chart_data(&cell, &data("[37]")).is_err());
        assert_eq!(document.to_docx_bytes().unwrap(), before);
        let updated = document
            .set_story_chart_data(&cell, &data("[37,40]"))
            .unwrap();
        assert_eq!(updated.drawing_id(), cell.drawing_id());
        assert!(
            document
                .set_story_chart_data(&cell, &data("[41,44]"))
                .is_err()
        );

        let output = document.to_docx_bytes().unwrap();
        let mut package = OpcPackage::from_reader(std::io::Cursor::new(output)).unwrap();
        for (chart, seed) in [(&updated, 37), (&header, 29)] {
            let chart_part = chart.chart_part_name();
            let xml = std::str::from_utf8(package.get_part(&chart_part).unwrap()).unwrap();
            assert!(xml.contains(&format!("<c:v>{seed}</c:v>")));
            let relationship = package
                .get_part_rels(&chart_part)
                .unwrap()
                .get_by_type(oxml_opc::relationship::rel_types::PACKAGE)
                .unwrap();
            let path = OpcPackage::resolve_rel_target(&chart_part, &relationship.target);
            let workbook =
                OpcPackage::from_reader(std::io::Cursor::new(package.get_part(&path).unwrap()))
                    .unwrap();
            let sheet =
                std::str::from_utf8(workbook.get_part("/xl/worksheets/sheet1.xml").unwrap())
                    .unwrap();
            assert!(sheet.contains(&format!("<v>{seed}</v>")));
        }
        let header_part = header.chart_part_name();
        let workbook_link = package
            .get_part_rels(&header_part)
            .unwrap()
            .get_by_type(oxml_opc::relationship::rel_types::PACKAGE)
            .unwrap();
        let workbook_part = OpcPackage::resolve_rel_target(&header_part, &workbook_link.target);
        let expected_chart = package.get_part(&header_part).unwrap().to_vec();
        let expected_workbook = package.get_part(&workbook_part).unwrap().to_vec();
        let story_relationship = package
            .get_or_create_part_rels(&updated.part_name())
            .items
            .iter_mut()
            .find(|item| item.id == updated.relationship_id())
            .unwrap();
        story_relationship.target = header_part.trim_start_matches("/word/").to_owned();
        let mut bytes = Vec::new();
        package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
        let mut shared = Box::new(WasmDocument::from_bytes(&bytes).unwrap());
        let cell = shared
            .story_charts()
            .unwrap()
            .into_iter()
            .find(|chart| chart.story_kind() == "table_cell")
            .unwrap();
        assert_eq!(cell.chart_part_name(), header_part);
        let isolated = shared
            .set_story_chart_data(&cell, &data("[43,46]"))
            .unwrap();
        assert_ne!(isolated.chart_part_name(), header_part);
        let result =
            OpcPackage::from_reader(std::io::Cursor::new(shared.to_docx_bytes().unwrap())).unwrap();
        assert_eq!(result.get_part(&header_part).unwrap(), expected_chart);
        assert_eq!(result.get_part(&workbook_part).unwrap(), expected_workbook);
        let xml =
            std::str::from_utf8(result.get_part(&isolated.chart_part_name()).unwrap()).unwrap();
        assert!(xml.contains("<c:v>43</c:v>"));
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_diagram_binding_checks_complete_named_parts() {
        const EMPTY_DATA: &[u8] = b"<d:dataModel xmlns:d=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"><d:ptLst/><d:cxnLst/></d:dataModel>";
        let foreign_role =
            b"<d:colorsDef xmlns:d=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"/>";
        assert!(WasmDiagramTemplate::from_parts(EMPTY_DATA, foreign_role, b"", b"", b"").is_err());
        let mut trailing = EMPTY_DATA.to_vec();
        trailing.extend_from_slice(b"<extra/>");
        assert!(WasmDiagramTemplate::from_parts(&trailing, foreign_role, b"", b"", b"").is_err());
        let document = WasmDocument::new();
        assert!(document.diagrams().unwrap().is_empty());
    }

    #[cfg(target_arch = "wasm32")]
    #[wasm_bindgen_test::wasm_bindgen_test]
    fn word_picture_binding_checks_position_generation() {
        use js_sys::{Array, Function, Reflect, Uint8Array};
        use wasm_bindgen::JsCast;

        // Keep native setup and readback out of the JS-reentrant call frame.
        // Their large temporary document values would occupy the WASM stack
        // while the public operation is itself staging and reopening the edit.
        fn fixture() -> (JsValue, Vec<u8>) {
            let mut document = WasmDocument::new();
            document.add_paragraph("");
            document.add_table(1, 1);
            let source = document.to_docx_bytes().unwrap();
            let mut package = OpcPackage::from_reader(std::io::Cursor::new(source)).unwrap();
            let part = "/word/document.xml";
            let mut xml = String::from_utf8(package.get_part(part).unwrap().to_vec()).unwrap();
            let cell = xml.find("<w:tc>").unwrap();
            let end = cell + xml[cell..].find("</w:tc>").unwrap();
            let paragraph = cell + xml[cell..end].find("<w:p").unwrap();
            let control = concat!(
                "<w:p><w:sdt><w:sdtContent>",
                "<w:r><w:t>before picture</w:t></w:r>",
                "<w:r><w:t>after picture</w:t></w:r>",
                "</w:sdtContent></w:sdt></w:p>",
            );
            xml.replace_range(paragraph..end, control);
            package.set_part(part, xml.into_bytes());
            let mut source = std::io::Cursor::new(Vec::new());
            package.write_to(&mut source).unwrap();
            let source = source.into_inner();
            (open_js_document(&source), source)
        }

        fn open_js_document(source: &[u8]) -> JsValue {
            JsValue::from(WasmDocument::from_bytes(source).unwrap())
        }

        fn assert_cell_picture(output: &[u8]) {
            let reopened = rdocx::Document::from_bytes(output).unwrap();
            let pictures = reopened.pictures().unwrap();
            assert_eq!(pictures.len(), 1);
            assert_eq!((pictures[0].width, pictures[0].height), (812_800, 406_400));
            assert_eq!(
                pictures[0].location.story().kind(),
                rdocx::StoryKind::TableCell
            );
        }

        let (document, source) = fixture();
        let method = |owner: &JsValue, name: &str| {
            Reflect::get(owner, &JsValue::from_str(name))
                .unwrap()
                .dyn_into::<Function>()
                .unwrap()
        };
        let paragraphs = Array::from(
            &method(&document, "storyParagraphs")
                .call0(&document)
                .unwrap(),
        );
        let named = |kind| {
            paragraphs
                .iter()
                .find(|paragraph| {
                    Reflect::get(paragraph, &JsValue::from_str("storyKind"))
                        .unwrap()
                        .as_string()
                        .as_deref()
                        == Some(kind)
                })
                .unwrap()
        };
        let empty = named("body");
        assert!(
            method(&empty, "atRun")
                .call1(&empty, &JsValue::from_f64(0.0))
                .is_ok()
        );
        assert!(
            method(&empty, "atRun")
                .call1(&empty, &JsValue::from_f64(1.0))
                .is_err()
        );
        let paragraph = named("table_cell");
        let at_run = method(&paragraph, "atRun");
        for bad in [
            JsValue::from_str("0"),
            JsValue::from_bool(false),
            JsValue::from_f64(f64::NAN),
            JsValue::from_f64(-1.0),
            JsValue::from_f64(0.5),
            JsValue::from_f64(3.0),
        ] {
            assert!(at_run.call1(&paragraph, &bad).is_err());
        }
        let position = at_run.call1(&paragraph, &JsValue::from_f64(1.0)).unwrap();
        assert!(
            WasmPictureOptions::new(JsValue::from_f64(0.0), JsValue::from_f64(406_400.0)).is_err()
        );
        let mut options =
            WasmPictureOptions::new(JsValue::from_f64(812_800.0), JsValue::from_f64(406_400.0))
                .unwrap();
        options.set_anchor(js_sys::JSON::parse(r#"{"horizontalFrame":"page","verticalFrame":"paragraph","horizontalOffset":-800,"verticalOffset":4000,"wrap":"through","distanceTop":200}"#).unwrap()).unwrap();
        options
            .set_crop(
                JsValue::from_f64(4000.0),
                JsValue::from_f64(0.0),
                JsValue::from_f64(5000.0),
                JsValue::from_f64(0.0),
            )
            .unwrap();
        let mut appearance = WasmPictureAppearance::new(Some(
            js_sys::JSON::parse(r#"{"rotation":5400000,"allowOverlap":false,"layoutInCell":true}"#)
                .unwrap(),
        ))
        .unwrap();
        let fill = WasmPictureFill::no_fill();
        let mut line = WasmPictureLine::new(JsValue::from_f64(0.0), None, None, None).unwrap();
        line.set_fill(&fill);
        appearance.set_fill(&fill);
        appearance.set_line(&line);
        appearance.set_outer_shadow(
            &WasmPictureOuterShadow::new(
                "283C50",
                Some(js_sys::JSON::parse(r#"{"blurRadius":15000,"distance":25400}"#).unwrap()),
            )
            .unwrap(),
        );

        let args = Array::new();
        args.push(&position);
        args.push(&Uint8Array::from(PNG_1_BY_1));
        args.push(&JsValue::from_str("styled.png"));
        args.push(&JsValue::from(options));
        let foreign = open_js_document(&source);
        let foreign_insert = method(&foreign, "insertPictureAt");
        assert!(foreign_insert.apply(&foreign, &args).is_err());
        let foreign_bytes =
            Uint8Array::new(&method(&foreign, "toDocxBytes").call0(&foreign).unwrap()).to_vec();
        assert_eq!(foreign_bytes, source);

        let insert = method(&document, "insertPictureAt");
        let output = || {
            Uint8Array::new(&method(&document, "toDocxBytes").call0(&document).unwrap()).to_vec()
        };
        let before = output();
        let original_options = args.get(3);
        let inline =
            WasmPictureOptions::new(JsValue::from_f64(812_800.0), JsValue::from_f64(406_400.0))
                .unwrap();
        args.set(3, JsValue::from(inline));
        let invalid_appearance = WasmPictureAppearance::new(Some(
            js_sys::JSON::parse(r#"{"allowOverlap":false}"#).unwrap(),
        ))
        .unwrap();
        args.push(&JsValue::from(invalid_appearance));
        let error = insert.apply(&document, &args).unwrap_err();
        assert!(error.as_string().is_some_and(|message| {
            message.contains("inline pictures cannot have anchor layout flags")
        }));
        assert_eq!(output(), before);
        args.pop();

        args.set(3, original_options);
        args.push(&JsValue::from(appearance));
        insert.apply(&document, &args).unwrap();
        args.pop();
        assert!(
            method(&document, "insertPictureAt")
                .apply(&document, &args)
                .is_err()
        );
        let bytes = output();
        assert_cell_picture(&bytes);
        let package = OpcPackage::from_reader(std::io::Cursor::new(bytes)).unwrap();
        let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap()).unwrap();
        for marker in [
            "rot=\"5400000\"",
            "allowOverlap=\"0\"",
            "layoutInCell=\"1\"",
            "relativeFrom=\"page\"",
            "relativeFrom=\"paragraph\"",
            "<wp:posOffset>-800</wp:posOffset>",
            "<wp:posOffset>4000</wp:posOffset>",
            "<wp:wrapThrough",
            "distT=\"200\"",
            "l=\"4000\"",
            "r=\"5000\"",
            "<a:outerShdw",
        ] {
            assert!(xml.contains(marker), "{marker}: {xml}");
        }
        let start = xml.find("<w:sdtContent>").unwrap();
        let end = xml.find("</w:sdtContent>").unwrap();
        let control = &xml[start..end];
        let before_picture = control.find("before picture").unwrap();
        let drawing = control.find("<w:drawing>").unwrap();
        let after_picture = control.find("after picture").unwrap();
        assert!(
            before_picture < drawing && drawing < after_picture,
            "{control}"
        );

        let fresh = Array::from(
            &method(&document, "storyParagraphs")
                .call0(&document)
                .unwrap(),
        );
        let fresh = fresh.get(0);
        let fresh_position = method(&fresh, "atRun")
            .call1(&fresh, &JsValue::from_f64(0.0))
            .unwrap();
        args.set(0, fresh_position);
        insert.apply(&document, &args).unwrap();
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
