//! PDF renderer for format-neutral OOXML layout output.
//!
//! Converts `LayoutResult` (positioned page frames with glyph runs, lines,
//! rectangles, and images) into a PDF document.

mod conformance;
mod font;
mod image;
pub mod raster;
mod structure;
mod writer;

use oxml_layout::{FontId, LayoutResult, Rect};

/// One field's logical value and authoring options.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PdfFormValue {
    /// A variable text field. A date format is passive metadata.
    Text {
        value: String,
        multiline: bool,
        date_format: Option<String>,
    },
    /// A two-state button.
    CheckBox { checked: bool },
    /// An unsigned signature field.
    Signature,
    /// A drop-down field with pairs of export values and visible labels.
    Choice {
        editable: bool,
        options: Vec<(String, String)>,
        selected: Option<String>,
    },
}

/// The part of one widget occurrence placed on one page.
#[derive(Debug, Clone, PartialEq)]
pub struct PdfFormWidget {
    /// Zero-based physical page index.
    pub page_index: usize,
    /// Rectangle in top-left page points.
    pub rect: Rect,
    /// Preferred layout font for editable text.
    pub font_id: Option<FontId>,
    /// Zero-based final paint leaf indices owned by this value or placeholder.
    pub value_leaf_indices: Vec<usize>,
    /// Original page paint leaf index and whether the caret follows that leaf.
    pub reading_order_anchor: Option<(usize, bool)>,
}

/// One logical AcroForm field and its physical occurrences.
#[derive(Debug, Clone, PartialEq)]
pub struct PdfFormField {
    pub name: String,
    pub tooltip: Option<String>,
    pub value: PdfFormValue,
    /// Each complete occurrence contains its page fragments.
    pub occurrences: Vec<Vec<PdfFormWidget>>,
}

pub use image::{ImageDrawClass, classify_image_draw, classify_image_draw_with_fonts};

pub use conformance::{PdfConformance, PdfError, PdfOptions};
pub use raster::{RasterError, RasterFormat, RasterOptions, RasterOutput, RgbPage};

/// Render a laid-out document to PDF bytes.
///
/// The `LayoutResult` must contain all pages, fonts, metadata, and outlines
/// produced by a format-specific layout engine. If a contributing font cannot
/// be prepared, this legacy operation returns an empty vector without a partial
/// PDF. Use [`render_to_pdf_checked`] to receive the actual preparation error.
pub fn render_to_pdf(layout: &LayoutResult) -> Vec<u8> {
    writer::write_pdf(layout)
}

/// Render PDF bytes after preparing every contributing font exactly once.
///
/// A missing or unembeddable selected instance returns an error before output.
/// This normal PDF operation does not impose archival action or paint rules.
pub fn render_to_pdf_checked(layout: &LayoutResult) -> Result<Vec<u8>, PdfError> {
    let prepared_fonts = font::prepare_fonts(layout)?;
    Ok(writer::write_pdf_impl(layout, None, prepared_fonts, None))
}

/// Render a laid-out document to one explicitly selected archival PDF profile.
///
/// The complete layout is validated before the writer allocates output bytes.
pub fn render_to_pdf_with_options(
    layout: &LayoutResult,
    options: PdfOptions,
) -> Result<Vec<u8>, PdfError> {
    let prepared_fonts = conformance::preflight(layout)?;
    Ok(writer::write_pdf_impl(
        layout,
        Some(options.profile),
        prepared_fonts,
        None,
    ))
}

/// Render editable widgets over their layout rectangles. An empty field slice
/// produces the ordinary output for the selected profile.
pub fn render_to_pdf_with_form_fields(
    layout: &LayoutResult,
    fields: &[PdfFormField],
    profile: Option<PdfConformance>,
) -> Result<Vec<u8>, PdfError> {
    if fields.is_empty() {
        return match profile {
            Some(profile) => render_to_pdf_with_options(layout, PdfOptions::new(profile)),
            None => render_to_pdf_checked(layout),
        };
    }
    let (filtered, form) = writer::PreparedForm::new(layout, fields)?;
    let prepared = if profile.is_some() {
        conformance::preflight(&filtered)?
    } else {
        font::prepare_fonts(&filtered)?
    };
    Ok(writer::write_pdf_impl(
        &filtered,
        profile,
        prepared,
        Some(form),
    ))
}

/// Render a single page to PNG bytes.
///
/// # Arguments
/// * `layout` - The format-neutral layout result to rasterise
/// * `page_index` - 0-based page index
/// * `dpi` - Resolution (72 = 1:1, 150 = standard, 300 = high quality)
pub fn render_page_to_png(layout: &LayoutResult, page_index: usize, dpi: f64) -> Option<Vec<u8>> {
    raster::render_page_to_png(layout, page_index, dpi)
}

/// Render a single page to packed RGB888 pixels without PNG encoding.
///
/// Same pixels as [`render_page_to_png`] decoded to RGB for the same layout,
/// page and DPI, skipping PNG encoding and decoding. Returns `None` for
/// out-of-range page indexes, non-finite or non-positive DPI or page
/// dimensions, or pixel counts exceeding 64 megapixels.
pub fn render_page_to_rgb(layout: &LayoutResult, page_index: usize, dpi: f64) -> Option<RgbPage> {
    raster::render_page_to_rgb(layout, page_index, dpi)
}

/// Render all pages to PNG bytes.
pub fn render_all_pages(layout: &LayoutResult, dpi: f64) -> Vec<Vec<u8>> {
    raster::render_all_pages(layout, dpi)
}

/// Render selected zero-based pages to the requested raster image format.
///
/// Page selections preserve caller order. Empty selections, duplicate pages,
/// out-of-range pages, invalid DPI, and invalid format options are rejected
/// before any output is encoded.
pub fn render_pages(
    layout: &LayoutResult,
    page_indices: &[usize],
    options: RasterOptions,
) -> Result<RasterOutput, RasterError> {
    raster::render_pages(layout, page_indices, options)
}

/// Requested stack for the one optional worker of a two-job window.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
const WORKER_STACK_BYTES: usize = 2 * 1024 * 1024;

/// Whether a qualified pair of independent pure jobs may use one worker.
///
/// The window is at most one caller job and one worker job, with at most one
/// later result held until the earlier job's original serial consumer ends.
/// Feature off, every wasm32 build and a host reporting at most one available
/// thread keep the complete ordinary sequential route.
pub(crate) fn two_job_window() -> bool {
    #[cfg(test)]
    if fx305_probe().is_some_and(|probe| probe.force_sequential) {
        return false;
    }
    #[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
    {
        std::thread::available_parallelism().is_ok_and(|threads| threads.get() > 1)
    }
    #[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
    {
        false
    }
}

/// The builder for the one worker of a pair, or `None` to decline creation
/// before either job starts.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
fn worker_builder() -> Option<std::thread::Builder> {
    #[cfg(test)]
    if fx305_probe().is_some_and(|probe| probe.fail_spawn) {
        return None;
    }
    Some(std::thread::Builder::new().stack_size(WORKER_STACK_BYTES))
}

/// F-X305 test probe. Observes actual job starts and completions, the thread
/// that completed each job, results held before their serial consumer and
/// their source-defined buffer capacities. Installed on one test thread and
/// copied into its worker only.
#[cfg(test)]
#[derive(Default)]
pub(crate) struct Fx305Probe {
    /// Make the optional window decline, as a feature-off build does.
    pub(crate) force_sequential: bool,
    /// Make worker creation fail before either job of a pair starts.
    #[cfg_attr(
        not(all(feature = "parallel", not(target_arch = "wasm32"))),
        allow(dead_code)
    )]
    pub(crate) fail_spawn: bool,
    /// Make each worker wait until its caller partner job has started.
    #[cfg_attr(
        not(all(feature = "parallel", not(target_arch = "wasm32"))),
        allow(dead_code)
    )]
    pub(crate) partner_gate: bool,
    /// Caller-run jobs that wait until their worker partner has completed.
    pub(crate) stall: Vec<(&'static str, usize)>,
    /// Panic after this job's real work completes.
    pub(crate) panic_job: Vec<(&'static str, usize)>,
    /// Panic at the end of this job's original serial consumer.
    pub(crate) panic_consumer: Vec<(&'static str, usize)>,
    pub(crate) state: std::sync::Mutex<Fx305State>,
    changed: std::sync::Condvar,
}

#[cfg(test)]
#[derive(Default, Debug)]
pub(crate) struct Fx305State {
    pub(crate) active: usize,
    pub(crate) max_active: usize,
    pub(crate) started: Vec<(&'static str, usize)>,
    /// Stage, ordinal and whether the job completed on the worker.
    pub(crate) completed: Vec<(&'static str, usize, bool)>,
    pub(crate) consumed: Vec<(&'static str, usize)>,
    /// Completed worker results not yet consumed: stage, ordinal, result
    /// capacity bytes and the pair that produced it.
    pub(crate) held: Vec<(&'static str, usize, usize, usize)>,
    pub(crate) max_held: usize,
    /// Largest sum of held worker result capacities at any instant.
    pub(crate) max_held_bytes: usize,
    /// Most held results from another pair seen when any job started.
    pub(crate) max_held_at_start: usize,
    /// Every completed result not yet consumed, caller or worker.
    pub(crate) live: Vec<(&'static str, usize, usize)>,
    /// Per stage, the most live results and the most live bytes at once.
    pub(crate) max_live: std::collections::BTreeMap<&'static str, (usize, usize)>,
    /// Stage, ordinal, worker flag and the job's result capacity in bytes.
    pub(crate) capacities: Vec<(&'static str, usize, bool, usize)>,
    /// Stage, ordinal and a dropped temporary buffer's capacity in bytes.
    pub(crate) workspace: Vec<(&'static str, usize, usize)>,
    /// Started job count observed while each stalled job waited.
    pub(crate) started_during_stall: Vec<usize>,
    /// Workers spawned so far. A worker's pair is its spawn number.
    pub(crate) pairs: usize,
    /// Caller-thread job starts so far.
    pub(crate) caller_starts: usize,
    /// Workers whose partner gate timed out before the caller job started.
    pub(crate) gate_timeouts: usize,
}

#[cfg(test)]
impl Fx305State {
    fn update_live(&mut self, stage: &'static str) {
        let (jobs, bytes) = self
            .live
            .iter()
            .filter(|(live, _, _)| *live == stage)
            .fold((0, 0), |(jobs, total), (_, _, bytes)| {
                (jobs + 1, total + bytes)
            });
        let peak = self.max_live.entry(stage).or_default();
        *peak = (peak.0.max(jobs), peak.1.max(bytes));
    }
}

/// The installed probe and, on a worker, the pair it belongs to.
#[cfg(test)]
type Fx305Slot = Option<(std::sync::Arc<Fx305Probe>, Option<usize>)>;

#[cfg(test)]
thread_local! {
    static FX305_PROBE: std::cell::RefCell<Fx305Slot> = const { std::cell::RefCell::new(None) };
}

/// Restores the previous thread probe on drop.
#[cfg(test)]
pub(crate) struct Fx305Installed(Fx305Slot);

#[cfg(test)]
impl Drop for Fx305Installed {
    fn drop(&mut self) {
        let previous = self.0.take();
        FX305_PROBE.with(|slot| *slot.borrow_mut() = previous);
    }
}

#[cfg(test)]
fn fx305_replace(next: Fx305Slot) -> Fx305Installed {
    Fx305Installed(FX305_PROBE.with(|slot| std::mem::replace(&mut *slot.borrow_mut(), next)))
}

/// Install a probe on a test thread.
#[cfg(test)]
pub(crate) fn fx305_install(probe: Option<std::sync::Arc<Fx305Probe>>) -> Fx305Installed {
    fx305_replace(probe.map(|probe| (probe, None)))
}

#[cfg(test)]
pub(crate) fn fx305_probe() -> Option<std::sync::Arc<Fx305Probe>> {
    FX305_PROBE.with(|slot| slot.borrow().as_ref().map(|(probe, _)| probe.clone()))
}

/// On the caller, before a worker is spawned: the probe, the new pair number
/// and the caller job starts seen so far.
#[cfg(all(test, feature = "parallel", not(target_arch = "wasm32")))]
pub(crate) fn fx305_pair_probe() -> Option<(std::sync::Arc<Fx305Probe>, usize, usize)> {
    let probe = fx305_probe()?;
    let (pair, caller_starts) = {
        let mut state = probe.state.lock().unwrap();
        state.pairs += 1;
        (state.pairs, state.caller_starts)
    };
    Some((probe, pair, caller_starts))
}

/// On the worker: install the probe for its pair and, when gated, wait until
/// the caller partner job has started.
#[cfg(all(test, feature = "parallel", not(target_arch = "wasm32")))]
pub(crate) fn fx305_install_worker(
    pair: Option<(std::sync::Arc<Fx305Probe>, usize, usize)>,
) -> Fx305Installed {
    let Some((probe, pair, caller_starts)) = pair else {
        return fx305_replace(None);
    };
    if probe.partner_gate {
        let state = probe.state.lock().unwrap();
        let (mut state, timeout) = probe
            .changed
            .wait_timeout_while(state, std::time::Duration::from_secs(3), |state| {
                state.caller_starts <= caller_starts
            })
            .unwrap();
        if timeout.timed_out() {
            state.gate_timeouts += 1;
        }
    }
    fx305_replace(Some((probe, Some(pair))))
}

#[cfg(test)]
fn fx305_current() -> Fx305Slot {
    FX305_PROBE.with(|slot| slot.borrow().clone())
}

/// One real job, from its start to the end of its computation.
#[cfg(test)]
pub(crate) struct Fx305Job(
    Option<(
        std::sync::Arc<Fx305Probe>,
        Option<usize>,
        &'static str,
        usize,
    )>,
);

#[cfg(test)]
pub(crate) fn fx305_job(stage: &'static str, ordinal: usize) -> Fx305Job {
    let Some((probe, pair)) = fx305_current() else {
        return Fx305Job(None);
    };
    {
        let mut state = probe.state.lock().unwrap();
        state.active += 1;
        state.max_active = state.max_active.max(state.active);
        // A caller job belongs to the latest spawned pair, if any. Only a
        // result held from another pair counts against the window.
        let own_pair = pair.unwrap_or(state.pairs);
        let foreign = state
            .held
            .iter()
            .filter(|(_, _, _, held_pair)| *held_pair != own_pair)
            .count();
        state.max_held_at_start = state.max_held_at_start.max(foreign);
        state.started.push((stage, ordinal));
        if pair.is_none() {
            state.caller_starts += 1;
        }
    }
    probe.changed.notify_all();
    if pair.is_none() && probe.stall.contains(&(stage, ordinal)) {
        let state = probe.state.lock().unwrap();
        let (mut state, _) = probe
            .changed
            .wait_timeout_while(state, std::time::Duration::from_secs(3), |state| {
                // The partner's result stays held until this job is consumed.
                !state.held.iter().any(|(held, ..)| *held == stage)
            })
            .unwrap();
        let started = state.started.len();
        state.started_during_stall.push(started);
    }
    Fx305Job(Some((probe, pair, stage, ordinal)))
}

#[cfg(test)]
impl Fx305Job {
    /// Record that the job's real work completed with a result whose
    /// source-defined buffer capacities total `bytes`.
    pub(crate) fn done(&self, bytes: usize) {
        let Some((probe, pair, stage, ordinal)) = &self.0 else {
            return;
        };
        {
            let mut state = probe.state.lock().unwrap();
            state.completed.push((stage, *ordinal, pair.is_some()));
            state
                .capacities
                .push((stage, *ordinal, pair.is_some(), bytes));
            state.live.push((stage, *ordinal, bytes));
            state.update_live(stage);
            if let Some(pair) = pair {
                state.held.push((stage, *ordinal, bytes, *pair));
                state.max_held = state.max_held.max(state.held.len());
                let held_bytes = state.held.iter().map(|(_, _, bytes, _)| bytes).sum();
                state.max_held_bytes = state.max_held_bytes.max(held_bytes);
            }
        }
        probe.changed.notify_all();
        if probe.panic_job.contains(&(stage, *ordinal)) {
            panic!("fx305 injected job panic {stage} {ordinal}");
        }
    }

    /// Record a temporary buffer that the job drops before it returns.
    pub(crate) fn workspace(&self, bytes: usize) {
        if let Some((probe, _, stage, ordinal)) = &self.0 {
            let mut state = probe.state.lock().unwrap();
            state.workspace.push((stage, *ordinal, bytes));
        }
    }
}

#[cfg(test)]
impl Drop for Fx305Job {
    fn drop(&mut self) {
        if let Some((probe, ..)) = &self.0 {
            probe.state.lock().unwrap().active -= 1;
        }
    }
}

/// Record the end of a job's original serial consumer.
#[cfg(test)]
pub(crate) fn fx305_consumed(stage: &'static str, ordinal: usize) {
    let Some((probe, _)) = fx305_current() else {
        return;
    };
    {
        let mut state = probe.state.lock().unwrap();
        state.consumed.push((stage, ordinal));
        if let Some(position) = state
            .held
            .iter()
            .position(|(held, held_ordinal, ..)| (*held, *held_ordinal) == (stage, ordinal))
        {
            state.held.remove(position);
        }
        if let Some(position) = state
            .live
            .iter()
            .position(|(live, live_ordinal, _)| (*live, *live_ordinal) == (stage, ordinal))
        {
            state.live.remove(position);
            state.update_live(stage);
        }
    }
    if probe.panic_consumer.contains(&(stage, ordinal)) {
        panic!("fx305 injected consumer panic {stage} {ordinal}");
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeSet;

    use oxml_layout::{
        Color, DocumentMetadata, DocumentStructure, FontId, GlyphRun, LayoutResult, MediaId,
        OutlineEntry, PageFrame, Paint, Point, PositionedElement, Rect, StructureId, StructureNode,
        StructureRole, Transform,
    };

    fn layout_with(elements: Vec<PositionedElement>) -> LayoutResult {
        LayoutResult::new(
            vec![PageFrame::new(1, 612.0, 792.0, elements).into()],
            vec![],
            None,
            vec![],
        )
    }

    #[test]
    fn fx195_pdf_font_failure_returns_no_partial_legacy_bytes() {
        let mut fonts = oxml_layout::FontManager::new_deterministic().unwrap();
        let mut runs = Vec::new();
        for bold in [false, true] {
            let id = fonts.resolve_font(Some("Carlito"), bold, false).unwrap();
            let shaped = fonts.shape_text(id, "A", 12.0).unwrap();
            assert_eq!(shaped.glyph_ids.len(), 1);
            assert!(shaped.width > 0.0);
            runs.push(PositionedElement::Text(GlyphRun {
                origin: Point { x: 20.0, y: 30.0 },
                font_id: id,
                font_size: 12.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text: "A".into(),
                source: None,
                color: Color::BLACK,
                bold,
                italic: false,
                field_kind: None,
                field_source: None,
                tab_aligned: None,
                horizontal_scale: None,
                note: None,
                note_reference_source: None,
            }));
        }
        let valid_fonts = fonts.all_font_data();
        assert_eq!(valid_fonts.len(), 2);
        let valid = LayoutResult::new(
            vec![PageFrame::new(1, 100.0, 100.0, runs.clone()).into()],
            valid_fonts.clone(),
            None,
            vec![],
        );
        let valid_pdf = render_to_pdf(&valid);
        assert!(valid_pdf.starts_with(b"%PDF"));
        assert_eq!(render_to_pdf_checked(&valid).unwrap(), valid_pdf);
        let mut failures = Vec::new();
        let missing = LayoutResult::new(valid.pages.clone(), vec![], None, vec![]);
        assert!(matches!(
            render_to_pdf_checked(&missing),
            Err(PdfError::MissingEmbeddedFont { .. })
        ));
        if !render_to_pdf(&missing).is_empty() {
            failures.push("missing contributing font");
        }
        let mut corrupt_fonts = valid_fonts.clone();
        corrupt_fonts[0].data = std::sync::Arc::from([0u8, 1, 2, 3]);
        let corrupt = LayoutResult::new(valid.pages.clone(), corrupt_fonts, None, vec![]);
        assert!(matches!(
            render_to_pdf_checked(&corrupt),
            Err(PdfError::MissingEmbeddedFont { .. })
        ));
        if !render_to_pdf(&corrupt).is_empty() {
            failures.push("corrupt plus valid contributing font");
        }
        let mut wrong_face_fonts = valid_fonts.clone();
        wrong_face_fonts[1].face_index = u32::MAX;
        let wrong_face = LayoutResult::new(valid.pages.clone(), wrong_face_fonts, None, vec![]);
        assert!(matches!(
            render_to_pdf_checked(&wrong_face),
            Err(PdfError::MissingEmbeddedFont { .. })
        ));
        if !render_to_pdf(&wrong_face).is_empty() {
            failures.push("invalid selected collection face");
        }
        // An unused invalid face is not a contributing-font failure and cannot
        // change otherwise valid output or force loading/subsetting that face.
        let mut unused_fonts = valid_fonts.clone();
        let mut unused = valid_fonts[0].clone();
        unused.id = FontId(999);
        unused.data = std::sync::Arc::from([0u8, 1, 2, 3]);
        unused_fonts.push(unused);
        let with_unused = LayoutResult::new(valid.pages.clone(), unused_fonts, None, vec![]);
        assert_eq!(render_to_pdf(&with_unused), valid_pdf);
        assert_eq!(render_to_pdf_checked(&with_unused).unwrap(), valid_pdf);
        for (actual, original) in valid.fonts.iter().zip(valid_fonts.iter()) {
            assert_eq!(actual.data.as_ref(), original.data.as_ref());
            assert!(std::sync::Arc::ptr_eq(&actual.data, &original.data));
        }
        assert!(failures.is_empty(), "partial PDF output for {failures:?}");
    }

    #[test]
    fn render_empty_layout() {
        let pdf = render_to_pdf(&layout_with(vec![]));
        assert!(pdf.starts_with(b"%PDF"));
        assert!(String::from_utf8_lossy(&pdf).contains("%%EOF"));
    }

    #[test]
    fn render_with_lines_and_rects() {
        let elements = vec![
            PositionedElement::Line {
                start: Point { x: 72.0, y: 72.0 },
                end: Point { x: 540.0, y: 72.0 },
                width: 1.0,
                color: Color::BLACK,
                dash_pattern: None,
            },
            PositionedElement::FilledRect {
                rect: Rect {
                    x: 72.0,
                    y: 100.0,
                    width: 468.0,
                    height: 20.0,
                },
                color: Color {
                    r: 0.9,
                    g: 0.9,
                    b: 0.9,
                    a: 1.0,
                },
            },
        ];
        let pdf = render_to_pdf(&layout_with(elements));
        assert!(pdf.starts_with(b"%PDF"));
        assert!(pdf.len() > 100);
    }

    #[test]
    fn tagging_preserves_visible_pdf_and_raster_output() {
        let leaf = PositionedElement::FilledRect {
            rect: Rect {
                x: 72.0,
                y: 100.0,
                width: 120.0,
                height: 30.0,
            },
            color: Color {
                r: 0.25,
                g: 0.5,
                b: 0.75,
                a: 1.0,
            },
        };
        let plain = layout_with(vec![leaf.clone()]);
        let document = StructureId::new(1).expect("non-zero document id");
        let paragraph = StructureId::new(2).expect("non-zero paragraph id");
        let mut tagged = layout_with(vec![PositionedElement::MarkedContent {
            structure: Some(paragraph),
            children: vec![leaf],
        }]);
        tagged.structure = Some(DocumentStructure {
            root: document,
            nodes: vec![
                StructureNode {
                    id: document,
                    role: StructureRole::Document,
                    children: vec![paragraph],
                    alternate_text: None,
                },
                StructureNode {
                    id: paragraph,
                    role: StructureRole::Paragraph,
                    children: Vec::new(),
                    alternate_text: None,
                },
            ],
        });

        assert_eq!(
            render_page_to_png(&plain, 0, 144.0),
            render_page_to_png(&tagged, 0, 144.0)
        );
        assert_ne!(render_to_pdf(&plain), render_to_pdf(&tagged));
    }

    #[test]
    fn render_with_metadata() {
        let layout = LayoutResult::new(
            vec![PageFrame::new(1, 612.0, 792.0, vec![]).into()],
            vec![],
            Some(DocumentMetadata {
                title: Some("Test Title".to_owned()),
                author: Some("Test Author".to_owned()),
                subject: None,
                keywords: None,
                creator: Some("oxml-pdf".to_owned()),
            }),
            vec![],
        );
        let pdf = render_to_pdf(&layout);
        let pdf = String::from_utf8_lossy(&pdf);
        assert!(pdf.contains("Test Title"));
        assert!(pdf.contains("Test Author"));
    }

    #[test]
    fn render_with_link_annotation() {
        let layout = layout_with(vec![PositionedElement::LinkAnnotation {
            rect: Rect {
                x: 72.0,
                y: 100.0,
                width: 100.0,
                height: 15.0,
            },
            url: "https://example.com".to_owned(),
        }]);
        let pdf = render_to_pdf(&layout);
        let pdf = String::from_utf8_lossy(&pdf);
        assert!(pdf.contains("example.com"));
    }

    #[test]
    fn render_with_outlines() {
        let layout = LayoutResult::new(
            vec![PageFrame::new(1, 612.0, 792.0, vec![]).into()],
            vec![],
            None,
            vec![
                OutlineEntry {
                    title: "Chapter 1".to_owned(),
                    level: 1,
                    page_index: 0,
                    y_position: 72.0,
                },
                OutlineEntry {
                    title: "Section 1.1".to_owned(),
                    level: 2,
                    page_index: 0,
                    y_position: 200.0,
                },
            ],
        );
        let pdf = render_to_pdf(&layout);
        let pdf = String::from_utf8_lossy(&pdf);
        assert!(pdf.contains("Chapter 1"));
        assert!(pdf.contains("Section 1.1"));
    }

    #[test]
    fn pdfa_profiles_emit_matching_xmp_and_output_intent() {
        for (profile, part) in [(PdfConformance::PdfA2b, "2"), (PdfConformance::PdfA3b, "3")] {
            let pdf = render_to_pdf_with_options(&layout_with(vec![]), PdfOptions { profile })
                .expect("render conforming archival PDF");
            let text = String::from_utf8_lossy(&pdf);
            assert!(text.contains(&format!("<pdfaid:part>{part}</pdfaid:part>")));
            assert!(text.contains("<pdfaid:conformance>B</pdfaid:conformance>"));
            assert!(text.contains("/Type /Metadata"));
            assert!(text.contains("/Type /OutputIntent"));
            assert!(text.contains("/S /GTS_PDFA1"));
            assert!(text.contains("/OutputConditionIdentifier (sRGB2014)"));
        }
    }

    #[test]
    fn pdfa_rejects_prohibited_or_incomplete_features_before_output() {
        let missing_font = layout_with(vec![PositionedElement::Text(GlyphRun {
            origin: Point { x: 10.0, y: 10.0 },
            font_id: FontId(91),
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
        })]);
        assert_eq!(
            render_to_pdf_with_options(&missing_font, PdfOptions::new(PdfConformance::PdfA2b)),
            Err(PdfError::MissingEmbeddedFont { font_id: 91 })
        );

        let forbidden_action = layout_with(vec![PositionedElement::LinkAnnotation {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            url: "javascript:alert(1)".to_owned(),
        }]);
        assert!(matches!(
            render_to_pdf_with_options(&forbidden_action, PdfOptions::new(PdfConformance::PdfA2b)),
            Err(PdfError::ForbiddenAction { .. })
        ));

        let unsupported_color = layout_with(vec![PositionedElement::FilledRect {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            color: Color {
                r: f64::NAN,
                ..Color::BLACK
            },
        }]);
        assert_eq!(
            render_to_pdf_with_options(&unsupported_color, PdfOptions::new(PdfConformance::PdfA2b)),
            Err(PdfError::UnsupportedColor)
        );

        let root = StructureId::new(1).unwrap();
        let paragraph = StructureId::new(2).unwrap();
        let mut invalid_structure = layout_with(vec![PositionedElement::MarkedContent {
            structure: Some(paragraph),
            children: vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 10.0,
                    height: 10.0,
                },
                color: Color::BLACK,
            }],
        }]);
        invalid_structure.structure = Some(DocumentStructure {
            root,
            nodes: vec![StructureNode {
                id: root,
                role: StructureRole::Document,
                children: vec![paragraph],
                alternate_text: None,
            }],
        });
        assert_eq!(
            render_to_pdf_with_options(&invalid_structure, PdfOptions::new(PdfConformance::PdfA3b)),
            Err(PdfError::InvalidStructure)
        );

        let mut tile_layout = layout_with(Vec::new());
        std::sync::Arc::make_mut(&mut tile_layout.pages[0]).background = Some(Paint::Tile {
            image: MediaId(1),
            tile: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            transform: Transform::IDENTITY,
        });
        assert_eq!(
            render_to_pdf_with_options(&tile_layout, PdfOptions::new(PdfConformance::PdfA2b)),
            Err(PdfError::UnsupportedPaint { paint: "tile" })
        );
    }

    #[test]
    fn pdfa_link_annotations_set_the_print_flag() {
        let layout = layout_with(vec![PositionedElement::LinkAnnotation {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 10.0,
                height: 10.0,
            },
            url: "https://example.com".to_owned(),
        }]);
        let ordinary = String::from_utf8_lossy(&render_to_pdf(&layout)).into_owned();
        assert!(!ordinary.contains("/F 4"), "{ordinary}");
        for profile in [PdfConformance::PdfA2b, PdfConformance::PdfA3b] {
            let archival = render_to_pdf_with_options(&layout, PdfOptions::new(profile)).unwrap();
            let archival = String::from_utf8_lossy(&archival);
            assert!(archival.contains("/F 4"), "{archival}");
        }
    }

    #[test]
    fn ordinary_pdf_api_remains_byte_identical() {
        let pdf = render_to_pdf(&layout_with(vec![PositionedElement::FilledRect {
            rect: Rect {
                x: 12.0,
                y: 24.0,
                width: 36.0,
                height: 48.0,
            },
            color: Color {
                r: 0.25,
                g: 0.5,
                b: 0.75,
                a: 1.0,
            },
        }]));
        let digest = pdf.iter().fold(0xcbf29ce484222325_u64, |hash, byte| {
            hash.wrapping_mul(0x100000001b3) ^ u64::from(*byte)
        });
        assert_eq!(digest, 13_222_022_444_707_008_020);
    }

    #[test]
    fn pdfa_retains_tagged_structure_tree() {
        let root = StructureId::new(1).unwrap();
        let heading = StructureId::new(2).unwrap();
        let list = StructureId::new(3).unwrap();
        let item = StructureId::new(4).unwrap();
        let paragraph = StructureId::new(5).unwrap();
        let table = StructureId::new(6).unwrap();
        let row = StructureId::new(7).unwrap();
        let header = StructureId::new(8).unwrap();
        let cell = StructureId::new(9).unwrap();
        let figure = StructureId::new(10).unwrap();
        let mark = |structure| PositionedElement::MarkedContent {
            structure: Some(structure),
            children: vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 1.0,
                    y: 1.0,
                    width: 1.0,
                    height: 1.0,
                },
                color: Color::BLACK,
            }],
        };
        let mut layout = layout_with(vec![
            mark(heading),
            mark(paragraph),
            mark(header),
            mark(cell),
            mark(figure),
        ]);
        layout.structure = Some(DocumentStructure {
            root,
            nodes: vec![
                StructureNode {
                    id: root,
                    role: StructureRole::Document,
                    children: vec![heading, list, table, figure],
                    alternate_text: None,
                },
                StructureNode {
                    id: heading,
                    role: StructureRole::Heading(1),
                    children: vec![],
                    alternate_text: None,
                },
                StructureNode {
                    id: list,
                    role: StructureRole::List,
                    children: vec![item],
                    alternate_text: None,
                },
                StructureNode {
                    id: item,
                    role: StructureRole::ListItem,
                    children: vec![paragraph],
                    alternate_text: None,
                },
                StructureNode {
                    id: paragraph,
                    role: StructureRole::Paragraph,
                    children: vec![],
                    alternate_text: None,
                },
                StructureNode {
                    id: table,
                    role: StructureRole::Table,
                    children: vec![row],
                    alternate_text: None,
                },
                StructureNode {
                    id: row,
                    role: StructureRole::TableRow,
                    children: vec![header, cell],
                    alternate_text: None,
                },
                StructureNode {
                    id: header,
                    role: StructureRole::TableHeaderCell,
                    children: vec![],
                    alternate_text: None,
                },
                StructureNode {
                    id: cell,
                    role: StructureRole::TableCell,
                    children: vec![],
                    alternate_text: None,
                },
                StructureNode {
                    id: figure,
                    role: StructureRole::Figure,
                    children: vec![],
                    alternate_text: Some("Quarterly revenue".to_owned()),
                },
            ],
        });
        for profile in [PdfConformance::PdfA2b, PdfConformance::PdfA3b] {
            let pdf = render_to_pdf_with_options(&layout, PdfOptions::new(profile)).unwrap();
            let text = String::from_utf8_lossy(&pdf);
            for marker in [
                "/StructTreeRoot",
                "/S /H1",
                "/S /L",
                "/S /LI",
                "/S /Table",
                "/S /TH",
                "/S /TD",
                "Quarterly revenue",
            ] {
                assert!(text.contains(marker), "missing {marker}: {text}");
            }
            assert!(text.contains("pdfuaid:part"), "{text}");
        }
    }

    // ── F-X305 fixtures and cross-stage controls ─────────────────────

    /// Whether this build and host may use the optional two-job window.
    pub(crate) fn fx305_expect_parallel() -> bool {
        cfg!(all(feature = "parallel", not(target_arch = "wasm32")))
            && std::thread::available_parallelism().is_ok_and(|threads| threads.get() > 1)
    }

    /// Run `f` with an installed probe and return its value and observations.
    pub(crate) fn fx305_run<T>(
        probe: Fx305Probe,
        f: impl FnOnce() -> T,
    ) -> (T, std::sync::Arc<Fx305Probe>) {
        let probe = std::sync::Arc::new(probe);
        let installed = fx305_install(Some(probe.clone()));
        let value = f();
        drop(installed);
        (value, probe)
    }

    /// Run `f` with an installed probe and return its panic message, if any.
    pub(crate) fn fx305_panic<T>(
        probe: Fx305Probe,
        f: impl FnOnce() -> T,
    ) -> (Option<String>, std::sync::Arc<Fx305Probe>) {
        let probe = std::sync::Arc::new(probe);
        let installed = fx305_install(Some(probe.clone()));
        let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(f));
        drop(installed);
        let message = outcome.err().map(|payload| {
            payload
                .downcast_ref::<String>()
                .cloned()
                .or_else(|| {
                    payload
                        .downcast_ref::<&str>()
                        .map(|text| (*text).to_owned())
                })
                .unwrap_or_default()
        });
        (message, probe)
    }

    /// Retain exact bytes for cross-build feature-on/feature-off comparison.
    pub(crate) fn fx305_dump(name: &str, bytes: &[u8]) {
        if let Some(dir) = std::env::var_os("FX305_DUMP_DIR") {
            let dir = std::path::PathBuf::from(dir);
            std::fs::create_dir_all(&dir).unwrap();
            std::fs::write(dir.join(name), bytes).unwrap();
        }
    }

    fn fx305_png_chunk(png: &mut Vec<u8>, kind: &[u8; 4], body: &[u8]) {
        png.extend_from_slice(&(body.len() as u32).to_be_bytes());
        png.extend_from_slice(kind);
        png.extend_from_slice(body);
        // The decoder does not check CRCs. A fixed value keeps the fixture small.
        png.extend_from_slice(&[0, 0, 0, 0]);
    }

    /// An RGBA PNG whose pixels depend on `seed`, so two images differ.
    pub(crate) fn fx305_rgba_png(width: u32, height: u32, seed: u8) -> Vec<u8> {
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&width.to_be_bytes());
        ihdr.extend_from_slice(&height.to_be_bytes());
        ihdr.extend_from_slice(&[8, 6, 0, 0, 0]);
        let mut raw = Vec::new();
        for y in 0..height {
            raw.push(0);
            for x in 0..width {
                let base = seed.wrapping_add((x * 37 + y * 11) as u8);
                raw.extend_from_slice(&[
                    base,
                    base.wrapping_mul(3),
                    255 - base,
                    64 + (x as u8 % 128),
                ]);
            }
        }
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        fx305_png_chunk(&mut png, b"IHDR", &ihdr);
        fx305_png_chunk(
            &mut png,
            b"IDAT",
            &miniz_oxide::deflate::compress_to_vec_zlib(&raw, 6),
        );
        fx305_png_chunk(&mut png, b"IEND", &[]);
        png
    }

    /// A sniffed PNG whose compressed data cannot be decoded.
    pub(crate) fn fx305_broken_png() -> Vec<u8> {
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&4_u32.to_be_bytes());
        ihdr.extend_from_slice(&4_u32.to_be_bytes());
        ihdr.extend_from_slice(&[8, 6, 0, 0, 0]);
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        fx305_png_chunk(&mut png, b"IHDR", &ihdr);
        fx305_png_chunk(&mut png, b"IDAT", b"not zlib data at all");
        fx305_png_chunk(&mut png, b"IEND", &[]);
        png
    }

    pub(crate) fn fx305_jpeg(seed: u8) -> Vec<u8> {
        let mut rgb = Vec::new();
        for index in 0..(16 * 8) {
            let value = seed.wrapping_add((index as u8).wrapping_mul(7));
            rgb.extend_from_slice(&[value, 255 - value, value / 2]);
        }
        let mut jpeg = Vec::new();
        jpeg_encoder::Encoder::new(&mut jpeg, 85)
            .encode(&rgb, 16, 8, jpeg_encoder::ColorType::Rgb)
            .unwrap();
        jpeg
    }

    pub(crate) fn fx305_image(x: f64, data: Vec<u8>, content_type: &str) -> PositionedElement {
        PositionedElement::Image {
            rect: Rect {
                x,
                y: 40.0,
                width: 30.0,
                height: 20.0,
            },
            media_id: MediaId::from_bytes(&data),
            data: data.into(),
            content_type: content_type.to_owned(),
        }
    }

    pub(crate) fn fx305_text(
        fonts: &oxml_layout::FontManager,
        font_id: FontId,
        text: &str,
        y: f64,
    ) -> PositionedElement {
        let shaped = fonts.shape_text(font_id, text, 10.0).unwrap();
        PositionedElement::Text(GlyphRun {
            origin: Point { x: 8.0, y },
            font_id,
            font_size: 10.0,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            text: text.into(),
            source: None,
            color: Color::BLACK,
            bold: false,
            italic: false,
            field_kind: None,
            field_source: None,
            tab_aligned: None,
            horizontal_scale: None,
            note: None,
            note_reference_source: None,
        })
    }

    /// Four real pages: three direct pages and one nested/tagged/gradient page.
    ///
    /// Three fonts contribute, including a variable instance. Direct pages carry
    /// two RGBA PNGs, a JPEG, a sniffed but broken PNG, an empty image and an
    /// empty text run, so leaf indices, skips and alpha masks are exercised.
    pub(crate) fn fx305_layout() -> LayoutResult {
        let mut fonts = oxml_layout::FontManager::new_deterministic().unwrap();
        let regular = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let bold = fonts.resolve_font(Some("Carlito"), true, false).unwrap();
        let thai = fonts
            .resolve_font(Some("Noto Sans Thai"), true, false)
            .unwrap();
        let empty_text = PositionedElement::Text(GlyphRun {
            origin: Point { x: 0.0, y: 0.0 },
            font_id: regular,
            font_size: 10.0,
            glyph_ids: vec![],
            advances: vec![],
            text: String::new(),
            source: None,
            color: Color::BLACK,
            bold: false,
            italic: false,
            field_kind: None,
            field_source: None,
            tab_aligned: None,
            horizontal_scale: None,
            note: None,
            note_reference_source: None,
        });
        let rect = |x: f64, a: f64| PositionedElement::FilledRect {
            rect: Rect {
                x,
                y: 90.0,
                width: 25.0,
                height: 15.0,
            },
            color: Color {
                r: 0.2,
                g: 0.5,
                b: 0.8,
                a,
            },
        };
        let line = PositionedElement::Line {
            start: Point { x: 5.0, y: 120.0 },
            end: Point { x: 180.0, y: 130.0 },
            width: 1.5,
            color: Color::BLACK,
            dash_pattern: Some((3.0, 2.0)),
        };
        let page0 = vec![
            fx305_text(&fonts, regular, "Alpha page", 12.0),
            empty_text.clone(),
            fx305_text(&fonts, bold, "Bravo", 26.0),
            rect(10.0, 1.0),
            line.clone(),
            fx305_image(5.0, fx305_rgba_png(5, 4, 3), "image/png"),
            fx305_image(40.0, fx305_broken_png(), "image/png"),
            fx305_image(75.0, fx305_jpeg(9), "image/jpeg"),
            fx305_image(110.0, fx305_rgba_png(3, 6, 101), "image/png"),
            fx305_image(145.0, Vec::new(), "image/png"),
        ];
        let page1 = vec![
            fx305_text(&fonts, thai, "ภาษาไทย", 14.0),
            fx305_text(&fonts, regular, "Charlie", 30.0),
            fx305_image(20.0, fx305_rgba_png(3, 6, 101), "image/png"),
            fx305_image(60.0, fx305_jpeg(40), "image/jpeg"),
            line,
        ];
        let gradient = Paint::Linear {
            start: Point { x: 0.0, y: 0.0 },
            end: Point { x: 50.0, y: 0.0 },
            stops: vec![
                oxml_layout::GradientStop {
                    offset: 0.0,
                    color: Color::BLACK,
                },
                oxml_layout::GradientStop {
                    offset: 1.0,
                    color: Color {
                        r: 1.0,
                        g: 0.0,
                        b: 0.0,
                        a: 0.5,
                    },
                },
            ],
            extend: (true, true),
        };
        let page2 = vec![
            PositionedElement::Group(oxml_layout::GroupElement {
                transform: Transform {
                    a: 1.0,
                    b: 0.0,
                    c: 0.0,
                    d: 1.0,
                    e: 12.0,
                    f: 6.0,
                },
                clip: None,
                opacity: 0.75,
                effects: vec![],
                children: vec![
                    fx305_image(10.0, fx305_rgba_png(5, 4, 3), "image/png"),
                    fx305_text(&fonts, regular, "Grouped", 70.0),
                ],
            }),
            PositionedElement::MarkedContent {
                structure: Some(StructureId::new(2).unwrap()),
                children: vec![fx305_text(&fonts, bold, "Tagged", 100.0)],
            },
            PositionedElement::Path(oxml_layout::PathElement {
                path: oxml_layout::Path::rect(Rect {
                    x: 100.0,
                    y: 100.0,
                    width: 50.0,
                    height: 30.0,
                }),
                fill: Some(gradient),
                stroke: None,
            }),
            PositionedElement::LinkAnnotation {
                rect: Rect {
                    x: 5.0,
                    y: 5.0,
                    width: 40.0,
                    height: 10.0,
                },
                url: "https://example.com/fx305".into(),
            },
        ];
        let page3 = vec![
            rect(60.0, 0.4),
            fx305_text(&fonts, bold, "Delta", 20.0),
            fx305_image(90.0, fx305_rgba_png(5, 4, 3), "image/png"),
        ];
        let mut layout = LayoutResult::new(
            [page0, page1, page2, page3]
                .into_iter()
                .enumerate()
                .map(|(index, elements)| PageFrame::new(index + 1, 200.0, 150.0, elements).into())
                .collect(),
            fonts.all_font_data(),
            None,
            vec![OutlineEntry {
                title: "Second".into(),
                level: 1,
                page_index: 1,
                y_position: 10.0,
            }],
        );
        layout.structure = Some(DocumentStructure {
            root: StructureId::new(1).unwrap(),
            nodes: vec![
                StructureNode {
                    id: StructureId::new(1).unwrap(),
                    role: StructureRole::Document,
                    children: vec![StructureId::new(2).unwrap()],
                    alternate_text: None,
                },
                StructureNode {
                    id: StructureId::new(2).unwrap(),
                    role: StructureRole::Paragraph,
                    children: vec![],
                    alternate_text: None,
                },
            ],
        });
        layout
    }

    /// Every exporter output for one layout, in a fixed order with names.
    pub(crate) fn fx305_outputs(layout: &LayoutResult) -> Vec<(String, Vec<u8>)> {
        let mut outputs = vec![
            (
                "pdf-checked".to_owned(),
                render_to_pdf_checked(layout).unwrap(),
            ),
            ("pdf-legacy".to_owned(), render_to_pdf(layout)),
        ];
        let png = |transparent_background| RasterOptions {
            dpi: 36.0,
            format: RasterFormat::Png {
                transparent_background,
            },
        };
        let selections: [(&str, &[usize], RasterOptions); 4] = [
            ("png-opaque-3-0-1", &[3, 0, 1], png(false)),
            ("png-transparent-1-0-3-2", &[1, 0, 3, 2], png(true)),
            (
                "jpeg-1-0-3-2",
                &[1, 0, 3, 2],
                RasterOptions {
                    dpi: 36.0,
                    format: RasterFormat::Jpeg { quality: 77 },
                },
            ),
            (
                "tiff-2-0",
                &[2, 0],
                RasterOptions {
                    dpi: 24.0,
                    format: RasterFormat::Tiff,
                },
            ),
        ];
        for (name, pages, options) in selections {
            match render_pages(layout, pages, options).unwrap() {
                RasterOutput::SeparatePages(images) => {
                    for (position, image) in images.into_iter().enumerate() {
                        outputs.push((format!("{name}-{position}"), image));
                    }
                }
                RasterOutput::MultiPageTiff(tiff) => outputs.push((name.to_owned(), tiff)),
            }
        }
        for (index, image) in render_all_pages(layout, 30.0).into_iter().enumerate() {
            outputs.push((format!("all-{index}"), image));
        }
        outputs.push((
            "single-1".to_owned(),
            render_page_to_png(layout, 1, 30.0).unwrap(),
        ));
        outputs
    }

    /// Name every violated window predicate for one stalled run, so a
    /// mutation shows each predicate it breaks rather than only the first.
    ///
    /// Capacities are buffer capacities in bytes recorded at the job points,
    /// not allocator or RSS observations. With pairing, the stage's live peak
    /// is exactly two results whose bytes are the largest sum of one recorded
    /// pair, so a result kept into the next window or a third job fails.
    /// Without pairing it is exactly one result. Held results are attributed
    /// to their pair, and no job may start while another pair's result is
    /// held. With the partner gate, the stalled pair overlaps exactly.
    pub(crate) fn fx305_window_violations(
        state: &Fx305State,
        stage: &str,
        pairs: &[(usize, usize)],
        parallel: bool,
    ) -> (Vec<String>, (usize, usize)) {
        let mut violations = Vec::new();
        let mut check = |ok: bool, name: String| {
            if !ok {
                violations.push(name);
            }
        };
        let window = if parallel { 2 } else { 1 };
        check(
            state.max_active == window,
            format!("max_active {} != {window}", state.max_active),
        );
        check(
            state.gate_timeouts == 0,
            format!("gate_timeouts {}", state.gate_timeouts),
        );
        check(state.max_held <= 1, format!("max_held {}", state.max_held));
        check(
            state.max_held_at_start == 0,
            format!("max_held_at_start {}", state.max_held_at_start),
        );
        let results = state
            .capacities
            .iter()
            .filter(|(job, ..)| *job == stage)
            .map(|(_, ordinal, _, bytes)| (*ordinal, *bytes))
            .collect::<std::collections::BTreeMap<_, _>>();
        check(
            results.values().all(|bytes| *bytes > 0),
            format!("zero result capacity {results:?}"),
        );
        for ordinal in results.keys() {
            check(
                state.workspace.iter().any(|(job, job_ordinal, bytes)| {
                    *job == stage && job_ordinal == ordinal && *bytes > 0
                }),
                format!("{stage} {ordinal} has no dropped workspace"),
            );
        }
        let expected = if parallel {
            let largest_pair = pairs
                .iter()
                .map(|(earlier, later)| results[earlier] + results[later])
                .max()
                .unwrap();
            (2, largest_pair)
        } else {
            (1, results.values().copied().max().unwrap())
        };
        let live = state.max_live.get(stage).copied().unwrap_or_default();
        check(
            live == expected,
            format!("{stage} live peak {live:?} != {expected:?}"),
        );
        check(
            state.live.iter().all(|(job, ..)| *job != stage),
            format!("unconsumed {stage} results {:?}", state.live),
        );
        // One held later result at a time: the held peak is one result.
        let largest_worker_result = state
            .capacities
            .iter()
            .filter(|(_, _, worker, _)| *worker)
            .map(|(_, _, _, bytes)| *bytes)
            .max()
            .unwrap_or(0);
        check(
            state.max_held_bytes == largest_worker_result,
            format!(
                "max_held_bytes {} != {largest_worker_result}",
                state.max_held_bytes
            ),
        );
        check(
            state.held.is_empty(),
            format!("held results remain {:?}", state.held),
        );
        (violations, live)
    }

    fn fx305_worker_stages(probe: &Fx305Probe) -> BTreeSet<&'static str> {
        let state = probe.state.lock().unwrap();
        state
            .completed
            .iter()
            .filter(|(_, _, worker)| *worker)
            .map(|(stage, _, _)| *stage)
            .collect()
    }

    #[test]
    fn fx305_real_jobs_activate_after_layout() {
        let layout = fx305_layout();
        let (sequential, sequential_probe) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || fx305_outputs(&layout),
        );
        let (outputs, probe) = fx305_run(Fx305Probe::default(), || fx305_outputs(&layout));
        // Functional agreement first: names, bytes and order.
        assert_eq!(outputs.len(), sequential.len());
        for ((name, bytes), (expected_name, expected)) in outputs.iter().zip(&sequential) {
            assert_eq!(name, expected_name);
            assert!(
                bytes == expected,
                "{name} differs from the sequential route"
            );
            fx305_dump(name, bytes);
        }
        let text = String::from_utf8_lossy(&outputs[0].1);
        assert!(text.contains("/StructTreeRoot"), "tagged fixture");
        assert!(text.contains("/ShadingType 2"), "gradient fixture");
        assert_eq!(text.matches("/Subtype /Type0").count(), 3, "three fonts");
        // Two RGBA identities, A and B, each with one soft mask.
        assert_eq!(text.matches("/SMask").count(), 2, "alpha masks of A and B");
        assert!(text.contains("/DCTDecode"), "JPEG pass-through");
        assert!(!text.contains("/Im0_5 "), "broken PNG is skipped");
        assert_eq!(render_all_pages(&layout, 30.0).len(), 4);
        // Every real job completed on the sequential route.
        assert!(fx305_worker_stages(&sequential_probe).is_empty());
        assert_eq!(sequential_probe.state.lock().unwrap().max_active, 1);
        // Real activation after semantic success.
        let stages = fx305_worker_stages(&probe);
        let state = probe.state.lock().unwrap();
        if fx305_expect_parallel() {
            assert_eq!(
                stages,
                BTreeSet::from([
                    "deflate",
                    "font",
                    "image-decode",
                    "legacy",
                    "page",
                    "raster"
                ]),
                "every promised stage completes real worker jobs"
            );
            // The bound holds. Overlap in time depends on scheduling.
            assert!((1..=2).contains(&state.max_active));
        } else {
            assert!(stages.is_empty(), "{stages:?}");
            assert_eq!(state.max_active, 1);
        }
        assert!(state.max_active <= 2 && state.max_held <= 1);
        assert_eq!(state.max_held_at_start, 0);
        assert!(
            state.held.is_empty(),
            "no worker result outlives its consumer"
        );
    }

    #[test]
    fn fx305_parallel_order_is_serial_order() {
        let mut layout = fx305_layout();
        // A duplicate FontId keeps the last loaded font data, as before.
        let mut duplicate = layout.fonts[0].clone();
        duplicate.family = "FX305 Duplicate".into();
        layout.fonts.push(duplicate);
        let (sequential, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || fx305_outputs(&layout),
        );
        // The earlier job of each first pair waits until its later job is done,
        // so results complete in reverse order.
        let stalled = Fx305Probe {
            stall: vec![("page", 0), ("raster", 1), ("raster", 3), ("legacy", 0)],
            ..Fx305Probe::default()
        };
        let (outputs, probe) = fx305_run(stalled, || fx305_outputs(&layout));
        assert!(
            outputs == sequential,
            "reverse completion keeps serial bytes"
        );
        let pdf = String::from_utf8_lossy(&outputs[0].1);
        assert!(pdf.contains("FX305Duplicate"), "last duplicate font data");
        let state = probe.state.lock().unwrap();
        if fx305_expect_parallel() {
            let pages = state
                .completed
                .iter()
                .filter(|(stage, _, _)| *stage == "page")
                .map(|(_, ordinal, _)| *ordinal)
                .collect::<Vec<_>>();
            assert_eq!(&pages[..2], &[1, 0], "page 1 completed before page 0");
        }
        let consumed = state
            .consumed
            .iter()
            .filter(|(stage, _)| *stage == "page")
            .map(|(_, ordinal)| *ordinal)
            .collect::<Vec<_>>();
        assert_eq!(
            consumed,
            vec![0, 1, 2, 3, 0, 1, 2, 3],
            "checked then legacy PDF"
        );
        // Selection order and refusals precede any job.
        drop(state);
        let png = RasterOptions {
            dpi: 36.0,
            format: RasterFormat::Png {
                transparent_background: false,
            },
        };
        let (forward, _) = fx305_run(Fx305Probe::default(), || {
            render_pages(&layout, &[2, 0], png).unwrap()
        });
        let (reverse, _) = fx305_run(Fx305Probe::default(), || {
            render_pages(&layout, &[0, 2], png).unwrap()
        });
        match (forward, reverse) {
            (RasterOutput::SeparatePages(forward), RasterOutput::SeparatePages(reverse)) => {
                assert_eq!(forward, vec![reverse[1].clone(), reverse[0].clone()]);
            }
            other => panic!("unexpected {other:?}"),
        }
        for (pages, expected) in [
            (&[2, 0, 2][..], RasterError::DuplicatePage { page_index: 2 }),
            (&[][..], RasterError::EmptyPageSelection),
            (
                &[1, 9, 1][..],
                RasterError::PageOutOfRange {
                    page_index: 9,
                    page_count: 4,
                },
            ),
        ] {
            let (result, probe) =
                fx305_run(Fx305Probe::default(), || render_pages(&layout, pages, png));
            assert_eq!(result, Err(expected));
            assert!(probe.state.lock().unwrap().started.is_empty());
        }
    }

    #[test]
    fn fx305_feature_target_and_held() {
        let layout = fx305_layout();
        let held = layout.clone();
        let (sequential, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || fx305_outputs(&layout),
        );
        // Worker creation failure before either job starts replays the
        // complete sequential route.
        let (failed, probe) = fx305_run(
            Fx305Probe {
                fail_spawn: true,
                ..Fx305Probe::default()
            },
            || fx305_outputs(&layout),
        );
        assert!(failed == sequential);
        assert!(fx305_worker_stages(&probe).is_empty());
        assert_eq!(probe.state.lock().unwrap().max_active, 1);
        // Without a probe the public route is the same, and a clone held
        // before the paired exports still exports the same bytes afterwards.
        assert!(fx305_outputs(&layout) == sequential);
        assert!(fx305_outputs(&held) == sequential);
        // Zero and one jobs never start a worker.
        let empty = LayoutResult::new(vec![], vec![], None, vec![]);
        let (pdf, probe) = fx305_run(Fx305Probe::default(), || render_to_pdf_checked(&empty));
        assert!(pdf.unwrap().starts_with(b"%PDF"));
        assert!(fx305_worker_stages(&probe).is_empty());
        let one = LayoutResult::new(vec![layout.pages[3].clone()], vec![], None, vec![]);
        let (images, probe) = fx305_run(Fx305Probe::default(), || render_all_pages(&one, 30.0));
        assert_eq!(images.len(), 1);
        assert!(fx305_worker_stages(&probe).is_empty());
        // The wasm32 route is compiled sequential and checked by its target build.
    }

    #[test]
    fn fx305_unsupported_images_stay_on_walker_and_caller() {
        let mut emf = vec![1, 0, 0, 0];
        emf.resize(40, 0);
        emf.extend_from_slice(b" EMF");
        emf.resize(108, 0);
        let mut wmf = b"\xd7\xcd\xc6\x9a".to_vec();
        wmf.resize(40, 0);
        let gif = b"GIF89a\x01\x00\x01\x00\x00\x00\x00;".to_vec();
        let unknown = b"not a recognised image".to_vec();
        for (data, kind) in [(&emf, "Emf"), (&wmf, "Wmf"), (&gif, "Gif")] {
            assert_eq!(
                format!("{:?}", oxml_media::ImageFormat::sniff(data)),
                format!("Some({kind})")
            );
        }
        assert!(oxml_media::ImageFormat::sniff(&unknown).is_none());
        let page = |index: usize, middle: Option<(Vec<u8>, &str)>| {
            let mut elements = vec![fx305_image(
                5.0,
                fx305_rgba_png(4, 3, index as u8),
                "image/png",
            )];
            if let Some((data, content_type)) = middle {
                elements.push(fx305_image(40.0, data, content_type));
            }
            elements.push(fx305_image(
                75.0,
                fx305_rgba_png(3, 4, 50 + index as u8),
                "image/png",
            ));
            std::sync::Arc::new(PageFrame::new(index + 1, 100.0, 80.0, elements))
        };
        // Pages 0 to 3 are flat but carry GIF, EMF, WMF and an unsniffed
        // MIME-fallback image. Pages 4 and 5 are direct.
        let layout = LayoutResult::new(
            vec![
                page(0, Some((gif, "image/gif"))),
                page(1, Some((emf, "image/emf"))),
                page(2, Some((wmf, "image/wmf"))),
                page(3, Some((unknown, "image/jpeg"))),
                page(4, None),
                page(5, None),
            ],
            vec![],
            None,
            vec![],
        );
        let all: Vec<usize> = (0..6).collect();
        let png = RasterOptions {
            dpi: 36.0,
            format: RasterFormat::Png {
                transparent_background: false,
            },
        };
        let export = || {
            let pdf = render_to_pdf_checked(&layout).unwrap();
            let raster = render_pages(&layout, &all, png).unwrap();
            let legacy = render_all_pages(&layout, 36.0);
            (pdf, raster, legacy)
        };
        let (expected, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            export,
        );
        let (outputs, probe) = fx305_run(Fx305Probe::default(), export);
        assert!(
            outputs == expected,
            "exact bytes before the routing predicate"
        );
        let state = probe.state.lock().unwrap();
        let on_worker = |stage: &str| {
            state
                .completed
                .iter()
                .filter(|(job, _, worker)| *job == stage && *worker)
                .map(|(_, ordinal, _)| *ordinal)
                .collect::<BTreeSet<_>>()
        };
        let parallel = fx305_expect_parallel();
        let expect = |ordinals: &[usize]| {
            if parallel {
                ordinals.iter().copied().collect()
            } else {
                BTreeSet::new()
            }
        };
        // Only the direct pages pair decodes. Pages 0 to 3 use the walker.
        assert_eq!(
            on_worker("image-decode"),
            expect(&[(4 << 16) | 1, (5 << 16) | 1])
        );
        for page_idx in 0..4 {
            let decodes = state
                .completed
                .iter()
                .filter(|(job, ordinal, _)| *job == "image-decode" && ordinal >> 16 == page_idx)
                .count();
            assert_eq!(
                decodes, 3,
                "page {page_idx} decodes every image on the caller"
            );
        }
        // Only the direct pair 4 and 5 renders on the worker.
        assert_eq!(on_worker("raster"), expect(&[5]));
        assert_eq!(on_worker("legacy"), expect(&[5]));
    }

    // ── F-X306 PDF object reader ─────────────────────────────────────

    fn fx306_find(haystack: &[u8], needle: &[u8]) -> Option<usize> {
        haystack
            .windows(needle.len())
            .position(|window| window == needle)
    }

    /// Every indirect object of a PDF from this writer: dictionary text and
    /// raw stream bytes. Stream length comes from `/Length`, so a binary
    /// payload cannot end its stream early.
    pub(crate) fn fx306_pdf_objects(
        pdf: &[u8],
    ) -> std::collections::BTreeMap<u32, (String, Option<Vec<u8>>)> {
        let mut objects = std::collections::BTreeMap::new();
        let mut pos = 0;
        while let Some(found) = fx306_find(&pdf[pos..], b" 0 obj\n") {
            let at = pos + found;
            let start = pdf[..at]
                .iter()
                .rposition(|byte| !byte.is_ascii_digit())
                .map_or(0, |index| index + 1);
            let number = std::str::from_utf8(&pdf[start..at])
                .unwrap()
                .parse()
                .unwrap();
            let body = at + b" 0 obj\n".len();
            let stream = fx306_find(&pdf[body..], b"\nstream\n");
            let end = fx306_find(&pdf[body..], b"\nendobj").unwrap();
            match stream {
                Some(stream) if stream < end => {
                    let dict = String::from_utf8_lossy(&pdf[body..body + stream]).into_owned();
                    let length: usize = dict
                        .split("/Length ")
                        .nth(1)
                        .and_then(|rest| rest.split_whitespace().next())
                        .unwrap()
                        .parse()
                        .unwrap();
                    let payload = body + stream + b"\nstream\n".len();
                    objects.insert(
                        number,
                        (dict, Some(pdf[payload..payload + length].to_vec())),
                    );
                    pos = payload + length;
                }
                _ => {
                    let dict = String::from_utf8_lossy(&pdf[body..body + end]).into_owned();
                    objects.insert(number, (dict, None));
                    pos = body + end;
                }
            }
        }
        objects
    }

    /// The `N 0 R` object numbers in `text`, in order.
    pub(crate) fn fx306_refs(text: &str) -> Vec<u32> {
        let tokens = text.split_whitespace().collect::<Vec<_>>();
        tokens
            .windows(3)
            .filter(|window| window[1] == "0" && window[2].starts_with('R'))
            .filter_map(|window| window[0].trim_start_matches('[').parse().ok())
            .collect()
    }

    /// Per page in page-tree order: the inflated content stream and the font
    /// resource names with their Type0 font `/BaseFont`.
    pub(crate) fn fx306_pages(pdf: &[u8]) -> Vec<(String, Vec<(String, String)>)> {
        let objects = fx306_pdf_objects(pdf);
        let tree = objects
            .values()
            .find(|(dict, _)| dict.contains("/Type /Pages"))
            .unwrap();
        let kids = tree.0.split("/Kids").nth(1).unwrap();
        let kids = &kids[..kids.find(']').unwrap()];
        fx306_refs(kids)
            .into_iter()
            .map(|page| {
                let dict = &objects[&page].0;
                let contents = dict.split("/Contents ").nth(1).unwrap();
                let contents = fx306_refs(contents)[0];
                let stream = objects[&contents].1.as_ref().unwrap();
                let content = String::from_utf8(
                    miniz_oxide::inflate::decompress_to_vec_zlib(stream).unwrap(),
                )
                .unwrap();
                let mut fonts = Vec::new();
                if let Some(font) = dict.split("/Font <<").nth(1) {
                    let font = &font[..font.find(">>").unwrap()];
                    let tokens = font.split_whitespace().collect::<Vec<_>>();
                    for entry in tokens.chunks(4) {
                        let number: u32 = entry[1].parse().unwrap();
                        let base = objects[&number]
                            .0
                            .split("/BaseFont /")
                            .nth(1)
                            .unwrap()
                            .split_whitespace()
                            .next()
                            .unwrap()
                            .to_owned();
                        fonts.push((entry[0].to_owned(), base));
                    }
                }
                (content, fonts)
            })
            .collect()
    }

    /// The `/Name size Tf` resource names of a content stream, in order.
    pub(crate) fn fx306_tf_names(content: &str) -> Vec<String> {
        let tokens = content.split_whitespace().collect::<Vec<_>>();
        tokens
            .windows(3)
            .filter(|window| window[2] == "Tf")
            .map(|window| window[0].to_owned())
            .collect()
    }
}
