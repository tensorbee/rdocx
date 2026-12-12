#[cfg(test)]
use std::cell::Cell;
use std::collections::{BTreeMap, HashMap};
use std::hash::{DefaultHasher, Hash, Hasher};
use std::path::PathBuf;

#[cfg(test)]
thread_local! {
    static FX283_REFUSE_LOCAL_COMMIT: Cell<bool> = const { Cell::new(false) };
    static FX260_WORD_VISITS: Cell<usize> = const { Cell::new(0) };
    static FX297_CELL_PROPERTY_CALLBACKS: Cell<[u64; 5]> = const { Cell::new([0; 5]) };
    static FX297_CELL_LOCAL_RESULTS: Cell<[u64; 2]> = const { Cell::new([0; 2]) };
}

#[cfg(test)]
pub(crate) fn note_fx297_cell_property_callback(slot: usize) {
    FX297_CELL_PROPERTY_CALLBACKS.with(|work| {
        let mut counts = work.get();
        counts[slot] = counts[slot]
            .checked_add(1)
            .expect("test property callback counter overflow");
        work.set(counts);
    });
}

#[cfg(test)]
pub(crate) fn note_fx297_cell_local_result(success: bool) {
    FX297_CELL_LOCAL_RESULTS.with(|work| {
        let mut counts = work.get();
        let slot = usize::from(!success);
        counts[slot] = counts[slot]
            .checked_add(1)
            .expect("test local result counter overflow");
        work.set(counts);
    });
}

/// The one native stage a test process selected, its single-use invocation
/// and its phase: 0 idle, 1 armed, 2 inside, 3 exited, 4 aborted, 5 misuse.
#[cfg(test)]
static FX304_NATIVE: std::sync::Mutex<(&str, u64, u8)> = std::sync::Mutex::new(("", 0, 0));

#[cfg(test)]
fn fx304_native_mark(tag: &'static str, entering: bool) {
    let mut state = FX304_NATIVE.lock().unwrap();
    if state.0 == tag {
        state.2 = match (state.2, entering) {
            (1, true) => 2,
            (2, false) => 3,
            _ => 5,
        };
    }
}

#[cfg(test)]
fn fx304_native_state() -> (u64, u8) {
    let state = FX304_NATIVE.lock().unwrap();
    (state.1, state.2)
}

pub(crate) fn note_fx260_word(count: usize) {
    #[cfg(test)]
    FX260_WORD_VISITS.with(|cell| cell.set(cell.get().saturating_add(count)));
    #[cfg(not(test))]
    let _ = count;
}

#[cfg(test)]
fn fx260_word_visits() -> usize {
    FX260_WORD_VISITS.with(|cell| cell.get())
}

#[cfg(test)]
fn reset_fx260_word_visits() {
    FX260_WORD_VISITS.with(|cell| cell.set(0));
}

// Debug builds count the whole-body work that direct reads and body splices
// avoid, outside the guards that check them against it, so that a test of
// the extension module proves each call took its direct route.
#[cfg(debug_assertions)]
static WORD_INVENTORY_REBUILDS: std::sync::atomic::AtomicUsize =
    std::sync::atomic::AtomicUsize::new(0);
#[cfg(debug_assertions)]
static WORD_WHOLE_SOURCE_READS: std::sync::atomic::AtomicUsize =
    std::sync::atomic::AtomicUsize::new(0);
#[cfg(debug_assertions)]
thread_local! {
    static WORD_GUARDING: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// Count one owner inventory rebuild from the whole document.
fn note_word_inventory_rebuild() {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_INVENTORY_REBUILDS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
}

/// Count one element read from its whole story source.
pub(crate) fn note_word_whole_source_read() {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_WHOLE_SOURCE_READS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
}

/// Run a debug guard's own whole-body work without counting it.
#[cfg(debug_assertions)]
fn guarded<T>(work: impl FnOnce() -> T) -> T {
    struct Restore(bool);
    impl Drop for Restore {
        fn drop(&mut self) {
            WORD_GUARDING.with(|cell| cell.set(self.0));
        }
    }
    let _restore = Restore(WORD_GUARDING.with(|cell| cell.replace(true)));
    work()
}

/// The whole-body work counted so far: owner inventory rebuilds and
/// whole-source element reads. Debug builds only. Reading resets both.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_whole_body_work")]
pub(crate) fn word_whole_body_work() -> (usize, usize) {
    (
        WORD_INVENTORY_REBUILDS.swap(0, std::sync::atomic::Ordering::Relaxed),
        WORD_WHOLE_SOURCE_READS.swap(0, std::sync::atomic::Ordering::Relaxed),
    )
}

#[cfg(debug_assertions)]
static WORD_VISITED_OWNER_RECORDS: std::sync::atomic::AtomicUsize =
    std::sync::atomic::AtomicUsize::new(0);
/// Count one real owner-record visit in lookup, plan, prepare, commit or index.
pub(crate) fn note_visited_owner_record() {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_VISITED_OWNER_RECORDS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
}

#[cfg(test)]
static WORD_OPENED_BATCH_CALLS: std::sync::atomic::AtomicUsize =
    std::sync::atomic::AtomicUsize::new(0);

#[cfg(debug_assertions)]
static WORD_PIECE_READS: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);

#[cfg(debug_assertions)]
static WORD_PIECE_ALIGNMENTS: std::sync::atomic::AtomicUsize =
    std::sync::atomic::AtomicUsize::new(0);

/// Actual selected or prefix/suffix block comparisons, separate from owner reads.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_piece_alignments")]
pub(crate) fn word_piece_alignments() -> usize {
    WORD_PIECE_ALIGNMENTS.swap(0, std::sync::atomic::Ordering::Relaxed)
}

/// Count one body block or story part whose owners are read again.
fn note_word_piece_read() {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_PIECE_READS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
}

/// Parsed, namespace-scanned, canonicalized and ZIP bytes, then serialized
/// children and children read. Debug builds only. Reading resets all six.
/// Child staging is not implemented.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_staging_work")]
pub(crate) fn staging_work() -> [usize; 6] {
    rdocx::take_staging_work()
}

/// ZIP writes, main-part parses, and identifier-part bytes scanned.
/// Debug builds only. Reading resets all three. Child staging stays on the
/// six-slot counter.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_reopen_work")]
pub(crate) fn reopen_work() -> [usize; 3] {
    rdocx::take_reopen_work()
}

/// Body children actually scanned for story lookup. Debug builds only.
/// The count is cumulative and is not reset on read. A whole-part walk
/// counts every child in that part. The frame scan is not included.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_main_body_block_scans")]
pub(crate) fn main_body_block_scans() -> usize {
    rdocx::Document::main_body_block_scans()
}

/// Body blocks and story parts whose owners were read again. Debug builds
/// only. Reading resets the count.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_piece_work")]
pub(crate) fn word_piece_work() -> usize {
    WORD_PIECE_READS.swap(0, std::sync::atomic::Ordering::Relaxed)
}

/// Visited owner records and serialized XML bytes since the last read.
/// Debug builds only. Reading resets both.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_splice_work")]
pub(crate) fn word_splice_work() -> (usize, usize) {
    (
        WORD_VISITED_OWNER_RECORDS.swap(0, std::sync::atomic::Ordering::Relaxed),
        rdocx::take_direct_fragment_bytes(),
    )
}

#[cfg(debug_assertions)]
static SPLICE_PACKET_WORK: [std::sync::atomic::AtomicUsize; 8] =
    [const { std::sync::atomic::AtomicUsize::new(0) }; 8];

fn note_splice_packet_work(index: usize) {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        SPLICE_PACKET_WORK[index].fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
    #[cfg(not(debug_assertions))]
    let _ = index;
}

/// Native clones/read outputs, then actual slot inserts, repeated scope and
/// extraction visits, canonical/slot classifications, packet prepare/consume,
/// mandatory reindex visits and general-publication index visits. Debug only.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_transaction_work")]
pub(crate) fn word_transaction_work() -> ([usize; 6], [usize; 8]) {
    (
        rdocx::Document::take_transaction_work(),
        std::array::from_fn(|index| {
            SPLICE_PACKET_WORK[index].swap(0, std::sync::atomic::Ordering::Relaxed)
        }),
    )
}

/// Actual current/restored/normalized/masked outputs and copies by read phase.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_word_transaction_outputs")]
pub(crate) fn word_transaction_outputs() -> std::collections::BTreeMap<String, [usize; 2]> {
    let mut outputs = rdocx::Document::take_transaction_outputs();
    let [all, successors] = oxml_py_support::take_scope_generation_work();
    outputs.insert("allphase.scope_generation_allocations".into(), all);
    outputs.insert(
        "allphase.scope_owner_successor_allocations".into(),
        successors,
    );
    outputs
}

/// Actual checked child parser/writer attempts and bytes by normalization round.
#[cfg(debug_assertions)]
#[pyfunction]
#[pyo3(name = "_scoped_normalization_work")]
pub(crate) fn scoped_normalization_work() -> std::collections::BTreeMap<String, [usize; 2]> {
    rdocx::Document::take_scoped_normalization_work()
}

use oxml_py_support::{
    ContentPath, PathSeg, PreparedRevision, RevisionCounter, RevisionPreparation, RevisionScope,
    RevisionState, StaleElementError, revision_to_pyerr,
};
use pyo3::exceptions::{PyIndexError, PyKeyError, PyOverflowError, PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{
    PyAny, PyBool, PyBytes, PyDict, PyFloat, PyInt, PyList, PyMapping, PyString, PyTuple,
};
use smallvec::smallvec;

use rdocx_oxml::{ST_PageOrientation, ST_SectionType};

use crate::paragraph::{
    ParagraphLocation, PyParagraph, PyParagraphCollection, defined_style, style_id_of_type,
};
use crate::rdocx_to_pyerr;
use crate::table::{PyTable, PyTableCollection};

const CHART_TYPES: [(i64, rdocx::ChartKind); 7] = [
    (1, rdocx::ChartKind::Area),
    (51, rdocx::ChartKind::Bar),
    (-4120, rdocx::ChartKind::Doughnut),
    (65, rdocx::ChartKind::Line),
    (5, rdocx::ChartKind::Pie),
    (81, rdocx::ChartKind::Radar),
    (74, rdocx::ChartKind::Scatter),
];

fn optional_chart_float(data: &Bound<'_, PyAny>, attr: &str) -> PyResult<Option<f64>> {
    let Ok(val) = data.getattr(attr) else {
        return Ok(None);
    };
    if val.is_none() {
        return Ok(None);
    }
    if val.is_instance_of::<pyo3::types::PyBool>() {
        return Err(PyTypeError::new_err(format!(
            "{attr} must be a float, not bool"
        )));
    }
    Ok(Some(val.extract::<f64>()?))
}

fn optional_chart_font(data: &Bound<'_, PyAny>, attr: &str) -> PyResult<Option<rdocx::ChartFont>> {
    let Ok(val) = data.getattr(attr) else {
        return Ok(None);
    };
    if val.is_none() {
        return Ok(None);
    }
    let name = match val.getattr("name") {
        Ok(v) if !v.is_none() => Some(v.extract::<String>()?),
        _ => None,
    };
    let size_pt = match val.getattr("size_pt") {
        Ok(v) if !v.is_none() => {
            if v.is_instance_of::<pyo3::types::PyBool>() {
                return Err(PyTypeError::new_err(format!(
                    "{attr}.size_pt must be a float, not bool"
                )));
            }
            Some(v.extract::<f64>()?)
        }
        _ => None,
    };
    let color = match val.getattr("color") {
        Ok(v) if !v.is_none() => {
            let (r, g, b) = oxml_py_support::rgb_channels(&v, &format!("{attr}.color"))?;
            Some(rdocx::RgbColor::new(r, g, b))
        }
        _ => None,
    };
    Ok(Some(rdocx::ChartFont {
        name,
        size_pt,
        color,
    }))
}

fn optional_py_marker_style(val: &Bound<'_, PyAny>) -> PyResult<Option<rdocx::MarkerStyle>> {
    if val.is_none() {
        return Ok(None);
    }
    let symbol_text = val.getattr("symbol")?.extract::<String>()?;
    let symbol = rdocx::MarkerSymbol::parse(&symbol_text)
        .ok_or_else(|| PyValueError::new_err(format!("invalid marker symbol {symbol_text:?}")))?;
    let size_pt = match val.getattr("size_pt") {
        Ok(v) if !v.is_none() => {
            if v.is_instance_of::<pyo3::types::PyBool>() {
                return Err(PyTypeError::new_err(
                    "marker.size_pt must be an int, not bool",
                ));
            }
            Some(v.extract::<u8>()?)
        }
        _ => None,
    };
    let color = match val.getattr("color") {
        Ok(v) if !v.is_none() => {
            let (r, g, b) = oxml_py_support::rgb_channels(&v, "marker.color")?;
            Some(rdocx::RgbColor::new(r, g, b))
        }
        _ => None,
    };
    Ok(Some(rdocx::MarkerStyle {
        symbol,
        size_pt,
        color,
    }))
}

fn optional_py_series_style(val: &Bound<'_, PyAny>) -> PyResult<Option<rdocx::SeriesStyle>> {
    if val.is_none() {
        return Ok(None);
    }
    let color = match val.getattr("color") {
        Ok(v) if !v.is_none() => {
            let (r, g, b) = oxml_py_support::rgb_channels(&v, "series.style.color")?;
            Some(rdocx::RgbColor::new(r, g, b))
        }
        _ => None,
    };
    let line_width_pt = match val.getattr("line_width_pt") {
        Ok(v) if !v.is_none() => {
            if v.is_instance_of::<pyo3::types::PyBool>() {
                return Err(PyTypeError::new_err(
                    "series.style.line_width_pt must be a float, not bool",
                ));
            }
            Some(v.extract::<f64>()?)
        }
        _ => None,
    };
    let line_dash = match val.getattr("line_dash") {
        Ok(v) if !v.is_none() => {
            let text = v.extract::<String>()?;
            Some(
                rdocx::LineDash::parse(&text)
                    .ok_or_else(|| PyValueError::new_err(format!("invalid line_dash {text:?}")))?,
            )
        }
        _ => None,
    };
    let marker = match val.getattr("marker") {
        Ok(v) if !v.is_none() => optional_py_marker_style(&v)?,
        _ => None,
    };
    Ok(Some(rdocx::SeriesStyle {
        color,
        line_width_pt,
        line_dash,
        marker,
    }))
}

fn optional_py_trendline(val: &Bound<'_, PyAny>) -> PyResult<Option<rdocx::Trendline>> {
    if val.is_none() {
        return Ok(None);
    }
    if let Ok(text) = val.extract::<String>() {
        if text == "linear" {
            return Ok(Some(rdocx::Trendline::Linear));
        }
        return Err(PyValueError::new_err(format!("invalid trendline {text:?}")));
    }
    if let Ok((kind, order)) = val.extract::<(String, u8)>()
        && kind == "poly"
    {
        return Ok(Some(rdocx::Trendline::Polynomial(order)));
    }
    Err(PyValueError::new_err(
        "trendline must be 'linear' or ('poly', order)",
    ))
}

fn checked_chart_inputs(
    chart_type: &Bound<'_, PyAny>,
    data: &Bound<'_, PyAny>,
) -> PyResult<(rdocx::ChartKind, rdocx::ChartData)> {
    if chart_type.is_instance_of::<pyo3::types::PyBool>() {
        return Err(PyTypeError::new_err(
            "chart type must be an XL_CHART_TYPE integer",
        ));
    }
    let value = chart_type.extract::<i64>()?;
    let kind = CHART_TYPES
        .iter()
        .find_map(|(v, k)| (*v == value).then_some(*k))
        .ok_or_else(|| PyValueError::new_err(format!("unsupported XL_CHART_TYPE value {value}")))?;
    let (categories, raw_series, number_format) =
        data.call_method0("_data")?
            .extract::<(Vec<String>, Vec<(String, Vec<f64>)>, Option<String>)>()?;
    let py_series = data.getattr("_series").ok();
    let mut series = Vec::with_capacity(raw_series.len());
    for (idx, (name, values)) in raw_series.into_iter().enumerate() {
        let mut entry = rdocx::ChartSeries::new(name, values);
        if let Some(ref list) = py_series
            && let Ok(item) = list.get_item(idx)
        {
            if let Ok(style_val) = item.getattr("style") {
                entry.style = optional_py_series_style(&style_val)?;
            }
            if let Ok(tl_val) = item.getattr("trendline") {
                entry.trendline = optional_py_trendline(&tl_val)?;
            }
        }
        series.push(entry);
    }
    let x_log_base = optional_chart_float(data, "x_log_base")?;
    let y_log_base = optional_chart_float(data, "y_log_base")?;
    let crosses_x_axis =
        match data.getattr("crosses_x_axis") {
            Ok(val) if !val.is_none() => {
                let text = val.extract::<String>()?;
                Some(rdocx::Crosses::parse(&text).ok_or_else(|| {
                    PyValueError::new_err(format!("invalid crosses_x_axis {text:?}"))
                })?)
            }
            _ => None,
        };
    let rounded_corners = match data.getattr("rounded_corners") {
        Ok(val) if !val.is_none() => {
            if !val.is_instance_of::<pyo3::types::PyBool>() {
                return Err(PyTypeError::new_err("rounded_corners must be a bool"));
            }
            Some(val.extract::<bool>()?)
        }
        _ => None,
    };
    let axis_title_font = optional_chart_font(data, "axis_title_font")?;
    let tick_label_font = optional_chart_font(data, "tick_label_font")?;
    let legend_font = optional_chart_font(data, "legend_font")?;
    let legend_position = match data.getattr("legend_position") {
        Ok(val) if !val.is_none() => {
            let text = val.extract::<String>()?;
            let pos = match text.as_str() {
                "r" => rdocx::LegendPosition::Right,
                "l" => rdocx::LegendPosition::Left,
                "t" => rdocx::LegendPosition::Top,
                "b" => rdocx::LegendPosition::Bottom,
                "tr" => rdocx::LegendPosition::TopRight,
                _ => {
                    return Err(PyValueError::new_err(format!(
                        "invalid legend_position {text:?}"
                    )));
                }
            };
            Some(pos)
        }
        _ => None,
    };
    Ok((
        kind,
        rdocx::ChartData {
            categories,
            series,
            number_format,
            x_log_base,
            y_log_base,
            crosses_x_axis,
            rounded_corners,
            axis_title_font,
            tick_label_font,
            legend_font,
            legend_position,
            ..Default::default()
        },
    ))
}

#[pyclass(name = "PictureOptions", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyPictureOptions {
    pub(crate) inner: rdocx::PictureOptions,
}

#[pymethods]
impl PyPictureOptions {
    #[new]
    #[pyo3(signature = (*, name=None, description=None, title=None, decorative=false, crop=None, placement="inline", horizontal_relative_from="page", vertical_relative_from="page", horizontal_offset=None, vertical_offset=None, horizontal_alignment=None, vertical_alignment=None, distances=None, relative_height=0))]
    #[allow(clippy::too_many_arguments)] // Explicit operands match the native picture vocabulary.
    fn new(
        name: Option<String>,
        description: Option<String>,
        title: Option<String>,
        decorative: bool,
        crop: Option<&Bound<'_, PyAny>>,
        placement: &str,
        horizontal_relative_from: &str,
        vertical_relative_from: &str,
        horizontal_offset: Option<&Bound<'_, PyAny>>,
        vertical_offset: Option<&Bound<'_, PyAny>>,
        horizontal_alignment: Option<&str>,
        vertical_alignment: Option<&str>,
        distances: Option<&Bound<'_, PyAny>>,
        relative_height: u32,
    ) -> PyResult<Self> {
        let horizontal =
            checked_section_length(horizontal_offset, "picture horizontal offset")?.unwrap_or(0);
        let vertical =
            checked_section_length(vertical_offset, "picture vertical offset")?.unwrap_or(0);
        let crop = crop
            .map(|crop| {
                let values = crop.cast::<PyTuple>().map_err(|_| {
                    PyTypeError::new_err("picture crop must be a four-number tuple")
                })?;
                if values.len() != 4 {
                    return Err(PyValueError::new_err("picture crop must have four values"));
                }
                let mut out = [0; 4];
                for (index, value) in values.iter().enumerate() {
                    if value.is_instance_of::<PyBool>() {
                        return Err(PyTypeError::new_err(
                            "picture crop values must be numbers, not bool",
                        ));
                    }
                    let value = value.extract::<f64>()?;
                    if !value.is_finite() || !(0.0..1.0).contains(&value) {
                        return Err(PyValueError::new_err(
                            "picture crop values must be finite fractions from zero up to one",
                        ));
                    }
                    out[index] = (value * 100_000.0).trunc() as i32;
                }
                if out[0] + out[2] >= 100_000 || out[1] + out[3] >= 100_000 {
                    return Err(PyValueError::new_err(
                        "picture crop must leave a visible rectangle",
                    ));
                }
                Ok(rdocx::PictureCrop {
                    left: out[0],
                    top: out[1],
                    right: out[2],
                    bottom: out[3],
                })
            })
            .transpose()?;
        let mut distance = [0; 4];
        if let Some(distances) = distances {
            let values = distances.cast::<PyTuple>().map_err(|_| {
                PyTypeError::new_err("picture distances must be a four-length tuple")
            })?;
            if values.len() != 4 {
                return Err(PyValueError::new_err(
                    "picture distances must have four lengths",
                ));
            }
            for (index, value) in values.iter().enumerate() {
                distance[index] =
                    checked_section_length(Some(&value), "picture wrap distance")?.unwrap();
                if distance[index] < 0 {
                    return Err(PyValueError::new_err(
                        "picture wrap distances cannot be negative",
                    ));
                }
            }
        }
        let h = match horizontal_relative_from {
            "page" => rdocx::DrawingHorizontalRelativeFrom::Page,
            "margin" => rdocx::DrawingHorizontalRelativeFrom::Margin,
            "column" => rdocx::DrawingHorizontalRelativeFrom::Column,
            "character" => rdocx::DrawingHorizontalRelativeFrom::Character,
            "left_margin" => rdocx::DrawingHorizontalRelativeFrom::LeftMargin,
            "right_margin" => rdocx::DrawingHorizontalRelativeFrom::RightMargin,
            "inside_margin" => rdocx::DrawingHorizontalRelativeFrom::InsideMargin,
            "outside_margin" => rdocx::DrawingHorizontalRelativeFrom::OutsideMargin,
            _ => {
                return Err(PyValueError::new_err(
                    "unsupported horizontal picture frame",
                ));
            }
        };
        let v = match vertical_relative_from {
            "page" => rdocx::DrawingVerticalRelativeFrom::Page,
            "margin" => rdocx::DrawingVerticalRelativeFrom::Margin,
            "paragraph" => rdocx::DrawingVerticalRelativeFrom::Paragraph,
            "line" => rdocx::DrawingVerticalRelativeFrom::Line,
            "top_margin" => rdocx::DrawingVerticalRelativeFrom::TopMargin,
            "bottom_margin" => rdocx::DrawingVerticalRelativeFrom::BottomMargin,
            "inside_margin" => rdocx::DrawingVerticalRelativeFrom::InsideMargin,
            "outside_margin" => rdocx::DrawingVerticalRelativeFrom::OutsideMargin,
            _ => return Err(PyValueError::new_err("unsupported vertical picture frame")),
        };
        let ha = horizontal_alignment
            .map(|value| match value {
                "left" => Ok(rdocx::DrawingHorizontalAlignment::Left),
                "center" => Ok(rdocx::DrawingHorizontalAlignment::Center),
                "right" => Ok(rdocx::DrawingHorizontalAlignment::Right),
                "inside" => Ok(rdocx::DrawingHorizontalAlignment::Inside),
                "outside" => Ok(rdocx::DrawingHorizontalAlignment::Outside),
                _ => Err(PyValueError::new_err(
                    "unsupported horizontal picture alignment",
                )),
            })
            .transpose()?;
        let va = vertical_alignment
            .map(|value| match value {
                "top" => Ok(rdocx::DrawingVerticalAlignment::Top),
                "center" => Ok(rdocx::DrawingVerticalAlignment::Center),
                "bottom" => Ok(rdocx::DrawingVerticalAlignment::Bottom),
                "inside" => Ok(rdocx::DrawingVerticalAlignment::Inside),
                "outside" => Ok(rdocx::DrawingVerticalAlignment::Outside),
                _ => Err(PyValueError::new_err(
                    "unsupported vertical picture alignment",
                )),
            })
            .transpose()?;
        if (ha.is_some() && horizontal != 0) || (va.is_some() && vertical != 0) {
            return Err(PyValueError::new_err(
                "picture alignment and offset conflict",
            ));
        }
        let anchor = if placement == "inline" {
            if horizontal != 0
                || vertical != 0
                || ha.is_some()
                || va.is_some()
                || distance != [0; 4]
                || relative_height != 0
                || horizontal_relative_from != "page"
                || vertical_relative_from != "page"
            {
                return Err(PyValueError::new_err(
                    "inline pictures cannot have anchor placement operands",
                ));
            }
            None
        } else {
            let wrap = match placement {
                "square" => rdocx::DrawingWrap::Square,
                "tight" => rdocx::DrawingWrap::Tight,
                "top_and_bottom" => rdocx::DrawingWrap::TopAndBottom,
                "behind" | "in_front" => rdocx::DrawingWrap::None,
                _ => return Err(PyValueError::new_err("unsupported picture placement")),
            };
            Some(rdocx::PictureAnchor {
                horizontal_relative_from: h,
                horizontal_offset: rdocx::Length::emu(horizontal),
                horizontal_alignment: ha,
                vertical_relative_from: v,
                vertical_offset: rdocx::Length::emu(vertical),
                vertical_alignment: va,
                wrap,
                distance_top: rdocx::Length::emu(distance[0]),
                distance_right: rdocx::Length::emu(distance[1]),
                distance_bottom: rdocx::Length::emu(distance[2]),
                distance_left: rdocx::Length::emu(distance[3]),
                relative_height,
                behind_text: placement == "behind",
            })
        };
        Ok(Self {
            inner: rdocx::PictureOptions {
                width: rdocx::Length::emu(1),
                height: rdocx::Length::emu(1),
                crop,
                anchor,
                name,
                description,
                title,
                decorative,
            },
        })
    }
}

fn binary_stream_bytes(value: &Bound<'_, PyAny>, seek: bool) -> PyResult<Vec<u8>> {
    if seek {
        value.call_method1("seek", (0,)).map_err(|error| {
            if error.is_instance_of::<pyo3::exceptions::PyAttributeError>(value.py()) {
                PyTypeError::new_err(
                    "Document requires a seekable binary stream; use Document.from_bytes(stream.read())",
                )
            } else {
                error
            }
        })?;
    }
    let bytes = value.call_method0("read").map_err(|error| {
        if error.is_instance_of::<pyo3::exceptions::PyAttributeError>(value.py()) {
            PyTypeError::new_err(
                "use a binary stream, filesystem path or Document.from_bytes(bytes)",
            )
        } else {
            error
        }
    })?;
    bytes
        .cast::<PyBytes>()
        .map(|bytes| bytes.as_bytes().to_vec())
        .map_err(|_| {
            PyTypeError::new_err(
                "stream.read() must return binary bytes; use Document.from_bytes(bytes)",
            )
        })
}

fn open_document_input(py: Python<'_>, value: &Bound<'_, PyAny>) -> PyResult<rdocx::Document> {
    if let Ok(path) = value.extract::<PathBuf>() {
        return py
            .detach(|| {
                #[cfg(test)]
                fx304_native_mark("word-path-open", true);
                let opened = rdocx::Document::open(path);
                #[cfg(test)]
                fx304_native_mark("word-path-open", false);
                opened
            })
            .map_err(|error| rdocx_to_pyerr(py, error));
    }
    // Seek, read and the bytes check call Python, so they stay attached.
    let bytes = binary_stream_bytes(value, true)?;
    py.detach(|| {
        #[cfg(test)]
        fx304_native_mark("word-stream-open", true);
        let opened = rdocx::Document::from_bytes(&bytes);
        #[cfg(test)]
        fx304_native_mark("word-stream-open", false);
        opened
    })
    .map_err(|error| rdocx_to_pyerr(py, error))
}

fn checked_heading_level(value: &Bound<'_, PyAny>) -> PyResult<i64> {
    if value.is_instance_of::<PyBool>() {
        return Err(PyTypeError::new_err(
            "heading level must be an integer from 0 through 9, not bool",
        ));
    }
    value.extract()
}

pub(crate) fn picture_input(
    image: &Bound<'_, PyAny>,
    filename: Option<&str>,
) -> PyResult<(Vec<u8>, String)> {
    if let Ok(bytes) = image.cast::<PyBytes>() {
        return Ok((
            bytes.as_bytes().to_vec(),
            filename.unwrap_or("picture").to_owned(),
        ));
    }
    let path = match image.extract::<PathBuf>() {
        Ok(path) => path,
        Err(_) => {
            return Ok((
                binary_stream_bytes(image, false)?,
                filename.unwrap_or("picture").to_owned(),
            ));
        }
    };
    let bytes = std::fs::read(&path)
        .map_err(|error| pyo3::exceptions::PyOSError::new_err(error.to_string()))?;
    Ok((
        bytes,
        filename.map(str::to_owned).unwrap_or_else(|| {
            path.file_name()
                .unwrap_or_default()
                .to_string_lossy()
                .into_owned()
        }),
    ))
}

/// A frozen physical picture, bound to one document and captured revision.
#[pyclass(name = "Picture", frozen, skip_from_py_object)]
pub struct PyPicture {
    pub(crate) inner: rdocx::PictureOccurrence,
    pub(crate) binding: oxml_py_support::ContentPath,
}

#[pymethods]
impl PyPicture {
    #[getter]
    fn width(&self) -> i64 {
        self.inner.width
    }
    #[getter]
    fn height(&self) -> i64 {
        self.inner.height
    }
    #[getter]
    fn relationship_id(&self) -> &str {
        &self.inner.relationship_id
    }
    #[getter]
    fn media_part_name(&self) -> Option<&str> {
        self.inner.media_part_name.as_deref()
    }
    #[getter]
    fn external_url(&self) -> Option<&str> {
        self.inner.external_url.as_deref()
    }
    #[getter]
    fn content_type(&self) -> &str {
        &self.inner.content_type
    }
    #[getter]
    fn description(&self) -> Option<&str> {
        self.inner.description.as_deref()
    }
    #[getter]
    fn title(&self) -> Option<&str> {
        self.inner.title.as_deref()
    }
    #[getter]
    fn name(&self) -> Option<&str> {
        self.inner.name.as_deref()
    }
    #[getter]
    fn decorative(&self) -> bool {
        self.inner.decorative
    }
    #[getter]
    fn anchored(&self) -> bool {
        self.inner.anchored
    }
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.inner.bytes)
    }
    #[getter]
    fn story(&self) -> PyStory {
        let mut story = story_snapshot(self.inner.location.story());
        story.binding = Some(self.binding.clone());
        story
    }
    #[getter]
    fn location(&self) -> PyContentLocation {
        let mut story = story_snapshot(self.inner.location.story());
        story.binding = Some(self.binding.clone());
        PyContentLocation {
            story,
            kind: "paragraph".into(),
            index_path: self.inner.location.index_path().to_vec(),
            is_end: false,
        }
    }
    #[getter]
    fn occurrence(&self) -> usize {
        self.inner.ordinal
    }
}

#[pyclass(name = "RunPosition", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct PyRunPosition {
    pub body_index: usize,
    pub run_index: usize,
}

#[pymethods]
impl PyRunPosition {
    #[new]
    #[pyo3(signature = (*, body_index, run_index))]
    fn new(body_index: usize, run_index: usize) -> Self {
        Self {
            body_index,
            run_index,
        }
    }
}

impl From<PyRunPosition> for rdocx::RunPosition {
    fn from(value: PyRunPosition) -> Self {
        Self {
            body_index: value.body_index,
            run_index: value.run_index,
        }
    }
}

#[pyclass(name = "RunRange", frozen, eq, skip_from_py_object)]
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct PyRunRange {
    start: PyRunPosition,
    end: PyRunPosition,
}

#[pymethods]
impl PyRunRange {
    #[new]
    #[pyo3(signature = (*, start, end))]
    fn new(start: PyRef<'_, PyRunPosition>, end: PyRef<'_, PyRunPosition>) -> Self {
        Self {
            start: *start,
            end: *end,
        }
    }

    #[getter]
    fn start(&self) -> PyRunPosition {
        self.start
    }

    #[getter]
    fn end(&self) -> PyRunPosition {
        self.end
    }
}

impl From<PyRunRange> for rdocx::RunRange {
    fn from(value: PyRunRange) -> Self {
        Self {
            start: value.start.into(),
            end: value.end.into(),
        }
    }
}

impl From<rdocx::RunRange> for PyRunRange {
    fn from(value: rdocx::RunRange) -> Self {
        let position = |position: rdocx::RunPosition| PyRunPosition {
            body_index: position.body_index,
            run_index: position.run_index,
        };
        Self {
            start: position(value.start),
            end: position(value.end),
        }
    }
}

#[pyclass(name = "Bookmark", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyBookmark {
    id: Option<i32>,
    name: Option<String>,
    range: Option<PyRunRange>,
    direct_range: Option<PyRunRange>,
    text: String,
    issue: Option<String>,
}

#[pymethods]
impl PyBookmark {
    #[new]
    #[pyo3(signature = (*, id, name, range, direct_range, text, issue))]
    fn new(
        id: Option<i32>,
        name: Option<String>,
        range: Option<PyRef<'_, PyRunRange>>,
        direct_range: Option<PyRef<'_, PyRunRange>>,
        text: String,
        issue: Option<String>,
    ) -> Self {
        Self {
            id,
            name,
            range: range.map(|range| *range),
            direct_range: direct_range.map(|range| *range),
            text,
            issue,
        }
    }

    #[getter]
    fn id(&self) -> Option<i32> {
        self.id
    }

    #[getter]
    fn name(&self) -> Option<&str> {
        self.name.as_deref()
    }

    #[getter]
    fn range(&self) -> Option<PyRunRange> {
        self.range
    }

    #[getter]
    fn direct_range(&self) -> Option<PyRunRange> {
        self.direct_range
    }

    #[getter]
    fn text(&self) -> &str {
        &self.text
    }

    #[getter]
    fn issue(&self) -> Option<&str> {
        self.issue.as_deref()
    }
}

#[pyclass(name = "Comment", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone)]
pub struct PyComment {
    pub id: i32,
    pub author: Option<String>,
    pub initials: Option<String>,
    pub date: Option<String>,
    pub text: String,
    pub parent_id: Option<i32>,
    pub resolved: Option<bool>,
    pub anchor_text: Option<String>,
    pub anchor: Option<PyStoryRunRange>,
    pub anchor_issue: Option<String>,
}

// Preserve the established metadata value equality. Derived anchor snapshots
// carry document revisions and do not change the identity of a comment record.
impl PartialEq for PyComment {
    fn eq(&self, other: &Self) -> bool {
        self.id == other.id
            && self.author == other.author
            && self.initials == other.initials
            && self.date == other.date
            && self.text == other.text
            && self.parent_id == other.parent_id
            && self.resolved == other.resolved
    }
}

impl Eq for PyComment {}

#[pymethods]
impl PyComment {
    #[new]
    #[pyo3(signature = (*, id, author, initials, date, text, parent_id, resolved, anchor_text=None, anchor=None, anchor_issue=None))]
    #[allow(clippy::too_many_arguments)] // Preserve seven original fields plus optional anchor snapshots.
    fn new(
        id: i32,
        author: Option<String>,
        initials: Option<String>,
        date: Option<String>,
        text: String,
        parent_id: Option<i32>,
        resolved: Option<bool>,
        anchor_text: Option<String>,
        anchor: Option<PyRef<'_, PyStoryRunRange>>,
        anchor_issue: Option<String>,
    ) -> Self {
        Self {
            anchor_text,
            anchor: anchor.map(|range| (*range).clone()),
            anchor_issue,
            id,
            author,
            initials,
            date,
            text,
            parent_id,
            resolved,
        }
    }
}

#[pyclass(
    name = "ComparisonDiagnostic",
    frozen,
    get_all,
    eq,
    skip_from_py_object
)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyComparisonDiagnostic {
    pub location: String,
    pub message: String,
}

#[pymethods]
impl PyComparisonDiagnostic {
    #[new]
    #[pyo3(signature = (*, location, message))]
    fn new(location: String, message: String) -> Self {
        Self { location, message }
    }
}

#[pyclass(name = "SvgDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PySvgDiagnostic {
    pub path: String,
    pub message: String,
}

#[pymethods]
impl PySvgDiagnostic {
    #[new]
    #[pyo3(signature = (*, path, message))]
    fn new(path: String, message: String) -> Self {
        Self { path, message }
    }
}

#[pyclass(name = "SvgRenderResult", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PySvgRenderResult {
    svg: String,
    diagnostics: Vec<PySvgDiagnostic>,
}

#[pymethods]
impl PySvgRenderResult {
    #[new]
    #[pyo3(signature = (*, svg, diagnostics))]
    fn new(svg: String, diagnostics: Vec<PyRef<'_, PySvgDiagnostic>>) -> Self {
        Self {
            svg,
            diagnostics: diagnostics
                .iter()
                .map(|diagnostic| (**diagnostic).clone())
                .collect(),
        }
    }

    #[getter]
    fn svg(&self) -> &str {
        &self.svg
    }

    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.diagnostics.iter().cloned())
    }
}

#[pyclass(name = "BoundingBox", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, Copy, PartialEq)]
pub struct PyBoundingBox {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

#[pymethods]
impl PyBoundingBox {
    #[new]
    #[pyo3(signature = (*, x, y, width, height))]
    fn new(x: f64, y: f64, width: f64, height: f64) -> Self {
        Self {
            x,
            y,
            width,
            height,
        }
    }
}

#[pyclass(name = "LayoutFragment", frozen, eq, skip_from_py_object)]
#[derive(Clone, Copy, PartialEq)]
pub struct PyLayoutFragment {
    body_index: usize,
    physical_page: usize,
    displayed_page: usize,
    bounds: PyBoundingBox,
}

#[pymethods]
impl PyLayoutFragment {
    #[new]
    #[pyo3(signature = (*, body_index, physical_page, displayed_page, bounds))]
    fn new(
        body_index: usize,
        physical_page: usize,
        displayed_page: usize,
        bounds: PyRef<'_, PyBoundingBox>,
    ) -> Self {
        Self {
            body_index,
            physical_page,
            displayed_page,
            bounds: *bounds,
        }
    }

    #[getter]
    fn body_index(&self) -> usize {
        self.body_index
    }

    #[getter]
    fn physical_page(&self) -> usize {
        self.physical_page
    }

    #[getter]
    fn displayed_page(&self) -> usize {
        self.displayed_page
    }

    #[getter]
    fn bounds(&self) -> PyBoundingBox {
        self.bounds
    }
}

#[pyclass(name = "LayoutPage", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, Copy, PartialEq)]
pub struct PyLayoutPage {
    pub page_number: usize,
    pub displayed_page_number: usize,
    pub width: f64,
    pub height: f64,
}

#[pymethods]
impl PyLayoutPage {
    #[new]
    #[pyo3(signature = (*, page_number, displayed_page_number, width, height))]
    fn new(page_number: usize, displayed_page_number: usize, width: f64, height: f64) -> Self {
        Self {
            page_number,
            displayed_page_number,
            width,
            height,
        }
    }
}

#[pyclass(name = "TocRebuildReport", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyTocRebuildReport {
    entry_count: usize,
    bookmark_count: usize,
    diagnostics: Vec<String>,
}

#[pyclass(
    name = "LayoutBackedFieldUpdateReport",
    frozen,
    eq,
    skip_from_py_object
)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyLayoutBackedFieldUpdateReport {
    page_fields: usize,
    num_pages_fields: usize,
    page_reference_fields: usize,
    section_fields: usize,
    section_pages_fields: usize,
    diagnostics: Vec<String>,
}

#[pyclass(name = "FieldEvaluation", frozen, get_all, skip_from_py_object)]
pub struct PyFieldEvaluation {
    field_index: usize,
    instruction: String,
    cached_result: String,
    outcome: Py<PyDict>,
}

#[pyclass(name = "FieldsUpdateReport", frozen, get_all, skip_from_py_object)]
pub struct PyFieldsUpdateReport {
    ordinary_updated: usize,
    layout: Py<PyLayoutBackedFieldUpdateReport>,
    evaluations: Py<PyTuple>,
    diagnostics: Py<PyTuple>,
    total_updated: usize,
    saved_cache_scope: String,
}

#[pyclass(name = "Revision", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyRevision {
    pub id: i32,
    pub author: String,
    pub timestamp: Option<String>,
    pub kind: String,
    pub story: Option<PyStory>,
    pub text: String,
}

#[pymethods]
impl PyRevision {
    #[new]
    #[pyo3(signature = (*, id, author, timestamp, kind, story=None, text=String::new()), text_signature = "(*, id, author, timestamp, kind, story=None, text='')")]
    fn new(
        id: i32,
        author: String,
        timestamp: Option<String>,
        kind: String,
        story: Option<PyRef<'_, PyStory>>,
        text: String,
    ) -> Self {
        Self {
            id,
            author,
            timestamp,
            kind,
            story: story.map(|story| story.clone()),
            text,
        }
    }
}

fn revision_kind_name(kind: rdocx::RevisionKind) -> &'static str {
    match kind {
        rdocx::RevisionKind::Insertion => "insertion",
        rdocx::RevisionKind::Deletion => "deletion",
        rdocx::RevisionKind::MoveFrom => "move_from",
        rdocx::RevisionKind::MoveTo => "move_to",
        rdocx::RevisionKind::RunPropertyChange => "run_property_change",
        rdocx::RevisionKind::ParagraphPropertyChange => "paragraph_property_change",
        rdocx::RevisionKind::TablePropertyChange => "table_property_change",
        rdocx::RevisionKind::SectionPropertyChange => "section_property_change",
    }
}

#[pyclass(name = "Story", frozen, eq, skip_from_py_object)]
#[derive(Clone)]
pub struct PyStory {
    pub kind: String,
    pub part_name: String,
    pub owner_index: usize,
    binding: Option<oxml_py_support::ContentPath>,
}

#[pymethods]
impl PyStory {
    #[getter]
    fn kind(&self) -> &str {
        &self.kind
    }
    #[getter]
    fn part_name(&self) -> &str {
        &self.part_name
    }
    #[getter]
    fn owner_index(&self) -> usize {
        self.owner_index
    }
    #[new]
    #[pyo3(signature = (*, kind, part_name, owner_index))]
    fn new(kind: String, part_name: String, owner_index: usize) -> Self {
        Self {
            kind,
            part_name,
            owner_index,
            binding: None,
        }
    }
}

#[pyclass(name = "StoryItem", frozen, eq, skip_from_py_object)]
#[derive(Clone)]
pub struct PyStoryItem {
    story: PyStory,
    kind: String,
    index_path: Vec<usize>,
    direct_body_index: Option<usize>,
    text: Option<String>,
    xml: Vec<u8>,
    revision: u64,
    binding: Option<oxml_py_support::ContentPath>,
    /// The document that listed this item. A caller-built item has none.
    document: Option<std::sync::Arc<Py<PyDocument>>>,
}

#[pymethods]
impl PyStoryItem {
    #[new]
    #[pyo3(signature = (*, story, kind, index_path, text, xml=None, direct_body_index=None, revision=0))]
    fn new(
        story: PyRef<'_, PyStory>,
        kind: String,
        index_path: Vec<usize>,
        text: Option<String>,
        xml: Option<&[u8]>,
        direct_body_index: Option<usize>,
        revision: u64,
    ) -> Self {
        Self {
            story: story.clone(),
            kind,
            index_path,
            direct_body_index,
            text,
            xml: xml.unwrap_or_default().to_vec(),
            revision,
            binding: None,
            document: None,
        }
    }

    #[getter]
    fn story(&self) -> PyStory {
        self.story.clone()
    }

    #[getter]
    fn kind(&self) -> &str {
        &self.kind
    }

    #[getter]
    fn index_path<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.index_path.iter().copied())
    }

    #[getter]
    fn direct_body_index(&self) -> Option<usize> {
        self.direct_body_index
    }

    #[getter]
    fn text(&self) -> Option<&str> {
        self.text.as_deref()
    }

    #[getter]
    fn xml<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.xml)
    }

    #[getter]
    fn revision(&self) -> u64 {
        self.revision
    }

    /// A paragraph handle for this paragraph item, or `None` for another kind
    /// or an item that was not read from a document.
    #[getter]
    fn paragraph(&self, py: Python<'_>) -> PyResult<Option<Py<PyParagraph>>> {
        let (Some(document), "paragraph", [index, ..]) = (
            &self.document,
            self.kind.as_str(),
            self.index_path.as_slice(),
        ) else {
            return Ok(None);
        };
        let document = document.clone_ref(py);
        let (location, path) = {
            let owner = document.try_borrow(py)?;
            let location = owner.native_location(py, self)?;
            let path = owner.revisions.capture(smallvec![PathSeg::Para(*index)]);
            (location, path)
        };
        Py::new(
            py,
            PyParagraph::for_story(document, path, location).bind_current(py, None)?,
        )
        .map(Some)
    }
}

#[pyclass(name = "StoryRunPosition", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyStoryRunPosition {
    item: PyStoryItem,
    run_index: usize,
}

#[pymethods]
impl PyStoryRunPosition {
    /// Take a `StoryItem`, or a `Paragraph` handle, which also reaches a
    /// paragraph inside a block content control.
    #[new]
    #[pyo3(signature = (*, item = None, run_index, paragraph = None))]
    fn new(
        py: Python<'_>,
        item: Option<PyRef<'_, PyStoryItem>>,
        run_index: usize,
        paragraph: Option<PyRef<'_, PyParagraph>>,
    ) -> PyResult<Self> {
        let item = match (item, paragraph) {
            (Some(item), None) => item.clone(),
            (None, Some(paragraph)) => PyDocument::paragraph_story_item(py, &paragraph)?,
            _ => {
                return Err(PyTypeError::new_err(
                    "StoryRunPosition takes exactly one of item and paragraph",
                ));
            }
        };
        Ok(Self { item, run_index })
    }

    #[getter]
    fn item(&self) -> PyStoryItem {
        self.item.clone()
    }

    #[getter]
    fn run_index(&self) -> usize {
        self.run_index
    }
}

#[pyclass(name = "StoryRunRange", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyStoryRunRange {
    start: PyStoryRunPosition,
    end: PyStoryRunPosition,
}

#[pymethods]
impl PyStoryRunRange {
    #[new]
    #[pyo3(signature = (*, start, end))]
    fn new(start: PyRef<'_, PyStoryRunPosition>, end: PyRef<'_, PyStoryRunPosition>) -> Self {
        Self {
            start: start.clone(),
            end: end.clone(),
        }
    }

    #[getter]
    fn start(&self) -> PyStoryRunPosition {
        self.start.clone()
    }

    #[getter]
    fn end(&self) -> PyStoryRunPosition {
        self.end.clone()
    }
}

#[pyclass(name = "ContentFragment", frozen, skip_from_py_object)]
pub struct PyContentFragment {
    inner: rdocx::ContentFragment,
}

#[pymethods]
impl PyContentFragment {
    #[getter]
    fn kind(&self) -> &'static str {
        story_item_kind_name(self.inner.kind())
    }
}

#[pyclass(name = "Hyperlink", frozen, eq, skip_from_py_object)]
#[derive(Clone)]
pub struct PyHyperlink {
    story: PyStory,
    index_path: Vec<usize>,
    text: String,
    url: Option<String>,
    anchor: Option<String>,
    relationship_id: Option<String>,
    /// The position among the native `story_links` of `story`, which
    /// selects one of several identical links, and the story's link layout
    /// when the snapshot was taken. A constructed record has neither.
    position: Option<(usize, u64)>,
    owner: Option<(ContentPath, RevisionState)>,
}

/// Equality covers the public fields only, so a snapshot equals a record
/// rebuilt from them.
impl PartialEq for PyHyperlink {
    fn eq(&self, other: &Self) -> bool {
        self.story == other.story
            && self.index_path == other.index_path
            && self.text == other.text
            && self.url == other.url
            && self.anchor == other.anchor
            && self.relationship_id == other.relationship_id
    }
}

impl Eq for PyHyperlink {}

/// A digest of one story's link layout: the item path and text of every link
/// in order. Retargeting a link keeps it, and adding or removing one changes it.
fn story_link_layout<'a>(links: impl IntoIterator<Item = (&'a [usize], &'a str)>) -> u64 {
    let mut hasher = DefaultHasher::new();
    for (index_path, text) in links {
        index_path.hash(&mut hasher);
        text.hash(&mut hasher);
    }
    hasher.finish()
}

#[pymethods]
impl PyHyperlink {
    #[new]
    #[pyo3(signature = (*, story, index_path, text, url, anchor, relationship_id))]
    fn new(
        story: PyRef<'_, PyStory>,
        index_path: Vec<usize>,
        text: String,
        url: Option<String>,
        anchor: Option<String>,
        relationship_id: Option<String>,
    ) -> Self {
        Self {
            story: story.clone(),
            index_path,
            text,
            url,
            anchor,
            relationship_id,
            position: None,
            owner: None,
        }
    }

    #[getter]
    fn story(&self) -> PyStory {
        self.story.clone()
    }

    #[getter]
    fn index_path<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.index_path.iter().copied())
    }

    #[getter]
    fn text(&self) -> &str {
        &self.text
    }

    #[getter]
    fn url(&self) -> Option<&str> {
        self.url.as_deref()
    }

    #[getter]
    fn anchor(&self) -> Option<&str> {
        self.anchor.as_deref()
    }

    #[getter]
    fn relationship_id(&self) -> Option<&str> {
        self.relationship_id.as_deref()
    }
}

#[pyclass(name = "HeaderFooterVariant", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyHeaderFooterVariant {
    section_index: usize,
    kind: String,
    variant: String,
    story: Option<PyStory>,
    source_section: Option<usize>,
    inherited: bool,
}

#[pymethods]
impl PyHeaderFooterVariant {
    #[new]
    #[pyo3(signature = (*, section_index, kind, variant, story, source_section, inherited))]
    fn new(
        section_index: usize,
        kind: String,
        variant: String,
        story: Option<PyRef<'_, PyStory>>,
        source_section: Option<usize>,
        inherited: bool,
    ) -> Self {
        Self {
            section_index,
            kind,
            variant,
            story: story.map(|value| value.clone()),
            source_section,
            inherited,
        }
    }

    #[getter]
    fn section_index(&self) -> usize {
        self.section_index
    }

    #[getter]
    fn kind(&self) -> &str {
        &self.kind
    }

    #[getter]
    fn variant(&self) -> &str {
        &self.variant
    }

    #[getter]
    fn story(&self) -> Option<PyStory> {
        self.story.clone()
    }

    #[getter]
    fn source_section(&self) -> Option<usize> {
        self.source_section
    }

    #[getter]
    fn inherited(&self) -> bool {
        self.inherited
    }
}

#[pyclass(name = "SectionHandle")]
pub struct PySectionHandle {
    document: Py<PyDocument>,
    index: usize,
    path: oxml_py_support::ContentPath,
    owner: RevisionState,
}

impl PySectionHandle {
    fn validate(&self, py: Python<'_>) -> PyResult<()> {
        let document = self.document.try_borrow(py)?;
        self.path
            .validate_scopes(
                &document.revisions,
                "section",
                "Re-fetch it with document.section(index).",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
        if !document.owners.iter().any(|owner| {
            owner.owner.same_state(&self.owner)
                && matches!(owner.location,WordOwnerLocation::Section(index) if index==self.index)
        }) {
            return Err(PyValueError::new_err(
                "section physical owner is no longer current",
            ));
        }
        if self.index >= document.inner.section_count() {
            return Err(PyIndexError::new_err("section index out of range"));
        }
        Ok(())
    }

    fn snapshot(&self, py: Python<'_>) -> PyResult<PySection> {
        self.validate(py)?;
        Ok(section_snapshot(
            self.document
                .try_borrow(py)?
                .inner
                .section(self.index)
                .expect("validated section"),
        ))
    }

    fn geometry(&mut self, py: Python<'_>, name: &str, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.validate(py)?;
        let value = checked_section_length(Some(&value), name)?
            .map(|emu| crate::length_object(py, rdocx::Length::emu(emu)))
            .transpose()?;
        let mut document = self.document.try_borrow_mut(py)?;
        document.update_section(
            py,
            self.index,
            None,
            if name == "page_width" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "page_height" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "margin_top" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "margin_right" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "margin_bottom" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "margin_left" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "gutter" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            None,
            None,
            None,
            if name == "header_distance" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            if name == "footer_distance" {
                value.as_ref().map(|value| value.bind(py).clone())
            } else {
                None
            },
            None,
            None,
        )?;
        Ok(())
    }

    fn furniture(
        &self,
        py: Python<'_>,
        kind: rdocx::HeaderFooterKind,
        variant: rdocx::HdrFtrType,
    ) -> PyResult<PyHeaderFooter> {
        self.validate(py)?;
        Ok(PyHeaderFooter {
            document: self.document.clone_ref(py),
            index: self.index,
            kind,
            variant,
            path: self
                .document
                .try_borrow(py)?
                .capture_owner(
                    &WordOwnerLocation::Section(self.index),
                    self.path.segs.clone(),
                    WordView::Content,
                    None,
                )?
                .0,
        })
    }
}

#[pymethods]
impl PySectionHandle {
    #[getter]
    fn element<'py>(slf: &Bound<'py, Self>) -> Bound<'py, Self> {
        slf.clone()
    }

    #[getter]
    fn xml(&self, py: Python<'_>) -> PyResult<String> {
        self.validate(py)?;
        let bytes = self
            .document
            .try_borrow(py)?
            .inner
            .section_properties_xml(self.index)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        String::from_utf8(bytes).map_err(|error| PyValueError::new_err(error.to_string()))
    }

    fn replace_xml(&self, py: Python<'_>, xml: &str) -> PyResult<()> {
        self.validate(py)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .replace_section_properties_xml(self.index, xml)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        document.publish_owner_candidate(
            py,
            candidate,
            "Section.replace_xml",
            WordPublication::ElementXml(WordOwnerLocation::Section(self.index)),
        )
    }

    #[getter]
    fn page_width(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.page_width)
    }
    #[setter]
    fn set_page_width(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "page_width", value)
    }
    #[getter]
    fn page_height(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.page_height)
    }
    #[setter]
    fn set_page_height(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "page_height", value)
    }
    #[getter]
    fn margin_top(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_top)
    }
    #[setter]
    fn set_margin_top(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_top", value)
    }
    #[getter]
    fn margin_right(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_right)
    }
    #[setter]
    fn set_margin_right(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_right", value)
    }
    #[getter]
    fn margin_bottom(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_bottom)
    }
    #[setter]
    fn set_margin_bottom(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_bottom", value)
    }
    #[getter]
    fn margin_left(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_left)
    }
    #[setter]
    fn set_margin_left(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_left", value)
    }
    #[getter]
    fn top_margin(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_top)
    }
    #[setter]
    fn set_top_margin(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_top", value)
    }
    #[getter]
    fn right_margin(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_right)
    }
    #[setter]
    fn set_right_margin(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_right", value)
    }
    #[getter]
    fn bottom_margin(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_bottom)
    }
    #[setter]
    fn set_bottom_margin(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_bottom", value)
    }
    #[getter]
    fn left_margin(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.margin_left)
    }
    #[setter]
    fn set_left_margin(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "margin_left", value)
    }
    #[getter]
    fn gutter(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.gutter)
    }
    #[setter]
    fn set_gutter(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "gutter", value)
    }
    #[getter]
    fn header_distance(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.header_distance)
    }
    #[setter]
    fn set_header_distance(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "header_distance", value)
    }
    #[getter]
    fn footer_distance(&self, py: Python<'_>) -> PyResult<Option<i64>> {
        Ok(self.snapshot(py)?.footer_distance)
    }
    #[setter]
    fn set_footer_distance(&mut self, py: Python<'_>, value: Bound<'_, PyAny>) -> PyResult<()> {
        self.geometry(py, "footer_distance", value)
    }
    #[getter]
    fn orientation(&self, py: Python<'_>) -> PyResult<Option<String>> {
        Ok(self.snapshot(py)?.orientation)
    }
    #[setter]
    fn set_orientation(&mut self, py: Python<'_>, value: &str) -> PyResult<()> {
        self.validate(py)?;
        self.document.try_borrow_mut(py)?.update_section(
            py,
            self.index,
            Some(value),
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        )?;
        Ok(())
    }
    #[getter]
    fn different_first_page_header_footer(&self, py: Python<'_>) -> PyResult<bool> {
        Ok(self.snapshot(py)?.different_first_page.unwrap_or(false))
    }
    #[setter]
    fn set_different_first_page_header_footer(
        &mut self,
        py: Python<'_>,
        value: bool,
    ) -> PyResult<()> {
        self.validate(py)?;
        self.document.try_borrow_mut(py)?.update_section(
            py,
            self.index,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            Some(value),
            None,
        )?;
        Ok(())
    }
    #[pyo3(signature = (family, *, format="decimal", start=None, restart="continuous", placement=None))]
    fn set_note_policy(
        &mut self,
        py: Python<'_>,
        family: &str,
        format: &str,
        start: Option<&Bound<'_, PyAny>>,
        restart: &str,
        placement: Option<&str>,
    ) -> PyResult<()> {
        self.validate(py)?;
        let (family, policy) = checked_note_policy(family, format, start, restart, placement)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .section_mut(self.index)
            .ok_or_else(|| PyIndexError::new_err("section index out of range"))?
            .set_note_policy(family, policy)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        candidate
            .to_bytes()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "SectionHandle.set_note_policy",
            crate::document::WordPublication::Conservative,
        )?;
        let (next, next_owner) = document.capture_prepared_owner(
            &prepared,
            &WordOwnerLocation::Section(self.index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        self.owner = next_owner;
        Ok(())
    }

    #[pyo3(signature = (edge, *, style="single", width=8, space=0, color="000000"))]
    fn set_page_border(
        &mut self,
        py: Python<'_>,
        edge: &str,
        style: &str,
        width: u32,
        space: u32,
        color: &str,
    ) -> PyResult<()> {
        self.validate(py)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .section_mut(self.index)
            .ok_or_else(|| PyIndexError::new_err("section index out of range"))?
            .set_page_border(edge, style, width, space, color)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        candidate
            .saves_as(&candidate)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "SectionHandle.set_page_border",
            crate::document::WordPublication::Conservative,
        )?;
        let (next, next_owner) = document.capture_prepared_owner(
            &prepared,
            &WordOwnerLocation::Section(self.index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        self.owner = next_owner;
        Ok(())
    }

    /// Author actual DrawingML text, with styled real text in both representations.
    #[allow(clippy::too_many_arguments)] // Keep explicit checked public watermark operands.
    #[pyo3(signature = (text, *, width, height, font_size, variant="default", rotation=315.0, color="D9D9D9", font_family="Calibri", opacity=0.5))]
    fn set_text_watermark(
        &mut self,
        py: Python<'_>,
        text: &str,
        width: &Bound<'_, PyAny>,
        height: &Bound<'_, PyAny>,
        font_size: &Bound<'_, PyAny>,
        variant: &str,
        rotation: f64,
        color: &str,
        font_family: &str,
        opacity: f64,
    ) -> PyResult<()> {
        self.validate(py)?;
        let variant = match variant {
            "default" => rdocx::HdrFtrType::Default,
            "first" => rdocx::HdrFtrType::First,
            "even" => rdocx::HdrFtrType::Even,
            _ => {
                return Err(PyValueError::new_err(
                    "watermark variant must be default, first or even",
                ));
            }
        };
        let width = checked_section_length(Some(width), "watermark width")?.unwrap();
        let height = checked_section_length(Some(height), "watermark height")?.unwrap();
        let font_size = checked_section_length(Some(font_size), "watermark font size")?.unwrap();
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .set_drawingml_text_watermark_for(
                self.index,
                variant,
                text,
                rdocx::TextWatermarkOptions {
                    width: rdocx::Length::emu(width),
                    height: rdocx::Length::emu(height),
                    rotation_degrees: rotation,
                    color: color.to_owned(),
                    font_family: Some(font_family.to_owned()),
                    opacity,
                },
                rdocx::Length::emu(font_size),
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "SectionHandle.set_text_watermark",
            crate::document::WordPublication::Conservative,
        )?;
        let (next, next_owner) = document.capture_prepared_owner(
            &prepared,
            &WordOwnerLocation::Section(self.index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        self.owner = next_owner;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)] // Explicit checked watermark operands.
    #[pyo3(signature = (data, filename, *, width, height, variant="default", rotation=0.0, opacity=0.5))]
    fn set_image_watermark(
        &mut self,
        py: Python<'_>,
        data: &[u8],
        filename: &str,
        width: &Bound<'_, PyAny>,
        height: &Bound<'_, PyAny>,
        variant: &str,
        rotation: f64,
        opacity: f64,
    ) -> PyResult<()> {
        self.validate(py)?;
        let variant = match variant {
            "default" => rdocx::HdrFtrType::Default,
            "first" => rdocx::HdrFtrType::First,
            "even" => rdocx::HdrFtrType::Even,
            _ => {
                return Err(PyValueError::new_err(
                    "watermark variant must be default, first or even",
                ));
            }
        };
        let width = checked_section_length(Some(width), "watermark width")?.unwrap();
        let height = checked_section_length(Some(height), "watermark height")?.unwrap();
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .set_drawingml_image_watermark_for(
                self.index,
                variant,
                data,
                filename,
                rdocx::ImageWatermarkOptions {
                    width: rdocx::Length::emu(width),
                    height: rdocx::Length::emu(height),
                    rotation_degrees: rotation,
                    opacity,
                },
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "SectionHandle.set_image_watermark",
            crate::document::WordPublication::Conservative,
        )?;
        let (next, next_owner) = document.capture_prepared_owner(
            &prepared,
            &WordOwnerLocation::Section(self.index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        self.owner = next_owner;
        Ok(())
    }

    #[pyo3(signature = (*, variant="default"))]
    fn remove_watermark(&mut self, py: Python<'_>, variant: &str) -> PyResult<()> {
        self.validate(py)?;
        let variant = match variant {
            "default" => rdocx::HdrFtrType::Default,
            "first" => rdocx::HdrFtrType::First,
            "even" => rdocx::HdrFtrType::Even,
            _ => {
                return Err(PyValueError::new_err(
                    "watermark variant must be default, first or even",
                ));
            }
        };
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .remove_drawingml_watermark_for(self.index, variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "SectionHandle.remove_watermark",
            crate::document::WordPublication::Conservative,
        )?;
        let (next, next_owner) = document.capture_prepared_owner(
            &prepared,
            &WordOwnerLocation::Section(self.index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        self.owner = next_owner;
        Ok(())
    }

    #[getter]
    fn header(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(
            py,
            rdocx::HeaderFooterKind::Header,
            rdocx::HdrFtrType::Default,
        )
    }
    #[getter]
    fn first_page_header(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(
            py,
            rdocx::HeaderFooterKind::Header,
            rdocx::HdrFtrType::First,
        )
    }
    #[getter]
    fn even_page_header(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(py, rdocx::HeaderFooterKind::Header, rdocx::HdrFtrType::Even)
    }
    #[getter]
    fn footer(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(
            py,
            rdocx::HeaderFooterKind::Footer,
            rdocx::HdrFtrType::Default,
        )
    }
    #[getter]
    fn first_page_footer(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(
            py,
            rdocx::HeaderFooterKind::Footer,
            rdocx::HdrFtrType::First,
        )
    }
    #[getter]
    fn even_page_footer(&self, py: Python<'_>) -> PyResult<PyHeaderFooter> {
        self.furniture(py, rdocx::HeaderFooterKind::Footer, rdocx::HdrFtrType::Even)
    }
}

fn checked_note_policy(
    family: &str,
    format: &str,
    start: Option<&Bound<'_, PyAny>>,
    restart: &str,
    placement: Option<&str>,
) -> PyResult<(rdocx::NoteFamily, rdocx::NotePolicy)> {
    let family = match family {
        "footnote" => rdocx::NoteFamily::Footnote,
        "endnote" => rdocx::NoteFamily::Endnote,
        _ => {
            return Err(PyValueError::new_err(
                "note family must be footnote or endnote",
            ));
        }
    };
    let format = match format {
        "decimal" => rdocx::NoteNumberFormat::Decimal,
        "upperRoman" => rdocx::NoteNumberFormat::UpperRoman,
        "lowerRoman" => rdocx::NoteNumberFormat::LowerRoman,
        "upperLetter" => rdocx::NoteNumberFormat::UpperLetter,
        "lowerLetter" => rdocx::NoteNumberFormat::LowerLetter,
        _ => return Err(PyValueError::new_err("unsupported note number format")),
    };
    let start = match start {
        None => 1,
        Some(value) if value.is_instance_of::<PyBool>() => {
            return Err(PyTypeError::new_err(
                "note numbering start must be an integer, not bool",
            ));
        }
        Some(value) => value.extract::<u32>()?,
    };
    let restart = match restart {
        "continuous" => rdocx::NoteRestart::Continuous,
        "eachSect" => rdocx::NoteRestart::EachSection,
        "eachPage" => rdocx::NoteRestart::EachPage,
        _ => return Err(PyValueError::new_err("unsupported note restart")),
    };
    let placement = match placement {
        None if family == rdocx::NoteFamily::Footnote => rdocx::NotePlacement::PageBottom,
        None => rdocx::NotePlacement::DocumentEnd,
        Some("pageBottom") => rdocx::NotePlacement::PageBottom,
        Some("beneathText") => rdocx::NotePlacement::BeneathText,
        Some("sectEnd") => rdocx::NotePlacement::SectionEnd,
        Some("docEnd") => rdocx::NotePlacement::DocumentEnd,
        _ => return Err(PyValueError::new_err("unsupported note placement")),
    };
    Ok((
        family,
        rdocx::NotePolicy {
            format,
            start,
            restart,
            placement,
        },
    ))
}

fn related_table_fragment(rows: usize, cols: usize) -> PyResult<rdocx::ContentFragment> {
    use rdocx_oxml::table::{
        CT_Row, CT_Tbl, CT_TblGrid, CT_TblGridCol, CT_TblPr, CT_TblWidth, CT_Tc,
    };
    if rows == 0 || cols == 0 {
        return Err(PyValueError::new_err("table dimensions must be positive"));
    }
    let columns = i32::try_from(cols)
        .map_err(|_| PyOverflowError::new_err("table column count is too large"))?;
    let width = 9360 / columns;
    if width == 0 {
        return Err(PyValueError::new_err(
            "table columns must be at least one twip wide",
        ));
    }
    let mut table = CT_Tbl::new();
    table.properties = Some(CT_TblPr {
        width: Some(CT_TblWidth::dxa(width * columns)),
        ..Default::default()
    });
    table.grid = Some(CT_TblGrid {
        columns: (0..cols)
            .map(|_| CT_TblGridCol {
                width: rdocx_oxml::units::Twips(width),
            })
            .collect(),
        ..Default::default()
    });
    for _ in 0..rows {
        let mut row = CT_Row::new();
        row.cells.extend((0..cols).map(|_| CT_Tc::new()));
        table.rows.push(row);
    }
    rdocx::ContentFragment::table(table).map_err(|error| PyValueError::new_err(error.to_string()))
}

#[pyclass(name = "HeaderFooter")]
pub struct PyHeaderFooter {
    document: Py<PyDocument>,
    index: usize,
    kind: rdocx::HeaderFooterKind,
    variant: rdocx::HdrFtrType,
    path: oxml_py_support::ContentPath,
}

impl PyHeaderFooter {
    fn validate(&self, py: Python<'_>) -> PyResult<()> {
        self.path
            .validate_scopes(
                &self.document.try_borrow(py)?.revisions,
                "header/footer",
                "Re-fetch it from document.section(index).",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
        Ok(())
    }
}

#[pymethods]
impl PyHeaderFooter {
    #[getter]
    fn is_linked_to_previous(&self, py: Python<'_>) -> PyResult<bool> {
        self.validate(py)?;
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .is_none_or(|story| story.is_inherited()))
    }
    #[setter]
    fn set_is_linked_to_previous(&mut self, py: Python<'_>, value: bool) -> PyResult<()> {
        self.validate(py)?;
        if self.is_linked_to_previous(py)? == value {
            return Ok(());
        }
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        if value {
            candidate.inherit_section_story(self.index, self.kind, self.variant)
        } else if candidate
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .is_none()
        {
            candidate
                .create_section_story(self.index, self.kind, self.variant)
                .map(|_| ())
        } else {
            candidate
                .unlink_section_story(self.index, self.kind, self.variant)
                .map(|_| ())
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "HeaderFooter.is_linked_to_previous",
            crate::document::WordPublication::Conservative,
        )?;
        let next = document
            .capture_prepared_owner(
                &prepared,
                &WordOwnerLocation::Section(self.index),
                smallvec![],
                WordView::Content,
                None,
            )?
            .0;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        Ok(())
    }
    #[getter]
    fn paragraphs<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.validate(py)?;
        let document = self.document.try_borrow(py)?;
        let mut result = Vec::new();
        if let Some(story) = document
            .inner
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            for item in document
                .inner
                .story_items(story.story())
                .map_err(|error| rdocx_to_pyerr(py, error))?
            {
                if item.kind() == rdocx::StoryItemKind::Paragraph {
                    let location = item.location().clone();
                    let path = document
                        .revisions
                        .capture(smallvec![PathSeg::Para(location.index_path()[0])]);
                    result.push(Py::new(
                        py,
                        PyParagraph::for_story(self.document.clone_ref(py), path, location)
                            .bind_current(py, Some(document.section_child_scope(self.index)?))?,
                    )?);
                }
            }
        }
        PyTuple::new(py, result)
    }
    #[pyo3(signature = (text = "", style = None))]
    fn add_paragraph(
        &mut self,
        py: Python<'_>,
        text: &str,
        style: Option<&str>,
    ) -> PyResult<Py<PyParagraph>> {
        self.validate(py)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let style = match style {
            Some(value) => Some(style_id_of_type(
                &candidate,
                value,
                rdocx::StyleType::Paragraph,
            )?),
            None => {
                let wanted = if self.kind == rdocx::HeaderFooterKind::Header {
                    "Header"
                } else {
                    "Footer"
                };
                candidate
                    .styles()
                    .into_iter()
                    .find(|style| {
                        style.style_type() == rdocx::StyleType::Paragraph
                            && (style.style_id() == wanted
                                || style
                                    .name()
                                    .is_some_and(|name| name.eq_ignore_ascii_case(wanted)))
                    })
                    .map(|style| style.style_id().to_owned())
            }
        };
        let story = match candidate
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            Some(story) => story.story().clone(),
            None => candidate
                .create_section_story(self.index, self.kind, self.variant)
                .map_err(|error| rdocx_to_pyerr(py, error))?,
        };
        let mut paragraph = rdocx_oxml::text::CT_P::new();
        if !text.is_empty() {
            paragraph.add_run(text);
        }
        if let Some(style) = style {
            paragraph.properties = Some(rdocx::CT_PPr {
                style_id: Some(style),
                ..Default::default()
            });
        }
        let index = candidate
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .len();
        candidate
            .insert_content(
                &rdocx::ContentLocation::end(story.clone()),
                rdocx::ContentFragment::paragraph(paragraph)
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let current = candidate
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .ok_or_else(|| PyValueError::new_err("header/footer disappeared during insertion"))?;
        let location = rdocx::ContentLocation::new(
            current.story().clone(),
            rdocx::StoryItemKind::Paragraph,
            vec![index],
        );
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "HeaderFooter.add_paragraph",
            crate::document::WordPublication::HeaderFooterAppend(self.index),
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![PathSeg::Para(index)])
            .map_err(revision_to_pyerr)?;
        let next = document
            .capture_prepared_owner(
                &prepared,
                &WordOwnerLocation::Section(self.index),
                smallvec![],
                WordView::Content,
                None,
            )?
            .0;
        let result = Py::new(
            py,
            PyParagraph::for_story(self.document.clone_ref(py), path, location).bind_prepared(
                py,
                &document,
                &prepared,
                &candidate,
                Some(document.section_child_scope(self.index)?),
            )?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        Ok(result)
    }
    #[getter]
    fn tables<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.validate(py)?;
        let document = self.document.try_borrow(py)?;
        let mut tables = Vec::new();
        if let Some(story) = document
            .inner
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            for item in document
                .inner
                .story_items(story.story())
                .map_err(|error| rdocx_to_pyerr(py, error))?
            {
                if item.kind() == rdocx::StoryItemKind::Table {
                    let location = item.location().clone();
                    let path = document
                        .revisions
                        .capture(smallvec![PathSeg::Body(location.index_path()[0])]);
                    tables.push(Py::new(
                        py,
                        PyTable::for_story(self.document.clone_ref(py), path, location)
                            .bind_current(py, Some(document.section_child_scope(self.index)?))?,
                    )?);
                }
            }
        }
        PyTuple::new(py, tables)
    }
    fn add_table(&mut self, py: Python<'_>, rows: usize, cols: usize) -> PyResult<Py<PyTable>> {
        self.validate(py)?;
        let fragment = related_table_fragment(rows, cols)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let story = match candidate
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            Some(story) => story.story().clone(),
            None => candidate
                .create_section_story(self.index, self.kind, self.variant)
                .map_err(|error| rdocx_to_pyerr(py, error))?,
        };
        let index = candidate
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .len();
        candidate
            .insert_content(&rdocx::ContentLocation::end(story), fragment)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let story = candidate
            .section_story(self.index, self.kind, self.variant)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .ok_or_else(|| PyValueError::new_err("header/footer disappeared during insertion"))?;
        let location = rdocx::ContentLocation::new(
            story.story().clone(),
            rdocx::StoryItemKind::Table,
            vec![index],
        );
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "HeaderFooter.add_table",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![PathSeg::Body(index)])
            .map_err(revision_to_pyerr)?;
        let next = document
            .capture_prepared_owner(
                &prepared,
                &WordOwnerLocation::Section(self.index),
                smallvec![],
                WordView::Content,
                None,
            )?
            .0;
        let result = Py::new(
            py,
            PyTable::for_story(self.document.clone_ref(py), path, location).bind_prepared(
                py,
                &document,
                &prepared,
                &candidate,
                Some(document.section_child_scope(self.index)?),
            )?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        Ok(result)
    }
}

#[pyclass(name = "FootnoteEndnote")]
pub struct PyNote {
    document: Py<PyDocument>,
    id: i32,
    endnote: bool,
    path: oxml_py_support::ContentPath,
}
impl PyNote {
    fn story(&self, py: Python<'_>) -> PyResult<rdocx::StoryId> {
        let document = self.document.try_borrow(py)?;
        self.path
            .validate_scopes(
                &document.revisions,
                "note",
                "Re-fetch the note after structural mutation.",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
        let story = if self.endnote {
            document.inner.endnote_story(self.id)
        } else {
            document.inner.footnote_story(self.id)
        };
        story
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .ok_or_else(|| PyValueError::new_err("note owner no longer exists"))
    }
}
#[pymethods]
impl PyNote {
    #[getter]
    fn id(&self) -> i32 {
        self.id
    }
    #[getter]
    fn paragraphs<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let story = self.story(py)?;
        let document = self.document.try_borrow(py)?;
        let mut paragraphs = Vec::new();
        for item in document
            .inner
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            if item.kind() == rdocx::StoryItemKind::Paragraph {
                let location = item.location().clone();
                let path = document
                    .revisions
                    .capture(smallvec![PathSeg::Para(location.index_path()[0])]);
                paragraphs.push(Py::new(
                    py,
                    PyParagraph::for_story(self.document.clone_ref(py), path, location)
                        .bind_current(py, None)?,
                )?);
            }
        }
        PyTuple::new(py, paragraphs)
    }
    fn delete(&self, py: Python<'_>) -> PyResult<()> {
        self.story(py)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        if self.endnote {
            candidate.remove_endnote(self.id)
        } else {
            candidate.remove_footnote(self.id)
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Note.delete",
            crate::document::WordPublication::Conservative,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(())
    }
    #[getter]
    fn tables<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let story = self.story(py)?;
        let document = self.document.try_borrow(py)?;
        let mut tables = Vec::new();
        for item in document
            .inner
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            if item.kind() == rdocx::StoryItemKind::Table {
                let location = item.location().clone();
                let path = document
                    .revisions
                    .capture(smallvec![PathSeg::Body(location.index_path()[0])]);
                tables.push(Py::new(
                    py,
                    PyTable::for_story(self.document.clone_ref(py), path, location)
                        .bind_current(py, None)?,
                )?);
            }
        }
        PyTuple::new(py, tables)
    }
    #[pyo3(signature=(text=""))]
    fn add_paragraph(&mut self, py: Python<'_>, text: &str) -> PyResult<Py<PyParagraph>> {
        let story = self.story(py)?;
        let mut paragraph = rdocx_oxml::text::CT_P::new();
        if !text.is_empty() {
            paragraph.add_run(text);
        }
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let index = candidate
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .len();
        candidate
            .insert_content(
                &rdocx::ContentLocation::end(story),
                rdocx::ContentFragment::paragraph(paragraph)
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let story = if self.endnote {
            candidate.endnote_story(self.id)
        } else {
            candidate.footnote_story(self.id)
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?
        .ok_or_else(|| PyValueError::new_err("note disappeared during insertion"))?;
        let location =
            rdocx::ContentLocation::new(story, rdocx::StoryItemKind::Paragraph, vec![index]);
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Note.add_paragraph",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![PathSeg::Para(index)])
            .map_err(revision_to_pyerr)?;
        let next = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyParagraph::for_story(self.document.clone_ref(py), path, location)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        Ok(result)
    }
    fn add_table(&mut self, py: Python<'_>, rows: usize, cols: usize) -> PyResult<Py<PyTable>> {
        let story = self.story(py)?;
        let fragment = related_table_fragment(rows, cols)?;
        let mut document = self.document.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let index = candidate
            .story_items(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .len();
        candidate
            .insert_content(&rdocx::ContentLocation::end(story), fragment)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let story = if self.endnote {
            candidate.endnote_story(self.id)
        } else {
            candidate.footnote_story(self.id)
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?
        .ok_or_else(|| PyValueError::new_err("note disappeared during insertion"))?;
        let location = rdocx::ContentLocation::new(story, rdocx::StoryItemKind::Table, vec![index]);
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Note.add_table",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![PathSeg::Body(index)])
            .map_err(revision_to_pyerr)?;
        let next = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyTable::for_story(self.document.clone_ref(py), path, location)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        self.path = next;
        Ok(result)
    }
}

#[pyclass(name = "Settings")]
pub struct PySettings {
    document: Py<PyDocument>,
}
#[pymethods]
impl PySettings {
    #[getter]
    fn track_revisions(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        Ok(self.document.try_borrow(py)?.inner.track_revisions())
    }
    #[setter]
    fn set_track_revisions(&self, py: Python<'_>, value: Option<bool>) -> PyResult<()> {
        let mut document = self.document.try_borrow_mut(py)?;
        if document.inner.track_revisions() == value {
            return Ok(());
        }
        match value {
            Some(value) => document.inner.set_track_revisions(value),
            None => document.inner.remove_track_revisions().map(|_| ()),
        }
        .map_err(|error| rdocx_to_pyerr(py, error))
    }
    #[getter]
    fn odd_and_even_pages_header_footer(&self, py: Python<'_>) -> PyResult<bool> {
        Ok(self.document.try_borrow(py)?.inner.even_and_odd_headers())
    }
    #[setter]
    fn set_odd_and_even_pages_header_footer(&self, py: Python<'_>, value: bool) -> PyResult<()> {
        let mut document = self.document.try_borrow_mut(py)?;
        if document.inner.even_and_odd_headers() == value {
            return Ok(());
        }
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .set_even_and_odd_headers(value)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Settings.odd_and_even_pages_header_footer",
            crate::document::WordPublication::Conservative,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(())
    }
}

#[pyclass(name = "Section", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PySection {
    pub ordinal: usize,
    pub is_final: bool,
    pub orientation: Option<String>,
    pub page_width: Option<i64>,
    pub page_height: Option<i64>,
    pub margin_top: Option<i64>,
    pub margin_right: Option<i64>,
    pub margin_bottom: Option<i64>,
    pub margin_left: Option<i64>,
    pub gutter: Option<i64>,
    pub column_count: Option<u32>,
    pub column_spacing: Option<i64>,
    pub page_number_start: Option<u32>,
    pub header_distance: Option<i64>,
    pub footer_distance: Option<i64>,
    pub different_first_page: Option<bool>,
    pub break_type: Option<String>,
}

impl PySection {
    fn live_section_alternative(&self, property: &str) -> PyResult<()> {
        Err(pyo3::exceptions::PyNotImplementedError::new_err(format!(
            "Section is a snapshot; use document.section({}).{}",
            self.ordinal, property,
        )))
    }
}

#[pymethods]
impl PySection {
    #[getter]
    fn left_margin(&self) -> PyResult<()> {
        self.live_section_alternative("left_margin")
    }
    #[setter]
    fn set_left_margin(&self, _value: &Bound<'_, PyAny>) -> PyResult<()> {
        self.live_section_alternative("left_margin")
    }
    #[getter]
    fn header(&self) -> PyResult<()> {
        self.live_section_alternative("header")
    }
    #[getter]
    fn footer(&self) -> PyResult<()> {
        self.live_section_alternative("footer")
    }
    #[getter]
    fn first_page_header(&self) -> PyResult<()> {
        self.live_section_alternative("first_page_header")
    }
    #[getter]
    fn different_first_page_header_footer(&self) -> PyResult<()> {
        self.live_section_alternative("different_first_page_header_footer")
    }
    #[setter]
    fn set_different_first_page_header_footer(&self, _value: &Bound<'_, PyAny>) -> PyResult<()> {
        self.live_section_alternative("different_first_page_header_footer")
    }

    #[new]
    #[pyo3(signature = (*, ordinal, is_final, orientation, page_width, page_height, margin_top, margin_right, margin_bottom, margin_left, gutter, column_count, column_spacing, page_number_start, header_distance, footer_distance, different_first_page, break_type))]
    #[allow(clippy::too_many_arguments)]
    fn new(
        ordinal: usize,
        is_final: bool,
        orientation: Option<String>,
        page_width: Option<i64>,
        page_height: Option<i64>,
        margin_top: Option<i64>,
        margin_right: Option<i64>,
        margin_bottom: Option<i64>,
        margin_left: Option<i64>,
        gutter: Option<i64>,
        column_count: Option<u32>,
        column_spacing: Option<i64>,
        page_number_start: Option<u32>,
        header_distance: Option<i64>,
        footer_distance: Option<i64>,
        different_first_page: Option<bool>,
        break_type: Option<String>,
    ) -> Self {
        Self {
            ordinal,
            is_final,
            orientation,
            page_width,
            page_height,
            margin_top,
            margin_right,
            margin_bottom,
            margin_left,
            gutter,
            column_count,
            column_spacing,
            page_number_start,
            header_distance,
            footer_distance,
            different_first_page,
            break_type,
        }
    }
}

#[pyclass(name = "Style", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyStyle {
    pub style_id: String,
    pub name: Option<String>,
    pub based_on: Option<String>,
    pub style_type: String,
    pub linked_style: Option<String>,
    pub next_style: Option<String>,
    pub priority: Option<u32>,
    pub auto_redefine: Option<bool>,
    pub hidden: Option<bool>,
    pub semi_hidden: Option<bool>,
    pub unhide_when_used: Option<bool>,
    pub quick_format: Option<bool>,
    pub locked: Option<bool>,
    pub is_default: bool,
}

#[pymethods]
impl PyStyle {
    #[new]
    #[pyo3(signature = (*, style_id, name, based_on, style_type, linked_style, next_style, priority, auto_redefine, hidden, semi_hidden, unhide_when_used, quick_format, locked, is_default))]
    #[allow(clippy::too_many_arguments)]
    fn new(
        style_id: String,
        name: Option<String>,
        based_on: Option<String>,
        style_type: String,
        linked_style: Option<String>,
        next_style: Option<String>,
        priority: Option<u32>,
        auto_redefine: Option<bool>,
        hidden: Option<bool>,
        semi_hidden: Option<bool>,
        unhide_when_used: Option<bool>,
        quick_format: Option<bool>,
        locked: Option<bool>,
        is_default: bool,
    ) -> Self {
        Self {
            style_id,
            name,
            based_on,
            style_type,
            linked_style,
            next_style,
            priority,
            auto_redefine,
            hidden,
            semi_hidden,
            unhide_when_used,
            quick_format,
            locked,
            is_default,
        }
    }
}

/// Owned, read-only snapshot of one qualified direct-body chart occurrence.
#[pyclass(name = "Chart", frozen)]
pub struct PyChart {
    chart_type: Option<i64>,
    data: rdocx::ChartData,
}

#[pymethods]
impl PyChart {
    #[getter]
    fn chart_type(&self) -> Option<i64> {
        self.chart_type
    }
    #[getter]
    fn categories<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, &self.data.categories)
    }
    #[getter]
    fn series<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let class = py.import("rdocx")?.getattr("CategorySeriesData")?;
        let values = self
            .data
            .series
            .iter()
            .map(|entry| {
                class.call1((
                    &entry.name,
                    entry.values.clone(),
                    self.data.number_format.clone(),
                ))
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, values)
    }
}

/// One level of a numbering definition for `Document.add_numbering_definition`.
///
/// `format` is a Word `w:numFmt` name such as `decimal`, `lowerLetter` or
/// `bullet`. `text` is the level text, `%1.` or a bullet glyph by default.
/// The indents are EMU, as `Length` values are, and default to half an inch
/// per level with a quarter-inch hanging indent.
#[pyclass(name = "ListLevel", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyListLevel {
    pub format: String,
    pub font: Option<String>,
    pub text: Option<String>,
    pub start: Option<u32>,
    pub left_indent: Option<i64>,
    pub hanging_indent: Option<i64>,
}

#[pymethods]
impl PyListLevel {
    #[staticmethod]
    #[pyo3(signature = (*, checked = false))]
    fn checklist(checked: bool) -> Self {
        Self {
            format: "bullet".to_owned(),
            font: None,
            text: Some(if checked { "☑" } else { "☐" }.to_owned()),
            start: None,
            left_indent: None,
            hanging_indent: None,
        }
    }

    #[new]
    #[pyo3(signature = (*, format = "decimal", text = None, start = None, left_indent = None, hanging_indent = None, font = None))]
    fn new(
        format: &str,
        text: Option<String>,
        start: Option<u32>,
        left_indent: Option<i64>,
        hanging_indent: Option<i64>,
        font: Option<String>,
    ) -> PyResult<Self> {
        if let rdocx::ListNumberFormat::Other(_) = rdocx::ListNumberFormat::from_name(format) {
            return Err(PyValueError::new_err(format!(
                "'{format}' is not a Word numbering format"
            )));
        }
        if hanging_indent.is_some_and(|value| value < 0) {
            return Err(PyValueError::new_err("hanging_indent cannot be negative"));
        }
        if let Some(name) = &font {
            if name.trim().is_empty() {
                return Err(PyValueError::new_err("font must be nonempty"));
            }
            if name.chars().any(|c| {
                (c < ' ' && !matches!(c, '\t' | '\n' | '\r'))
                    || matches!(c, '\u{fffe}' | '\u{ffff}')
            }) {
                return Err(PyValueError::new_err("font contains a non-XML character"));
            }
        }
        Ok(Self {
            format: format.to_owned(),
            font,
            text,
            start,
            left_indent,
            hanging_indent,
        })
    }
}

impl PyListLevel {
    fn native(&self) -> rdocx::ListLevel {
        let twips = |value: Option<i64>| value.map(|emu| rdocx::Length::emu(emu).as_twips());
        let mut level = rdocx::ListLevel::new(rdocx::ListNumberFormat::from_name(&self.format))
            .indentation(twips(self.left_indent), twips(self.hanging_indent), None);
        level.start = self.start;
        if let Some(name) = &self.font {
            level = level.marker_properties(rdocx_oxml::properties::CT_RPr {
                font_ascii: Some(name.clone()),
                font_hansi: Some(name.clone()),
                ..Default::default()
            });
        }
        match &self.text {
            Some(text) => level.level_text(text.as_str()),
            None => level,
        }
    }
}

/// `set_style` line spacing. Omission keeps the stored line and rule.
/// Explicit None is `Given(None)` and clears both. `add_style` never stores
/// a clear: None and omission both stay unset on a new style.
enum StyleLineSpacingArg {
    Omitted,
    Given(Option<Py<PyAny>>),
}

impl<'a, 'py> FromPyObject<'a, 'py> for StyleLineSpacingArg {
    type Error = PyErr;

    fn extract(obj: Borrowed<'a, 'py, PyAny>) -> Result<Self, Self::Error> {
        if obj.is_none() {
            Ok(Self::Given(None))
        } else {
            Ok(Self::Given(Some(obj.to_owned().unbind())))
        }
    }
}

/// The formatting `Document.add_style` gives a new style. Lengths and the
/// font size are EMU, as `Length` values are, and `None` leaves a property to
/// the style's base.
struct StyleFormatting {
    font_name: Option<String>,
    font_size: Option<i64>,
    bold: Option<bool>,
    italic: Option<bool>,
    color: Option<(u8, u8, u8)>,
    space_before: Option<i64>,
    space_after: Option<i64>,
    left_indent: Option<i64>,
    right_indent: Option<i64>,
    first_line_indent: Option<i64>,
    alignment: Option<i32>,
    /// None omits the write. `Some(None)` clears the line and rule.
    /// `Some(Some(value))` assigns a length or a line multiple.
    line_spacing: Option<Option<Py<PyAny>>>,
    underline: Option<Py<PyAny>>,
    keep_with_next: Option<bool>,
    keep_together: Option<bool>,
    page_break_before: Option<bool>,
    borders: Option<Py<PyAny>>,
    shading: Option<Py<PyAny>>,
    tab_stops: Option<Py<PyAny>>,
}

impl StyleFormatting {
    fn run_properties(
        &self,
        py: Python<'_>,
        existing: Option<&rdocx::CT_RPr>,
    ) -> PyResult<Option<rdocx::CT_RPr>> {
        let supplied = self.font_name.is_some()
            || self.font_size.is_some()
            || self.bold.is_some()
            || self.italic.is_some()
            || self.color.is_some()
            || self.underline.is_some();
        if !supplied {
            return Ok(None);
        }
        let mut properties = existing.cloned().unwrap_or_default();
        if let Some(name) = &self.font_name {
            properties.font_ascii = Some(name.clone());
            properties.font_hansi = Some(name.clone());
            properties.font_east_asia = Some(name.clone());
            properties.font_cs = Some(name.clone());
        }
        if let Some(emu) = self.font_size {
            let half_points = emu / 6350;
            let size = u32::try_from(half_points).map_err(|_| {
                PyValueError::new_err("style font_size must fit nonnegative half-points")
            })?;
            if emu < 0 {
                return Err(PyValueError::new_err("style font_size cannot be negative"));
            }
            properties.sz = Some(rdocx::HalfPoint(size));
            properties.sz_cs = Some(rdocx::HalfPoint(size));
        }
        if let Some(value) = self.bold {
            properties.bold = Some(value);
            properties.bold_cs = Some(value);
        }
        if let Some(value) = self.italic {
            properties.italic = Some(value);
            properties.italic_cs = Some(value);
        }
        if let Some((r, g, b)) = self.color {
            properties.color = Some(format!("{r:02X}{g:02X}{b:02X}"));
        }
        if let Some(value) = &self.underline {
            let value = value.bind(py);
            let code = if value.is_instance_of::<PyBool>() {
                i32::from(value.extract::<bool>()?)
            } else {
                value.extract::<i32>()?
            };
            use rdocx_oxml::shared::ST_Underline;
            properties.underline = Some(match code {
                0 => ST_Underline::None,
                1 => ST_Underline::Single,
                2 => ST_Underline::Words,
                3 => ST_Underline::Double,
                4 => ST_Underline::Dotted,
                6 => ST_Underline::Thick,
                7 => ST_Underline::Dash,
                9 => ST_Underline::DotDash,
                10 => ST_Underline::DotDotDash,
                11 => ST_Underline::Wave,
                _ => return Err(PyValueError::new_err("unsupported underline style")),
            });
        }
        Ok(Some(properties))
    }

    fn paragraph_properties(
        &self,
        py: Python<'_>,
        existing: Option<&rdocx::CT_PPr>,
    ) -> PyResult<Option<rdocx::CT_PPr>> {
        let other = self.space_before.is_some()
            || self.space_after.is_some()
            || self.left_indent.is_some()
            || self.right_indent.is_some()
            || self.first_line_indent.is_some()
            || self.alignment.is_some()
            || self.keep_with_next.is_some()
            || self.keep_together.is_some()
            || self.page_break_before.is_some()
            || self.borders.is_some()
            || self.shading.is_some()
            || self.tab_stops.is_some();
        // Clearing a line that is already absent must not create pPr.
        if !other
            && self.line_spacing.as_ref().is_some_and(Option::is_none)
            && existing.is_none_or(|properties| {
                properties.line_spacing.is_none() && properties.line_rule.is_none()
            })
        {
            return Ok(None);
        }
        let supplied = other || self.line_spacing.is_some();
        if !supplied {
            return Ok(None);
        }
        let mut properties = existing.cloned().unwrap_or_default();
        let twips = |emu: i64| -> PyResult<rdocx::Twips> {
            i32::try_from(emu / 635)
                .map(rdocx::Twips)
                .map_err(|_| PyValueError::new_err("style length exceeds signed twip range"))
        };
        if let Some(value) = self.space_before {
            properties.space_before = Some(twips(value)?);
        }
        if let Some(value) = self.space_after {
            properties.space_after = Some(twips(value)?);
        }
        if let Some(value) = self.left_indent {
            properties.ind_left = Some(twips(value)?);
        }
        if let Some(value) = self.right_indent {
            properties.ind_right = Some(twips(value)?);
        }
        if let Some(value) = self.first_line_indent {
            let value = twips(value)?.0;
            properties.ind_first_line = (value >= 0).then_some(rdocx::Twips(value));
            properties.ind_hanging = if value < 0 {
                Some(rdocx::Twips(value.checked_abs().ok_or_else(|| {
                    PyValueError::new_err("style hanging indent exceeds signed twip range")
                })?))
            } else {
                None
            };
        }
        if let Some(value) = self.alignment {
            properties.jc = Some(match crate::formatting::alignment_from_int(value)? {
                rdocx::Alignment::Left => rdocx_oxml::ST_Jc::Left,
                rdocx::Alignment::Center => rdocx_oxml::ST_Jc::Center,
                rdocx::Alignment::Right => rdocx_oxml::ST_Jc::Right,
                rdocx::Alignment::Justify => rdocx_oxml::ST_Jc::Both,
            });
        }
        if let Some(spacing) = &self.line_spacing {
            match spacing {
                None => {
                    properties.line_spacing = None;
                    properties.line_rule = None;
                }
                Some(value) => {
                    let value = value.bind(py);
                    let message = "style line_spacing requires a numeric line multiple or a Length";
                    if value.is_instance_of::<PyBool>() {
                        return Err(PyTypeError::new_err(message));
                    }
                    if value.is_instance(&py.import("rdocx")?.getattr("Length")?)? {
                        properties.line_spacing = Some(twips(value.extract()?)?);
                        properties.line_rule = Some("exact".to_owned());
                    } else if value.is_instance_of::<PyInt>() || value.is_instance_of::<PyFloat>() {
                        let spacing = rdocx::auto_line_spacing(
                            crate::formatting::require_auto_line_spacing(value)?,
                        );
                        let kept = properties.line_rule.is_none()
                            && properties.line_spacing == Some(spacing);
                        properties.line_spacing = Some(spacing);
                        if !kept {
                            properties.line_rule = Some("auto".to_owned());
                        }
                    } else {
                        return Err(PyTypeError::new_err(message));
                    }
                }
            }
        }
        if let Some(value) = self.keep_with_next {
            properties.keep_next = Some(value);
        }
        if let Some(value) = self.keep_together {
            properties.keep_lines = Some(value);
        }
        if let Some(value) = self.page_break_before {
            properties.page_break_before = Some(value);
        }
        if let Some(value) = &self.shading {
            let fill = crate::formatting::paragraph_color_hex(value.bind(py), "style shading")?;
            let shading = properties.shading.get_or_insert_with(|| {
                Box::new(rdocx_oxml::properties::CT_Shd {
                    val: "clear".to_owned(),
                    color: Some("auto".to_owned()),
                    ..Default::default()
                })
            });
            shading.fill = Some(fill);
            shading.theme_fill = None;
            shading.theme_fill_tint = None;
            shading.theme_fill_shade = None;
        }
        if let Some(value) = &self.borders {
            let mapping = value.bind(py).cast::<PyMapping>()?;
            let items = mapping
                .items()?
                .extract::<Vec<(String, (String, u32, Py<PyAny>))>>()?;
            if items.is_empty() {
                properties.borders = None;
            } else {
                for (edge, (style, size, color)) in items {
                    let edge = crate::formatting::paragraph_border_edge(&edge)?;
                    let style = crate::table::border_style_from_name(&style)?;
                    let color = crate::formatting::paragraph_color_hex(
                        color.bind(py),
                        "style borders color",
                    )?;
                    let borders = properties
                        .borders
                        .get_or_insert_with(|| Box::new(rdocx_oxml::CT_PBdr::default()));
                    let slot = match edge {
                        rdocx::ParagraphBorderEdge::Top => &mut borders.top,
                        rdocx::ParagraphBorderEdge::Bottom => &mut borders.bottom,
                        rdocx::ParagraphBorderEdge::Left => &mut borders.left,
                        rdocx::ParagraphBorderEdge::Right => &mut borders.right,
                        rdocx::ParagraphBorderEdge::Between => &mut borders.between,
                        rdocx::ParagraphBorderEdge::Bar => &mut borders.bar,
                    };
                    use rdocx_oxml::ST_Border;
                    let style = match style {
                        rdocx::BorderStyle::None => ST_Border::None,
                        rdocx::BorderStyle::Single => ST_Border::Single,
                        rdocx::BorderStyle::Thick => ST_Border::Thick,
                        rdocx::BorderStyle::Double => ST_Border::Double,
                        rdocx::BorderStyle::Dotted => ST_Border::Dotted,
                        rdocx::BorderStyle::Dashed => ST_Border::Dashed,
                        rdocx::BorderStyle::DotDash => ST_Border::DotDash,
                        rdocx::BorderStyle::Wave => ST_Border::Wave,
                    };
                    let border = slot.get_or_insert_with(|| rdocx_oxml::CT_BorderEdge::new(style));
                    border.val = style;
                    border.sz = Some(size);
                    border.color = Some(color);
                }
            }
        }
        if let Some(value) = &self.tab_stops {
            let entries = value.bind(py).extract::<Vec<(i64, i32, Option<i32>)>>()?;
            let mut tabs = Vec::with_capacity(entries.len());
            for (position, alignment, leader) in entries {
                use rdocx_oxml::{ST_TabJc, ST_TabLeader};
                let val = match crate::formatting::tab_alignment_from_int(alignment)? {
                    rdocx::TabAlignment::Left => ST_TabJc::Left,
                    rdocx::TabAlignment::Center => ST_TabJc::Center,
                    rdocx::TabAlignment::Right => ST_TabJc::Right,
                    rdocx::TabAlignment::Decimal => ST_TabJc::Decimal,
                    rdocx::TabAlignment::Bar => ST_TabJc::Bar,
                    rdocx::TabAlignment::Clear => ST_TabJc::Clear,
                    rdocx::TabAlignment::Num => ST_TabJc::Num,
                    rdocx::TabAlignment::List => ST_TabJc::List,
                    rdocx::TabAlignment::Start => ST_TabJc::Start,
                    rdocx::TabAlignment::End => ST_TabJc::End,
                };
                let leader =
                    crate::formatting::tab_leader_from_int(leader)?.map(|value| match value {
                        rdocx::TabLeader::None => ST_TabLeader::None,
                        rdocx::TabLeader::Dot => ST_TabLeader::Dot,
                        rdocx::TabLeader::Hyphen => ST_TabLeader::Hyphen,
                        rdocx::TabLeader::Underscore => ST_TabLeader::Underscore,
                        rdocx::TabLeader::Heavy => ST_TabLeader::Heavy,
                        rdocx::TabLeader::MiddleDot => ST_TabLeader::MiddleDot,
                    });
                let mut tab = rdocx_oxml::CT_TabStop::new(val, twips(position)?);
                tab.leader = leader;
                tabs.push(tab);
            }
            tabs.sort_by_key(|tab| tab.pos.0);
            properties.tabs = (!tabs.is_empty()).then_some(rdocx_oxml::CT_Tabs { tabs });
            properties
                .refresh_tabs_source(None)
                .map_err(|error| PyValueError::new_err(error.to_string()))?;
        }
        Ok(Some(properties))
    }
}

/// The style ID Word derives from a style name: the name's ASCII letters,
/// digits and hyphens, so "Q&A" gives `QA`. A name with none of them, such as
/// a Japanese one, gets the first of `a`, `a0`, `a1` and so on that `document`
/// does not use, as Word numbers them. As in python-docx, Word's lowercase
/// built-in names `caption` and `heading 1` to `heading 9` keep their
/// capitalised IDs.
fn style_id_from_name(document: &rdocx::Document, name: &str) -> String {
    match (name, name.strip_prefix("heading ")) {
        ("caption", _) => return "Caption".to_owned(),
        (_, Some(level)) if matches!(level.as_bytes(), [b'1'..=b'9']) => {
            return format!("Heading{level}");
        }
        _ => {}
    }
    let kept = name
        .chars()
        .filter(|character| character.is_ascii_alphanumeric() || *character == '-')
        .collect::<String>();
    if !kept.is_empty() {
        return kept;
    }
    let mut fallback = "a".to_owned();
    let mut number = 0;
    while document.style(&fallback).is_some() {
        fallback = format!("a{number}");
        number += 1;
    }
    fallback
}

#[pymethods]
impl PyTocRebuildReport {
    #[new]
    #[pyo3(signature = (*, entry_count, bookmark_count, diagnostics))]
    fn new(entry_count: usize, bookmark_count: usize, diagnostics: Vec<String>) -> Self {
        Self {
            entry_count,
            bookmark_count,
            diagnostics,
        }
    }

    #[getter]
    fn entry_count(&self) -> usize {
        self.entry_count
    }

    #[getter]
    fn bookmark_count(&self) -> usize {
        self.bookmark_count
    }

    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, &self.diagnostics)
    }

    #[getter]
    fn diagnostic_count(&self) -> usize {
        self.diagnostics.len()
    }
}

#[pymethods]
impl PyLayoutBackedFieldUpdateReport {
    #[new]
    #[pyo3(signature = (*, page_fields, num_pages_fields, page_reference_fields, diagnostics, section_fields=0, section_pages_fields=0))]
    fn new(
        page_fields: usize,
        num_pages_fields: usize,
        page_reference_fields: usize,
        diagnostics: Vec<String>,
        section_fields: usize,
        section_pages_fields: usize,
    ) -> Self {
        Self {
            page_fields,
            num_pages_fields,
            page_reference_fields,
            section_fields,
            section_pages_fields,
            diagnostics,
        }
    }

    #[getter]
    fn page_fields(&self) -> usize {
        self.page_fields
    }

    #[getter]
    fn num_pages_fields(&self) -> usize {
        self.num_pages_fields
    }

    #[getter]
    fn page_reference_fields(&self) -> usize {
        self.page_reference_fields
    }

    #[getter]
    fn section_fields(&self) -> usize {
        self.section_fields
    }

    #[getter]
    fn section_pages_fields(&self) -> usize {
        self.section_pages_fields
    }

    #[getter]
    fn updated_count(&self) -> usize {
        self.page_fields
            + self.num_pages_fields
            + self.page_reference_fields
            + self.section_fields
            + self.section_pages_fields
    }

    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, &self.diagnostics)
    }

    #[getter]
    fn diagnostic_count(&self) -> usize {
        self.diagnostics.len()
    }
}

/// One text field of the native core-properties model.

#[pyclass(name = "CustomFileTime", frozen, get_all, skip_from_py_object)]
#[derive(Clone)]
pub struct PyCustomFileTime {
    value: String,
}

fn valid_custom_filetime(value: &str) -> bool {
    let b = value.as_bytes();
    if b.len() < 20
        || !b.is_ascii()
        || b[4] != b'-'
        || b[7] != b'-'
        || b[10] != b'T'
        || b[13] != b':'
        || b[16] != b':'
    {
        return false;
    }
    let number = |start: usize, end: usize| -> Option<u32> {
        b[start..end]
            .iter()
            .all(u8::is_ascii_digit)
            .then(|| value[start..end].parse().ok())
            .flatten()
    };
    let (Some(year), Some(month), Some(day), Some(hour), Some(minute), Some(second)) = (
        number(0, 4),
        number(5, 7),
        number(8, 10),
        number(11, 13),
        number(14, 16),
        number(17, 19),
    ) else {
        return false;
    };
    let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    let days = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if leap {
                29
            } else {
                28
            }
        }
        _ => return false,
    };
    if year == 0 || day == 0 || day > days || hour > 23 || minute > 59 || second > 59 {
        return false;
    }
    let mut at = 19;
    if b.get(at) == Some(&b'.') {
        at += 1;
        let start = at;
        while b.get(at).is_some_and(u8::is_ascii_digit) {
            at += 1;
        }
        if at == start {
            return false;
        }
    }
    if b.get(at) == Some(&b'Z') {
        return at + 1 == b.len();
    }
    if !matches!(b.get(at), Some(b'+') | Some(b'-')) || at + 6 != b.len() || b[at + 3] != b':' {
        return false;
    }
    number(at + 1, at + 3).is_some_and(|n| n <= 23)
        && number(at + 4, at + 6).is_some_and(|n| n <= 59)
}

#[pymethods]
impl PyCustomFileTime {
    #[new]
    fn new(value: String) -> PyResult<Self> {
        if !valid_custom_filetime(&value) {
            return Err(PyValueError::new_err(
                "CustomFileTime requires a valid Gregorian RFC3339 date with explicit timezone and no leap second",
            ));
        }
        Ok(Self { value })
    }
}

#[pyclass(name = "CustomProperty", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyCustomProperty {
    property: rdocx::CustomProperty,
}

#[pymethods]
impl PyCustomProperty {
    #[getter]
    fn name(&self) -> Option<String> {
        self.property.name.clone()
    }
    #[getter]
    fn pid(&self) -> i32 {
        self.property.pid
    }
    #[getter]
    fn fmtid(&self) -> String {
        self.property.fmtid.clone()
    }
    #[getter]
    fn r#type(&self) -> &'static str {
        use rdocx::CustomPropertyValue as V;
        match &self.property.value {
            V::Lpstr(_) => "lpstr",
            V::Lpwstr(_) => "lpwstr",
            V::I4(_) => "i4",
            V::R8(_) => "r8",
            V::Bool(_) => "bool",
            V::FileTime(_) => "filetime",
            V::Empty => "empty",
            V::Raw(_) => "raw",
        }
    }
    #[getter]
    fn value(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        use rdocx::CustomPropertyValue as V;
        Ok(match &self.property.value {
            V::Lpstr(v) | V::Lpwstr(v) | V::FileTime(v) => v.into_pyobject(py)?.into_any().unbind(),
            V::I4(v) => v.into_pyobject(py)?.into_any().unbind(),
            V::R8(v) => v.into_pyobject(py)?.into_any().unbind(),
            V::Bool(v) => v.into_pyobject(py)?.to_owned().into_any().unbind(),
            V::Empty => py.None(),
            V::Raw(v) => PyBytes::new(py, v).into_any().unbind(),
        })
    }
}

#[pyclass(name = "DefaultParagraphFormat", frozen, get_all, skip_from_py_object)]
pub struct PyDefaultParagraphFormat {
    pub space_before: Option<Py<PyAny>>,
    pub space_after: Option<Py<PyAny>>,
    pub line_spacing: Option<Py<PyAny>>,
}

fn length_from_twips(py: Python<'_>, twips: Option<rdocx::Twips>) -> PyResult<Option<Py<PyAny>>> {
    twips
        .map(|twips| crate::length_object(py, rdocx::Length::twips(twips.0)))
        .transpose()
}

fn line_spacing_value(py: Python<'_>, properties: &rdocx::CT_PPr) -> PyResult<Option<Py<PyAny>>> {
    let Some(line) = properties.line_spacing else {
        return Ok(None);
    };
    match properties.line_rule.as_deref() {
        Some("exact") | Some("atLeast") => {
            crate::length_object(py, rdocx::Length::twips(line.0)).map(Some)
        }
        None | Some("auto") => Ok(Some(
            (line.0 as f64 / 240.0)
                .into_pyobject(py)?
                .to_owned()
                .unbind()
                .into_any(),
        )),
        _ => Ok(None),
    }
}

fn default_paragraph_format_snapshot(
    py: Python<'_>,
    properties: Option<&rdocx::CT_PPr>,
) -> PyResult<PyDefaultParagraphFormat> {
    let Some(properties) = properties else {
        return Ok(PyDefaultParagraphFormat {
            space_before: None,
            space_after: None,
            line_spacing: None,
        });
    };
    Ok(PyDefaultParagraphFormat {
        space_before: length_from_twips(py, properties.space_before)?,
        space_after: length_from_twips(py, properties.space_after)?,
        line_spacing: line_spacing_value(py, properties)?,
    })
}

fn length_keyword(
    py: Python<'_>,
    value: &Bound<'_, PyAny>,
    name: &str,
) -> PyResult<Option<rdocx::Twips>> {
    if value.is_none() {
        return Ok(None);
    }
    let message = format!("{name} requires a Length or None");
    let length_type = py.import("rdocx")?.getattr("Length")?;
    if value.is_instance_of::<PyBool>()
        || value.is_instance_of::<PyFloat>()
        || !value.is_instance(&length_type)?
    {
        return Err(PyTypeError::new_err(message));
    }
    let emu = value
        .extract::<i64>()
        .map_err(|_| PyValueError::new_err(format!("{name} must be a representable Length")))?;
    let twips = i32::try_from(emu / 635)
        .map_err(|_| PyValueError::new_err(format!("{name} must fit signed twips")))?;
    Ok(Some(rdocx::Twips(twips)))
}

/// A default `line_spacing` keyword. `Length` is an exact pitch. A non-bool
/// int or float is a line multiple. `None` clears the line and its rule.
fn line_spacing_keyword(
    py: Python<'_>,
    value: &Bound<'_, PyAny>,
) -> PyResult<Option<(rdocx::Twips, &'static str)>> {
    if value.is_none() {
        return Ok(None);
    }
    let message = "line_spacing requires a numeric line multiple, a Length or None";
    if value.is_instance_of::<PyBool>() {
        return Err(PyTypeError::new_err(message));
    }
    if value.is_instance(&py.import("rdocx")?.getattr("Length")?)? {
        return Ok(length_keyword(py, value, "line_spacing")?.map(|twips| (twips, "exact")));
    }
    if !value.is_instance_of::<PyInt>() && !value.is_instance_of::<PyFloat>() {
        return Err(PyTypeError::new_err(message));
    }
    Ok(Some((
        rdocx::auto_line_spacing(crate::formatting::require_auto_line_spacing(value)?),
        "auto",
    )))
}

#[pyclass(name = "CustomProperties")]
pub struct PyCustomProperties {
    document: Py<PyDocument>,
}

#[pymethods]
impl PyCustomProperties {
    fn __len__(&self, py: Python<'_>) -> PyResult<usize> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .custom_properties()
            .len())
    }

    fn __iter__(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        let properties = self
            .document
            .try_borrow(py)?
            .inner
            .custom_properties()
            .iter()
            .cloned()
            .map(|property| PyCustomProperty { property })
            .collect::<Vec<_>>();
        PyTuple::new(py, properties)?
            .call_method0("__iter__")
            .map(Bound::unbind)
    }

    fn __getitem__(&self, py: Python<'_>, name: &str) -> PyResult<PyCustomProperty> {
        self.get(py, name)?
            .ok_or_else(|| PyKeyError::new_err(name.to_owned()))
    }

    fn items<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let pairs = self
            .document
            .try_borrow(py)?
            .inner
            .custom_properties()
            .iter()
            .map(|property| {
                (
                    property.name.clone().unwrap_or_default(),
                    PyCustomProperty {
                        property: property.clone(),
                    },
                )
            })
            .collect::<Vec<_>>();
        PyTuple::new(py, pairs)
    }

    fn __setitem__(&self, py: Python<'_>, name: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        self.set(py, name, value)
    }
    fn __delitem__(&self, py: Python<'_>, name: &str) -> PyResult<()> {
        if name.is_empty() || !self.delete(py, name)? {
            Err(pyo3::exceptions::PyKeyError::new_err(name.to_owned()))
        } else {
            Ok(())
        }
    }
    fn __contains__(&self, py: Python<'_>, name: &str) -> PyResult<bool> {
        Ok(!name.is_empty() && self.get(py, name)?.is_some())
    }
    fn get(&self, py: Python<'_>, name: &str) -> PyResult<Option<PyCustomProperty>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .custom_property(name)
            .cloned()
            .map(|property| PyCustomProperty { property }))
    }
    fn set(&self, py: Python<'_>, name: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        use rdocx::CustomPropertyValue as V;
        if name.is_empty() {
            return Err(PyValueError::new_err(
                "custom property name must not be empty",
            ));
        }
        let authored = if value.is_instance_of::<PyBool>() {
            V::Bool(value.extract()?)
        } else if value.is_instance_of::<PyInt>() {
            V::I4(
                value
                    .extract()
                    .map_err(|_| PyOverflowError::new_err("custom integer must fit signed32"))?,
            )
        } else if value.is_instance_of::<PyFloat>() {
            let n: f64 = value.extract()?;
            if !n.is_finite() {
                return Err(PyValueError::new_err("custom float must be finite"));
            }
            V::R8(n)
        } else if value.is_instance_of::<PyString>() {
            V::Lpwstr(value.extract()?)
        } else if let Ok(v) = value.extract::<PyRef<'_, PyCustomFileTime>>() {
            V::FileTime(v.value.clone())
        } else {
            return Err(PyTypeError::new_err(
                "custom property requires str, bool, signed32 int, finite float or CustomFileTime",
            ));
        };
        let mut document = self.document.try_borrow_mut(py)?;
        let mut property = if let Some(existing) = document.inner.custom_property(name) {
            existing.clone()
        } else {
            let used: std::collections::BTreeSet<i32> = document
                .inner
                .custom_properties()
                .iter()
                .map(|p| p.pid)
                .collect();
            let pid = (2..=i32::MAX)
                .find(|pid| !used.contains(pid))
                .ok_or_else(|| PyOverflowError::new_err("no custom property PID available"))?;
            rdocx::CustomProperty {
                fmtid: "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}".into(),
                pid,
                name: Some(name.into()),
                value: V::Empty,
            }
        };
        let authored = match (&property.value, authored) {
            (V::Lpstr(_), V::Lpwstr(v)) => V::Lpstr(v),
            (_, v) => v,
        };
        if property.value == authored {
            return Ok(());
        }
        property.value = authored;
        document
            .inner
            .set_custom_property(property)
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
    fn delete(&self, py: Python<'_>, name: &str) -> PyResult<bool> {
        self.document
            .try_borrow_mut(py)?
            .inner
            .remove_custom_property(name)
            .map(|p| p.is_some())
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
}

// These concrete field selectors update the latest owned model, preserving its
// opaque child order and namespace metadata. Reading never creates a part.
type AppTextField = fn(&mut rdocx::AppProperties) -> &mut Option<String>;
#[pyclass(name = "AppProperties")]
pub struct PyAppProperties {
    document: Py<PyDocument>,
}
impl PyAppProperties {
    fn text(&self, py: Python<'_>, field: AppTextField) -> PyResult<Option<String>> {
        let Some(mut p) = self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .cloned()
        else {
            return Ok(None);
        };
        Ok(field(&mut p).clone())
    }
    fn set_text(&self, py: Python<'_>, field: AppTextField, value: Option<String>) -> PyResult<()> {
        let mut document = self.document.try_borrow_mut(py)?;
        let mut p = document
            .inner
            .application_properties()
            .cloned()
            .unwrap_or_default();
        if *field(&mut p) == value {
            return Ok(());
        }
        *field(&mut p) = value;
        document
            .inner
            .set_application_properties(p)
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
}
#[pymethods]
impl PyAppProperties {
    #[getter]
    fn company(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.company)
    }
    #[setter]
    fn set_company(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.company, value)
    }
    #[getter]
    fn manager(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.manager)
    }
    #[setter]
    fn set_manager(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.manager, value)
    }
    #[getter]
    fn template(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.template)
    }
    #[setter]
    fn set_template(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.template, value)
    }
    #[getter]
    fn application(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.application)
    }
    #[setter]
    fn set_application(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.application, value)
    }
    #[getter]
    fn application_version(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.application_version)
    }
    #[setter]
    fn set_application_version(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.application_version, value)
    }
    #[getter]
    fn presentation_format(&self, py: Python<'_>) -> PyResult<Option<String>> {
        self.text(py, |p| &mut p.presentation_format)
    }
    #[setter]
    fn set_presentation_format(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |p| &mut p.presentation_format, value)
    }
    #[getter]
    fn pages(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.pages))
    }
    #[getter]
    fn words(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.words))
    }
    #[getter]
    fn characters(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.characters))
    }
    #[getter]
    fn characters_with_spaces(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.characters_with_spaces))
    }
    #[getter]
    fn lines(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.lines))
    }
    #[getter]
    fn paragraphs(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.paragraphs))
    }
    #[getter]
    fn slides(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.slides))
    }
    #[getter]
    fn notes(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.notes))
    }
    #[getter]
    fn total_time(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.total_time))
    }
    #[getter]
    fn hidden_slides(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.hidden_slides))
    }
    #[getter]
    fn multimedia_clips(&self, py: Python<'_>) -> PyResult<Option<i32>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.multimedia_clips))
    }
    #[getter]
    fn scale_crop(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.scale_crop))
    }
    #[getter]
    fn links_up_to_date(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.links_up_to_date))
    }
    #[getter]
    fn shared_document(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.shared_document))
    }
    #[getter]
    fn hyperlinks_changed(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        Ok(self
            .document
            .try_borrow(py)?
            .inner
            .application_properties()
            .and_then(|p| p.hyperlinks_changed))
    }
}

type CoreField = fn(&mut rdocx::CoreProperties) -> &mut Option<String>;

/// The longest text python-docx accepts for a core property.
const CORE_TEXT_LIMIT: usize = 255;

/// Read a W3CDTF date as python-docx does: a date and time, a date, a year and
/// month, or a year in the first nineteen characters, then an optional
/// `+hh:mm` or `-hh:mm` offset. Anything after the time that is not an offset,
/// such as `Z` or fractional seconds, is ignored.
fn w3cdtf_fields(value: &str) -> Option<([u32; 6], i32)> {
    let split = value
        .char_indices()
        .nth(19)
        .map_or(value.len(), |(index, _)| index);
    let (stamp, offset) = value.split_at(split);
    let bytes = stamp.as_bytes();
    let number = |start: usize, end: usize| {
        let digits = bytes.get(start..end)?;
        digits
            .iter()
            .all(u8::is_ascii_digit)
            .then(|| stamp[start..end].parse().ok())
            .flatten()
    };
    let separators = |expected: &[(usize, u8)]| {
        expected
            .iter()
            .all(|(index, byte)| bytes.get(*index) == Some(byte))
    };
    let fields = match bytes.len() {
        19 if separators(&[(4, b'-'), (7, b'-'), (10, b'T'), (13, b':'), (16, b':')]) => [
            number(0, 4)?,
            number(5, 7)?,
            number(8, 10)?,
            number(11, 13)?,
            number(14, 16)?,
            number(17, 19)?,
        ],
        10 if separators(&[(4, b'-'), (7, b'-')]) => {
            [number(0, 4)?, number(5, 7)?, number(8, 10)?, 0, 0, 0]
        }
        7 if separators(&[(4, b'-')]) => [number(0, 4)?, number(5, 7)?, 1, 0, 0, 0],
        4 => [number(0, 4)?, 1, 1, 0, 0, 0],
        _ => return None,
    };
    let minutes = if offset.len() == 6 {
        let offset = offset.as_bytes();
        let sign = match offset[0] {
            b'+' => 1,
            b'-' => -1,
            _ => return None,
        };
        if offset[3] != b':'
            || ![1, 2, 4, 5]
                .iter()
                .all(|index| offset[*index].is_ascii_digit())
        {
            return None;
        }
        let digit = |index: usize| i32::from(offset[index] - b'0');
        sign * ((digit(1) * 10 + digit(2)) * 60 + digit(4) * 10 + digit(5))
    } else {
        0
    };
    Some((fields, minutes))
}

/// Convert a stored W3CDTF date to an aware UTC `datetime`, or `None` when it
/// cannot be read, has an offset of a day or more, or falls outside the
/// `datetime` range once converted to UTC.
fn w3cdtf_to_datetime(py: Python<'_>, value: &str) -> PyResult<Option<Py<PyAny>>> {
    let Some(([year, month, day, hour, minute, second], offset)) = w3cdtf_fields(value) else {
        return Ok(None);
    };
    let datetime = py.import("datetime")?;
    let timezone = datetime.getattr("timezone")?;
    let utc = timezone.getattr("utc")?;
    let delta = datetime
        .getattr("timedelta")?
        .call((0, i64::from(offset) * 60), None)?;
    let constructor = datetime.getattr("datetime")?;
    let stamp = timezone
        .call1((delta,))
        .and_then(|zone| constructor.call1((year, month, day, hour, minute, second, 0, zone)))
        .and_then(|stamp| stamp.call_method1("astimezone", (utc,)));
    match stamp {
        Ok(stamp) => Ok(Some(stamp.unbind())),
        Err(error)
            if error.is_instance_of::<PyValueError>(py)
                || error.is_instance_of::<PyOverflowError>(py) =>
        {
            Ok(None)
        }
        Err(error) => Err(error),
    }
}

/// Write a `datetime` as a UTC W3CDTF date. A naive value is taken as UTC, as
/// python-docx does, and an aware one is converted to UTC first.
fn datetime_to_w3cdtf(value: &Bound<'_, PyAny>) -> PyResult<String> {
    let datetime = value.py().import("datetime")?;
    if !value.is_instance(&datetime.getattr("datetime")?)? {
        return Err(PyTypeError::new_err(
            "a core property date must be a datetime.datetime",
        ));
    }
    let value = if value.call_method0("utcoffset")?.is_none() {
        value.clone()
    } else {
        value.call_method1(
            "astimezone",
            (datetime.getattr("timezone")?.getattr("utc")?,),
        )?
    };
    let field = |name: &str| value.getattr(name)?.extract::<u32>();
    Ok(format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}Z",
        field("year")?,
        field("month")?,
        field("day")?,
        field("hour")?,
        field("minute")?,
        field("second")?,
    ))
}

/// The package core properties (`docProps/core.xml`) under python-docx's
/// attribute names.
///
/// Text properties read as an empty string when absent, `revision` as zero,
/// and dates as `None`. Assigning `None` or empty text removes a property.
/// A write replaces the native model and creates the part, its package
/// relationship and its content type when the document has none. It changes
/// no content, so handles stay valid.
#[pyclass(name = "CoreProperties")]
pub struct PyCoreProperties {
    document: Py<PyDocument>,
}

impl PyCoreProperties {
    fn read(&self, py: Python<'_>, field: CoreField) -> PyResult<Option<String>> {
        let document = self.document.try_borrow(py)?;
        let Some(properties) = document.inner.core_properties() else {
            return Ok(None);
        };
        let mut properties = properties.clone();
        Ok(field(&mut properties).take())
    }

    fn write(&self, py: Python<'_>, field: CoreField, value: Option<String>) -> PyResult<()> {
        let mut document = self.document.try_borrow_mut(py)?;
        let mut properties = document
            .inner
            .core_properties()
            .cloned()
            .unwrap_or_default();
        let value = value.filter(|value| !value.is_empty());
        if *field(&mut properties) == value {
            return Ok(());
        }
        *field(&mut properties) = value;
        document
            .inner
            .set_core_properties(properties)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn text(&self, py: Python<'_>, field: CoreField) -> PyResult<String> {
        Ok(self.read(py, field)?.unwrap_or_default())
    }

    fn set_text(&self, py: Python<'_>, field: CoreField, value: Option<String>) -> PyResult<()> {
        if value
            .as_deref()
            .is_some_and(|value| value.chars().count() > CORE_TEXT_LIMIT)
        {
            return Err(PyValueError::new_err(format!(
                "a core property holds at most {CORE_TEXT_LIMIT} characters"
            )));
        }
        self.write(py, field, value)
    }

    fn date(&self, py: Python<'_>, field: CoreField) -> PyResult<Option<Py<PyAny>>> {
        match self.read(py, field)? {
            Some(value) => w3cdtf_to_datetime(py, &value),
            None => Ok(None),
        }
    }

    fn set_date(
        &self,
        py: Python<'_>,
        field: CoreField,
        value: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let value = value
            .filter(|value| !value.is_none())
            .map(datetime_to_w3cdtf)
            .transpose()?;
        self.write(py, field, value)
    }
}

#[pymethods]
impl PyCoreProperties {
    #[getter]
    fn author(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.creator)
    }
    #[setter]
    fn set_author(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.creator, value)
    }
    #[getter]
    fn category(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.category)
    }
    #[setter]
    fn set_category(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.category, value)
    }
    #[getter]
    fn comments(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.description)
    }
    #[setter]
    fn set_comments(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.description, value)
    }
    #[getter]
    fn content_status(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.content_status)
    }
    #[setter]
    fn set_content_status(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.content_status, value)
    }
    #[getter]
    fn created(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        self.date(py, |properties| &mut properties.created)
    }
    #[setter]
    fn set_created(&self, py: Python<'_>, value: Option<&Bound<'_, PyAny>>) -> PyResult<()> {
        self.set_date(py, |properties| &mut properties.created, value)
    }
    #[getter]
    fn identifier(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.identifier)
    }
    #[setter]
    fn set_identifier(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.identifier, value)
    }
    #[getter]
    fn keywords(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.keywords)
    }
    #[setter]
    fn set_keywords(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.keywords, value)
    }
    #[getter]
    fn language(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.language)
    }
    #[setter]
    fn set_language(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.language, value)
    }
    #[getter]
    fn last_modified_by(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.last_modified_by)
    }
    #[setter]
    fn set_last_modified_by(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.last_modified_by, value)
    }
    #[getter]
    fn last_printed(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        self.date(py, |properties| &mut properties.last_printed)
    }
    #[setter]
    fn set_last_printed(&self, py: Python<'_>, value: Option<&Bound<'_, PyAny>>) -> PyResult<()> {
        self.set_date(py, |properties| &mut properties.last_printed, value)
    }
    #[getter]
    fn modified(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        self.date(py, |properties| &mut properties.modified)
    }
    #[setter]
    fn set_modified(&self, py: Python<'_>, value: Option<&Bound<'_, PyAny>>) -> PyResult<()> {
        self.set_date(py, |properties| &mut properties.modified, value)
    }
    #[getter]
    fn revision(&self, py: Python<'_>) -> PyResult<i64> {
        Ok(self
            .read(py, |properties| &mut properties.revision)?
            .and_then(|value| value.trim().parse::<i64>().ok())
            .map_or(0, |value| value.max(0)))
    }
    #[setter]
    fn set_revision(&self, py: Python<'_>, value: Option<i64>) -> PyResult<()> {
        if value.is_some_and(|value| value < 1) {
            return Err(PyValueError::new_err("revision must be a positive integer"));
        }
        self.write(
            py,
            |properties| &mut properties.revision,
            value.map(|value| value.to_string()),
        )
    }
    #[getter]
    fn subject(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.subject)
    }
    #[setter]
    fn set_subject(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.subject, value)
    }
    #[getter]
    fn title(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.title)
    }
    #[setter]
    fn set_title(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.title, value)
    }
    #[getter]
    fn version(&self, py: Python<'_>) -> PyResult<String> {
        self.text(py, |properties| &mut properties.version)
    }
    #[setter]
    fn set_version(&self, py: Python<'_>, value: Option<String>) -> PyResult<()> {
        self.set_text(py, |properties| &mut properties.version, value)
    }
}

// Only current physical owners are retained. A committed mutation supplies the
// replacement inventory before any state is published.
#[derive(Clone)]
#[cfg_attr(any(test, debug_assertions), derive(Debug, PartialEq, Eq))]
pub(crate) enum WordOwnerLocation {
    Paragraph(rdocx::ContentLocation),
    Run(rdocx::ContentLocation, rdocx_oxml::text::AcceptedRunPath),
    Table(rdocx::ContentLocation),
    Cell {
        table: rdocx::ContentLocation,
        row: usize,
        cell: usize,
        story: rdocx::StoryId,
    },
    Section(usize),
    Hyperlink(rdocx::ContentLocation, usize),
}

#[derive(Clone, Default)]
#[cfg_attr(any(test, debug_assertions), derive(Debug, PartialEq, Eq))]
enum WordReadFacts {
    #[default]
    None,
    Paragraph(String),
    // One entry per modeled row/cell, containing the facade paragraph count.
    Table(Vec<Vec<usize>>),
}

#[cfg_attr(any(test, debug_assertions), derive(Debug, PartialEq, Eq))]
struct WordOwnerAddress {
    location: WordOwnerLocation,
    parent: Option<usize>,
    body_slot: Option<usize>,
    projection_ordinal: Option<usize>,
    read_facts: WordReadFacts,
}

pub(crate) struct WordOwner {
    location: WordOwnerLocation,
    parent: Option<usize>,
    body_slot: Option<usize>,
    projection_ordinal: Option<usize>,
    read_facts: WordReadFacts,
    owner: RevisionState,
    content: Option<RevisionState>,
    properties: Option<RevisionState>,
    grid: Option<RevisionState>,
}

#[derive(Clone, Copy)]
pub(crate) enum WordView {
    Owner,
    Content,
    Properties,
    Grid,
}

struct WordOwnerIndexes {
    by_generation: IndexMap<u64, usize>,
    by_route: IndexMap<u64, Vec<usize>>,
    direct_body_paragraphs: IndexMap<usize, usize>,
    body_paragraphs: Option<Vec<Option<rdocx::ContentLocation>>>,
    body_tables: Vec<Option<rdocx::ContentLocation>>,
    cell_paragraphs: HashMap<(usize, usize, usize), Vec<rdocx::ContentLocation>>,
    paragraphs_by_parent: IndexMap<usize, Vec<usize>>,
    tables_by_parent: IndexMap<usize, Vec<usize>>,
    cells_by_parent: IndexMap<usize, Vec<usize>>,
    runs_by_parent: IndexMap<usize, Vec<usize>>,
}

/// A multiply-rotate hasher over machine words, for owner routes and the
/// owner index maps. Their keys are process-local integers and route
/// hashes whose bucket members are still compared with `same_route`, so
/// they need no keyed hash, and a body edit indexes every owner again.
#[derive(Default)]
struct IndexHasher(u64);

/// A map of the owner indexes.
type IndexMap<K, V> = HashMap<K, V, std::hash::BuildHasherDefault<IndexHasher>>;

impl Hasher for IndexHasher {
    fn finish(&self) -> u64 {
        self.0
    }

    fn write(&mut self, bytes: &[u8]) {
        for chunk in bytes.chunks(8) {
            let mut word = [0; 8];
            word[..chunk.len()].copy_from_slice(chunk);
            self.write_u64(u64::from_le_bytes(word));
        }
    }

    fn write_u64(&mut self, value: u64) {
        self.0 = (self.0.rotate_left(5) ^ value).wrapping_mul(0x517c_c1b7_2722_0a95);
    }

    fn write_usize(&mut self, value: usize) {
        self.write_u64(value as u64);
    }
}

fn move_route_index(
    by_route: &mut IndexMap<u64, Vec<usize>>,
    old_hash: u64,
    new_hash: u64,
    owner_index: usize,
) {
    if old_hash == new_hash {
        return;
    }
    if let Some(bucket) = by_route.get_mut(&old_hash) {
        bucket.retain(|&idx| idx != owner_index);
        if bucket.is_empty() {
            by_route.remove(&old_hash);
        }
    }
    by_route.entry(new_hash).or_default().push(owner_index);
}

fn update_piece_cell_metadata(
    owners: &mut WordBlockOwners,
    row: usize,
    cell: usize,
    local_story_index: usize,
    local_new_story: &rdocx::StoryId,
    new_base: usize,
    updated_paragraphs: Option<&[(String, Vec<rdocx_oxml::text::AcceptedRunPath>)]>,
) {
    if let Some((_, r, c, story)) = owners.facts.cells.get_mut(local_story_index)
        && *r == row
        && *c == cell
    {
        *story = local_new_story.clone();
    }
    let mut item_ordinal = 0usize;
    for (loc, _, _) in &mut owners.facts.items {
        if loc.story().kind() == rdocx::StoryKind::TableCell
            && loc.story().owner_index() == local_story_index
        {
            *loc = rdocx::ContentLocation::new(
                local_new_story.clone(),
                loc.item_kind(),
                vec![new_base + item_ordinal],
            );
            item_ordinal += 1;
        }
    }
    let mut para_ordinal = 0usize;
    for (loc, text, runs) in &mut owners.facts.paragraphs {
        if loc.story().kind() == rdocx::StoryKind::TableCell
            && loc.story().owner_index() == local_story_index
        {
            *loc = rdocx::ContentLocation::new(
                local_new_story.clone(),
                rdocx::StoryItemKind::Paragraph,
                vec![new_base + para_ordinal],
            );
            if let Some(updated) = updated_paragraphs.and_then(|p| p.get(para_ordinal)) {
                *text = updated.0.clone();
                *runs = updated.1.clone();
            }
            para_ordinal += 1;
        }
    }
    if let Some((routes, _)) = owners.cell_paragraphs.as_mut()
        && let Some(locs) = routes.get_mut(&(0, row, cell))
    {
        for (ordinal, loc) in locs.iter_mut().enumerate() {
            *loc = rdocx::ContentLocation::new(
                local_new_story.clone(),
                rdocx::StoryItemKind::Paragraph,
                vec![new_base + ordinal],
            );
        }
    }
}

impl WordOwnerLocation {
    fn route_hash(&self) -> u64 {
        let mut hash = IndexHasher::default();
        std::mem::discriminant(self).hash(&mut hash);
        let mut content = |location: &rdocx::ContentLocation| {
            let story = location.story();
            story.kind().hash(&mut hash);
            // Equal routes share their part, so its length tells parts apart
            // well enough for buckets.
            story.part_name().len().hash(&mut hash);
            story.owner_index().hash(&mut hash);
            location.item_kind().hash(&mut hash);
            location.index_path().hash(&mut hash);
        };
        match self {
            Self::Paragraph(location) | Self::Table(location) => content(location),
            Self::Run(location, path) => {
                content(location);
                path.hash(&mut hash);
            }
            Self::Cell {
                table, row, cell, ..
            } => {
                content(table);
                row.hash(&mut hash);
                cell.hash(&mut hash);
            }
            Self::Section(index) => index.hash(&mut hash),
            Self::Hyperlink(location, index) => {
                content(location);
                index.hash(&mut hash);
            }
        }
        hash.finish()
    }
}

impl WordOwnerIndexes {
    fn prepare(owners: &[WordOwner], projections: WordIndexProjections) -> PyResult<Self> {
        let WordIndexProjections {
            body_paragraphs,
            cell_paragraphs,
            table_slots,
        } = projections;
        let mut indexes = Self {
            by_generation: IndexMap::default(),
            by_route: IndexMap::default(),
            direct_body_paragraphs: IndexMap::default(),
            body_paragraphs,
            body_tables: Vec::new(),
            cell_paragraphs,
            paragraphs_by_parent: IndexMap::default(),
            tables_by_parent: IndexMap::default(),
            cells_by_parent: IndexMap::default(),
            runs_by_parent: IndexMap::default(),
        };
        let fail =
            |_| pyo3::exceptions::PyMemoryError::new_err("Word owner index allocation failed");
        indexes
            .by_generation
            .try_reserve(owners.len())
            .map_err(fail)?;
        indexes.by_route.try_reserve(owners.len()).map_err(fail)?;
        indexes
            .direct_body_paragraphs
            .try_reserve(owners.len())
            .map_err(fail)?;
        let body_tables = indexes.index_owners(owners, 7);
        indexes.body_tables = table_slots
            .into_iter()
            .map(|slot| slot.and_then(|slot| body_tables.get(&slot).cloned()))
            .collect();
        Ok(indexes)
    }

    fn prepare_addresses(
        locations: &[WordOwnerAddress],
        projections: WordIndexProjections,
    ) -> PyResult<Self> {
        let WordIndexProjections {
            body_paragraphs,
            cell_paragraphs,
            table_slots,
        } = projections;
        let mut indexes = Self::prepare(
            &[],
            WordIndexProjections {
                body_paragraphs,
                cell_paragraphs,
                table_slots: Vec::new(),
            },
        )?;
        let fail =
            |_| pyo3::exceptions::PyMemoryError::new_err("Word owner index allocation failed");
        indexes
            .by_generation
            .try_reserve(locations.len())
            .map_err(fail)?;
        indexes
            .by_route
            .try_reserve(locations.len())
            .map_err(fail)?;
        let mut tables = HashMap::new();
        for (index, address) in locations.iter().enumerate() {
            note_visited_owner_record();
            indexes.index_location(
                index,
                &address.location,
                address.parent,
                address.body_slot,
                &mut tables,
            );
        }
        indexes.body_tables = table_slots
            .into_iter()
            .map(|slot| slot.and_then(|slot| tables.get(&slot).cloned()))
            .collect();
        Ok(indexes)
    }

    /// Index `owners` again after they moved in place, keeping the document
    /// projections, which the caller moves with them.
    fn index_owners_again(&mut self, owners: &[WordOwner]) {
        self.by_generation.clear();
        self.by_generation.reserve(owners.len());
        // Route buckets keep their allocations, and those left empty go.
        self.by_route.values_mut().for_each(Vec::clear);
        self.by_route
            .reserve(owners.len().saturating_sub(self.by_route.len()));
        self.direct_body_paragraphs.clear();
        self.paragraphs_by_parent.clear();
        self.tables_by_parent.clear();
        self.cells_by_parent.clear();
        self.runs_by_parent.clear();
        self.index_owners(owners, 6);
        self.by_route.retain(|_, bucket| !bucket.is_empty());
    }

    /// Index every owner, and return the first body table owner of each
    /// direct body slot.
    fn index_owners(
        &mut self,
        owners: &[WordOwner],
        counter: usize,
    ) -> HashMap<usize, rdocx::ContentLocation> {
        let indexes = self;
        let mut body_tables = HashMap::new();
        for (index, owner) in owners.iter().enumerate() {
            note_splice_packet_work(counter);
            note_fx260_word(1);
            note_visited_owner_record();
            indexes
                .by_generation
                .insert(owner.owner.generation(), index);
            indexes.index_location(
                index,
                &owner.location,
                owner.parent,
                owner.body_slot,
                &mut body_tables,
            );
        }
        body_tables
    }

    /// The same route/parent classification is used before and after scope initialization.
    fn index_location(
        &mut self,
        index: usize,
        location: &WordOwnerLocation,
        parent: Option<usize>,
        body_slot: Option<usize>,
        body_tables: &mut HashMap<usize, rdocx::ContentLocation>,
    ) {
        self.by_route
            .entry(location.route_hash())
            .or_default()
            .push(index);
        match location {
            WordOwnerLocation::Paragraph(location) => {
                if location.story().kind() == rdocx::StoryKind::Body
                    && location.index_path().len() == 1
                    && let Some(slot) = body_slot
                {
                    self.direct_body_paragraphs.entry(slot).or_insert(index);
                }
                if let Some(parent) = parent {
                    self.paragraphs_by_parent
                        .entry(parent)
                        .or_default()
                        .push(index);
                }
            }
            WordOwnerLocation::Table(location) => {
                if location.story().kind() == rdocx::StoryKind::Body
                    && let Some(slot) = body_slot
                {
                    body_tables.entry(slot).or_insert_with(|| location.clone());
                }
                if let Some(parent) = parent {
                    self.tables_by_parent.entry(parent).or_default().push(index);
                }
            }
            WordOwnerLocation::Cell { .. } => {
                if let Some(parent) = parent {
                    self.cells_by_parent.entry(parent).or_default().push(index);
                }
            }
            WordOwnerLocation::Run(..) => {
                if let Some(parent) = parent {
                    self.runs_by_parent.entry(parent).or_default().push(index);
                }
            }
            _ => {}
        }
    }

    fn find(&self, owners: &[WordOwner], location: &WordOwnerLocation) -> Option<usize> {
        self.by_route
            .get(&location.route_hash())?
            .iter()
            .copied()
            .find(|index| {
                note_fx260_word(1);
                note_visited_owner_record();
                owners[*index].location.same_route(location)
            })
    }

    /// The lowest owner index with this route, as a linear search finds it.
    ///
    /// Local updates can reorder a bucket, so every member is compared.
    fn earliest(&self, owners: &[WordOwner], location: &WordOwnerLocation) -> Option<usize> {
        self.by_route
            .get(&location.route_hash())?
            .iter()
            .copied()
            .filter(|index| {
                note_visited_owner_record();
                owners[*index].location.same_route(location)
            })
            .min()
    }
}

pub(crate) struct PreparedPlainParagraphXml {
    revision: PreparedRevision,
    states: Vec<RevisionState>,
    runs: Vec<usize>,
    newborn: Vec<WordOwner>,
    route_buckets: HashMap<u64, Vec<usize>>,
}

pub(crate) struct PreparedWordRevision {
    pub(crate) revision: PreparedRevision,
    owners: Vec<WordOwner>,
    indexes: WordOwnerIndexes,
    snapshot_scope: RevisionState,
    /// Pieces for the candidate, or `None` when this publication did not
    /// assemble them and the cache must reset.
    pieces: Option<WordPieces>,
}

/// Under debug assertions, check a direct read against the whole-source
/// read: the same bytes up to the root `w14` declaration, which a direct
/// read decides from the root and the read item alone.
#[cfg(debug_assertions)]
pub(crate) fn assert_direct_read(
    direct: &[u8],
    whole: impl FnOnce() -> PyResult<Vec<u8>>,
    owner: &str,
) {
    let without_w14 = |xml: &[u8]| {
        let xml = String::from_utf8_lossy(xml).into_owned();
        let root = xml.find('>').unwrap_or(xml.len());
        let declaration = r#" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
        format!(
            "{}{}",
            xml[..root].replacen(declaration, "", 1),
            &xml[root..]
        )
    };
    let whole = guarded(whole).expect("a direct read has a whole-source read");
    assert_eq!(
        without_w14(direct),
        without_w14(&whole),
        "direct {owner} XML"
    );
}

/// Under debug assertions, check a handle's route bound from an owner
/// inventory against the route the document resolves, story fingerprints
/// aside.
#[cfg(debug_assertions)]
pub(crate) fn assert_indexed_route(
    indexed: &rdocx::ContentLocation,
    native: impl FnOnce() -> rdocx::Result<rdocx::ContentLocation>,
    owner: &str,
) {
    #[cfg(test)]
    let visits = fx260_word_visits();
    let native = guarded(native).expect("an indexed route resolves in the document");
    assert_eq!(
        unfingerprinted_location(indexed),
        unfingerprinted_location(&native),
        "indexed {owner} route"
    );
    #[cfg(test)]
    FX260_WORD_VISITS.with(|cell| cell.set(visits));
}

#[cfg(debug_assertions)]
fn unfingerprinted_location(location: &rdocx::ContentLocation) -> rdocx::ContentLocation {
    let story = location.story();
    rdocx::ContentLocation::new(
        rdocx::StoryId::new(story.kind(), story.part_name(), story.owner_index()),
        location.item_kind(),
        location.index_path().to_vec(),
    )
}

#[cfg(debug_assertions)]
fn unfingerprinted_owner_location(location: &WordOwnerLocation) -> WordOwnerLocation {
    match location {
        WordOwnerLocation::Paragraph(location) => {
            WordOwnerLocation::Paragraph(unfingerprinted_location(location))
        }
        WordOwnerLocation::Table(location) => {
            WordOwnerLocation::Table(unfingerprinted_location(location))
        }
        WordOwnerLocation::Run(location, path) => {
            WordOwnerLocation::Run(unfingerprinted_location(location), path.clone())
        }
        WordOwnerLocation::Hyperlink(location, index) => {
            WordOwnerLocation::Hyperlink(unfingerprinted_location(location), *index)
        }
        WordOwnerLocation::Cell {
            table,
            row,
            cell,
            story,
        } => WordOwnerLocation::Cell {
            table: unfingerprinted_location(table),
            row: *row,
            cell: *cell,
            story: rdocx::StoryId::new(story.kind(), story.part_name(), story.owner_index()),
        },
        WordOwnerLocation::Section(index) => WordOwnerLocation::Section(*index),
    }
}

fn word_owner_capture(
    counter: &RevisionCounter,
    owners: &[WordOwner],
    document_scopes: (RevisionState, &RevisionState),
    index: usize,
    segments: smallvec::SmallVec<[PathSeg; 5]>,
    view: WordView,
    furniture_scope: Option<&RevisionState>,
) -> PyResult<(ContentPath, RevisionState)> {
    let (document_scope, removal_scope) = document_scopes;
    note_visited_owner_record();
    let target = &owners[index];
    // Every structural publisher retires unproved current-owner states. Actual
    // Run handles retain the conservative document epoch and its first cause.
    let mut states = vec![removal_scope.clone(), target.owner.clone()];
    if matches!(&target.location, WordOwnerLocation::Run(..)) {
        states.push(document_scope);
    }
    if let Some(scope) = furniture_scope {
        states.push(scope.clone());
    }
    let child = match view {
        WordView::Owner => None,
        WordView::Content => target.content.as_ref(),
        WordView::Properties => target.properties.as_ref(),
        WordView::Grid => target.grid.as_ref(),
    };
    if let Some(child) = child {
        states.push(child.clone());
    }
    let mut parent = target.parent;
    while let Some(index) = parent {
        let ancestor = &owners[index];
        states.push(ancestor.owner.clone());
        if let Some(content) = &ancestor.content {
            states.push(content.clone());
        }
        if let Some(grid) = &ancestor.grid {
            states.push(grid.clone());
        }
        parent = ancestor.parent;
    }
    let path = counter
        .capture_scopes(segments, &states)
        .map_err(revision_to_pyerr)?;
    Ok((path, target.owner.clone()))
}

fn same_story_owner(a: &rdocx::StoryId, b: &rdocx::StoryId) -> bool {
    a.kind() == b.kind() && a.part_name() == b.part_name() && a.owner_index() == b.owner_index()
}

fn same_content_owner(a: &rdocx::ContentLocation, b: &rdocx::ContentLocation) -> bool {
    same_story_owner(a.story(), b.story())
        && a.item_kind() == b.item_kind()
        && a.index_path() == b.index_path()
}

impl WordOwnerLocation {
    fn same_route(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Paragraph(a), Self::Paragraph(b)) | (Self::Table(a), Self::Table(b)) => {
                same_content_owner(a, b)
            }
            (Self::Run(a, ap), Self::Run(b, bp)) => same_content_owner(a, b) && ap == bp,
            (
                Self::Cell {
                    table: a,
                    row: ar,
                    cell: ac,
                    ..
                },
                Self::Cell {
                    table: b,
                    row: br,
                    cell: bc,
                    ..
                },
            ) => same_content_owner(a, b) && ar == br && ac == bc,
            (Self::Section(a), Self::Section(b)) => a == b,
            (Self::Hyperlink(a, ai), Self::Hyperlink(b, bi)) => {
                same_content_owner(a, b) && ai == bi
            }
            _ => false,
        }
    }

    fn scopes(&self) -> &'static [RevisionScope] {
        match self {
            Self::Paragraph(_) => &[
                RevisionScope::Owner,
                RevisionScope::Text,
                RevisionScope::Text,
            ],
            Self::Table(_) => &[RevisionScope::Owner, RevisionScope::Grid],
            Self::Hyperlink(..) => &[RevisionScope::Owner],
            Self::Run(..) | Self::Cell { .. } | Self::Section(_) => {
                &[RevisionScope::Owner, RevisionScope::Text]
            }
        }
    }
}

// Source keys include the complete physical route, not projected text ordinals.
type FormSourceKey = (
    rdocx::StoryKind,
    String,
    usize,
    rdocx::StoryItemKind,
    Vec<usize>,
);
type FormStoryKey = (rdocx::StoryKind, String, usize);

#[derive(Clone, PartialEq, Eq, Hash)]
enum FormOwnerRoute {
    Paragraph(FormSourceKey),
    Table(FormSourceKey),
    Cell(FormSourceKey, usize, usize, FormStoryKey),
    Section(usize),
}

#[derive(Default)]
struct FormSources {
    xml: HashMap<FormOwnerRoute, Option<Vec<u8>>>,
    cells: HashMap<FormOwnerRoute, usize>,
    cell_stories: HashMap<FormStoryKey, usize>,
}

fn form_source_key(location: &rdocx::ContentLocation) -> FormSourceKey {
    let story = location.story();
    (
        story.kind(),
        story.part_name().to_owned(),
        story.owner_index(),
        location.item_kind(),
        location.index_path().to_vec(),
    )
}

fn form_owner_route(location: &WordOwnerLocation) -> Option<FormOwnerRoute> {
    match location {
        WordOwnerLocation::Paragraph(location) => {
            Some(FormOwnerRoute::Paragraph(form_source_key(location)))
        }
        WordOwnerLocation::Table(location) => {
            Some(FormOwnerRoute::Table(form_source_key(location)))
        }
        WordOwnerLocation::Cell {
            table,
            row,
            cell,
            story,
        } => Some(FormOwnerRoute::Cell(
            form_source_key(table),
            *row,
            *cell,
            (
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
            ),
        )),
        WordOwnerLocation::Section(index) => Some(FormOwnerRoute::Section(*index)),
        WordOwnerLocation::Run(..) | WordOwnerLocation::Hyperlink(..) => None,
    }
}

fn word_table_read_facts(
    document: &rdocx::Document,
) -> HashMap<rdocx::ContentLocation, WordReadFacts> {
    // Optional acceleration only. The checked native reader remains the fallback
    // for source that the standalone checked table parser cannot project.
    document
        .standalone_story_item_snapshots()
        .unwrap_or_default()
        .into_iter()
        .filter(|item| item.location().item_kind() == rdocx::StoryItemKind::Table)
        .filter_map(|item| Some((item.location().clone(), word_table_facts(item.xml())?)))
        .collect()
}

/// The facade paragraph count of each modeled cell of a standalone table.
fn word_table_facts(xml: &[u8]) -> Option<WordReadFacts> {
    let table = rdocx_oxml::table::CT_Tbl::from_xml_fragment_checked(xml).ok()?;
    let rows = table
        .rows
        .iter()
        .map(|row| {
            row.cells
                .iter()
                .map(|cell| cell.paragraphs().len())
                .collect()
        })
        .collect();
    Some(WordReadFacts::Table(rows))
}

/// The four owner snapshot families of [`rdocx::Document::story_owner_snapshots`].
type WordOwnerSnapshots = (
    Vec<rdocx::StoryItemSnapshot>,
    Vec<(rdocx::ContentLocation, usize, usize, rdocx::StoryId)>,
    Vec<(rdocx::ContentLocation, Vec<u8>)>,
    Vec<(rdocx::ContentLocation, rdocx::LinkInfo)>,
);

type WordParagraphFacts = (
    rdocx::ContentLocation,
    String,
    Vec<rdocx_oxml::text::AcceptedRunPath>,
);

/// Owner facts in snapshot order: tables, paragraphs and content controls,
/// physical cells, range paragraphs, and hyperlink items.
#[derive(Clone, Default)]
struct WordOwnerFacts {
    items: Vec<(rdocx::ContentLocation, Option<usize>, WordReadFacts)>,
    cells: Vec<(rdocx::ContentLocation, usize, usize, rdocx::StoryId)>,
    paragraphs: Vec<WordParagraphFacts>,
    links: Vec<rdocx::ContentLocation>,
}

impl WordOwnerFacts {
    /// Prove every native physical cell has one indexed direct coordinate.
    /// Compute once for immutable standalone-piece facts, never per setter.
    fn has_complete_table_membership(&self, physical_cells: usize) -> bool {
        let Some((root, Some(0), WordReadFacts::Table(rows))) = self.items.first() else {
            return false;
        };
        if root.story().kind() != rdocx::StoryKind::Body
            || root.index_path() != [0]
            || self
                .items
                .iter()
                .filter(|(location, _, _)| location.item_kind() == rdocx::StoryItemKind::Table)
                .count()
                != 1
            || self.cells.len() != physical_cells
        {
            return false;
        }
        let mut coordinates = std::collections::HashSet::new();
        for (ordinal, (table, row, cell, story)) in self.cells.iter().enumerate() {
            if table != root
                || story.kind() != rdocx::StoryKind::TableCell
                || story.part_name() != root.story().part_name()
                || story.owner_index() != ordinal
                || rows.get(*row).and_then(|cells| cells.get(*cell)).is_none()
                || !coordinates.insert((*row, *cell))
            {
                return false;
            }
        }
        // Native cell_stories includes controlled and empty physical cells.
        // A projected-cell count alone cannot certify their membership/base.
        self.paragraphs.iter().all(|(location, _, _)| {
            let story = location.story();
            story.kind() == rdocx::StoryKind::TableCell
                && story.part_name() == root.story().part_name()
                && story.owner_index() < physical_cells
        })
    }
}

fn word_owner_facts(
    (snapshots, cells, paragraphs, links): WordOwnerSnapshots,
    table_facts: impl Fn(&rdocx::StoryItemSnapshot) -> Option<WordReadFacts>,
) -> rdocx::Result<Option<WordOwnerFacts>> {
    let mut items = Vec::new();
    for snapshot in snapshots.iter().filter(|snapshot| {
        matches!(
            snapshot.location().item_kind(),
            rdocx::StoryItemKind::Table
                | rdocx::StoryItemKind::Paragraph
                | rdocx::StoryItemKind::ContentControl
        )
    }) {
        let read_facts = if snapshot.location().item_kind() == rdocx::StoryItemKind::Table {
            match table_facts(snapshot) {
                Some(facts) => facts,
                None => return Ok(None),
            }
        } else {
            WordReadFacts::None
        };
        let slot = snapshot
            .direct_body_index()
            .filter(|_| snapshot.is_direct_child());
        items.push((snapshot.location().clone(), slot, read_facts));
    }
    let mut parsed = Vec::new();
    for (location, xml) in paragraphs {
        let paragraph = rdocx_oxml::CT_P::from_xml_fragment(&xml)?;
        parsed.push((
            location,
            paragraph.accepted_text(),
            paragraph.accepted_run_paths(),
        ));
    }
    Ok(Some(WordOwnerFacts {
        items,
        cells,
        paragraphs: parsed,
        links: links.into_iter().map(|(location, _)| location).collect(),
    }))
}

/// Convert completed non-end inventory routes into internal Body lookup keys.
/// Native/public locations and standalone cell stories keep physical identity.
fn binding_body_lookup_location(location: rdocx::ContentLocation) -> rdocx::ContentLocation {
    let story = location.story();
    if story.kind() != rdocx::StoryKind::Body {
        return location;
    }
    rdocx::ContentLocation::new(
        rdocx::StoryId::new(story.kind(), story.part_name(), story.owner_index()),
        location.item_kind(),
        location.index_path().to_vec(),
    )
}

/// Apply the ordinary internal Body key policy to completed addresses.
/// Standalone cell stories and sections keep their values.
fn binding_body_lookup_addresses(addresses: &mut [WordOwnerAddress]) {
    for address in addresses {
        match &mut address.location {
            WordOwnerLocation::Paragraph(location)
            | WordOwnerLocation::Table(location)
            | WordOwnerLocation::Run(location, _)
            | WordOwnerLocation::Hyperlink(location, _) => {
                *location = binding_body_lookup_location(location.clone());
            }
            WordOwnerLocation::Cell { table, .. } => {
                *table = binding_body_lookup_location(table.clone());
            }
            WordOwnerLocation::Section(_) => {}
        }
    }
}

/// Addresses from piece facts. The full path stays [`word_owner_addresses`].
fn word_piece_owner_addresses(facts: WordOwnerFacts, sections: usize) -> Vec<WordOwnerAddress> {
    let WordOwnerFacts {
        items,
        cells,
        paragraphs,
        links,
    } = facts;
    let mut result = Vec::new();
    let mut table_ordinals = HashMap::new();
    let mut body_slots = HashMap::new();
    let mut cell_parents = HashMap::new();
    let mut table_cells = HashMap::<rdocx::ContentLocation, Vec<_>>::new();
    for (table, row, cell, story) in cells {
        table_cells
            .entry(table)
            .or_default()
            .push((row, cell, story));
    }
    for (location, slot, _) in &items {
        if location.story().kind() == rdocx::StoryKind::Body
            && matches!(
                location.item_kind(),
                rdocx::StoryItemKind::Paragraph | rdocx::StoryItemKind::ContentControl
            )
            && let Some(slot) = slot
        {
            body_slots.insert(location.clone(), *slot);
        }
    }
    for (location, slot, read_facts) in items {
        if location.item_kind() != rdocx::StoryItemKind::Table {
            continue;
        }
        let ordinal = table_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let table_index = result.len();
        let cells = table_cells.remove(&location).unwrap_or_default();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Table(location.clone()),
            parent: None,
            projection_ordinal,
            read_facts,
            body_slot: slot,
        });
        for (row, cell, story) in cells {
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Cell {
                    table: location.clone(),
                    row,
                    cell,
                    story,
                },
                parent: Some(table_index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for (index, address) in result.iter().enumerate() {
        if let WordOwnerLocation::Cell { story, .. } = &address.location {
            cell_parents
                .entry((
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .or_insert(index);
        }
    }
    for address in &mut result {
        if let WordOwnerLocation::Table(location) = &address.location {
            let story = location.story();
            address.parent = cell_parents
                .get(&(
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .copied();
        }
    }
    let mut paragraph_ordinals = HashMap::new();
    for (location, text, runs) in paragraphs {
        let story = location.story();
        let parent = cell_parents
            .get(&(
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
            ))
            .copied();
        let ordinal = paragraph_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let index = result.len();
        let body_slot = if location.story().kind() == rdocx::StoryKind::Body {
            match location.index_path() {
                [_] => body_slots.get(&location).copied(),
                [control, _] => body_slots
                    .get(&rdocx::ContentLocation::new(
                        location.story().clone(),
                        rdocx::StoryItemKind::ContentControl,
                        vec![*control],
                    ))
                    .copied(),
                _ => None,
            }
        } else {
            None
        };
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Paragraph(location.clone()),
            parent,
            body_slot,
            projection_ordinal,
            read_facts: WordReadFacts::Paragraph(text),
        });
        for path in runs {
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Run(location.clone(), path),
                parent: Some(index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for index in 0..sections {
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Section(index),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        });
    }
    let mut local_indexes = HashMap::<rdocx::ContentLocation, usize>::new();
    let mut story_indexes = HashMap::<rdocx::StoryId, usize>::new();
    for location in links {
        let local = local_indexes.entry(location.clone()).or_default();
        let position = story_indexes.entry(location.story().clone()).or_default();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Hyperlink(location.clone(), *local),
            parent: None,
            body_slot: None,
            projection_ordinal: Some(*position),
            read_facts: WordReadFacts::None,
        });
        *local += 1;
        *position += 1;
    }
    // Physical joins above are complete before the stored key is made relative.
    binding_body_lookup_addresses(&mut result);
    result
}

struct WordIndexProjections {
    body_paragraphs: Option<Vec<Option<rdocx::ContentLocation>>>,
    cell_paragraphs: CellParagraphRoutes,
    table_slots: Vec<Option<usize>>,
}

type CellParagraphRoutes = HashMap<(usize, usize, usize), Vec<rdocx::ContentLocation>>;

impl WordIndexProjections {
    fn of(document: &rdocx::Document) -> Self {
        Self {
            body_paragraphs: document.paragraph_story_locations().ok().map(|locations| {
                locations
                    .into_iter()
                    .map(|location| location.map(binding_body_lookup_location))
                    .collect()
            }),
            cell_paragraphs: document
                .cell_paragraph_story_locations()
                .unwrap_or_default(),
            table_slots: (0..document.table_count())
                .map(|index| document.content_index_of_table(index))
                .collect(),
        }
    }
}

#[derive(Clone)]
struct WordBlockOwners {
    facts: WordOwnerFacts,
    relationships: Vec<String>,
    body_items: usize,
    cell_stories: usize,
    text_boxes: usize,
    paragraphs: Vec<Option<Vec<usize>>>,
    tables: usize,
    /// Complete native physical-to-indexed membership and standalone story base.
    local_table_membership: bool,
    cell_paragraphs: Option<(CellParagraphRoutes, bool)>,
    holds_field: bool,
}

fn word_block_owners(
    document: &rdocx::Document,
    block: &rdocx_oxml::BodyContent,
) -> rdocx::Result<Option<WordBlockOwners>> {
    if let rdocx_oxml::BodyContent::Paragraph(paragraph) = block
        && let Ok(Some((text, runs))) = document.direct_body_paragraph_facts(paragraph)
    {
        let context = document.body_item_context();
        let story = rdocx::StoryId::new(rdocx::StoryKind::Body, context.part_name(), 0);
        return Ok(Some(plain_paragraph_owners(&story, &text, &runs)));
    }
    if let rdocx_oxml::BodyContent::Table(table) = block
        && let Ok(Some(plain)) = document.direct_body_plain_table_facts(table)
    {
        let context = document.body_item_context();
        let body = rdocx::StoryId::new(rdocx::StoryKind::Body, context.part_name(), 0);
        let table_loc = rdocx::ContentLocation::new(body, rdocx::StoryItemKind::Table, vec![0]);
        let mut items = Vec::with_capacity(1 + plain.paragraphs.len());
        items.push((table_loc.clone(), Some(0), WordReadFacts::Table(plain.rows)));
        let mut cells = Vec::with_capacity(plain.cells.len());
        for (r, c, story) in plain.cells {
            cells.push((table_loc.clone(), r, c, story));
        }
        let cell_count = cells.len();
        let mut paragraphs = Vec::with_capacity(plain.paragraphs.len());
        for (_, _, loc, text, runs) in plain.paragraphs {
            items.push((loc.clone(), None, WordReadFacts::None));
            paragraphs.push((loc, text, runs));
        }
        let facts = WordOwnerFacts {
            items,
            cells,
            paragraphs,
            links: Vec::new(),
        };
        if let Some(owners) = table_owners(facts, cell_count) {
            return Ok(Some(owners));
        }
    }
    let rdocx::BodyItemOwners {
        snapshots,
        cells,
        paragraphs,
        links,
        cell_stories,
        text_boxes,
        paragraph_routes,
        tables,
        cell_paragraphs,
        holds_field,
    } = document.body_item_owners(block)?;
    let body = |snapshot: &&rdocx::StoryItemSnapshot| {
        snapshot.location().story().kind() == rdocx::StoryKind::Body
    };
    let direct = snapshots
        .iter()
        .filter(body)
        .filter(|snapshot| snapshot.is_direct_child())
        .map(rdocx::StoryItemSnapshot::direct_body_index)
        .collect::<Vec<_>>();
    if direct.first() != Some(&Some(0)) || direct.len() != 1 {
        return Ok(None);
    }
    let body_items = snapshots.iter().filter(body).count();
    let relationships = link_relationships(&links);
    let Some(facts) = word_owner_facts((snapshots, cells, paragraphs, links), |snapshot| {
        word_table_facts(snapshot.xml())
    })?
    else {
        return Ok(None);
    };
    Ok(Some(WordBlockOwners {
        local_table_membership: facts.has_complete_table_membership(cell_stories),
        facts,
        relationships,
        body_items,
        cell_stories,
        text_boxes,
        paragraphs: paragraph_routes,
        tables,
        cell_paragraphs,
        holds_field,
    }))
}

fn link_relationships(links: &[(rdocx::ContentLocation, rdocx::LinkInfo)]) -> Vec<String> {
    let mut relationships = links
        .iter()
        .filter_map(|(_, link)| link.rel_id.clone())
        .collect::<Vec<_>>();
    relationships.sort_unstable();
    relationships.dedup();
    relationships
}

fn plain_paragraph_owners(
    body: &rdocx::StoryId,
    text: &str,
    runs: &[rdocx_oxml::text::AcceptedRunPath],
) -> WordBlockOwners {
    let location =
        rdocx::ContentLocation::new(body.clone(), rdocx::StoryItemKind::Paragraph, vec![0]);
    WordBlockOwners {
        facts: WordOwnerFacts {
            items: vec![(location.clone(), Some(0), WordReadFacts::None)],
            cells: Vec::new(),
            paragraphs: vec![(location, text.to_owned(), runs.to_vec())],
            links: Vec::new(),
        },
        relationships: Vec::new(),
        body_items: 1,
        cell_stories: 0,
        text_boxes: 0,
        paragraphs: vec![Some(vec![0])],
        tables: 0,
        local_table_membership: false,
        cell_paragraphs: Some((HashMap::new(), true)),
        holds_field: false,
    }
}

fn table_owners(facts: WordOwnerFacts, cells: usize) -> Option<WordBlockOwners> {
    let Some((_, _, WordReadFacts::Table(rows))) = facts.items.first() else {
        return None;
    };
    let mut stories = HashMap::new();
    let mut routes = CellParagraphRoutes::new();
    for (_, row, cell, story) in &facts.cells {
        stories.insert(story.owner_index(), (*row, *cell));
        routes.insert((0, *row, *cell), Vec::new());
    }
    for (location, _, _) in &facts.paragraphs {
        if location.story().kind() == rdocx::StoryKind::TableCell
            && let Some((row, cell)) = stories.get(&location.story().owner_index())
        {
            routes
                .entry((0, *row, *cell))
                .or_default()
                .push(location.clone());
        }
    }
    routes.retain(|(_, row, cell), locations| {
        rows.get(*row).and_then(|row| row.get(*cell)) == Some(&locations.len())
    });
    Some(WordBlockOwners {
        local_table_membership: facts.has_complete_table_membership(cells),
        relationships: Vec::new(),
        body_items: 1,
        cell_stories: cells,
        text_boxes: 0,
        paragraphs: Vec::new(),
        tables: 1,
        cell_paragraphs: Some((routes, true)),
        facts,
        holds_field: false,
    })
}

fn placed_route(
    location: &rdocx::ContentLocation,
    body: &rdocx::StoryId,
    (items, stories): (usize, (usize, usize)),
) -> rdocx::ContentLocation {
    let story = location.story();
    if story.kind() == rdocx::StoryKind::Body {
        let mut placed = rdocx::ContentLocation::new(
            body.clone(),
            location.item_kind(),
            location.index_path().to_vec(),
        );
        if let Some(head) = location.index_path().first() {
            placed.set_index_path_head(head + items);
        }
        placed
    } else {
        rdocx::ContentLocation::new(
            placed_story(story, stories),
            location.item_kind(),
            location.index_path().to_vec(),
        )
    }
}

fn placed_story(story: &rdocx::StoryId, (cells, boxes): (usize, usize)) -> rdocx::StoryId {
    let mut placed = story.clone();
    let before = if story.kind() == rdocx::StoryKind::TextBox {
        boxes
    } else {
        cells
    };
    placed.set_owner_index(story.owner_index() + before);
    placed
}

#[derive(Clone)]
struct WordBlockPiece {
    block: std::sync::Arc<rdocx_oxml::BodyContent>,
    owners: Option<WordBlockOwners>,
}

struct WordPartPiece {
    kind: rdocx::StoryKind,
    part_name: String,
    xml: Vec<u8>,
    owners: Option<(WordOwnerFacts, Vec<String>)>,
}

/// Cached body blocks and related story parts.
#[derive(Clone, Default)]
pub(crate) struct WordPieces {
    context: Option<rdocx::BodyItemContext>,
    blocks: Vec<std::sync::Arc<WordBlockPiece>>,
    parts: Vec<std::sync::Arc<WordPartPiece>>,
}

/// Same-owner alignments decided without payload equality, then the model
/// nodes the pure value guard visited. Debug builds only.
#[cfg(debug_assertions)]
static WORD_PIECE_POINTER_WORK: [std::sync::atomic::AtomicUsize; 2] =
    [const { std::sync::atomic::AtomicUsize::new(0) }; 2];

fn note_word_piece_pointer_work(index: usize) {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_PIECE_POINTER_WORK[index].fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
    #[cfg(not(debug_assertions))]
    let _ = index;
}

/// Whether a block holds only primitive values, so the same allocation is
/// equal to itself and its equality reads nothing private.
///
/// Raw bytes, or a paragraph with no properties, markers, controls or other
/// typed children whose runs hold only text, tabs, breaks, symbols and
/// special characters. Every field is destructured, so a new model field or
/// run variant must be reviewed here before it can qualify.
fn pure_primitive_block(block: &rdocx_oxml::BodyContent) -> bool {
    use rdocx_oxml::text::{CT_P, CT_R, CT_Text, RunContent};
    note_word_piece_pointer_work(1);
    let paragraph = match block {
        rdocx_oxml::BodyContent::RawXml(_) => return true,
        rdocx_oxml::BodyContent::Paragraph(paragraph) => paragraph.as_ref(),
        rdocx_oxml::BodyContent::Table(_) | rdocx_oxml::BodyContent::ContentControl(_) => {
            return false;
        }
    };
    let CT_P {
        properties,
        runs,
        hyperlinks,
        comment_ranges,
        bookmark_markers,
        extra_xml,
        content_controls,
        revisions,
        equations,
    } = paragraph;
    properties.is_none()
        && hyperlinks.is_empty()
        && comment_ranges.is_empty()
        && bookmark_markers.is_empty()
        && extra_xml.is_empty()
        && content_controls.is_empty()
        && revisions.is_empty()
        && equations.is_empty()
        && runs.iter().all(|run| {
            note_word_piece_pointer_work(1);
            let CT_R {
                properties,
                content,
                extra_xml,
                extra_xml_positions,
                alt_drawings,
            } = run;
            properties.is_none()
                && extra_xml.is_empty()
                && extra_xml_positions.is_empty()
                && alt_drawings.is_empty()
                && content.iter().all(|content| {
                    note_word_piece_pointer_work(1);
                    match content {
                        RunContent::Text(CT_Text {
                            text: _,
                            preserve_space: _,
                        })
                        | RunContent::Tab
                        | RunContent::Break(_)
                        | RunContent::Symbol {
                            font: _,
                            char_code: _,
                        }
                        | RunContent::SpecialCharacter(_) => true,
                        RunContent::DeletedText(_)
                        | RunContent::Drawing(_)
                        | RunContent::Field(_)
                        | RunContent::FootnoteRef { .. }
                        | RunContent::EndnoteRef { .. }
                        | RunContent::CommentReference { .. }
                        | RunContent::Ruby(_) => false,
                    }
                })
        })
}

/// Whether a cached piece still holds the value of a current body slot.
///
/// The cached allocation itself, when it is pure primitive data, is equal
/// without comparing its payload. Every other case, including an equal value
/// in a different allocation, runs the payload equality.
fn aligned_block(piece: &WordBlockPiece, block: &std::sync::Arc<rdocx_oxml::BodyContent>) -> bool {
    #[cfg(debug_assertions)]
    if !WORD_GUARDING.with(std::cell::Cell::get) {
        WORD_PIECE_ALIGNMENTS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    }
    if std::sync::Arc::ptr_eq(&piece.block, block) && pure_primitive_block(block) {
        note_word_piece_pointer_work(0);
        return true;
    }
    piece.block.as_ref() == block.as_ref()
}

fn qualified_block(
    piece: &WordBlockPiece,
    block: &std::sync::Arc<rdocx_oxml::BodyContent>,
) -> bool {
    aligned_block(piece, block)
        && piece
            .owners
            .as_ref()
            .is_some_and(|owners| !owners.holds_field)
        && piece.block.owner_facts_reusable_by_value()
        && block.owner_facts_reusable_by_value()
}

impl WordPieces {
    fn assemble(
        &self,
        document: &rdocx::Document,
    ) -> (Self, Option<(Vec<WordOwnerAddress>, WordIndexProjections)>) {
        let context = document.body_item_context();
        let blocks = document.body_children();
        let Ok(sources) = document.story_part_sources() else {
            return (self.clone(), None);
        };
        // Sources have already resolved dot segments. OPC physical identity is
        // case insensitive even when relationship targets retain their spelling.
        let mut names = std::collections::HashSet::from([context.part_name().to_ascii_lowercase()]);
        if !sources
            .iter()
            .all(|(_, name, _)| names.insert(name.to_ascii_lowercase()))
        {
            return (self.clone(), None);
        }
        let opened_paragraphs = if self.blocks.is_empty() {
            #[cfg(test)]
            WORD_OPENED_BATCH_CALLS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            document
                .opened_plain_body_paragraph_facts()
                .ok()
                .flatten()
                .filter(|facts| facts.len() == blocks.len())
        } else {
            None
        };
        let same_context = self
            .context
            .as_ref()
            .is_some_and(|old| old.read_facts_compatible(&context));
        let changed_existing_context = self.context.is_some() && !same_context;
        let old = if same_context {
            self.blocks.as_slice()
        } else {
            &[]
        };
        let prefix = old
            .iter()
            .zip(blocks)
            .take_while(|(piece, block)| aligned_block(piece, block))
            .count();
        let suffix = old[prefix..]
            .iter()
            .rev()
            .zip(blocks[prefix..].iter().rev())
            .take_while(|(piece, block)| aligned_block(piece, block))
            .count();
        let mut pieces = Self {
            context: Some(context),
            blocks: Vec::with_capacity(blocks.len()),
            parts: Vec::new(),
        };
        for (piece, block) in old[..prefix].iter().zip(&blocks[..prefix]) {
            if qualified_block(piece, block) {
                pieces.blocks.push(std::sync::Arc::clone(piece));
            } else {
                note_word_piece_read();
                let owners = word_block_owners(document, block).ok().flatten();
                pieces.blocks.push(std::sync::Arc::new(WordBlockPiece {
                    block: std::sync::Arc::clone(block),
                    owners,
                }));
            }
        }
        for (offset, block) in blocks[prefix..blocks.len() - suffix].iter().enumerate() {
            note_word_piece_read();
            let owners = opened_paragraphs
                .as_ref()
                .and_then(|facts| facts.get(prefix + offset))
                .map(|(text, runs)| {
                    let story = rdocx::StoryId::new(
                        rdocx::StoryKind::Body,
                        pieces
                            .context
                            .as_ref()
                            .expect("current body context")
                            .part_name(),
                        0,
                    );
                    plain_paragraph_owners(&story, text, runs)
                })
                .or_else(|| word_block_owners(document, block).ok().flatten());
            // A new piece holds the current slot itself. Opened facts supply
            // owner facts only.
            pieces.blocks.push(std::sync::Arc::new(WordBlockPiece {
                block: std::sync::Arc::clone(block),
                owners,
            }));
        }
        for (piece, block) in old[old.len() - suffix..]
            .iter()
            .zip(&blocks[blocks.len() - suffix..])
        {
            if qualified_block(piece, block) {
                pieces.blocks.push(std::sync::Arc::clone(piece));
            } else {
                note_word_piece_read();
                let owners = word_block_owners(document, block).ok().flatten();
                pieces.blocks.push(std::sync::Arc::new(WordBlockPiece {
                    block: std::sync::Arc::clone(block),
                    owners,
                }));
            }
        }
        let old_parts = if same_context {
            self.parts.as_slice()
        } else {
            &[]
        };
        for (kind, part_name, xml) in sources {
            if let Some(piece) = old_parts.iter().find(|piece| {
                piece.owners.is_some()
                    && piece.kind == kind
                    && piece.part_name == part_name
                    && piece.xml == *xml
            }) {
                pieces.parts.push(piece.clone());
                continue;
            }
            note_word_piece_read();
            let owners = document
                .story_part_owner_snapshots(kind, &part_name, &xml)
                .ok()
                .and_then(|snapshots| {
                    let relationships = link_relationships(&snapshots.3);
                    word_owner_facts(snapshots, |snapshot| word_table_facts(snapshot.xml()))
                        .ok()
                        .flatten()
                        .map(|facts| (facts, relationships))
                });
            pieces.parts.push(std::sync::Arc::new(WordPartPiece {
                kind,
                part_name,
                xml: xml.into_owned(),
                owners,
            }));
        }
        let inventory = if changed_existing_context {
            None
        } else {
            pieces.inventory(document)
        };
        (pieces, inventory)
    }

    /// Keep body pieces aligned with an in-place splice of `document`.
    ///
    /// `removed` pieces at `slot` go. `inserted` is the block now at `slot`.
    /// A count or slot that does not match the document drops the body pieces
    /// and leaves related parts in place. Context is unchanged.
    fn splice(
        &mut self,
        document: &rdocx::Document,
        slot: usize,
        removed: usize,
        inserted: Option<WordBlockOwners>,
    ) {
        let blocks = document.body_children();
        let added = usize::from(inserted.is_some());
        if self.blocks.len() + added != blocks.len() + removed || slot + removed > self.blocks.len()
        {
            self.blocks.clear();
            return;
        }
        let piece = inserted.map(|owners| {
            std::sync::Arc::new(WordBlockPiece {
                block: std::sync::Arc::clone(&blocks[slot]),
                owners: Some(owners),
            })
        });
        self.blocks.splice(slot..slot + removed, piece);
    }

    fn inventory(
        &self,
        document: &rdocx::Document,
    ) -> Option<(Vec<WordOwnerAddress>, WordIndexProjections)> {
        let main = self.context.as_ref()?.part_name();
        let body = rdocx::StoryId::new(rdocx::StoryKind::Body, main, 0);
        let mut links = None;
        let mut facts = WordOwnerFacts::default();
        let mut cells = WordOwnerFacts::default();
        let mut projections = WordIndexProjections {
            body_paragraphs: Some(Vec::new()),
            cell_paragraphs: HashMap::new(),
            table_slots: Vec::new(),
        };
        let mut cell_paragraphs = Some(HashMap::new());
        let mut routed = true;
        let (mut items, mut stories, mut tables) = (0, (0, 0), 0);
        for (slot, piece) in self.blocks.iter().enumerate() {
            let owners = piece.owners.as_ref()?;
            if !owners.relationships.is_empty() {
                let valid =
                    links.get_or_insert_with(|| document.story_hyperlink_relationships(main));
                if !owners
                    .relationships
                    .iter()
                    .all(|relationship| valid.contains(relationship.as_str()))
                {
                    return None;
                }
            }
            let place =
                |location: &rdocx::ContentLocation| placed_route(location, &body, (items, stories));
            let in_body = |location: &rdocx::ContentLocation| {
                location.story().kind() == rdocx::StoryKind::Body
            };
            for (location, direct, read_facts) in &owners.facts.items {
                let family = if in_body(location) {
                    &mut facts.items
                } else {
                    &mut cells.items
                };
                family.push((place(location), direct.map(|_| slot), read_facts.clone()));
            }
            for (table, row, cell, story) in &owners.facts.cells {
                facts
                    .cells
                    .push((place(table), *row, *cell, placed_story(story, stories)));
            }
            for (location, text, runs) in &owners.facts.paragraphs {
                let family = if in_body(location) {
                    &mut facts.paragraphs
                } else {
                    &mut cells.paragraphs
                };
                family.push((place(location), text.clone(), runs.clone()));
            }
            for location in &owners.facts.links {
                let family = if in_body(location) {
                    &mut facts.links
                } else {
                    &mut cells.links
                };
                family.push(place(location));
            }
            if let Some(paragraphs) = &mut projections.body_paragraphs {
                paragraphs.extend(owners.paragraphs.iter().map(|path| {
                    path.as_ref().map(|path| {
                        let mut location = rdocx::ContentLocation::new(
                            body.clone(),
                            rdocx::StoryItemKind::Paragraph,
                            path.clone(),
                        );
                        location.set_index_path_head(path[0] + items);
                        location
                    })
                }));
            }
            if matches!(piece.block.as_ref(), rdocx_oxml::BodyContent::Table(_)) {
                projections.table_slots.push(Some(slot));
            } else {
                projections
                    .table_slots
                    .extend(std::iter::repeat_n(None, owners.tables));
            }
            if routed {
                match &owners.cell_paragraphs {
                    Some((routes, complete)) => {
                        if let Some(all) = &mut cell_paragraphs {
                            for ((table, row, cell), locations) in routes {
                                all.insert(
                                    (table + tables, *row, *cell),
                                    locations.iter().map(&place).collect(),
                                );
                            }
                        }
                        routed = *complete;
                    }
                    None => {
                        cell_paragraphs = None;
                        routed = false;
                    }
                }
            }
            items += owners.body_items;
            stories.0 += owners.cell_stories;
            stories.1 += owners.text_boxes;
            tables += owners.tables;
        }
        projections.cell_paragraphs = cell_paragraphs.unwrap_or_default();
        facts.items.append(&mut cells.items);
        facts.paragraphs.append(&mut cells.paragraphs);
        facts.links.append(&mut cells.links);
        for piece in &self.parts {
            let (owners, relationships) = piece.owners.as_ref()?;
            if !relationships.is_empty() {
                let valid = document.story_hyperlink_relationships(&piece.part_name);
                if !relationships
                    .iter()
                    .all(|relationship| valid.contains(relationship.as_str()))
                {
                    return None;
                }
            }
            facts.items.extend_from_slice(&owners.items);
            facts.cells.extend_from_slice(&owners.cells);
            facts.paragraphs.extend_from_slice(&owners.paragraphs);
            facts.links.extend_from_slice(&owners.links);
        }
        Some((
            word_piece_owner_addresses(facts, document.section_count()),
            projections,
        ))
    }
}

#[cfg(debug_assertions)]
fn owner_location_without_body(location: &WordOwnerLocation) -> WordOwnerLocation {
    let content = |location: &rdocx::ContentLocation| {
        if location.story().kind() == rdocx::StoryKind::Body {
            unfingerprinted_location(location)
        } else {
            location.clone()
        }
    };
    match location {
        WordOwnerLocation::Paragraph(location) => WordOwnerLocation::Paragraph(content(location)),
        WordOwnerLocation::Table(location) => WordOwnerLocation::Table(content(location)),
        WordOwnerLocation::Run(location, path) => {
            WordOwnerLocation::Run(content(location), path.clone())
        }
        WordOwnerLocation::Hyperlink(location, index) => {
            WordOwnerLocation::Hyperlink(content(location), *index)
        }
        WordOwnerLocation::Cell {
            table,
            row,
            cell,
            story,
        } => WordOwnerLocation::Cell {
            table: content(table),
            row: *row,
            cell: *cell,
            story: story.clone(),
        },
        WordOwnerLocation::Section(index) => WordOwnerLocation::Section(*index),
    }
}

#[cfg(debug_assertions)]
fn body_unfingerprinted_address(address: &WordOwnerAddress) -> WordOwnerAddress {
    WordOwnerAddress {
        location: owner_location_without_body(&address.location),
        parent: address.parent,
        body_slot: address.body_slot,
        projection_ordinal: address.projection_ordinal,
        read_facts: address.read_facts.clone(),
    }
}

/// Debug proof that a piece inventory matches the guarded full inventory.
/// Body story fingerprints are set aside. Other fields and projections compare
/// as the full path publishes them.
#[cfg(debug_assertions)]
fn assert_word_pieces_rebuild(
    document: &rdocx::Document,
    locations: &[WordOwnerAddress],
    projections: &WordIndexProjections,
) {
    let expected = guarded(|| word_owner_locations(document, None))
        .expect("an inventory from pieces has a rebuild");
    assert_eq!(
        locations
            .iter()
            .map(body_unfingerprinted_address)
            .collect::<Vec<_>>(),
        expected
            .iter()
            .map(body_unfingerprinted_address)
            .collect::<Vec<_>>(),
        "Word owner inventory from pieces"
    );
    let expected = guarded(|| WordIndexProjections::of(document));
    let paragraphs = |projections: &WordIndexProjections| {
        projections.body_paragraphs.as_ref().map(|locations| {
            locations
                .iter()
                .map(|location| location.as_ref().map(unfingerprinted_location))
                .collect::<Vec<_>>()
        })
    };
    assert_eq!(
        paragraphs(projections),
        paragraphs(&expected),
        "body paragraph projection from pieces"
    );
    assert_eq!(
        &projections.cell_paragraphs, &expected.cell_paragraphs,
        "cell paragraph projection from pieces"
    );
    assert_eq!(
        &projections.table_slots, &expected.table_slots,
        "body table projection from pieces"
    );
}

fn word_owner_locations(
    document: &rdocx::Document,
    form_sources: Option<&mut FormSources>,
) -> rdocx::Result<Vec<WordOwnerAddress>> {
    note_fx260_word(document.content_count().max(1));
    note_word_inventory_rebuild();
    let table_facts = word_table_read_facts(document);
    word_owner_addresses(
        document.story_owner_snapshots()?,
        &table_facts,
        Some(document),
        form_sources,
    )
}

/// The owner inventory of the given snapshots. Sections are those of
/// `document`, and a snapshot of a detached item has none.
fn word_owner_addresses(
    (snapshots, cell_snapshots, paragraph_snapshots, link_snapshots): WordOwnerSnapshots,
    table_facts: &HashMap<rdocx::ContentLocation, WordReadFacts>,
    document: Option<&rdocx::Document>,
    mut form_sources: Option<&mut FormSources>,
) -> rdocx::Result<Vec<WordOwnerAddress>> {
    let mut result = Vec::new();
    let mut table_ordinals = HashMap::new();
    if let Some(sources) = form_sources.as_deref_mut() {
        for snapshot in &snapshots {
            if snapshot.location().item_kind() == rdocx::StoryItemKind::Table {
                let key = FormOwnerRoute::Table(form_source_key(snapshot.location()));
                sources
                    .xml
                    .entry(key)
                    .and_modify(|xml| *xml = None)
                    .or_insert_with(|| Some(snapshot.xml().to_vec()));
            }
        }
        // Preserve raw multiplicity before the legacy cell-parent map collapses it.
        for (table, row, cell, story) in &cell_snapshots {
            let story_key = (
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
            );
            *sources.cell_stories.entry(story_key.clone()).or_default() += 1;
            *sources
                .cells
                .entry(FormOwnerRoute::Cell(
                    form_source_key(table),
                    *row,
                    *cell,
                    story_key,
                ))
                .or_default() += 1;
        }
    }
    let mut body_slots = HashMap::new();
    let mut cell_parents = HashMap::new();
    let mut table_cells = HashMap::<rdocx::ContentLocation, Vec<_>>::new();
    for (table, row, cell, story) in cell_snapshots {
        table_cells
            .entry(table)
            .or_default()
            .push((row, cell, story));
    }
    for snapshot in &snapshots {
        let location = snapshot.location();
        if location.story().kind() == rdocx::StoryKind::Body
            && snapshot.is_direct_child()
            && matches!(
                location.item_kind(),
                rdocx::StoryItemKind::Paragraph | rdocx::StoryItemKind::ContentControl
            )
        {
            body_slots.insert(location.clone(), snapshot.direct_body_index());
        }
    }
    for snapshot in &snapshots {
        if snapshot.location().item_kind() != rdocx::StoryItemKind::Table {
            continue;
        }
        let location = snapshot.location().clone();
        let ordinal = table_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let table_index = result.len();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Table(location.clone()),
            parent: None,
            projection_ordinal,
            read_facts: table_facts.get(&location).cloned().unwrap_or_default(),
            body_slot: if snapshot.is_direct_child() {
                snapshot.direct_body_index()
            } else {
                None
            },
        });
        for (row, cell, story) in table_cells.remove(&location).unwrap_or_default() {
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Cell {
                    table: location.clone(),
                    row,
                    cell,
                    story,
                },
                parent: Some(table_index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for (index, address) in result.iter().enumerate() {
        if let WordOwnerLocation::Cell { story, .. } = &address.location {
            cell_parents
                .entry((
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .or_insert(index);
        }
    }
    // Join nested table routes through their actual physical cell owner. An
    // unresolved route stays conservative rather than acquiring an ordinal parent.
    for address in &mut result {
        if let WordOwnerLocation::Table(location) = &address.location {
            let story = location.story();
            let parent = cell_parents
                .get(&(
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .copied();
            address.parent = parent;
        }
    }
    let mut paragraph_ordinals = HashMap::new();
    for (location, xml) in paragraph_snapshots {
        if let Some(sources) = form_sources.as_deref_mut() {
            let key = FormOwnerRoute::Paragraph(form_source_key(&location));
            sources
                .xml
                .entry(key)
                .and_modify(|source| *source = None)
                .or_insert_with(|| Some(xml.clone()));
        }
        let story = location.story();
        let parent = cell_parents
            .get(&(
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
            ))
            .copied();
        let ordinal = paragraph_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let index = result.len();
        let paragraph = rdocx_oxml::CT_P::from_xml_fragment(&xml)?;
        // Reuse the containing item's fact from this exact immutable source
        // inventory, matching the native paragraph snapshot's containing route.
        let body_slot = if location.story().kind() == rdocx::StoryKind::Body {
            let containing = match location.index_path() {
                [_] => Some(location.clone()),
                [control, _] => Some(rdocx::ContentLocation::new(
                    location.story().clone(),
                    rdocx::StoryItemKind::ContentControl,
                    vec![*control],
                )),
                _ => None,
            };
            containing.and_then(|containing| body_slots.get(&containing).copied().flatten())
        } else {
            None
        };
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Paragraph(location.clone()),
            parent,
            body_slot,
            projection_ordinal,
            read_facts: WordReadFacts::Paragraph(paragraph.accepted_text()),
        });
        for path in paragraph.accepted_run_paths() {
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Run(location.clone(), path),
                parent: Some(index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for index in 0..document.map_or(0, rdocx::Document::section_count) {
        if let (Some(sources), Some(document)) = (form_sources.as_deref_mut(), document) {
            sources.xml.insert(
                FormOwnerRoute::Section(index),
                Some(document.section_properties_xml(index)?),
            );
        }
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Section(index),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        });
    }
    let mut local_indexes = HashMap::<rdocx::ContentLocation, usize>::new();
    let mut story_indexes = HashMap::<rdocx::StoryId, usize>::new();
    for (location, _) in link_snapshots {
        let local = local_indexes.entry(location.clone()).or_default();
        let position = story_indexes.entry(location.story().clone()).or_default();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Hyperlink(location.clone(), *local),
            parent: None,
            body_slot: None,
            projection_ordinal: Some(*position),
            read_facts: WordReadFacts::None,
        });
        *local += 1;
        *position += 1;
    }
    // Physical joins above are complete before the stored key is made relative.
    binding_body_lookup_addresses(&mut result);
    Ok(result)
}

/// One direct body item that a splice inserts, with what the owner
/// inventory reads for it.
pub(crate) enum SplicedBodyItem {
    /// A plain paragraph's accepted text and run paths.
    Paragraph(String, Vec<rdocx_oxml::text::AcceptedRunPath>),
    /// A table's namespace-complete XML and its owner snapshots in a body
    /// that holds only that table.
    Table(Vec<u8>, WordOwnerSnapshots),
}

/// Plain direct body paragraphs removed from a body slot, or one item
/// inserted at it.
pub(crate) struct BodySplice {
    pub(crate) slot: usize,
    pub(crate) removed: usize,
    pub(crate) inserted: Option<SplicedBodyItem>,
}

/// A splice of the current owner inventory for one direct body edit.
///
/// The inserted item is one body story item, a plain paragraph or a table
/// with no nested table, text box or link, and the removed items are plain
/// paragraphs. So only body routes after the slot move, by the items inserted
/// less those removed, and only the cell stories after an inserted table,
/// by its cells. Every other owner keeps its place in the inventory.
pub(crate) struct BodySplicePlan {
    slot: usize,
    removed: usize,
    // The body story item index of the splice slot.
    first: usize,
    // The inserted owners, in blocks that each precede a current inventory
    // index, with next-inventory parents.
    blocks: Vec<(usize, Vec<WordOwnerAddress>)>,
    // The current inventory range of the removed paragraphs and their runs.
    removed_owners: std::ops::Range<usize>,
    // Cell story owners from the first index on move by the second.
    cells: (usize, usize),
    inserted_paragraph: bool,
    inserted_table: bool,
    // The facade paragraph and table indexes of the splice slot.
    pub(crate) paragraph: usize,
    pub(crate) table: usize,
    // The inserted table's route and the routes of its cell paragraphs.
    table_entry: Option<(rdocx::ContentLocation, Vec<CellParagraphs>)>,
    piece: Option<WordBlockOwners>,
    kept_scopes: usize,
}

/// The facade coordinates of a cell and the routes of its paragraphs.
type CellParagraphs = ((usize, usize), Vec<rdocx::ContentLocation>);

impl BodySplicePlan {
    fn added(&self) -> usize {
        self.blocks.iter().map(|(_, block)| block.len()).sum()
    }

    /// The body story item index that `item` moves to.
    fn moved(&self, item: usize) -> usize {
        if item >= self.first + self.removed {
            item + usize::from(self.inserted_paragraph || self.inserted_table) - self.removed
        } else {
            item
        }
    }

    /// The next inventory index of current owner `index`, unless removed.
    fn next_index(&self, index: usize) -> Option<usize> {
        if self.removed_owners.contains(&index) {
            return None;
        }
        let mut next = index;
        if index >= self.removed_owners.end {
            next -= self.removed_owners.len();
        }
        for (at, block) in &self.blocks {
            note_visited_owner_record();
            if index >= *at {
                next += block.len();
            }
        }
        Some(next)
    }

    /// The next inventory, in order: kept current owners and inserted ones.
    fn next_owners(&self, current: usize) -> impl Iterator<Item = NextWordOwner<'_>> + '_ {
        (0..=current).flat_map(move |index| {
            self.blocks
                .iter()
                .filter(move |(at, _)| *at == index)
                .flat_map(|(_, block)| {
                    block.iter().map(|address| {
                        note_visited_owner_record();
                        NextWordOwner::Inserted(address)
                    })
                })
                .chain(
                    (index < current && !self.removed_owners.contains(&index)).then(|| {
                        note_visited_owner_record();
                        NextWordOwner::Kept(index)
                    }),
                )
        })
    }

    /// Move the cell stories of a kept owner's routes.
    fn move_cell_stories(&self, location: &mut WordOwnerLocation, part: &str) {
        let (first, count) = self.cells;
        if count == 0 {
            return;
        }
        let route = |location: &mut rdocx::ContentLocation| {
            let story = location.story();
            if story.kind() == rdocx::StoryKind::TableCell
                && story.part_name() == part
                && story.owner_index() >= first
            {
                let mut story = story.clone();
                story.set_owner_index(story.owner_index() + count);
                *location = rdocx::ContentLocation::new(
                    story,
                    location.item_kind(),
                    location.index_path().to_vec(),
                );
            }
        };
        match location {
            WordOwnerLocation::Paragraph(location)
            | WordOwnerLocation::Table(location)
            | WordOwnerLocation::Run(location, _)
            | WordOwnerLocation::Hyperlink(location, _) => route(location),
            WordOwnerLocation::Cell { table, story, .. } => {
                route(table);
                if story.kind() == rdocx::StoryKind::TableCell
                    && story.part_name() == part
                    && story.owner_index() >= first
                {
                    story.set_owner_index(story.owner_index() + count);
                }
            }
            WordOwnerLocation::Section(_) => {}
        }
    }
}

/// One owner of the next inventory.
enum NextWordOwner<'a> {
    Kept(usize),
    Inserted(&'a WordOwnerAddress),
}

/// A prepared body splice: its revision and the scope states of the next
/// inventory, in order.
pub(crate) struct PreparedBodySplice {
    pub(crate) revision: PreparedRevision,
    pub(crate) plan: BodySplicePlan,
    states: Vec<RevisionState>,
    inserted: Vec<WordOwner>,
    // The index in `states` of the first inserted owner's scopes.
    inserted_state: usize,
    snapshot_scope: RevisionState,
}

/// The body story item index of an owner's content route.
fn word_owner_body_item(location: &WordOwnerLocation) -> Option<usize> {
    let route = match location {
        WordOwnerLocation::Paragraph(location)
        | WordOwnerLocation::Table(location)
        | WordOwnerLocation::Run(location, _)
        | WordOwnerLocation::Hyperlink(location, _) => location,
        WordOwnerLocation::Cell { table, .. } => table,
        WordOwnerLocation::Section(_) => return None,
    };
    (route.story().kind() == rdocx::StoryKind::Body)
        .then(|| route.index_path().first().copied())
        .flatten()
}

/// Move the body story item index of an owner's content route.
fn move_word_owner_body_item(location: &mut WordOwnerLocation, item: usize) {
    match location {
        WordOwnerLocation::Paragraph(location)
        | WordOwnerLocation::Table(location)
        | WordOwnerLocation::Run(location, _)
        | WordOwnerLocation::Hyperlink(location, _)
        | WordOwnerLocation::Cell {
            table: location, ..
        } => location.set_index_path_head(item),
        WordOwnerLocation::Section(_) => {}
    }
}

/// Binary search that counts each probed projection record.
fn counted_partition_point(
    items: &[Option<rdocx::ContentLocation>],
    mut pred: impl FnMut(&Option<rdocx::ContentLocation>) -> bool,
) -> usize {
    let mut left = 0;
    let mut right = items.len();
    while left < right {
        let mid = left + (right - left) / 2;
        note_visited_owner_record();
        if pred(&items[mid]) {
            left = mid + 1;
        } else {
            right = mid;
        }
    }
    left
}

/// The story of an owner's content route.
fn word_owner_story(location: &WordOwnerLocation) -> Option<&rdocx::StoryId> {
    match location {
        WordOwnerLocation::Paragraph(location)
        | WordOwnerLocation::Table(location)
        | WordOwnerLocation::Run(location, _)
        | WordOwnerLocation::Hyperlink(location, _) => Some(location.story()),
        WordOwnerLocation::Cell { table, .. } => Some(table.story()),
        WordOwnerLocation::Section(_) => None,
    }
}

impl PyDocument {
    /// Plan `splice` from the current inventory alone. `None` keeps the
    /// rebuild for every case this does not prove, and debug builds check
    /// each committed splice against the rebuild.
    pub(crate) fn plan_body_splice(
        &mut self,
        py: Python<'_>,
        splice: BodySplice,
    ) -> PyResult<Option<BodySplicePlan>> {
        self.ensure_word_authority(py)?;
        let Some(body_paragraphs) = &self.indexes.body_paragraphs else {
            return Ok(None);
        };
        let content_count = self.inner.content_count();
        let Some(end_slot) = splice.slot.checked_add(splice.removed) else {
            return Ok(None);
        };
        let inserted_table = matches!(splice.inserted, Some(SplicedBodyItem::Table(..)));
        if end_slot > content_count || (splice.removed == 0) == splice.inserted.is_none() {
            return Ok(None);
        }
        let mut tables_indexed = true;
        if inserted_table {
            for location in &self.indexes.body_tables {
                note_visited_owner_record();
                if location.is_none() {
                    tables_indexed = false;
                    break;
                }
            }
        }
        if !tables_indexed
            || !(splice.slot..end_slot).all(|slot| self.inner.plain_removable_paragraph(slot))
        {
            return Ok(None);
        }
        let mut story = None;
        let mut current_slot_item = None;
        let mut previous_slot_item = None;
        let mut kept_scopes = 0;
        let mut family = 0;
        let mut table = None;
        let mut paragraph = None;
        let mut body_item = Some(0);
        for (index, owner) in self.owners.iter().enumerate() {
            note_visited_owner_record();
            note_splice_packet_work(3);
            kept_scopes += owner.location.scopes().len();
            let (next, parent) = match &owner.location {
                WordOwnerLocation::Table(_) => {
                    table = Some(index);
                    (0, owner.parent)
                }
                WordOwnerLocation::Cell { .. } => (0, table),
                WordOwnerLocation::Paragraph(location) => {
                    paragraph = Some(index);
                    if location.story().kind() == rdocx::StoryKind::Body {
                        let item = location.index_path().first().copied();
                        if body_item.is_none() || item < body_item {
                            return Ok(None);
                        }
                        body_item = item;
                    } else {
                        body_item = None;
                    }
                    (1, owner.parent)
                }
                WordOwnerLocation::Run(..) => (1, paragraph),
                WordOwnerLocation::Section(_) => (2, None),
                WordOwnerLocation::Hyperlink(..) => (3, None),
            };
            let child = matches!(
                owner.location,
                WordOwnerLocation::Cell { .. } | WordOwnerLocation::Run(..)
            );
            if next < family || (child && (parent.is_none() || owner.parent != parent)) {
                return Ok(None);
            }
            family = next;
            if let WordOwnerLocation::Paragraph(location) | WordOwnerLocation::Table(location) =
                &owner.location
                && location.story().kind() == rdocx::StoryKind::Body
            {
                story.get_or_insert(location.story());
                if let (Some(slot), Some(item)) = (owner.body_slot, location.index_path().first()) {
                    if slot == splice.slot {
                        current_slot_item.get_or_insert(*item);
                    }
                    if splice.slot > 0 && slot == splice.slot - 1 {
                        previous_slot_item.get_or_insert(*item);
                    }
                }
            }
        }
        note_fx260_word(1);
        let Some(story) = story.cloned() else {
            return Ok(None);
        };
        let part = story.part_name().to_owned();
        let first = if let Some(item) = current_slot_item {
            item
        } else if splice.removed == 0 && splice.slot > 0 {
            let Some(previous) = previous_slot_item else {
                return Ok(None);
            };
            let Some(count) = self
                .inner
                .direct_body_story_item_count(splice.slot - 1)
                .ok()
                .flatten()
            else {
                return Ok(None);
            };
            previous + count
        } else {
            return Ok(None);
        };
        // Each removed slot is the direct paragraph owner at its own item.
        for offset in 0..splice.removed {
            note_visited_owner_record();
            let Some(owner) = self
                .indexes
                .direct_body_paragraphs
                .get(&(splice.slot + offset))
                .and_then(|index| self.owners.get(*index))
            else {
                return Ok(None);
            };
            match &owner.location {
                WordOwnerLocation::Paragraph(location)
                    if location.index_path() == [first + offset] => {}
                _ => return Ok(None),
            }
        }
        let Some(cells_before) = (if inserted_table {
            self.cell_stories_before(first, &part)
        } else {
            Some(0)
        }) else {
            return Ok(None);
        };
        let removed_items = first..first + splice.removed;
        let mut removed_owners = None::<std::ops::Range<usize>>;
        let mut paragraph_at = None;
        let mut table_at = None;
        let mut cells_at = None;
        let mut paragraph_ordinal = 0;
        let mut table_ordinal = 0;
        for (index, owner) in self.owners.iter().enumerate() {
            note_fx260_word(1);
            note_visited_owner_record();
            let item = word_owner_body_item(&owner.location);
            let story = word_owner_story(&owner.location);
            let body = story.is_some_and(|story| story.kind() == rdocx::StoryKind::Body);
            let (paragraph, table) = match &owner.location {
                WordOwnerLocation::Paragraph(_) => (true, false),
                WordOwnerLocation::Table(_) => (false, true),
                _ => (false, false),
            };
            let later = matches!(
                owner.location,
                WordOwnerLocation::Section(_) | WordOwnerLocation::Hyperlink(..)
            );
            if paragraph_at.is_none() && (later || (paragraph && !(body && item < Some(first)))) {
                paragraph_at = Some(index);
            }
            if table_at.is_none()
                && (later
                    || paragraph
                    || matches!(owner.location, WordOwnerLocation::Run(..))
                    || (table && !(body && item < Some(first))))
            {
                table_at = Some(index);
            }
            let later_cell_story = story.is_some_and(|story| {
                story.part_name() != part
                    || (story.kind() == rdocx::StoryKind::TableCell
                        && story.owner_index() >= cells_before)
            });
            if cells_at.is_none() && (later || (paragraph && later_cell_story)) {
                cells_at = Some(index);
            }
            if item.is_some_and(|item| removed_items.contains(&item)) {
                // Only the removed paragraphs and their runs, contiguously.
                let contiguous = removed_owners
                    .as_ref()
                    .is_none_or(|range| range.end == index);
                if !contiguous
                    || !matches!(
                        owner.location,
                        WordOwnerLocation::Paragraph(_) | WordOwnerLocation::Run(..)
                    )
                {
                    return Ok(None);
                }
                removed_owners =
                    Some(removed_owners.map_or(index..index + 1, |range| range.start..index + 1));
                continue;
            }
            if owner.parent.is_some_and(|parent| {
                removed_owners
                    .as_ref()
                    .is_some_and(|range| range.contains(&parent))
            }) {
                return Ok(None);
            }
            if body && item < Some(first) {
                paragraph_ordinal += usize::from(paragraph);
                table_ordinal += usize::from(table);
            }
        }
        if splice.removed > 0 && removed_owners.is_none() {
            return Ok(None);
        }
        let current = self.owners.len();
        // Facade paragraphs and body tables keep source order, so the splice
        // is one contiguous run of their entries.
        let head = |location: &Option<rdocx::ContentLocation>| {
            location
                .as_ref()
                .and_then(|location| location.index_path().first().copied())
        };
        let paragraph = self.inner.paragraph_count_before_content(splice.slot);
        let Some(after) = body_paragraphs.get(paragraph..) else {
            return Ok(None);
        };
        for (offset, location) in after.iter().enumerate() {
            note_visited_owner_record();
            let fits = if offset < splice.removed {
                location.as_ref().map(rdocx::ContentLocation::index_path) == Some(&[first + offset])
            } else {
                location.is_none() || head(location) >= Some(removed_items.end)
            };
            if !fits {
                return Ok(None);
            }
        }
        if body_paragraphs[..paragraph].iter().any(|location| {
            note_visited_owner_record();
            location.is_some() && head(location) >= Some(first)
        }) {
            return Ok(None);
        }
        let table = counted_partition_point(&self.indexes.body_tables, |location| {
            head(location) < Some(first)
        });
        for location in &self.indexes.body_tables {
            note_visited_owner_record();
            if location.as_ref().is_some_and(|location| {
                location.story().kind() == rdocx::StoryKind::Body
                    && removed_items.contains(&location.index_path()[0])
            }) {
                return Ok(None);
            }
        }
        let mut plan = BodySplicePlan {
            slot: splice.slot,
            removed: splice.removed,
            first,
            blocks: Vec::new(),
            removed_owners: removed_owners.unwrap_or(0..0),
            cells: (cells_before, 0),
            inserted_paragraph: false,
            inserted_table: false,
            paragraph,
            table,
            table_entry: None,
            piece: None,
            kept_scopes,
        };
        match splice.inserted {
            None => {}
            Some(SplicedBodyItem::Paragraph(text, runs)) => {
                plan.piece = Some(plain_paragraph_owners(&story, &text, &runs));
                let at = paragraph_at.unwrap_or(current);
                let location = rdocx::ContentLocation::new(
                    story,
                    rdocx::StoryItemKind::Paragraph,
                    vec![first],
                );
                let mut block = vec![WordOwnerAddress {
                    location: WordOwnerLocation::Paragraph(location.clone()),
                    parent: None,
                    body_slot: Some(splice.slot),
                    projection_ordinal: Some(paragraph_ordinal),
                    read_facts: WordReadFacts::Paragraph(text),
                }];
                block.extend(runs.into_iter().map(|path| WordOwnerAddress {
                    location: WordOwnerLocation::Run(location.clone(), path),
                    parent: Some(at),
                    body_slot: None,
                    projection_ordinal: None,
                    read_facts: WordReadFacts::None,
                }));
                plan.blocks.push((at, block));
                plan.inserted_paragraph = true;
            }
            Some(SplicedBodyItem::Table(xml, snapshots)) => {
                let table_at = table_at.unwrap_or(current);
                let cells_at = cells_at.unwrap_or(current);
                let Some((blocks, cells, entry, piece)) = spliced_table_blocks(
                    xml,
                    snapshots,
                    &story,
                    (splice.slot, first, table_ordinal),
                    (table_at, cells_at, cells_before),
                ) else {
                    return Ok(None);
                };
                plan.blocks = blocks;
                plan.cells = (cells_before, cells);
                plan.inserted_table = true;
                plan.table_entry = Some(entry);
                plan.piece = piece;
            }
        }
        Ok(Some(plan))
    }

    /// The number of cell stories of the main part before body story item
    /// `first`, when the inventory holds every cell story of that part and
    /// can place each one: no text box story, and every cell under a body
    /// table, so that cell story owner indexes count exactly those cells.
    fn cell_stories_before(&self, first: usize, part: &str) -> Option<usize> {
        let mut cells = Vec::new();
        let mut referenced = std::collections::HashSet::new();
        for owner in &self.owners {
            note_fx260_word(1);
            note_visited_owner_record();
            if let Some(story) = word_owner_story(&owner.location)
                && story.part_name() == part
            {
                match story.kind() {
                    rdocx::StoryKind::TextBox => return None,
                    rdocx::StoryKind::TableCell => {
                        referenced.insert(story.owner_index());
                    }
                    _ => {}
                }
            }
            let WordOwnerLocation::Cell { story, .. } = &owner.location else {
                continue;
            };
            if story.part_name() != part {
                continue;
            }
            // The body table that holds this cell, through nested tables.
            let mut table = owner.parent;
            let root = loop {
                note_visited_owner_record();
                let holder = self.owners.get(table?)?;
                match &holder.location {
                    WordOwnerLocation::Table(location)
                        if location.story().kind() == rdocx::StoryKind::Body =>
                    {
                        break location.index_path().first().copied()?;
                    }
                    WordOwnerLocation::Table(_) => {
                        let parent = holder.parent?;
                        note_visited_owner_record();
                        table = self.owners.get(parent)?.parent;
                    }
                    _ => return None,
                }
            };
            cells.push((story.owner_index(), root));
        }
        cells.sort_unstable();
        let mut dense = true;
        for (index, (owner_index, _)) in cells.iter().enumerate() {
            note_visited_owner_record();
            if index != *owner_index {
                dense = false;
                break;
            }
        }
        let mut referenced_known = true;
        for owner_index in &referenced {
            note_visited_owner_record();
            if *owner_index >= cells.len() {
                referenced_known = false;
                break;
            }
        }
        let mut before = 0;
        for (_, root) in &cells {
            note_visited_owner_record();
            if *root < first {
                before += 1;
            }
        }
        let mut ordered = true;
        for (owner_index, root) in &cells {
            note_visited_owner_record();
            if (*root < first) != (*owner_index < before) {
                ordered = false;
                break;
            }
        }
        (dense && referenced_known && ordered).then_some(before)
    }

    /// Prepare a conservative or append publication of `plan`, with the
    /// retirements and births, in inventory order, that the rebuild would
    /// give, before the native edit.
    pub(crate) fn prepare_body_splice(
        &mut self,
        plan: BodySplicePlan,
        operation: &'static str,
        publication: &WordPublication,
    ) -> PyResult<PreparedBodySplice> {
        // An append keeps every owner. A conservative publication retires
        // every owner and gives the next inventory new scopes.
        let keep = match publication {
            WordPublication::AppendBody => true,
            WordPublication::Conservative => false,
            _ => return Err(PyValueError::new_err("body splice publication")),
        };
        let fail =
            |_| pyo3::exceptions::PyMemoryError::new_err("Word owner splice allocation failed");
        let current = self.owners.len();
        let scopes = |next: &NextWordOwner<'_>| match next {
            NextWordOwner::Kept(index) => self.owners[*index].location.scopes().len(),
            NextWordOwner::Inserted(address) => address.location.scopes().len(),
        };
        let kept_scopes = plan.kept_scopes;
        let mut inserted_scopes = 0;
        for (_, block) in &plan.blocks {
            for address in block {
                note_visited_owner_record();
                inserted_scopes += address.location.scopes().len();
            }
        }
        let mut births = Vec::new();
        births
            .try_reserve(inserted_scopes + if keep { 0 } else { kept_scopes } + 1)
            .map_err(fail)?;
        let mut retired = Vec::new();
        retired
            .try_reserve(if keep { 1 } else { kept_scopes + 1 })
            .map_err(fail)?;
        if !keep {
            for owner in &self.owners {
                note_visited_owner_record();
                retired.extend(owner.scope_states().cloned());
            }
        }
        for next in plan.next_owners(current) {
            note_fx260_word(1);
            match next {
                NextWordOwner::Kept(_) if keep => {}
                NextWordOwner::Kept(index) => {
                    births.extend_from_slice(self.owners[index].location.scopes());
                }
                NextWordOwner::Inserted(address) => {
                    births.extend_from_slice(address.location.scopes());
                }
            }
        }
        retired.push(
            self.snapshot_scope
                .as_ref()
                .expect("active Word authority")
                .clone(),
        );
        births.push(RevisionScope::Text);
        let revision = if keep {
            self.revisions.prepare_scopes(operation, &retired, &births)
        } else {
            self.revisions.prepare_revision(
                Some(operation),
                &retired,
                &births,
                RevisionPreparation::Replacement,
            )
        }
        .map_err(revision_to_pyerr)?;
        let mut states = Vec::new();
        states
            .try_reserve_exact(inserted_scopes + kept_scopes)
            .map_err(fail)?;
        let mut inserted = Vec::new();
        inserted.try_reserve_exact(plan.added()).map_err(fail)?;
        let mut born = 0;
        let mut inserted_state = None;
        for next in plan.next_owners(current) {
            let start = states.len();
            let count = scopes(&next);
            match next {
                NextWordOwner::Kept(index) if keep => {
                    for state in self.owners[index].scope_states() {
                        note_visited_owner_record();
                        states.push(state.clone());
                    }
                    continue;
                }
                NextWordOwner::Inserted(_) => {
                    inserted_state.get_or_insert(states.len());
                }
                NextWordOwner::Kept(_) => {}
            }
            for _ in 0..count {
                states.push(revision.born(born).expect("prepared owner birth"));
                born += 1;
            }
            if let NextWordOwner::Inserted(address) = next {
                inserted.extend(word_owners_with_states(
                    vec![WordOwnerAddress {
                        location: address.location.clone(),
                        parent: address.parent,
                        body_slot: address.body_slot,
                        projection_ordinal: address.projection_ordinal,
                        read_facts: address.read_facts.clone(),
                    }],
                    &states[start..start + count],
                ));
            }
        }
        let snapshot_scope = revision.born(born).expect("prepared snapshot birth");
        // Capacity for the commit, which moves owners and indexes them again.
        let added = plan.added();
        self.owners.try_reserve(added).map_err(fail)?;
        if let Some(paragraphs) = &mut self.indexes.body_paragraphs {
            paragraphs.try_reserve(1).map_err(fail)?;
        }
        self.indexes.body_tables.try_reserve(1).map_err(fail)?;
        note_splice_packet_work(4);
        Ok(PreparedBodySplice {
            revision,
            plan,
            states,
            inserted,
            inserted_state: inserted_state.unwrap_or(0),
            snapshot_scope,
        })
    }

    /// Capture the first owner a prepared splice inserts, the paragraph or
    /// table it places, as [`Self::capture_prepared_owner`] captures a
    /// prepared owner.
    pub(crate) fn capture_prepared_splice_owner(
        &self,
        prepared: &PreparedBodySplice,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
    ) -> PyResult<(ContentPath, RevisionState)> {
        self.revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let unbound = || PyValueError::new_err("element has no current checked physical owner");
        let address = prepared
            .plan
            .blocks
            .first()
            .and_then(|(_, block)| block.first())
            .filter(|address| address.parent.is_none())
            .ok_or_else(unbound)?;
        let at = prepared.inserted_state;
        let states = prepared
            .states
            .get(at..at + address.location.scopes().len())
            .ok_or_else(unbound)?;
        let owners = word_owners_with_states(
            vec![WordOwnerAddress {
                location: address.location.clone(),
                parent: None,
                body_slot: address.body_slot,
                projection_ordinal: address.projection_ordinal,
                read_facts: WordReadFacts::None,
            }],
            states,
        );
        let (mut path, owner) = word_owner_capture(
            &self.revisions,
            &owners,
            (
                prepared.revision.document_scope(),
                self.removal_scope.as_ref().expect("active Word authority"),
            ),
            0,
            segments,
            WordView::Owner,
            None,
        )?;
        path.revision = prepared.revision.committed_serial();
        Ok((path, owner))
    }

    /// Publish a prepared splice after its native edit: move the kept owners
    /// in place, place the inserted ones, and index the inventory again.
    pub(crate) fn commit_body_splice(
        &mut self,
        prepared: PreparedBodySplice,
        publication: &WordPublication,
    ) -> PyResult<()> {
        #[cfg(debug_assertions)]
        if matches!(publication, WordPublication::AppendBody) {
            self.assert_body_append_matches(&prepared.plan, publication);
        }
        #[cfg(not(debug_assertions))]
        let _ = publication;
        let PreparedBodySplice {
            revision,
            mut plan,
            states,
            inserted,
            snapshot_scope,
            ..
        } = prepared;
        self.revisions
            .commit_scopes(revision)
            .map_err(revision_to_pyerr)?;
        let mut part = String::new();
        for owner in &self.owners {
            note_visited_owner_record();
            if let Some(story) = word_owner_story(&owner.location)
                .filter(|story| story.kind() == rdocx::StoryKind::Body)
            {
                part = story.part_name().to_owned();
                break;
            }
        }
        self.owners.drain(plan.removed_owners.clone());
        let mut inserted = inserted.into_iter();
        let mut spans = Vec::with_capacity(plan.blocks.len());
        let mut placed = 0;
        for (at, block) in &plan.blocks {
            let start = *at + placed;
            self.owners
                .splice(start..start, inserted.by_ref().take(block.len()));
            spans.push(start..start + block.len());
            placed += block.len();
        }
        let after = plan.first + plan.removed;
        let paragraph_delta = isize::from(plan.inserted_paragraph) - plan.removed as isize;
        let moved_ordinal = |ordinal: usize, delta: isize| ordinal.saturating_add_signed(delta);
        // Kept owners take their next states, in inventory order, by move.
        let mut states = states.into_iter();
        for (index, owner) in self.owners.iter_mut().enumerate() {
            note_fx260_word(1);
            note_visited_owner_record();
            let mut inserted_here = false;
            for span in &spans {
                note_visited_owner_record();
                if span.contains(&index) {
                    inserted_here = true;
                    break;
                }
            }
            if inserted_here {
                for _ in 0..owner.location.scopes().len() {
                    states.next();
                }
                continue;
            }
            let item = word_owner_body_item(&owner.location);
            let body_route = matches!(
                &owner.location,
                WordOwnerLocation::Paragraph(location) | WordOwnerLocation::Table(location)
                    if location.story().kind() == rdocx::StoryKind::Body
            );
            if let Some(item) = item.filter(|item| *item >= after) {
                move_word_owner_body_item(&mut owner.location, plan.moved(item));
                if body_route {
                    let delta = match owner.location {
                        WordOwnerLocation::Paragraph(_) => paragraph_delta,
                        _ => isize::from(plan.inserted_table),
                    };
                    owner.projection_ordinal = owner
                        .projection_ordinal
                        .map(|ordinal| moved_ordinal(ordinal, delta));
                }
            }
            if body_route {
                owner.body_slot = owner.body_slot.map(|slot| {
                    if slot >= plan.slot + plan.removed {
                        slot + usize::from(plan.inserted_paragraph || plan.inserted_table)
                            - plan.removed
                    } else {
                        slot
                    }
                });
            }
            plan.move_cell_stories(&mut owner.location, &part);
            owner.parent = owner.parent.map(|parent| {
                plan.next_index(parent)
                    .expect("a kept owner's parent is kept")
            });
            let mut next = || states.next().expect("a prepared state for every scope");
            owner.owner = next();
            for state in [&mut owner.content, &mut owner.properties, &mut owner.grid]
                .into_iter()
                .flatten()
            {
                *state = next();
            }
        }
        self.indexes.index_owners_again(&self.owners);
        let moved = |location: &mut rdocx::ContentLocation| {
            if location.story().kind() == rdocx::StoryKind::Body {
                let item = location.index_path()[0];
                location.set_index_path_head(plan.moved(item));
            }
        };
        if let Some(paragraphs) = &mut self.indexes.body_paragraphs {
            paragraphs.drain(plan.paragraph..plan.paragraph + plan.removed);
            for location in paragraphs.iter_mut().flatten() {
                note_visited_owner_record();
                moved(location);
            }
            if plan.inserted_paragraph
                && let Some(WordOwnerLocation::Paragraph(location)) = plan
                    .blocks
                    .first()
                    .and_then(|(_, block)| block.first())
                    .map(|address| &address.location)
            {
                paragraphs.insert(plan.paragraph, Some(location.clone()));
            }
        }
        for location in self.indexes.body_tables.iter_mut().flatten() {
            note_visited_owner_record();
            moved(location);
        }
        if let Some((location, cells)) = &plan.table_entry {
            self.indexes
                .body_tables
                .insert(plan.table, Some(location.clone()));
            let mut shifted =
                HashMap::with_capacity(self.indexes.cell_paragraphs.len() + cells.len());
            for ((table, row, cell), mut locations) in self.indexes.cell_paragraphs.drain() {
                note_visited_owner_record();
                for location in &mut locations {
                    note_visited_owner_record();
                    let mut route = WordOwnerLocation::Paragraph(location.clone());
                    plan.move_cell_stories(&mut route, &part);
                    if let WordOwnerLocation::Paragraph(route) = route {
                        *location = route;
                    }
                }
                let table = if table >= plan.table {
                    table + 1
                } else {
                    table
                };
                shifted.insert((table, row, cell), locations);
            }
            for ((row, cell), locations) in cells {
                shifted.insert((plan.table, *row, *cell), locations.clone());
            }
            self.indexes.cell_paragraphs = shifted;
        }
        self.snapshot_scope = Some(snapshot_scope);
        let inserted = plan.piece.take();
        self.pieces.as_mut().expect("active pieces").splice(
            &self.inner,
            plan.slot,
            plan.removed,
            inserted,
        );
        #[cfg(debug_assertions)]
        self.assert_word_inventory_rebuilds();
        note_splice_packet_work(5);
        Ok(())
    }

    /// Under debug assertions, prove that an append keeps exactly the owners
    /// the rebuild's matcher keeps. Runs after the native edit.
    #[cfg(debug_assertions)]
    fn assert_body_append_matches(&self, plan: &BodySplicePlan, publication: &WordPublication) {
        #[cfg(test)]
        let visits = fx260_word_visits();
        let rebuilt = guarded(|| word_owner_locations(&self.inner, None))
            .expect("a spliced inventory has a rebuild");
        let mut expected = vec![None; self.owners.len() + plan.added()];
        for index in 0..self.owners.len() {
            if let Some(next) = plan.next_index(index) {
                expected[next] = Some(index);
            }
        }
        assert_eq!(
            indexed_inventory_matches(&self.owners, &rebuilt, publication),
            expected,
            "spliced Word owner matches"
        );
        #[cfg(test)]
        FX260_WORD_VISITS.with(|cell| cell.set(visits));
    }

    /// Under debug assertions, prove the inventory and its document indexes
    /// equal their rebuild from the current document, story fingerprints
    /// aside, which local edits leave stale in the inventory too.
    #[cfg(debug_assertions)]
    fn assert_word_inventory_rebuilds(&self) {
        #[cfg(test)]
        let visits = fx260_word_visits();
        let address = |location: &WordOwnerLocation,
                       parent: Option<usize>,
                       body_slot: Option<usize>,
                       projection_ordinal: Option<usize>,
                       read_facts: &WordReadFacts| WordOwnerAddress {
            location: unfingerprinted_owner_location(location),
            parent,
            body_slot,
            projection_ordinal,
            read_facts: read_facts.clone(),
        };
        let actual = self
            .owners
            .iter()
            .map(|owner| {
                address(
                    &owner.location,
                    owner.parent,
                    owner.body_slot,
                    owner.projection_ordinal,
                    &owner.read_facts,
                )
            })
            .collect::<Vec<_>>();
        let expected = guarded(|| word_owner_locations(&self.inner, None))
            .expect("a spliced inventory has a rebuild")
            .iter()
            .map(|owner| {
                address(
                    &owner.location,
                    owner.parent,
                    owner.body_slot,
                    owner.projection_ordinal,
                    &owner.read_facts,
                )
            })
            .collect::<Vec<_>>();
        assert_eq!(actual, expected, "spliced Word owner inventory");
        let indexes = guarded(|| {
            WordOwnerIndexes::prepare(&self.owners, WordIndexProjections::of(&self.inner))
        })
        .expect("a spliced inventory has rebuilt indexes");
        let locations = |locations: &[Option<rdocx::ContentLocation>]| {
            locations
                .iter()
                .map(|location| location.as_ref().map(unfingerprinted_location))
                .collect::<Vec<_>>()
        };
        assert_eq!(
            self.indexes.body_paragraphs.as_deref().map(locations),
            indexes.body_paragraphs.as_deref().map(locations),
            "spliced body paragraph index"
        );
        assert_eq!(
            locations(&self.indexes.body_tables),
            locations(&indexes.body_tables),
            "spliced body table index"
        );
        let cells = |cells: &HashMap<(usize, usize, usize), Vec<rdocx::ContentLocation>>| {
            cells
                .iter()
                .map(|(key, locations)| {
                    (
                        *key,
                        locations
                            .iter()
                            .map(unfingerprinted_location)
                            .collect::<Vec<_>>(),
                    )
                })
                .collect::<BTreeMap<_, _>>()
        };
        assert_eq!(
            cells(&self.indexes.cell_paragraphs),
            cells(&indexes.cell_paragraphs),
            "spliced cell paragraph index"
        );
        assert_eq!(
            self.indexes.direct_body_paragraphs, indexes.direct_body_paragraphs,
            "spliced direct body paragraph index"
        );
        #[cfg(test)]
        FX260_WORD_VISITS.with(|cell| cell.set(visits));
    }
}

/// The inserted blocks of a detached table placed at body story item
/// `first` of slot `slot`: the table and its cells before current owner
/// `table_at`, its cell paragraphs and runs before `cells_at`, with cell
/// story owners counted from `cells_before`. Also the number of cells, and
/// the table route with the routes of each cell's paragraphs.
#[allow(clippy::type_complexity)] // The blocks, the cell count and the index entry of one table.
fn spliced_table_blocks(
    xml: Vec<u8>,
    snapshots: WordOwnerSnapshots,
    story: &rdocx::StoryId,
    (slot, first, ordinal): (usize, usize, usize),
    (table_at, cells_at, cells_before): (usize, usize, usize),
) -> Option<(
    Vec<(usize, Vec<WordOwnerAddress>)>,
    usize,
    (rdocx::ContentLocation, Vec<CellParagraphs>),
    Option<WordBlockOwners>,
)> {
    // The detached body holds this table as its only item.
    let table_location = {
        let mut items = snapshots
            .0
            .iter()
            .filter(|item| item.location().story().kind() == rdocx::StoryKind::Body);
        let item = items.next()?;
        if items.next().is_some()
            || item.location().item_kind() != rdocx::StoryItemKind::Table
            || item.location().index_path() != [0]
        {
            return None;
        }
        item.location().clone()
    };
    let piece_facts = word_table_facts(&xml).and_then(|rows| {
        let mut facts = WordOwnerFacts {
            cells: snapshots.1.clone(),
            ..WordOwnerFacts::default()
        };
        facts.items.push((table_location.clone(), Some(0), rows));
        for (location, paragraph_xml) in &snapshots.2 {
            let paragraph = rdocx_oxml::CT_P::from_xml_fragment(paragraph_xml).ok()?;
            facts.paragraphs.push((
                location.clone(),
                paragraph.accepted_text(),
                paragraph.accepted_run_paths(),
            ));
        }
        Some(facts)
    });
    let facts = word_table_facts(&xml)
        .map(|facts| (table_location, facts))
        .into_iter()
        .collect::<HashMap<_, _>>();
    let addresses = word_owner_addresses(snapshots, &facts, None, None).ok()?;
    let cells = addresses
        .iter()
        .skip(1)
        .take_while(|address| matches!(address.location, WordOwnerLocation::Cell { .. }))
        .count();
    // The table, its cells in story order, then only their paragraphs and runs.
    let cell_story = |address: &WordOwnerAddress| match &address.location {
        WordOwnerLocation::Cell { story, .. } => Some(story.owner_index()),
        _ => None,
    };
    let in_cells = |location: &rdocx::ContentLocation| {
        location.story().kind() == rdocx::StoryKind::TableCell
            && location.story().owner_index() < cells
    };
    let cell_parent =
        |parent: Option<usize>| parent.is_some_and(|parent| (1..=cells).contains(&parent));
    let shaped = matches!(addresses.first()?.location, WordOwnerLocation::Table(_))
        && addresses[1..=cells]
            .iter()
            .enumerate()
            .all(|(index, address)| {
                cell_story(address) == Some(index) && address.parent == Some(0)
            })
        && addresses[cells + 1..]
            .iter()
            .all(|address| match &address.location {
                WordOwnerLocation::Paragraph(location) => {
                    in_cells(location) && cell_parent(address.parent)
                }
                WordOwnerLocation::Run(location, _) => {
                    in_cells(location) && address.parent.is_some_and(|parent| parent > cells)
                }
                _ => false,
            });
    if !shaped {
        return None;
    }
    // Detached owner `index` takes this next-inventory index.
    let next = |index: usize| {
        if index <= cells {
            table_at + index
        } else {
            cells_at + index
        }
    };
    let moved = |location: &rdocx::ContentLocation| {
        let mut story = location.story().clone();
        story.set_owner_index(story.owner_index() + cells_before);
        rdocx::ContentLocation::new(story, location.item_kind(), location.index_path().to_vec())
    };
    let table =
        rdocx::ContentLocation::new(story.clone(), rdocx::StoryItemKind::Table, vec![first]);
    let mut entries = Vec::with_capacity(cells);
    let mut head = Vec::with_capacity(cells + 1);
    let mut tail = Vec::with_capacity(addresses.len() - cells - 1);
    for (index, address) in addresses.into_iter().enumerate() {
        let parent = address.parent.map(next);
        let location = match &address.location {
            WordOwnerLocation::Table(_) => WordOwnerLocation::Table(table.clone()),
            WordOwnerLocation::Cell {
                row, cell, story, ..
            } => {
                let mut story = story.clone();
                story.set_owner_index(story.owner_index() + cells_before);
                entries.push(((*row, *cell), Vec::new()));
                WordOwnerLocation::Cell {
                    table: table.clone(),
                    row: *row,
                    cell: *cell,
                    story,
                }
            }
            WordOwnerLocation::Paragraph(location) => {
                let location = moved(location);
                entries[address.parent? - 1].1.push(location.clone());
                WordOwnerLocation::Paragraph(location)
            }
            WordOwnerLocation::Run(location, path) => {
                WordOwnerLocation::Run(moved(location), path.clone())
            }
            _ => return None,
        };
        let address = if index == 0 {
            WordOwnerAddress {
                location,
                parent: None,
                body_slot: Some(slot),
                projection_ordinal: Some(ordinal),
                read_facts: address.read_facts,
            }
        } else {
            WordOwnerAddress {
                location,
                parent,
                ..address
            }
        };
        if index <= cells {
            head.push(address);
        } else {
            tail.push(address);
        }
    }
    let mut blocks = vec![(table_at, head)];
    if !tail.is_empty() {
        blocks.push((cells_at, tail));
    }
    let piece = piece_facts.and_then(|facts| table_owners(facts, cells));
    Some((blocks, cells, (table, entries), piece))
}

#[derive(Clone)]
pub(crate) enum WordPublication {
    Conservative,
    FormValues,
    /// Metadata and form publication that may keep comment and text-box
    /// owners when their physical part is proved unchanged.
    ModernFormValues,
    Signing,
    AppendBody,
    HeaderFooterAppend(usize),
    ParagraphText(rdocx::ContentLocation),
    ParagraphAppend(rdocx::ContentLocation),
    TableGrid(rdocx::ContentLocation),
    HyperlinkRemove(WordOwnerLocation),
    CellText(rdocx::ContentLocation, usize, usize),
    ElementXml(WordOwnerLocation),
    RunText(WordOwnerLocation),
}

fn form_owner_certificates(
    old: &[WordOwner],
    new: &[WordOwnerAddress],
    matched: &[Option<usize>],
    before: &FormSources,
    after: &FormSources,
    eligible_parts: &std::collections::HashSet<String>,
) -> std::collections::HashSet<(usize, usize)> {
    let mut old_routes = HashMap::<FormOwnerRoute, Vec<usize>>::new();
    let mut new_routes = HashMap::<FormOwnerRoute, Vec<usize>>::new();
    for (index, owner) in old.iter().enumerate() {
        if let Some(route) = form_owner_route(&owner.location) {
            old_routes.entry(route).or_default().push(index);
        }
    }
    for (index, owner) in new.iter().enumerate() {
        if let Some(route) = form_owner_route(&owner.location) {
            new_routes.entry(route).or_default().push(index);
        }
    }
    let mut proved = std::collections::HashSet::new();
    let mut ready = vec![false; new.len()];
    for target in 0..new.len() {
        let mut stack = vec![(target, false)];
        while let Some((index, parent_ready)) = stack.pop() {
            if ready[index] {
                continue;
            }
            if !parent_ready && let Some(parent) = new[index].parent {
                stack.push((index, true));
                if !ready[parent] {
                    stack.push((parent, false));
                }
                continue;
            }
            ready[index] = true;
            let Some(route) = form_owner_route(&new[index].location) else {
                continue;
            };
            let Some(indices) = old_routes.get(&route) else {
                continue;
            };
            let [previous] = indices.as_slice() else {
                continue;
            };
            if new_routes.get(&route).map(Vec::as_slice) != Some(&[index])
                || matched[index] != Some(*previous)
            {
                continue;
            }
            let source_proved = match &route {
                FormOwnerRoute::Cell(_, _, _, story) => {
                    before.cells.get(&route) == Some(&1)
                        && after.cells.get(&route) == Some(&1)
                        && before.cell_stories.get(story) == Some(&1)
                        && after.cell_stories.get(story) == Some(&1)
                }
                FormOwnerRoute::Paragraph(key) | FormOwnerRoute::Table(key)
                    if matches!(key.0, rdocx::StoryKind::Comment | rdocx::StoryKind::TextBox) =>
                {
                    eligible_parts.contains(&key.1)
                        && matches!(
                            (before.xml.get(&route), after.xml.get(&route)),
                            (Some(Some(a)), Some(Some(b))) if a == b
                        )
                }
                _ => {
                    matches!((before.xml.get(&route), after.xml.get(&route)), (Some(Some(a)), Some(Some(b))) if a == b)
                }
            };
            if !source_proved {
                continue;
            }
            let ancestors_proved = match (old[*previous].parent, new[index].parent) {
                (Some(a), Some(b)) => proved.contains(&(a, b)),
                (None, None) => !matches!(
                    &route,
                    FormOwnerRoute::Cell(..)
                        | FormOwnerRoute::Paragraph((rdocx::StoryKind::TableCell, ..))
                        | FormOwnerRoute::Table((rdocx::StoryKind::TableCell, ..))
                ),
                _ => false,
            };
            if ancestors_proved {
                proved.insert((*previous, index));
            }
        }
    }
    proved
}

// Signing changes package infrastructure. Preserve content authority only when
// the physical source and every required ancestor survived serialization unchanged.
fn signing_owner_certificates(
    old: &[WordOwner],
    new: &[WordOwnerAddress],
    matched: &[Option<usize>],
    before: &FormSources,
    after: &FormSources,
) -> std::collections::HashSet<(usize, usize)> {
    let mut proved = form_owner_certificates(
        old,
        new,
        matched,
        before,
        after,
        &std::collections::HashSet::new(),
    );
    let mut paragraphs = HashMap::<FormSourceKey, Vec<(usize, usize)>>::new();
    for &(previous, next) in &proved {
        if let WordOwnerLocation::Paragraph(location) = &new[next].location {
            paragraphs
                .entry(form_source_key(location))
                .or_default()
                .push((previous, next));
        }
    }
    for (next, address) in new.iter().enumerate() {
        let Some(previous) = matched[next] else {
            continue;
        };
        let survives = match (&old[previous].location, &address.location) {
            (WordOwnerLocation::Run(a, left), WordOwnerLocation::Run(b, right)) => {
                left == right
                    && form_source_key(a) == form_source_key(b)
                    && matches!((old[previous].parent, address.parent), (Some(a), Some(b)) if proved.contains(&(a, b)))
            }
            (WordOwnerLocation::Hyperlink(a, left), WordOwnerLocation::Hyperlink(b, right)) => {
                left == right
                    && form_source_key(a) == form_source_key(b)
                    && paragraphs
                        .get(&form_source_key(b))
                        .is_some_and(|pairs| pairs.len() == 1)
            }
            _ => false,
        };
        if survives {
            proved.insert((previous, next));
        }
    }
    proved
}

/// Comment and text-box certificates still need the ordinary owner proof.
/// A run survives only when that proof already covers its paragraph.
fn modern_form_owner_certificates(
    old: &[WordOwner],
    new: &[WordOwnerAddress],
    matched: &[Option<usize>],
    before: &FormSources,
    after: &FormSources,
    eligible_parts: &std::collections::HashSet<String>,
) -> std::collections::HashSet<(usize, usize)> {
    let mut proved = form_owner_certificates(old, new, matched, before, after, eligible_parts);
    for (next, address) in new.iter().enumerate() {
        let Some(previous) = matched[next] else {
            continue;
        };
        let survives = match (&old[previous].location, &address.location) {
            (WordOwnerLocation::Run(a, left), WordOwnerLocation::Run(b, right)) => {
                left == right
                    && form_source_key(a) == form_source_key(b)
                    && matches!(
                        (old[previous].parent, address.parent),
                        (Some(a), Some(b)) if proved.contains(&(a, b))
                    )
            }
            _ => false,
        };
        if survives {
            proved.insert((previous, next));
        }
    }
    proved
}

fn related_owner_part(location: &WordOwnerLocation) -> Option<String> {
    let content = match location {
        WordOwnerLocation::Paragraph(location) | WordOwnerLocation::Table(location) => location,
        _ => return None,
    };
    if !matches!(
        content.story().kind(),
        rdocx::StoryKind::Comment | rdocx::StoryKind::TextBox
    ) {
        return None;
    }
    Some(content.story().part_name().to_owned())
}

/// One inventory name, or none when case-insensitive lookup is missing or repeated.
fn unique_part_name<'a>(names: &'a [String], route: &str) -> Option<&'a str> {
    let mut found = names.iter().filter(|name| name.eq_ignore_ascii_case(route));
    match (found.next(), found.next()) {
        (Some(name), None) => Some(name.as_str()),
        _ => None,
    }
}

/// Unchanged comment and text-box parts, plus whether content snapshots match.
///
/// `part_xml` is the save-equivalent XML text. A UTF-8 BOM is stripped, so
/// this is not a ZIP byte proof. `part_names`, `stories` and `part_xml` each
/// stage the package. One part is proved once. That cost is whole-package
/// validation, not a constant-time claim. A helper error is not equality.
fn unchanged_related_owner_parts(
    old: &rdocx::Document,
    new: &rdocx::Document,
    old_owners: &[WordOwner],
    new_addresses: &[WordOwnerAddress],
) -> rdocx::Result<(std::collections::HashSet<String>, bool)> {
    let mut requested = Vec::new();
    for part in old_owners
        .iter()
        .filter_map(|owner| related_owner_part(&owner.location))
        .chain(
            new_addresses
                .iter()
                .filter_map(|address| related_owner_part(&address.location)),
        )
    {
        if !requested.iter().any(|seen: &String| seen == &part) {
            requested.push(part);
        }
    }
    let old_names = old.part_names()?;
    let new_names = new.part_names()?;
    let old_stories = old.stories()?;
    let new_stories = new.stories()?;
    let mut eligible = std::collections::HashSet::new();
    for part in &requested {
        let distinct = requested
            .iter()
            .filter(|candidate| candidate.eq_ignore_ascii_case(part))
            .count();
        if distinct != 1 {
            continue;
        }
        let Some(actual_old) = unique_part_name(&old_names, part) else {
            continue;
        };
        let Some(actual_new) = unique_part_name(&new_names, part) else {
            continue;
        };
        if actual_old != actual_new || actual_old != part {
            continue;
        }
        let old_part = old_stories
            .iter()
            .filter(|story| story.part_name() == actual_old)
            .cloned()
            .collect::<Vec<_>>();
        let new_part = new_stories
            .iter()
            .filter(|story| story.part_name() == actual_new)
            .cloned()
            .collect::<Vec<_>>();
        if old_part != new_part {
            continue;
        }
        match (old.part_xml(actual_old), new.part_xml(actual_new)) {
            (Ok(before), Ok(after)) if before == after => {
                eligible.insert(actual_old.to_owned());
            }
            (Ok(_), Ok(_)) => {}
            (Err(_), _) | (_, Err(_)) => {}
        }
    }
    let preserve =
        old_stories == new_stories && old.story_item_snapshots()? == new.story_item_snapshots()?;
    Ok((eligible, preserve))
}

fn same_inventory_route(
    old: &[WordOwner],
    mut before: usize,
    new: &[WordOwnerAddress],
    mut after: usize,
) -> bool {
    loop {
        #[cfg(test)]
        FX237_ROUTE_WORK.set({
            let mut work = FX237_ROUTE_WORK.get();
            work[4] += 1;
            work
        });
        let record = &old[before];
        let address = &new[after];
        let b = &address.location;
        let parent = address.parent;
        let equal = match (&record.location, b) {
            (WordOwnerLocation::Paragraph(a), WordOwnerLocation::Paragraph(b))
                if a.story().kind() == rdocx::StoryKind::Body
                    && b.story().kind() == rdocx::StoryKind::Body
                    && record.body_slot.is_some()
                    && address.body_slot.is_some() =>
            {
                record.body_slot == address.body_slot
                    && a.index_path().len() <= 2
                    && b.index_path().len() <= 2
                    && a.index_path().get(1..) == b.index_path().get(1..)
            }
            (WordOwnerLocation::Table(a), WordOwnerLocation::Table(b))
                if a.story().kind() == rdocx::StoryKind::Body
                    && b.story().kind() == rdocx::StoryKind::Body
                    && record.body_slot.is_some()
                    && address.body_slot.is_some() =>
            {
                record.body_slot == address.body_slot
            }
            (WordOwnerLocation::Paragraph(a), WordOwnerLocation::Paragraph(b))
            | (WordOwnerLocation::Table(a), WordOwnerLocation::Table(b))
                if record.parent.is_some_and(|index| {
                    matches!(old[index].location, WordOwnerLocation::Cell { .. })
                }) && parent.is_some_and(|index| {
                    matches!(new[index].location, WordOwnerLocation::Cell { .. })
                }) =>
            {
                a.item_kind() == b.item_kind()
                    && record.projection_ordinal == address.projection_ordinal
            }
            (WordOwnerLocation::Paragraph(a), WordOwnerLocation::Paragraph(b))
            | (WordOwnerLocation::Table(a), WordOwnerLocation::Table(b)) => {
                same_story_owner(a.story(), b.story())
                    && a.item_kind() == b.item_kind()
                    && record.projection_ordinal == address.projection_ordinal
            }
            (
                WordOwnerLocation::Cell {
                    row: a, cell: ac, ..
                },
                WordOwnerLocation::Cell {
                    row: b, cell: bc, ..
                },
            ) => a == b && ac == bc,
            (WordOwnerLocation::Run(_, a), WordOwnerLocation::Run(_, b)) => a == b,
            (a, b) => a.same_route(b),
        };
        if !equal {
            return false;
        }
        match (record.parent, parent) {
            (Some(a), Some(b)) => {
                before = a;
                after = b;
            }
            (None, None) => return true,
            _ => return false,
        }
    }
}

// The legacy relation is pairwise, not transitive. Index both slot and
// projection routes, partitioning the old operands before selecting a branch.
#[derive(Clone, PartialEq, Eq, Hash)]
enum WordRouteKey {
    Slot(rdocx::StoryItemKind, usize, Vec<usize>),
    Projection(
        rdocx::StoryKind,
        String,
        usize,
        rdocx::StoryItemKind,
        Option<usize>,
    ),
    CellProjection(rdocx::StoryItemKind, Option<usize>),
    Cell(usize, usize),
    Run(rdocx_oxml::text::AcceptedRunPath),
    Section(usize),
    Hyperlink(
        rdocx::StoryKind,
        String,
        usize,
        rdocx::StoryItemKind,
        Vec<usize>,
        usize,
    ),
}

fn word_route_key(
    address: &WordOwnerAddress,
    class: usize,
    parent_cell: bool,
) -> Option<WordRouteKey> {
    match &address.location {
        WordOwnerLocation::Paragraph(location) | WordOwnerLocation::Table(location) => {
            let body = location.story().kind() == rdocx::StoryKind::Body;
            if body
                && class & 1 != 0
                && let Some(slot) = address.body_slot
            {
                let suffix = if matches!(address.location, WordOwnerLocation::Paragraph(_)) {
                    if location.index_path().len() > 2 {
                        return None;
                    }
                    location.index_path().get(1..).unwrap_or_default().to_vec()
                } else {
                    Vec::new()
                };
                let kind = if matches!(address.location, WordOwnerLocation::Paragraph(_)) {
                    rdocx::StoryItemKind::Paragraph
                } else {
                    rdocx::StoryItemKind::Table
                };
                Some(WordRouteKey::Slot(kind, slot, suffix))
            } else if parent_cell && class & 2 != 0 {
                Some(WordRouteKey::CellProjection(
                    location.item_kind(),
                    address.projection_ordinal,
                ))
            } else {
                let story = location.story();
                Some(WordRouteKey::Projection(
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                    location.item_kind(),
                    address.projection_ordinal,
                ))
            }
        }
        WordOwnerLocation::Cell { row, cell, .. } => Some(WordRouteKey::Cell(*row, *cell)),
        WordOwnerLocation::Run(_, path) => Some(WordRouteKey::Run(path.clone())),
        WordOwnerLocation::Section(index) => Some(WordRouteKey::Section(*index)),
        WordOwnerLocation::Hyperlink(location, index) => {
            let story = location.story();
            Some(WordRouteKey::Hyperlink(
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
                location.item_kind(),
                location.index_path().to_vec(),
                *index,
            ))
        }
    }
}

#[cfg(test)]
thread_local! {
    static FX237_ROUTE_WORK: std::cell::Cell<[usize; 8]> = const { std::cell::Cell::new([0; 8]) };
}

#[derive(Clone, PartialEq, Eq, Hash)]
enum PropertyOwnerKey {
    Table {
        story_kind: rdocx::StoryKind,
        part_name: String,
        path: Vec<usize>,
        cell: Option<(usize, usize)>,
    },
    Cell {
        story_kind: rdocx::StoryKind,
        part_name: String,
        path: Vec<usize>,
        row: usize,
        column: usize,
        parent_cell: Option<(usize, usize)>,
    },
    InCell {
        story_kind: rdocx::StoryKind,
        part_name: String,
        depth: usize,
        cell: (usize, usize),
        run: Option<rdocx_oxml::text::AcceptedRunPath>,
    },
    BodyItem {
        story_kind: rdocx::StoryKind,
        part_name: String,
        kind: rdocx::StoryItemKind,
        path: Vec<usize>,
    },
    BodyRun {
        story_kind: rdocx::StoryKind,
        part_name: String,
        path: Vec<usize>,
        run: rdocx_oxml::text::AcceptedRunPath,
    },
    Section(usize),
    Hyperlink {
        story_kind: rdocx::StoryKind,
        part_name: String,
        path: Vec<usize>,
        index: usize,
    },
}

fn containing_cell(
    addresses: &[WordOwnerAddress],
    mut parent: Option<usize>,
) -> Option<(usize, usize)> {
    while let Some(index) = parent {
        if let WordOwnerLocation::Cell { row, cell, .. } = &addresses[index].location {
            return Some((*row, *cell));
        }
        parent = addresses[index].parent;
    }
    None
}

fn story_part(location: &rdocx::ContentLocation) -> (rdocx::StoryKind, String) {
    let story = location.story();
    (story.kind(), story.part_name().to_owned())
}

fn property_owner_key(addresses: &[WordOwnerAddress], index: usize) -> PropertyOwnerKey {
    let address = &addresses[index];
    let cell = containing_cell(addresses, address.parent);
    match &address.location {
        WordOwnerLocation::Table(location) => {
            let (story_kind, part_name) = story_part(location);
            PropertyOwnerKey::Table {
                story_kind,
                part_name,
                path: location.index_path().to_vec(),
                cell,
            }
        }
        WordOwnerLocation::Cell {
            table,
            row,
            cell: column,
            ..
        } => {
            let (story_kind, part_name) = story_part(table);
            PropertyOwnerKey::Cell {
                story_kind,
                part_name,
                path: table.index_path().to_vec(),
                row: *row,
                column: *column,
                parent_cell: cell,
            }
        }
        WordOwnerLocation::Paragraph(location) => {
            let (story_kind, part_name) = story_part(location);
            if let Some(cell) = cell {
                PropertyOwnerKey::InCell {
                    story_kind,
                    part_name,
                    depth: location.index_path().len(),
                    cell,
                    run: None,
                }
            } else {
                PropertyOwnerKey::BodyItem {
                    story_kind,
                    part_name,
                    kind: location.item_kind(),
                    path: location.index_path().to_vec(),
                }
            }
        }
        WordOwnerLocation::Run(location, path) => {
            let (story_kind, part_name) = story_part(location);
            if let Some(cell) = cell {
                PropertyOwnerKey::InCell {
                    story_kind,
                    part_name,
                    depth: location.index_path().len(),
                    cell,
                    run: Some(path.clone()),
                }
            } else {
                PropertyOwnerKey::BodyRun {
                    story_kind,
                    part_name,
                    path: location.index_path().to_vec(),
                    run: path.clone(),
                }
            }
        }
        WordOwnerLocation::Section(index) => PropertyOwnerKey::Section(*index),
        WordOwnerLocation::Hyperlink(location, index) => {
            let (story_kind, part_name) = story_part(location);
            PropertyOwnerKey::Hyperlink {
                story_kind,
                part_name,
                path: location.index_path().to_vec(),
                index: *index,
            }
        }
    }
}

fn relocated_property_owners(
    old: &[WordOwner],
    new_addresses: &[WordOwnerAddress],
) -> Option<Vec<WordOwner>> {
    if old.len() != new_addresses.len() {
        return None;
    }
    let old_addresses = old
        .iter()
        .map(|owner| WordOwnerAddress {
            location: owner.location.clone(),
            parent: owner.parent,
            body_slot: owner.body_slot,
            projection_ordinal: owner.projection_ordinal,
            read_facts: owner.read_facts.clone(),
        })
        .collect::<Vec<_>>();
    let mut buckets: HashMap<PropertyOwnerKey, Vec<usize>> = HashMap::new();
    for index in 0..old_addresses.len() {
        buckets
            .entry(property_owner_key(&old_addresses, index))
            .or_default()
            .push(index);
    }
    let mut cursors: HashMap<PropertyOwnerKey, usize> = HashMap::new();
    let mut owners = Vec::with_capacity(new_addresses.len());
    for index in 0..new_addresses.len() {
        let key = property_owner_key(new_addresses, index);
        let bucket = buckets.get(&key)?;
        let cursor = cursors.entry(key).or_insert(0);
        if *cursor >= bucket.len() {
            return None;
        }
        let previous = &old[bucket[*cursor]];
        *cursor += 1;
        let address = &new_addresses[index];
        owners.push(WordOwner {
            location: address.location.clone(),
            parent: address.parent,
            body_slot: address.body_slot,
            projection_ordinal: address.projection_ordinal,
            read_facts: address.read_facts.clone(),
            owner: previous.owner.clone(),
            content: previous.content.clone(),
            properties: previous.properties.clone(),
            grid: previous.grid.clone(),
        });
    }
    if cursors.len() != buckets.len()
        || cursors
            .iter()
            .any(|(key, cursor)| buckets.get(key).map(Vec::len) != Some(*cursor))
    {
        return None;
    }
    Some(owners)
}

fn indexed_inventory_matches(
    old: &[WordOwner],
    new: &[WordOwnerAddress],
    publication: &WordPublication,
) -> Vec<Option<usize>> {
    let mut index = HashMap::<(Option<usize>, usize, WordRouteKey), Vec<usize>>::new();
    let mut links = HashMap::<WordRouteKey, Vec<usize>>::new();
    for (before, owner) in old.iter().enumerate() {
        let address = WordOwnerAddress {
            location: owner.location.clone(),
            parent: owner.parent,
            body_slot: owner.body_slot,
            projection_ordinal: owner.projection_ordinal,
            read_facts: owner.read_facts.clone(),
        };
        let parent_cell = owner
            .parent
            .is_some_and(|parent| matches!(old[parent].location, WordOwnerLocation::Cell { .. }));
        let body_slot = match &owner.location {
            WordOwnerLocation::Paragraph(location) | WordOwnerLocation::Table(location) => {
                location.story().kind() == rdocx::StoryKind::Body && owner.body_slot.is_some()
            }
            _ => false,
        };
        let class = usize::from(body_slot) | (usize::from(parent_cell) << 1);
        // The candidate determines which pairwise branch applies. Supply each
        // branch's old key in its own namespace, without merging parent routes.
        let mut keys = Vec::new();
        for candidate_class in 0..4 {
            if let Some(key) = word_route_key(&address, candidate_class, candidate_class & 2 != 0)
                && !keys.contains(&key)
            {
                keys.push(key);
            }
        }
        for key in keys {
            #[cfg(test)]
            FX237_ROUTE_WORK.set({
                let mut work = FX237_ROUTE_WORK.get();
                work[6] += 1;
                work
            });
            index
                .entry((owner.parent, class, key.clone()))
                .or_default()
                .push(before);
            if matches!(owner.location, WordOwnerLocation::Hyperlink(..)) {
                links.entry(key).or_default().push(before);
            }
        }
        #[cfg(test)]
        FX237_ROUTE_WORK.set({
            let mut work = FX237_ROUTE_WORK.get();
            work[0] += 1;
            work
        });
    }
    #[cfg(test)]
    FX237_ROUTE_WORK.set({
        let mut work = FX237_ROUTE_WORK.get();
        work[7] = index.values().map(Vec::len).max().unwrap_or(0);
        work
    });
    let mut matches = vec![None::<Vec<usize>>; new.len()];
    for target in 0..new.len() {
        let mut stack = vec![(target, false)];
        while let Some((after, ready)) = stack.pop() {
            if matches[after].is_some() {
                continue;
            }
            if !ready && let Some(parent) = new[after].parent {
                stack.push((after, true));
                if matches[parent].is_none() {
                    stack.push((parent, false));
                }
                continue;
            }
            let address = &new[after];
            let mut found = Vec::new();
            // Removal's original override uses the source content route alone,
            // independently of the normal parent-chain matcher.
            let removed_link = if let (
                WordPublication::HyperlinkRemove(WordOwnerLocation::Hyperlink(
                    removed,
                    removed_index,
                )),
                WordOwnerLocation::Hyperlink(location, position),
            ) = (publication, &address.location)
            {
                if same_content_owner(removed, location) {
                    let previous = if position >= removed_index {
                        position.checked_add(1)
                    } else {
                        Some(*position)
                    };
                    if let Some(previous) = previous {
                        let shifted = WordOwnerAddress {
                            location: WordOwnerLocation::Hyperlink(location.clone(), previous),
                            parent: None,
                            body_slot: None,
                            projection_ordinal: None,
                            read_facts: WordReadFacts::None,
                        };
                        if let Some(key) = word_route_key(&shifted, 0, false) {
                            found.extend(links.get(&key).into_iter().flatten().copied());
                        }
                    }
                    true
                } else {
                    false
                }
            } else {
                false
            };
            if !removed_link {
                let parents = address.parent.map_or_else(
                    || vec![None],
                    |parent| {
                        matches[parent]
                            .as_ref()
                            .unwrap()
                            .iter()
                            .copied()
                            .map(Some)
                            .collect()
                    },
                );
                let parent_cell = address.parent.is_some_and(|parent| {
                    matches!(new[parent].location, WordOwnerLocation::Cell { .. })
                });
                for parent in parents {
                    #[cfg(test)]
                    FX237_ROUTE_WORK.set({
                        let mut work = FX237_ROUTE_WORK.get();
                        work[5] += 1;
                        work
                    });
                    for class in 0..4 {
                        if let Some(key) = word_route_key(address, class, parent_cell)
                            && let Some(candidates) = index.get(&(parent, class, key))
                        {
                            for &before in candidates {
                                #[cfg(test)]
                                FX237_ROUTE_WORK.set({
                                    let mut work = FX237_ROUTE_WORK.get();
                                    work[2] += 1;
                                    work
                                });
                                if same_inventory_route(old, before, new, after) {
                                    found.push(before);
                                }
                            }
                        }
                    }
                }
            }
            found.sort_unstable();
            found.dedup();
            #[cfg(test)]
            FX237_ROUTE_WORK.set({
                let mut work = FX237_ROUTE_WORK.get();
                work[1] += 1;
                work[3] = work[3].max(found.len());
                work
            });
            matches[after] = Some(found);
        }
    }
    matches
        .into_iter()
        .map(|matched| matched.unwrap().into_iter().next())
        .collect()
}

impl WordOwner {
    fn states(&self) -> Vec<RevisionState> {
        self.scope_states().cloned().collect()
    }

    /// The owner's scope states, in [`WordOwnerLocation::scopes`] order.
    fn scope_states(&self) -> impl Iterator<Item = &RevisionState> {
        std::iter::once(&self.owner)
            .chain(&self.content)
            .chain(&self.properties)
            .chain(&self.grid)
    }
}

fn word_owners_with_states(
    locations: Vec<WordOwnerAddress>,
    states: &[RevisionState],
) -> Vec<WordOwner> {
    let mut result = Vec::with_capacity(locations.len());
    result.extend(word_owner_records_with_states(locations, states));
    result
}

fn word_owner_records_with_states(
    locations: Vec<WordOwnerAddress>,
    states: &[RevisionState],
) -> impl ExactSizeIterator<Item = WordOwner> + '_ {
    let mut offset = 0;
    locations.into_iter().map(move |address| {
        note_visited_owner_record();
        let WordOwnerAddress {
            location,
            parent,
            body_slot,
            projection_ordinal,
            read_facts,
        } = address;
        let scopes = &states[offset..offset + location.scopes().len()];
        offset += scopes.len();
        let (content, properties, grid) = match &location {
            WordOwnerLocation::Paragraph(_) => {
                (Some(scopes[1].clone()), Some(scopes[2].clone()), None)
            }
            WordOwnerLocation::Table(_) => (None, None, Some(scopes[1].clone())),
            WordOwnerLocation::Hyperlink(..) => (None, None, None),
            _ => (Some(scopes[1].clone()), None, None),
        };
        WordOwner {
            location,
            parent,
            body_slot,
            projection_ordinal,
            read_facts,
            owner: scopes[0].clone(),
            content,
            properties,
            grid,
        }
    })
}

fn validate_word_facts(
    inner: &rdocx::Document,
    py: Python<'_>,
) -> PyResult<(Vec<WordOwnerAddress>, WordIndexProjections, WordPieces)> {
    let (pieces, inventory) = WordPieces::default().assemble(inner);
    let (locations, projections) = match inventory {
        Some((locations, projections)) => {
            #[cfg(debug_assertions)]
            assert_word_pieces_rebuild(inner, &locations, &projections);
            (locations, Some(projections))
        }
        None => (
            word_owner_locations(inner, None).map_err(|error| rdocx_to_pyerr(py, error))?,
            None,
        ),
    };
    let projections = projections.unwrap_or_else(|| WordIndexProjections::of(inner));
    Ok((locations, projections, pieces))
}

#[pyclass(name = "Document")]
pub struct PyDocument {
    pub(crate) inner: rdocx::Document,
    pub(crate) revisions: RevisionCounter,
    owners: Vec<WordOwner>,
    indexes: WordOwnerIndexes,
    removal_scope: Option<RevisionState>,
    snapshot_scope: Option<RevisionState>,
    pieces: Option<WordPieces>,
    /// Installed by the next `install_inner` after a successful publication.
    pending_pieces: Option<WordPieces>,
}

#[pyclass(name = "FragmentConflictPolicy", frozen, skip_from_py_object)]
#[derive(Clone, Copy)]
pub struct PyFragmentConflictPolicy {
    inner: rdocx::FragmentConflictPolicy,
}
#[pymethods]
impl PyFragmentConflictPolicy {
    #[staticmethod]
    fn reuse_equivalent() -> Self {
        Self {
            inner: rdocx::FragmentConflictPolicy::reuse_equivalent(),
        }
    }
    #[staticmethod]
    fn rename_all() -> Self {
        Self {
            inner: rdocx::FragmentConflictPolicy::rename_all(),
        }
    }
    fn with_style_reuse(&self, reuse: bool) -> Self {
        Self {
            inner: self.inner.with_style_reuse(reuse),
        }
    }
    fn with_numbering_reuse(&self, reuse: bool) -> Self {
        Self {
            inner: self.inner.with_numbering_reuse(reuse),
        }
    }
    fn with_related_part_reuse(&self, reuse: bool) -> Self {
        Self {
            inner: self.inner.with_related_part_reuse(reuse),
        }
    }
}

#[pyclass(name = "ContentLocation", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyContentLocation {
    story: PyStory,
    kind: String,
    index_path: Vec<usize>,
    is_end: bool,
}
impl PyContentLocation {
    fn native(&self, py: Python<'_>, document: &PyDocument) -> PyResult<rdocx::ContentLocation> {
        let story = document.native_story(py, &self.story)?;
        if self.is_end {
            Ok(rdocx::ContentLocation::end(story))
        } else {
            Ok(rdocx::ContentLocation::new(
                story,
                story_item_kind_from_name(&self.kind)?,
                self.index_path.clone(),
            ))
        }
    }
}
#[pymethods]
impl PyContentLocation {
    #[new]
    fn new(story: PyRef<'_, PyStory>, item_kind: String, index_path: Vec<usize>) -> PyResult<Self> {
        story_item_kind_from_name(&item_kind)?;
        Ok(Self {
            story: story.clone(),
            kind: item_kind,
            index_path,
            is_end: false,
        })
    }
    #[staticmethod]
    fn end(story: PyRef<'_, PyStory>) -> Self {
        Self {
            story: story.clone(),
            kind: "preserved_node".into(),
            index_path: Vec::new(),
            is_end: true,
        }
    }
    #[getter]
    fn story(&self) -> PyStory {
        self.story.clone()
    }
    #[getter]
    fn item_kind(&self) -> &str {
        &self.kind
    }
    #[getter]
    fn index_path<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, &self.index_path)
    }
}

#[pyclass(name = "DocumentFragment", frozen, skip_from_py_object)]
pub struct PyDocumentFragment {
    inner: rdocx::DocumentFragment,
}
#[pymethods]
impl PyDocumentFragment {
    #[staticmethod]
    #[pyo3(signature = (document, start, end, *, include_final_section_properties=false))]
    fn from_range(
        py: Python<'_>,
        document: PyRef<'_, PyDocument>,
        start: PyRef<'_, PyContentLocation>,
        end: PyRef<'_, PyContentLocation>,
        include_final_section_properties: bool,
    ) -> PyResult<Self> {
        let start = start.native(py, &document)?;
        let end = end.native(py, &document)?;
        rdocx::DocumentFragment::from_range(
            &document.inner,
            &start,
            &end,
            include_final_section_properties,
        )
        .map(|inner| Self { inner })
        .map_err(|e| rdocx_to_pyerr(py, e))
    }
}

/// An owned immutable legacy field inventory entry.
#[pyclass(name = "LegacyFormField", frozen)]
pub struct PyLegacyFormField {
    #[pyo3(get)]
    source_part: String,
    #[pyo3(get)]
    ordinal: usize,
    #[pyo3(get)]
    name: Option<String>,
    #[pyo3(get)]
    enabled: bool,
    #[pyo3(get)]
    calculate_on_exit: bool,
    #[pyo3(get, name = "type")]
    field_type: &'static str,
    #[pyo3(get)]
    value: Py<PyAny>,
    #[pyo3(get)]
    choices: Py<PyTuple>,
    #[pyo3(get)]
    default_value: Py<PyAny>,
}

impl PyLegacyFormField {
    fn from_info(
        py: Python<'_>,
        field: rdocx::LegacyFormFieldInfo,
        default_value: Option<rdocx::LegacyFormFieldValue>,
    ) -> PyResult<Self> {
        let value = match field.value {
            rdocx::LegacyFormFieldValue::Text(value) => {
                value.into_pyobject(py)?.into_any().unbind()
            }
            rdocx::LegacyFormFieldValue::Checked(value) => {
                value.into_pyobject(py)?.to_owned().into_any().unbind()
            }
            rdocx::LegacyFormFieldValue::SelectedIndex(value) => {
                value.into_pyobject(py)?.into_any().unbind()
            }
        };
        Ok(Self {
            source_part: field.source_part,
            ordinal: field.ordinal,
            name: field.name,
            enabled: field.enabled,
            calculate_on_exit: field.calculate_on_exit,
            field_type: match field.kind {
                rdocx::LegacyFormFieldKind::TextInput => "text",
                rdocx::LegacyFormFieldKind::CheckBox => "checkbox",
                rdocx::LegacyFormFieldKind::DropDownList => "dropdown",
            },
            value,
            choices: PyTuple::new(py, field.choices)?.unbind(),
            default_value: match default_value {
                Some(value) => legacy_value_to_py(py, &value)?,
                None => py.None(),
            },
        })
    }
}

fn legacy_value_to_py(py: Python<'_>, value: &rdocx::LegacyFormFieldValue) -> PyResult<Py<PyAny>> {
    match value {
        rdocx::LegacyFormFieldValue::Text(value) => {
            Ok(value.into_pyobject(py)?.into_any().unbind())
        }
        rdocx::LegacyFormFieldValue::Checked(value) => {
            Ok(value.into_pyobject(py)?.to_owned().into_any().unbind())
        }
        rdocx::LegacyFormFieldValue::SelectedIndex(value) => {
            Ok(value.into_pyobject(py)?.into_any().unbind())
        }
    }
}

fn strict_flag(value: &Bound<'_, PyAny>) -> PyResult<bool> {
    require_exact_bool(value, "flag")
}

fn strict_index(value: &Bound<'_, PyAny>) -> PyResult<usize> {
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err("index requires an integer"));
    }
    ensure_nonnegative(value, "index cannot be negative")?;
    value.extract()
}

fn require_exact_bool(value: &Bound<'_, PyAny>, label: &str) -> PyResult<bool> {
    if !value.is_instance_of::<PyBool>() {
        return Err(PyTypeError::new_err(format!("{label} requires bool")));
    }
    value.extract()
}

fn optional_info_text(
    value: Option<&Bound<'_, PyAny>>,
) -> PyResult<Option<rdocx::LegacyFormInfoText>> {
    let Some(value) = value.filter(|value| !value.is_none()) else {
        return Ok(None);
    };
    let (kind, text) = value
        .extract::<(String, String)>()
        .map_err(|_| PyTypeError::new_err("help and status must be a (kind, text) pair or None"))?;
    match kind.as_str() {
        "text" => Ok(Some(rdocx::LegacyFormInfoText::Text(text))),
        "autoText" => Ok(Some(rdocx::LegacyFormInfoText::AutoText(text))),
        _ => Err(PyValueError::new_err(
            "help and status kind must be text or autoText",
        )),
    }
}

fn checkbox_size(value: Option<&Bound<'_, PyAny>>) -> PyResult<rdocx::LegacyCheckBoxSize> {
    let Some(value) = value.filter(|value| !value.is_none()) else {
        return Ok(rdocx::LegacyCheckBoxSize::Auto);
    };
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(
            "checkbox size requires an integer half-point count or None",
        ));
    }
    ensure_nonnegative(value, "checkbox size cannot be negative")?;
    Ok(rdocx::LegacyCheckBoxSize::HalfPoints(
        value.extract::<u64>()?,
    ))
}

fn copied_choices(value: &Bound<'_, PyAny>) -> PyResult<Vec<String>> {
    if value.is_instance_of::<PyString>() || value.is_instance_of::<PyBytes>() {
        return Err(PyTypeError::new_err(
            "choices must be a sequence of str, not str or bytes",
        ));
    }
    let mut choices = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        if !item.is_instance_of::<PyString>() {
            return Err(PyTypeError::new_err("each drop-down choice must be str"));
        }
        choices.push(item.extract()?);
    }
    Ok(choices)
}

fn text_input_type(value: &str) -> PyResult<rdocx::LegacyTextInputType> {
    Ok(match value {
        "regular" => rdocx::LegacyTextInputType::Regular,
        "number" => rdocx::LegacyTextInputType::Number,
        "date" => rdocx::LegacyTextInputType::Date,
        "currentTime" => rdocx::LegacyTextInputType::CurrentTime,
        "currentDate" => rdocx::LegacyTextInputType::CurrentDate,
        "calculated" => rdocx::LegacyTextInputType::Calculated,
        _ => {
            return Err(PyValueError::new_err(
                "text input type must be regular, number, date, currentTime, currentDate, or calculated",
            ));
        }
    })
}

fn optional_bounded_length(
    value: Option<&Bound<'_, PyAny>>,
    label: &str,
) -> PyResult<Option<usize>> {
    let Some(value) = value.filter(|value| !value.is_none()) else {
        return Ok(None);
    };
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(format!(
            "{label} requires an integer or None"
        )));
    }
    ensure_nonnegative(value, &format!("{label} cannot be negative"))?;
    Ok(Some(value.extract::<usize>()?))
}

fn ensure_nonnegative(value: &Bound<'_, PyAny>, message: &str) -> PyResult<()> {
    if value.lt(0)? {
        return Err(PyValueError::new_err(message.to_owned()));
    }
    Ok(())
}

fn optional_exact_bool(value: Option<&Bound<'_, PyAny>>, label: &str) -> PyResult<Option<bool>> {
    let Some(value) = value.filter(|value| !value.is_none()) else {
        return Ok(None);
    };
    Ok(Some(require_exact_bool(value, label)?))
}

fn optional_u32(value: Option<&Bound<'_, PyAny>>, label: &str) -> PyResult<Option<u32>> {
    let Some(value) = value.filter(|value| !value.is_none()) else {
        return Ok(None);
    };
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(format!(
            "{label} requires an integer or None"
        )));
    }
    ensure_nonnegative(value, &format!("{label} cannot be negative"))?;
    Ok(Some(value.extract()?))
}

/// Frozen authoring payload for one legacy form field.
#[pyclass(name = "LegacyFormFieldDefinition", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyLegacyFormFieldDefinition {
    field: rdocx::Field,
}

impl PyLegacyFormFieldDefinition {
    pub(crate) fn field(&self) -> rdocx::Field {
        self.field.clone()
    }

    fn checked(
        py: Python<'_>,
        options: rdocx::LegacyFormFieldOptions,
        definition: rdocx::LegacyFormFieldDefinition,
    ) -> PyResult<Self> {
        let field = rdocx::Field::from_legacy_form(options, definition)
            .map_err(|error| rdocx_to_pyerr(py, rdocx::Error::Oxml(error)))?;
        Ok(Self { field })
    }

    fn shared_options(
        name: Option<String>,
        enabled: bool,
        calculate_on_exit: bool,
        help_text: Option<&Bound<'_, PyAny>>,
        status_text: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<rdocx::LegacyFormFieldOptions> {
        Ok(rdocx::LegacyFormFieldOptions {
            name,
            enabled,
            calculate_on_exit,
            help_text: optional_info_text(help_text)?,
            status_text: optional_info_text(status_text)?,
        })
    }
}

#[pymethods]
impl PyLegacyFormFieldDefinition {
    #[new]
    fn new(_private: &Bound<'_, PyAny>) -> PyResult<Self> {
        Err(PyTypeError::new_err(
            "LegacyFormFieldDefinition cannot be constructed directly",
        ))
    }

    #[staticmethod]
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        *,
        value="",
        default=None,
        input_type="regular",
        max_length=None,
        format=None,
        name=None,
        enabled=true,
        calculate_on_exit=false,
        help_text=None,
        status_text=None
    ))]
    fn text_input(
        py: Python<'_>,
        value: &str,
        default: Option<&Bound<'_, PyAny>>,
        input_type: &str,
        max_length: Option<&Bound<'_, PyAny>>,
        format: Option<String>,
        name: Option<String>,
        #[pyo3(from_py_with = strict_flag)] enabled: bool,
        #[pyo3(from_py_with = strict_flag)] calculate_on_exit: bool,
        help_text: Option<&Bound<'_, PyAny>>,
        status_text: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Self> {
        let default = match default.filter(|value| !value.is_none()) {
            Some(value) if value.is_instance_of::<PyString>() => Some(value.extract::<String>()?),
            Some(_) => return Err(PyTypeError::new_err("text default requires str or None")),
            None => None,
        };
        Self::checked(
            py,
            Self::shared_options(name, enabled, calculate_on_exit, help_text, status_text)?,
            rdocx::LegacyFormFieldDefinition::TextInput {
                input_type: text_input_type(input_type)?,
                default,
                value: value.to_owned(),
                max_length: optional_bounded_length(max_length, "max_length")?,
                format,
            },
        )
    }

    #[staticmethod]
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        *,
        checked=false,
        default=false,
        size_half_points=None,
        name=None,
        enabled=true,
        calculate_on_exit=false,
        help_text=None,
        status_text=None
    ))]
    fn checkbox(
        py: Python<'_>,
        #[pyo3(from_py_with = strict_flag)] checked: bool,
        #[pyo3(from_py_with = strict_flag)] default: bool,
        size_half_points: Option<&Bound<'_, PyAny>>,
        name: Option<String>,
        #[pyo3(from_py_with = strict_flag)] enabled: bool,
        #[pyo3(from_py_with = strict_flag)] calculate_on_exit: bool,
        help_text: Option<&Bound<'_, PyAny>>,
        status_text: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Self> {
        Self::checked(
            py,
            Self::shared_options(name, enabled, calculate_on_exit, help_text, status_text)?,
            rdocx::LegacyFormFieldDefinition::CheckBox {
                size: checkbox_size(size_half_points)?,
                default,
                checked,
            },
        )
    }

    #[staticmethod]
    #[allow(clippy::too_many_arguments)]
    #[pyo3(signature = (
        choices,
        *,
        selected_index=0,
        default_index=0,
        name=None,
        enabled=true,
        calculate_on_exit=false,
        help_text=None,
        status_text=None
    ))]
    fn drop_down_list(
        py: Python<'_>,
        choices: &Bound<'_, PyAny>,
        #[pyo3(from_py_with = strict_index)] selected_index: usize,
        #[pyo3(from_py_with = strict_index)] default_index: usize,
        name: Option<String>,
        #[pyo3(from_py_with = strict_flag)] enabled: bool,
        #[pyo3(from_py_with = strict_flag)] calculate_on_exit: bool,
        help_text: Option<&Bound<'_, PyAny>>,
        status_text: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Self> {
        Self::checked(
            py,
            Self::shared_options(name, enabled, calculate_on_exit, help_text, status_text)?,
            rdocx::LegacyFormFieldDefinition::DropDownList {
                choices: copied_choices(choices)?,
                default_index,
                selected_index,
            },
        )
    }
}

fn refuse_direct(class_name: &str) -> PyErr {
    PyTypeError::new_err(format!("{class_name} cannot be constructed directly"))
}

fn protection_mode(value: &str) -> PyResult<rdocx::ProtectionMode> {
    match value {
        "readOnly" => Ok(rdocx::ProtectionMode::ReadOnly),
        "comments" => Ok(rdocx::ProtectionMode::Comments),
        "trackedChanges" => Ok(rdocx::ProtectionMode::TrackedChanges),
        "forms" => Ok(rdocx::ProtectionMode::Forms),
        _ => Err(PyValueError::new_err(
            "document protection mode must be readOnly, comments, trackedChanges, or forms",
        )),
    }
}

fn crypt_provider(value: &str) -> PyResult<rdocx::CryptProviderType> {
    match value {
        "rsaAES" => Ok(rdocx::CryptProviderType::RsaAes),
        "rsaFull" => Ok(rdocx::CryptProviderType::RsaFull),
        "custom" => Ok(rdocx::CryptProviderType::Custom),
        _ => Err(PyValueError::new_err(
            "document protection provider_type must be rsaAES, rsaFull, or custom",
        )),
    }
}

fn crypt_algorithm_class(value: &str) -> PyResult<rdocx::CryptAlgorithmClass> {
    match value {
        "hash" => Ok(rdocx::CryptAlgorithmClass::Hash),
        "custom" => Ok(rdocx::CryptAlgorithmClass::Custom),
        _ => Err(PyValueError::new_err(
            "document protection algorithm_class must be hash or custom",
        )),
    }
}

fn crypt_algorithm_type(value: &str) -> PyResult<rdocx::CryptAlgorithmType> {
    match value {
        "typeAny" => Ok(rdocx::CryptAlgorithmType::Any),
        "custom" => Ok(rdocx::CryptAlgorithmType::Custom),
        _ => Err(PyValueError::new_err(
            "document protection algorithm_type must be typeAny or custom",
        )),
    }
}

/// Frozen tag or legacy identity for one form field.
#[pyclass(name = "FormFieldTarget", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyFormFieldTarget {
    inner: rdocx::FormFieldTarget,
}

#[pymethods]
impl PyFormFieldTarget {
    #[new]
    fn new(_private: &Bound<'_, PyAny>) -> PyResult<Self> {
        Err(refuse_direct("FormFieldTarget"))
    }

    #[staticmethod]
    fn content_control_tag(tag: String) -> Self {
        Self {
            inner: rdocx::FormFieldTarget::ContentControlTag(tag),
        }
    }

    #[staticmethod]
    fn legacy(source_part: String, #[pyo3(from_py_with = strict_index)] ordinal: usize) -> Self {
        Self {
            inner: rdocx::FormFieldTarget::Legacy {
                source_part,
                ordinal,
            },
        }
    }
}

/// Frozen typed value for one form field.
#[pyclass(name = "FormFieldValue", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyFormFieldValue {
    inner: rdocx::FormFieldValue,
}

#[pymethods]
impl PyFormFieldValue {
    #[new]
    fn new(_private: &Bound<'_, PyAny>) -> PyResult<Self> {
        Err(refuse_direct("FormFieldValue"))
    }

    #[staticmethod]
    fn text(py: Python<'_>, value: String) -> PyResult<Self> {
        Ok(Self {
            inner: rdocx::FormFieldValue::Text(checked_form_text(py, value)?),
        })
    }

    #[staticmethod]
    fn checked(#[pyo3(from_py_with = strict_flag)] value: bool) -> Self {
        Self {
            inner: rdocx::FormFieldValue::Checked(value),
        }
    }

    #[staticmethod]
    fn selected_index(#[pyo3(from_py_with = strict_index)] value: usize) -> Self {
        Self {
            inner: rdocx::FormFieldValue::SelectedIndex(value),
        }
    }
}

/// Frozen reset payload. A value and a placeholder are separate factories.
#[pyclass(name = "FormResetValue", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyFormResetValue {
    inner: rdocx::FormResetValue,
}

#[pymethods]
impl PyFormResetValue {
    #[new]
    fn new(_private: &Bound<'_, PyAny>) -> PyResult<Self> {
        Err(refuse_direct("FormResetValue"))
    }

    #[staticmethod]
    fn value(value: &Bound<'_, PyAny>) -> PyResult<Self> {
        let value = value
            .cast::<PyFormFieldValue>()
            .map_err(|_| PyTypeError::new_err("reset value requires FormFieldValue"))?
            .get()
            .inner
            .clone();
        Ok(Self {
            inner: rdocx::FormResetValue::Value(value),
        })
    }

    #[staticmethod]
    fn placeholder(py: Python<'_>, text: String) -> PyResult<Self> {
        Ok(Self {
            inner: rdocx::FormResetValue::Placeholder {
                text: checked_form_text(py, text)?,
            },
        })
    }
}

/// One transient validation and reset rule.
#[pyclass(name = "FormFieldRule", frozen, skip_from_py_object)]
pub struct PyFormFieldRule {
    #[pyo3(get)]
    target: Py<PyFormFieldTarget>,
    #[pyo3(get)]
    reset: Py<PyFormResetValue>,
    #[pyo3(get)]
    required: bool,
}

#[pymethods]
impl PyFormFieldRule {
    #[new]
    #[pyo3(
        signature = (*, target, reset, required = false),
        text_signature = "(*, target, reset, required=False)"
    )]
    fn new(
        py: Python<'_>,
        target: &Bound<'_, PyAny>,
        reset: &Bound<'_, PyAny>,
        #[pyo3(from_py_with = strict_flag)] required: bool,
    ) -> PyResult<Self> {
        let target = copied_target(py, target)?;
        let reset = copied_reset(py, reset)?;
        Ok(Self {
            target,
            reset,
            required,
        })
    }
}

/// One value to publish for a target that a rule already names.
#[pyclass(name = "FormFieldAssignment", frozen, skip_from_py_object)]
pub struct PyFormFieldAssignment {
    #[pyo3(get)]
    target: Py<PyFormFieldTarget>,
    #[pyo3(get)]
    value: Py<PyFormFieldValue>,
}

#[pymethods]
impl PyFormFieldAssignment {
    #[new]
    #[pyo3(
        signature = (*, target, value),
        text_signature = "(*, target, value)"
    )]
    fn new(py: Python<'_>, target: &Bound<'_, PyAny>, value: &Bound<'_, PyAny>) -> PyResult<Self> {
        Ok(Self {
            target: copied_target(py, target)?,
            value: copied_value(py, value)?,
        })
    }
}

/// One current-state problem for one physical control or legacy field.
#[pyclass(name = "FormValidationIssue", frozen, skip_from_py_object)]
pub struct PyFormValidationIssue {
    #[pyo3(get)]
    target: Py<PyFormFieldTarget>,
    #[pyo3(get)]
    source_part: String,
    #[pyo3(get)]
    ordinal: usize,
    #[pyo3(get)]
    message: String,
}

#[pymethods]
impl PyFormValidationIssue {
    #[new]
    fn new(_private: &Bound<'_, PyAny>) -> PyResult<Self> {
        Err(refuse_direct("FormValidationIssue"))
    }
}

/// Caller-supplied `w:documentProtection` metadata. No password is derived.
#[pyclass(name = "DocumentProtection", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyDocumentProtection {
    inner: rdocx::DocumentProtection,
}

#[pymethods]
impl PyDocumentProtection {
    #[new]
    #[allow(clippy::too_many_arguments)]
    #[pyo3(
        signature = (
            *,
            mode,
            enforcement=None,
            formatting=None,
            provider_type=None,
            algorithm_class=None,
            algorithm_type=None,
            algorithm_sid=None,
            spin_count=None,
            hash=None,
            salt=None
        ),
        text_signature = "(*, mode, enforcement=None, formatting=None, provider_type=None, algorithm_class=None, algorithm_type=None, algorithm_sid=None, spin_count=None, hash=None, salt=None)"
    )]
    fn new(
        mode: &str,
        enforcement: Option<&Bound<'_, PyAny>>,
        formatting: Option<&Bound<'_, PyAny>>,
        provider_type: Option<&str>,
        algorithm_class: Option<&str>,
        algorithm_type: Option<&str>,
        algorithm_sid: Option<&Bound<'_, PyAny>>,
        spin_count: Option<&Bound<'_, PyAny>>,
        hash: Option<String>,
        salt: Option<String>,
    ) -> PyResult<Self> {
        Ok(Self {
            inner: rdocx::DocumentProtection {
                mode: protection_mode(mode)?,
                enforcement: optional_exact_bool(enforcement, "enforcement")?,
                formatting: optional_exact_bool(formatting, "formatting")?,
                provider_type: provider_type.map(crypt_provider).transpose()?,
                algorithm_class: algorithm_class.map(crypt_algorithm_class).transpose()?,
                algorithm_type: algorithm_type.map(crypt_algorithm_type).transpose()?,
                algorithm_sid: optional_u32(algorithm_sid, "algorithm_sid")?,
                spin_count: optional_u32(spin_count, "spin_count")?,
                hash,
                salt,
            },
        })
    }

    #[getter]
    fn mode(&self) -> &'static str {
        match self.inner.mode {
            rdocx::ProtectionMode::ReadOnly => "readOnly",
            rdocx::ProtectionMode::Comments => "comments",
            rdocx::ProtectionMode::TrackedChanges => "trackedChanges",
            rdocx::ProtectionMode::Forms => "forms",
        }
    }

    #[getter]
    fn enforcement(&self) -> Option<bool> {
        self.inner.enforcement
    }

    #[getter]
    fn formatting(&self) -> Option<bool> {
        self.inner.formatting
    }

    #[getter]
    fn provider_type(&self) -> Option<&'static str> {
        self.inner.provider_type.map(|value| match value {
            rdocx::CryptProviderType::RsaAes => "rsaAES",
            rdocx::CryptProviderType::RsaFull => "rsaFull",
            rdocx::CryptProviderType::Custom => "custom",
        })
    }

    #[getter]
    fn algorithm_class(&self) -> Option<&'static str> {
        self.inner.algorithm_class.map(|value| match value {
            rdocx::CryptAlgorithmClass::Hash => "hash",
            rdocx::CryptAlgorithmClass::Custom => "custom",
        })
    }

    #[getter]
    fn algorithm_type(&self) -> Option<&'static str> {
        self.inner.algorithm_type.map(|value| match value {
            rdocx::CryptAlgorithmType::Any => "typeAny",
            rdocx::CryptAlgorithmType::Custom => "custom",
        })
    }

    #[getter]
    fn algorithm_sid(&self) -> Option<u32> {
        self.inner.algorithm_sid
    }

    #[getter]
    fn spin_count(&self) -> Option<u32> {
        self.inner.spin_count
    }

    #[getter]
    fn hash(&self) -> Option<&str> {
        self.inner.hash.as_deref()
    }

    #[getter]
    fn salt(&self) -> Option<&str> {
        self.inner.salt.as_deref()
    }
}

fn checked_form_text(py: Python<'_>, value: String) -> PyResult<String> {
    rdocx_oxml::CT_SdtPr::default()
        .prepare_text_value(&value)
        .map_err(|error| rdocx_to_pyerr(py, rdocx::Error::Oxml(error)))?;
    Ok(value)
}

fn empty_py_tuple() -> Py<PyAny> {
    Python::attach(|py| PyTuple::empty(py).into_any().unbind())
}

fn true_py_bool() -> Py<PyAny> {
    Python::attach(|py| PyBool::new(py, true).to_owned().into_any().unbind())
}

fn exact_str<'a>(value: &'a Bound<'a, PyAny>, label: &str) -> PyResult<std::borrow::Cow<'a, str>> {
    if !value.is_exact_instance_of::<PyString>() {
        return Err(PyTypeError::new_err(format!("{label} must be str")));
    }
    value
        .cast::<PyString>()
        .map_err(|_| PyTypeError::new_err(format!("{label} must be str")))?
        .to_cow()
        .map_err(|_| PyTypeError::new_err(format!("{label} must be str")))
}

fn extract_strict_bool(value: &Bound<'_, PyAny>, label: &str) -> PyResult<bool> {
    if !value.is_exact_instance_of::<PyBool>() {
        return Err(PyTypeError::new_err(format!("{label} must be bool")));
    }
    value.extract()
}

fn extract_optional_bool(value: Option<&Bound<'_, PyAny>>, label: &str) -> PyResult<Option<bool>> {
    match value {
        None => Ok(None),
        Some(value) if value.is_none() => Ok(None),
        Some(value) => Ok(Some(extract_strict_bool(value, label)?)),
    }
}

fn extract_optional_text(
    value: Option<&Bound<'_, PyAny>>,
    label: &str,
) -> PyResult<Option<String>> {
    match value {
        None => Ok(None),
        Some(value) if value.is_none() => Ok(None),
        Some(value) => Ok(Some(exact_str(value, label)?.into_owned())),
    }
}

fn extract_u32_value(value: &Bound<'_, PyAny>, label: &str) -> PyResult<u32> {
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(format!("{label} must be an int")));
    }
    if value.lt(0).unwrap_or(false) {
        return Err(PyValueError::new_err(format!(
            "{label} must be zero or positive"
        )));
    }
    value.extract::<u32>()
}

fn extract_optional_i32(value: Option<&Bound<'_, PyAny>>, label: &str) -> PyResult<Option<i32>> {
    let Some(value) = value else {
        return Ok(None);
    };
    if value.is_none() {
        return Ok(None);
    }
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(format!("{label} must be an int")));
    }
    let negative = value.lt(0).unwrap_or(false);
    match value.extract::<i32>() {
        Ok(number) => Ok(Some(number)),
        Err(_) if negative => Err(PyValueError::new_err(format!(
            "{label} is below the i32 range"
        ))),
        Err(error) => Err(error),
    }
}

fn bounded_sequence_len(value: &Bound<'_, PyAny>, cap: usize, label: &str) -> PyResult<usize> {
    let reported = value.len()?;
    if reported > cap {
        return Err(PyValueError::new_err(format!(
            "{label} exceeds the mail-merge table limit"
        )));
    }
    Ok(reported)
}

fn parse_main_document_type(value: Option<&str>) -> PyResult<Option<rdocx::MailMergeDocumentType>> {
    let Some(value) = value else {
        return Ok(None);
    };
    Ok(Some(match value {
        "catalog" => rdocx::MailMergeDocumentType::Catalog,
        "envelopes" => rdocx::MailMergeDocumentType::Envelopes,
        "mailingLabels" => rdocx::MailMergeDocumentType::MailingLabels,
        "formLetters" => rdocx::MailMergeDocumentType::FormLetters,
        "email" => rdocx::MailMergeDocumentType::Email,
        "fax" => rdocx::MailMergeDocumentType::Fax,
        _ => {
            return Err(PyValueError::new_err(
                "main_document_type is not a mail-merge document type",
            ));
        }
    }))
}

fn main_document_type_name(value: rdocx::MailMergeDocumentType) -> &'static str {
    match value {
        rdocx::MailMergeDocumentType::Catalog => "catalog",
        rdocx::MailMergeDocumentType::Envelopes => "envelopes",
        rdocx::MailMergeDocumentType::MailingLabels => "mailingLabels",
        rdocx::MailMergeDocumentType::FormLetters => "formLetters",
        rdocx::MailMergeDocumentType::Email => "email",
        rdocx::MailMergeDocumentType::Fax => "fax",
    }
}

fn parse_destination(value: Option<&str>) -> PyResult<Option<rdocx::MailMergeDestination>> {
    let Some(value) = value else {
        return Ok(None);
    };
    Ok(Some(match value {
        "newDocument" => rdocx::MailMergeDestination::NewDocument,
        "printer" => rdocx::MailMergeDestination::Printer,
        "email" => rdocx::MailMergeDestination::Email,
        "fax" => rdocx::MailMergeDestination::Fax,
        _ => {
            return Err(PyValueError::new_err(
                "destination is not a mail-merge destination",
            ));
        }
    }))
}

fn destination_name(value: rdocx::MailMergeDestination) -> &'static str {
    match value {
        rdocx::MailMergeDestination::NewDocument => "newDocument",
        rdocx::MailMergeDestination::Printer => "printer",
        rdocx::MailMergeDestination::Email => "email",
        rdocx::MailMergeDestination::Fax => "fax",
    }
}

fn default_mail_merge_settings() -> rdocx::MailMerge {
    rdocx::MailMerge {
        main_document_type: Some(rdocx::MailMergeDocumentType::FormLetters),
        data_type: Some("textFile".to_owned()),
        ..rdocx::MailMerge::default()
    }
}

fn embedded_package_source(
    py: Python<'_>,
    columns: &Bound<'_, PyAny>,
    records: &Bound<'_, PyAny>,
) -> PyResult<rdocx::MailMergePackageSource> {
    require_carrier_sequence(columns, "columns")?;
    require_carrier_sequence(records, "records")?;
    let column_len = bounded_sequence_len(columns, 1024, "columns")?;
    let row_len = bounded_sequence_len(records, 100_000, "records")?;
    let mut budget = rdocx::MailMergeTableBudget::new();
    let mut owned_columns = Vec::with_capacity(column_len);
    for item in columns.try_iter()? {
        let item = item?;
        let name = exact_str(&item, "column")?;
        budget
            .add_column(&name)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        owned_columns.push(name.into_owned());
    }
    let mut owned_records = Vec::with_capacity(row_len);
    for row in records.try_iter()? {
        let row = row?;
        require_carrier_sequence(&row, "record")?;
        let cell_len = row.len()?.min(owned_columns.len());
        budget
            .begin_record()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut owned_row = Vec::with_capacity(cell_len);
        for cell in row.try_iter()? {
            let cell = cell?;
            let text = exact_str(&cell, "cell")?;
            budget
                .add_cell(&text)
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            owned_row.push(text.into_owned());
        }
        budget
            .end_record()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        owned_records.push(owned_row);
    }
    budget.finish().map_err(|error| rdocx_to_pyerr(py, error))?;
    Ok(rdocx::MailMergePackageSource::Embedded {
        columns: owned_columns,
        records: owned_records,
    })
}

fn copied_mappings(value: &Bound<'_, PyAny>) -> PyResult<Vec<rdocx::MailMergeFieldMapping>> {
    require_carrier_sequence(value, "mappings")?;
    let mut mappings = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        let mapping = item.cast::<PyMailMergeFieldMapping>().map_err(|_| {
            PyTypeError::new_err("mappings must be a sequence of MailMergeFieldMapping")
        })?;
        mappings.push(mapping.borrow().inner.clone());
    }
    Ok(mappings)
}

fn copied_recipients(value: &Bound<'_, PyAny>) -> PyResult<Vec<rdocx::MailMergeRecipient>> {
    require_carrier_sequence(value, "recipients")?;
    let mut recipients = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        let recipient = item.cast::<PyMailMergeRecipient>().map_err(|_| {
            PyTypeError::new_err("recipients must be a sequence of MailMergeRecipient")
        })?;
        recipients.push(recipient.borrow().inner.clone());
    }
    Ok(recipients)
}

fn copied_external_rows(
    py: Python<'_>,
    value: &Bound<'_, PyAny>,
) -> PyResult<Vec<BTreeMap<String, String>>> {
    let mapping = py.import("collections.abc")?.getattr("Mapping")?;
    let mut rows = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        if item.is_instance_of::<PyString>() || !item.is_instance(&mapping)? {
            return Err(PyTypeError::new_err(
                "external record must be a mapping of str to str",
            ));
        }
        let mut row = BTreeMap::new();
        for pair in item.call_method0("items")?.try_iter()? {
            let pair = pair?;
            let pair = pair
                .cast::<PyTuple>()
                .map_err(|_| PyTypeError::new_err("external record items must be pairs"))?;
            let key_item = pair.get_item(0)?;
            let value_item = pair.get_item(1)?;
            let key = exact_str(&key_item, "external record key")?;
            let cell = exact_str(&value_item, "external record value")?;
            row.insert(key.into_owned(), cell.into_owned());
        }
        rows.push(row);
    }
    Ok(rows)
}

fn string_tuple<'py>(py: Python<'py>, values: &[String]) -> PyResult<Bound<'py, PyTuple>> {
    PyTuple::new(py, values.iter().map(String::as_str))
}

#[pyclass(frozen, name = "MailMergePackageSource")]
pub(crate) struct PyMailMergePackageSource {
    inner: rdocx::MailMergePackageSource,
}

#[pymethods]
impl PyMailMergePackageSource {
    #[staticmethod]
    #[pyo3(signature = (columns, records), text_signature = "(columns, records)")]
    fn embedded(
        py: Python<'_>,
        columns: &Bound<'_, PyAny>,
        records: &Bound<'_, PyAny>,
    ) -> PyResult<Self> {
        Ok(Self {
            inner: embedded_package_source(py, columns, records)?,
        })
    }

    #[staticmethod]
    #[pyo3(signature = (uri,), text_signature = "(uri)")]
    fn external(py: Python<'_>, uri: &Bound<'_, PyAny>) -> PyResult<Self> {
        let uri = exact_str(uri, "uri")?;
        rdocx::validate_mail_merge_external_uri(&uri).map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(Self {
            inner: rdocx::MailMergePackageSource::External {
                uri: uri.into_owned(),
            },
        })
    }

    #[getter]
    fn kind(&self) -> &'static str {
        match self.inner {
            rdocx::MailMergePackageSource::Embedded { .. } => "embedded",
            rdocx::MailMergePackageSource::External { .. } => "external",
        }
    }

    #[getter]
    fn columns<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        match &self.inner {
            rdocx::MailMergePackageSource::Embedded { columns, .. } => string_tuple(py, columns),
            rdocx::MailMergePackageSource::External { .. } => Ok(PyTuple::empty(py)),
        }
    }

    #[getter]
    fn records<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        match &self.inner {
            rdocx::MailMergePackageSource::Embedded { records, .. } => {
                let mut rows = Vec::with_capacity(records.len());
                for record in records {
                    rows.push(string_tuple(py, record)?.into_any());
                }
                PyTuple::new(py, rows)
            }
            rdocx::MailMergePackageSource::External { .. } => Ok(PyTuple::empty(py)),
        }
    }

    #[getter]
    fn uri(&self) -> Option<&str> {
        match &self.inner {
            rdocx::MailMergePackageSource::External { uri } => Some(uri),
            rdocx::MailMergePackageSource::Embedded { .. } => None,
        }
    }
}

#[pyclass(frozen, name = "MailMergeSettings")]
pub(crate) struct PyMailMergeSettings {
    inner: rdocx::MailMerge,
}

#[pymethods]
impl PyMailMergeSettings {
    #[new]
    #[pyo3(
        signature = (
            *,
            main_document_type = Some("formLetters"),
            link_to_query = None,
            data_type = Some("textFile"),
            connect_string = None,
            query = None,
            do_not_suppress_blank_lines = None,
            destination = None,
            address_field_name = None,
            mail_subject = None,
            mail_as_attachment = None,
            view_merged_data = None,
            active_record = None,
            check_errors = None,
        ),
        text_signature = "(*, main_document_type='formLetters', link_to_query=None, data_type='textFile', connect_string=None, query=None, do_not_suppress_blank_lines=None, destination=None, address_field_name=None, mail_subject=None, mail_as_attachment=None, view_merged_data=None, active_record=None, check_errors=None)"
    )]
    #[allow(clippy::too_many_arguments)] // The approved settings carrier keeps thirteen explicit operands.
    fn new(
        main_document_type: Option<&str>,
        link_to_query: Option<&Bound<'_, PyAny>>,
        data_type: Option<&str>,
        connect_string: Option<&str>,
        query: Option<&str>,
        do_not_suppress_blank_lines: Option<&Bound<'_, PyAny>>,
        destination: Option<&str>,
        address_field_name: Option<&str>,
        mail_subject: Option<&str>,
        mail_as_attachment: Option<&Bound<'_, PyAny>>,
        view_merged_data: Option<&Bound<'_, PyAny>>,
        active_record: Option<&Bound<'_, PyAny>>,
        check_errors: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Self> {
        Ok(Self {
            inner: rdocx::MailMerge {
                main_document_type: parse_main_document_type(main_document_type)?,
                link_to_query: extract_optional_bool(link_to_query, "link_to_query")?,
                data_type: data_type.map(str::to_owned),
                connect_string: connect_string.map(str::to_owned),
                query: query.map(str::to_owned),
                do_not_suppress_blank_lines: extract_optional_bool(
                    do_not_suppress_blank_lines,
                    "do_not_suppress_blank_lines",
                )?,
                destination: parse_destination(destination)?,
                address_field_name: address_field_name.map(str::to_owned),
                mail_subject: mail_subject.map(str::to_owned),
                mail_as_attachment: extract_optional_bool(
                    mail_as_attachment,
                    "mail_as_attachment",
                )?,
                view_merged_data: extract_optional_bool(view_merged_data, "view_merged_data")?,
                active_record: extract_optional_i32(active_record, "active_record")?,
                check_errors: extract_optional_i32(check_errors, "check_errors")?,
            },
        })
    }

    #[getter]
    fn main_document_type(&self) -> Option<&'static str> {
        self.inner.main_document_type.map(main_document_type_name)
    }
    #[getter]
    fn link_to_query(&self) -> Option<bool> {
        self.inner.link_to_query
    }
    #[getter]
    fn data_type(&self) -> Option<&str> {
        self.inner.data_type.as_deref()
    }
    #[getter]
    fn connect_string(&self) -> Option<&str> {
        self.inner.connect_string.as_deref()
    }
    #[getter]
    fn query(&self) -> Option<&str> {
        self.inner.query.as_deref()
    }
    #[getter]
    fn do_not_suppress_blank_lines(&self) -> Option<bool> {
        self.inner.do_not_suppress_blank_lines
    }
    #[getter]
    fn destination(&self) -> Option<&'static str> {
        self.inner.destination.map(destination_name)
    }
    #[getter]
    fn address_field_name(&self) -> Option<&str> {
        self.inner.address_field_name.as_deref()
    }
    #[getter]
    fn mail_subject(&self) -> Option<&str> {
        self.inner.mail_subject.as_deref()
    }
    #[getter]
    fn mail_as_attachment(&self) -> Option<bool> {
        self.inner.mail_as_attachment
    }
    #[getter]
    fn view_merged_data(&self) -> Option<bool> {
        self.inner.view_merged_data
    }
    #[getter]
    fn active_record(&self) -> Option<i32> {
        self.inner.active_record
    }
    #[getter]
    fn check_errors(&self) -> Option<i32> {
        self.inner.check_errors
    }
}

#[pyclass(frozen, name = "MailMergeFieldMapping")]
pub(crate) struct PyMailMergeFieldMapping {
    inner: rdocx::MailMergeFieldMapping,
}

#[pymethods]
impl PyMailMergeFieldMapping {
    #[new]
    #[pyo3(
        signature = (column, source_name, mapped_name, *, language = None, dynamic_address = None),
        text_signature = "(column, source_name, mapped_name, *, language=None, dynamic_address=None)"
    )]
    fn new(
        column: &Bound<'_, PyAny>,
        source_name: &Bound<'_, PyAny>,
        mapped_name: &Bound<'_, PyAny>,
        language: Option<&Bound<'_, PyAny>>,
        dynamic_address: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Self> {
        Ok(Self {
            inner: rdocx::MailMergeFieldMapping {
                column: extract_u32_value(column, "column")?,
                source_name: exact_str(source_name, "source_name")?.into_owned(),
                mapped_name: exact_str(mapped_name, "mapped_name")?.into_owned(),
                language: extract_optional_text(language, "language")?,
                dynamic_address: extract_optional_bool(dynamic_address, "dynamic_address")?,
            },
        })
    }

    #[getter]
    fn column(&self) -> u32 {
        self.inner.column
    }
    #[getter]
    fn source_name(&self) -> &str {
        &self.inner.source_name
    }
    #[getter]
    fn mapped_name(&self) -> &str {
        &self.inner.mapped_name
    }
    #[getter]
    fn language(&self) -> Option<&str> {
        self.inner.language.as_deref()
    }
    #[getter]
    fn dynamic_address(&self) -> Option<bool> {
        self.inner.dynamic_address
    }
}

#[pyclass(frozen, name = "MailMergeRecipient")]
pub(crate) struct PyMailMergeRecipient {
    inner: rdocx::MailMergeRecipient,
}

#[pymethods]
impl PyMailMergeRecipient {
    #[new]
    #[pyo3(
        signature = (column, unique_tag, *, active = true_py_bool()),
        text_signature = "(column, unique_tag, *, active=True)"
    )]
    fn new(
        column: &Bound<'_, PyAny>,
        unique_tag: &Bound<'_, PyAny>,
        active: Py<PyAny>,
    ) -> PyResult<Self> {
        let py = unique_tag.py();
        if !unique_tag.is_exact_instance_of::<PyBytes>() {
            return Err(PyTypeError::new_err("unique_tag must be bytes"));
        }
        Ok(Self {
            inner: rdocx::MailMergeRecipient {
                column: extract_u32_value(column, "column")?,
                unique_tag: unique_tag
                    .cast::<PyBytes>()
                    .map_err(|_| PyTypeError::new_err("unique_tag must be bytes"))?
                    .as_bytes()
                    .to_vec(),
                active: extract_strict_bool(active.bind(py), "active")?,
            },
        })
    }

    #[getter]
    fn column(&self) -> u32 {
        self.inner.column
    }
    #[getter]
    fn unique_tag<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.inner.unique_tag)
    }
    #[getter]
    fn active(&self) -> bool {
        self.inner.active
    }
}

#[pyclass(frozen, name = "MailMergePackageOptions")]
pub(crate) struct PyMailMergePackageOptions {
    inner: rdocx::MailMergePackageOptions,
}

#[pymethods]
impl PyMailMergePackageOptions {
    #[new]
    #[pyo3(
        signature = (source, *, settings = None, mappings = empty_py_tuple(), recipients = empty_py_tuple()),
        text_signature = "(source, *, settings=None, mappings=(), recipients=())"
    )]
    fn new(
        source: &Bound<'_, PyMailMergePackageSource>,
        settings: Option<&Bound<'_, PyMailMergeSettings>>,
        mappings: Py<PyAny>,
        recipients: Py<PyAny>,
    ) -> PyResult<Self> {
        let py = source.py();
        Ok(Self {
            inner: rdocx::MailMergePackageOptions {
                source: source.borrow().inner.clone(),
                settings: settings
                    .map(|settings| settings.borrow().inner.clone())
                    .unwrap_or_else(default_mail_merge_settings),
                mappings: copied_mappings(mappings.bind(py))?,
                recipients: copied_recipients(recipients.bind(py))?,
            },
        })
    }

    #[getter]
    fn source(&self) -> PyMailMergePackageSource {
        PyMailMergePackageSource {
            inner: self.inner.source.clone(),
        }
    }

    #[getter]
    fn settings(&self) -> PyMailMergeSettings {
        PyMailMergeSettings {
            inner: self.inner.settings.clone(),
        }
    }

    #[getter]
    fn mappings<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let mut items = Vec::with_capacity(self.inner.mappings.len());
        for mapping in &self.inner.mappings {
            items.push(
                PyMailMergeFieldMapping {
                    inner: mapping.clone(),
                }
                .into_pyobject(py)?,
            );
        }
        PyTuple::new(py, items)
    }

    #[getter]
    fn recipients<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let mut items = Vec::with_capacity(self.inner.recipients.len());
        for recipient in &self.inner.recipients {
            items.push(
                PyMailMergeRecipient {
                    inner: recipient.clone(),
                }
                .into_pyobject(py)?,
            );
        }
        PyTuple::new(py, items)
    }
}

#[pyclass(frozen, name = "MailMergePackageDiagnostic")]
pub(crate) struct PyMailMergePackageDiagnostic {
    inner: rdocx::MailMergePackageDiagnostic,
}

#[pymethods]
impl PyMailMergePackageDiagnostic {
    #[getter]
    fn kind(&self) -> &'static str {
        match self.inner.kind {
            rdocx::MailMergePackageDiagnosticKind::ExternalSourceBlocked => {
                "external_source_blocked"
            }
            rdocx::MailMergePackageDiagnosticKind::ExternalSourceUnavailable => {
                "external_source_unavailable"
            }
            rdocx::MailMergePackageDiagnosticKind::UnsupportedSource => "unsupported_source",
        }
    }

    #[getter]
    fn message(&self) -> &str {
        &self.inner.message
    }
}

#[pyclass(frozen, name = "MailMergePreparedData")]
pub(crate) struct PyMailMergePreparedData {
    inner: rdocx::MailMergePreparedData,
}

#[pymethods]
impl PyMailMergePreparedData {
    #[getter]
    fn records<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let mut items = Vec::with_capacity(self.inner.records.len());
        for record in &self.inner.records {
            let dict = PyDict::new(py);
            for (key, value) in record {
                dict.set_item(key, value)?;
            }
            items.push(dict.into_any());
        }
        PyTuple::new(py, items)
    }

    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let mut items = Vec::with_capacity(self.inner.diagnostics.len());
        for diagnostic in &self.inner.diagnostics {
            items.push(
                PyMailMergePackageDiagnostic {
                    inner: diagnostic.clone(),
                }
                .into_pyobject(py)?,
            );
        }
        PyTuple::new(py, items)
    }
}

fn require_carrier_sequence(value: &Bound<'_, PyAny>, label: &str) -> PyResult<()> {
    let abc = value.py().import("collections.abc")?;
    if value.is_instance_of::<PyString>()
        || value.is_instance_of::<PyBytes>()
        || value.is_instance(&abc.getattr("Mapping")?)?
        || value.is_instance(&abc.getattr("Set")?)?
    {
        return Err(PyTypeError::new_err(format!(
            "{label} must be a sequence, not str, bytes, mapping, or set"
        )));
    }
    if !value.is_instance(&abc.getattr("Sequence")?)? {
        return Err(PyTypeError::new_err(format!("{label} must be a sequence")));
    }
    Ok(())
}

fn copied_rules(py: Python<'_>, value: &Bound<'_, PyAny>) -> PyResult<Vec<rdocx::FormFieldRule>> {
    require_carrier_sequence(value, "rules")?;
    let mut rules = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        let rule = item
            .cast::<PyFormFieldRule>()
            .map_err(|_| PyTypeError::new_err("rules must be a sequence of FormFieldRule"))?;
        let rule = rule.borrow();
        rules.push(rdocx::FormFieldRule {
            target: rule.target.bind(py).borrow().inner.clone(),
            required: rule.required,
            reset: rule.reset.bind(py).borrow().inner.clone(),
        });
    }
    Ok(rules)
}

fn copied_assignments(
    py: Python<'_>,
    value: &Bound<'_, PyAny>,
) -> PyResult<Vec<rdocx::FormFieldAssignment>> {
    require_carrier_sequence(value, "assignments")?;
    let mut assignments = Vec::new();
    for item in value.try_iter()? {
        let item = item?;
        let assignment = item.cast::<PyFormFieldAssignment>().map_err(|_| {
            PyTypeError::new_err("assignments must be a sequence of FormFieldAssignment")
        })?;
        let assignment = assignment.borrow();
        assignments.push(rdocx::FormFieldAssignment {
            target: assignment.target.bind(py).borrow().inner.clone(),
            value: assignment.value.bind(py).borrow().inner.clone(),
        });
    }
    Ok(assignments)
}

fn issue_to_py(
    py: Python<'_>,
    issue: rdocx::FormValidationIssue,
) -> PyResult<PyFormValidationIssue> {
    Ok(PyFormValidationIssue {
        target: Py::new(
            py,
            PyFormFieldTarget {
                inner: issue.target,
            },
        )?,
        source_part: issue.source_part,
        ordinal: issue.ordinal,
        message: issue.message,
    })
}

fn copied_target(py: Python<'_>, value: &Bound<'_, PyAny>) -> PyResult<Py<PyFormFieldTarget>> {
    let inner = value
        .cast::<PyFormFieldTarget>()
        .map_err(|_| PyTypeError::new_err("target requires FormFieldTarget"))?
        .get()
        .inner
        .clone();
    Py::new(py, PyFormFieldTarget { inner })
}

fn copied_value(py: Python<'_>, value: &Bound<'_, PyAny>) -> PyResult<Py<PyFormFieldValue>> {
    let inner = value
        .cast::<PyFormFieldValue>()
        .map_err(|_| PyTypeError::new_err("value requires FormFieldValue"))?
        .get()
        .inner
        .clone();
    Py::new(py, PyFormFieldValue { inner })
}

fn copied_reset(py: Python<'_>, value: &Bound<'_, PyAny>) -> PyResult<Py<PyFormResetValue>> {
    let inner = value
        .cast::<PyFormResetValue>()
        .map_err(|_| PyTypeError::new_err("reset requires FormResetValue"))?
        .get()
        .inner
        .clone();
    Py::new(py, PyFormResetValue { inner })
}

/// Type payload for `Document.set_content_control_type`.
#[pyclass(name = "ContentControlTypePayload", frozen, skip_from_py_object)]
#[derive(Clone)]
pub struct PyContentControlTypePayload {
    inner: rdocx::ContentControlTypePayload,
}

#[pymethods]
impl PyContentControlTypePayload {
    #[staticmethod]
    fn rich_text() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::RichText,
        }
    }

    #[staticmethod]
    fn plain_text() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::PlainText,
        }
    }

    #[staticmethod]
    fn date(format: String) -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::Date { format },
        }
    }

    #[staticmethod]
    fn checkbox() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::CheckBox,
        }
    }

    #[staticmethod]
    fn combo_box(items: Vec<(String, String)>) -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::ComboBox { items },
        }
    }

    #[staticmethod]
    fn drop_down_list(items: Vec<(String, String)>) -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::DropDownList { items },
        }
    }

    #[staticmethod]
    fn picture(relationship_id: String) -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::Picture { relationship_id },
        }
    }

    #[staticmethod]
    fn group() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::Group,
        }
    }

    #[staticmethod]
    fn repeating_section() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::RepeatingSection,
        }
    }

    #[staticmethod]
    fn repeating_section_item() -> Self {
        Self {
            inner: rdocx::ContentControlTypePayload::RepeatingSectionItem,
        }
    }
}

/// One content control of the document body.
#[pyclass(name = "ContentControl", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyContentControl {
    #[pyo3(get)]
    tag: Option<String>,
    #[pyo3(get)]
    alias: Option<String>,
    #[pyo3(get)]
    id: Option<i32>,
    #[pyo3(get, name = "type")]
    control_type: &'static str,
    #[pyo3(get)]
    text: String,
}

impl From<rdocx::ContentControlRef<'_>> for PyContentControl {
    fn from(control: rdocx::ContentControlRef<'_>) -> Self {
        Self {
            tag: control.tag().map(str::to_owned),
            alias: control.alias().map(str::to_owned),
            id: control.id(),
            control_type: content_control_type_name(control.control_type()),
            text: control.text(),
        }
    }
}

#[pymethods]
impl PyContentControl {
    fn __repr__(&self) -> String {
        let optional = |value: &Option<String>| match value {
            Some(value) => format!("{value:?}"),
            None => "None".to_owned(),
        };
        format!(
            "ContentControl(tag={}, alias={}, type={:?}, text={:?})",
            optional(&self.tag),
            optional(&self.alias),
            self.control_type,
            self.text
        )
    }
}

/// A control without a type element is a rich text control.
fn content_control_type_name(
    control_type: Option<rdocx_oxml::content_control::SdtType>,
) -> &'static str {
    use rdocx_oxml::content_control::SdtType;
    match control_type {
        None | Some(SdtType::RichText) => "rich_text",
        Some(SdtType::PlainText) => "plain_text",
        Some(SdtType::Picture) => "picture",
        Some(SdtType::CheckBox) => "checkbox",
        Some(SdtType::ComboBox) => "combo_box",
        Some(SdtType::DropDownList) => "dropdown_list",
        Some(SdtType::Date) => "date",
        Some(SdtType::DocumentPartList) => "document_part_list",
        Some(SdtType::DocumentPartObject) => "document_part_object",
        Some(SdtType::Group) => "group",
        Some(SdtType::RepeatingSection) => "repeating_section",
        Some(SdtType::RepeatingSectionItem) => "repeating_section_item",
        Some(SdtType::Citation) => "citation",
        Some(SdtType::Equation) => "equation",
        Some(SdtType::Bibliography) => "bibliography",
    }
}

fn content_control_kind_from_name(name: &str) -> PyResult<rdocx_oxml::content_control::SdtType> {
    use rdocx_oxml::content_control::SdtType;
    match name {
        "rich_text" => Ok(SdtType::RichText),
        "plain_text" => Ok(SdtType::PlainText),
        "picture" => Ok(SdtType::Picture),
        "checkbox" => Ok(SdtType::CheckBox),
        "combo_box" => Ok(SdtType::ComboBox),
        "dropdown_list" => Ok(SdtType::DropDownList),
        "date" => Ok(SdtType::Date),
        "document_part_list" => Ok(SdtType::DocumentPartList),
        "document_part_object" => Ok(SdtType::DocumentPartObject),
        "group" => Ok(SdtType::Group),
        "repeating_section" => Ok(SdtType::RepeatingSection),
        "repeating_section_item" => Ok(SdtType::RepeatingSectionItem),
        "citation" => Ok(SdtType::Citation),
        "equation" => Ok(SdtType::Equation),
        "bibliography" => Ok(SdtType::Bibliography),
        _ => Err(PyValueError::new_err(format!(
            "unknown content control kind {name:?}"
        ))),
    }
}

fn content_control_placement_from_name(name: &str) -> PyResult<rdocx::ContentControlPlacement> {
    match name {
        "block" => Ok(rdocx::ContentControlPlacement::Block),
        "row" => Ok(rdocx::ContentControlPlacement::Row),
        "cell" => Ok(rdocx::ContentControlPlacement::Cell),
        "paragraph" => Ok(rdocx::ContentControlPlacement::Paragraph),
        "inline" => Ok(rdocx::ContentControlPlacement::Inline),
        _ => Err(PyValueError::new_err(format!(
            "content control placement must be block, row, cell, paragraph, or inline, got {name:?}"
        ))),
    }
}

fn content_control_lock_from_name(name: &str) -> PyResult<rdocx::ContentControlLock> {
    match name {
        "unlocked" => Ok(rdocx::ContentControlLock::Unlocked),
        "sdtLocked" => Ok(rdocx::ContentControlLock::SdtLocked),
        "contentLocked" => Ok(rdocx::ContentControlLock::ContentLocked),
        "sdtContentLocked" => Ok(rdocx::ContentControlLock::SdtContentLocked),
        _ => Err(PyValueError::new_err(format!(
            "unknown content control lock {name:?}"
        ))),
    }
}

fn content_control_appearance_from_name(name: &str) -> PyResult<rdocx::ContentControlAppearance> {
    match name {
        "boundingBox" => Ok(rdocx::ContentControlAppearance::BoundingBox),
        "tags" => Ok(rdocx::ContentControlAppearance::Tags),
        "hidden" => Ok(rdocx::ContentControlAppearance::Hidden),
        _ => Err(PyValueError::new_err(format!(
            "unknown content control appearance {name:?}"
        ))),
    }
}

fn optional_python_bool(value: Option<&Bound<'_, PyAny>>, name: &str) -> PyResult<Option<bool>> {
    let Some(value) = value else {
        return Ok(None);
    };
    if value.is_none() {
        return Ok(None);
    }
    if !value.is_instance_of::<PyBool>() {
        return Err(PyTypeError::new_err(format!(
            "{name} must be a bool or None"
        )));
    }
    value.extract::<bool>().map(Some)
}

#[pyclass(name = "HtmlDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyHtmlDiagnostic {
    pub location: String,
    pub property: Option<String>,
    pub message: String,
}

fn html_diagnostics<'py>(
    py: Python<'py>,
    diagnostics: Vec<rdocx::HtmlDiagnostic>,
) -> PyResult<Bound<'py, PyTuple>> {
    let records = diagnostics
        .into_iter()
        .map(|value| {
            Py::new(
                py,
                PyHtmlDiagnostic {
                    location: value.location,
                    property: value.property,
                    message: value.message,
                },
            )
        })
        .collect::<PyResult<Vec<_>>>()?;
    PyTuple::new(py, records)
}

fn read_import_text(path: PathBuf) -> PyResult<String> {
    use std::io::Read;
    const LIMIT: u64 = 64 * 1024 * 1024;
    let file = std::fs::File::open(path)?;
    if file.metadata()?.len() > LIMIT {
        return Err(PyValueError::new_err(
            "HTML or Markdown input exceeds the 64 MiB limit",
        ));
    }
    let mut bytes = Vec::new();
    file.take(LIMIT + 1).read_to_end(&mut bytes)?;
    if bytes.len() as u64 > LIMIT {
        return Err(PyValueError::new_err(
            "HTML or Markdown input exceeds the 64 MiB limit",
        ));
    }
    String::from_utf8(bytes)
        .map_err(|_| PyValueError::new_err("HTML or Markdown input must be UTF-8"))
}

impl PyDocument {
    fn imported_text<'py>(
        py: Python<'py>,
        text: &str,
        markdown: bool,
        template: Option<&Bound<'py, PyAny>>,
        images: &[(String, Py<PyBytes>, String)],
    ) -> PyResult<(Py<Self>, Bound<'py, PyTuple>)> {
        let resources = images
            .iter()
            .map(|(source, bytes, filename)| rdocx::HtmlImageResource {
                source,
                bytes: bytes.bind(py).as_bytes(),
                filename,
            })
            .collect::<Vec<_>>();
        let loaded;
        let borrowed;
        let template = match template {
            None => None,
            Some(value) if value.is_instance_of::<PyDocument>() => {
                borrowed = value.extract::<PyRef<'_, Self>>()?;
                Some(&borrowed.inner)
            }
            Some(value) => {
                let path = value.extract::<PathBuf>()?;
                loaded = rdocx::Document::open(path).map_err(|error| rdocx_to_pyerr(py, error))?;
                Some(&loaded)
            }
        };
        let result = py
            .detach(|| {
                if markdown {
                    rdocx::Document::from_markdown_with_options(text, template, &resources)
                } else {
                    rdocx::Document::from_html_with_options(text, template, &resources)
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let diagnostics = html_diagnostics(py, result.diagnostics)?;
        Ok((
            Py::new(py, Self::from_document(result.document, py)?)?,
            diagnostics,
        ))
    }

    fn section_child_scope(&self, index: usize) -> PyResult<RevisionState> {
        self.owners
            .iter()
            .find(
                |owner| matches!(owner.location,WordOwnerLocation::Section(value) if value==index),
            )
            .and_then(|owner| owner.content.clone())
            .ok_or_else(|| PyValueError::new_err("section furniture owner is absent"))
    }

    fn prepared_section_child_scope(
        &self,
        prepared: &PreparedWordRevision,
        index: usize,
    ) -> PyResult<RevisionState> {
        self.revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        prepared
            .owners
            .iter()
            .find(
                |owner| matches!(owner.location,WordOwnerLocation::Section(value) if value==index),
            )
            .and_then(|owner| owner.content.clone())
            .ok_or_else(|| PyValueError::new_err("prepared section furniture owner is absent"))
    }

    pub(crate) fn prepared_furniture_scope(
        &self,
        prepared: &PreparedWordRevision,
        scope: Option<&RevisionState>,
    ) -> PyResult<Option<RevisionState>> {
        let Some(scope) = scope else {
            return Ok(None);
        };
        self.revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let index = self
            .owners
            .iter()
            .find_map(|owner| match owner.location {
                WordOwnerLocation::Section(index)
                    if owner
                        .content
                        .as_ref()
                        .is_some_and(|content| content.same_state(scope)) =>
                {
                    Some(index)
                }
                _ => None,
            })
            .ok_or_else(|| {
                PyValueError::new_err("furniture authority has no current section owner")
            })?;
        self.prepared_section_child_scope(prepared, index).map(Some)
    }

    fn indexed_owner(&self, state: &RevisionState) -> Option<(usize, &WordOwner)> {
        note_fx260_word(1);
        note_visited_owner_record();
        let index = *self.indexes.by_generation.get(&state.generation())?;
        let owner = self.owners.get(index)?;
        owner.owner.same_state(state).then_some((index, owner))
    }

    /// The route of the physical owner of a paragraph handle's location,
    /// from the inventory of `prepared` when given, or the current one.
    pub(crate) fn indexed_paragraph_location(
        &self,
        location: &ParagraphLocation,
        prepared: Option<&PreparedWordRevision>,
    ) -> Option<rdocx::ContentLocation> {
        note_fx260_word(1);
        let (owners, indexes) = prepared.map_or((&self.owners, &self.indexes), |prepared| {
            (&prepared.owners, &prepared.indexes)
        });
        let native = match location {
            ParagraphLocation::Body(index) => {
                indexes.body_paragraphs.as_ref()?.get(*index)?.as_ref()?
            }
            ParagraphLocation::Cell {
                table,
                row,
                cell,
                paragraph,
            } => indexes
                .cell_paragraphs
                .get(&(*table, *row, *cell))?
                .get(*paragraph)?,
            ParagraphLocation::Related(location) => location,
        };
        let index = indexes.find(owners, &WordOwnerLocation::Paragraph(native.clone()))?;
        let WordOwnerLocation::Paragraph(location) = &owners[index].location else {
            return None;
        };
        Some(location.clone())
    }

    /// The route of the physical owner of a paragraph handle's location in
    /// the current document, or in `candidate` as `prepared` publishes it:
    /// from that inventory, which holds the route the document resolves, or
    /// as the document resolves it.
    pub(crate) fn paragraph_route(
        &self,
        location: &ParagraphLocation,
        prepared: Option<(&PreparedWordRevision, &rdocx::Document)>,
    ) -> rdocx::Result<rdocx::ContentLocation> {
        let document = prepared.map_or(&self.inner, |(_, candidate)| candidate);
        match self.indexed_paragraph_location(location, prepared.map(|(prepared, _)| prepared)) {
            Some(indexed) => {
                #[cfg(debug_assertions)]
                assert_indexed_route(&indexed, || location.native(document), "paragraph");
                Ok(indexed)
            }
            None => location.native(document),
        }
    }

    pub(crate) fn indexed_table_location(
        &self,
        index: usize,
        related: &Option<rdocx::ContentLocation>,
        prepared: Option<&PreparedWordRevision>,
    ) -> Option<rdocx::ContentLocation> {
        note_fx260_word(1);
        let (owners, indexes) = prepared.map_or((&self.owners, &self.indexes), |prepared| {
            (&prepared.owners, &prepared.indexes)
        });
        let native = match related {
            Some(location) => location,
            None => indexes.body_tables.get(index)?.as_ref()?,
        };
        let index = indexes.find(owners, &WordOwnerLocation::Table(native.clone()))?;
        let WordOwnerLocation::Table(location) = &owners[index].location else {
            return None;
        };
        Some(location.clone())
    }

    pub(crate) fn indexed_table_owner_location(
        &self,
        state: &RevisionState,
    ) -> Option<rdocx::ContentLocation> {
        let (_, owner) = self.indexed_owner(state)?;
        let WordOwnerLocation::Table(location) = &owner.location else {
            return None;
        };
        Some(location.clone())
    }

    pub(crate) fn indexed_cell_parent_location(
        &self,
        state: &RevisionState,
    ) -> Option<rdocx::ContentLocation> {
        let (_, owner) = self.indexed_owner(state)?;
        let WordOwnerLocation::Cell { table, .. } = &owner.location else {
            return None;
        };
        Some(table.clone())
    }

    pub(crate) fn indexed_cell_location(
        &self,
        table: &rdocx::ContentLocation,
        row: usize,
        cell: usize,
    ) -> Option<WordOwnerLocation> {
        // Cell route equivalence intentionally ignores the story fingerprint.
        // Return the actual current inventory value, never the lookup placeholder.
        let key = WordOwnerLocation::Cell {
            table: table.clone(),
            row,
            cell,
            story: rdocx::StoryId::body(),
        };
        let index = self.indexes.find(&self.owners, &key)?;
        Some(self.owners[index].location.clone())
    }

    pub(crate) fn capture_current_view(
        &self,
        state: &RevisionState,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
        view: WordView,
        furniture: Option<&RevisionState>,
    ) -> PyResult<ContentPath> {
        let (index, _) = self
            .indexed_owner(state)
            .ok_or_else(|| PyValueError::new_err("physical owner is no longer current"))?;
        word_owner_capture(
            &self.revisions,
            &self.owners,
            (
                self.revisions.current_document_scope(),
                self.removal_scope.as_ref().expect("active Word authority"),
            ),
            index,
            segments,
            view,
            furniture,
        )
        .map(|(path, _)| path)
    }

    /// The direct body slot of a current paragraph owner, from the inventory.
    pub(crate) fn direct_body_paragraph_slot(&self, state: &RevisionState) -> Option<usize> {
        let (_, owner) = self.indexed_owner(state)?;
        match &owner.location {
            WordOwnerLocation::Paragraph(location)
                if location.story().kind() == rdocx::StoryKind::Body
                    && location.index_path().len() == 1 =>
            {
                owner.body_slot
            }
            _ => None,
        }
    }

    /// The direct body slot of a current run owner's paragraph, and the run
    /// route in it, from the inventory.
    pub(crate) fn direct_body_run_slot(
        &self,
        state: &RevisionState,
    ) -> Option<(usize, rdocx_oxml::text::AcceptedRunPath)> {
        let (_, owner) = self.indexed_owner(state)?;
        let WordOwnerLocation::Run(location, path) = &owner.location else {
            return None;
        };
        let paragraph = self.owners.get(owner.parent?)?;
        match &paragraph.location {
            WordOwnerLocation::Paragraph(parent)
                if parent.story().kind() == rdocx::StoryKind::Body
                    && parent.index_path().len() == 1
                    && parent.index_path() == location.index_path() =>
            {
                Some((paragraph.body_slot?, path.clone()))
            }
            _ => None,
        }
    }

    /// The direct body slot of a current cell owner's table, and the cell
    /// coordinates, from the inventory.
    pub(crate) fn direct_body_cell_slot(
        &self,
        state: &RevisionState,
    ) -> Option<(usize, usize, usize)> {
        let (_, owner) = self.indexed_owner(state)?;
        let WordOwnerLocation::Cell {
            table, row, cell, ..
        } = &owner.location
        else {
            return None;
        };
        let parent = self.owners.get(owner.parent?)?;
        match &parent.location {
            WordOwnerLocation::Table(location)
                if location.story().kind() == rdocx::StoryKind::Body
                    && location.index_path().len() == 1
                    && location.index_path() == table.index_path() =>
            {
                Some((parent.body_slot?, *row, *cell))
            }
            _ => None,
        }
    }

    /// The direct body slot of a current table owner, from the inventory.
    pub(crate) fn direct_body_table_slot(&self, state: &RevisionState) -> Option<usize> {
        let (_, owner) = self.indexed_owner(state)?;
        match &owner.location {
            WordOwnerLocation::Table(location)
                if location.story().kind() == rdocx::StoryKind::Body
                    && location.index_path().len() == 1 =>
            {
                owner.body_slot
            }
            _ => None,
        }
    }

    pub(crate) fn cached_paragraph_text(&self, state: &RevisionState) -> Option<&str> {
        let (_, owner) = self.indexed_owner(state)?;
        match &owner.read_facts {
            WordReadFacts::Paragraph(text) => Some(text),
            _ => None,
        }
    }

    pub(crate) fn publish_run_content_candidate(
        &mut self,
        candidate: rdocx::Document,
        owner: Option<&RevisionState>,
        text: String,
    ) -> PyResult<()> {
        let paragraph = owner
            .map(|state| {
                let (_, run) = self.indexed_owner(state).ok_or_else(|| {
                    PyValueError::new_err("run physical owner is no longer current")
                })?;
                if !matches!(run.location, WordOwnerLocation::Run(..)) {
                    return Err(PyValueError::new_err("run owner has the wrong kind"));
                }
                run.parent
                    .filter(|parent| {
                        self.owners.get(*parent).is_some_and(|owner| {
                            matches!(owner.location, WordOwnerLocation::Paragraph(_))
                        })
                    })
                    .ok_or_else(|| PyValueError::new_err("run has no current paragraph owner"))
            })
            .transpose()?;
        // These publishers retain physical topology and all existing scopes.
        // Candidate text and parent authority are ready before either value moves.
        if let Some(paragraph) = paragraph {
            self.owners[paragraph].read_facts = WordReadFacts::Paragraph(text);
        }
        self.install_inner(candidate);
        Ok(())
    }

    pub(crate) fn cached_body_paragraph_count(&self) -> Option<usize> {
        Some(self.indexes.body_paragraphs.as_ref()?.len())
    }

    pub(crate) fn cached_body_table_count(&self) -> usize {
        self.indexes.body_tables.len()
    }

    pub(crate) fn cached_table_rows(&self, state: &RevisionState) -> Option<&[Vec<usize>]> {
        let (_, owner) = self.indexed_owner(state)?;
        match &owner.read_facts {
            WordReadFacts::Table(rows) => Some(rows),
            _ => None,
        }
    }

    pub(crate) fn cached_cell_paragraph_count(&self, state: &RevisionState) -> Option<usize> {
        let (_, owner) = self.indexed_owner(state)?;
        let WordOwnerLocation::Cell { row, cell, .. } = &owner.location else {
            return None;
        };
        let parent = self.owners.get(owner.parent?)?;
        let WordReadFacts::Table(rows) = &parent.read_facts else {
            return None;
        };
        rows.get(*row)?.get(*cell).copied()
    }

    pub(crate) fn cached_cell_paragraph(
        &self,
        state: &RevisionState,
        paragraph: usize,
    ) -> Option<rdocx::ContentLocation> {
        let (index, _) = self.indexed_owner(state)?;
        let items = self.indexes.paragraphs_by_parent.get(&index)?;
        // A source/model mismatch stays on the original native admission path.
        if items.len() != self.cached_cell_paragraph_count(state)? {
            return None;
        }
        let WordOwnerLocation::Paragraph(location) = &self.owners[*items.get(paragraph)?].location
        else {
            return None;
        };
        Some(location.clone())
    }

    pub(crate) fn cached_cell_tables(
        &self,
        state: &RevisionState,
    ) -> Option<Vec<rdocx::ContentLocation>> {
        let (index, owner) = self.indexed_owner(state)?;
        if !matches!(owner.location, WordOwnerLocation::Cell { .. }) {
            return None;
        }
        Some(
            self.indexes
                .tables_by_parent
                .get(&index)
                .into_iter()
                .flatten()
                .map(|index| {
                    let WordOwnerLocation::Table(location) = &self.owners[*index].location else {
                        unreachable!("table index contains tables");
                    };
                    location.clone()
                })
                .collect(),
        )
    }

    pub(crate) fn capture_owner(
        &self,
        location: &WordOwnerLocation,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
        view: WordView,
        furniture_scope: Option<&RevisionState>,
    ) -> PyResult<(ContentPath, RevisionState)> {
        word_owner_capture(
            &self.revisions,
            &self.owners,
            (
                self.revisions.current_document_scope(),
                self.removal_scope.as_ref().expect("active Word authority"),
            ),
            self.indexes.find(&self.owners, location).ok_or_else(|| {
                PyValueError::new_err("element has no current checked physical owner")
            })?,
            segments,
            view,
            furniture_scope,
        )
    }

    pub(crate) fn capture_prepared_owner(
        &self,
        prepared: &PreparedWordRevision,
        location: &WordOwnerLocation,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
        view: WordView,
        furniture_scope: Option<&RevisionState>,
    ) -> PyResult<(ContentPath, RevisionState)> {
        // Validate origin and expected serial before using any prepared state.
        self.revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let (mut path, owner) = word_owner_capture(
            &self.revisions,
            &prepared.owners,
            (
                prepared.revision.document_scope(),
                self.removal_scope.as_ref().expect("active Word authority"),
            ),
            prepared
                .indexes
                .find(&prepared.owners, location)
                .ok_or_else(|| {
                    PyValueError::new_err("element has no current checked physical owner")
                })?,
            segments,
            view,
            furniture_scope,
        )?;
        path.revision = prepared.revision.committed_serial();
        Ok((path, owner))
    }

    pub(crate) fn capture_snapshot(
        &self,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
    ) -> PyResult<ContentPath> {
        self.revisions
            .capture_scopes(
                segments,
                &[
                    self.revisions.current_document_scope(),
                    self.snapshot_scope
                        .as_ref()
                        .expect("active Word authority")
                        .clone(),
                ],
            )
            .map_err(revision_to_pyerr)
    }

    pub(crate) fn capture_prepared_snapshot(
        &self,
        prepared: &PreparedWordRevision,
        segments: smallvec::SmallVec<[PathSeg; 5]>,
    ) -> PyResult<ContentPath> {
        self.revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let mut path = self
            .revisions
            .capture_scopes(
                segments,
                &[
                    prepared.revision.document_scope(),
                    prepared.snapshot_scope.clone(),
                ],
            )
            .map_err(revision_to_pyerr)?;
        path.revision = prepared.revision.committed_serial();
        Ok(path)
    }

    pub(crate) fn plain_paragraph_owner(&self, state: &RevisionState) -> Option<(usize, usize)> {
        let selected = *self.indexes.by_generation.get(&state.generation())?;
        let owner = self.owners.get(selected)?;
        if !owner.owner.same_state(state) {
            return None;
        }
        let slot = owner.body_slot?;
        (self.indexes.direct_body_paragraphs.get(&slot) == Some(&selected))
            .then_some((selected, slot))
    }

    fn prepare_tail_body_removal(
        &self,
        slot: usize,
    ) -> PyResult<Option<(std::ops::Range<usize>, PreparedRevision)>> {
        if slot.checked_add(1) != Some(self.inner.content_count()) {
            return Ok(None);
        }
        let Some(&selected) = self.indexes.direct_body_paragraphs.get(&slot) else {
            return Ok(None);
        };
        let mut end = selected + 1;
        while end < self.owners.len() && self.owners[end].parent == Some(selected) {
            note_fx260_word(1);
            end += 1;
        }
        for owner in &self.owners[end..] {
            note_fx260_word(1);
            let independent_run = matches!(owner.location, WordOwnerLocation::Run(..))
                && owner.parent.is_some_and(|parent| parent < selected);
            if !matches!(owner.location, WordOwnerLocation::Section(_)) && !independent_run {
                return Ok(None);
            }
        }
        let revision = self
            .revisions
            .prepare_scopes(
                "Document.remove_content",
                &[
                    self.removal_scope
                        .as_ref()
                        .expect("active Word authority")
                        .clone(),
                    self.snapshot_scope
                        .as_ref()
                        .expect("active Word authority")
                        .clone(),
                ],
                &[RevisionScope::Document, RevisionScope::Text],
            )
            .map_err(revision_to_pyerr)?;
        Ok(Some((selected..end, revision)))
    }

    fn commit_tail_body_removal(
        &mut self,
        slot: usize,
        range: std::ops::Range<usize>,
        revision: PreparedRevision,
    ) -> PyResult<()> {
        let removal_scope = revision.born(0).expect("removal epoch birth");
        let snapshot_scope = revision.born(1).expect("removal snapshot birth");
        self.revisions
            .commit_scopes(revision)
            .map_err(revision_to_pyerr)?;
        let start = range.start;
        let end = range.end;
        for (offset, owner) in self.owners.drain(range).enumerate() {
            note_fx260_word(1);
            self.indexes.by_generation.remove(&owner.owner.generation());
            let hash = owner.location.route_hash();
            let bucket = self
                .indexes
                .by_route
                .get_mut(&hash)
                .expect("removed owner route is indexed");
            bucket.retain(|index| *index != start + offset);
            if bucket.is_empty() {
                self.indexes.by_route.remove(&hash);
            }
            self.indexes.paragraphs_by_parent.remove(&(start + offset));
            self.indexes.tables_by_parent.remove(&(start + offset));
            self.indexes.cells_by_parent.remove(&(start + offset));
            self.indexes.runs_by_parent.remove(&(start + offset));
        }
        if let Some(paragraphs) = &mut self.indexes.body_paragraphs {
            paragraphs.pop();
        }
        // Suffix sections and locally born runs of earlier paragraphs have no
        // direct-body route or parent index to shift. Earlier owners stay put.
        for (offset, owner) in self.owners[start..].iter().enumerate() {
            note_fx260_word(1);
            for index in self
                .indexes
                .by_route
                .get_mut(&owner.location.route_hash())
                .expect("surviving suffix route is indexed")
            {
                if *index == end + offset {
                    *index = start + offset;
                }
            }
            *self
                .indexes
                .by_generation
                .get_mut(&owner.owner.generation())
                .expect("surviving suffix owner is indexed") = start + offset;
            if matches!(owner.location, WordOwnerLocation::Run(..))
                && let Some(parent) = owner.parent
                && let Some(runs) = self.indexes.runs_by_parent.get_mut(&parent)
                && let Some(index) = runs.iter_mut().find(|index| **index == end + offset)
            {
                *index = start + offset;
            }
        }
        self.indexes.direct_body_paragraphs.remove(&slot);
        self.removal_scope = Some(removal_scope);
        self.snapshot_scope = Some(snapshot_scope);
        self.pieces
            .as_mut()
            .expect("active pieces")
            .splice(&self.inner, slot, 1, None);
        Ok(())
    }

    pub(crate) fn current_paragraph_owner(
        &self,
        state: &RevisionState,
    ) -> PyResult<rdocx::ContentLocation> {
        self.owners
            .iter()
            .find_map(|owner| {
                if !owner.owner.same_state(state) {
                    return None;
                }
                match &owner.location {
                    WordOwnerLocation::Paragraph(location) => Some(location.clone()),
                    _ => None,
                }
            })
            .ok_or_else(|| PyValueError::new_err("paragraph physical owner is no longer current"))
            .and_then(|location| {
                ParagraphLocation::Related(location)
                    .native(&self.inner)
                    .map_err(|error| PyValueError::new_err(error.to_string()))
            })
    }

    pub(crate) fn current_run_owner(
        &self,
        state: &RevisionState,
    ) -> PyResult<(rdocx::ContentLocation, rdocx_oxml::text::AcceptedRunPath)> {
        self.owners
            .iter()
            .find_map(|owner| {
                if !owner.owner.same_state(state) {
                    return None;
                }
                match &owner.location {
                    WordOwnerLocation::Run(location, path) => {
                        Some((location.clone(), path.clone()))
                    }
                    _ => None,
                }
            })
            .ok_or_else(|| PyValueError::new_err("run physical owner is no longer current"))
            .and_then(|(location, path)| {
                ParagraphLocation::Related(location)
                    .native(&self.inner)
                    .map(|location| (location, path))
                    .map_err(|error| PyValueError::new_err(error.to_string()))
            })
    }

    pub(crate) fn current_table_owner(
        &self,
        state: &RevisionState,
    ) -> PyResult<rdocx::ContentLocation> {
        self.owners
            .iter()
            .find_map(|owner| {
                if !owner.owner.same_state(state) {
                    return None;
                }
                match &owner.location {
                    WordOwnerLocation::Table(location) => Some(location.clone()),
                    _ => None,
                }
            })
            .ok_or_else(|| PyValueError::new_err("table physical owner is no longer current"))
            .and_then(|location| {
                crate::table::TableLocation::Related(location)
                    .native(&self.inner)
                    .map_err(|error| PyValueError::new_err(error.to_string()))
            })
    }

    pub(crate) fn current_cell_owner(
        &self,
        state: &RevisionState,
    ) -> PyResult<(rdocx::ContentLocation, usize, usize)> {
        self.owners
            .iter()
            .find_map(|owner| {
                if !owner.owner.same_state(state) {
                    return None;
                }
                match &owner.location {
                    WordOwnerLocation::Cell {
                        table, row, cell, ..
                    } => Some((table.clone(), *row, *cell)),
                    _ => None,
                }
            })
            .ok_or_else(|| PyValueError::new_err("cell physical owner is no longer current"))
            .and_then(|(table, row, cell)| {
                crate::table::TableLocation::Related(table)
                    .native(&self.inner)
                    .map(|table| (table, row, cell))
                    .map_err(|error| PyValueError::new_err(error.to_string()))
            })
    }

    pub(crate) fn prepare_plain_paragraph_xml(
        &mut self,
        selected: usize,
        paragraph: &rdocx_oxml::CT_P,
    ) -> PyResult<PreparedPlainParagraphXml> {
        note_fx260_word(1);
        let WordOwnerLocation::Paragraph(location) = &self.owners[selected].location else {
            return Err(PyValueError::new_err("local XML owner is not a paragraph"));
        };
        let mut runs = Vec::new();
        let mut addresses = Vec::new();
        for path in paragraph.accepted_run_paths() {
            let location = WordOwnerLocation::Run(location.clone(), path);
            if let Some(index) = self.indexes.find(&self.owners, &location) {
                runs.push(index);
            } else {
                addresses.push(WordOwnerAddress {
                    location,
                    parent: Some(selected),
                    body_slot: None,
                    projection_ordinal: None,
                    read_facts: WordReadFacts::None,
                });
            }
        }
        let fail =
            |_| pyo3::exceptions::PyMemoryError::new_err("Word local owner allocation failed");
        self.owners.try_reserve(addresses.len()).map_err(fail)?;
        self.indexes
            .by_generation
            .try_reserve(runs.len() + addresses.len())
            .map_err(fail)?;
        self.indexes
            .by_route
            .try_reserve(addresses.len())
            .map_err(fail)?;
        self.indexes.runs_by_parent.try_reserve(1).map_err(fail)?;
        self.indexes
            .runs_by_parent
            .entry(selected)
            .or_default()
            .try_reserve(addresses.len())
            .map_err(fail)?;
        let mut retired = Vec::new();
        if let Some(content) = &self.owners[selected].content {
            retired.push(content.clone());
        }
        if let Some(properties) = &self.owners[selected].properties {
            retired.push(properties.clone());
        }
        for &index in &runs {
            note_fx260_word(1);
            retired.extend(self.owners[index].states());
        }
        retired.push(
            self.snapshot_scope
                .as_ref()
                .expect("active Word authority")
                .clone(),
        );
        let mut scopes = retired.iter().map(RevisionState::scope).collect::<Vec<_>>();
        for address in &addresses {
            scopes.extend_from_slice(address.location.scopes());
        }
        let revision = self
            .revisions
            .prepare_local_scopes("Paragraph.replace_xml", &retired, &scopes)
            .map_err(revision_to_pyerr)?;
        let states = (0..scopes.len())
            .map(|index| revision.born(index).expect("prepared paragraph scope"))
            .collect::<Vec<_>>();
        let newborn = word_owners_with_states(addresses, &states[retired.len()..]);
        let mut route_buckets = HashMap::<u64, Vec<usize>>::new();
        for (offset, owner) in newborn.iter().enumerate() {
            let hash = owner.location.route_hash();
            route_buckets
                .entry(hash)
                .or_insert_with(|| {
                    self.indexes
                        .by_route
                        .get(&hash)
                        .cloned()
                        .unwrap_or_default()
                })
                .push(self.owners.len() + offset);
        }
        Ok(PreparedPlainParagraphXml {
            revision,
            states,
            runs,
            newborn,
            route_buckets,
        })
    }

    pub(crate) fn commit_plain_paragraph_xml(
        &mut self,
        selected: usize,
        prepared: PreparedPlainParagraphXml,
        text: String,
    ) -> PyResult<()> {
        let PreparedPlainParagraphXml {
            revision,
            states,
            runs,
            newborn,
            route_buckets,
        } = prepared;
        self.revisions
            .commit_scopes(revision)
            .map_err(revision_to_pyerr)?;
        let mut born = 0;
        if self.owners[selected].content.is_some() {
            self.owners[selected].content = Some(states[born].clone());
            born += 1;
        }
        if self.owners[selected].properties.is_some() {
            self.owners[selected].properties = Some(states[born].clone());
            born += 1;
        }
        for index in runs {
            note_fx260_word(1);
            let owner = &mut self.owners[index];
            self.indexes.by_generation.remove(&owner.owner.generation());
            owner.owner = states[born].clone();
            born += 1;
            if owner.content.is_some() {
                owner.content = Some(states[born].clone());
                born += 1;
            }
            if owner.properties.is_some() {
                owner.properties = Some(states[born].clone());
                born += 1;
            }
            if owner.grid.is_some() {
                owner.grid = Some(states[born].clone());
                born += 1;
            }
            self.indexes
                .by_generation
                .insert(owner.owner.generation(), index);
        }
        self.owners[selected].read_facts = WordReadFacts::Paragraph(text);
        self.snapshot_scope = Some(states[born].clone());
        for owner in newborn {
            self.indexes
                .by_generation
                .insert(owner.owner.generation(), self.owners.len());
            self.indexes
                .runs_by_parent
                .get_mut(&selected)
                .expect("reserved run bucket")
                .push(self.owners.len());
            self.owners.push(owner);
        }
        for (hash, bucket) in route_buckets {
            self.indexes.by_route.insert(hash, bucket);
        }
        Ok(())
    }

    pub(crate) fn prepare_word_revision(
        &mut self,
        py: Python<'_>,
        candidate: &rdocx::Document,
        operation: &'static str,
        publication: WordPublication,
    ) -> PyResult<PreparedWordRevision> {
        self.ensure_word_authority(py)?;
        let forms = matches!(
            publication,
            WordPublication::FormValues
                | WordPublication::ModernFormValues
                | WordPublication::Signing
        );
        let modern = matches!(publication, WordPublication::ModernFormValues);
        let mut old_sources = FormSources::default();
        let mut new_sources = FormSources::default();
        let (piece_cache, inventory) = if forms {
            (None, None)
        } else {
            let (pieces, inventory) = self
                .pieces
                .as_ref()
                .expect("active pieces")
                .assemble(candidate);
            (Some(pieces), inventory)
        };
        let (locations, projections) = match inventory {
            Some((locations, projections)) => {
                #[cfg(debug_assertions)]
                assert_word_pieces_rebuild(candidate, &locations, &projections);
                (locations, Some(projections))
            }
            None => (
                word_owner_locations(candidate, forms.then_some(&mut new_sources))
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
                None,
            ),
        };
        if forms {
            word_owner_locations(&self.inner, Some(&mut old_sources))
                .map_err(|error| rdocx_to_pyerr(py, error))?;
        }
        let selected = match &publication {
            WordPublication::HeaderFooterAppend(index) => Some(WordOwnerLocation::Section(*index)),
            WordPublication::ParagraphText(location)
            | WordPublication::ParagraphAppend(location) => {
                Some(WordOwnerLocation::Paragraph(location.clone()))
            }
            WordPublication::TableGrid(location) => {
                Some(WordOwnerLocation::Table(location.clone()))
            }
            WordPublication::CellText(table, row, cell) => {
                self.owners.iter().find_map(|owner| match &owner.location {
                    WordOwnerLocation::Cell {
                        table: owned,
                        row: r,
                        cell: c,
                        ..
                    } if same_content_owner(owned, table) && r == row && c == cell => {
                        Some(owner.location.clone())
                    }
                    _ => None,
                })
            }
            WordPublication::ElementXml(location)
            | WordPublication::RunText(location)
            | WordPublication::HyperlinkRemove(location) => Some(location.clone()),
            _ => None,
        };
        let selected_index = selected.as_ref().and_then(|selected| {
            let linear = || {
                self.owners.iter().position(|owner| {
                    note_visited_owner_record();
                    owner.location.same_route(selected)
                })
            };
            // A route missing from its bucket is not proof of absence, so the
            // linear search stays the fallback.
            let index = self
                .indexes
                .earliest(&self.owners, selected)
                .or_else(linear);
            #[cfg(debug_assertions)]
            assert_eq!(
                index,
                guarded(linear),
                "indexed selection is the first match"
            );
            index
        });
        if !matches!(
            publication,
            WordPublication::Conservative
                | WordPublication::FormValues
                | WordPublication::ModernFormValues
                | WordPublication::Signing
                | WordPublication::AppendBody
        ) && selected_index.is_none()
        {
            return Err(PyValueError::new_err(
                "checked XML owner has no current physical authority",
            ));
        }
        // Conservative publication retires every old scope. Matching those
        // owners cannot certify any retention and only clones unused routes.
        let matches = if matches!(publication, WordPublication::Conservative) {
            vec![None; locations.len()]
        } else {
            indexed_inventory_matches(&self.owners, &locations, &publication)
        };
        let (eligible_parts, modern_snapshot) = if modern {
            unchanged_related_owner_parts(&self.inner, candidate, &self.owners, &locations)
                .map_err(|error| rdocx_to_pyerr(py, error))?
        } else {
            (std::collections::HashSet::new(), false)
        };
        let form_certificates = if matches!(publication, WordPublication::Signing) {
            signing_owner_certificates(
                &self.owners,
                &locations,
                &matches,
                &old_sources,
                &new_sources,
            )
        } else if modern {
            modern_form_owner_certificates(
                &self.owners,
                &locations,
                &matches,
                &old_sources,
                &new_sources,
                &eligible_parts,
            )
        } else if forms {
            form_owner_certificates(
                &self.owners,
                &locations,
                &matches,
                &old_sources,
                &new_sources,
                &std::collections::HashSet::new(),
            )
        } else {
            std::collections::HashSet::new()
        };
        let preserve_snapshot = modern_snapshot
            || matches!(publication, WordPublication::Signing)
                && self
                    .inner
                    .stories()
                    .map_err(|error| rdocx_to_pyerr(py, error))?
                    == candidate
                        .stories()
                        .map_err(|error| rdocx_to_pyerr(py, error))?
                && self
                    .inner
                    .story_item_snapshots()
                    .map_err(|error| rdocx_to_pyerr(py, error))?
                    == candidate
                        .story_item_snapshots()
                        .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut retained = Vec::new();
        let mut births = Vec::new();
        for (index, address) in locations.iter().enumerate() {
            let location = &address.location;
            let old = matches[index].map(|before| (before, &self.owners[before]));
            let mut states = Vec::new();
            let mut descendant = false;
            if let (Some((before, _)), Some(selected)) = (old, selected_index) {
                let mut parent = self.owners[before].parent;
                while let Some(index) = parent {
                    if index == selected {
                        descendant = true;
                        break;
                    }
                    parent = self.owners[index].parent;
                }
            }
            for (slot, scope) in location.scopes().iter().enumerate() {
                let route_proved = old.is_some_and(|(before, owner)| {
                    if matches!(publication, WordPublication::AppendBody) {
                        return true;
                    }
                    if Some(before) == selected_index {
                        // A text-box paragraph is rewritten through its physical
                        // part. Its owner scope retires with the edit, so the
                        // handle that made the change cannot be reused.
                        if matches!(
                            &self.owners[before].location,
                            WordOwnerLocation::Paragraph(location)
                                if location.story().kind() == rdocx::StoryKind::TextBox
                        ) {
                            return false;
                        }
                        return true;
                    }
                    let mut root = before;
                    while let Some(parent) = self.owners[root].parent {
                        root = parent;
                    }
                    match &self.owners[root].location {
                        WordOwnerLocation::Section(_) => true,
                        WordOwnerLocation::Hyperlink(..) => matches!(
                            publication,
                            WordPublication::ParagraphAppend(_)
                                | WordPublication::HyperlinkRemove(_)
                        ),
                        WordOwnerLocation::Paragraph(location)
                        | WordOwnerLocation::Table(location) => match location.story().kind() {
                            rdocx::StoryKind::Body => self.owners[root].body_slot.is_some(),
                            rdocx::StoryKind::TextBox | rdocx::StoryKind::Comment => false,
                            rdocx::StoryKind::Header
                            | rdocx::StoryKind::Footer
                            | rdocx::StoryKind::Footnote
                            | rdocx::StoryKind::Endnote => true,
                            _ => false,
                        },
                        _ => {
                            let _ = owner;
                            false
                        }
                    }
                });
                let preserve = old
                    .is_some_and(|(before, _)| form_certificates.contains(&(before, index)))
                    || (route_proved
                        && !matches!(
                            publication,
                            WordPublication::Conservative
                                | WordPublication::FormValues
                                | WordPublication::ModernFormValues
                                | WordPublication::Signing
                        )
                        && !descendant
                        && !(matches!(publication, WordPublication::HyperlinkRemove(_))
                            && matches!(location, WordOwnerLocation::Paragraph(_))
                            && slot == 1)
                        && !(old.is_some_and(|(before, _)| Some(before) == selected_index)
                            && slot != 0
                            && !matches!(publication, WordPublication::RunText(_))
                            && (!matches!(
                                publication,
                                WordPublication::ParagraphText(_)
                                    | WordPublication::ParagraphAppend(_)
                            ) || slot == 1)));
                let state = if preserve {
                    old.map(|(_, owner)| owner.states()[slot].clone())
                } else {
                    None
                };
                if state.is_none() {
                    births.push(*scope);
                }
                states.push(state);
            }
            retained.push(states);
        }
        let surviving = retained
            .iter()
            .flatten()
            .filter_map(Option::as_ref)
            .map(RevisionState::generation)
            .collect::<std::collections::HashSet<_>>();
        let mut retired = self
            .owners
            .iter()
            .flat_map(WordOwner::states)
            .filter(|state| !surviving.contains(&state.generation()))
            .collect::<Vec<_>>();
        if !preserve_snapshot {
            retired.push(
                self.snapshot_scope
                    .as_ref()
                    .expect("active Word authority")
                    .clone(),
            );
            births.push(RevisionScope::Text);
        }
        // A run handle also carries the document epoch. Modern publication
        // keeps that epoch with the same local commit Signing uses. A proved
        // run then stays current. An unproved owner state still retires it.
        let revision = if matches!(publication, WordPublication::Conservative) {
            self.revisions.prepare_revision(
                Some(operation),
                &retired,
                &births,
                RevisionPreparation::Replacement,
            )
        } else if matches!(
            publication,
            WordPublication::ElementXml(_)
                | WordPublication::RunText(_)
                | WordPublication::Signing
                | WordPublication::ModernFormValues
        ) {
            self.revisions
                .prepare_local_scopes(operation, &retired, &births)
        } else {
            self.revisions.prepare_scopes(operation, &retired, &births)
        }
        .map_err(revision_to_pyerr)?;
        let mut born = 0;
        let mut states = Vec::new();
        for record in retained {
            for state in record {
                states.push(state.unwrap_or_else(|| {
                    let state = revision.born(born).expect("prepared owner birth");
                    born += 1;
                    state
                }));
            }
        }
        let snapshot_scope = if preserve_snapshot {
            self.snapshot_scope
                .as_ref()
                .expect("active Word authority")
                .clone()
        } else {
            revision.born(born).expect("prepared snapshot birth")
        };
        let owners = word_owners_with_states(locations, &states);
        let projections = projections.unwrap_or_else(|| WordIndexProjections::of(candidate));
        let indexes = WordOwnerIndexes::prepare(&owners, projections)?;
        Ok(PreparedWordRevision {
            revision,
            owners,
            indexes,
            snapshot_scope,
            pieces: piece_cache,
        })
    }

    pub(crate) fn commit_word_revision(&mut self, prepared: PreparedWordRevision) -> PyResult<()> {
        self.revisions
            .commit_scopes(prepared.revision)
            .map_err(revision_to_pyerr)?;
        self.owners = prepared.owners;
        self.indexes = prepared.indexes;
        self.snapshot_scope = Some(prepared.snapshot_scope);
        self.pending_pieces = Some(prepared.pieces.unwrap_or_default());
        Ok(())
    }

    pub(crate) fn install_inner(&mut self, candidate: rdocx::Document) {
        self.pieces = if self.snapshot_scope.is_some() {
            Some(self.pending_pieces.take().unwrap_or_default())
        } else {
            self.pending_pieces = None;
            None
        };
        self.inner = candidate;
    }

    pub(crate) fn publish_owner_candidate(
        &mut self,
        py: Python<'_>,
        candidate: rdocx::Document,
        operation: &'static str,
        publication: WordPublication,
    ) -> PyResult<()> {
        if self
            .inner
            .saves_as(&candidate)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        {
            return Ok(());
        }
        let prepared = self.prepare_word_revision(py, &candidate, operation, publication)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    pub(crate) fn local_cell_route(
        &self,
        state: &RevisionState,
    ) -> Option<(usize, usize, usize, usize)> {
        let (slot, row, cell) = self.direct_body_cell_slot(state)?;
        let (_, owner) = self.indexed_owner(state)?;
        let parent = self.owners.get(owner.parent?)?;
        Some((slot, parent.projection_ordinal?, row, cell))
    }

    pub(crate) fn try_local_cell_paragraph_text(
        &mut self,
        py: Python<'_>,
        location: &rdocx::ContentLocation,
        text: &str,
    ) -> PyResult<bool> {
        if location.index_path().len() != 1 {
            return Ok(false);
        }
        let Some(index) = self.indexes.find(
            &self.owners,
            &WordOwnerLocation::Paragraph(location.clone()),
        ) else {
            return Ok(false);
        };
        let Some(parent) = self.owners[index].parent else {
            return Ok(false);
        };
        let Some((slot, table, row, cell)) = self.local_cell_route(&self.owners[parent].owner)
        else {
            return Ok(false);
        };
        let Some(paragraphs) = self.indexes.cell_paragraphs.get(&(table, row, cell)) else {
            return Ok(false);
        };
        let Some(position) = paragraphs
            .iter()
            .position(|candidate| same_content_owner(candidate, location))
        else {
            return Ok(false);
        };
        let ordinal = paragraphs[..position]
            .iter()
            .filter(|location| location.index_path().len() == 1)
            .count();
        if self.try_local_plain_cell_edit(
            py,
            slot,
            table,
            row,
            cell,
            "Paragraph.text",
            Some(WordPublication::ParagraphText(location.clone())),
            |cell| {
                cell.paragraph_mut(ordinal)
                    .ok_or_else(|| rdocx::Error::Other("paragraph index out of range".into()))?
                    .set_text(text)
            },
        )? {
            return Ok(true);
        }
        let Some(candidate) = self
            .inner
            .direct_body_table_cell_candidate(slot, row, cell, |cell| {
                cell.paragraph_mut(ordinal)
                    .ok_or_else(|| rdocx::Error::Other("paragraph index out of range".into()))?
                    .set_text(text)
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?
        else {
            return Ok(false);
        };
        self.apply_local_cell_edit(
            py,
            slot,
            table,
            row,
            cell,
            candidate,
            "Paragraph.text",
            Some(WordPublication::ParagraphText(location.clone())),
        )
    }

    /// O(1) single-cell edit path for plain direct-body table cells.
    ///
    /// Checks all table, cell, and owner preconditions before invoking `edit`,
    /// so returning `Ok(false)` guarantees `edit` was not called.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn try_local_plain_cell_edit(
        &mut self,
        py: Python<'_>,
        body_slot: usize,
        table_ordinal: usize,
        row: usize,
        cell: usize,
        operation: &'static str,
        publication: Option<WordPublication>,
        edit: impl FnOnce(&mut rdocx::Cell<'_>) -> rdocx::Result<()>,
    ) -> PyResult<bool> {
        #[cfg(test)]
        if FX283_REFUSE_LOCAL_COMMIT.get() {
            return Ok(false);
        }
        if !self
            .inner
            .is_plain_direct_body_table_cell(body_slot, row, cell)
        {
            return Ok(false);
        }
        let Some(pieces) = &self.pieces else {
            return Ok(false);
        };
        if pieces.context.as_ref() != Some(&self.inner.body_item_context())
            || pieces.blocks.len() != self.inner.body_children().len()
        {
            return Ok(false);
        }
        let Some(piece) = pieces.blocks.get(body_slot) else {
            return Ok(false);
        };
        if !aligned_block(piece, &self.inner.body_children()[body_slot]) {
            return Ok(false);
        }
        let Some(before) = &piece.owners else {
            return Ok(false);
        };
        if !before.local_table_membership
            || before.text_boxes != 0
            || !before.facts.links.is_empty()
            || !before
                .cell_paragraphs
                .as_ref()
                .is_some_and(|(_, complete)| *complete)
        {
            return Ok(false);
        }
        let Some(table_location) = self
            .indexes
            .body_tables
            .get(table_ordinal)
            .and_then(Option::as_ref)
            .cloned()
        else {
            return Ok(false);
        };
        if table_location.index_path().len() != 1 {
            return Ok(false);
        }
        let Some(table_index) = self.indexes.find(
            &self.owners,
            &WordOwnerLocation::Table(table_location.clone()),
        ) else {
            return Ok(false);
        };
        if self.owners[table_index].body_slot != Some(body_slot) {
            return Ok(false);
        }
        let Some(cell_indices) = self.indexes.cells_by_parent.get(&table_index) else {
            return Ok(false);
        };
        let Some(first_cell) = cell_indices.first() else {
            return Ok(false);
        };
        let WordOwnerLocation::Cell {
            story: first_story, ..
        } = &self.owners[*first_cell].location
        else {
            return Ok(false);
        };
        let first_story_index = first_story.owner_index();
        let Some(selected) = cell_indices.iter().copied().find(|index| {
            matches!(
                &self.owners[*index].location,
                WordOwnerLocation::Cell { row: r, cell: c, .. } if *r == row && *c == cell
            )
        }) else {
            return Ok(false);
        };
        let WordOwnerLocation::Cell {
            story: selected_story,
            ..
        } = &self.owners[selected].location
        else {
            return Ok(false);
        };
        let selected_story_index = selected_story.owner_index();
        let Some(local_story_index) = selected_story_index.checked_sub(first_story_index) else {
            return Ok(false);
        };
        if before
            .facts
            .cells
            .get(local_story_index)
            .is_none_or(|(_, r, c, _)| *r != row || *c != cell)
        {
            return Ok(false);
        }
        let target_paragraph_owner = match &publication {
            None => None,
            Some(WordPublication::CellText(table, r, c))
                if same_content_owner(table, &table_location) && *r == row && *c == cell =>
            {
                None
            }
            Some(WordPublication::ParagraphText(location)) if location.index_path().len() == 1 => {
                let Some(index) = self.indexes.find(
                    &self.owners,
                    &WordOwnerLocation::Paragraph(location.clone()),
                ) else {
                    return Ok(false);
                };
                if self.owners[index].parent != Some(selected)
                    || !self
                        .indexes
                        .cell_paragraphs
                        .get(&(table_ordinal, row, cell))
                        .is_some_and(|paragraphs| {
                            paragraphs
                                .iter()
                                .any(|current| same_content_owner(current, location))
                        })
                {
                    return Ok(false);
                }
                Some(index)
            }
            _ => return Ok(false),
        };
        let old_para_indices = self
            .indexes
            .paragraphs_by_parent
            .get(&selected)
            .cloned()
            .unwrap_or_default();
        if old_para_indices.is_empty() {
            return Ok(false);
        }
        // Only plain cells where every paragraph stays in the cell qualify.
        // Now invoke `edit` exactly once on a clone of only this single cell.
        let Some(candidate) = self
            .inner
            .direct_body_plain_cell_candidate(body_slot, row, cell, edit)
            .map_err(|error| rdocx_to_pyerr(py, error))?
        else {
            return Ok(false);
        };
        let retire = publication.is_some();
        let is_paragraph_text = matches!(publication, Some(WordPublication::ParagraphText(_)));
        // Check if shrinking runs or changing paragraph count requires the full fallback.
        let needs_table_fallback = candidate.paragraphs.len() != old_para_indices.len()
            || old_para_indices
                .iter()
                .enumerate()
                .any(|(ordinal, &p_idx)| {
                    let old_runs = self.indexes.runs_by_parent.get(&p_idx).map_or(0, Vec::len);
                    let new_runs = candidate.paragraphs[ordinal].1.len();
                    if !retire {
                        old_runs != new_runs
                    } else {
                        old_runs > new_runs
                    }
                });
        if needs_table_fallback {
            // `edit` already ran once on `candidate.tc`; assemble the table
            // from `candidate.tc` and delegate without re-invoking `edit`.
            let Some(rdocx_oxml::BodyContent::Table(source_table)) =
                self.inner.body_children().get(body_slot).map(AsRef::as_ref)
            else {
                return Ok(false);
            };
            let mut full_table = (**source_table).clone();
            full_table.rows[row].cells[cell] = candidate.tc;
            return self.apply_local_cell_edit(
                py,
                body_slot,
                table_ordinal,
                row,
                cell,
                full_table,
                operation,
                publication,
            );
        }

        let new_story = self
            .inner
            .table_cell_story_id(selected_story_index, candidate.fingerprint);
        let local_new_story = self
            .inner
            .table_cell_story_id(local_story_index, candidate.fingerprint);
        let new_base = usize::from(candidate.has_tc_pr);
        let path_shifted = candidate.had_tc_pr != candidate.has_tc_pr;

        let fail = |_| {
            pyo3::exceptions::PyMemoryError::new_err("local cell publication allocation failed")
        };

        if !retire {
            // Property-only edit: zero scope births/retirements, zero table clone.
            if let WordOwnerLocation::Cell { story, .. } = &mut self.owners[selected].location {
                *story = new_story.clone();
            }
            let mut new_cell_para_locs = Vec::with_capacity(old_para_indices.len());
            for (ordinal, &p_idx) in old_para_indices.iter().enumerate() {
                let new_p_loc = rdocx::ContentLocation::new(
                    new_story.clone(),
                    rdocx::StoryItemKind::Paragraph,
                    vec![new_base + ordinal],
                );
                new_cell_para_locs.push(new_p_loc.clone());
                if path_shifted {
                    let old_hash = self.owners[p_idx].location.route_hash();
                    self.owners[p_idx].location = WordOwnerLocation::Paragraph(new_p_loc.clone());
                    let new_hash = self.owners[p_idx].location.route_hash();
                    move_route_index(&mut self.indexes.by_route, old_hash, new_hash, p_idx);
                } else {
                    self.owners[p_idx].location = WordOwnerLocation::Paragraph(new_p_loc.clone());
                }
                if let Some(run_indices) = self.indexes.runs_by_parent.get(&p_idx).cloned() {
                    for r_idx in run_indices {
                        let old_hash =
                            path_shifted.then(|| self.owners[r_idx].location.route_hash());
                        if let WordOwnerLocation::Run(ref mut loc, _) = self.owners[r_idx].location
                        {
                            *loc = new_p_loc.clone();
                        }
                        if let Some(old_hash) = old_hash {
                            let new_hash = self.owners[r_idx].location.route_hash();
                            move_route_index(&mut self.indexes.by_route, old_hash, new_hash, r_idx);
                        }
                    }
                }
            }
            self.indexes
                .cell_paragraphs
                .insert((table_ordinal, row, cell), new_cell_para_locs);
            let piece = std::sync::Arc::make_mut(
                &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
            );
            piece.block = std::sync::Arc::new(rdocx_oxml::BodyContent::RawXml(Box::default()));
            self.inner
                .commit_direct_body_table_cell(body_slot, row, cell, candidate.tc);
            piece.block = std::sync::Arc::clone(&self.inner.body_children()[body_slot]);
            if let Some(owners) = piece.owners.as_mut() {
                update_piece_cell_metadata(
                    owners,
                    row,
                    cell,
                    local_story_index,
                    &local_new_story,
                    new_base,
                    None,
                );
            }
            return Ok(true);
        }

        // CellText or ParagraphText: retire & rebirth only the selected cell / paragraph scopes.
        let mut retired = Vec::new();
        let mut births = Vec::new();
        let mut newborn_runs = 0usize;

        if !is_paragraph_text {
            // CellText: keep selected slot 0 (owner), rotate slot 1.. (content, properties).
            let cell_states = self.owners[selected].states();
            for (slot, scope) in self.owners[selected].location.scopes().iter().enumerate() {
                if slot != 0 {
                    retired.push(cell_states[slot].clone());
                    births.push(*scope);
                }
            }
        }
        let mut per_para_old_runs = Vec::with_capacity(old_para_indices.len());
        for (ordinal, &p_idx) in old_para_indices.iter().enumerate() {
            let old_runs = self
                .indexes
                .runs_by_parent
                .get(&p_idx)
                .cloned()
                .unwrap_or_default();
            let new_run_count = candidate.paragraphs[ordinal].1.len();
            newborn_runs += new_run_count - old_runs.len();
            let rotate_all_para = !is_paragraph_text;
            let rotate_para_content = is_paragraph_text && target_paragraph_owner == Some(p_idx);
            if rotate_all_para {
                let p_states = self.owners[p_idx].states();
                for (slot, scope) in self.owners[p_idx].location.scopes().iter().enumerate() {
                    retired.push(p_states[slot].clone());
                    births.push(*scope);
                }
            } else if rotate_para_content {
                let p_states = self.owners[p_idx].states();
                retired.push(p_states[1].clone());
                births.push(self.owners[p_idx].location.scopes()[1]);
            }
            if rotate_all_para || rotate_para_content {
                for &r_idx in &old_runs {
                    for st in self.owners[r_idx].states() {
                        retired.push(st);
                    }
                }
                for _ in 0..new_run_count {
                    births.extend_from_slice(&[RevisionScope::Owner, RevisionScope::Text]);
                }
            }
            per_para_old_runs.push(old_runs);
        }
        retired.push(
            self.snapshot_scope
                .as_ref()
                .expect("active authority")
                .clone(),
        );
        births.push(RevisionScope::Text);

        self.owners.try_reserve(newborn_runs).map_err(fail)?;
        self.indexes
            .by_generation
            .try_reserve(newborn_runs)
            .map_err(fail)?;
        self.indexes
            .by_route
            .try_reserve(newborn_runs + old_para_indices.len())
            .map_err(fail)?;
        let revision = self
            .revisions
            .prepare_scopes(operation, &retired, &births)
            .map_err(revision_to_pyerr)?;
        let born_states = (0..births.len())
            .map(|i| revision.born(i).expect("prepared owner birth"))
            .collect::<Vec<_>>();
        self.revisions
            .commit_scopes(revision)
            .map_err(revision_to_pyerr)?;

        let mut born_iter = born_states.into_iter();
        if let WordOwnerLocation::Cell { story, .. } = &mut self.owners[selected].location {
            *story = new_story.clone();
        }
        if !is_paragraph_text {
            let cell_owner = &mut self.owners[selected];
            for st in [
                &mut cell_owner.content,
                &mut cell_owner.properties,
                &mut cell_owner.grid,
            ]
            .into_iter()
            .flatten()
            {
                *st = born_iter.next().expect("born cell state");
            }
        }
        let mut new_cell_para_locs = Vec::with_capacity(old_para_indices.len());
        let mut inserted_so_far = 0usize;
        for (ordinal, (&orig_p_idx, old_runs)) in
            old_para_indices.iter().zip(per_para_old_runs).enumerate()
        {
            let p_idx = orig_p_idx + inserted_so_far;
            let (ref new_text, ref new_run_paths) = candidate.paragraphs[ordinal];
            let new_p_loc = rdocx::ContentLocation::new(
                new_story.clone(),
                rdocx::StoryItemKind::Paragraph,
                vec![new_base + ordinal],
            );
            new_cell_para_locs.push(new_p_loc.clone());
            let old_p_hash = self.owners[p_idx].location.route_hash();
            self.owners[p_idx].location = WordOwnerLocation::Paragraph(new_p_loc.clone());
            self.owners[p_idx].read_facts = WordReadFacts::Paragraph(new_text.clone());
            if path_shifted {
                let new_p_hash = self.owners[p_idx].location.route_hash();
                move_route_index(&mut self.indexes.by_route, old_p_hash, new_p_hash, p_idx);
            }
            let rotate_all_para = !is_paragraph_text;
            let rotate_para_content =
                is_paragraph_text && target_paragraph_owner == Some(orig_p_idx);
            if rotate_all_para {
                self.indexes
                    .by_generation
                    .remove(&self.owners[p_idx].owner.generation());
                self.owners[p_idx].owner = born_iter.next().expect("born p owner");
                self.indexes
                    .by_generation
                    .insert(self.owners[p_idx].owner.generation(), p_idx);
                let p_owner = &mut self.owners[p_idx];
                for st in [
                    &mut p_owner.content,
                    &mut p_owner.properties,
                    &mut p_owner.grid,
                ]
                .into_iter()
                .flatten()
                {
                    *st = born_iter.next().expect("born p scope");
                }
            } else if rotate_para_content {
                *self.owners[p_idx].content.as_mut().expect("p content") =
                    born_iter.next().expect("born p content");
            }

            if rotate_all_para || rotate_para_content {
                let mut extra_runs = Vec::new();
                for (r_pos, run_path) in new_run_paths.iter().enumerate() {
                    let run_loc = WordOwnerLocation::Run(new_p_loc.clone(), run_path.clone());
                    let new_owner_state = born_iter.next().expect("born run owner state");
                    let new_content_state = born_iter.next().expect("born run content state");
                    if let Some(&orig_r_idx) = old_runs.get(r_pos) {
                        let r_idx = orig_r_idx + inserted_so_far;
                        self.indexes
                            .by_generation
                            .remove(&self.owners[r_idx].owner.generation());
                        let old_r_hash = self.owners[r_idx].location.route_hash();
                        self.owners[r_idx].location = run_loc;
                        self.owners[r_idx].owner = new_owner_state;
                        self.owners[r_idx].content = Some(new_content_state);
                        let new_r_hash = self.owners[r_idx].location.route_hash();
                        if old_r_hash != new_r_hash {
                            move_route_index(
                                &mut self.indexes.by_route,
                                old_r_hash,
                                new_r_hash,
                                r_idx,
                            );
                        }
                        self.indexes
                            .by_generation
                            .insert(self.owners[r_idx].owner.generation(), r_idx);
                    } else {
                        extra_runs.push(WordOwner {
                            location: run_loc,
                            parent: Some(p_idx),
                            body_slot: None,
                            projection_ordinal: None,
                            read_facts: WordReadFacts::None,
                            owner: new_owner_state,
                            content: Some(new_content_state),
                            properties: None,
                            grid: None,
                        });
                    }
                }
                if !extra_runs.is_empty() {
                    let insert_at = old_runs
                        .last()
                        .map_or(p_idx + 1, |&last| last + inserted_so_far + 1);
                    let added = extra_runs.len();
                    self.insert_owners_preserving_indexes(insert_at, extra_runs);
                    inserted_so_far += added;
                }
            } else {
                // Sibling paragraph under ParagraphText: only update StoryId.fingerprint.
                for orig_r_idx in old_runs {
                    let r_idx = orig_r_idx + inserted_so_far;
                    let old_hash = path_shifted.then(|| self.owners[r_idx].location.route_hash());
                    if let WordOwnerLocation::Run(ref mut loc, _) = self.owners[r_idx].location {
                        *loc = new_p_loc.clone();
                    }
                    if let Some(old_hash) = old_hash {
                        let new_hash = self.owners[r_idx].location.route_hash();
                        move_route_index(&mut self.indexes.by_route, old_hash, new_hash, r_idx);
                    }
                }
            }
        }
        self.snapshot_scope = Some(born_iter.next().expect("born snapshot"));
        debug_assert!(born_iter.next().is_none());
        self.indexes
            .cell_paragraphs
            .insert((table_ordinal, row, cell), new_cell_para_locs);

        let piece = std::sync::Arc::make_mut(
            &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
        );
        piece.block = std::sync::Arc::new(rdocx_oxml::BodyContent::RawXml(Box::default()));
        self.inner
            .commit_direct_body_table_cell(body_slot, row, cell, candidate.tc);
        piece.block = std::sync::Arc::clone(&self.inner.body_children()[body_slot]);
        if let Some(owners) = piece.owners.as_mut() {
            update_piece_cell_metadata(
                owners,
                row,
                cell,
                local_story_index,
                &local_new_story,
                new_base,
                Some(&candidate.paragraphs),
            );
        }
        #[cfg(debug_assertions)]
        self.assert_word_inventory_rebuilds();
        Ok(true)
    }

    /// Insert `new_owners` into `self.owners` at `insert_at` while shifting all
    /// owner indices `>= insert_at` in `self.owners` and `self.indexes` in O(tail).
    fn insert_owners_preserving_indexes(&mut self, insert_at: usize, new_owners: Vec<WordOwner>) {
        let count = new_owners.len();
        if count == 0 {
            return;
        }
        let old_len = self.owners.len();
        debug_assert!(insert_at <= old_len);
        for old_parent in (insert_at..old_len).rev() {
            let new_parent = old_parent + count;
            for map in [
                &mut self.indexes.paragraphs_by_parent,
                &mut self.indexes.tables_by_parent,
                &mut self.indexes.cells_by_parent,
                &mut self.indexes.runs_by_parent,
            ] {
                if let Some(children) = map.remove(&old_parent) {
                    map.insert(new_parent, children);
                }
            }
        }
        self.owners.splice(insert_at..insert_at, new_owners);
        for new_idx in (insert_at + count..self.owners.len()).rev() {
            let old_idx = new_idx - count;
            let (gen_id, route_hash, body_slot, is_para, parent, kind) = {
                let owner = &mut self.owners[new_idx];
                if let Some(parent) = owner.parent.as_mut()
                    && *parent >= insert_at
                {
                    *parent += count;
                }
                let kind = match owner.location {
                    WordOwnerLocation::Paragraph(_) => 0u8,
                    WordOwnerLocation::Table(_) => 1u8,
                    WordOwnerLocation::Cell { .. } => 2u8,
                    WordOwnerLocation::Run(..) => 3u8,
                    WordOwnerLocation::Section(_) | WordOwnerLocation::Hyperlink(..) => 4u8,
                };
                (
                    owner.owner.generation(),
                    owner.location.route_hash(),
                    owner.body_slot,
                    kind == 0,
                    owner.parent,
                    kind,
                )
            };
            self.indexes.by_generation.insert(gen_id, new_idx);
            if let Some(bucket) = self.indexes.by_route.get_mut(&route_hash) {
                for entry in bucket.iter_mut() {
                    if *entry == old_idx {
                        *entry = new_idx;
                        break;
                    }
                }
            }
            if is_para && let Some(slot) = body_slot {
                self.indexes.direct_body_paragraphs.insert(slot, new_idx);
            }
            if let Some(parent_idx) = parent {
                let map = match kind {
                    0 => Some(&mut self.indexes.paragraphs_by_parent),
                    1 => Some(&mut self.indexes.tables_by_parent),
                    2 => Some(&mut self.indexes.cells_by_parent),
                    3 => Some(&mut self.indexes.runs_by_parent),
                    _ => None,
                };
                if let Some(children) = map.and_then(|map| map.get_mut(&parent_idx)) {
                    for entry in children.iter_mut() {
                        if *entry == old_idx {
                            *entry = new_idx;
                            break;
                        }
                    }
                }
            }
        }
        for idx in insert_at..insert_at + count {
            let owner = &self.owners[idx];
            self.indexes
                .by_generation
                .insert(owner.owner.generation(), idx);
            self.indexes
                .by_route
                .entry(owner.location.route_hash())
                .or_default()
                .push(idx);
            if let WordOwnerLocation::Paragraph(_) = owner.location
                && let Some(slot) = owner.body_slot
            {
                self.indexes.direct_body_paragraphs.insert(slot, idx);
            }
            if let Some(parent_idx) = owner.parent {
                let map = match owner.location {
                    WordOwnerLocation::Paragraph(_) => Some(&mut self.indexes.paragraphs_by_parent),
                    WordOwnerLocation::Table(_) => Some(&mut self.indexes.tables_by_parent),
                    WordOwnerLocation::Cell { .. } => Some(&mut self.indexes.cells_by_parent),
                    WordOwnerLocation::Run(..) => Some(&mut self.indexes.runs_by_parent),
                    WordOwnerLocation::Section(_) | WordOwnerLocation::Hyperlink(..) => None,
                };
                if let Some(map) = map {
                    let children = map.entry(parent_idx).or_default();
                    let pos = children.partition_point(|&existing| existing < idx);
                    children.insert(pos, idx);
                }
            }
        }
    }

    /// O(1) plain run append on a direct-body paragraph without cloning the document.
    pub(crate) fn try_local_plain_paragraph_add_run(
        &mut self,
        slf: &Py<Self>,
        py: Python<'_>,
        owner_state: &RevisionState,
        para_segments: &smallvec::SmallVec<[PathSeg; 5]>,
        text: &str,
        furniture_scope: Option<&RevisionState>,
    ) -> PyResult<Option<Py<crate::run::PyRun>>> {
        let Some(&para_idx) = self.indexes.by_generation.get(&owner_state.generation()) else {
            return Ok(None);
        };
        let Some(body_slot) = self.owners[para_idx].body_slot else {
            return Ok(None);
        };
        let WordOwnerLocation::Paragraph(para_loc) = &self.owners[para_idx].location else {
            return Ok(None);
        };
        if para_loc.story().kind() != rdocx::StoryKind::Body || para_loc.index_path().len() != 1 {
            return Ok(None);
        }
        if !self
            .inner
            .can_plain_direct_body_paragraph_append_run(body_slot)
        {
            return Ok(None);
        }
        let Some(pieces) = &self.pieces else {
            return Ok(None);
        };
        if pieces.context.as_ref() != Some(&self.inner.body_item_context())
            || pieces.blocks.len() != self.inner.body_children().len()
            || !pieces.parts.iter().all(|part| {
                !matches!(
                    part.kind,
                    rdocx::StoryKind::Comment | rdocx::StoryKind::TextBox
                )
            })
        {
            return Ok(None);
        }
        // Check that no block introduces TextBox or non-direct body roots whose
        // scopes would be retired by ParagraphAppend.
        if pieces.blocks.iter().any(|block| {
            block
                .owners
                .as_ref()
                .is_none_or(|o| o.text_boxes != 0 || o.body_items != 1)
        }) {
            return Ok(None);
        }
        let Some(piece) = pieces.blocks.get(body_slot) else {
            return Ok(None);
        };
        if !aligned_block(piece, &self.inner.body_children()[body_slot]) {
            return Ok(None);
        }
        oxml_core::xml::reject_non_xml_characters("run text", text)
            .map_err(|error| rdocx_to_pyerr(py, rdocx::Error::from(error)))?;

        let old_runs = self
            .indexes
            .runs_by_parent
            .get(&para_idx)
            .cloned()
            .unwrap_or_default();
        let new_run_index = old_runs.len();
        let new_run_path = rdocx::AcceptedRunPath::direct(new_run_index);
        let para_loc = para_loc.clone();

        // Scope retirement matches `WordPublication::ParagraphAppend`:
        // - paragraph slot 0 (owner) and slot 2 (properties) kept; slot 1 (content) rotated
        // - all existing runs of this paragraph retired and reborn
        // - 1 new run born
        // - snapshot_scope rotated
        let mut retired = Vec::with_capacity(2 + old_runs.len() * 2);
        let mut births = Vec::with_capacity(4 + old_runs.len() * 2);
        retired.push(
            self.owners[para_idx]
                .content
                .as_ref()
                .expect("paragraph content scope")
                .clone(),
        );
        births.push(self.owners[para_idx].location.scopes()[1]);
        for &r_idx in &old_runs {
            retired.extend(self.owners[r_idx].states());
            births.extend_from_slice(&[RevisionScope::Owner, RevisionScope::Text]);
        }
        births.extend_from_slice(&[RevisionScope::Owner, RevisionScope::Text]); // newly appended run
        retired.push(
            self.snapshot_scope
                .as_ref()
                .expect("active authority")
                .clone(),
        );
        births.push(RevisionScope::Text);

        let fail =
            |_| pyo3::exceptions::PyMemoryError::new_err("local run append allocation failed");
        self.owners.try_reserve(1).map_err(fail)?;
        self.indexes.by_generation.try_reserve(1).map_err(fail)?;
        self.indexes.by_route.try_reserve(1).map_err(fail)?;

        let revision = self
            .revisions
            .prepare_scopes("Paragraph.add_run", &retired, &births)
            .map_err(revision_to_pyerr)?;
        let born_states = (0..births.len())
            .map(|i| revision.born(i).expect("prepared run append birth"))
            .collect::<Vec<_>>();
        let new_para_content_state = born_states[0].clone();
        let new_run_owner_state = born_states[1 + old_runs.len() * 2].clone();

        let mut segments = para_segments.clone();
        segments.push(PathSeg::Run(new_run_index));
        let mut states = vec![
            self.removal_scope
                .as_ref()
                .expect("active removal scope")
                .clone(),
            new_run_owner_state.clone(),
            revision.document_scope(),
        ];
        if let Some(scope) = furniture_scope {
            states.push(scope.clone());
        }
        states.push(self.owners[para_idx].owner.clone());
        states.push(new_para_content_state);
        let mut path = self
            .revisions
            .capture_scopes(segments, &states)
            .map_err(revision_to_pyerr)?;
        path.revision = revision.committed_serial();
        let py_run = Py::new(
            py,
            crate::run::PyRun::new(slf.clone_ref(py), path, new_run_path.clone(), None)
                .with_owner_state(new_run_owner_state.clone(), furniture_scope.cloned()),
        )?;

        self.revisions
            .commit_scopes(revision)
            .map_err(revision_to_pyerr)?;

        let piece = std::sync::Arc::make_mut(
            &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
        );
        piece.block = std::sync::Arc::new(rdocx_oxml::BodyContent::RawXml(Box::default()));
        let (actual_run_index, actual_run_path, new_text) = self
            .inner
            .commit_direct_body_paragraph_append_run(body_slot, text)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        debug_assert_eq!(actual_run_index, new_run_index);
        debug_assert_eq!(actual_run_path, new_run_path);
        piece.block = std::sync::Arc::clone(&self.inner.body_children()[body_slot]);
        if let Some(owners) = piece.owners.as_mut()
            && let Some((_, piece_text, piece_runs)) = owners.facts.paragraphs.first_mut()
        {
            *piece_text = new_text.clone();
            piece_runs.push(actual_run_path.clone());
        }

        let mut born_iter = born_states.into_iter();
        *self.owners[para_idx].content.as_mut().expect("p content") =
            born_iter.next().expect("born p content");
        self.owners[para_idx].read_facts = WordReadFacts::Paragraph(new_text);

        for &r_idx in &old_runs {
            self.indexes
                .by_generation
                .remove(&self.owners[r_idx].owner.generation());
            let next_owner = born_iter.next().expect("born existing run owner");
            let next_content = born_iter.next().expect("born existing run content");
            self.indexes
                .by_generation
                .insert(next_owner.generation(), r_idx);
            self.owners[r_idx].owner = next_owner;
            self.owners[r_idx].content = Some(next_content);
        }
        let appended_owner = born_iter.next().expect("born appended run owner");
        let appended_content = born_iter.next().expect("born appended run content");
        let appended_loc = WordOwnerLocation::Run(para_loc, actual_run_path);
        let appended_record = WordOwner {
            location: appended_loc,
            parent: Some(para_idx),
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
            owner: appended_owner,
            content: Some(appended_content),
            properties: None,
            grid: None,
        };
        let insert_at = old_runs.last().map_or(para_idx + 1, |&last| last + 1);
        self.insert_owners_preserving_indexes(insert_at, vec![appended_record]);
        self.snapshot_scope = Some(born_iter.next().expect("born snapshot"));
        debug_assert!(born_iter.next().is_none());
        #[cfg(debug_assertions)]
        self.assert_word_inventory_rebuilds();

        Ok(Some(py_run))
    }

    /// Apply a paragraph or run property mutation while keeping `self.pieces`
    /// aligned (and editing the `Arc<BodyContent>` in place without copying the
    /// enclosing table) so subsequent cell edits stay on the O(1) path.
    pub(crate) fn edit_paragraph_properties_aligned<F>(
        &mut self,
        location: &ParagraphLocation,
        edit: F,
    ) -> rdocx::Result<()>
    where
        F: FnOnce(&mut rdocx::Paragraph<'_>) -> rdocx::Result<()>,
    {
        match location {
            ParagraphLocation::Body(para_idx) => {
                if let Some(body_slot) = self.inner.content_index_of_paragraph(*para_idx)
                    && let Some(pieces) = self.pieces.as_mut()
                    && pieces.blocks.len() == self.inner.body_children().len()
                    && aligned_block(
                        &pieces.blocks[body_slot],
                        &self.inner.body_children()[body_slot],
                    )
                {
                    let piece = std::sync::Arc::make_mut(&mut pieces.blocks[body_slot]);
                    let saved = std::mem::replace(
                        &mut piece.block,
                        std::sync::Arc::new(rdocx_oxml::BodyContent::RawXml(Box::default())),
                    );
                    let result = location.edit(&mut self.inner, edit);
                    if result.is_ok() {
                        piece.block = std::sync::Arc::clone(&self.inner.body_children()[body_slot]);
                    } else {
                        piece.block = saved;
                    }
                    return result;
                }
                location.edit(&mut self.inner, edit)
            }
            ParagraphLocation::Cell {
                table: table_ordinal,
                row,
                cell,
                ..
            } => {
                let can_align =
                    self.inner
                        .content_index_of_table(*table_ordinal)
                        .filter(|&body_slot| {
                            self.inner
                                .is_plain_direct_body_table_cell(body_slot, *row, *cell)
                                && self.pieces.as_ref().is_some_and(|pieces| {
                                    pieces.blocks.len() == self.inner.body_children().len()
                                        && aligned_block(
                                            &pieces.blocks[body_slot],
                                            &self.inner.body_children()[body_slot],
                                        )
                                        && pieces.blocks[body_slot].owners.is_some()
                                })
                        });
                let Some(body_slot) = can_align else {
                    return location.edit(&mut self.inner, edit);
                };
                // Detach piece.block so Arc::make_mut inside location.edit mutates
                // the table in place with zero whole-table clone.
                let saved = {
                    let piece = std::sync::Arc::make_mut(
                        &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
                    );
                    std::mem::replace(
                        &mut piece.block,
                        std::sync::Arc::new(rdocx_oxml::BodyContent::RawXml(Box::default())),
                    )
                };
                let result = location.edit(&mut self.inner, edit);
                if result.is_err() {
                    let piece = std::sync::Arc::make_mut(
                        &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
                    );
                    piece.block = saved;
                    return result;
                }
                if let Ok(Some((fingerprint, has_tc_pr))) = self
                    .inner
                    .plain_direct_body_cell_fingerprint(body_slot, *row, *cell)
                    && self.refresh_plain_cell_fingerprint(
                        body_slot,
                        *table_ordinal,
                        *row,
                        *cell,
                        fingerprint,
                        has_tc_pr,
                    )
                {
                    let piece = std::sync::Arc::make_mut(
                        &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
                    );
                    piece.block = std::sync::Arc::clone(&self.inner.body_children()[body_slot]);
                } else {
                    // Cell became non-plain (e.g. an exotic property); leave
                    // piece.block pointing to `saved` so aligned_block falls back.
                    let piece = std::sync::Arc::make_mut(
                        &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
                    );
                    piece.block = saved;
                }
                Ok(())
            }
            ParagraphLocation::Related(_) => location.edit(&mut self.inner, edit),
        }
    }

    /// Update only the `StoryId` fingerprint of one plain cell across owners,
    /// indexes, and `self.pieces` after a paragraph or run property mutation.
    fn refresh_plain_cell_fingerprint(
        &mut self,
        body_slot: usize,
        table_ordinal: usize,
        row: usize,
        cell: usize,
        fingerprint: u64,
        has_tc_pr: bool,
    ) -> bool {
        let Some(table_location) = self
            .indexes
            .body_tables
            .get(table_ordinal)
            .and_then(Option::as_ref)
            .cloned()
        else {
            return false;
        };
        let Some(table_index) = self
            .indexes
            .find(&self.owners, &WordOwnerLocation::Table(table_location))
        else {
            return false;
        };
        if self.owners[table_index].body_slot != Some(body_slot) {
            return false;
        }
        let Some(cell_indices) = self.indexes.cells_by_parent.get(&table_index) else {
            return false;
        };
        let Some(first_cell) = cell_indices.first() else {
            return false;
        };
        let WordOwnerLocation::Cell {
            story: first_story, ..
        } = &self.owners[*first_cell].location
        else {
            return false;
        };
        let first_story_index = first_story.owner_index();
        let Some(selected) = cell_indices.iter().copied().find(|index| {
            matches!(
                &self.owners[*index].location,
                WordOwnerLocation::Cell { row: r, cell: c, .. } if *r == row && *c == cell
            )
        }) else {
            return false;
        };
        let WordOwnerLocation::Cell {
            story: selected_story,
            ..
        } = &self.owners[selected].location
        else {
            return false;
        };
        let selected_story_index = selected_story.owner_index();
        let Some(local_story_index) = selected_story_index.checked_sub(first_story_index) else {
            return false;
        };
        let new_story = self
            .inner
            .table_cell_story_id(selected_story_index, fingerprint);
        let local_new_story = self
            .inner
            .table_cell_story_id(local_story_index, fingerprint);
        let new_base = usize::from(has_tc_pr);

        if let WordOwnerLocation::Cell { story, .. } = &mut self.owners[selected].location {
            *story = new_story.clone();
        }
        let para_indices = self
            .indexes
            .paragraphs_by_parent
            .get(&selected)
            .cloned()
            .unwrap_or_default();
        let mut new_cell_para_locs = Vec::with_capacity(para_indices.len());
        for (ordinal, p_idx) in para_indices.into_iter().enumerate() {
            let new_p_loc = rdocx::ContentLocation::new(
                new_story.clone(),
                rdocx::StoryItemKind::Paragraph,
                vec![new_base + ordinal],
            );
            new_cell_para_locs.push(new_p_loc.clone());
            self.owners[p_idx].location = WordOwnerLocation::Paragraph(new_p_loc.clone());
            if let Some(run_indices) = self.indexes.runs_by_parent.get(&p_idx) {
                for &r_idx in run_indices {
                    if let WordOwnerLocation::Run(ref mut loc, _) = self.owners[r_idx].location {
                        *loc = new_p_loc.clone();
                    }
                }
            }
        }
        self.indexes
            .cell_paragraphs
            .insert((table_ordinal, row, cell), new_cell_para_locs);
        let piece = std::sync::Arc::make_mut(
            &mut self.pieces.as_mut().expect("active pieces").blocks[body_slot],
        );
        if let Some(owners) = piece.owners.as_mut() {
            update_piece_cell_metadata(
                owners,
                row,
                cell,
                local_story_index,
                &local_new_story,
                new_base,
                None,
            );
        }
        true
    }

    /// Publish one prepared direct-body cell edit, touching only its table inventory.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn apply_local_cell_edit(
        &mut self,
        py: Python<'_>,
        body_slot: usize,
        table_ordinal: usize,
        row: usize,
        cell: usize,
        candidate: rdocx_oxml::CT_Tbl,
        operation: &'static str,
        publication: Option<WordPublication>,
    ) -> PyResult<bool> {
        Ok(self
            .apply_local_cell_edit_retaining(
                py,
                body_slot,
                table_ordinal,
                row,
                cell,
                candidate,
                operation,
                publication,
            )?
            .is_none())
    }

    /// Return the original computed table by move only after an actual decline.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn apply_local_cell_edit_retaining(
        &mut self,
        py: Python<'_>,
        body_slot: usize,
        table_ordinal: usize,
        row: usize,
        cell: usize,
        candidate: rdocx_oxml::CT_Tbl,
        operation: &'static str,
        publication: Option<WordPublication>,
    ) -> PyResult<Option<rdocx_oxml::CT_Tbl>> {
        let mut pending_candidate = Some(candidate);
        let mut pending_block = None;
        let committed = (|| -> PyResult<bool> {
            let Some(pieces) = &self.pieces else {
                return Ok(false);
            };
            if pieces.context.as_ref() != Some(&self.inner.body_item_context())
                || pieces.blocks.len() != self.inner.body_children().len()
            {
                return Ok(false);
            }
            let Some(piece) = pieces.blocks.get(body_slot) else {
                return Ok(false);
            };
            if !aligned_block(piece, &self.inner.body_children()[body_slot]) {
                return Ok(false);
            }
            let Some(before) = &piece.owners else {
                return Ok(false);
            };
            // Every physical cell must belong to this indexed table subtree, with
            // its standalone physical ordinal intact. Otherwise use the checked
            // publisher before preparing any revision or owner/index delta.
            if !before.local_table_membership {
                return Ok(false);
            }
            let Some(table_location) = self
                .indexes
                .body_tables
                .get(table_ordinal)
                .and_then(Option::as_ref)
                .cloned()
            else {
                return Ok(false);
            };
            let Some(table_index) = self.indexes.find(
                &self.owners,
                &WordOwnerLocation::Table(table_location.clone()),
            ) else {
                return Ok(false);
            };
            if self.owners[table_index].body_slot != Some(body_slot)
                || table_location.index_path().len() != 1
            {
                return Ok(false);
            }
            let Some(cell_indices) = self.indexes.cells_by_parent.get(&table_index) else {
                return Ok(false);
            };
            let Some(selected) = cell_indices.iter().copied().find(|index| {
                matches!(&self.owners[*index].location,
                WordOwnerLocation::Cell { row: r, cell: c, .. } if *r == row && *c == cell)
            }) else {
                return Ok(false);
            };
            let retire = publication.is_some();
            let paragraph_text = matches!(publication, Some(WordPublication::ParagraphText(_)));
            let text_selected = match &publication {
                None => selected,
                Some(WordPublication::CellText(table, r, c))
                    if same_content_owner(table, &table_location) && *r == row && *c == cell =>
                {
                    selected
                }
                Some(WordPublication::ParagraphText(location))
                    if location.index_path().len() == 1 =>
                {
                    let Some(index) = self.indexes.find(
                        &self.owners,
                        &WordOwnerLocation::Paragraph(location.clone()),
                    ) else {
                        return Ok(false);
                    };
                    if self.owners[index].parent != Some(selected)
                        || !self
                            .indexes
                            .cell_paragraphs
                            .get(&(table_ordinal, row, cell))
                            .is_some_and(|paragraphs| {
                                paragraphs
                                    .iter()
                                    .any(|current| same_content_owner(current, location))
                            })
                    {
                        return Ok(false);
                    }
                    index
                }
                _ => return Ok(false),
            };
            let Some(first_cell) = cell_indices.first() else {
                return Ok(false);
            };
            let WordOwnerLocation::Cell {
                story: first_story, ..
            } = &self.owners[*first_cell].location
            else {
                return Ok(false);
            };
            // A text-box count needs its own first-story base. Keep its checked fallback.
            if before.text_boxes != 0 || !before.facts.links.is_empty() {
                return Ok(false);
            }
            let stories = (first_story.owner_index(), 0);
            pending_block = Some(rdocx_oxml::BodyContent::Table(Box::new(
                pending_candidate
                    .take()
                    .expect("unpublished cell candidate"),
            )));
            note_word_piece_read();
            let Some(after) = word_block_owners(
                &self.inner,
                pending_block.as_ref().expect("unpublished table block"),
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?
            else {
                return Ok(false);
            };
            if !after.local_table_membership
                || before.body_items != after.body_items
                || before.cell_stories != after.cell_stories
                || before.text_boxes != after.text_boxes
                || before.tables != after.tables
                || !after.facts.links.is_empty()
            {
                return Ok(false);
            }
            let Some((routes, complete)) = &after.cell_paragraphs else {
                return Ok(false);
            };
            if !complete {
                return Ok(false);
            }
            let item_base = table_location.index_path()[0];
            let body = table_location.story();
            let place = |location: &rdocx::ContentLocation| {
                placed_route(location, body, (item_base, stories))
            };
            let mut facts = after.facts.clone();
            for (location, slot, _) in &mut facts.items {
                *location = place(location);
                *slot = slot.map(|_| body_slot);
            }
            for (table, _, _, story) in &mut facts.cells {
                *table = place(table);
                *story = placed_story(story, stories);
            }
            for (location, _, _) in &mut facts.paragraphs {
                *location = place(location);
            }
            for location in &mut facts.links {
                *location = place(location);
            }
            let mut addresses = word_piece_owner_addresses(facts, 0);
            // Walk indexed children, never the document's owner vector.
            let mut previous = Vec::new();
            let mut pending = vec![table_index];
            while let Some(index) = pending.pop() {
                note_visited_owner_record();
                previous.push(index);
                for children in [
                    self.indexes.cells_by_parent.get(&index),
                    self.indexes.paragraphs_by_parent.get(&index),
                    self.indexes.runs_by_parent.get(&index),
                    self.indexes.tables_by_parent.get(&index),
                ]
                .into_iter()
                .flatten()
                {
                    pending.extend(children);
                }
            }
            let local_positions = previous
                .iter()
                .enumerate()
                .map(|(local, global)| (*global, local))
                .collect::<HashMap<_, _>>();
            let mut old_addresses = Vec::with_capacity(previous.len());
            for index in &previous {
                let old = &self.owners[*index];
                old_addresses.push(WordOwnerAddress {
                    location: old.location.clone(),
                    parent: old
                        .parent
                        .and_then(|parent| local_positions.get(&parent).copied()),
                    body_slot: old.body_slot,
                    projection_ordinal: old.projection_ordinal,
                    read_facts: old.read_facts.clone(),
                });
            }
            // Ordinal joins survive a first serialized tcPr shifting raw item indices.
            let key = |addresses: &[WordOwnerAddress], index: usize| {
                let address = &addresses[index];
                let paragraph = match address.location {
                    WordOwnerLocation::Paragraph(_) => address.projection_ordinal,
                    WordOwnerLocation::Run(..) => address
                        .parent
                        .and_then(|parent| addresses[parent].projection_ordinal),
                    _ => None,
                };
                (property_owner_key(addresses, index), paragraph)
            };
            let mut buckets = HashMap::<_, Vec<usize>>::new();
            for index in 0..old_addresses.len() {
                buckets
                    .entry(key(&old_addresses, index))
                    .or_default()
                    .push(index);
            }
            let mut cursors = HashMap::<_, usize>::new();
            let mut matched = Vec::with_capacity(addresses.len());
            let mut targets = Vec::with_capacity(addresses.len());
            let mut newborn = 0;
            for index in 0..addresses.len() {
                let key = key(&addresses, index);
                let cursor = cursors.entry(key.clone()).or_default();
                let old = buckets
                    .get(&key)
                    .and_then(|bucket| bucket.get(*cursor))
                    .copied();
                *cursor += 1;
                matched.push(old.map(|local| previous[local]));
                targets.push(old.map(|local| previous[local]).unwrap_or_else(|| {
                    let target = self.owners.len() + newborn;
                    newborn += 1;
                    target
                }));
            }
            if buckets
                .iter()
                .any(|(key, old)| cursors.get(key).copied().unwrap_or(0) < old.len())
            {
                return Ok(false);
            }
            if !retire && newborn != 0 {
                return Ok(false);
            }
            let mut memberships = Vec::new();
            let mut route_buckets = HashMap::<u64, Vec<usize>>::new();
            for index in &previous {
                let hash = self.owners[*index].location.route_hash();
                route_buckets.entry(hash).or_insert_with(|| {
                    self.indexes
                        .by_route
                        .get(&hash)
                        .cloned()
                        .unwrap_or_default()
                });
            }
            for (index, address) in addresses.iter_mut().enumerate() {
                if matches!(address.location, WordOwnerLocation::Table(_))
                    && address.parent.is_none()
                {
                    address.projection_ordinal = Some(table_ordinal);
                }
                address.parent = address.parent.map(|parent| targets[parent]);
                let hash = address.location.route_hash();
                route_buckets.entry(hash).or_insert_with(|| {
                    self.indexes
                        .by_route
                        .get(&hash)
                        .cloned()
                        .unwrap_or_default()
                });
                memberships.push((hash, targets[index]));
            }
            for bucket in route_buckets.values_mut() {
                bucket.retain(|index| !local_positions.contains_key(index));
            }
            for (hash, index) in memberships {
                route_buckets
                    .get_mut(&hash)
                    .expect("prepared bucket")
                    .push(index);
            }
            let mut parent_buckets = [
                HashMap::<usize, Vec<usize>>::new(),
                HashMap::new(),
                HashMap::new(),
                HashMap::new(),
            ];
            for (index, address) in addresses.iter().enumerate() {
                if let Some(parent) = address.parent {
                    let family = match address.location {
                        WordOwnerLocation::Cell { .. } => 0,
                        WordOwnerLocation::Paragraph(_) => 1,
                        WordOwnerLocation::Run(..) => 2,
                        WordOwnerLocation::Table(_) => 3,
                        _ => return Ok(false),
                    };
                    parent_buckets[family]
                        .entry(parent)
                        .or_default()
                        .push(targets[index]);
                }
            }
            let cell_routes = routes
                .iter()
                .map(|((table, row, cell), locations)| {
                    (
                        (table_ordinal + table, *row, *cell),
                        locations.iter().map(&place).collect::<Vec<_>>(),
                    )
                })
                .collect::<Vec<_>>();
            let mut births = Vec::new();
            let mut retained = Vec::new();
            let mut retired = Vec::new();
            for (index, address) in addresses.iter().enumerate() {
                let old = matched[index].map(|index| &self.owners[index]);
                let changed = retire
                    && matched[index].is_some_and(|index| {
                        let mut parent = self.owners[index].parent;
                        while let Some(index) = parent {
                            if index == text_selected {
                                return true;
                            }
                            parent = self.owners[index].parent;
                        }
                        false
                    });
                let old_states = old.map(|owner| owner.states());
                let mut states = Vec::new();
                for (slot, scope) in address.location.scopes().iter().enumerate() {
                    let replace = changed
                        || retire
                            && matched[index] == Some(text_selected)
                            && if paragraph_text { slot == 1 } else { slot != 0 };
                    let state = if replace {
                        None
                    } else {
                        old_states.as_ref().map(|states| states[slot].clone())
                    };
                    if state.is_none() {
                        births.push(*scope);
                        if let Some(states) = &old_states {
                            retired.push(states[slot].clone());
                        }
                    }
                    states.push(state);
                }
                retained.push(states);
            }
            if retire {
                retired.push(
                    self.snapshot_scope
                        .as_ref()
                        .expect("active authority")
                        .clone(),
                );
                births.push(RevisionScope::Text);
            }
            let fail = |_| {
                pyo3::exceptions::PyMemoryError::new_err("local cell publication allocation failed")
            };
            self.owners.try_reserve(newborn).map_err(fail)?;
            self.indexes
                .by_generation
                .try_reserve(newborn)
                .map_err(fail)?;
            self.indexes
                .by_route
                .try_reserve(route_buckets.len())
                .map_err(fail)?;
            self.indexes
                .cell_paragraphs
                .try_reserve(cell_routes.len())
                .map_err(fail)?;
            self.indexes
                .cells_by_parent
                .try_reserve(parent_buckets[0].len())
                .map_err(fail)?;
            self.indexes
                .paragraphs_by_parent
                .try_reserve(parent_buckets[1].len())
                .map_err(fail)?;
            self.indexes
                .runs_by_parent
                .try_reserve(parent_buckets[2].len())
                .map_err(fail)?;
            self.indexes
                .tables_by_parent
                .try_reserve(parent_buckets[3].len())
                .map_err(fail)?;
            let revision = if retire {
                Some(
                    self.revisions
                        .prepare_scopes(operation, &retired, &births)
                        .map_err(revision_to_pyerr)?,
                )
            } else {
                None
            };
            let mut born = 0;
            let states = retained
                .into_iter()
                .flatten()
                .map(|state| {
                    state.unwrap_or_else(|| {
                        let state = revision
                            .as_ref()
                            .expect("text births")
                            .born(born)
                            .expect("prepared owner birth");
                        born += 1;
                        state
                    })
                })
                .collect::<Vec<_>>();
            let snapshot = revision
                .as_ref()
                .map(|revision| revision.born(born).expect("prepared snapshot"));
            let Some(rdocx_oxml::BodyContent::Table(native_table)) = pending_block.take() else {
                unreachable!("successful table publication owns its block")
            };
            let owners = word_owners_with_states(addresses, &states);
            if let Some(revision) = revision {
                #[cfg(test)]
                let revision = if FX283_REFUSE_LOCAL_COMMIT.get() {
                    RevisionCounter::new()
                        .prepare_scopes(operation, &[], &[])
                        .map_err(revision_to_pyerr)?
                } else {
                    revision
                };
                self.revisions
                    .commit_scopes(revision)
                    .map_err(revision_to_pyerr)?;
            }
            // No recoverably fallible operation follows the revision commit.
            self.inner
                .commit_direct_body_table(body_slot, *native_table);
            for index in &previous {
                self.indexes
                    .by_generation
                    .remove(&self.owners[*index].owner.generation());
            }
            for (owner, target) in owners.into_iter().zip(targets) {
                self.indexes
                    .by_generation
                    .insert(owner.owner.generation(), target);
                if target == self.owners.len() {
                    self.owners.push(owner);
                } else {
                    self.owners[target] = owner;
                }
            }
            for (hash, bucket) in route_buckets {
                if bucket.is_empty() {
                    self.indexes.by_route.remove(&hash);
                } else {
                    self.indexes.by_route.insert(hash, bucket);
                }
            }
            for (map, prepared) in [
                &mut self.indexes.cells_by_parent,
                &mut self.indexes.paragraphs_by_parent,
                &mut self.indexes.runs_by_parent,
                &mut self.indexes.tables_by_parent,
            ]
            .into_iter()
            .zip(parent_buckets)
            {
                for index in &previous {
                    map.remove(index);
                }
                map.extend(prepared);
            }
            for (key, routes) in cell_routes {
                self.indexes.cell_paragraphs.insert(key, routes);
            }
            if let Some(snapshot) = snapshot {
                self.snapshot_scope = Some(snapshot);
            }
            // The replacement piece holds the installed slot itself.
            self.pieces.as_mut().expect("active pieces").blocks[body_slot] =
                std::sync::Arc::new(WordBlockPiece {
                    block: std::sync::Arc::clone(&self.inner.body_children()[body_slot]),
                    owners: Some(after),
                });
            Ok(true)
        })()?;
        if committed {
            Ok(None)
        } else if let Some(candidate) = pending_candidate {
            Ok(Some(candidate))
        } else {
            let Some(rdocx_oxml::BodyContent::Table(table)) = pending_block else {
                unreachable!("declined publication retains its exclusive table")
            };
            Ok(Some(*table))
        }
    }

    /// Keep live handles when a property edit only moves existing physical
    /// addresses. A real insert, removal or replacement keeps the conservative
    /// publication.
    pub(crate) fn adopt_property_edit(
        &mut self,
        py: Python<'_>,
        candidate: rdocx::Document,
        operation: &'static str,
    ) -> PyResult<()> {
        let (pieces, inventory) = self
            .pieces
            .as_ref()
            .expect("active pieces")
            .assemble(&candidate);
        let (locations, projections) = match inventory {
            Some((locations, projections)) => {
                #[cfg(debug_assertions)]
                assert_word_pieces_rebuild(&candidate, &locations, &projections);
                (locations, Some(projections))
            }
            None => (
                word_owner_locations(&candidate, None)
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
                None,
            ),
        };
        if let Some(owners) = relocated_property_owners(&self.owners, &locations) {
            let projections = projections.unwrap_or_else(|| WordIndexProjections::of(&candidate));
            let indexes = WordOwnerIndexes::prepare(&owners, projections)?;
            self.pending_pieces = Some(pieces);
            self.owners = owners;
            self.indexes = indexes;
            self.install_inner(candidate);
            return Ok(());
        }
        self.publish_owner_candidate(py, candidate, operation, WordPublication::Conservative)
    }

    fn remove_note_by_id(
        &mut self,
        py: Python<'_>,
        id: &Bound<'_, PyAny>,
        endnote: bool,
    ) -> PyResult<()> {
        if !id.is_instance_of::<PyInt>() || id.is_instance_of::<PyBool>() {
            return Err(PyTypeError::new_err("note id must be a non-bool integer"));
        }
        let id = id.extract::<i32>()?;
        let mut candidate = self.inner.clone_for_staging();
        if endnote {
            candidate.remove_endnote(id)
        } else {
            candidate.remove_footnote(id)
        }
        .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.remove_note")
    }

    fn edit_content_control(
        &mut self,
        py: Python<'_>,
        location: &PyContentLocation,
        operation: &'static str,
        edit: impl FnOnce(&mut rdocx::Document, &rdocx::ContentLocation) -> rdocx::Result<()> + Send,
    ) -> PyResult<()> {
        let location = location.native(py, self)?;
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| edit(&mut candidate, &location))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, operation)
    }

    fn publish_api_candidate(
        &mut self,
        py: Python<'_>,
        candidate: rdocx::Document,
        operation: &'static str,
    ) -> PyResult<()> {
        if self
            .inner
            .saves_as(&candidate)
            .map_err(|e| rdocx_to_pyerr(py, e))?
        {
            return Ok(());
        }
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            operation,
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }
    fn publish_form_candidate(
        &mut self,
        py: Python<'_>,
        candidate: rdocx::Document,
        operation: &'static str,
        publication: WordPublication,
    ) -> PyResult<()> {
        if self
            .inner
            .saves_as(&candidate)
            .map_err(|e| rdocx_to_pyerr(py, e))?
        {
            return Ok(());
        }
        let prepared = self.prepare_word_revision(py, &candidate, operation, publication)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }
    fn set_control_value(
        &mut self,
        py: Python<'_>,
        name: &str,
        value: &str,
        by_tag: bool,
    ) -> PyResult<usize> {
        let missing = if by_tag {
            self.inner.content_controls_by_tag(name).is_empty()
        } else {
            self.inner.content_controls_by_alias(name).is_empty()
        };
        if missing {
            return Err(PyKeyError::new_err(name.to_owned()));
        }
        let mut candidate = self.inner.clone_for_staging();
        let count = if by_tag {
            candidate.set_content_control_value_by_tag(name, value)
        } else {
            candidate.set_content_control_value_by_alias(name, value)
        }
        .map_err(|error| match error {
            rdocx::Error::Oxml(rdocx_oxml::OxmlError::InvalidValue(message)) => {
                PyValueError::new_err(message)
            }
            other => rdocx_to_pyerr(py, other),
        })?;
        self.publish_api_candidate(py, candidate, "Document.set_content_control_value")?;
        Ok(count)
    }

    fn create_note(
        slf: &Bound<'_, Self>,
        py: Python<'_>,
        reference: &Bound<'_, PyAny>,
        text: &str,
        endnote: bool,
    ) -> PyResult<Py<PyNote>> {
        let owner = slf.clone().unbind();
        let (location, run_index) = if let Ok(reference) = reference.cast::<PyParagraph>() {
            let paragraph = reference.borrow();
            if !paragraph.belongs_to(py, &owner) {
                return Err(PyValueError::new_err(
                    "note reference belongs to a different document",
                ));
            }
            let location = paragraph.validate(py)?;
            let document = slf.try_borrow()?;
            let run_index = location
                .read(&document.inner, |paragraph| paragraph.run_count())
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            (
                location
                    .native(&document.inner)
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
                run_index,
            )
        } else if let Ok(reference) = reference.cast::<crate::run::PyRun>() {
            let run = reference.borrow();
            if !run.belongs_to(py, &owner) {
                return Err(PyValueError::new_err(
                    "note reference belongs to a different document",
                ));
            }
            let (location, index) = run.validate(py)?;
            let document = slf.try_borrow()?;
            (
                location
                    .native(&document.inner)
                    .map_err(|error| rdocx_to_pyerr(py, error))?,
                index + 1,
            )
        } else {
            return Err(PyTypeError::new_err(
                "note reference must be a Paragraph or Run",
            ));
        };
        let mut document = slf.try_borrow_mut()?;
        let mut candidate = document.inner.clone_for_staging();
        let position = rdocx::StoryRunPosition {
            location,
            run_index,
        };
        let id = if endnote {
            candidate.create_endnote_at(&position, text)
        } else {
            candidate.create_footnote_at(&position, text)
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_note",
            crate::document::WordPublication::ParagraphAppend(position.location.clone()),
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![])
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyNote {
                document: owner,
                id,
                endnote,
                path,
            },
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    fn from_document(inner: rdocx::Document, py: Python<'_>) -> PyResult<Self> {
        // Keep all eager fallible checks, without serializing and re-parsing an
        // already-parsed clean main body or building dormant read facts.
        inner
            .validate_open_document_stories()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(Self {
            inner,
            revisions: RevisionCounter::new(),
            owners: Vec::new(),
            indexes: WordOwnerIndexes::prepare(
                &[],
                WordIndexProjections {
                    body_paragraphs: None,
                    cell_paragraphs: HashMap::new(),
                    table_slots: Vec::new(),
                },
            )?,
            snapshot_scope: None,
            removal_scope: None,
            pieces: None,
            pending_pieces: None,
        })
    }

    fn ensure_word_authority(&mut self, py: Python<'_>) -> PyResult<()> {
        if self.snapshot_scope.is_some() {
            return Ok(());
        }
        let (locations, projections, pieces) = validate_word_facts(&self.inner, py)?;
        let mut scopes = Vec::new();
        scopes
            .try_reserve(
                locations
                    .iter()
                    .map(|address| address.location.scopes().len())
                    .sum::<usize>()
                    + 2,
            )
            .map_err(|_| {
                pyo3::exceptions::PyMemoryError::new_err("Word scope allocation failed")
            })?;
        for address in &locations {
            scopes.extend_from_slice(address.location.scopes());
        }
        scopes.push(RevisionScope::Text);
        scopes.push(RevisionScope::Document);
        let mut owners = Vec::new();
        owners.try_reserve(locations.len()).map_err(|_| {
            pyo3::exceptions::PyMemoryError::new_err("Word owner allocation failed")
        })?;
        let mut indexes = WordOwnerIndexes::prepare_addresses(&locations, projections)?;
        // This is the last recoverably fallible step. All packet storage is reserved.
        let states = self
            .revisions
            .initialize_scopes(&scopes)
            .map_err(revision_to_pyerr)?;
        let removal_scope = states.last().expect("removal epoch allocated").clone();
        let snapshot_scope = states[states.len() - 2].clone();
        owners.extend(
            word_owner_records_with_states(locations, &states[..states.len() - 2])
                .enumerate()
                .map(|(index, owner)| {
                    indexes
                        .by_generation
                        .insert(owner.owner.generation(), index);
                    owner
                }),
        );
        self.owners = owners;
        self.indexes = indexes;
        self.snapshot_scope = Some(snapshot_scope);
        self.removal_scope = Some(removal_scope);
        self.pieces = Some(pieces);
        Ok(())
    }

    /// The live native owner that a `Story` snapshot names.
    ///
    /// A snapshot carries no fingerprint, so it resolves by kind, part name
    /// and owner index against the document as it is now.
    fn native_story(&self, py: Python<'_>, story: &PyStory) -> PyResult<rdocx::StoryId> {
        self.validate_owned_story(py, story)?;
        self.inner
            .stories()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .find(|candidate| story_snapshot(candidate) == *story)
            .ok_or_else(|| {
                rdocx_to_pyerr(
                    py,
                    rdocx::Error::Other(format!(
                        "document has no {} story {} at owner index {}",
                        story.kind, story.part_name, story.owner_index
                    )),
                )
            })
    }

    /// The live story of a `Hyperlink` record and the position of its link.
    ///
    /// A captured snapshot resolves through its current checked physical owner
    /// state, independently of the source Story snapshot's global epoch.
    /// A constructed record resolves only when exactly one current link matches.
    fn native_hyperlink(
        &self,
        py: Python<'_>,
        hyperlink: &PyHyperlink,
    ) -> PyResult<(rdocx::StoryId, usize)> {
        if let Some((path, state)) = &hyperlink.owner {
            if !path.belongs_to(&self.revisions) {
                return Err(PyValueError::new_err(
                    "hyperlink belongs to a different document",
                ));
            }
            path.validate_scopes(
                &self.revisions,
                "hyperlink",
                "re-fetch it with document.hyperlinks.",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
            let owner = self
                .owners
                .iter()
                .find(|owner| owner.owner.same_state(state))
                .ok_or_else(|| {
                    PyValueError::new_err("hyperlink physical owner is no longer current")
                })?;
            let WordOwnerLocation::Hyperlink(location, _) = &owner.location else {
                return Err(PyValueError::new_err(
                    "hyperlink physical owner has the wrong kind",
                ));
            };
            let story = self
                .inner
                .stories()
                .map_err(|error| rdocx_to_pyerr(py, error))?
                .into_iter()
                .find(|story| same_story_owner(story, location.story()))
                .ok_or_else(|| {
                    PyValueError::new_err("hyperlink story owner is no longer current")
                })?;
            let index = owner
                .projection_ordinal
                .ok_or_else(|| PyValueError::new_err("hyperlink source position is absent"))?;
            return Ok((story, index));
        }
        let story = self.native_story(py, &hyperlink.story)?;
        let links = self
            .inner
            .story_links(&story)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let matches = |(location, link): &(rdocx::ContentLocation, rdocx::LinkInfo)| {
            location.index_path() == hyperlink.index_path.as_slice()
                && link.text == hyperlink.text
                && link.url == hyperlink.url
                && link.anchor == hyperlink.anchor
                && link.rel_id == hyperlink.relationship_id
        };
        let index =
            match hyperlink.position {
                Some((index, layout)) => links
                    .get(index)
                    .filter(|entry| {
                        matches(entry)
                            && story_link_layout(links.iter().map(|(location, link)| {
                                (location.index_path(), link.text.as_str())
                            })) == layout
                    })
                    .map(|_| index),
                None => {
                    let mut found = links
                        .iter()
                        .enumerate()
                        .filter(|(_, entry)| matches(entry))
                        .map(|(index, _)| index);
                    match (found.next(), found.next()) {
                        (Some(index), None) => Some(index),
                        _ => None,
                    }
                }
            };
        index.map(|index| (story, index)).ok_or_else(|| {
            rdocx_to_pyerr(
                py,
                rdocx::Error::Other(
                    "the hyperlink does not match exactly one link of the document, re-fetch it with document.hyperlinks"
                        .to_owned(),
                ),
            )
        })
    }

    fn body_story(&self, py: Python<'_>) -> PyResult<rdocx::StoryId> {
        self.inner
            .stories()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .find(|story| story.kind() == rdocx::StoryKind::Body)
            .ok_or_else(|| {
                rdocx_to_pyerr(
                    py,
                    rdocx::Error::Other("document body story is missing".to_owned()),
                )
            })
    }

    fn native_location(
        &self,
        py: Python<'_>,
        item: &PyStoryItem,
    ) -> PyResult<rdocx::ContentLocation> {
        self.validate_owned_item(py, item)?;
        let story = self.native_story(py, &item.story)?;
        if item.binding.is_none()
            && item.story.binding.is_none()
            && item.revision != self.revisions.current()
        {
            return Err(crate::stale_to_pyerr(
                py,
                StaleElementError {
                    element_kind: "story item".to_owned(),
                    captured_revision: item.revision,
                    current_revision: self.revisions.current(),
                    recovery_hint: "Causal provenance is unavailable for this explicit numeric selector. Re-fetch it with document.story_items.".to_owned(),
                },
            ));
        }
        Ok(rdocx::ContentLocation::new(
            story,
            story_item_kind_from_name(&item.kind)?,
            item.index_path.clone(),
        ))
    }

    fn body_location(&self, py: Python<'_>, index: usize) -> PyResult<rdocx::ContentLocation> {
        self.body_locations(py, &[index])?
            .pop()
            .ok_or_else(|| PyIndexError::new_err("content index out of range"))
    }

    fn body_locations(
        &self,
        py: Python<'_>,
        indices: &[usize],
    ) -> PyResult<Vec<rdocx::ContentLocation>> {
        let content_count = self.inner.content_count();
        if indices.iter().any(|index| *index > content_count) {
            return Err(PyIndexError::new_err("content index out of range"));
        }
        let story = self.body_story(py)?;
        let mut locations = Vec::with_capacity(indices.len());
        for index in indices {
            if *index == content_count {
                locations.push(rdocx::ContentLocation::end(story.clone()));
                continue;
            }
            let location = self
                .inner
                .direct_body_item_location(*index)
                .map_err(|error| rdocx_to_pyerr(py, error))?
                .filter(|location| location.story() == &story)
                .ok_or_else(|| {
                    rdocx_to_pyerr(
                        py,
                        rdocx::Error::Other(format!(
                            "direct body content at index {index} has no checked location"
                        )),
                    )
                })?;
            locations.push(location);
        }
        Ok(locations)
    }

    fn comment_story_position(
        &self,
        py: Python<'_>,
        position: &rdocx::StoryRunPosition,
        items: &mut HashMap<rdocx::ContentLocation, rdocx::StoryItemSnapshot>,
        document: &std::sync::Arc<Py<PyDocument>>,
    ) -> PyResult<PyStoryRunPosition> {
        if !items.contains_key(&position.location) {
            let snapshot = self
                .inner
                .story_range_paragraph_snapshot(&position.location)
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            items.insert(position.location.clone(), snapshot);
        }
        let item = &items[&position.location];
        Ok(PyStoryRunPosition {
            item: PyStoryItem {
                story: self.owned_story_snapshot(item.location().story())?,
                kind: story_item_kind_name(item.location().item_kind()).to_owned(),
                index_path: item.location().index_path().to_vec(),
                direct_body_index: item.direct_body_index(),
                text: item.text().map(str::to_owned),
                xml: item.xml().to_vec(),
                revision: self.revisions.current(),
                binding: Some(self.capture_snapshot(smallvec![])?),
                document: Some(document.clone()),
            },
            run_index: position.run_index,
        })
    }

    fn story_item_snapshot(
        &self,
        py: Python<'_>,
        location: &rdocx::ContentLocation,
        document: std::sync::Arc<Py<PyDocument>>,
    ) -> PyResult<PyStoryItem> {
        let item = self
            .inner
            .standalone_story_item_snapshots()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .find(|item| item.location() == location)
            .ok_or_else(|| PyIndexError::new_err("inserted story item was not found"))?;
        Ok(PyStoryItem {
            story: self.owned_story_snapshot(item.location().story())?,
            kind: story_item_kind_name(item.location().item_kind()).to_owned(),
            index_path: item.location().index_path().to_vec(),
            direct_body_index: item.direct_body_index(),
            text: item.text().map(str::to_owned),
            xml: item.xml().to_vec(),
            revision: self.revisions.current(),
            binding: Some(self.capture_snapshot(smallvec![])?),
            document: Some(document),
        })
    }

    /// Snapshot a checked body paragraph, including a paragraph inside a block control.
    fn paragraph_story_item(py: Python<'_>, paragraph: &PyParagraph) -> PyResult<PyStoryItem> {
        let ParagraphLocation::Body(paragraph_index) = paragraph.validate(py)? else {
            return Err(PyValueError::new_err(
                "StoryRunPosition does not accept a table cell paragraph handle",
            ));
        };
        let document = paragraph.document.try_borrow(py)?;
        let location = document
            .inner
            .paragraph_story_location(paragraph_index)
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .ok_or_else(|| PyIndexError::new_err("paragraph index out of range"))?;
        let owner = std::sync::Arc::new(paragraph.document.clone_ref(py));
        let [_, _] = location.index_path() else {
            return document.story_item_snapshot(py, &location, owner);
        };
        let item = document
            .inner
            .story_range_paragraph_snapshot(&location)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(PyStoryItem {
            story: document.owned_story_snapshot(item.location().story())?,
            kind: story_item_kind_name(item.location().item_kind()).to_owned(),
            index_path: item.location().index_path().to_vec(),
            direct_body_index: item.direct_body_index(),
            text: item.text().map(str::to_owned),
            xml: item.xml().to_vec(),
            revision: document.revisions.current(),
            binding: Some(document.capture_snapshot(smallvec![])?),
            document: Some(owner),
        })
    }

    fn direct_content_index(
        slf: &Py<Self>,
        py: Python<'_>,
        content: &Bound<'_, PyAny>,
        argument: &str,
    ) -> PyResult<usize> {
        if let Ok(paragraph) = content.cast::<PyParagraph>() {
            let paragraph = paragraph.borrow();
            if !paragraph.belongs_to(py, slf) {
                return Err(PyValueError::new_err(
                    "content handle belongs to a different document",
                ));
            }
            let paragraph_index = match paragraph.validate(py)? {
                crate::paragraph::ParagraphLocation::Body(index) => index,
                crate::paragraph::ParagraphLocation::Cell { .. }
                | crate::paragraph::ParagraphLocation::Related(_) => {
                    return Err(PyValueError::new_err(
                        "content handle is not a direct body child",
                    ));
                }
            };
            return slf
                .try_borrow(py)?
                .inner
                .content_index_of_paragraph(paragraph_index)
                .ok_or_else(|| PyValueError::new_err("content handle is not a direct body child"));
        }
        if let Ok(table) = content.cast::<PyTable>() {
            let table = table.borrow();
            if !table.belongs_to(py, slf) {
                return Err(PyValueError::new_err(
                    "content handle belongs to a different document",
                ));
            }
            return table.direct_body_index(py);
        }
        Err(PyTypeError::new_err(format!(
            "{argument} must be a Paragraph or Table handle"
        )))
    }

    /// Split a run of the direct body paragraph at `body_index`. The revision
    /// advances only when a continuation run is created.
    fn split_body_run(
        &mut self,
        py: Python<'_>,
        body_index: usize,
        run_index: usize,
        character_offset: usize,
    ) -> PyResult<usize> {
        let paragraph_index = self.inner.paragraph_index_of_content(body_index);
        let run_count = |document: &rdocx::Document| {
            paragraph_index
                .and_then(|index| document.paragraph(index))
                .map(|paragraph| paragraph.run_count())
        };
        let before = run_count(&self.inner);
        let mut candidate = self.inner.clone_for_staging();
        let boundary = candidate
            .split_run(body_index, run_index, character_offset)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if run_count(&candidate) != before {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.split_run",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(boundary)
    }

    /// Run a native mutation that reports how many things it changed.
    ///
    /// The GIL is released while it runs, and live handles are staled only
    /// when the count is nonzero.
    fn counted_mutation<F>(
        &mut self,
        py: Python<'_>,
        operation: &'static str,
        mutation: F,
    ) -> PyResult<usize>
    where
        F: FnOnce(&mut rdocx::Document) -> rdocx::Result<usize> + Send,
    {
        let mut candidate = self.inner.clone_for_staging();
        let count = py
            .detach(|| mutation(&mut candidate))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if count > 0 {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                operation,
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(count)
    }

    fn dormant_replacements(
        &mut self,
        py: Python<'_>,
        pairs: &[(&str, &str, Option<usize>)],
        batch: bool,
    ) -> PyResult<Option<(rdocx::Document, Vec<usize>)>> {
        let candidate = self.inner.clone_for_staging();
        let changed = py
            .detach(|| candidate.try_replace_all_expected_owned(pairs))
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .map_err(|mismatch| crate::replacement_count_to_pyerr(py, &mismatch, batch))?;
        if let Some((candidate, _)) = &changed {
            candidate
                .validate_open_document_stories()
                .map_err(|error| rdocx_to_pyerr(py, error))?;
        }
        Ok(changed)
    }

    fn commit_dormant_replacement(
        &mut self,
        candidate: rdocx::Document,
        operation: &'static str,
    ) -> PyResult<()> {
        assert!(self.snapshot_scope.is_none());
        let prepared = self
            .revisions
            .prepare_scopes(operation, &[], &[])
            .map_err(revision_to_pyerr)?;
        self.revisions
            .commit_scopes(prepared)
            .map_err(revision_to_pyerr)?;
        self.install_inner(candidate);
        Ok(())
    }

    /// Run an ordered replacement batch that publishes only when every
    /// expected count holds, and stale live handles only when it replaced
    /// something.
    fn expected_replacements(
        &mut self,
        py: Python<'_>,
        pairs: &[(&str, &str, Option<usize>)],
        batch: bool,
    ) -> PyResult<(rdocx::Document, Vec<usize>)> {
        let mut candidate = self.inner.clone_for_staging();
        let counts = py
            .detach(|| candidate.try_replace_all_expected(pairs))
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .map_err(|mismatch| crate::replacement_count_to_pyerr(py, &mismatch, batch))?;
        Ok((candidate, counts))
    }

    // Both checked item and physical cell routes share singular count/error and
    // publication policy. The concrete closures are the two actual consumers.
    pub(crate) fn scoped_replacement<F>(
        &mut self,
        py: Python<'_>,
        operation: &'static str,
        mutation: F,
    ) -> PyResult<usize>
    where
        F: FnOnce(
                rdocx::Document,
            ) -> rdocx::Result<
                Result<Option<(rdocx::Document, usize)>, rdocx::ReplacementCountMismatch>,
            > + Send,
    {
        let candidate = self.inner.clone_for_staging();
        let changed = py
            .detach(|| mutation(candidate))
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .map_err(|mismatch| crate::replacement_count_to_pyerr(py, &mismatch, false))?;
        let Some((candidate, count)) = changed else {
            return Ok(0);
        };
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            operation,
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(count)
    }

    /// Check the names and the section of one header or footer variant.
    fn section_story_target(
        &self,
        section_index: usize,
        kind: &str,
        variant: &str,
    ) -> PyResult<(rdocx::HeaderFooterKind, rdocx::HdrFtrType)> {
        let kind = header_footer_kind_from_name(kind)?;
        let variant = header_footer_variant_from_name(variant)?;
        if section_index >= self.inner.section_count() {
            return Err(PyIndexError::new_err("section index out of range"));
        }
        Ok((kind, variant))
    }
}

fn story_snapshot(story: &rdocx::StoryId) -> PyStory {
    PyStory {
        binding: None,
        kind: match story.kind() {
            rdocx::StoryKind::Body => "body",
            rdocx::StoryKind::TableCell => "table_cell",
            rdocx::StoryKind::Header => "header",
            rdocx::StoryKind::Footer => "footer",
            rdocx::StoryKind::Footnote => "footnote",
            rdocx::StoryKind::Endnote => "endnote",
            rdocx::StoryKind::Comment => "comment",
            rdocx::StoryKind::TextBox => "text_box",
            _ => "unknown",
        }
        .to_owned(),
        part_name: story.part_name().to_owned(),
        owner_index: story.owner_index(),
    }
}

fn story_item_kind_name(kind: rdocx::StoryItemKind) -> &'static str {
    match kind {
        rdocx::StoryItemKind::Paragraph => "paragraph",
        rdocx::StoryItemKind::Table => "table",
        rdocx::StoryItemKind::ContentControl => "content_control",
        rdocx::StoryItemKind::Field => "field",
        rdocx::StoryItemKind::Drawing => "drawing",
        rdocx::StoryItemKind::PreservedNode => "preserved_node",
        _ => "unknown",
    }
}

fn story_item_kind_from_name(name: &str) -> PyResult<rdocx::StoryItemKind> {
    match name {
        "paragraph" => Ok(rdocx::StoryItemKind::Paragraph),
        "table" => Ok(rdocx::StoryItemKind::Table),
        "content_control" => Ok(rdocx::StoryItemKind::ContentControl),
        "field" => Ok(rdocx::StoryItemKind::Field),
        "drawing" => Ok(rdocx::StoryItemKind::Drawing),
        "preserved_node" => Ok(rdocx::StoryItemKind::PreservedNode),
        _ => Err(PyValueError::new_err(format!(
            "unsupported story item kind {name:?}"
        ))),
    }
}

fn header_footer_kind_from_name(name: &str) -> PyResult<rdocx::HeaderFooterKind> {
    match name {
        "header" => Ok(rdocx::HeaderFooterKind::Header),
        "footer" => Ok(rdocx::HeaderFooterKind::Footer),
        _ => Err(PyValueError::new_err(format!(
            "kind must be header or footer, not {name:?}"
        ))),
    }
}

fn header_footer_variant_from_name(name: &str) -> PyResult<rdocx::HdrFtrType> {
    // `HdrFtrType::from_str` reads every unknown name as the default variant.
    match name {
        "default" => Ok(rdocx::HdrFtrType::Default),
        "first" => Ok(rdocx::HdrFtrType::First),
        "even" => Ok(rdocx::HdrFtrType::Even),
        _ => Err(PyValueError::new_err(format!(
            "variant must be default, first or even, not {name:?}"
        ))),
    }
}

/// Extract a direct body index, naming the accepted forms on a type error.
fn body_index_argument(value: &Bound<'_, PyAny>, message: &'static str) -> PyResult<usize> {
    value.extract::<usize>().map_err(|error| {
        if error.is_instance_of::<PyTypeError>(value.py()) {
            PyTypeError::new_err(message)
        } else {
            error
        }
    })
}

pub(crate) fn checked_section_length(
    value: Option<&Bound<'_, PyAny>>,
    name: &str,
) -> PyResult<Option<i64>> {
    value
        .map(|value| {
            if value.is_instance_of::<PyBool>() {
                return Err(PyTypeError::new_err(format!(
                    "{name} must be an integer EMU length, not bool"
                )));
            }
            value.extract::<i64>()
        })
        .transpose()
}

// Public update_section has an explicit-unit contract. Other consumers of
// checked_section_length, including live Section setters, keep their EMU API.
fn checked_update_section_length(
    py: Python<'_>,
    value: Option<&Bound<'_, PyAny>>,
    name: &str,
) -> PyResult<Option<i64>> {
    if let Some(value) = value
        && !value.is_instance_of::<pyo3::types::PyInt>()
    {
        return Err(PyTypeError::new_err(format!(
            "{name} requires Length or zero; use Twips or Emu"
        )));
    }
    let emu = checked_section_length(value, name)?;
    if let Some(value) = value
        && emu != Some(0)
        && !value.is_instance(&py.import("rdocx.shared")?.getattr("Length")?)?
    {
        return Err(PyValueError::new_err(format!(
            "update_section {name} nonzero geometry requires explicit Length; use Twips(1440) or Emu(value)"
        )));
    }
    Ok(emu)
}

fn section_snapshot(section: rdocx::SectionRef<'_>) -> PySection {
    let (page_width, page_height) = section.page_size().map_or((None, None), |(width, height)| {
        (Some(width.to_emu()), Some(height.to_emu()))
    });
    let (margin_top, margin_right, margin_bottom, margin_left) =
        section
            .margins()
            .map_or((None, None, None, None), |(top, right, bottom, left)| {
                (
                    Some(top.to_emu()),
                    Some(right.to_emu()),
                    Some(bottom.to_emu()),
                    Some(left.to_emu()),
                )
            });
    let (column_count, column_spacing) =
        section.columns().map_or((None, None), |(count, spacing)| {
            (Some(count), Some(spacing.to_emu()))
        });
    let (header_distance, footer_distance) = section
        .header_footer_distance()
        .map_or((None, None), |(header, footer)| {
            (Some(header.to_emu()), Some(footer.to_emu()))
        });
    PySection {
        ordinal: section.ordinal(),
        is_final: section.is_final(),
        orientation: section.orientation().map(|value| value.to_str().to_owned()),
        page_width,
        page_height,
        margin_top,
        margin_right,
        margin_bottom,
        margin_left,
        gutter: section.gutter().map(rdocx::Length::to_emu),
        column_count,
        column_spacing,
        page_number_start: section.page_number_start(),
        header_distance,
        footer_distance,
        different_first_page: section.different_first_page(),
        break_type: section.break_type().map(|value| value.to_str().to_owned()),
    }
}

/// A section length the caller gave, its explicit value, or its layout default.
fn given_or_current_length(
    given: Option<i64>,
    current: Option<rdocx::Twips>,
    default: rdocx::Twips,
) -> rdocx::Length {
    match (given, current) {
        (Some(emu), _) => rdocx::Length::emu(emu),
        (None, Some(twips)) => rdocx::Length::twips(twips.0),
        (None, None) => rdocx::Length::twips(default.0),
    }
}

fn style_snapshot(style: rdocx::style::Style<'_>) -> PyStyle {
    PyStyle {
        style_id: style.style_id().to_owned(),
        name: style.name().map(str::to_owned),
        based_on: style.based_on().map(str::to_owned),
        style_type: style.style_type().to_str().to_owned(),
        linked_style: style.linked_style().map(str::to_owned),
        next_style: style.next_style().map(str::to_owned),
        priority: style.priority(),
        auto_redefine: style.auto_redefine(),
        hidden: style.hidden(),
        semi_hidden: style.semi_hidden(),
        unhide_when_used: style.unhide_when_used(),
        quick_format: style.quick_format(),
        locked: style.locked(),
        is_default: style.is_default(),
    }
}

#[pymethods]
impl PyDocument {
    #[getter]
    fn default_font_name(&self) -> Option<String> {
        self.inner.default_font_name().map(str::to_owned)
    }

    #[setter]
    fn set_default_font_name(&mut self, py: Python<'_>, value: Option<&str>) -> PyResult<()> {
        self.inner
            .set_default_font_name_value(value)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[getter]
    fn default_font_size(&self, py: Python<'_>) -> PyResult<Option<Py<PyAny>>> {
        self.inner
            .default_font_size()
            .map(|value| crate::length_object(py, value))
            .transpose()
    }

    #[setter]
    fn set_default_font_size(&mut self, py: Python<'_>, value: Option<i64>) -> PyResult<()> {
        let value = value.map(rdocx::Length::emu);
        if value.is_some_and(|value| {
            value.to_emu() < 0 || u32::try_from(value.to_emu() / 6350).is_err()
        }) {
            return Err(PyValueError::new_err(
                "Document.default_font_size must fit nonnegative half-points",
            ));
        }
        self.inner
            .set_default_font_size_value(value)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[new]
    #[pyo3(signature = (path = None))]
    fn new(path: Option<&Bound<'_, PyAny>>, py: Python<'_>) -> PyResult<Self> {
        let inner = match path {
            Some(path) => open_document_input(py, path)?,
            None => py.detach(|| {
                #[cfg(test)]
                fx304_native_mark("word-default", true);
                let created = rdocx::Document::new();
                #[cfg(test)]
                fx304_native_mark("word-default", false);
                created
            }),
        };
        Self::from_document(inner, py)
    }

    #[staticmethod]
    fn open(path: &Bound<'_, PyAny>, py: Python<'_>) -> PyResult<Self> {
        Self::from_document(open_document_input(py, path)?, py)
    }

    #[staticmethod]
    fn from_bytes(bytes: &[u8], py: Python<'_>) -> PyResult<Self> {
        // The immutable bytes object outlives this synchronous call.
        py.detach(|| {
            #[cfg(test)]
            fx304_native_mark("word-bytes-open", true);
            let opened = rdocx::Document::from_bytes(bytes);
            #[cfg(test)]
            fx304_native_mark("word-bytes-open", false);
            opened
        })
        .map_err(|error| rdocx_to_pyerr(py, error))
        .and_then(|inner| Self::from_document(inner, py))
    }

    #[staticmethod]
    #[pyo3(signature = (html, *, images=Vec::new()))]
    fn from_html<'py>(
        py: Python<'py>,
        html: &str,
        images: Vec<(String, Py<PyBytes>, String)>,
    ) -> PyResult<(Py<Self>, Bound<'py, PyTuple>)> {
        Self::imported_text(py, html, false, None, &images)
    }

    #[staticmethod]
    #[pyo3(signature = (path, *, images=Vec::new()))]
    fn open_html<'py>(
        py: Python<'py>,
        path: PathBuf,
        images: Vec<(String, Py<PyBytes>, String)>,
    ) -> PyResult<(Py<Self>, Bound<'py, PyTuple>)> {
        Self::imported_text(py, &read_import_text(path)?, false, None, &images)
    }

    #[staticmethod]
    #[pyo3(signature = (markdown, *, template=None, images=Vec::new()))]
    fn from_markdown<'py>(
        py: Python<'py>,
        markdown: &str,
        template: Option<&Bound<'py, PyAny>>,
        images: Vec<(String, Py<PyBytes>, String)>,
    ) -> PyResult<(Py<Self>, Bound<'py, PyTuple>)> {
        Self::imported_text(py, markdown, true, template, &images)
    }

    #[staticmethod]
    #[pyo3(signature = (path, *, template=None, images=Vec::new()))]
    fn open_markdown<'py>(
        py: Python<'py>,
        path: PathBuf,
        template: Option<&Bound<'py, PyAny>>,
        images: Vec<(String, Py<PyBytes>, String)>,
    ) -> PyResult<(Py<Self>, Bound<'py, PyTuple>)> {
        Self::imported_text(py, &read_import_text(path)?, true, template, &images)
    }

    #[pyo3(signature = (html, *, after, images=Vec::new()))]
    fn insert_html<'py>(
        slf: Py<Self>,
        py: Python<'py>,
        html: &str,
        after: PyRef<'_, PyParagraph>,
        images: Vec<(String, Py<PyBytes>, String)>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        if !after.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "after must be a live paragraph of this document",
            ));
        }
        let paragraph = after.validate(py)?;
        let mut document = slf.try_borrow_mut(py)?;
        let location = paragraph
            .native(&document.inner)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let snapshots = document
            .inner
            .story_item_snapshots()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let direct = snapshots
            .iter()
            .filter(|item| {
                item.location().story() == location.story()
                    && item.is_direct_child()
                    && (location.story().kind() != rdocx::StoryKind::Body
                        || item.direct_body_index().is_some())
            })
            .collect::<Vec<_>>();
        let index = direct
            .iter()
            .position(|item| item.location() == &location)
            .ok_or_else(|| {
                PyValueError::new_err("after must be a supported direct-child paragraph")
            })?;
        let destination = direct.get(index + 1).map_or_else(
            || rdocx::ContentLocation::end(location.story().clone()),
            |item| item.location().clone(),
        );
        let resources = images
            .iter()
            .map(|(source, bytes, filename)| rdocx::HtmlImageResource {
                source,
                bytes: bytes.bind(py).as_bytes(),
                filename,
            })
            .collect::<Vec<_>>();
        let mut candidate = document.inner.clone_for_staging();
        let result = py
            .detach(|| candidate.insert_html_fragment(&destination, html, &resources))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let diagnostics = html_diagnostics(py, result.diagnostics)?;
        document.publish_api_candidate(py, candidate, "Document.insert_html")?;
        Ok(diagnostics)
    }

    /// Sign current typed content with DER or one unencrypted PKCS#8/X.509 PEM block.
    fn sign(
        &mut self,
        private_key: &[u8],
        certificate: &[u8],
        py: Python<'_>,
    ) -> PyResult<Py<pyo3::types::PyDict>> {
        let mut candidate = self.inner.clone_for_staging();
        let report = py
            .detach(|| candidate.sign(private_key, certificate))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = oxml_py_support::signature_report_to_py(py, &report)?;
        let prepared =
            self.prepare_word_revision(py, &candidate, "Document.sign", WordPublication::Signing)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(result)
    }

    /// Verify serialized current content, without publishing state or asserting chain trust.
    fn verify_signatures(&self, py: Python<'_>) -> PyResult<Py<PyTuple>> {
        let reports = py
            .detach(|| {
                let mut current = self.inner.clone_for_staging();
                let bytes = current.to_bytes()?;
                rdocx::Document::from_bytes(&bytes)?
                    .verify_signatures()
                    .map_err(rdocx::Error::from)
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let reports = reports
            .iter()
            .map(|report| oxml_py_support::signature_report_to_py(py, report))
            .collect::<PyResult<Vec<_>>>()?;
        Ok(PyTuple::new(py, reports)?.unbind())
    }

    fn save(&mut self, path: &Bound<'_, PyAny>, py: Python<'_>) -> PyResult<()> {
        if let Ok(path) = path.extract::<PathBuf>() {
            if path
                .extension()
                .and_then(|extension| extension.to_str())
                .is_some_and(|extension| extension.eq_ignore_ascii_case("pdf"))
            {
                return Err(PyValueError::new_err(
                    "use to_pdf() to export a PDF instead of save()",
                ));
            }
            return py
                .detach(|| self.inner.save(path))
                .map_err(|error| rdocx_to_pyerr(py, error));
        }
        let write = path.getattr("write").map_err(|_| PyTypeError::new_err(
            "save requires a filesystem path or binary writable stream; use stream.write(document.to_bytes())",
        ))?;
        // Only serialization detaches. The write callback and its count
        // check run attached, under the same mutable root guard.
        let bytes = py
            .detach(|| {
                #[cfg(test)]
                fx304_native_mark("word-stream-save", true);
                let bytes = self.inner.to_bytes();
                #[cfg(test)]
                fx304_native_mark("word-stream-save", false);
                bytes
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let written = write.call1((PyBytes::new(py, &bytes),))?;
        if written.extract::<usize>().ok() != Some(bytes.len()) {
            return Err(pyo3::exceptions::PyOSError::new_err(
                "binary stream write returned a short or invalid byte count",
            ));
        }
        Ok(())
    }

    #[pyo3(name = "to_bytes")]
    fn serialize<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        py.detach(|| self.inner.to_bytes())
            .map(|bytes| PyBytes::new(py, &bytes))
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn to_html(&self, py: Python<'_>) -> String {
        py.detach(|| self.inner.to_html())
    }
    fn to_markdown(&self, py: Python<'_>) -> String {
        py.detach(|| self.inner.to_markdown())
    }
    fn text(&self, py: Python<'_>) -> String {
        py.detach(|| self.inner.text_report().text)
    }
    fn text_report(&self, py: Python<'_>) -> PyTextReport {
        py.detach(|| self.inner.text_report()).into()
    }
    fn word_count(&self) -> usize {
        self.inner.word_count()
    }
    #[pyo3(signature = (*, include_spaces = true))]
    fn character_count(&self, include_spaces: bool) -> usize {
        self.inner.character_count(include_spaces)
    }
    fn validate(&self, py: Python<'_>) -> PyResult<PyValidationReport> {
        py.detach(|| self.inner.validate())
            .map(Into::into)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }
    fn to_odt(&self, py: Python<'_>) -> PyResult<PyOdtExportResult> {
        let result = py
            .detach(|| self.inner.to_odt_bytes())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(PyOdtExportResult {
            bytes: result.bytes,
            diagnostics: result
                .diagnostics
                .into_iter()
                .map(|d| PyOdtDiagnostic {
                    path: d.path,
                    message: d.message,
                })
                .collect(),
        })
    }
    fn to_rtf(&self, py: Python<'_>) -> PyResult<PyRtfExportResult> {
        let result = py
            .detach(|| self.inner.to_rtf_bytes())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(PyRtfExportResult {
            bytes: result.bytes,
            diagnostics: result
                .diagnostics
                .into_iter()
                .map(|d| PyRtfDiagnostic {
                    offset: d.offset,
                    destination: d.destination,
                    message: d.message,
                })
                .collect(),
        })
    }
    fn to_epub(&self, py: Python<'_>) -> PyResult<PyEpubExportResult> {
        let result = py
            .detach(|| self.inner.to_epub_bytes())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(PyEpubExportResult {
            bytes: result.bytes,
            diagnostics: result
                .diagnostics
                .into_iter()
                .map(|d| PyEpubDiagnostic {
                    path: d.path,
                    message: d.message,
                })
                .collect(),
        })
    }
    #[pyo3(signature = (*, fonts = None, font_dir = None, font_dirs = None, system_fonts = false))]
    fn page_count<'py>(
        &self,
        py: Python<'py>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
    ) -> PyResult<usize> {
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let options = rdocx::RenderOptions {
            use_system_fonts: system_fonts,
            ..rdocx::RenderOptions::default()
        };
        py.detach(|| match refs.as_deref() {
            None if system_fonts => self
                .inner
                .layout_with_options(options)
                .map(|layout| layout.layout.pages.len()),
            None => self
                .inner
                .layout_deterministic()
                .map(|layout| layout.layout.pages.len()),
            Some(fonts) if system_fonts => {
                // Feature-off gate for this nonempty system request.
                self.inner.layout_with_options(options)?;
                self.inner
                    .layout_with_additional_fonts_and_options(fonts, options)
                    .map(|layout| layout.layout.pages.len())
            }
            Some(fonts) => self
                .inner
                .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)
                .map(|layout| layout.layout.pages.len()),
        })
        .map_err(|error| rdocx_to_pyerr(py, error))
    }
    #[pyo3(signature = (data, *, grammar_version=None))]
    fn render_template(
        &mut self,
        py: Python<'_>,
        data: &Bound<'_, PyAny>,
        grammar_version: Option<u32>,
    ) -> PyResult<usize> {
        if !data.is_instance_of::<PyDict>() {
            return Err(PyTypeError::new_err(
                "render_template data must be a dict with string keys",
            ));
        }
        let data = template_value(data, "data", &mut Vec::new())?;
        let before = self
            .inner
            .to_bytes()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut candidate = self.inner.clone_for_staging();
        let count = py
            .detach(|| match grammar_version {
                None => candidate.render_template(&data),
                Some(version) => candidate.render_template_versioned(&data, version),
            })
            .map_err(|error| template_render_pyerr(py, error))?;
        let after = candidate
            .to_bytes()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if after != before {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.render_template",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(count)
    }

    fn validate_form<'py>(
        &self,
        py: Python<'py>,
        rules: &Bound<'_, PyAny>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let rules = copied_rules(py, rules)?;
        let issues = self
            .inner
            .validate_form(&rules)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let issues = issues
            .into_iter()
            .map(|issue| issue_to_py(py, issue))
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, issues)
    }

    fn fill_form(
        &mut self,
        py: Python<'_>,
        rules: &Bound<'_, PyAny>,
        assignments: &Bound<'_, PyAny>,
    ) -> PyResult<Py<PyTuple>> {
        let rules = copied_rules(py, rules)?;
        let assignments = copied_assignments(py, assignments)?;
        let mut candidate = self.inner.clone_for_staging();
        let counts = candidate
            .fill_form(&rules, &assignments)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = PyTuple::new(py, counts)?.unbind();
        self.publish_form_candidate(
            py,
            candidate,
            "Document.fill_form",
            WordPublication::ModernFormValues,
        )?;
        Ok(result)
    }

    fn reset_form(&mut self, py: Python<'_>, rules: &Bound<'_, PyAny>) -> PyResult<Py<PyTuple>> {
        let rules = copied_rules(py, rules)?;
        let mut candidate = self.inner.clone_for_staging();
        let counts = candidate
            .reset_form(&rules)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = PyTuple::new(py, counts)?.unbind();
        self.publish_form_candidate(
            py,
            candidate,
            "Document.reset_form",
            WordPublication::ModernFormValues,
        )?;
        Ok(result)
    }

    fn protect_form(
        &mut self,
        py: Python<'_>,
        rules: &Bound<'_, PyAny>,
        protection: &PyDocumentProtection,
    ) -> PyResult<()> {
        let rules = copied_rules(py, rules)?;
        let protection = protection.inner.clone();
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .protect_form(&rules, protection)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_form_candidate(
            py,
            candidate,
            "Document.protect_form",
            WordPublication::ModernFormValues,
        )?;
        Ok(())
    }

    #[getter]
    fn document_protection(&self) -> Option<PyDocumentProtection> {
        self.inner
            .document_protection()
            .cloned()
            .map(|inner| PyDocumentProtection { inner })
    }

    fn set_document_protection(
        &mut self,
        py: Python<'_>,
        value: &PyDocumentProtection,
    ) -> PyResult<()> {
        let value = value.inner.clone();
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_document_protection(value)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_form_candidate(
            py,
            candidate,
            "Document.set_document_protection",
            WordPublication::ModernFormValues,
        )?;
        Ok(())
    }

    fn remove_document_protection(
        &mut self,
        py: Python<'_>,
    ) -> PyResult<Option<Py<PyDocumentProtection>>> {
        // Py::new runs before publication. Allocation failure here is a source
        // ordering counterfactual, not an observed allocation RED.
        let snapshot = self
            .inner
            .document_protection()
            .cloned()
            .map(|inner| Py::new(py, PyDocumentProtection { inner }))
            .transpose()?;
        let mut candidate = self.inner.clone_for_staging();
        let removed = candidate
            .remove_document_protection()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if removed.is_none() {
            return Ok(None);
        }
        self.publish_form_candidate(
            py,
            candidate,
            "Document.remove_document_protection",
            WordPublication::ModernFormValues,
        )?;
        Ok(snapshot)
    }

    #[pyo3(
        signature = (range, *, editor=None, group=None),
        text_signature = "($self, range, *, editor=None, group=None)"
    )]
    fn add_story_permission_range(
        &mut self,
        py: Python<'_>,
        range: &Bound<'_, PyAny>,
        editor: Option<String>,
        group: Option<String>,
    ) -> PyResult<Py<PyInt>> {
        let range = range
            .cast::<PyStoryRunRange>()
            .map_err(|_| PyTypeError::new_err("range must be a StoryRunRange"))?;
        let range = range.borrow();
        let start = rdocx::StoryRunPosition {
            location: self.native_location(py, &range.start.item)?,
            run_index: range.start.run_index,
        };
        let end = rdocx::StoryRunPosition {
            location: self.native_location(py, &range.end.item)?,
            run_index: range.end.run_index,
        };
        drop(range);
        let mut candidate = self.inner.clone_for_staging();
        let id = candidate
            .add_story_permission_range(
                editor.as_deref(),
                group.as_deref(),
                rdocx::StoryRunRange { start, end },
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let id = id.into_pyobject(py)?.unbind();
        self.publish_api_candidate(py, candidate, "Document.add_story_permission_range")?;
        Ok(id)
    }

    fn bind_content_controls(
        &mut self,
        py: Python<'_>,
        values: &Bound<'_, PyDict>,
    ) -> PyResult<Py<PyInt>> {
        let values = values
            .iter()
            .map(|(key, value)| Ok((key.extract::<String>()?, value.extract::<String>()?)))
            .collect::<PyResult<HashMap<_, _>>>()?;
        let mut candidate = self.inner.clone_for_staging();
        let count = py
            .detach(|| candidate.bind_content_controls(&values))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = count.into_pyobject(py)?.unbind();
        self.publish_form_candidate(
            py,
            candidate,
            "Document.bind_content_controls",
            WordPublication::FormValues,
        )?;
        Ok(result)
    }

    fn legacy_form_fields<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let fields = self
            .inner
            .legacy_form_fields_with_defaults()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let fields = fields
            .into_iter()
            .map(|(field, default_value)| {
                Py::new(py, PyLegacyFormField::from_info(py, field, default_value)?)
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, fields)
    }

    fn insert_legacy_form_field(
        &mut self,
        py: Python<'_>,
        position: &Bound<'_, PyAny>,
        definition: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let definition = definition.cast::<PyLegacyFormFieldDefinition>()?.borrow();
        let position = position.cast::<PyStoryRunPosition>()?.borrow();
        let field = definition.field();
        let mut candidate = self.inner.clone_for_staging();
        let location = self.native_location(py, &position.item)?;
        let native = rdocx::StoryRunPosition {
            location,
            run_index: position.run_index,
        };
        py.detach(|| candidate.insert_field(&native, field))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.insert_legacy_form_field")?;
        Ok(())
    }

    #[pyo3(signature = (name, value, *, source_part=None, ordinal=None))]
    fn set_legacy_form_field_value(
        &mut self,
        py: Python<'_>,
        name: Option<&str>,
        value: &Bound<'_, PyAny>,
        source_part: Option<&str>,
        ordinal: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<Py<PyLegacyFormField>> {
        let ordinal = ordinal
            .map(|value| {
                if !value.is_instance_of::<PyInt>() || value.is_instance_of::<PyBool>() {
                    return Err(PyTypeError::new_err(
                        "legacy field ordinal must be a nonnegative int, not bool",
                    ));
                }
                value.extract::<usize>()
            })
            .transpose()?;
        if source_part.is_some() != ordinal.is_some() {
            return Err(PyValueError::new_err(
                "source_part and ordinal must be supplied together",
            ));
        }
        if source_part.is_none() && name.is_none() {
            return Err(PyValueError::new_err(
                "name is required without source_part and ordinal",
            ));
        }
        let fields = self
            .inner
            .legacy_form_fields()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut matches = fields.into_iter().filter(|field| {
            if let (Some(part), Some(ordinal)) = (source_part, ordinal) {
                field.source_part == part
                    && field.ordinal == ordinal
                    && name.is_none_or(|name| field.name.as_deref() == Some(name))
            } else {
                field.name.as_deref() == name
            }
        });
        let field = matches
            .next()
            .ok_or_else(|| PyValueError::new_err("unknown or stale legacy form field identity"))?;
        if matches.next().is_some() {
            return Err(PyValueError::new_err(
                "ambiguous legacy form field name; supply source_part and ordinal",
            ));
        }
        let value = match field.kind {
            rdocx::LegacyFormFieldKind::TextInput => {
                rdocx::LegacyFormFieldValue::Text(value.extract::<String>()?)
            }
            rdocx::LegacyFormFieldKind::CheckBox => {
                if !value.is_instance_of::<PyBool>() {
                    return Err(PyTypeError::new_err("legacy checkbox requires bool"));
                }
                rdocx::LegacyFormFieldValue::Checked(value.extract::<bool>()?)
            }
            rdocx::LegacyFormFieldKind::DropDownList => {
                if !value.is_instance_of::<PyInt>() || value.is_instance_of::<PyBool>() {
                    return Err(PyTypeError::new_err(format!(
                        "legacy dropdown received {}. Use a nonnegative integer index, not bool, from document.legacy_form_fields() snapshot choices",
                        value.get_type().name()?,
                    )));
                }
                rdocx::LegacyFormFieldValue::SelectedIndex(value.extract::<usize>()?)
            }
        };
        let mut candidate = self.inner.clone_for_staging();
        let reopened = py
            .detach(|| {
                candidate.set_legacy_form_field_value(&field.source_part, field.ordinal, value)
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let default_value = candidate
            .legacy_form_fields_with_defaults()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .find(|(info, _)| {
                info.source_part == reopened.source_part && info.ordinal == reopened.ordinal
            })
            .map(|(_, default_value)| default_value)
            .ok_or_else(|| PyValueError::new_err("legacy form identity did not survive reopen"))?;
        let prepared = Py::new(
            py,
            PyLegacyFormField::from_info(py, reopened, default_value)?,
        )?;
        self.publish_form_candidate(
            py,
            candidate,
            "Document.set_legacy_form_field_value",
            WordPublication::FormValues,
        )?;
        Ok(prepared)
    }

    fn content_controls<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(
            py,
            self.inner
                .content_controls()
                .into_iter()
                .map(PyContentControl::from),
        )
    }
    fn set_content_control_value_by_tag(
        &mut self,
        py: Python<'_>,
        tag: &str,
        value: &str,
    ) -> PyResult<usize> {
        self.set_control_value(py, tag, value, true)
    }
    fn fill_content_control_tags<'py>(
        &mut self,
        py: Python<'py>,
        pairs: Vec<(String, String)>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let pairs = pairs
            .iter()
            .map(|(tag, value)| (tag.as_str(), value.as_str()))
            .collect::<Vec<_>>();
        let mut candidate = self.inner.clone_for_staging();
        let counts = py
            .detach(|| candidate.fill_content_control_tags(&pairs))
            .map_err(|error| rdocx_to_pyerr(py, error))?;

        let result = PyTuple::new(py, counts)?;
        self.publish_api_candidate(py, candidate, "Document.fill_content_control_tags")?;

        Ok(result)
    }

    #[allow(clippy::too_many_arguments)] // Q21 keeps each public operand explicit.
    #[pyo3(signature = (destination, placement, kind, tag=None, alias=None, lock=None, appearance=None, placeholder=None))]
    fn insert_content_control(
        &mut self,
        py: Python<'_>,
        destination: PyRef<'_, PyContentLocation>,
        placement: &str,
        kind: &str,
        tag: Option<String>,
        alias: Option<String>,
        lock: Option<String>,
        appearance: Option<String>,
        placeholder: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let destination = destination.native(py, self)?;
        let spec = rdocx::ContentControlSpec {
            placement: content_control_placement_from_name(placement)?,
            kind: content_control_kind_from_name(kind)?,
            tag,
            alias,
            lock: lock
                .as_deref()
                .map(content_control_lock_from_name)
                .transpose()?,
            appearance: appearance
                .as_deref()
                .map(content_control_appearance_from_name)
                .transpose()?,
            placeholder: optional_python_bool(placeholder, "placeholder")?,
        };
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.insert_content_control(&destination, spec))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.insert_content_control")
    }

    #[pyo3(signature = (location, tag=None))]
    fn set_content_control_tag(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        tag: Option<String>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_tag",
            |document, location| document.set_content_control_tag(location, tag.as_deref()),
        )
    }

    #[pyo3(signature = (location, alias=None))]
    fn set_content_control_alias(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        alias: Option<String>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_alias",
            |document, location| document.set_content_control_alias(location, alias.as_deref()),
        )
    }

    #[pyo3(signature = (location, lock=None))]
    fn set_content_control_lock(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        lock: Option<String>,
    ) -> PyResult<()> {
        let lock = lock
            .as_deref()
            .map(content_control_lock_from_name)
            .transpose()?;
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_lock",
            |document, location| document.set_content_control_lock(location, lock),
        )
    }

    #[pyo3(signature = (location, appearance=None))]
    fn set_content_control_appearance(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        appearance: Option<String>,
    ) -> PyResult<()> {
        let appearance = appearance
            .as_deref()
            .map(content_control_appearance_from_name)
            .transpose()?;
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_appearance",
            |document, location| document.set_content_control_appearance(location, appearance),
        )
    }

    #[pyo3(signature = (location, placeholder=None))]
    fn set_content_control_placeholder(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        placeholder: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let placeholder = optional_python_bool(placeholder, "placeholder")?;
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_placeholder",
            |document, location| document.set_content_control_placeholder(location, placeholder),
        )
    }

    fn remove_content_control(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.remove_content_control",
            |document, location| document.remove_content_control(location),
        )
    }

    fn unwrap_content_control(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.unwrap_content_control",
            |document, location| document.unwrap_content_control(location),
        )
    }

    fn move_content_control(
        &mut self,
        py: Python<'_>,
        source: PyRef<'_, PyContentLocation>,
        destination: PyRef<'_, PyContentLocation>,
    ) -> PyResult<()> {
        let source = source.native(py, self)?;
        let destination = destination.native(py, self)?;
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.move_content_control(&source, &destination))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.move_content_control")
    }

    fn clone_content_control(
        &mut self,
        py: Python<'_>,
        source: PyRef<'_, PyContentLocation>,
        destination: PyRef<'_, PyContentLocation>,
    ) -> PyResult<()> {
        let source = source.native(py, self)?;
        let destination = destination.native(py, self)?;
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.clone_content_control(&source, &destination))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.clone_content_control")
    }

    fn set_content_control_type(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        payload: PyRef<'_, PyContentControlTypePayload>,
    ) -> PyResult<()> {
        let payload = payload.inner.clone();
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_type",
            move |document, location| document.set_content_control_type(location, payload),
        )
    }

    fn repeat_content_control(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.repeat_content_control",
            |document, location| document.repeat_content_control(location),
        )
    }

    #[pyo3(signature = (item_xml, schema_uris=Vec::new()), text_signature = "($self, item_xml, schema_uris=())")]
    fn add_custom_xml_store(
        &mut self,
        py: Python<'_>,
        item_xml: &[u8],
        schema_uris: Vec<String>,
    ) -> PyResult<String> {
        let mut candidate = self.inner.clone_for_staging();
        let item_id = py
            .detach(|| {
                let uris = schema_uris.iter().map(String::as_str).collect::<Vec<_>>();
                candidate.add_custom_xml_store(item_xml, &uris)
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.add_custom_xml_store")?;
        Ok(item_id)
    }

    #[pyo3(signature = (location, store_item_id, xpath, prefix_mappings=None))]
    fn set_content_control_binding(
        &mut self,
        py: Python<'_>,
        location: PyRef<'_, PyContentLocation>,
        store_item_id: String,
        xpath: String,
        prefix_mappings: Option<String>,
    ) -> PyResult<()> {
        self.edit_content_control(
            py,
            &location,
            "Document.set_content_control_binding",
            move |document, location| {
                document.set_content_control_binding(
                    location,
                    &store_item_id,
                    &xpath,
                    prefix_mappings.as_deref(),
                )
            },
        )
    }

    fn set_content_control_value_by_alias(
        &mut self,
        py: Python<'_>,
        alias: &str,
        value: &str,
    ) -> PyResult<usize> {
        self.set_control_value(py, alias, value, false)
    }
    #[pyo3(signature = (destination, fragment, *, policy=None))]
    fn import_fragment(
        &mut self,
        py: Python<'_>,
        destination: PyRef<'_, PyContentLocation>,
        fragment: PyRef<'_, PyDocumentFragment>,
        policy: Option<PyRef<'_, PyFragmentConflictPolicy>>,
    ) -> PyResult<()> {
        let destination = destination.native(py, self)?;
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .import_fragment(
                &destination,
                &fragment.inner,
                policy.map(|p| p.inner).unwrap_or_default(),
            )
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.import_fragment")
    }
    #[pyo3(signature = (other, *, at, policy=None))]
    fn insert_document(
        &mut self,
        py: Python<'_>,
        other: PyRef<'_, PyDocument>,
        at: &Bound<'_, PyAny>,
        policy: Option<PyRef<'_, PyFragmentConflictPolicy>>,
    ) -> PyResult<()> {
        if at.is_instance_of::<PyBool>() {
            return Err(PyTypeError::new_err(
                "at must be a physical body index, not bool",
            ));
        }
        let at = at.extract::<usize>()?;
        let destination = self.body_location(py, at)?;
        if other.inner.content_count() == 0 {
            return Ok(());
        }
        let start = other.body_location(py, 0)?;
        let end = rdocx::ContentLocation::end(other.body_story(py)?);
        let fragment = rdocx::DocumentFragment::from_range(&other.inner, &start, &end, false)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .import_fragment(
                &destination,
                &fragment,
                rdocx::FragmentConflictPolicy::for_insert_document(policy.map(|p| p.inner)),
            )
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.insert_document")
    }
    #[getter]
    fn custom_properties(slf: Py<Self>) -> PyCustomProperties {
        PyCustomProperties { document: slf }
    }
    #[getter]
    fn app_properties(slf: Py<Self>) -> PyAppProperties {
        PyAppProperties { document: slf }
    }

    #[getter]
    fn core_properties(slf: Py<Self>, py: Python<'_>) -> PyResult<Py<PyCoreProperties>> {
        Py::new(py, PyCoreProperties { document: slf })
    }

    #[getter]
    fn update_fields_on_open(&self) -> Option<bool> {
        self.inner.update_fields_on_open()
    }

    #[setter]
    fn set_update_fields_on_open(&mut self, py: Python<'_>, value: Option<bool>) -> PyResult<()> {
        self.inner
            .set_update_fields_on_open(value)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn image_data<'py>(
        &self,
        py: Python<'py>,
        relationship_id: &str,
    ) -> Option<Bound<'py, PyBytes>> {
        self.inner
            .image_data(relationship_id)
            .map(|bytes| PyBytes::new(py, &bytes))
    }

    fn replace_image(
        &mut self,
        py: Python<'_>,
        relationship_id: &str,
        data: &[u8],
    ) -> PyResult<()> {
        // No content moves, so live handles stay valid.
        self.inner
            .replace_image(relationship_id, data)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn replace_image_for_story(
        &mut self,
        py: Python<'_>,
        story: PyRef<'_, PyStory>,
        relationship_id: &str,
        data: &[u8],
    ) -> PyResult<()> {
        let story = self.native_story(py, &story)?;
        self.inner
            .replace_image_for_story(&story, relationship_id, data)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (paragraph, heading, text, *, tooltip=None))]
    fn add_heading_hyperlink(
        slf: Py<Self>,
        py: Python<'_>,
        paragraph: PyRef<'_, PyParagraph>,
        heading: PyRef<'_, PyParagraph>,
        text: &str,
        tooltip: Option<&str>,
    ) -> PyResult<Py<crate::run::PyRun>> {
        if !paragraph.belongs_to(py, &slf) || !heading.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "heading hyperlink paragraphs belong to a different document",
            ));
        }
        let source = paragraph.validate(py)?;
        let destination = heading.validate(py)?;
        let mut document = slf.try_borrow_mut(py)?;
        let source = source
            .native(&document.inner)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let destination = destination
            .native(&document.inner)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut candidate = document.inner.clone_for_staging();
        let position = candidate
            .add_heading_hyperlink_at(&source, &destination, text, tooltip)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let run_path = candidate
            .read_story_paragraph(&position.location, |p| p.run_path(position.run_index))
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .ok_or_else(|| PyIndexError::new_err("heading link run was not found"))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_heading_hyperlink",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(
                &prepared.revision,
                smallvec![
                    PathSeg::Para(*position.location.index_path().last().unwrap_or(&0)),
                    PathSeg::Run(position.run_index)
                ],
            )
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            crate::run::PyRun::new(slf.clone_ref(py), path, run_path, Some(position.location))
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    /// Frozen snapshots distinguish physical drawings of the same media.
    fn pictures<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.ensure_word_authority(py)?;
        let values = self
            .inner
            .pictures()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .map(|inner| {
                Py::new(
                    py,
                    PyPicture {
                        inner,
                        binding: self.capture_snapshot(smallvec![])?,
                    },
                )
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, values)
    }

    fn set_picture_size(
        &mut self,
        py: Python<'_>,
        picture: PyRef<'_, PyPicture>,
        width: &Bound<'_, PyAny>,
        height: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        picture
            .binding
            .validate_scopes(
                &self.revisions,
                "picture",
                "Re-fetch it with document.pictures().",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
        if picture.binding.revision != self.revisions.current() {
            return Err(crate::stale_to_pyerr(
                py,
                StaleElementError {
                    element_kind: "picture".into(),
                    captured_revision: picture.binding.revision,
                    current_revision: self.revisions.current(),
                    recovery_hint: "Re-fetch it with document.pictures().".into(),
                },
            ));
        }
        let width = checked_section_length(Some(width), "picture width")?.unwrap();
        let height = checked_section_length(Some(height), "picture height")?.unwrap();
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_picture_size_at(
                &picture.inner,
                rdocx::Length::emu(width),
                rdocx::Length::emu(height),
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if (width, height) == (picture.inner.width, picture.inner.height) {
            return Ok(());
        }
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_picture_size",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn set_picture_sizes_for_relationship(
        &mut self,
        py: Python<'_>,
        relationship_id: &str,
        width: i64,
        height: i64,
    ) -> PyResult<usize> {
        // No content moves, so live handles stay valid.
        py.detach(|| {
            self.inner.set_picture_size(
                relationship_id,
                rdocx::Length::emu(width),
                rdocx::Length::emu(height),
            )
        })
        .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn split_run(
        slf: Py<Self>,
        py: Python<'_>,
        body_index: &Bound<'_, PyAny>,
        run_index: usize,
        character_offset: usize,
    ) -> PyResult<usize> {
        let Ok(paragraph) = body_index.cast::<PyParagraph>() else {
            // An integer is the direct body index, as in `RunPosition`.
            let body_index = body_index.extract::<usize>().map_err(|error| {
                if error.is_instance_of::<PyTypeError>(py) {
                    PyTypeError::new_err("body_index must be an int or a Paragraph handle")
                } else {
                    error
                }
            })?;
            return slf.try_borrow_mut(py)?.split_body_run(
                py,
                body_index,
                run_index,
                character_offset,
            );
        };
        let paragraph = paragraph.borrow();
        if !paragraph.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "paragraph handle belongs to a different document",
            ));
        }
        // A cell handle counts paragraphs inside cell content controls, which
        // `Cell::paragraph_mut` does not, so it could name another paragraph.
        let ParagraphLocation::Body(paragraph_index) = paragraph.validate(py)? else {
            return Err(PyValueError::new_err(
                "split_run does not accept a table cell paragraph handle",
            ));
        };
        let mut document = slf.try_borrow_mut(py)?;
        if let Some(body_index) = document.inner.content_index_of_paragraph(paragraph_index) {
            return document.split_body_run(py, body_index, run_index, character_offset);
        }
        // A paragraph inside a block content control has no direct body index.
        let run_count = |document: &rdocx::Document| {
            document
                .paragraph(paragraph_index)
                .map(|paragraph| paragraph.run_count())
        };
        let before = run_count(&document.inner);
        let mut candidate = document.inner.clone_for_staging();
        let boundary = candidate
            .paragraph_mut(paragraph_index)
            .ok_or_else(|| PyIndexError::new_err("paragraph index out of range"))?
            .split_run(run_index, character_offset)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if run_count(&candidate) != before {
            let prepared = document.prepare_word_revision(
                py,
                &candidate,
                "Document.split_run",
                crate::document::WordPublication::Conservative,
            )?;
            document.commit_word_revision(prepared)?;
            document.install_inner(candidate);
        }
        Ok(boundary)
    }

    #[pyo3(signature = (*, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn to_pdf<'py>(
        &self,
        py: Python<'py>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<Bound<'py, PyBytes>> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        py.detach(|| match font_refs.as_deref() {
            None if system_fonts => self.inner.to_pdf_with_options(options),
            None => self.inner.to_pdf_deterministic_with_options(options),
            Some(fonts) if system_fonts => self
                .inner
                .to_pdf_with_diagnostics(fonts, options)
                .map(|(bytes, _)| bytes),
            Some(fonts) => {
                let layout = self
                    .inner
                    .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                oxml_pdf::render_to_pdf_checked(&layout.layout).map_err(rdocx::Error::from)
            }
        })
        .map(|bytes| PyBytes::new(py, &bytes))
        .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (*, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn to_pdf_with_diagnostics<'py>(
        &self,
        py: Python<'py>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<(Bound<'py, PyBytes>, Bound<'py, PyTuple>)> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let (payload, diagnostics) = py
            .detach(|| match font_refs.as_deref() {
                None => self.inner.to_pdf_with_diagnostics(&[], options),
                Some(fonts) if system_fonts => self.inner.to_pdf_with_diagnostics(fonts, options),
                Some(fonts) => {
                    let layout = self
                        .inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                    let bytes = oxml_pdf::render_to_pdf_checked(&layout.layout)
                        .map_err(rdocx::Error::from)?;
                    Ok((bytes, layout.layout.diagnostics.clone()))
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let messages = PyTuple::new(py, diagnostics.iter().map(|d| d.message.as_str()))?;
        Ok((PyBytes::new(py, &payload), messages))
    }
    #[pyo3(signature = (profile = "pdfa-2b"))]
    fn to_pdfa_deterministic<'py>(
        &self,
        py: Python<'py>,
        profile: &str,
    ) -> PyResult<Bound<'py, PyBytes>> {
        let profile = match profile {
            "pdfa-2b" => rdocx::PdfConformance::PdfA2b,
            "pdfa-3b" => rdocx::PdfConformance::PdfA3b,
            _ => {
                return Err(PyValueError::new_err(format!(
                    "profile must be pdfa-2b or pdfa-3b, not {profile:?}"
                )));
            }
        };
        py.detach(|| self.inner.to_pdfa_deterministic(profile))
            .map(|bytes| PyBytes::new(py, &bytes))
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (page_index, dpi = 150.0, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn render_page_to_png<'py>(
        &self,
        py: Python<'py>,
        page_index: usize,
        dpi: f64,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<Option<Bound<'py, PyBytes>>> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        py.detach(|| match font_refs.as_deref() {
            None if system_fonts => self
                .inner
                .render_page_to_png_with_options(page_index, dpi, options),
            None => self
                .inner
                .render_page_to_png_deterministic_with_options(page_index, dpi, options),
            Some(fonts) if system_fonts => self
                .inner
                .render_page_to_png_with_diagnostics(page_index, dpi, fonts, options)
                .map(|(bytes, _)| bytes),
            Some(fonts) => {
                let layout = self
                    .inner
                    .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                Ok(oxml_pdf::render_page_to_png(
                    &layout.layout,
                    page_index,
                    dpi,
                ))
            }
        })
        .map(|bytes| bytes.map(|bytes| PyBytes::new(py, &bytes)))
        .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (page_index, dpi = 150.0, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn render_page_to_png_with_diagnostics<'py>(
        &self,
        py: Python<'py>,
        page_index: usize,
        dpi: f64,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<(Option<Bound<'py, PyBytes>>, Bound<'py, PyTuple>)> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let (payload, diagnostics) = py
            .detach(|| match font_refs.as_deref() {
                None => {
                    self.inner
                        .render_page_to_png_with_diagnostics(page_index, dpi, &[], options)
                }
                Some(fonts) if system_fonts => self
                    .inner
                    .render_page_to_png_with_diagnostics(page_index, dpi, fonts, options),
                Some(fonts) => {
                    let layout = self
                        .inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                    Ok((
                        oxml_pdf::render_page_to_png(&layout.layout, page_index, dpi),
                        layout.layout.diagnostics.clone(),
                    ))
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let messages = PyTuple::new(py, diagnostics.iter().map(|d| d.message.as_str()))?;
        Ok((payload.map(|bytes| PyBytes::new(py, &bytes)), messages))
    }
    #[pyo3(signature = (page_index, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false))]
    fn render_page_to_svg<'py>(
        &self,
        py: Python<'py>,
        page_index: usize,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
    ) -> PyResult<Option<PySvgRenderResult>> {
        let options = rdocx::RenderOptions {
            use_system_fonts: system_fonts,
            ..rdocx::RenderOptions::default()
        };
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let rendered = py
            .detach(|| match font_refs.as_deref() {
                None if system_fonts => self
                    .inner
                    .render_page_to_svg_with_options(page_index, options),
                None => self.inner.render_page_to_svg_deterministic(page_index),
                Some(fonts) if system_fonts => {
                    // Feature-off gate for this nonempty system request.
                    self.inner.layout_with_options(options)?;
                    self.inner
                        .render_page_to_svg_with_fonts_and_options(page_index, fonts, options)
                }
                Some(fonts) => {
                    let layout = self
                        .inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                    Ok(rdocx::render_page(&layout.layout, page_index))
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(rendered.map(|result| PySvgRenderResult {
            svg: result.svg,
            diagnostics: result
                .diagnostics
                .into_iter()
                .map(|diagnostic| PySvgDiagnostic {
                    path: diagnostic.path,
                    message: diagnostic.message,
                })
                .collect(),
        }))
    }

    #[pyo3(signature = (dpi = 150.0, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)] // Explicit public rendering keyword operands.
    fn render_all_pages<'py>(
        &self,
        py: Python<'py>,
        dpi: f64,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<Bound<'py, PyList>> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let pages = py
            .detach(|| match font_refs.as_deref() {
                None if system_fonts => self.inner.render_all_pages_with_options(dpi, options),
                None => {
                    let layout = self.inner.layout_deterministic_with_options(options)?;
                    Ok(oxml_pdf::render_all_pages(&layout.layout, dpi))
                }
                Some(fonts) if system_fonts => self
                    .inner
                    .render_all_pages_with_diagnostics(dpi, fonts, options)
                    .map(|(pages, _)| pages),
                Some(fonts) => {
                    let layout = self
                        .inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                    Ok(oxml_pdf::render_all_pages(&layout.layout, dpi))
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        PyList::new(py, pages.iter().map(|page| PyBytes::new(py, page)))
    }

    #[pyo3(signature = (cols = 3, rows = 3, dpi = 150.0, *, pages = None, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn render_thumbnail_grid<'py>(
        &self,
        py: Python<'py>,
        cols: usize,
        rows: usize,
        dpi: f64,
        pages: Option<Vec<usize>>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<Bound<'py, PyList>> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let sheets = py
            .detach(|| {
                let layout = match font_refs.as_deref() {
                    None if system_fonts => self.inner.layout_with_options(options)?,
                    None => self.inner.layout_deterministic_with_options(options)?,
                    Some(fonts) if system_fonts => {
                        self.inner.layout_with_options(options)?;
                        std::sync::Arc::new(
                            self.inner
                                .layout_with_additional_fonts_and_options(fonts, options)?,
                        )
                    }
                    Some(fonts) => std::sync::Arc::new(
                        self.inner
                            .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?,
                    ),
                };
                rdocx::Document::render_thumbnail_grid_from_layout(
                    &layout.layout,
                    pages.as_deref(),
                    cols,
                    rows,
                    dpi,
                )
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        PyList::new(py, sheets.iter().map(|sheet| PyBytes::new(py, sheet)))
    }

    #[pyo3(signature = (dpi = 150.0, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)] // Explicit public rendering keyword operands.
    fn render_all_pages_with_diagnostics<'py>(
        &self,
        py: Python<'py>,
        dpi: f64,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<(Bound<'py, PyList>, Bound<'py, PyTuple>)> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let (payload, diagnostics) = py
            .detach(|| match font_refs.as_deref() {
                None => self
                    .inner
                    .render_all_pages_with_diagnostics(dpi, &[], options),
                Some(fonts) if system_fonts => self
                    .inner
                    .render_all_pages_with_diagnostics(dpi, fonts, options),
                Some(fonts) => {
                    let layout = self
                        .inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                    Ok((
                        oxml_pdf::render_all_pages(&layout.layout, dpi),
                        layout.layout.diagnostics.clone(),
                    ))
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let messages = PyTuple::new(py, diagnostics.iter().map(|d| d.message.as_str()))?;
        Ok((
            PyList::new(py, payload.iter().map(|bytes| PyBytes::new(py, bytes)))?,
            messages,
        ))
    }
    #[pyo3(signature = (*, dpi = 150.0, format = "png", quality = 90, transparent = false, pages = None, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn render_pages<'py>(
        &self,
        py: Python<'py>,
        dpi: f64,
        format: &str,
        quality: u8,
        transparent: bool,
        pages: Option<Vec<usize>>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<Py<PyAny>> {
        // The twin selects page indices from the exact layout it paints.
        // Reuse that path so caller fonts cannot leave stale page bounds.
        self.render_pages_with_diagnostics(
            py,
            dpi,
            format,
            quality,
            transparent,
            pages,
            fonts,
            font_dir,
            font_dirs,
            system_fonts,
            revision_view,
            revision_style,
        )
        .map(|(payload, _)| payload)
    }

    #[pyo3(signature = (*, dpi = 150.0, format = "png", quality = 90, transparent = false, pages = None, fonts = None, font_dir = None, font_dirs = None, system_fonts = false, revision_view = "accepted", revision_style = "plain"))]
    #[allow(clippy::too_many_arguments)]
    fn render_pages_with_diagnostics<'py>(
        &self,
        py: Python<'py>,
        dpi: f64,
        format: &str,
        quality: u8,
        transparent: bool,
        pages: Option<Vec<usize>>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
        revision_view: &str,
        revision_style: &str,
    ) -> PyResult<(Py<PyAny>, Bound<'py, PyTuple>)> {
        let mut options = parse_render_options(revision_view, revision_style)?;
        options.use_system_fonts = system_fonts;
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let (rendered, diagnostics) = py
            .detach(|| {
                let format = parse_raster_format(format, quality, transparent)?;
                let raster = rdocx::RasterOptions { dpi, format };
                match font_refs.as_deref() {
                    None => self.inner.render_pages_with_diagnostics(
                        pages.as_deref(),
                        raster,
                        &[],
                        options,
                    ),
                    Some(fonts) if system_fonts => self.inner.render_pages_with_diagnostics(
                        pages.as_deref(),
                        raster,
                        fonts,
                        options,
                    ),
                    Some(fonts) => {
                        let layout = self
                            .inner
                            .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?;
                        let all_pages;
                        let selected = match pages.as_deref() {
                            Some(selected) => selected,
                            None => {
                                all_pages = (0..layout.layout.pages.len()).collect::<Vec<_>>();
                                &all_pages
                            }
                        };
                        let output = oxml_pdf::render_pages(&layout.layout, selected, raster)
                            .map_err(rdocx::Error::Raster)?;
                        Ok((output, layout.layout.diagnostics.clone()))
                    }
                }
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let payload = match rendered {
            rdocx::RasterOutput::SeparatePages(pages) => {
                PyList::new(py, pages.iter().map(|bytes| PyBytes::new(py, bytes)))?
                    .into_any()
                    .unbind()
            }
            rdocx::RasterOutput::MultiPageTiff(bytes) => {
                PyBytes::new(py, &bytes).into_any().unbind()
            }
        };
        let messages = PyTuple::new(py, diagnostics.iter().map(|d| d.message.as_str()))?;
        Ok((payload, messages))
    }
    #[pyo3(signature = (
        edited,
        author,
        timestamp,
        *,
        granularity = "run",
        ignore_formatting = false,
        ignore_whitespace = false,
        ignore_fields = false,
        ignore_comments = false,
        ignored_stories = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn compare<'py>(
        &mut self,
        edited: &PyDocument,
        author: &str,
        timestamp: &str,
        py: Python<'py>,
        granularity: &str,
        ignore_formatting: bool,
        ignore_whitespace: bool,
        ignore_fields: bool,
        ignore_comments: bool,
        ignored_stories: Option<Vec<String>>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let mut candidate = self.inner.clone_for_staging();
        let (diagnostics, changed) = py
            .detach(|| {
                let options = rdocx::ComparisonOptions {
                    granularity: parse_comparison_granularity(granularity)?,
                    ignore_formatting,
                    ignore_whitespace,
                    ignore_fields,
                    ignore_comments,
                    ignored_stories: ignored_stories
                        .iter()
                        .flatten()
                        .map(|name| parse_comparison_story(name))
                        .collect::<rdocx::Result<_>>()?,
                };
                let before = candidate.to_bytes()?;
                let diagnostics =
                    candidate.compare_with_options(&edited.inner, author, timestamp, &options)?;
                let changed = candidate.to_bytes()? != before;
                Ok::<_, rdocx::Error>((diagnostics, changed))
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = PyTuple::new(
            py,
            diagnostics.into_iter().map(|item| PyComparisonDiagnostic {
                location: item.location,
                message: item.message,
            }),
        )?;
        if changed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.compare",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(result)
    }

    #[getter]
    fn comments<'py>(slf: &Bound<'py, Self>) -> PyResult<Bound<'py, PyTuple>> {
        let py = slf.py();
        let owner = std::sync::Arc::new(slf.clone().unbind());
        let mut this = slf.try_borrow_mut()?;
        this.ensure_word_authority(py)?;
        let mut anchors = this
            .inner
            .comment_anchor_snapshot_results()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut items = this
            .inner
            .standalone_story_item_snapshots()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .into_iter()
            .map(|item| (item.location().clone(), item))
            .collect::<HashMap<_, _>>();
        let records = this
            .inner
            .comments()
            .into_iter()
            .map(|comment| {
                let snapshot = anchors.remove(&comment.id()).ok_or_else(|| {
                    PyValueError::new_err(
                        "comment snapshot is missing its checked ownership record",
                    )
                })?;
                // A comment whose anchor cannot be read or placed keeps its
                // record. The reason is that comment's issue.
                let (anchor, anchor_text, anchor_issue) = match snapshot
                    .map_err(|error| error.to_string())
                    .and_then(|(range, text)| {
                        range
                            .map(|range| -> PyResult<PyStoryRunRange> {
                                Ok(PyStoryRunRange {
                                    start: this.comment_story_position(
                                        py,
                                        &range.start,
                                        &mut items,
                                        &owner,
                                    )?,
                                    end: this.comment_story_position(
                                        py, &range.end, &mut items, &owner,
                                    )?,
                                })
                            })
                            .transpose()
                            .map(|anchor| (anchor, text))
                            .map_err(|error| error.to_string())
                    }) {
                    Ok((anchor, text)) => (anchor, text, None),
                    Err(issue) => (None, None, Some(issue)),
                };
                Ok(PyComment {
                    id: comment.id(),
                    author: comment.author().map(str::to_owned),
                    initials: comment.initials().map(str::to_owned),
                    date: comment.date().map(str::to_owned),
                    text: comment.text(),
                    parent_id: comment.parent_id(),
                    resolved: comment.resolved(),
                    anchor_text,
                    anchor,
                    anchor_issue,
                })
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, records)
    }

    #[getter]
    fn sections<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let sections = self
            .inner
            .sections()
            .map(section_snapshot)
            .collect::<Vec<_>>();
        PyTuple::new(py, sections)
    }

    #[pyo3(signature = (
        index,
        *,
        orientation = None,
        page_width = None,
        page_height = None,
        margin_top = None,
        margin_right = None,
        margin_bottom = None,
        margin_left = None,
        gutter = None,
        column_count = None,
        column_spacing = None,
        page_number_start = None,
        header_distance = None,
        footer_distance = None,
        different_first_page = None,
        break_type = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn update_section(
        &mut self,
        py: Python<'_>,
        index: usize,
        orientation: Option<&str>,
        page_width: Option<Bound<'_, PyAny>>,
        page_height: Option<Bound<'_, PyAny>>,
        margin_top: Option<Bound<'_, PyAny>>,
        margin_right: Option<Bound<'_, PyAny>>,
        margin_bottom: Option<Bound<'_, PyAny>>,
        margin_left: Option<Bound<'_, PyAny>>,
        gutter: Option<Bound<'_, PyAny>>,
        column_count: Option<u32>,
        column_spacing: Option<Bound<'_, PyAny>>,
        page_number_start: Option<u32>,
        header_distance: Option<Bound<'_, PyAny>>,
        footer_distance: Option<Bound<'_, PyAny>>,
        different_first_page: Option<bool>,
        break_type: Option<&str>,
    ) -> PyResult<PySection> {
        let page_width = checked_update_section_length(py, page_width.as_ref(), "page_width")?;
        let page_height = checked_update_section_length(py, page_height.as_ref(), "page_height")?;
        let margin_top = checked_update_section_length(py, margin_top.as_ref(), "margin_top")?;
        let margin_right =
            checked_update_section_length(py, margin_right.as_ref(), "margin_right")?;
        let margin_bottom =
            checked_update_section_length(py, margin_bottom.as_ref(), "margin_bottom")?;
        let margin_left = checked_update_section_length(py, margin_left.as_ref(), "margin_left")?;
        let gutter = checked_update_section_length(py, gutter.as_ref(), "gutter")?;
        let column_spacing =
            checked_update_section_length(py, column_spacing.as_ref(), "column_spacing")?;
        let header_distance =
            checked_update_section_length(py, header_distance.as_ref(), "header_distance")?;
        let footer_distance =
            checked_update_section_length(py, footer_distance.as_ref(), "footer_distance")?;
        let orientation = orientation
            .map(|value| {
                ST_PageOrientation::from_str(value)
                    .map_err(|_| PyValueError::new_err("orientation must be portrait or landscape"))
            })
            .transpose()?;
        let break_type = break_type
            .map(|value| {
                ST_SectionType::from_str(value).map_err(|_| {
                    PyValueError::new_err(
                        "break type must be nextPage, continuous, evenPage, oddPage or nextColumn",
                    )
                })
            })
            .transpose()?;
        let mut section = self
            .inner
            .section_mut(index)
            .ok_or_else(|| PyIndexError::new_err("section index out of range"))?;

        let current = section.properties();
        let defaults = rdocx_oxml::CT_SectPr::default_letter();
        let page_size = if page_width.is_some() || page_height.is_some() {
            Some((
                given_or_current_length(
                    page_width,
                    current.page_width,
                    defaults.page_width.unwrap(),
                ),
                given_or_current_length(
                    page_height,
                    current.page_height,
                    defaults.page_height.unwrap(),
                ),
            ))
        } else {
            None
        };
        let margins = if [margin_top, margin_right, margin_bottom, margin_left]
            .iter()
            .any(Option::is_some)
        {
            Some((
                given_or_current_length(
                    margin_top,
                    current.margin_top,
                    defaults.margin_top.unwrap(),
                ),
                given_or_current_length(
                    margin_right,
                    current.margin_right,
                    defaults.margin_right.unwrap(),
                ),
                given_or_current_length(
                    margin_bottom,
                    current.margin_bottom,
                    defaults.margin_bottom.unwrap(),
                ),
                given_or_current_length(
                    margin_left,
                    current.margin_left,
                    defaults.margin_left.unwrap(),
                ),
            ))
        } else {
            None
        };
        let columns = if column_count.is_some() || column_spacing.is_some() {
            let current = section.columns();
            if current.is_none()
                && section.properties().columns.is_some()
                && (column_count.is_none() || column_spacing.is_none())
            {
                return Err(PyValueError::new_err(
                    "unequal-width columns require both column_count and column_spacing",
                ));
            }
            let count = column_count
                .or(current.map(|(count, _)| count))
                .unwrap_or(1);
            let spacing = given_or_current_length(
                column_spacing,
                current.map(|(_, spacing)| spacing.as_twips()),
                rdocx::Twips(720),
            );
            Some((count, spacing))
        } else {
            None
        };
        let distances = if header_distance.is_some() || footer_distance.is_some() {
            Some((
                given_or_current_length(
                    header_distance,
                    current.header_distance,
                    defaults.header_distance.unwrap(),
                ),
                given_or_current_length(
                    footer_distance,
                    current.footer_distance,
                    defaults.footer_distance.unwrap(),
                ),
            ))
        } else {
            None
        };

        // The native setters check one value at a time, so restore the
        // section if a later value is rejected after an earlier one applied.
        let saved = section.properties().clone();
        let applied = (|| -> rdocx::Result<()> {
            if let Some((width, height)) = page_size {
                section.set_page_size(width, height)?;
            }
            if let Some(orientation) = orientation {
                section.set_orientation(orientation);
            }
            if let Some((top, right, bottom, left)) = margins {
                section.set_margins(top, right, bottom, left)?;
            }
            if let Some(gutter) = gutter {
                section.set_gutter(rdocx::Length::emu(gutter))?;
            }
            if let Some((count, spacing)) = columns {
                section.set_columns(count, spacing)?;
            }
            if let Some(start) = page_number_start {
                section.set_page_number_start(start)?;
            }
            if let Some((header, footer)) = distances {
                section.set_header_footer_distance(header, footer)?;
            }
            if let Some(enabled) = different_first_page {
                section.set_different_first_page(enabled);
            }
            if let Some(break_type) = break_type {
                section.set_break_type(break_type);
            }
            Ok(())
        })();
        if let Err(error) = applied {
            *section.properties_mut() = saved;
            return Err(rdocx_to_pyerr(py, error));
        }
        Ok(self
            .inner
            .sections()
            .nth(index)
            .map(section_snapshot)
            .expect("the updated section exists"))
    }

    #[pyo3(signature = (reference, text = ""))]
    fn add_footnote(
        slf: &Bound<'_, Self>,
        py: Python<'_>,
        reference: &Bound<'_, PyAny>,
        text: &str,
    ) -> PyResult<Py<PyNote>> {
        Self::create_note(slf, py, reference, text, false)
    }
    #[pyo3(signature = (reference, text = ""))]
    fn add_endnote(
        slf: &Bound<'_, Self>,
        py: Python<'_>,
        reference: &Bound<'_, PyAny>,
        text: &str,
    ) -> PyResult<Py<PyNote>> {
        Self::create_note(slf, py, reference, text, true)
    }

    #[pyo3(signature = (family, *, format="decimal", start=None, restart="continuous", placement=None))]
    fn set_note_policy(
        &mut self,
        py: Python<'_>,
        family: &str,
        format: &str,
        start: Option<&Bound<'_, PyAny>>,
        restart: &str,
        placement: Option<&str>,
    ) -> PyResult<()> {
        let (family, policy) = checked_note_policy(family, format, start, restart, placement)?;
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_note_policy(family, policy)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_note_policy",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn set_page_color(&mut self, py: Python<'_>, color: &str) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_page_color(color)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_page_color",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    /// Author the existing native VML compatibility watermark.
    fn set_text_watermark(&mut self, py: Python<'_>, text: &str) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_text_watermark(text)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_text_watermark",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    /// Author the existing native VML image watermark, with checked EMU dimensions.
    fn set_image_watermark(
        &mut self,
        py: Python<'_>,
        data: &[u8],
        filename: &str,
        width: &Bound<'_, PyAny>,
        height: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let width = checked_section_length(Some(width), "watermark width")?
            .ok_or_else(|| PyTypeError::new_err("watermark width is required"))?;
        let height = checked_section_length(Some(height), "watermark height")?
            .ok_or_else(|| PyTypeError::new_err("watermark height is required"))?;
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_image_watermark(
                data,
                filename,
                rdocx::Length::emu(width),
                rdocx::Length::emu(height),
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_image_watermark",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn section(slf: &Bound<'_, Self>, index: usize) -> PyResult<PySectionHandle> {
        let mut document = slf.try_borrow_mut()?;
        if index >= document.inner.section_count() {
            return Err(PyIndexError::new_err("section index out of range"));
        }
        document.ensure_word_authority(slf.py())?;
        let (path, owner) = document.capture_owner(
            &WordOwnerLocation::Section(index),
            smallvec![],
            WordView::Owner,
            None,
        )?;
        Ok(PySectionHandle {
            document: slf.clone().unbind(),
            index,
            path,
            owner,
        })
    }
    #[getter]
    fn settings(slf: &Bound<'_, Self>) -> PySettings {
        PySettings {
            document: slf.clone().unbind(),
        }
    }

    fn insert_section(&mut self, py: Python<'_>, index: usize) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        if index > candidate.section_count() {
            return Err(PyIndexError::new_err("section index out of range"));
        }
        candidate
            .insert_section(index)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.insert_section",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn remove_section(&mut self, py: Python<'_>, index: usize) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        if index >= candidate.section_count() {
            return Err(PyIndexError::new_err("section index out of range"));
        }
        candidate
            .remove_section(index)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.remove_section",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    #[getter]
    fn styles<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let snapshots = PyTuple::new(py, self.inner.styles().into_iter().map(style_snapshot))?;
        py.import("rdocx")?
            .getattr("_StyleSnapshots")?
            .call1((snapshots,))?
            .cast_into::<PyTuple>()
            .map_err(Into::into)
    }

    // Create a style as python-docx's `styles.add_style` does, deriving the
    // ID from the name unless one is given, with the formatting given as
    // keywords. Styles change no content, so handles stay valid.
    #[pyo3(signature = (
        name,
        style_type = "paragraph",
        *,
        style_id = None,
        based_on = None,
        next_style = None,
        font_name = None,
        font_size = None,
        bold = None,
        italic = None,
        color = None,
        space_before = None,
        space_after = None,
        left_indent = None,
        right_indent = None,
        first_line_indent = None,
        alignment = None,
        line_spacing = None,
        underline = None,
        keep_with_next = None,
        keep_together = None,
        page_break_before = None,
        borders = None,
        shading = None,
        tab_stops = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn add_style(
        &mut self,
        py: Python<'_>,
        name: &str,
        style_type: &str,
        style_id: Option<&str>,
        based_on: Option<&str>,
        next_style: Option<&str>,
        font_name: Option<String>,
        font_size: Option<i64>,
        bold: Option<bool>,
        italic: Option<bool>,
        color: Option<&Bound<'_, PyAny>>,
        space_before: Option<i64>,
        space_after: Option<i64>,
        left_indent: Option<i64>,
        right_indent: Option<i64>,
        first_line_indent: Option<i64>,
        alignment: Option<i32>,
        line_spacing: Option<&Bound<'_, PyAny>>,
        underline: Option<&Bound<'_, PyAny>>,
        keep_with_next: Option<bool>,
        keep_together: Option<bool>,
        page_break_before: Option<bool>,
        borders: Option<&Bound<'_, PyAny>>,
        shading: Option<&Bound<'_, PyAny>>,
        tab_stops: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyStyle> {
        let color = color
            .filter(|value| !value.is_none())
            .map(|value| oxml_py_support::rgb_channels(value, "Document.add_style(color)"))
            .transpose()?;
        type NewStyle = fn(&str, &str) -> rdocx::StyleBuilder;
        let (native_type, new_style): (rdocx::StyleType, NewStyle) = match style_type {
            "paragraph" => (rdocx::StyleType::Paragraph, rdocx::StyleBuilder::paragraph),
            "character" => (rdocx::StyleType::Character, rdocx::StyleBuilder::character),
            "table" => (rdocx::StyleType::Table, rdocx::StyleBuilder::table),
            _ => {
                return Err(PyValueError::new_err(
                    "style_type must be 'paragraph', 'character' or 'table'",
                ));
            }
        };
        let style_id =
            style_id.map_or_else(|| style_id_from_name(&self.inner, name), str::to_owned);
        if name.trim().is_empty() || style_id.trim().is_empty() {
            return Err(PyValueError::new_err(
                "a style name and style ID cannot be blank",
            ));
        }
        if self.inner.style(&style_id).is_some() {
            return Err(PyValueError::new_err(format!(
                "a style with the ID '{style_id}' already exists"
            )));
        }
        let lowered = name.to_lowercase();
        if self.inner.styles().iter().any(|style| {
            style
                .name()
                .is_some_and(|name| name.to_lowercase() == lowered)
        }) {
            return Err(PyValueError::new_err(format!(
                "a style named '{name}' already exists"
            )));
        }
        let formatting = StyleFormatting {
            font_name,
            font_size,
            bold,
            italic,
            color,
            space_before,
            space_after,
            left_indent,
            right_indent,
            first_line_indent,
            alignment,
            line_spacing: line_spacing
                .filter(|v| !v.is_none())
                .map(|v| Some(v.clone().unbind())),
            underline: underline
                .filter(|v| !v.is_none())
                .map(|v| v.clone().unbind()),
            keep_with_next,
            keep_together,
            page_break_before,
            borders: borders.filter(|v| !v.is_none()).map(|v| v.clone().unbind()),
            shading: shading.filter(|v| !v.is_none()).map(|v| v.clone().unbind()),
            tab_stops: tab_stops
                .filter(|v| !v.is_none())
                .map(|v| v.clone().unbind()),
        };
        let mut builder = new_style(&style_id, name);
        if let Some(parent) = based_on {
            builder = builder.based_on(&style_id_of_type(&self.inner, parent, native_type)?);
        }
        if let Some(next) = next_style {
            if native_type != rdocx::StyleType::Paragraph {
                return Err(PyValueError::new_err(
                    "only a paragraph style has a next style",
                ));
            }
            builder = builder.next_style(&style_id_of_type(
                &self.inner,
                next,
                rdocx::StyleType::Paragraph,
            )?);
        }
        if let Some(properties) = formatting.paragraph_properties(py, None)? {
            if native_type == rdocx::StyleType::Character {
                return Err(PyValueError::new_err(
                    "a character style takes no paragraph formatting",
                ));
            }
            builder = builder.replace_paragraph_properties(properties);
        }
        if let Some(properties) = formatting.run_properties(py, None)? {
            builder = builder.run_properties(properties);
            if let Some(name) = &formatting.font_name {
                builder = builder.font(name);
            }
            if let Some((r, g, b)) = formatting.color {
                builder = builder.color(&format!("{r:02X}{g:02X}{b:02X}"));
            }
        }
        self.inner
            .add_style(builder)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(style_snapshot(
            self.inner
                .style(&style_id)
                .expect("the style was just added"),
        ))
    }

    // Update only the supplied formatting on a defined style. The native
    // setter stages and validates the complete style graph before publishing.
    #[pyo3(signature = (
        style,
        *,
        based_on = None,
        next_style = None,
        font_name = None,
        font_size = None,
        bold = None,
        italic = None,
        color = None,
        space_before = None,
        space_after = None,
        left_indent = None,
        right_indent = None,
        first_line_indent = None,
        alignment = None,
        line_spacing = StyleLineSpacingArg::Omitted,
        underline = None,
        keep_with_next = None,
        keep_together = None,
        page_break_before = None,
        borders = None,
        shading = None,
        tab_stops = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_style(
        &mut self,
        py: Python<'_>,
        style: &str,
        based_on: Option<&str>,
        next_style: Option<&str>,
        font_name: Option<String>,
        font_size: Option<i64>,
        bold: Option<bool>,
        italic: Option<bool>,
        color: Option<&Bound<'_, PyAny>>,
        space_before: Option<i64>,
        space_after: Option<i64>,
        left_indent: Option<i64>,
        right_indent: Option<i64>,
        first_line_indent: Option<i64>,
        alignment: Option<i32>,
        line_spacing: StyleLineSpacingArg,
        underline: Option<&Bound<'_, PyAny>>,
        keep_with_next: Option<bool>,
        keep_together: Option<bool>,
        page_break_before: Option<bool>,
        borders: Option<&Bound<'_, PyAny>>,
        shading: Option<&Bound<'_, PyAny>>,
        tab_stops: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyStyle> {
        let color = color
            .filter(|value| !value.is_none())
            .map(|value| oxml_py_support::rgb_channels(value, "Document.set_style(color)"))
            .transpose()?;
        let (style_type, style_id) = defined_style(&self.inner, style)?;
        let existing = self.inner.style(&style_id).expect("the style was found");
        let name = existing.name().unwrap_or(&style_id).to_owned();
        let mut builder = match style_type {
            rdocx::StyleType::Paragraph => rdocx::StyleBuilder::paragraph(&style_id, &name),
            rdocx::StyleType::Character => rdocx::StyleBuilder::character(&style_id, &name),
            rdocx::StyleType::Table => rdocx::StyleBuilder::table(&style_id, &name),
            _ => return Err(PyValueError::new_err("unsupported style type")),
        };
        if let Some(parent) = based_on {
            builder = builder.based_on(&style_id_of_type(&self.inner, parent, style_type)?);
        }
        if let Some(next) = next_style {
            if style_type != rdocx::StyleType::Paragraph {
                return Err(PyValueError::new_err(
                    "only a paragraph style has a next style",
                ));
            }
            builder = builder.next_style(&style_id_of_type(
                &self.inner,
                next,
                rdocx::StyleType::Paragraph,
            )?);
        }
        let formatting = StyleFormatting {
            font_name,
            font_size,
            bold,
            italic,
            color,
            space_before,
            space_after,
            left_indent,
            right_indent,
            first_line_indent,
            alignment,
            line_spacing: match line_spacing {
                StyleLineSpacingArg::Omitted => None,
                StyleLineSpacingArg::Given(value) => Some(value),
            },
            underline: underline
                .filter(|v| !v.is_none())
                .map(|v| v.clone().unbind()),
            keep_with_next,
            keep_together,
            page_break_before,
            borders: borders.filter(|v| !v.is_none()).map(|v| v.clone().unbind()),
            shading: shading.filter(|v| !v.is_none()).map(|v| v.clone().unbind()),
            tab_stops: tab_stops
                .filter(|v| !v.is_none())
                .map(|v| v.clone().unbind()),
        };
        if let Some(properties) =
            formatting.paragraph_properties(py, existing.paragraph_properties())?
        {
            if style_type == rdocx::StyleType::Character {
                return Err(PyValueError::new_err(
                    "a character style takes no paragraph formatting",
                ));
            }
            builder = builder.replace_paragraph_properties(properties);
        }
        if let Some(properties) = formatting.run_properties(py, existing.run_properties())? {
            builder = builder.run_properties(properties);
            if let Some(name) = &formatting.font_name {
                builder = builder.font(name);
            }
            if let Some((r, g, b)) = formatting.color {
                builder = builder.color(&format!("{r:02X}{g:02X}{b:02X}"));
            }
        }
        self.inner
            .set_style(builder)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        Ok(style_snapshot(
            self.inner
                .style(&style_id)
                .expect("the style was just updated"),
        ))
    }

    // Return false when no style has the ID or name. The native call refuses
    // a style that content, another style or a numbering level still uses.
    fn remove_style(&mut self, py: Python<'_>, style: &str) -> PyResult<bool> {
        let Ok((_, style_id)) = defined_style(&self.inner, style) else {
            return Ok(false);
        };
        self.inner
            .remove_style(&style_id)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn set_default_style(&mut self, py: Python<'_>, style: &str) -> PyResult<()> {
        let (style_type, style_id) = defined_style(&self.inner, style)?;
        self.inner
            .set_default_style(style_type, &style_id)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[getter]
    fn default_paragraph_format(&self, py: Python<'_>) -> PyResult<PyDefaultParagraphFormat> {
        default_paragraph_format_snapshot(py, self.inner.default_paragraph_properties())
    }

    #[pyo3(signature = (**kwargs))]
    fn set_default_paragraph_format(
        &mut self,
        py: Python<'_>,
        kwargs: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<()> {
        let Some(kwargs) = kwargs else {
            return Ok(());
        };
        for (key, _) in kwargs.iter() {
            let key = key.extract::<String>()?;
            if !matches!(
                key.as_str(),
                "space_before" | "space_after" | "line_spacing"
            ) {
                return Err(PyTypeError::new_err(format!(
                    "set_default_paragraph_format() got an unexpected keyword argument '{key}'"
                )));
            }
        }
        let mut next = self
            .inner
            .default_paragraph_properties()
            .cloned()
            .unwrap_or_default();
        for name in ["space_before", "space_after", "line_spacing"] {
            let Some(value) = kwargs.get_item(name)? else {
                continue;
            };
            match name {
                "space_before" => next.space_before = length_keyword(py, &value, name)?,
                "space_after" => next.space_after = length_keyword(py, &value, name)?,
                "line_spacing" => {
                    let line = line_spacing_keyword(py, &value)?;
                    // A missing rule already means auto, so the same multiple
                    // writes back without adding one.
                    let kept = line.is_some_and(|(twips, rule)| {
                        rule == "auto"
                            && next.line_rule.is_none()
                            && next.line_spacing == Some(twips)
                    });
                    next.line_spacing = line.map(|(twips, _)| twips);
                    if !kept {
                        next.line_rule = line.map(|(_, rule)| rule.to_owned());
                    }
                }
                _ => unreachable!("keyword was checked above"),
            }
        }
        let current = self.inner.default_paragraph_properties().cloned();
        if current.as_ref() == Some(&next)
            || (current.is_none() && next == rdocx::CT_PPr::default())
        {
            return Ok(());
        }
        self.inner
            .set_default_paragraph_properties(Some(next))
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn part_names<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(
            py,
            self.inner
                .part_names()
                .map_err(|error| rdocx_to_pyerr(py, error))?,
        )
    }

    fn part_xml(&self, py: Python<'_>, name: &str) -> PyResult<String> {
        self.inner
            .part_xml(name)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn add_numbering_definition(
        &mut self,
        py: Python<'_>,
        levels: Vec<PyRef<'_, PyListLevel>>,
    ) -> PyResult<u32> {
        let levels = levels
            .iter()
            .map(|level| level.native())
            .collect::<Vec<_>>();
        self.inner
            .add_numbering_definition(&levels)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (definition_id, *, start = None, level = 0))]
    fn add_numbering_instance(
        &mut self,
        py: Python<'_>,
        definition_id: u32,
        start: Option<i64>,
        level: i64,
    ) -> PyResult<u32> {
        if !(0..=8).contains(&level) {
            return Err(PyValueError::new_err("level must be between 0 and 8"));
        }
        if start.is_none() && level != 0 {
            return Err(PyValueError::new_err("nonzero level requires start"));
        }
        let overrides = start
            .map(|start| {
                let start = u32::try_from(start)
                    .map_err(|_| PyValueError::new_err("start must be between 0 and 4294967295"))?;
                Ok::<_, PyErr>(rdocx::NumberingLevelOverride::new(level as u32).start(start))
            })
            .transpose()?
            .into_iter()
            .collect::<Vec<_>>();
        self.inner
            .add_numbering_instance(definition_id, &overrides)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[getter]
    fn charts<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        let values = self
            .inner
            .charts()
            .map_err(|e| rdocx_to_pyerr(py, e))?
            .into_iter()
            .map(|(chart_type, data)| Py::new(py, PyChart { chart_type, data }))
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, values)
    }

    #[pyo3(signature = (paragraph, *, start=Python::attach(|py| PyInt::new(py, 1).into_any().unbind())), text_signature = "($self, paragraph, *, start=1)")]
    fn restart_numbering(
        slf: Py<Self>,
        py: Python<'_>,
        paragraph: PyRef<'_, PyParagraph>,
        start: Py<PyAny>,
    ) -> PyResult<u32> {
        let start = start.bind(py);
        if !start.is_instance_of::<PyInt>() || start.is_instance_of::<PyBool>() {
            return Err(PyTypeError::new_err("start must be a non-bool integer"));
        }
        let start = start.extract::<u32>()?;
        if !paragraph.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "paragraph belongs to a different document",
            ));
        }
        let ParagraphLocation::Body(index) = paragraph.validate(py)? else {
            return Err(PyValueError::new_err(
                "numbering restart requires a direct body paragraph",
            ));
        };
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let id = candidate
            .restart_numbering(index, start)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        document.publish_api_candidate(py, candidate, "Document.restart_numbering")?;
        Ok(id)
    }

    fn remove_footnote(&mut self, py: Python<'_>, id: &Bound<'_, PyAny>) -> PyResult<()> {
        self.remove_note_by_id(py, id, false)
    }

    fn remove_endnote(&mut self, py: Python<'_>, id: &Bound<'_, PyAny>) -> PyResult<()> {
        self.remove_note_by_id(py, id, true)
    }

    /// Effective legend properties of the live direct-body chart paragraph.
    fn chart_legend(
        slf: Py<Self>,
        py: Python<'_>,
        paragraph: PyRef<'_, PyParagraph>,
    ) -> PyResult<Py<PyDict>> {
        if !paragraph.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "paragraph belongs to a different document",
            ));
        }
        let ParagraphLocation::Body(index) = paragraph.validate(py)? else {
            return Err(PyValueError::new_err(
                "chart legend requires a direct body paragraph",
            ));
        };
        let settings = slf
            .try_borrow(py)?
            .inner
            .chart_legend(index)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        let result = PyDict::new(py);
        result.set_item("visible", settings.visible)?;
        result.set_item("position", settings.position.as_str())?;
        result.set_item("overlay", settings.overlay)?;
        Ok(result.unbind())
    }

    /// None leaves a property unchanged. Hidden legends discard their settings.
    #[pyo3(signature=(paragraph, *, visible=None, position=None, overlay=None))]
    fn set_chart_legend(
        slf: Py<Self>,
        py: Python<'_>,
        paragraph: PyRef<'_, PyParagraph>,
        visible: Option<&Bound<'_, PyAny>>,
        position: Option<&str>,
        overlay: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let checked_bool = |value: Option<&Bound<'_, PyAny>>| -> PyResult<Option<bool>> {
            value
                .map(|v| {
                    if !v.is_instance_of::<PyBool>() {
                        return Err(PyTypeError::new_err(
                            "legend visibility and overlay require bool",
                        ));
                    }
                    v.extract()
                })
                .transpose()
        };
        let visible = checked_bool(visible)?;
        let overlay = checked_bool(overlay)?;
        let position = position
            .map(rdocx::LegendPosition::parse)
            .transpose()
            .map_err(|e| PyValueError::new_err(e.to_string()))?;
        if !paragraph.belongs_to(py, &slf) {
            return Err(PyValueError::new_err(
                "paragraph belongs to a different document",
            ));
        }
        let ParagraphLocation::Body(index) = paragraph.validate(py)? else {
            return Err(PyValueError::new_err(
                "chart legend requires a direct body paragraph",
            ));
        };
        let location = ParagraphLocation::Body(index)
            .native(&slf.try_borrow(py)?.inner)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .set_chart_legend(index, visible, position, overlay)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        document.publish_owner_candidate(
            py,
            candidate,
            "Document.set_chart_legend",
            WordPublication::ElementXml(WordOwnerLocation::Paragraph(location)),
        )
    }

    #[pyo3(signature = (chart_type, chart_data, width, height, *, after=None))]
    fn add_chart(
        slf: Py<Self>,
        py: Python<'_>,
        chart_type: &Bound<'_, PyAny>,
        chart_data: &Bound<'_, PyAny>,
        width: &Bound<'_, PyAny>,
        height: &Bound<'_, PyAny>,
        after: Option<PyRef<'_, PyParagraph>>,
    ) -> PyResult<Py<PyParagraph>> {
        let (kind, data) = checked_chart_inputs(chart_type, chart_data)?;
        let width =
            rdocx::Length::emu(checked_section_length(Some(width), "chart width")?.unwrap());
        let height =
            rdocx::Length::emu(checked_section_length(Some(height), "chart height")?.unwrap());
        let after = after
            .map(|paragraph| {
                if !paragraph.belongs_to(py, &slf) {
                    return Err(PyValueError::new_err(
                        "paragraph belongs to a different document",
                    ));
                }
                let ParagraphLocation::Body(index) = paragraph.validate(py)? else {
                    return Err(PyValueError::new_err(
                        "chart insertion requires a direct body paragraph",
                    ));
                };
                Ok(index)
            })
            .transpose()?;
        let mut document = slf.try_borrow_mut(py)?;
        let index = after.map_or(document.inner.paragraph_count(), |index| index + 1);
        let mut candidate = document.inner.clone_for_staging();
        match after {
            Some(after) => candidate.add_chart_after(after, kind, width, height, &data),
            None => candidate.add_chart(kind, width, height, &data),
        }
        .map(drop)
        .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_chart",
            if after.is_none() {
                WordPublication::AppendBody
            } else {
                WordPublication::Conservative
            },
        )?;
        let path = document
            .revisions
            .capture_prepared(
                &prepared.revision,
                smallvec![PathSeg::Body(0), PathSeg::Para(index)],
            )
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyParagraph::new(slf.clone_ref(py), path)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    #[pyo3(signature = (text, level = 0))]
    fn add_bullet_list_item(
        slf: Py<Self>,
        py: Python<'_>,
        text: &str,
        level: i64,
    ) -> PyResult<Py<PyParagraph>> {
        if !(0..=8).contains(&level) {
            return Err(PyValueError::new_err("level must be between 0 and 8"));
        }
        let mut document = slf.try_borrow_mut(py)?;
        let index = document.inner.paragraph_count();
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .try_add_bullet_list_item(text, level as u32)
            .map(|_| ())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_bullet_list_item",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(
                &prepared.revision,
                smallvec![PathSeg::Body(0), PathSeg::Para(index)],
            )
            .map_err(oxml_py_support::revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyParagraph::new(slf.clone_ref(py), path)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    #[pyo3(signature = (text, level = 0, *, restart = false))]
    fn add_numbered_list_item(
        slf: Py<Self>,
        py: Python<'_>,
        text: &str,
        level: i64,
        restart: bool,
    ) -> PyResult<Py<PyParagraph>> {
        if !(0..=8).contains(&level) {
            return Err(PyValueError::new_err("level must be between 0 and 8"));
        }
        let mut document = slf.try_borrow_mut(py)?;
        let index = document.inner.paragraph_count();
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .try_add_numbered_list_item_with_restart(text, level as u32, restart)
            .map(|_| ())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_numbered_list_item",
            crate::document::WordPublication::Conservative,
        )?;
        let path = document
            .revisions
            .capture_prepared(
                &prepared.revision,
                smallvec![PathSeg::Body(0), PathSeg::Para(index)],
            )
            .map_err(oxml_py_support::revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyParagraph::new(slf.clone_ref(py), path)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    fn link_style_to_numbering(
        &mut self,
        py: Python<'_>,
        style: &str,
        num_id: u32,
        level: u32,
    ) -> PyResult<()> {
        let style_id = style_id_of_type(&self.inner, style, rdocx::StyleType::Paragraph)?;
        self.inner
            .link_style_to_numbering(&style_id, num_id, level)
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[getter]
    fn stories<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.ensure_word_authority(py)?;
        let stories = self
            .inner
            .stories()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        PyTuple::new(
            py,
            stories
                .iter()
                .map(|story| self.owned_story_snapshot(story))
                .collect::<PyResult<Vec<_>>>()?,
        )
    }

    #[getter]
    fn story_items<'py>(slf: &Bound<'py, Self>) -> PyResult<Bound<'py, PyTuple>> {
        let py = slf.py();
        let owner = std::sync::Arc::new(slf.clone().unbind());
        let mut this = slf.try_borrow_mut()?;
        this.ensure_word_authority(py)?;
        let items = this
            .inner
            .standalone_story_item_snapshots()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let snapshots = items
            .into_iter()
            .map(|item| {
                Ok(PyStoryItem {
                    story: this.owned_story_snapshot(item.location().story())?,
                    kind: story_item_kind_name(item.location().item_kind()).to_owned(),
                    index_path: item.location().index_path().to_vec(),
                    direct_body_index: item.direct_body_index(),
                    text: item.text().map(str::to_owned),
                    xml: item.xml().to_vec(),
                    revision: this.revisions.current(),
                    binding: Some(this.capture_snapshot(smallvec![])?),
                    document: Some(owner.clone()),
                })
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, snapshots)
    }

    #[getter]
    fn header_footer_variants<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.ensure_word_authority(py)?;
        let mut snapshots = Vec::new();
        for section_index in 0..self.inner.section_count() {
            for (kind, kind_name) in [
                (rdocx::HeaderFooterKind::Header, "header"),
                (rdocx::HeaderFooterKind::Footer, "footer"),
            ] {
                for variant in [
                    rdocx::HdrFtrType::Default,
                    rdocx::HdrFtrType::First,
                    rdocx::HdrFtrType::Even,
                ] {
                    let resolved = self
                        .inner
                        .section_story(section_index, kind, variant)
                        .map_err(|error| rdocx_to_pyerr(py, error))?;
                    snapshots.push(PyHeaderFooterVariant {
                        section_index,
                        kind: kind_name.to_owned(),
                        variant: variant.to_str().to_owned(),
                        story: resolved
                            .as_ref()
                            .map(|value| self.owned_story_snapshot(value.story()))
                            .transpose()?,
                        source_section: resolved.as_ref().map(rdocx::SectionStory::source_section),
                        inherited: resolved.is_some_and(|value| value.is_inherited()),
                    });
                }
            }
        }
        PyTuple::new(py, snapshots)
    }

    // The section story operations publish a reopened package, so each one
    // advances the revision once, even when the variant already had a story.
    fn create_section_story(
        &mut self,
        py: Python<'_>,
        section_index: usize,
        kind: &str,
        variant: &str,
    ) -> PyResult<Py<PyStory>> {
        let (kind, variant) = self.section_story_target(section_index, kind, variant)?;
        let mut candidate = self.inner.clone_for_staging();
        let story = py
            .detach(|| candidate.create_section_story(section_index, kind, variant))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.create_section_story",
            crate::document::WordPublication::Conservative,
        )?;
        let mut snapshot = story_snapshot(&story);
        snapshot.binding = Some(self.capture_prepared_snapshot(&prepared, smallvec![])?);
        let result = Py::new(py, snapshot)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(result)
    }

    fn link_section_story(
        &mut self,
        py: Python<'_>,
        section_index: usize,
        kind: &str,
        variant: &str,
        story: PyRef<'_, PyStory>,
    ) -> PyResult<Py<PyStory>> {
        let (kind, variant) = self.section_story_target(section_index, kind, variant)?;
        let story = self.native_story(py, &story)?;
        let mut candidate = self.inner.clone_for_staging();
        let linked = py
            .detach(|| candidate.link_section_story(section_index, kind, variant, &story))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.link_section_story",
            crate::document::WordPublication::Conservative,
        )?;
        let mut snapshot = story_snapshot(&linked);
        snapshot.binding = Some(self.capture_prepared_snapshot(&prepared, smallvec![])?);
        let result = Py::new(py, snapshot)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(result)
    }

    fn unlink_section_story(
        &mut self,
        py: Python<'_>,
        section_index: usize,
        kind: &str,
        variant: &str,
    ) -> PyResult<Py<PyStory>> {
        let (kind, variant) = self.section_story_target(section_index, kind, variant)?;
        let mut candidate = self.inner.clone_for_staging();
        let story = py
            .detach(|| candidate.unlink_section_story(section_index, kind, variant))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.unlink_section_story",
            crate::document::WordPublication::Conservative,
        )?;
        let mut snapshot = story_snapshot(&story);
        snapshot.binding = Some(self.capture_prepared_snapshot(&prepared, smallvec![])?);
        let result = Py::new(py, snapshot)?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(result)
    }

    #[getter]
    fn hyperlinks<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.ensure_word_authority(py)?;
        let links = self
            .inner
            .story_link_snapshots()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let mut story_links = HashMap::<_, Vec<_>>::new();
        for (location, link) in &links {
            story_links
                .entry(location.story().clone())
                .or_default()
                .push((location.index_path(), link.text.as_str()));
        }
        let mut layouts = story_links
            .into_iter()
            .map(|(story, links)| (story, (0usize, story_link_layout(links))))
            .collect::<HashMap<_, _>>();
        let snapshots = links
            .into_iter()
            .map(|(location, link)| {
                let (next, layout) = layouts
                    .get_mut(location.story())
                    .expect("every snapshot story has a layout");
                let position = Some((*next, *layout));
                let owner = self
                    .owners
                    .iter()
                    .find(|owner| {
                        matches!(&owner.location, WordOwnerLocation::Hyperlink(current, _)
                        if same_content_owner(current, &location))
                            && owner.projection_ordinal == Some(*next)
                    })
                    .ok_or_else(|| {
                        PyValueError::new_err("hyperlink has no checked physical source owner")
                    })?;
                let binding = self
                    .revisions
                    .capture_scopes(smallvec![], std::slice::from_ref(&owner.owner))
                    .map_err(revision_to_pyerr)?;
                let owner = Some((binding, owner.owner.clone()));
                *next += 1;
                Ok(PyHyperlink {
                    story: self.owned_story_snapshot(location.story())?,
                    index_path: location.index_path().to_vec(),
                    text: link.text,
                    url: link.url,
                    anchor: link.anchor,
                    relationship_id: link.rel_id,
                    position,
                    owner,
                })
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyTuple::new(py, snapshots)
    }

    fn set_hyperlink_url(
        &mut self,
        py: Python<'_>,
        hyperlink: PyRef<'_, PyHyperlink>,
        url: &str,
    ) -> PyResult<()> {
        let (story, link_index) = self.native_hyperlink(py, &hyperlink)?;
        // No content moves, so live handles stay valid.
        py.detach(|| self.inner.set_hyperlink_url(&story, link_index, url))
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn remove_hyperlink(
        &mut self,
        py: Python<'_>,
        hyperlink: PyRef<'_, PyHyperlink>,
    ) -> PyResult<()> {
        let (story, link_index) = self.native_hyperlink(py, &hyperlink)?;
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.remove_hyperlink(&story, link_index))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.ensure_word_authority(py)?;
        let selected = self
            .owners
            .iter()
            .find_map(|owner| match &owner.location {
                WordOwnerLocation::Hyperlink(location, _)
                    if same_story_owner(location.story(), &story)
                        && owner.projection_ordinal == Some(link_index) =>
                {
                    Some(owner.location.clone())
                }
                _ => None,
            })
            .ok_or_else(|| {
                PyValueError::new_err("hyperlink has no checked physical source owner")
            })?;
        self.publish_owner_candidate(
            py,
            candidate,
            "Document.remove_hyperlink",
            WordPublication::HyperlinkRemove(selected),
        )
    }

    fn set_header(&mut self, py: Python<'_>, text: &str) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.try_set_header(text))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_header",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn set_footer(&mut self, py: Python<'_>, text: &str) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.try_set_footer(text))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_footer",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn set_story_text(
        &mut self,
        py: Python<'_>,
        item: PyRef<'_, PyStoryItem>,
        text: &str,
    ) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        let location = self.native_location(py, &item)?;
        py.detach(|| candidate.set_story_text(&location, text))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.set_story_text",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    fn add_hyperlink_to_story(
        &mut self,
        py: Python<'_>,
        story: PyRef<'_, PyStory>,
        text: &str,
        url: &str,
    ) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        let story = self.native_story(py, &story)?;
        py.detach(|| candidate.add_hyperlink_to_story(&story, text, url))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.add_hyperlink_to_story",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    #[allow(clippy::too_many_arguments)] // Preserve explicit checked public picture operands.
    #[pyo3(signature = (data, filename=None, width=None, height=None, *, after=None, options=None))]
    fn add_picture(
        &mut self,
        py: Python<'_>,
        data: &Bound<'_, PyAny>,
        filename: Option<&str>,
        width: Option<&Bound<'_, PyAny>>,
        height: Option<&Bound<'_, PyAny>>,
        after: Option<&Bound<'_, PyAny>>,
        options: Option<PyRef<'_, PyPictureOptions>>,
    ) -> PyResult<Py<PyPicture>> {
        let (data, filename) = picture_input(data, filename)?;
        let width = checked_section_length(width, "picture width")?.map(rdocx::Length::emu);
        let height = checked_section_length(height, "picture height")?.map(rdocx::Length::emu);
        if width.is_some() != height.is_some() {
            return Err(crate::rdocx_to_pyerr(
                py,
                rdocx::Error::Other(
                    "use add_picture(..., width=..., height=...) with both dimensions; omit both for the native image size".to_owned(),
                ),
            ));
        }
        let after = after
            .map(|value| -> PyResult<rdocx::ContentLocation> {
                if let Ok(item) = value.extract::<PyRef<'_, PyStoryItem>>() {
                    return self.native_location(py, &item);
                }
                if let Ok(picture) = value.extract::<PyRef<'_, PyPicture>>() {
                    picture
                        .binding
                        .validate_scopes(
                            &self.revisions,
                            "picture",
                            "Re-fetch it with document.pictures().",
                        )
                        .map_err(|error| crate::stale_to_pyerr(py, error))?;
                    let current = self
                        .inner
                        .pictures()
                        .map_err(|error| rdocx_to_pyerr(py, error))?;
                    if !current.contains(&picture.inner) {
                        return Err(PyValueError::new_err("picture placement source changed"));
                    }
                    return Ok(picture.inner.location.clone());
                }
                Err(PyTypeError::new_err("after must be a StoryItem or Picture"))
            })
            .transpose()?;
        let story = match &after {
            Some(location) => location.story().clone(),
            None => self.body_story(py)?,
        };
        let candidate = self.inner.clone_for_staging();
        let (candidate, location, pictures) = candidate
            .insert_picture_to_story_with_options_and_inventory_owned(
                &story,
                after.as_ref(),
                &data,
                &filename,
                width,
                height,
                options.map(|options| options.inner.clone()),
            )
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let picture = pictures
            .into_iter()
            .find(|picture| picture.location == location)
            .ok_or_else(|| PyIndexError::new_err("inserted picture was not inventoried"))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.add_picture",
            crate::document::WordPublication::Conservative,
        )?;
        let result = Py::new(
            py,
            PyPicture {
                inner: picture,
                binding: self.capture_prepared_snapshot(&prepared, smallvec![])?,
            },
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(result)
    }

    #[pyo3(signature = (range, *, author, text, initials = None, date = None))]
    fn add_comment(
        &mut self,
        range: &Bound<'_, PyAny>,
        author: &str,
        text: &str,
        initials: Option<&str>,
        date: Option<&str>,
        py: Python<'_>,
    ) -> PyResult<i32> {
        let mut candidate = self.inner.clone_for_staging();
        let id = if let Ok(range) = range.cast::<PyRunRange>() {
            candidate.add_comment_with_date((*range.borrow()).into(), author, initials, text, date)
        } else if let Ok(range) = range.cast::<PyStoryRunRange>() {
            let range = range.borrow();
            let start = rdocx::StoryRunPosition {
                location: self.native_location(py, &range.start.item)?,
                run_index: range.start.run_index,
            };
            let end = rdocx::StoryRunPosition {
                location: self.native_location(py, &range.end.item)?,
                run_index: range.end.run_index,
            };
            candidate.add_story_comment_with_date(
                rdocx::StoryRunRange { start, end },
                author,
                initials,
                text,
                date,
            )
        } else {
            return Err(PyTypeError::new_err(
                "range must be a RunRange or StoryRunRange",
            ));
        }
        .map_err(|error| rdocx_to_pyerr(py, error))?;
        if self.snapshot_scope.is_none() {
            candidate
                .validate_open_document_stories()
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            self.commit_dormant_replacement(candidate, "Document.add_comment")?;
            return Ok(id);
        }
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.add_comment",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(id)
    }

    /// Comment on the `occurrence`-th match of `anchor`, counted from zero,
    /// in the main story. Matching is case-sensitive, non-overlapping and
    /// within one paragraph. A match whose range would also show other text,
    /// such as a field result, raises.
    #[pyo3(signature = (anchor, *, author, text, occurrence = 0, initials = None, date = None))]
    #[allow(clippy::too_many_arguments)]
    fn add_comment_on_text(
        &mut self,
        anchor: &str,
        author: &str,
        text: &str,
        occurrence: usize,
        initials: Option<&str>,
        date: Option<&str>,
        py: Python<'_>,
    ) -> PyResult<i32> {
        let mut candidate = self.inner.clone_for_staging();
        let id = candidate
            .add_comment_on_text(anchor, occurrence, author, initials, text, date)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if self.snapshot_scope.is_none() {
            candidate
                .validate_open_document_stories()
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            self.commit_dormant_replacement(candidate, "Document.add_comment_on_text")?;
            return Ok(id);
        }
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.add_comment_on_text",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(id)
    }

    /// Move a root comment to a checked current story range atomically.
    fn move_comment(
        &mut self,
        id: i32,
        range: PyRef<'_, PyStoryRunRange>,
        py: Python<'_>,
    ) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        let start = rdocx::StoryRunPosition {
            location: self.native_location(py, &range.start.item)?,
            run_index: range.start.run_index,
        };
        let end = rdocx::StoryRunPosition {
            location: self.native_location(py, &range.end.item)?,
            run_index: range.end.run_index,
        };
        py.detach(|| candidate.move_comment(id, rdocx::StoryRunRange { start, end }))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.move_comment",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    /// Move a root comment onto the selected literal main-story occurrence.
    #[pyo3(signature = (id, anchor, *, occurrence = 0))]
    fn move_comment_to_text(
        &mut self,
        id: i32,
        anchor: &str,
        occurrence: usize,
        py: Python<'_>,
    ) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        py.detach(|| candidate.move_comment_to_text(id, anchor, occurrence))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.move_comment_to_text",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    #[pyo3(signature = (parent_id, *, author, text, date = None, initials = None), text_signature = "($self, parent_id, *, author, text, date=None, initials=None)")]
    fn reply_to(
        &mut self,
        parent_id: i32,
        author: &str,
        text: &str,
        date: Option<&str>,
        initials: Option<&str>,
        py: Python<'_>,
    ) -> PyResult<i32> {
        let (candidate, id) = self
            .inner
            .staged_reply_with_initials(parent_id, author, initials, text, date)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.reply_to",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(id)
    }

    #[pyo3(signature = (id, *, resolved = true))]
    fn resolve_comment(&mut self, id: i32, resolved: bool, py: Python<'_>) -> PyResult<bool> {
        let mut candidate = self.inner.clone_for_staging();
        let updated = candidate
            .resolve_comment(id, resolved)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if updated {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.resolve_comment",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(updated)
    }

    fn remove_comment(&mut self, id: i32, py: Python<'_>) -> PyResult<bool> {
        let mut candidate = self.inner.clone_for_staging();
        let removed = candidate
            .remove_comment(id)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if removed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.remove_comment",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(removed)
    }

    #[getter]
    fn bookmarks<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(
            py,
            self.inner
                .bookmarks()
                .into_iter()
                .map(|bookmark| PyBookmark {
                    id: bookmark.id(),
                    name: bookmark.name().map(str::to_owned),
                    range: bookmark.range().map(PyRunRange::from),
                    direct_range: bookmark.direct_range().map(PyRunRange::from),
                    text: bookmark.text().to_owned(),
                    issue: bookmark.issue().map(str::to_owned),
                }),
        )
    }

    fn add_bookmark(
        &mut self,
        py: Python<'_>,
        name: &str,
        range: PyRef<'_, PyRunRange>,
    ) -> PyResult<i32> {
        // Bookmark markers sit between runs, so no content moves and live
        // handles stay valid.
        self.inner
            .add_bookmark(name, (*range).into())
            .map_err(|error| rdocx_to_pyerr(py, error))
    }

    #[pyo3(signature = (*, fonts = None, font_dir = None, font_dirs = None, system_fonts = false))]
    fn layout<'py>(
        &self,
        py: Python<'py>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let options = rdocx::RenderOptions {
            use_system_fonts: system_fonts,
            ..rdocx::RenderOptions::default()
        };
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        let fragments = py
            .detach(|| {
                let layout = match font_refs.as_deref() {
                    None if system_fonts => self.inner.layout_with_options(options)?,
                    None => self.inner.layout_deterministic()?,
                    Some(fonts) if system_fonts => {
                        // Feature-off gate for this nonempty system request.
                        self.inner.layout_with_options(options)?;
                        std::sync::Arc::new(
                            self.inner
                                .layout_with_additional_fonts_and_options(fonts, options)?,
                        )
                    }
                    Some(fonts) => std::sync::Arc::new(
                        self.inner
                            .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?,
                    ),
                };
                let mut fragments = Vec::new();
                for body_index in 0..self.inner.content_count() {
                    let Some(body_fragments) = layout.body_layout_fragments(body_index) else {
                        continue;
                    };
                    fragments.extend(body_fragments.iter().map(|fragment| PyLayoutFragment {
                        body_index,
                        physical_page: fragment.physical_page,
                        displayed_page: fragment.displayed_page,
                        bounds: PyBoundingBox {
                            x: fragment.x,
                            y: fragment.y,
                            width: fragment.width,
                            height: fragment.height,
                        },
                    }));
                }
                Ok::<_, rdocx::Error>(fragments)
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        PyTuple::new(py, fragments)
    }

    #[pyo3(signature = (page_index, *, fonts = None, font_dir = None, font_dirs = None, system_fonts = false))]
    fn layout_page<'py>(
        &self,
        page_index: usize,
        py: Python<'py>,
        fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
        font_dir: Option<PathBuf>,
        font_dirs: Option<Bound<'py, PyAny>>,
        system_fonts: bool,
    ) -> PyResult<Option<PyLayoutPage>> {
        let options = rdocx::RenderOptions {
            use_system_fonts: system_fonts,
            ..rdocx::RenderOptions::default()
        };
        let caller_fonts = collect_caller_fonts(py, fonts, font_dir, font_dirs)?;
        let font_refs = caller_fonts.as_ref().map(|files| {
            files
                .iter()
                .map(|font| (font.family.as_str(), &*font.data))
                .collect::<Vec<_>>()
        });
        py.detach(|| {
            let layout = match font_refs.as_deref() {
                None if system_fonts => self.inner.layout_with_options(options)?,
                None => self.inner.layout_deterministic()?,
                Some(fonts) if system_fonts => {
                    // Feature-off gate for this nonempty system request.
                    self.inner.layout_with_options(options)?;
                    std::sync::Arc::new(
                        self.inner
                            .layout_with_additional_fonts_and_options(fonts, options)?,
                    )
                }
                Some(fonts) => std::sync::Arc::new(
                    self.inner
                        .layout_with_fonts_and_bundled_fallback_and_options(fonts, options)?,
                ),
            };
            Ok(layout
                .layout
                .pages
                .get(page_index)
                .map(|page| PyLayoutPage {
                    page_number: page.page_number,
                    displayed_page_number: page.displayed_page_number,
                    width: page.width,
                    height: page.height,
                }))
        })
        .map_err(|error| rdocx_to_pyerr(py, error))
    }

    fn rebuild_toc(&mut self, py: Python<'_>) -> PyResult<Py<PyTocRebuildReport>> {
        let mut candidate = self.inner.clone_for_staging();
        let (report, changed) = py
            .detach(|| {
                let before = candidate.to_bytes()?;
                let report = candidate.rebuild_toc()?;
                let changed = candidate.to_bytes()? != before;
                Ok::<_, rdocx::Error>((report, changed))
            })
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let result = Py::new(
            py,
            PyTocRebuildReport {
                entry_count: report.entry_count,
                bookmark_count: report.bookmark_count,
                diagnostics: report.diagnostics,
            },
        )?;
        if changed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.rebuild_toc",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(result)
    }

    #[getter(revisions)]
    fn revision_snapshots<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        self.ensure_word_authority(py)?;
        let revisions = self
            .inner
            .story_revisions()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        PyTuple::new(
            py,
            revisions
                .iter()
                .map(|revision| {
                    Ok(PyRevision {
                        id: revision.id(),
                        author: revision.author().to_owned(),
                        timestamp: revision.timestamp().map(str::to_owned),
                        kind: revision_kind_name(revision.kind()).to_owned(),
                        story: Some(self.owned_story_snapshot(revision.story())?),
                        text: revision.text().to_owned(),
                    })
                })
                .collect::<PyResult<Vec<_>>>()?,
        )
    }

    fn accept_all(&mut self, py: Python<'_>) -> PyResult<usize> {
        self.counted_mutation(py, "Document.accept_all", rdocx::Document::accept_all)
    }

    fn reject_all(&mut self, py: Python<'_>) -> PyResult<usize> {
        self.counted_mutation(py, "Document.reject_all", rdocx::Document::reject_all)
    }

    fn accept_revisions_by_author(&mut self, py: Python<'_>, author: &str) -> PyResult<usize> {
        self.counted_mutation(py, "Document.accept_revisions_by_author", |document| {
            document.accept_revisions_by_author(author)
        })
    }

    fn reject_revisions_by_author(&mut self, py: Python<'_>, author: &str) -> PyResult<usize> {
        self.counted_mutation(py, "Document.reject_revisions_by_author", |document| {
            document.reject_revisions_by_author(author)
        })
    }

    #[pyo3(signature = (*, start, end))]
    fn accept_revisions_in_date_range(
        &mut self,
        py: Python<'_>,
        start: &str,
        end: &str,
    ) -> PyResult<usize> {
        self.counted_mutation(py, "Document.accept_revisions_in_date_range", |document| {
            document.accept_revisions_in_date_range(start, end)
        })
    }

    #[pyo3(signature = (*, start, end))]
    fn reject_revisions_in_date_range(
        &mut self,
        py: Python<'_>,
        start: &str,
        end: &str,
    ) -> PyResult<usize> {
        self.counted_mutation(py, "Document.reject_revisions_in_date_range", |document| {
            document.reject_revisions_in_date_range(start, end)
        })
    }

    fn accept_revision_id(&mut self, py: Python<'_>, id: i32) -> PyResult<usize> {
        self.counted_mutation(py, "Document.accept_revision_id", |document| {
            document.accept_revision_id(id)
        })
    }

    fn reject_revision_id(&mut self, py: Python<'_>, id: i32) -> PyResult<usize> {
        self.counted_mutation(py, "Document.reject_revision_id", |document| {
            document.reject_revision_id(id)
        })
    }

    /// Replace literal text only inside a checked paragraph, table or control item.
    #[pyo3(signature = (item, old, new, *, expect = None))]
    fn replace_text_at(
        &mut self,
        py: Python<'_>,
        item: &PyStoryItem,
        old: &str,
        new: &str,
        expect: Option<usize>,
    ) -> PyResult<usize> {
        // Constructed/numeric/unknown/nested-control selectors retain the
        // original resolver and its exact validation/error order.
        let story_kind = match item.story.kind.as_str() {
            "body" => Some(rdocx::StoryKind::Body),
            "table_cell" => Some(rdocx::StoryKind::TableCell),
            "header" => Some(rdocx::StoryKind::Header),
            "footer" => Some(rdocx::StoryKind::Footer),
            "footnote" => Some(rdocx::StoryKind::Footnote),
            "endnote" => Some(rdocx::StoryKind::Endnote),
            "comment" => Some(rdocx::StoryKind::Comment),
            "text_box" => Some(rdocx::StoryKind::TextBox),
            _ => None,
        };
        let item_kind = match item.kind.as_str() {
            "paragraph" => Some(rdocx::StoryItemKind::Paragraph),
            "table" => Some(rdocx::StoryItemKind::Table),
            "content_control" => Some(rdocx::StoryItemKind::ContentControl),
            _ => None,
        };
        if item.binding.is_some()
            && item.index_path.len() == 1
            && let (Some(story_kind), Some(item_kind)) = (story_kind, item_kind)
        {
            self.validate_owned_item(py, item)?;
            let part_name = item.story.part_name.clone();
            let owner_index = item.story.owner_index;
            let index_path = item.index_path.clone();
            return self.scoped_replacement(py, "Document.replace_text_at", |document| {
                document.try_replace_text_at_selector_owned(
                    story_kind,
                    &part_name,
                    owner_index,
                    item_kind,
                    &index_path,
                    old,
                    new,
                    expect,
                )
            });
        }
        let location = self.native_location(py, item)?;
        self.scoped_replacement(py, "Document.replace_text_at", |document| {
            document.try_replace_text_at_owned(&location, old, new, expect)
        })
    }

    #[pyo3(signature = (placeholder, replacement, *, expect = None))]
    fn try_replace_text<'py>(
        &mut self,
        py: Python<'py>,
        placeholder: &str,
        replacement: &str,
        expect: Option<usize>,
    ) -> PyResult<Bound<'py, PyInt>> {
        if self.snapshot_scope.is_none() {
            if expect.is_none() && replacement.chars().any(|character| {
                !matches!(character as u32, 0x9 | 0xA | 0xD | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
            }) {
                // The native singular API owns this exact upfront error and ordering.
                rdocx::Document::new().try_replace_text(placeholder, replacement)
                    .map_err(|error| rdocx_to_pyerr(py, error))?;
            }
            let Some((candidate, counts)) =
                self.dormant_replacements(py, &[(placeholder, replacement, expect)], false)?
            else {
                return Ok(PyInt::new(py, 0));
            };
            let result = PyInt::new(py, counts[0]);
            self.commit_dormant_replacement(candidate, "Document.try_replace_text")?;
            return Ok(result);
        }
        if expect.is_none() {
            return self
                .counted_mutation(py, "Document.try_replace_text", |document| {
                    document.try_replace_text(placeholder, replacement)
                })
                .map(|count| PyInt::new(py, count));
        }
        let (candidate, counts) =
            self.expected_replacements(py, &[(placeholder, replacement, expect)], false)?;
        if counts[0] > 0 {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.try_replace_text",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(PyInt::new(py, counts[0]))
    }

    fn replace_all<'py>(
        &mut self,
        py: Python<'py>,
        pairs: &Bound<'py, PyAny>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let mut owned = Vec::new();
        for (index, pair) in pairs.try_iter()?.enumerate() {
            let pair = pair?;
            let parsed = match pair.extract::<(String, String)>() {
                Ok((placeholder, replacement)) => (placeholder, replacement, None),
                Err(_) => pair
                    .extract::<(String, String, Option<usize>)>()
                    .map_err(|_| {
                        PyTypeError::new_err(format!(
                            "pair {index} must be an (old, new) or (old, new, expected) tuple, \
                         where expected is a nonnegative int or None"
                        ))
                    })?,
            };
            owned.push(parsed);
        }
        let pairs = owned
            .iter()
            .map(|(placeholder, replacement, expected)| {
                (placeholder.as_str(), replacement.as_str(), *expected)
            })
            .collect::<Vec<_>>();
        if self.snapshot_scope.is_none() {
            let changed = self.dormant_replacements(py, &pairs, true)?;
            let (candidate, counts) = match changed {
                Some((candidate, counts)) => (Some(candidate), counts),
                None => (None, vec![0; pairs.len()]),
            };
            let result = PyTuple::new(py, counts)?;
            if let Some(candidate) = candidate {
                self.commit_dormant_replacement(candidate, "Document.replace_all")?;
            }
            return Ok(result);
        }
        let (candidate, counts) = self.expected_replacements(py, &pairs, true)?;
        let changed = counts.iter().any(|count| *count > 0);
        let result = PyTuple::new(py, counts)?;
        if changed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.replace_all",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(result)
    }

    fn replace_all_regex_expected<'py>(
        &mut self,
        py: Python<'py>,
        pairs: &Bound<'py, PyAny>,
    ) -> PyResult<Bound<'py, PyTuple>> {
        let mut owned = Vec::new();
        for (index, pair) in pairs.try_iter()?.enumerate() {
            let pair = pair?;
            let parsed = match pair.extract::<(String, String)>() {
                Ok((placeholder, replacement)) => (placeholder, replacement, None),
                Err(_) => pair
                    .extract::<(String, String, Option<usize>)>()
                    .map_err(|_| {
                        PyTypeError::new_err(format!(
                            "pair {index} must be an (old, new) or (old, new, expected) tuple, \
                         where expected is a nonnegative int or None"
                        ))
                    })?,
            };
            owned.push(parsed);
        }
        let pairs = owned
            .iter()
            .map(|(placeholder, replacement, expected)| {
                (placeholder.as_str(), replacement.as_str(), *expected)
            })
            .collect::<Vec<_>>();
        let (candidate, counts) = {
            let mut candidate = self.inner.clone_for_staging();
            let counts = py
                .detach(|| candidate.try_replace_all_regex_expected(&pairs))
                .map_err(|error| rdocx_to_pyerr(py, error))?
                .map_err(|mismatch| crate::replacement_count_to_pyerr(py, &mismatch, true))?;
            (candidate, counts)
        };

        let result = PyTuple::new(py, counts)?;
        self.publish_api_candidate(py, candidate, "Document.replace_all_regex_expected")?;

        Ok(result)
    }

    fn replace_all_regex(
        &mut self,
        py: Python<'_>,
        patterns: Vec<(String, String)>,
    ) -> PyResult<usize> {
        self.counted_mutation(py, "Document.replace_all_regex", |document| {
            document.replace_all_regex(&patterns)
        })
    }

    #[pyo3(signature = (
        *,
        now = None,
        file_name = None,
        file_path = None,
        merge_fields = None,
        included_text = None,
        merge_record_number = None,
        merge_sequence_number = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn update_fields(
        &mut self,
        py: Python<'_>,
        now: Option<&Bound<'_, PyAny>>,
        file_name: Option<String>,
        file_path: Option<String>,
        merge_fields: Option<BTreeMap<String, String>>,
        included_text: Option<BTreeMap<String, String>>,
        merge_record_number: Option<u32>,
        merge_sequence_number: Option<u32>,
    ) -> PyResult<usize> {
        // Read field by field: the abi3 build has no datetime accessors, and
        // the wall-clock values are used as given.
        let now = now
            .map(|now| {
                Ok::<_, PyErr>(rdocx::FieldDateTime {
                    year: now.getattr("year")?.extract()?,
                    month: now.getattr("month")?.extract()?,
                    day: now.getattr("day")?.extract()?,
                    hour: now.getattr("hour")?.extract()?,
                    minute: now.getattr("minute")?.extract()?,
                    second: now.getattr("second")?.extract()?,
                })
            })
            .transpose()?;
        let context = rdocx::FieldEvaluationContext {
            now,
            file_name,
            file_path,
            merge_fields: merge_fields.unwrap_or_default(),
            included_text: included_text.unwrap_or_default(),
            merge_record_number,
            merge_sequence_number,
        };
        self.counted_mutation(py, "Document.update_fields", |document| {
            document.update_fields(&context)
        })
    }

    #[pyo3(signature = (
        *,
        now = None,
        file_name = None,
        file_path = None,
        merge_fields = None,
        included_text = None,
        merge_record_number = None,
        merge_sequence_number = None,
    ))]
    #[allow(clippy::too_many_arguments)]
    fn update_all_fields(
        &mut self,
        py: Python<'_>,
        now: Option<&Bound<'_, PyAny>>,
        file_name: Option<String>,
        file_path: Option<String>,
        merge_fields: Option<BTreeMap<String, String>>,
        included_text: Option<BTreeMap<String, String>>,
        merge_record_number: Option<u32>,
        merge_sequence_number: Option<u32>,
    ) -> PyResult<Py<PyFieldsUpdateReport>> {
        // Read field by field: the abi3 build has no datetime accessors, and
        // the wall-clock values are used as given.
        let now = now
            .map(|now| {
                Ok::<_, PyErr>(rdocx::FieldDateTime {
                    year: now.getattr("year")?.extract()?,
                    month: now.getattr("month")?.extract()?,
                    day: now.getattr("day")?.extract()?,
                    hour: now.getattr("hour")?.extract()?,
                    minute: now.getattr("minute")?.extract()?,
                    second: now.getattr("second")?.extract()?,
                })
            })
            .transpose()?;
        let context = rdocx::FieldEvaluationContext {
            now,
            file_name,
            file_path,
            merge_fields: merge_fields.unwrap_or_default(),
            included_text: included_text.unwrap_or_default(),
            merge_record_number,
            merge_sequence_number,
        };
        let mut candidate = self.inner.clone_for_staging();
        let report = py
            .detach(|| candidate.update_all_fields(&context))
            .map_err(|error| rdocx_to_pyerr(py, error))?;

        // Every returned object, including nested outcomes and tuples, exists
        // before publishing. Returning this owned Py object needs no allocation.
        let json_loads = py.import("json")?.getattr("loads")?;
        let evaluations = report
            .evaluations
            .iter()
            .map(|evaluation| {
                let outcome = json_loads
                    .call1((evaluation.to_json_value()["outcome"].to_string(),))?
                    .cast_into::<PyDict>()?
                    .unbind();
                Py::new(
                    py,
                    PyFieldEvaluation {
                        field_index: evaluation.field_index,
                        instruction: evaluation.instruction.clone(),
                        cached_result: evaluation.cached_result.clone(),
                        outcome,
                    },
                )
            })
            .collect::<PyResult<Vec<_>>>()?;
        let evaluations = PyTuple::new(py, evaluations)?.unbind();
        let diagnostics = PyTuple::new(py, &report.diagnostics)?.unbind();
        let layout = Py::new(
            py,
            PyLayoutBackedFieldUpdateReport {
                page_fields: report.layout.page_fields,
                num_pages_fields: report.layout.num_pages_fields,
                page_reference_fields: report.layout.page_reference_fields,
                section_fields: report.layout.section_fields,
                section_pages_fields: report.layout.section_pages_fields,
                diagnostics: report.layout.diagnostics,
            },
        )?;
        let result = Py::new(
            py,
            PyFieldsUpdateReport {
                ordinary_updated: report.ordinary_updated,
                layout,
                evaluations,
                diagnostics,
                total_updated: report.total_updated,
                saved_cache_scope: report.saved_cache_scope.to_owned(),
            },
        )?;
        self.publish_api_candidate(py, candidate, "Document.update_all_fields")?;

        Ok(result)
    }

    fn update_page_fields(&mut self, py: Python<'_>) -> PyResult<usize> {
        let mut candidate = self.inner.clone_for_staging();
        let updated = py
            .detach(|| candidate.update_page_fields())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if updated != 0 {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.update_page_fields",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(updated)
    }

    fn update_layout_backed_fields(
        &mut self,
        py: Python<'_>,
    ) -> PyResult<Py<PyLayoutBackedFieldUpdateReport>> {
        let mut candidate = self.inner.clone_for_staging();
        let report = py
            .detach(|| candidate.update_layout_backed_fields())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let changed = report.updated_count() != 0;
        let result = Py::new(
            py,
            PyLayoutBackedFieldUpdateReport {
                page_fields: report.page_fields,
                num_pages_fields: report.num_pages_fields,
                page_reference_fields: report.page_reference_fields,
                section_fields: report.section_fields,
                section_pages_fields: report.section_pages_fields,
                diagnostics: report.diagnostics,
            },
        )?;
        if changed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.update_layout_backed_fields",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(result)
    }

    #[pyo3(signature = (index, max_level = 3))]
    fn insert_toc(&mut self, py: Python<'_>, index: usize, max_level: u32) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        if index > candidate.content_count() {
            return Err(PyIndexError::new_err("content index out of range"));
        }
        if !(1..=9).contains(&max_level) {
            return Err(PyValueError::new_err("max_level must be between 1 and 9"));
        }
        candidate
            .insert_toc(index, max_level)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.insert_toc",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(())
    }

    #[getter]
    fn paragraphs(slf: Py<Self>, py: Python<'_>) -> PyResult<Py<PyParagraphCollection>> {
        slf.try_borrow_mut(py)?.ensure_word_authority(py)?;
        Py::new(py, PyParagraphCollection::new(slf))
    }

    #[getter]
    fn tables(slf: Py<Self>, py: Python<'_>) -> PyResult<Py<PyTableCollection>> {
        slf.try_borrow_mut(py)?.ensure_word_authority(py)?;
        Py::new(py, PyTableCollection::new(slf))
    }

    #[pyo3(signature = (text = "", style = None))]
    fn add_paragraph(
        slf: Py<Self>,
        py: Python<'_>,
        text: &str,
        style: Option<&str>,
    ) -> PyResult<Py<PyParagraph>> {
        Self::append_paragraph_candidate(slf, py, text, style, false)
    }

    #[pyo3(signature = (text = "", level = 1))]
    fn add_heading(
        slf: Py<Self>,
        py: Python<'_>,
        text: &str,
        #[pyo3(from_py_with = checked_heading_level)] level: i64,
    ) -> PyResult<Py<PyParagraph>> {
        if !(0..=9).contains(&level) {
            return Err(PyValueError::new_err(
                "heading level must be from 0 through 9",
            ));
        }
        let style = if level == 0 {
            "Title".to_owned()
        } else {
            format!("Heading{level}")
        };
        Self::append_paragraph_candidate(slf, py, text, Some(&style), false)
    }

    fn add_page_break(slf: Py<Self>, py: Python<'_>) -> PyResult<Py<PyParagraph>> {
        Self::append_paragraph_candidate(slf, py, "", None, true)
    }

    #[pyo3(signature = (start_type = None))]
    fn add_section(&self, start_type: Option<&Bound<'_, PyAny>>) -> PyResult<()> {
        let _ = start_type;
        Err(pyo3::exceptions::PyNotImplementedError::new_err(
            "use document.insert_section(len(document.sections)) and document.update_section(index, break_type=...); existing native insertion copies geometry only",
        ))
    }

    #[pyo3(signature = (rows, cols, style = None))]
    fn add_table(
        slf: Py<Self>,
        py: Python<'_>,
        rows: usize,
        cols: usize,
        style: Option<&str>,
    ) -> PyResult<Py<PyTable>> {
        let mut document = slf.try_borrow_mut(py)?;
        let index = document.inner.table_count();
        document.refuse_unsavable_body_edit(py)?;
        // A style may add its definition, so only a plain table splices.
        if style.is_none() {
            let appended = rdocx::Document::detached_table(rows, cols);
            let slot = document.inner.content_count();
            if let Ok((xml, snapshots)) = document.inner.detached_table_owner_snapshots(&appended)
                && let Some(plan) = document.plan_body_splice(
                    py,
                    BodySplice {
                        slot,
                        removed: 0,
                        inserted: Some(SplicedBodyItem::Table(xml, snapshots)),
                    },
                )?
            {
                // Every fallible step precedes the in-place native append.
                let publication = crate::document::WordPublication::AppendBody;
                let prepared =
                    document.prepare_body_splice(plan, "Document.add_table", &publication)?;
                let path = document
                    .revisions
                    .capture_prepared(&prepared.revision, smallvec![PathSeg::Body(index)])
                    .map_err(revision_to_pyerr)?;
                let result = Py::new(
                    py,
                    PyTable::new(slf.clone_ref(py), path)
                        .bind_prepared_splice(&document, &prepared)?,
                )?;
                document.inner.add_table(rows, cols);
                debug_assert_eq!(prepared.plan.table, index);
                document.commit_body_splice(prepared, &publication)?;
                return Ok(result);
            }
        }
        let mut candidate = document.inner.clone_for_staging();
        let style = style
            .map(|value| crate::table::checked_table_style(py, &mut candidate, value))
            .transpose()?;
        let mut table = candidate.add_table(rows, cols);
        if let Some(style) = style {
            table.set_style(&style);
        }
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_table",
            crate::document::WordPublication::AppendBody,
        )?;
        let path = document
            .revisions
            .capture_prepared(&prepared.revision, smallvec![PathSeg::Body(index)])
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyTable::new(slf.clone_ref(py), path)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    fn remove_content(&mut self, py: Python<'_>, index: usize) -> PyResult<bool> {
        if self.inner.plain_direct_paragraph(index)
            && let Some((range, revision)) = self.prepare_tail_body_removal(index)?
        {
            let removed = py
                .detach(|| self.inner.try_remove_content(index))
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            if removed {
                self.commit_tail_body_removal(index, range, revision)?;
            }
            return Ok(removed);
        }
        if let Some(plan) = self.plan_body_splice(
            py,
            BodySplice {
                slot: index,
                removed: 1,
                inserted: None,
            },
        )? {
            let publication = crate::document::WordPublication::Conservative;
            let prepared =
                self.prepare_body_splice(plan, "Document.remove_content", &publication)?;
            let removed = py
                .detach(|| self.inner.try_remove_content(index))
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            if removed {
                self.commit_body_splice(prepared, &publication)?;
            }
            return Ok(removed);
        }
        let mut candidate = self.inner.clone_for_staging();
        let removed = py
            .detach(|| candidate.try_remove_content(index))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        if removed {
            let prepared = self.prepare_word_revision(
                py,
                &candidate,
                "Document.remove_content",
                crate::document::WordPublication::Conservative,
            )?;
            self.commit_word_revision(prepared)?;
            self.install_inner(candidate);
        }
        Ok(removed)
    }

    fn remove_content_range(
        &mut self,
        py: Python<'_>,
        start: usize,
        end: usize,
    ) -> PyResult<usize> {
        let len = self.inner.content_count();
        if start > end || end > len {
            return Err(rdocx_to_pyerr(
                py,
                rdocx::Error::Other("content range is reversed or out of range".to_owned()),
            ));
        }
        if start == end {
            return Ok(0);
        }
        if let Some(plan) = self.plan_body_splice(
            py,
            BodySplice {
                slot: start,
                removed: end - start,
                inserted: None,
            },
        )? {
            let publication = crate::document::WordPublication::Conservative;
            let prepared =
                self.prepare_body_splice(plan, "Document.remove_content_range", &publication)?;
            let removed = py
                .detach(|| self.inner.remove_content_range(start, end))
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            self.commit_body_splice(prepared, &publication)?;
            return Ok(removed);
        }
        let mut candidate = self.inner.clone_for_staging();
        let removed = py
            .detach(|| candidate.remove_content_range(start, end))
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = self.prepare_word_revision(
            py,
            &candidate,
            "Document.remove_content_range",
            crate::document::WordPublication::Conservative,
        )?;
        self.commit_word_revision(prepared)?;
        self.install_inner(candidate);
        Ok(removed)
    }

    fn find_content_index(
        slf: Py<Self>,
        py: Python<'_>,
        content: &Bound<'_, PyAny>,
    ) -> PyResult<usize> {
        if let Ok(text) = content.extract::<String>() {
            return slf
                .try_borrow(py)?
                .inner
                .find_content_index(&text)
                .ok_or_else(|| PyValueError::new_err("text was not found in body content"));
        }
        Self::direct_content_index(&slf, py, content, "content")
    }

    fn find_content_indices<'py>(
        &self,
        py: Python<'py>,
        text: &str,
    ) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.inner.find_content_indices(text))
    }

    #[pyo3(signature = (index, text, style = None))]
    pub(crate) fn insert_paragraph(
        slf: Py<Self>,
        py: Python<'_>,
        index: usize,
        text: &str,
        style: Option<&str>,
    ) -> PyResult<Py<PyParagraph>> {
        let result = {
            let mut document = slf.try_borrow_mut(py)?;
            if index > document.inner.content_count() {
                return Err(PyIndexError::new_err("content index out of range"));
            }
            let style = style
                .map(|value| style_id_of_type(&document.inner, value, rdocx::StyleType::Paragraph))
                .transpose()?;
            document.refuse_non_xml_paragraph_text(py, text)?;
            document.refuse_unsavable_body_edit(py)?;
            // The same edit builds the paragraph read for the inventory and
            // the paragraph placed.
            let edit = |paragraph: &mut rdocx::Paragraph<'_>| {
                if let Some(style) = &style {
                    paragraph.set_style(style);
                }
            };
            let mut inserted = rdocx::Document::detached_text_paragraph(text);
            edit(&mut rdocx::Paragraph::detached(&mut inserted));
            let splice = document.inner.direct_body_paragraph_facts(&inserted);
            if let Ok(Some(facts)) = splice
                && let Some(plan) = document.plan_body_splice(
                    py,
                    BodySplice {
                        slot: index,
                        removed: 0,
                        inserted: Some(SplicedBodyItem::Paragraph(facts.0, facts.1)),
                    },
                )?
            {
                // Every fallible step precedes the in-place native insertion.
                let publication = crate::document::WordPublication::Conservative;
                let prepared = document.prepare_body_splice(
                    plan,
                    "Document.insert_paragraph",
                    &publication,
                )?;
                let path = document
                    .revisions
                    .capture_prepared(
                        &prepared.revision,
                        smallvec![PathSeg::Body(0), PathSeg::Para(prepared.plan.paragraph)],
                    )
                    .map_err(revision_to_pyerr)?;
                let result = Py::new(
                    py,
                    PyParagraph::new(slf.clone_ref(py), path)
                        .bind_prepared_splice(&document, &prepared)?,
                )?;
                edit(&mut document.inner.insert_paragraph(index, text));
                debug_assert_eq!(
                    document.inner.paragraph_index_of_content(index),
                    Some(prepared.plan.paragraph)
                );
                document.commit_body_splice(prepared, &publication)?;
                return Ok(result);
            }
            let mut candidate = document.inner.clone_for_staging();
            edit(&mut candidate.insert_paragraph(index, text));
            let paragraph = candidate
                .paragraph_index_of_content(index)
                .expect("an inserted body paragraph has a paragraph index");
            let prepared = document.prepare_word_revision(
                py,
                &candidate,
                "Document.insert_paragraph",
                crate::document::WordPublication::Conservative,
            )?;
            let path = document
                .revisions
                .capture_prepared(
                    &prepared.revision,
                    smallvec![PathSeg::Body(0), PathSeg::Para(paragraph)],
                )
                .map_err(revision_to_pyerr)?;
            let result = Py::new(
                py,
                PyParagraph::new(slf.clone_ref(py), path)
                    .bind_prepared(py, &document, &prepared, &candidate, None)?,
            )?;
            document.commit_word_revision(prepared)?;
            document.install_inner(candidate);
            result
        };
        Ok(result)
    }

    #[pyo3(signature = (index, rows, cols))]
    fn insert_table(
        slf: Py<Self>,
        py: Python<'_>,
        index: usize,
        rows: usize,
        cols: usize,
    ) -> PyResult<Py<PyTable>> {
        let result = {
            let mut document = slf.try_borrow_mut(py)?;
            if index > document.inner.content_count() {
                return Err(PyIndexError::new_err("content index out of range"));
            }
            document.refuse_unsavable_body_edit(py)?;
            let inserted = rdocx::Document::detached_table(rows, cols);
            if let Ok((xml, snapshots)) = document.inner.detached_table_owner_snapshots(&inserted)
                && let Some(plan) = document.plan_body_splice(
                    py,
                    BodySplice {
                        slot: index,
                        removed: 0,
                        inserted: Some(SplicedBodyItem::Table(xml, snapshots)),
                    },
                )?
            {
                // Every fallible step precedes the in-place native insertion.
                let publication = crate::document::WordPublication::Conservative;
                let prepared =
                    document.prepare_body_splice(plan, "Document.insert_table", &publication)?;
                let path = document
                    .revisions
                    .capture_prepared(
                        &prepared.revision,
                        smallvec![PathSeg::Body(prepared.plan.table)],
                    )
                    .map_err(revision_to_pyerr)?;
                let result = Py::new(
                    py,
                    PyTable::new(slf.clone_ref(py), path)
                        .bind_prepared_splice(&document, &prepared)?,
                )?;
                document.inner.insert_table(index, rows, cols);
                debug_assert_eq!(
                    document.inner.content_index_of_table(prepared.plan.table),
                    Some(index)
                );
                document.commit_body_splice(prepared, &publication)?;
                return Ok(result);
            }
            let mut candidate = document.inner.clone_for_staging();
            candidate.insert_table(index, rows, cols);
            // Preserve the direct body table ordinal while capturing its physical owner.
            let table = (0..candidate.table_count())
                .find(|table| candidate.content_index_of_table(*table) == Some(index))
                .expect("an inserted body table has a table index");
            let prepared = document.prepare_word_revision(
                py,
                &candidate,
                "Document.insert_table",
                crate::document::WordPublication::Conservative,
            )?;
            let path = document
                .revisions
                .capture_prepared(&prepared.revision, smallvec![PathSeg::Body(table)])
                .map_err(revision_to_pyerr)?;
            let result = Py::new(
                py,
                PyTable::new(slf.clone_ref(py), path)
                    .bind_prepared(py, &document, &prepared, &candidate, None)?,
            )?;
            document.commit_word_revision(prepared)?;
            document.install_inner(candidate);
            result
        };
        Ok(result)
    }

    fn pop_content(
        slf: Py<Self>,
        py: Python<'_>,
        index: &Bound<'_, PyAny>,
    ) -> PyResult<Py<PyContentFragment>> {
        let location = if let Ok(item) = index.cast::<PyStoryItem>() {
            slf.try_borrow(py)?.native_location(py, &item.borrow())?
        } else {
            let index = body_index_argument(index, "index must be an int or a StoryItem")?;
            let location = slf.try_borrow(py)?.body_location(py, index)?;
            if index == slf.try_borrow(py)?.inner.content_count() {
                return Err(PyIndexError::new_err("content index out of range"));
            }
            location
        };
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        let fragment = candidate
            .remove_content_at(&location)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.pop_content",
            crate::document::WordPublication::Conservative,
        )?;
        let result = Py::new(py, PyContentFragment { inner: fragment })?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }

    fn insert_content(
        slf: Py<Self>,
        py: Python<'_>,
        destination: &Bound<'_, PyAny>,
        fragment: PyRef<'_, PyContentFragment>,
    ) -> PyResult<()> {
        // A story item names the boundary before it, and a story its end.
        let location = if let Ok(item) = destination.cast::<PyStoryItem>() {
            slf.try_borrow(py)?.native_location(py, &item.borrow())?
        } else if let Ok(story) = destination.cast::<PyStory>() {
            rdocx::ContentLocation::end(slf.try_borrow(py)?.native_story(py, &story.borrow())?)
        } else {
            let destination = body_index_argument(
                destination,
                "destination must be an int, a StoryItem or a Story",
            )?;
            slf.try_borrow(py)?.body_location(py, destination)?
        };
        let fragment = fragment.inner.clone();
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .insert_content(&location, fragment)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.insert_content",
            crate::document::WordPublication::Conservative,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(())
    }

    fn clone_content(
        slf: Py<Self>,
        py: Python<'_>,
        source: &Bound<'_, PyAny>,
        destination: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let source_index = Self::direct_content_index(&slf, py, source, "source")?;
        let destination = destination
            .extract::<usize>()
            .map_err(|_| PyTypeError::new_err("destination must be a direct body index integer"))?;
        let (source, destination) = {
            let document = slf.try_borrow(py)?;
            let mut locations = document.body_locations(py, &[source_index, destination])?;
            let destination = locations.pop().expect("two requested body locations");
            let source = locations.pop().expect("two requested body locations");
            (source, destination)
        };
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .clone_content(&source, &destination)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.clone_content",
            crate::document::WordPublication::Conservative,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(())
    }

    fn move_content(
        slf: Py<Self>,
        py: Python<'_>,
        source: &Bound<'_, PyAny>,
        destination: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let source_index = Self::direct_content_index(&slf, py, source, "source")?;
        let destination = destination
            .extract::<usize>()
            .map_err(|_| PyTypeError::new_err("destination must be a direct body index integer"))?;
        let (source, destination) = {
            let document = slf.try_borrow(py)?;
            let mut locations = document.body_locations(py, &[source_index, destination])?;
            let destination = locations.pop().expect("two requested body locations");
            let source = locations.pop().expect("two requested body locations");
            (source, destination)
        };
        let mut document = slf.try_borrow_mut(py)?;
        let mut candidate = document.inner.clone_for_staging();
        candidate
            .move_content(&source, &destination)
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.move_content",
            crate::document::WordPublication::Conservative,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(())
    }

    #[getter]
    fn fonts(&self, py: Python<'_>) -> PyResult<Py<PyTuple>> {
        let fonts = self.inner.try_fonts().map_err(|e| rdocx_to_pyerr(py, e))?;
        let mut snapshots = Vec::new();
        snapshots.try_reserve_exact(fonts.len()).map_err(|_| {
            pyo3::exceptions::PyMemoryError::new_err("font listing allocation failed")
        })?;
        for font in fonts {
            snapshots.push(PyFontDefinition::snapshot(py, font)?);
        }
        Ok(PyTuple::new(py, snapshots)?.unbind())
    }
    fn set_font(&mut self, py: Python<'_>, font: PyRef<'_, PyFontDefinition>) -> PyResult<()> {
        if !font.embedded_fonts.bind(py).is_empty() {
            return Err(PyValueError::new_err(
                "set_font accepts descriptive records only, use embed_font",
            ));
        }
        let native = rdocx::FontDefinition {
            name: font.name.clone(),
            alternate_name: font.alternate_name.clone(),
            family: font.family.clone(),
            pitch: font.pitch.clone(),
            embedded_fonts: Vec::new(),
        };
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_font(native)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.set_font")
    }
    fn remove_font(
        &mut self,
        py: Python<'_>,
        name: &str,
    ) -> PyResult<Option<Py<PyFontDefinition>>> {
        let mut candidate = self.inner.clone_for_staging();
        let removed = candidate
            .remove_font(name)
            .map_err(|e| rdocx_to_pyerr(py, e))?
            .map(|font| PyFontDefinition::snapshot(py, font))
            .transpose()?;
        self.publish_api_candidate(py, candidate, "Document.remove_font")?;
        Ok(removed)
    }
    #[pyo3(signature = (name, kind="regular"))]
    fn remove_embedded_font(
        &mut self,
        py: Python<'_>,
        name: &str,
        kind: &str,
    ) -> PyResult<Option<Py<PyEmbeddedFont>>> {
        let kind = checked_font_kind(kind)?;
        let mut candidate = self.inner.clone_for_staging();
        let removed = candidate
            .remove_embedded_font(name, kind)
            .map_err(|e| rdocx_to_pyerr(py, e))?
            .map(|font| PyEmbeddedFont::snapshot(py, font))
            .transpose()?;
        self.publish_api_candidate(py, candidate, "Document.remove_embedded_font")?;
        Ok(removed)
    }
    #[pyo3(signature = (name, font, kind="regular", *, license, font_key=None, subsetted=false))]
    #[allow(clippy::too_many_arguments)] // Explicit operands match the native font authoring contract.
    fn embed_font(
        &mut self,
        py: Python<'_>,
        name: &str,
        font: &Bound<'_, PyAny>,
        kind: &str,
        license: PyRef<'_, PyFontEmbeddingLicense>,
        font_key: Option<String>,
        subsetted: bool,
    ) -> PyResult<()> {
        let kind = checked_font_kind(kind)?;
        let license = checked_font_license(&license)?;
        let data = checked_font_input(font)?;
        let key = match font_key {
            Some(key) => key,
            None => rdocx::derive_font_key(&data).map_err(|e| rdocx_to_pyerr(py, e))?,
        };
        let font = rdocx::EmbeddedFont::new(kind, data, key, license).with_subsetted(subsetted);
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .embed_font(name, font)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.embed_font")
    }

    #[getter]
    fn embed_true_type_fonts(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        self.inner
            .embed_true_type_fonts()
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
    #[setter]
    fn set_embed_true_type_fonts(&mut self, py: Python<'_>, value: Option<bool>) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_embed_true_type_fonts(value)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.set_embed_true_type_fonts")
    }
    #[getter]
    fn embed_system_fonts(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        self.inner
            .embed_system_fonts()
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
    #[setter]
    fn set_embed_system_fonts(&mut self, py: Python<'_>, value: Option<bool>) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_embed_system_fonts(value)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.set_embed_system_fonts")
    }
    #[getter]
    fn save_subset_fonts(&self, py: Python<'_>) -> PyResult<Option<bool>> {
        self.inner
            .save_subset_fonts()
            .map_err(|e| rdocx_to_pyerr(py, e))
    }
    #[setter]
    fn set_save_subset_fonts(&mut self, py: Python<'_>, value: Option<bool>) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_save_subset_fonts(value)
            .map_err(|e| rdocx_to_pyerr(py, e))?;
        self.publish_api_candidate(py, candidate, "Document.set_save_subset_fonts")
    }

    fn set_mail_merge_package(
        &mut self,
        py: Python<'_>,
        options: &Bound<'_, PyMailMergePackageOptions>,
    ) -> PyResult<()> {
        let mut candidate = self.inner.clone_for_staging();
        candidate
            .set_mail_merge_package(options.borrow().inner.clone())
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.set_mail_merge_package")
    }

    fn mail_merge_package(&self, py: Python<'_>) -> PyResult<Option<PyMailMergePackageOptions>> {
        Ok(self
            .inner
            .mail_merge_package()
            .map_err(|error| rdocx_to_pyerr(py, error))?
            .map(|inner| PyMailMergePackageOptions { inner }))
    }

    fn remove_mail_merge_package(&mut self, py: Python<'_>) -> PyResult<bool> {
        let mut candidate = self.inner.clone_for_staging();
        let removed = candidate
            .remove_mail_merge_package()
            .map_err(|error| rdocx_to_pyerr(py, error))?;
        self.publish_api_candidate(py, candidate, "Document.remove_mail_merge_package")?;
        Ok(removed)
    }

    #[pyo3(
        signature = (*, policy = "offline", external_records = None),
        text_signature = "($self, *, policy='offline', external_records=None)"
    )]
    fn prepare_mail_merge_data(
        &self,
        py: Python<'_>,
        policy: &str,
        external_records: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyMailMergePreparedData> {
        let native_policy = match policy {
            "offline" => rdocx::MailMergeSourcePolicy::Offline,
            "caller_supplied" => rdocx::MailMergeSourcePolicy::CallerSupplied,
            _ => {
                return Err(PyValueError::new_err(
                    "policy must be 'offline' or 'caller_supplied'",
                ));
            }
        };
        let prepared = if let Some(external_records) = external_records {
            require_carrier_sequence(external_records, "external_records")?;
            let probe = self
                .inner
                .prepare_mail_merge_data(native_policy, Some(&[]))
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            if !probe.diagnostics.is_empty() {
                probe
            } else {
                let rows = copied_external_rows(py, external_records)?;
                self.inner
                    .prepare_mail_merge_data(native_policy, Some(&rows))
                    .map_err(|error| rdocx_to_pyerr(py, error))?
            }
        } else {
            self.inner
                .prepare_mail_merge_data(native_policy, None)
                .map_err(|error| rdocx_to_pyerr(py, error))?
        };
        Ok(PyMailMergePreparedData { inner: prepared })
    }
}

fn parse_render_options(
    revision_view: &str,
    revision_style: &str,
) -> PyResult<rdocx::RenderOptions> {
    let revision_view = match revision_view {
        "accepted" => rdocx::RevisionView::Accepted,
        "tracked" => rdocx::RevisionView::Tracked,
        other => {
            return Err(PyValueError::new_err(format!(
                "unknown revision view {other:?}, expected accepted or tracked"
            )));
        }
    };
    let revision_style = match revision_style {
        "plain" => rdocx::RevisionStyle::Plain,
        "legal" => rdocx::RevisionStyle::Legal,
        other => {
            return Err(PyValueError::new_err(format!(
                "unknown revision style {other:?}, expected plain or legal"
            )));
        }
    };
    if revision_style != rdocx::RevisionStyle::Plain
        && revision_view != rdocx::RevisionView::Tracked
    {
        return Err(PyValueError::new_err(
            "revision_style applies only with revision_view=\"tracked\"",
        ));
    }
    Ok(rdocx::RenderOptions {
        revision_view,
        revision_style,
        use_system_fonts: false,
    })
}

fn parse_raster_format(
    format: &str,
    quality: u8,
    transparent: bool,
) -> rdocx::Result<rdocx::RasterFormat> {
    match format {
        "png" => Ok(rdocx::RasterFormat::Png {
            transparent_background: transparent,
        }),
        "jpg" | "jpeg" => Ok(rdocx::RasterFormat::Jpeg { quality }),
        "tif" | "tiff" => Ok(rdocx::RasterFormat::Tiff),
        other => Err(rdocx::Error::Other(format!(
            "unknown raster format {other:?}, expected png, jpeg, or tiff"
        ))),
    }
}

fn parse_comparison_granularity(name: &str) -> rdocx::Result<rdocx::ComparisonGranularity> {
    match name {
        "run" => Ok(rdocx::ComparisonGranularity::Run),
        "word" => Ok(rdocx::ComparisonGranularity::Word),
        "character" => Ok(rdocx::ComparisonGranularity::Character),
        other => Err(rdocx::Error::Other(format!(
            "unknown comparison granularity {other:?}, expected run, word, or character"
        ))),
    }
}

/// Story names follow `Story.kind`, so `body` selects the main story.
fn parse_comparison_story(name: &str) -> rdocx::Result<rdocx::ComparisonStoryKind> {
    match name {
        "body" => Ok(rdocx::ComparisonStoryKind::Main),
        "header" => Ok(rdocx::ComparisonStoryKind::Header),
        "footer" => Ok(rdocx::ComparisonStoryKind::Footer),
        "comment" => Ok(rdocx::ComparisonStoryKind::Comment),
        "text_box" => Ok(rdocx::ComparisonStoryKind::TextBox),
        "footnote" => Ok(rdocx::ComparisonStoryKind::Footnote),
        "endnote" => Ok(rdocx::ComparisonStoryKind::Endnote),
        other => Err(rdocx::Error::Other(format!(
            "unknown comparison story {other:?}, expected body, header, footer, comment, \
             text_box, footnote, or endnote"
        ))),
    }
}

// Native snapshots bind causal state without changing their visible value equality.

impl PyDocument {
    fn owned_story_snapshot(&self, story: &rdocx::StoryId) -> PyResult<PyStory> {
        let mut snapshot = story_snapshot(story);
        snapshot.binding = Some(self.capture_snapshot(smallvec![])?);
        Ok(snapshot)
    }

    fn validate_owned_story(&self, py: Python<'_>, story: &PyStory) -> PyResult<()> {
        let Some(path) = &story.binding else {
            return Ok(());
        };
        if !path.belongs_to(&self.revisions) {
            return Err(PyValueError::new_err(
                "story belongs to a different document",
            ));
        }
        path.validate_scopes(
            &self.revisions,
            "story",
            "Re-fetch it with document.stories.",
        )
        .map_err(|error| crate::stale_to_pyerr(py, error))
    }

    fn validate_owned_item(&self, py: Python<'_>, item: &PyStoryItem) -> PyResult<()> {
        if let Some(path) = &item.binding {
            if !path.belongs_to(&self.revisions) {
                return Err(PyValueError::new_err(
                    "story item belongs to a different document",
                ));
            }
            path.validate_scopes(
                &self.revisions,
                "story item",
                "Re-fetch it with document.story_items.",
            )
            .map_err(|error| crate::stale_to_pyerr(py, error))?;
        }
        self.validate_owned_story(py, &item.story)
    }
}

impl PartialEq for PyStory {
    fn eq(&self, other: &Self) -> bool {
        self.kind == other.kind
            && self.part_name == other.part_name
            && self.owner_index == other.owner_index
    }
}
impl Eq for PyStory {}
impl PartialEq for PyStoryItem {
    fn eq(&self, other: &Self) -> bool {
        self.story == other.story
            && self.kind == other.kind
            && self.index_path == other.index_path
            && self.direct_body_index == other.direct_body_index
            && self.text == other.text
            && self.xml == other.xml
            && self.revision == other.revision
    }
}
impl Eq for PyStoryItem {}

fn collect_caller_fonts<'py>(
    py: Python<'py>,
    fonts: Option<Vec<(String, Bound<'py, PyBytes>)>>,
    font_dir: Option<PathBuf>,
    font_dirs: Option<Bound<'py, PyAny>>,
) -> PyResult<Option<Vec<oxml_layout::FontFile>>> {
    if fonts.is_none() && font_dir.is_none() && font_dirs.is_none() {
        return Ok(None);
    }
    if font_dir.is_some() && font_dirs.is_some() {
        return Err(PyValueError::new_err(
            "font_dir and font_dirs cannot be supplied together",
        ));
    }
    let explicit = fonts
        .unwrap_or_default()
        .into_iter()
        .map(|(family, data)| oxml_layout::FontFile {
            family,
            data: std::sync::Arc::from(data.as_bytes()),
        })
        .collect::<Vec<_>>();
    let directories = match font_dirs {
        Some(paths) => {
            if paths.is_instance_of::<PyString>() || paths.is_instance_of::<PyBytes>() {
                return Err(PyTypeError::new_err(
                    "font_dirs must be a sequence of paths, not a scalar string or bytes",
                ));
            }
            paths
                .extract::<Vec<PathBuf>>()
                .map_err(|_| PyTypeError::new_err("font_dirs must be a sequence of paths"))?
        }
        None => font_dir.into_iter().collect(),
    };
    py.detach(|| {
        for directory in &directories {
            let metadata = std::fs::metadata(directory).map_err(|error| {
                std::io::Error::new(
                    error.kind(),
                    format!("font directory {}: {error}", directory.display()),
                )
            })?;
            if !metadata.is_dir() {
                return Err(std::io::Error::new(
                    std::io::ErrorKind::NotADirectory,
                    format!("font directory {} is not a directory", directory.display()),
                ));
            }
        }
        Ok::<_, std::io::Error>(())
    })
    .map_err(PyErr::from)?;
    let selected = py
        .detach(|| {
            let mut selected = Vec::new();
            for directory in directories {
                selected.extend(oxml_layout::FontFile::from_dir(&directory)?);
            }
            selected.extend(explicit);
            Ok::<_, oxml_layout::LayoutError>(selected)
        })
        .map_err(|error| rdocx_to_pyerr(py, rdocx::Error::Layout(error)))?;
    Ok((!selected.is_empty()).then_some(selected))
}

#[pyclass(name = "OdtDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyOdtDiagnostic {
    pub path: String,
    pub message: String,
}

#[pyclass(name = "RtfDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyRtfDiagnostic {
    pub offset: usize,
    pub destination: Option<String>,
    pub message: String,
}

#[pyclass(name = "EpubDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyEpubDiagnostic {
    pub path: String,
    pub message: String,
}

#[pyclass(name = "TextDiagnostic", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyTextDiagnostic {
    pub message: String,
}

#[pyclass(name = "ValidationFinding", frozen, get_all, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyValidationFinding {
    pub severity: String,
    pub message: String,
}

#[pyclass(name = "OdtExportResult", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyOdtExportResult {
    bytes: Vec<u8>,
    diagnostics: Vec<PyOdtDiagnostic>,
}
#[pymethods]
impl PyOdtExportResult {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.bytes)
    }
    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.diagnostics.iter().cloned())
    }
}

#[pyclass(name = "RtfExportResult", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyRtfExportResult {
    bytes: Vec<u8>,
    diagnostics: Vec<PyRtfDiagnostic>,
}
#[pymethods]
impl PyRtfExportResult {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.bytes)
    }
    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.diagnostics.iter().cloned())
    }
}

#[pyclass(name = "EpubExportResult", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyEpubExportResult {
    bytes: Vec<u8>,
    diagnostics: Vec<PyEpubDiagnostic>,
}
#[pymethods]
impl PyEpubExportResult {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.bytes)
    }
    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.diagnostics.iter().cloned())
    }
}

#[pyclass(name = "TextReport", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyTextReport {
    text: String,
    scope: String,
    revision_view: String,
    diagnostics: Vec<PyTextDiagnostic>,
}
#[pymethods]
impl PyTextReport {
    #[getter]
    fn text(&self) -> &str {
        &self.text
    }
    #[getter]
    fn scope(&self) -> &str {
        &self.scope
    }
    #[getter]
    fn revision_view(&self) -> &str {
        &self.revision_view
    }
    #[getter]
    fn diagnostics<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.diagnostics.iter().cloned())
    }
}
impl From<rdocx::TextReport> for PyTextReport {
    fn from(report: rdocx::TextReport) -> Self {
        Self {
            text: report.text,
            scope: report.scope.to_owned(),
            revision_view: report.revision_view.to_owned(),
            diagnostics: report
                .diagnostics
                .into_iter()
                .map(|d| PyTextDiagnostic { message: d.message })
                .collect(),
        }
    }
}
#[pyclass(name = "ValidationReport", frozen, eq, skip_from_py_object)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyValidationReport {
    findings: Vec<PyValidationFinding>,
}
impl From<rdocx::ValidationReport> for PyValidationReport {
    fn from(report: rdocx::ValidationReport) -> Self {
        Self {
            findings: report
                .findings
                .into_iter()
                .map(|finding| PyValidationFinding {
                    severity: match finding.severity {
                        rdocx::ValidationSeverity::Error => "error",
                        rdocx::ValidationSeverity::Warning => "warning",
                    }
                    .to_owned(),
                    message: finding.message,
                })
                .collect(),
        }
    }
}
#[pymethods]
impl PyValidationReport {
    #[getter]
    fn findings<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyTuple>> {
        PyTuple::new(py, self.findings.iter().cloned())
    }
    #[getter]
    fn is_valid(&self) -> bool {
        self.findings
            .iter()
            .all(|finding| finding.severity != "error")
    }
}
#[pyfunction]
pub fn validate_bytes(data: &[u8], py: Python<'_>) -> PyResult<PyValidationReport> {
    py.detach(|| rdocx::validate_document_bytes(data))
        .map(Into::into)
        .map_err(|error| rdocx_to_pyerr(py, error))
}
#[pyfunction]
pub fn validate_file(path: PathBuf, py: Python<'_>) -> PyResult<PyValidationReport> {
    py.detach(|| rdocx::validate_document_file(path))
        .map(Into::into)
        .map_err(|error| rdocx_to_pyerr(py, error))
}

fn type_name(value: &Bound<'_, PyAny>) -> String {
    value
        .get_type()
        .name()
        .map(|name| name.to_string())
        .unwrap_or_else(|_| "object".to_owned())
}

fn is_mapping(value: &Bound<'_, PyAny>) -> PyResult<bool> {
    Ok(value.is_instance_of::<PyDict>())
}

/// The deepest nesting of dicts and lists template data may use.
const MAX_TEMPLATE_DATA_DEPTH: usize = 256;

/// Caller-facing template refusals are `ValueError`. Other native failures
/// keep the shared error class.
fn template_render_pyerr(py: Python<'_>, error: rdocx::Error) -> PyErr {
    if let rdocx::Error::Other(message) = &error
        && (message.starts_with("invalid template:")
            || message.starts_with("unsupported template grammar version "))
    {
        return PyValueError::new_err(message.clone());
    }
    rdocx_to_pyerr(py, error)
}

/// Convert template data to JSON. `path` names the value in error messages,
/// and `open` holds the containers being converted, to refuse a cycle and
/// bound the depth.
fn template_value(
    value: &Bound<'_, PyAny>,
    path: &str,
    open: &mut Vec<usize>,
) -> PyResult<serde_json::Value> {
    use serde_json::Value;

    if value.is_none() {
        return Ok(Value::Null);
    }
    if let Ok(flag) = value.cast::<PyBool>() {
        return Ok(Value::Bool(flag.is_true()));
    }
    if value.is_instance_of::<PyInt>() {
        if let Ok(number) = value.extract::<i64>() {
            return Ok(Value::from(number));
        }
        if let Ok(number) = value.extract::<u64>() {
            return Ok(Value::from(number));
        }
        return Err(PyValueError::new_err(format!(
            "template data {path} is an integer outside the 64-bit range; pass it as a str"
        )));
    }
    if let Ok(number) = value.cast::<PyFloat>() {
        return serde_json::Number::from_f64(number.value())
            .map(Value::Number)
            .ok_or_else(|| {
                PyValueError::new_err(format!(
                    "template data {path} is {}, which has no text form; pass a str instead",
                    number.value()
                ))
            });
    }
    if let Ok(text) = value.cast::<PyString>() {
        return Ok(Value::String(text.to_cow()?.into_owned()));
    }
    let container =
        is_mapping(value)? || value.is_instance_of::<PyList>() || value.is_instance_of::<PyTuple>();
    if container {
        let identity = value.as_ptr() as usize;
        if open.contains(&identity) {
            return Err(PyValueError::new_err(format!(
                "template data {path} contains itself; template data must be a tree"
            )));
        }
        if open.len() == MAX_TEMPLATE_DATA_DEPTH {
            return Err(PyValueError::new_err(format!(
                "template data {path} nests deeper than {MAX_TEMPLATE_DATA_DEPTH} dicts and lists"
            )));
        }
        open.push(identity);
        let converted = template_container(value, path, open);
        open.pop();
        return converted;
    }
    let datetime = value.py().import("datetime")?;
    let hint = if value.is_instance(&datetime.getattr("date")?)?
        || value.is_instance(&datetime.getattr("time")?)?
    {
        "format it first, for example with value.strftime(\"%d %B %Y\") or value.isoformat()"
    } else {
        "convert it to a str, int, float, bool, None, dict or list first"
    };
    Err(PyTypeError::new_err(format!(
        "template data {path} is a {}, which a template cannot render; {hint}",
        type_name(value)
    )))
}

/// Convert one dict or list of template data.
fn template_container(
    value: &Bound<'_, PyAny>,
    path: &str,
    open: &mut Vec<usize>,
) -> PyResult<serde_json::Value> {
    use serde_json::Value;

    if is_mapping(value)? {
        let mut object = serde_json::Map::new();
        for (key, item) in value.cast::<PyDict>()?.iter() {
            let Ok(key) = key.extract::<String>() else {
                return Err(PyTypeError::new_err(format!(
                    "template data {path} has a {} key; tag paths need str keys",
                    type_name(&key)
                )));
            };
            let value = template_value(&item, &format!("{path}[{key:?}]"), open)?;
            object.insert(key, value);
        }
        return Ok(Value::Object(object));
    }
    let mut array = Vec::new();
    let items = if let Ok(list) = value.cast::<PyList>() {
        list.iter().collect::<Vec<_>>()
    } else {
        value.cast::<PyTuple>()?.iter().collect::<Vec<_>>()
    };
    for (index, item) in items.iter().enumerate() {
        array.push(template_value(item, &format!("{path}[{index}]"), open)?);
    }
    Ok(Value::Array(array))
}

/// Caller authorization is required independently of the font's own fsType bits.
#[pyclass(
    name = "FontEmbeddingLicense",
    frozen,
    get_all,
    eq,
    skip_from_py_object
)]
#[derive(Clone, PartialEq, Eq)]
pub struct PyFontEmbeddingLicense {
    pub authorized: bool,
    pub identity: String,
}
#[pymethods]
impl PyFontEmbeddingLicense {
    #[new]
    #[pyo3(signature = (*, authorized, identity))]
    fn new(authorized: bool, identity: String) -> Self {
        Self {
            authorized,
            identity,
        }
    }
}

fn checked_font_input(font: &Bound<'_, PyAny>) -> PyResult<Vec<u8>> {
    use std::io::Read;
    const LIMIT: usize = 64 * 1024 * 1024;
    let copy = |source: &[u8]| -> PyResult<Vec<u8>> {
        if source.len() > LIMIT {
            return Err(PyValueError::new_err("font exceeds 64 MiB input bound"));
        }
        let mut data = Vec::new();
        data.try_reserve_exact(source.len()).map_err(|_| {
            pyo3::exceptions::PyMemoryError::new_err("font input allocation failed")
        })?;
        data.extend_from_slice(source);
        Ok(data)
    };
    if let Ok(bytes) = font.cast::<PyBytes>() {
        return copy(bytes.as_bytes());
    }
    if let Ok(path) = font.extract::<PathBuf>() {
        let file = std::fs::File::open(path)
            .map_err(|e| pyo3::exceptions::PyOSError::new_err(e.to_string()))?;
        if file
            .metadata()
            .map_err(|e| pyo3::exceptions::PyOSError::new_err(e.to_string()))?
            .len()
            > LIMIT as u64
        {
            return Err(PyValueError::new_err("font exceeds 64 MiB input bound"));
        }
        let mut data = Vec::new();
        let mut input = file.take((LIMIT + 1) as u64);
        let mut chunk = [0u8; 8192];
        loop {
            let count = input
                .read(&mut chunk)
                .map_err(|e| pyo3::exceptions::PyOSError::new_err(e.to_string()))?;
            if count == 0 {
                break;
            }
            if count > LIMIT - data.len() {
                return Err(PyValueError::new_err("font exceeds 64 MiB input bound"));
            }
            data.try_reserve_exact(count).map_err(|_| {
                pyo3::exceptions::PyMemoryError::new_err("font input allocation failed")
            })?;
            data.extend_from_slice(&chunk[..count]);
        }
        return Ok(data);
    }
    let read = font.getattr("read").map_err(|_| {
        PyTypeError::new_err("font must be bytes, a filesystem path or a binary reader")
    })?;
    let mut data = Vec::new();
    loop {
        let remaining = LIMIT - data.len();
        let value = read.call1(((remaining + 1).min(8192),))?;
        let bytes = value
            .cast::<PyBytes>()
            .map_err(|_| PyTypeError::new_err("font reader must return bytes"))?;
        let chunk = bytes.as_bytes();
        if chunk.is_empty() {
            return Ok(data);
        }
        if chunk.len() > remaining {
            return Err(PyValueError::new_err("font exceeds 64 MiB input bound"));
        }
        let needed = data.len() + chunk.len();
        if needed > data.capacity() {
            let capacity = data
                .capacity()
                .saturating_mul(2)
                .clamp(8192, LIMIT)
                .max(needed);
            data.try_reserve_exact(capacity - data.len()).map_err(|_| {
                pyo3::exceptions::PyMemoryError::new_err("font input allocation failed")
            })?;
        }
        data.extend_from_slice(chunk);
    }
}

fn font_kind_name(kind: rdocx::EmbeddedFontKind) -> &'static str {
    match kind {
        rdocx::EmbeddedFontKind::Regular => "regular",
        rdocx::EmbeddedFontKind::Bold => "bold",
        rdocx::EmbeddedFontKind::Italic => "italic",
        rdocx::EmbeddedFontKind::BoldItalic => "bold_italic",
    }
}
fn checked_font_kind(kind: &str) -> PyResult<rdocx::EmbeddedFontKind> {
    match kind {
        "regular" => Ok(rdocx::EmbeddedFontKind::Regular),
        "bold" => Ok(rdocx::EmbeddedFontKind::Bold),
        "italic" => Ok(rdocx::EmbeddedFontKind::Italic),
        "bold_italic" => Ok(rdocx::EmbeddedFontKind::BoldItalic),
        _ => Err(PyValueError::new_err(
            "font kind must be regular, bold, italic or bold_italic",
        )),
    }
}
fn checked_font_license(license: &PyFontEmbeddingLicense) -> PyResult<rdocx::FontEmbeddingLicense> {
    if !license.authorized || license.identity.trim().is_empty() {
        return Err(PyValueError::new_err(
            "font embedding requires explicit authorization and nonempty license identity",
        ));
    }
    Ok(rdocx::FontEmbeddingLicense::new(
        license.authorized,
        license.identity.clone(),
    ))
}

#[pyclass(name = "EmbeddedFont", frozen, get_all, skip_from_py_object)]
pub struct PyEmbeddedFont {
    pub kind: &'static str,
    pub data: Py<PyBytes>,
    pub font_key: String,
    pub subsetted: bool,
    pub license: Py<PyFontEmbeddingLicense>,
}
impl PyEmbeddedFont {
    fn snapshot(py: Python<'_>, font: rdocx::EmbeddedFont) -> PyResult<Py<Self>> {
        let data = PyBytes::new_with(py, font.data.len(), |out| {
            out.copy_from_slice(&font.data);
            Ok(())
        })?
        .unbind();
        let license = Py::new(
            py,
            PyFontEmbeddingLicense {
                authorized: font.license.authorized,
                identity: font.license.identity,
            },
        )?;
        Py::new(
            py,
            Self {
                kind: font_kind_name(font.kind),
                data,
                font_key: font.font_key,
                subsetted: font.subsetted,
                license,
            },
        )
    }
}
#[pyclass(name = "FontDefinition", frozen, get_all, skip_from_py_object)]
pub struct PyFontDefinition {
    pub name: String,
    pub alternate_name: Option<String>,
    pub family: Option<String>,
    pub pitch: Option<String>,
    pub embedded_fonts: Py<PyTuple>,
}
#[pymethods]
impl PyFontDefinition {
    #[new]
    #[pyo3(signature = (name, *, alternate_name=None, family=None, pitch=None))]
    fn new(
        py: Python<'_>,
        name: String,
        alternate_name: Option<String>,
        family: Option<String>,
        pitch: Option<String>,
    ) -> PyResult<Self> {
        Ok(Self {
            name,
            alternate_name,
            family,
            pitch,
            embedded_fonts: PyTuple::new(py, Vec::<Py<PyEmbeddedFont>>::new())?.unbind(),
        })
    }
}
impl PyFontDefinition {
    fn snapshot(py: Python<'_>, font: rdocx::FontDefinition) -> PyResult<Py<Self>> {
        let mut faces = Vec::new();
        faces
            .try_reserve_exact(font.embedded_fonts.len())
            .map_err(|_| {
                pyo3::exceptions::PyMemoryError::new_err("font snapshot allocation failed")
            })?;
        for font in font.embedded_fonts {
            faces.push(PyEmbeddedFont::snapshot(py, font)?);
        }
        let embedded_fonts = PyTuple::new(py, faces)?.unbind();
        Py::new(
            py,
            Self {
                name: font.name,
                alternate_name: font.alternate_name,
                family: font.family,
                pitch: font.pitch,
                embedded_fonts,
            },
        )
    }
}

#[cfg(test)]
fn fx237_legacy_word_owner_locations(
    document: &rdocx::Document,
) -> rdocx::Result<Vec<WordOwnerAddress>> {
    let mut result = Vec::new();
    let mut table_ordinals = HashMap::new();
    let table_facts = word_table_read_facts(document);
    let snapshots = document.story_item_snapshots()?;
    let mut body_slots = HashMap::new();
    let mut cell_parents = HashMap::new();
    for snapshot in &snapshots {
        let location = snapshot.location();
        if location.story().kind() == rdocx::StoryKind::Body
            && snapshot.is_direct_child()
            && matches!(
                location.item_kind(),
                rdocx::StoryItemKind::Paragraph | rdocx::StoryItemKind::ContentControl
            )
        {
            body_slots.insert(location.clone(), snapshot.direct_body_index());
        }
    }
    for snapshot in &snapshots {
        if snapshot.location().item_kind() != rdocx::StoryItemKind::Table {
            continue;
        }
        let location = snapshot.location().clone();
        let ordinal = table_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let table_index = result.len();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Table(location.clone()),
            parent: None,
            projection_ordinal,
            read_facts: table_facts.get(&location).cloned().unwrap_or_default(),
            body_slot: if snapshot.is_direct_child() {
                snapshot.direct_body_index()
            } else {
                None
            },
        });
        let cells = document.read_story_table(&location, |table| {
            (0..table.row_count())
                .flat_map(|row| {
                    let count = table.row(row).map_or(0, |row| row.cell_count());
                    (0..count).map(move |cell| (row, cell))
                })
                .collect::<Vec<_>>()
        })?;
        for (row, cell) in cells {
            let story = document.story_table_cell(&location, row, cell)?;
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Cell {
                    table: location.clone(),
                    row,
                    cell,
                    story,
                },
                parent: Some(table_index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for (index, address) in result.iter().enumerate() {
        if let WordOwnerLocation::Cell { story, .. } = &address.location {
            cell_parents
                .entry((
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .or_insert(index);
        }
    }
    // Join nested table routes through their actual physical cell owner. An
    // unresolved route stays conservative rather than acquiring an ordinal parent.
    for address in &mut result {
        if let WordOwnerLocation::Table(location) = &address.location {
            let story = location.story();
            let parent = cell_parents
                .get(&(
                    story.kind(),
                    story.part_name().to_owned(),
                    story.owner_index(),
                ))
                .copied();
            address.parent = parent;
        }
    }
    let mut paragraph_ordinals = HashMap::new();
    for (location, xml) in document.story_range_paragraphs()? {
        let story = location.story();
        let parent = cell_parents
            .get(&(
                story.kind(),
                story.part_name().to_owned(),
                story.owner_index(),
            ))
            .copied();
        let ordinal = paragraph_ordinals
            .entry(location.story().clone())
            .or_insert(0usize);
        let projection_ordinal = Some(*ordinal);
        *ordinal += 1;
        let index = result.len();
        let paragraph = rdocx_oxml::CT_P::from_xml_fragment(&xml)?;
        // Reuse the containing item's fact from this exact immutable source
        // inventory, matching the native paragraph snapshot's containing route.
        let body_slot = if location.story().kind() == rdocx::StoryKind::Body {
            let containing = match location.index_path() {
                [_] => Some(location.clone()),
                [control, _] => Some(rdocx::ContentLocation::new(
                    location.story().clone(),
                    rdocx::StoryItemKind::ContentControl,
                    vec![*control],
                )),
                _ => None,
            };
            containing.and_then(|containing| body_slots.get(&containing).copied().flatten())
        } else {
            None
        };
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Paragraph(location.clone()),
            parent,
            body_slot,
            projection_ordinal,
            read_facts: WordReadFacts::Paragraph(paragraph.accepted_text()),
        });
        for path in paragraph.accepted_run_paths() {
            result.push(WordOwnerAddress {
                location: WordOwnerLocation::Run(location.clone(), path),
                parent: Some(index),
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
    }
    for index in 0..document.section_count() {
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Section(index),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        });
    }
    let mut local_indexes = HashMap::<rdocx::ContentLocation, usize>::new();
    let mut story_indexes = HashMap::<rdocx::StoryId, usize>::new();
    for (location, _) in document.story_link_snapshots()? {
        let local = local_indexes.entry(location.clone()).or_default();
        let position = story_indexes.entry(location.story().clone()).or_default();
        result.push(WordOwnerAddress {
            location: WordOwnerLocation::Hyperlink(location.clone(), *local),
            parent: None,
            body_slot: None,
            projection_ordinal: Some(*position),
            read_facts: WordReadFacts::None,
        });
        *local += 1;
        *position += 1;
    }
    // The legacy reference states the same ordinary key policy after its joins.
    binding_body_lookup_addresses(&mut result);
    Ok(result)
}

#[cfg(test)]
fn fx237_legacy_matches(
    old: &[WordOwner],
    new: &[WordOwnerAddress],
    publication: &WordPublication,
) -> Vec<Option<usize>> {
    new.iter()
        .enumerate()
        .map(|(after, address)| {
            old.iter().enumerate().find_map(|(before, owner)| {
                if let (
                    WordPublication::HyperlinkRemove(WordOwnerLocation::Hyperlink(
                        removed,
                        position,
                    )),
                    WordOwnerLocation::Hyperlink(location, candidate),
                    WordOwnerLocation::Hyperlink(previous, index),
                ) = (publication, &address.location, &owner.location)
                    && same_content_owner(removed, location)
                {
                    let expected = if candidate >= position {
                        candidate.checked_add(1)
                    } else {
                        Some(*candidate)
                    };
                    return (same_content_owner(location, previous) && expected == Some(*index))
                        .then_some(before);
                }
                same_inventory_route(old, before, new, after).then_some(before)
            })
        })
        .collect()
}

#[cfg(test)]
fn fx237_test_owners(locations: Vec<WordOwnerAddress>) -> Vec<WordOwner> {
    let scopes = locations
        .iter()
        .flat_map(|address| address.location.scopes().iter().copied())
        .collect::<Vec<_>>();
    let states = RevisionCounter::new().initialize_scopes(&scopes).unwrap();
    word_owners_with_states(locations, &states)
}

#[cfg(test)]
fn fx237_control_table() -> rdocx_oxml::content_control::CT_Sdt {
    let xml = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>same</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:sdtContent></w:sdt></w:body></w:document>"#;
    let mut parsed = rdocx_oxml::document::CT_Document::from_xml(xml).unwrap();
    let rdocx_oxml::document::BodyContent::ContentControl(control) =
        std::sync::Arc::unwrap_or_clone(parsed.body.content.remove(0))
    else {
        unreachable!()
    };
    *control
}

#[cfg(test)]
fn fx268_piece_context_input(py: Python<'_>, header_target: Option<&str>) -> rdocx::Document {
    let scope = PyDict::new(py);
    scope
        .set_item(
            "seed",
            PyBytes::new(py, &rdocx::Document::new().to_bytes().unwrap()),
        )
        .unwrap();
    scope.set_item("target", header_target).unwrap();
    py.run(c"import io, zipfile, xml.etree.ElementTree as ET\nw='http://schemas.openxmlformats.org/wordprocessingml/2006/main'\nr='http://schemas.openxmlformats.org/officeDocument/2006/relationships'\np='http://schemas.openxmlformats.org/package/2006/relationships'\nc='http://schemas.openxmlformats.org/package/2006/content-types'\nwith zipfile.ZipFile(io.BytesIO(seed)) as z:\n    parts={name:z.read(name) for name in z.namelist()}\nsection='<w:sectPr/>'\nif target is not None:\n    section='<w:sectPr><w:headerReference w:type=\"default\" r:id=\"pieceH1\"/><w:headerReference w:type=\"first\" r:id=\"pieceH2\"/></w:sectPr>'\n    rels=ET.fromstring(parts['word/_rels/document.xml.rels'])\n    for key,name in [('pieceH1','header1.xml'),('pieceH2',target)]:\n        ET.SubElement(rels,'{'+p+'}Relationship',{'Id':key,'Type':r+'/header','Target':name})\n    parts['word/_rels/document.xml.rels']=ET.tostring(rels)\n    parts['word/header1.xml']=('<w:hdr xmlns:w=\"'+w+'\"><w:p><w:r><w:t>shared header</w:t></w:r></w:p></w:hdr>').encode()\n    types=ET.fromstring(parts['[Content_Types].xml'])\n    ET.SubElement(types,'{'+c+'}Override',{'PartName':'/word/header1.xml','ContentType':'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'})\n    parts['[Content_Types].xml']=ET.tostring(types)\nparts['word/document.xml']=('<w:document xmlns:w=\"'+w+'\" xmlns:r=\"'+r+'\"><w:body><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>'+section+'</w:body></w:document>').encode()\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as z:\n    for name,value in parts.items(): z.writestr(name,value)\nresult=output.getvalue()", Some(&scope), Some(&scope)).unwrap();
    let bytes = scope
        .get_item("result")
        .unwrap()
        .unwrap()
        .extract::<Vec<u8>>()
        .unwrap();
    rdocx::Document::from_bytes(&bytes).unwrap()
}

#[test]
fn fx268_changed_existing_context_uses_full_inventory_before_publication() {
    Python::initialize();
    Python::attach(|py| {
        let inner = fx268_piece_context_input(py, None);
        let owner = Py::new(py, PyDocument::from_document(inner, py).unwrap()).unwrap();
        let held = owner
            .bind(py)
            .getattr("paragraphs")
            .unwrap()
            .get_item(0)
            .unwrap();
        let mut document = owner.borrow_mut(py);
        let before = document.inner.body_item_context();
        assert_eq!(
            document
                .pieces
                .as_ref()
                .expect("active pieces")
                .context
                .as_ref(),
            Some(&before)
        );
        // Adopt a new native source through the existing live Python document.
        // The candidate keeps the two physical paragraphs and changes its root frame.
        let mut candidate = rdocx::Document::new();
        candidate.add_paragraph("changed context");
        candidate.add_paragraph("two");
        let expected_xml = candidate.to_bytes().unwrap();
        assert_ne!(
            candidate.body_item_context(),
            before,
            "fixture must change the native context on the existing candidate"
        );
        let (_, cold_inventory) = WordPieces::default().assemble(&candidate);
        assert!(
            cold_inventory.is_some(),
            "an absent old context is a distinct positive control"
        );
        assert!(
            document
                .pieces
                .as_ref()
                .expect("active pieces")
                .assemble(&candidate)
                .1
                .is_none()
        );
        let expected = word_owner_locations(&candidate, None).unwrap();
        word_whole_body_work();
        let prepared = document
            .prepare_word_revision(
                py,
                &candidate,
                "F-X268.context",
                WordPublication::Conservative,
            )
            .unwrap();
        assert!(
            word_whole_body_work().0 > 0,
            "changed existing context must actually invoke the authoritative inventory"
        );
        for (actual, expected) in prepared.owners.iter().zip(&expected) {
            assert_eq!(actual.location, expected.location);
            assert_eq!(actual.parent, expected.parent);
            assert_eq!(actual.body_slot, expected.body_slot);
            assert_eq!(actual.projection_ordinal, expected.projection_ordinal);
            assert_eq!(actual.read_facts, expected.read_facts);
        }
        assert_eq!(prepared.owners.len(), expected.len());
        drop(document);
        assert_eq!(
            held.getattr("text").unwrap().extract::<String>().unwrap(),
            "one",
            "preparation cannot publish"
        );
        let mut document = owner.borrow_mut(py);
        document.commit_word_revision(prepared).unwrap();
        document.install_inner(candidate);
        assert_eq!(document.inner.to_bytes().unwrap(), expected_xml);
        let mut stable = document.inner.clone_for_staging();
        stable
            .paragraph_mut(0)
            .unwrap()
            .set_text("stable context")
            .unwrap();
        stable.to_bytes().unwrap();
        assert_eq!(
            stable.body_item_context(),
            document.inner.body_item_context()
        );
        word_whole_body_work();
        FX237_ROUTE_WORK.set([0; 8]);
        let prepared = document
            .prepare_word_revision(py, &stable, "F-X268.stable", WordPublication::Conservative)
            .unwrap();
        assert_eq!(
            FX237_ROUTE_WORK.get(),
            [0; 8],
            "fully conservative publication must not match scopes it always retires"
        );
        assert_eq!(
            word_whole_body_work(),
            (0, 0),
            "stable existing context must admit the piece inventory"
        );
        document.commit_word_revision(prepared).unwrap();
        document.install_inner(stable);
        let saved = document.inner.to_bytes().unwrap();
        assert_eq!(
            rdocx::Document::from_bytes(&saved)
                .unwrap()
                .paragraph(0)
                .unwrap()
                .text(),
            "stable context"
        );
        drop(document);
        assert!(
            held.getattr("text").is_err(),
            "conservative publication retains causal staleness"
        );
        let fresh = owner
            .bind(py)
            .getattr("paragraphs")
            .unwrap()
            .get_item(0)
            .unwrap();
        assert_eq!(
            fresh.getattr("text").unwrap().extract::<String>().unwrap(),
            "stable context"
        );
    });
}

#[test]
fn fx268_case_equivalent_story_parts_use_the_full_inventory() {
    Python::initialize();
    Python::attach(|py| {
        for (target, duplicate) in [("header1.xml", false), ("Header1.xml", true)] {
            let mut inner = fx268_piece_context_input(py, Some(target));
            let sources = inner.story_part_sources().unwrap();
            assert_eq!(sources.len(), if duplicate { 2 } else { 1 });
            assert!(sources.iter().all(|(_, _, xml)| {
                xml.windows(b"shared header".len())
                    .any(|word| word == b"shared header")
            }));
            let (pieces, inventory) = WordPieces::default().assemble(&inner);
            assert_eq!(inventory.is_none(), duplicate, "target={target}");
            if !duplicate {
                assert!(pieces.inventory(&inner).is_some());
            }
            let expected = word_owner_locations(&inner, None).unwrap();
            word_whole_body_work();
            drop(validate_word_facts(&inner, py).unwrap());
            assert_eq!(word_whole_body_work().0 > 0, duplicate, "target={target}");
            let mut document = PyDocument::from_document(inner.clone_for_staging(), py).unwrap();
            assert_eq!(
                word_whole_body_work().0,
                0,
                "no dormant inventory, target={target}"
            );
            document.ensure_word_authority(py).unwrap();
            assert_eq!(document.owners.len(), expected.len());
            for (owner, expected) in document.owners.iter().zip(expected) {
                let actual = WordOwnerAddress {
                    location: owner.location.clone(),
                    parent: owner.parent,
                    body_slot: owner.body_slot,
                    projection_ordinal: owner.projection_ordinal,
                    read_facts: owner.read_facts.clone(),
                };
                assert_eq!(
                    body_unfingerprinted_address(&actual),
                    body_unfingerprinted_address(&expected)
                );
            }
            let before = inner.to_bytes().unwrap();
            assert_eq!(document.inner.to_bytes().unwrap(), before);
            assert_eq!(
                rdocx::Document::from_bytes(&before)
                    .unwrap()
                    .story_part_sources()
                    .unwrap()
                    .len(),
                if duplicate { 2 } else { 1 }
            );
        }
    });
}

#[test]
fn fx237_combined_registry_matches_legacy_success_and_refusal() {
    Python::initialize();
    Python::attach(|py| {
        for content in [
            "<w:p><w:hyperlink r:id='missing'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
            "<w:p><w:hyperlink w:anchor='inside'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
            "<w:p><f:hyperlink xmlns:f='urn:foreign'><w:r><w:t>opaque</w:t></w:r></f:hyperlink></w:p>",
            "<w:tbl><w:tblGrid><w:gridCol w:w='1000'/></w:tblGrid><w:tr><w:tc><w:tcPr><f:keep xmlns:f='urn:opaque'/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        ] {
            let seed = rdocx::Document::new().to_bytes().unwrap();
            let xml = format!(
                "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><w:body>{content}<w:sectPr/></w:body></w:document>"
            );
            let scope = PyDict::new(py);
            scope.set_item("seed", PyBytes::new(py, &seed)).unwrap();
            scope.set_item("xml", xml).unwrap();
            // Author raw package input independently of checked native insertion,
            // so a dangling relationship actually reaches both inventory paths.
            py.run(c"import io, zipfile\noriginal = zipfile.ZipFile(io.BytesIO(seed))\noutput = io.BytesIO()\nwith zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:\n    for name in original.namelist():\n        archive.writestr(name, xml.encode() if name == 'word/document.xml' else original.read(name))\nresult = output.getvalue()", Some(&scope), Some(&scope)).unwrap();
            let bytes = scope
                .get_item("result")
                .unwrap()
                .unwrap()
                .extract::<Vec<u8>>()
                .unwrap();
            let document = rdocx::Document::from_bytes(&bytes).unwrap();
            let legacy = fx237_legacy_word_owner_locations(&document);
            let combined = word_owner_locations(&document, None);
            if content.contains("r:id='missing'") {
                assert!(legacy.is_err());
                assert!(combined.is_err());
            }
            match (legacy, combined) {
                (Ok(legacy), Ok(combined)) => assert_eq!(legacy, combined),
                (Err(legacy), Err(combined)) => {
                    assert_eq!(legacy.to_string(), combined.to_string())
                }
                (legacy, combined) => panic!(
                    "complete registry admission changed: legacy={legacy:?} combined={combined:?}"
                ),
            }
        }
    });
}

#[test]
fn fx237_revision_route_work_is_linear() {
    if let Ok(path) = std::env::var("FX237_PROFILE_INPUT") {
        let bytes = std::fs::read(path).unwrap();
        let started = std::time::Instant::now();
        let document = rdocx::Document::from_bytes(&bytes).unwrap();
        eprintln!("FX237 filled native_open={:?}", started.elapsed());
        for _ in 0..3 {
            let started = std::time::Instant::now();
            let items = document.story_item_snapshots().unwrap();
            let item_time = started.elapsed();
            let table = items
                .iter()
                .find(|item| item.location().item_kind() == rdocx::StoryItemKind::Table)
                .unwrap()
                .location();
            let started = std::time::Instant::now();
            document.story_table_cell(table, 0, 0).unwrap();
            let scalar_time = started.elapsed();
            let started = std::time::Instant::now();
            document.story_owner_snapshots().unwrap();
            let cell_time = started.elapsed();
            let started = std::time::Instant::now();
            document.story_range_paragraphs().unwrap();
            let paragraph_time = started.elapsed();
            let started = std::time::Instant::now();
            document.story_link_snapshots().unwrap();
            let link_time = started.elapsed();
            let started = std::time::Instant::now();
            let old = fx237_test_owners(word_owner_locations(&document, None).unwrap());
            let inventory_time = started.elapsed();
            let started = std::time::Instant::now();
            let mut candidate = document.clone_for_staging();
            candidate.try_set_cell_text(0, 0, 0, "edited").unwrap();
            let mutation_time = started.elapsed();
            let started = std::time::Instant::now();
            let new = word_owner_locations(&candidate, None).unwrap();
            let candidate_inventory_time = started.elapsed();
            FX237_ROUTE_WORK.set([0; 8]);
            let started = std::time::Instant::now();
            indexed_inventory_matches(&old, &new, &WordPublication::Conservative);
            eprintln!(
                "FX237 filled items={item_time:?} scalar={scalar_time:?} combined={cell_time:?} paragraphs={paragraph_time:?} links={link_time:?} registry={inventory_time:?} mutation={mutation_time:?} candidate_registry={candidate_inventory_time:?} index={:?} work={:?}",
                started.elapsed(),
                FX237_ROUTE_WORK.get()
            );
        }
    }
    for cells in [60, 120, 240] {
        let mut document = rdocx::Document::new();
        document.add_paragraph("same");
        document.add_table(cells / 6, 6);
        document.add_table(1, 1).cell(0, 0).unwrap().add_table(1, 1);
        let control = fx237_control_table();
        let body = document
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == rdocx::StoryKind::Body)
            .unwrap();
        document
            .insert_content(
                &rdocx::ContentLocation::end(body),
                rdocx::ContentFragment::content_control(control).unwrap(),
            )
            .unwrap();
        assert_eq!(
            word_owner_locations(&document, None).unwrap(),
            fx237_legacy_word_owner_locations(&document).unwrap()
        );
        let old = fx237_test_owners(word_owner_locations(&document, None).unwrap());
        document.try_set_cell_text(0, 0, 0, "edited").unwrap();
        let new = word_owner_locations(&document, None).unwrap();
        FX237_ROUTE_WORK.set([0; 8]);
        let actual = indexed_inventory_matches(&old, &new, &WordPublication::Conservative);
        let work = FX237_ROUTE_WORK.get();
        assert_eq!(
            actual,
            fx237_legacy_matches(&old, &new, &WordPublication::Conservative)
        );
        eprintln!(
            "FX237 cells={cells} old={} new={} work={work:?}",
            old.len(),
            new.len()
        );
        assert!(
            work[4] <= 12 * new.len(),
            "actual predicate ancestry visits: {work:?}"
        );
        assert!(
            work[5] <= 2 * new.len(),
            "actual old-parent probes: {work:?}"
        );
        assert!(
            work[6] <= 3 * old.len(),
            "actual old-key insertions: {work:?}"
        );
        assert!(
            work[7] <= 1,
            "generated physical index keys must be unique: {work:?}"
        );
        assert_eq!(work[0], old.len());
        assert_eq!(work[1], new.len());
        assert!(
            work[2] <= 2 * new.len(),
            "bounded candidate checks: {work:?}"
        );
        assert!(work[3] <= 2, "physical generated parent matches: {work:?}");
    }
}

#[test]
fn fx237_indexed_routes_match_legacy_first_match() {
    let mut previous = rdocx::Document::new();
    previous.add_paragraph("before");
    let body = previous
        .stories()
        .unwrap()
        .into_iter()
        .find(|story| story.kind() == rdocx::StoryKind::Body)
        .unwrap();
    previous
        .insert_content(
            &rdocx::ContentLocation::end(body),
            rdocx::ContentFragment::content_control(fx237_control_table()).unwrap(),
        )
        .unwrap();
    previous.add_table(1, 1);
    let previous = fx237_test_owners(word_owner_locations(&previous, None).unwrap());
    let mut candidate = rdocx::Document::new();
    candidate.add_paragraph("before");
    candidate.add_paragraph("between");
    candidate.add_table(1, 1);
    let candidate = word_owner_locations(&candidate, None).unwrap();
    FX237_ROUTE_WORK.set([0; 8]);
    let indexed = indexed_inventory_matches(&previous, &candidate, &WordPublication::Conservative);
    let generated = FX237_ROUTE_WORK.get();
    assert_eq!(
        indexed,
        fx237_legacy_matches(&previous, &candidate, &WordPublication::Conservative)
    );
    assert!(
        generated[3] <= 2,
        "actual root class transitions remain bounded: {generated:?}"
    );
    assert_eq!(generated[7], 1, "each actual old index key remains unique");
    let mut document = rdocx::Document::new();
    document.add_paragraph("same");
    document.add_table(1, 2).cell(0, 0).unwrap().add_table(1, 1);
    let base = word_owner_locations(&document, None).unwrap();
    let mut old_addresses = Vec::new();
    // Mix slot presence independently across otherwise identical physical
    // addresses. Duplicate roots test first-match, not merely set equality.
    for address in &base {
        old_addresses.push(WordOwnerAddress {
            location: address.location.clone(),
            parent: address.parent,
            body_slot: address.body_slot,
            projection_ordinal: address.projection_ordinal,
            read_facts: address.read_facts.clone(),
        });
    }
    let paragraph = base
        .iter()
        .find(|address| {
            matches!(address.location, WordOwnerLocation::Paragraph(_)) && address.parent.is_none()
        })
        .unwrap();
    for slot in [None, Some(0), Some(1), None] {
        old_addresses.push(WordOwnerAddress {
            location: paragraph.location.clone(),
            parent: None,
            body_slot: slot,
            projection_ordinal: paragraph.projection_ordinal,
            read_facts: paragraph.read_facts.clone(),
        });
    }
    let location = match &paragraph.location {
        WordOwnerLocation::Paragraph(location) => location.clone(),
        _ => unreachable!(),
    };
    for index in [0, 1, 2, usize::MAX] {
        old_addresses.push(WordOwnerAddress {
            location: WordOwnerLocation::Hyperlink(location.clone(), index),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        });
    }
    old_addresses.push(WordOwnerAddress {
        location: WordOwnerLocation::Paragraph(rdocx::ContentLocation::new(
            location.story().clone(),
            rdocx::StoryItemKind::Paragraph,
            vec![0, 1, 2],
        )),
        parent: None,
        body_slot: Some(0),
        projection_ordinal: Some(0),
        read_facts: WordReadFacts::None,
    });
    // The earlier child belongs to the later duplicate parent. Choosing only
    // the first parent before querying descendants would return the wrong owner.
    let duplicate = fx237_test_owners(vec![
        WordOwnerAddress {
            location: WordOwnerLocation::Section(0),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        },
        WordOwnerAddress {
            location: WordOwnerLocation::Section(0),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        },
        WordOwnerAddress {
            location: paragraph.location.clone(),
            parent: Some(1),
            body_slot: None,
            projection_ordinal: Some(0),
            read_facts: WordReadFacts::None,
        },
        WordOwnerAddress {
            location: paragraph.location.clone(),
            parent: Some(0),
            body_slot: None,
            projection_ordinal: Some(0),
            read_facts: WordReadFacts::None,
        },
    ]);
    let duplicate_new = vec![
        WordOwnerAddress {
            location: WordOwnerLocation::Section(0),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        },
        WordOwnerAddress {
            location: paragraph.location.clone(),
            parent: Some(0),
            body_slot: None,
            projection_ordinal: Some(0),
            read_facts: WordReadFacts::None,
        },
    ];
    assert_eq!(
        indexed_inventory_matches(&duplicate, &duplicate_new, &WordPublication::Conservative),
        vec![Some(0), Some(2)]
    );
    assert_eq!(
        indexed_inventory_matches(&duplicate, &duplicate_new, &WordPublication::Conservative),
        fx237_legacy_matches(&duplicate, &duplicate_new, &WordPublication::Conservative)
    );
    let old = fx237_test_owners(old_addresses);
    for slot in [None, Some(0), Some(1), Some(2)] {
        let mut new = word_owner_locations(&document, None).unwrap();
        for address in &mut new {
            if matches!(address.location, WordOwnerLocation::Paragraph(_))
                && address.parent.is_none()
            {
                address.body_slot = slot;
            }
        }
        for index in [0, 1, 2, usize::MAX] {
            new.push(WordOwnerAddress {
                location: WordOwnerLocation::Hyperlink(location.clone(), index),
                parent: None,
                body_slot: None,
                projection_ordinal: None,
                read_facts: WordReadFacts::None,
            });
        }
        new.push(WordOwnerAddress {
            location: WordOwnerLocation::Paragraph(rdocx::ContentLocation::new(
                location.story().clone(),
                rdocx::StoryItemKind::Paragraph,
                vec![0, 1, 2],
            )),
            parent: None,
            body_slot: slot,
            projection_ordinal: Some(0),
            read_facts: WordReadFacts::None,
        });
        for publication in [
            WordPublication::Conservative,
            WordPublication::AppendBody,
            WordPublication::HyperlinkRemove(WordOwnerLocation::Hyperlink(location.clone(), 1)),
            WordPublication::CellText(location.clone(), 0, 0),
            WordPublication::TableGrid(location.clone()),
            WordPublication::ElementXml(paragraph.location.clone()),
            WordPublication::RunText(paragraph.location.clone()),
            WordPublication::HeaderFooterAppend(0),
            WordPublication::ParagraphAppend(location.clone()),
            WordPublication::ParagraphText(match &paragraph.location {
                WordOwnerLocation::Paragraph(location) => location.clone(),
                _ => unreachable!(),
            }),
        ] {
            assert_eq!(
                indexed_inventory_matches(&old, &new, &publication),
                fx237_legacy_matches(&old, &new, &publication)
            );
        }
    }
}

#[test]
fn fx241_form_certificates_require_unique_routes_and_unchanged_source() {
    let mut document = rdocx::Document::new();
    document.add_paragraph("equal");
    document.add_paragraph("equal");
    let mut candidate = document.clone_for_staging();
    candidate
        .paragraph_mut(1)
        .unwrap()
        .set_text("changed")
        .unwrap();
    let mut before = FormSources::default();
    let mut after = FormSources::default();
    let old = fx237_test_owners(word_owner_locations(&document, Some(&mut before)).unwrap());
    let new = word_owner_locations(&candidate, Some(&mut after)).unwrap();
    let matched = indexed_inventory_matches(&old, &new, &WordPublication::FormValues);
    let certificates = form_owner_certificates(
        &old,
        &new,
        &matched,
        &before,
        &after,
        &std::collections::HashSet::new(),
    );
    let paragraph_indexes = new
        .iter()
        .enumerate()
        .filter_map(|(index, owner)| {
            matches!(owner.location, WordOwnerLocation::Paragraph(_)).then_some(index)
        })
        .collect::<Vec<_>>();
    let unchanged = paragraph_indexes[0];
    let changed = paragraph_indexes[1];
    assert!(certificates.contains(&(matched[unchanged].unwrap(), unchanged)));
    assert!(!certificates.contains(&(matched[changed].unwrap(), changed)));
    let route = form_owner_route(&new[unchanged].location).unwrap();
    before.xml.insert(route.clone(), None);
    assert!(
        !form_owner_certificates(
            &old,
            &new,
            &matched,
            &before,
            &after,
            &std::collections::HashSet::new(),
        )
        .contains(&(matched[unchanged].unwrap(), unchanged))
    );
    // A duplicated actual owner route must not inherit the matcher's first index.
    let mut before = FormSources::default();
    let mut locations = word_owner_locations(&document, Some(&mut before)).unwrap();
    let source = &locations[unchanged];
    locations.push(WordOwnerAddress {
        location: source.location.clone(),
        parent: source.parent,
        body_slot: source.body_slot,
        projection_ordinal: source.projection_ordinal,
        read_facts: source.read_facts.clone(),
    });
    let duplicate = fx237_test_owners(locations);
    let matched = indexed_inventory_matches(&duplicate, &new, &WordPublication::FormValues);
    assert!(matched[unchanged].is_some());
    assert!(
        !form_owner_certificates(
            &duplicate,
            &new,
            &matched,
            &before,
            &after,
            &std::collections::HashSet::new(),
        )
        .contains(&(matched[unchanged].unwrap(), unchanged))
    );
}

#[test]
fn fx289_related_owner_needs_unique_part_and_eligible_source() {
    use std::collections::HashSet;
    let story = |part: &str| {
        rdocx::ContentLocation::new(
            rdocx::StoryId::new(rdocx::StoryKind::Comment, part, 0),
            rdocx::StoryItemKind::Paragraph,
            vec![0],
        )
    };
    let address = |part: &str| WordOwnerAddress {
        location: WordOwnerLocation::Paragraph(story(part)),
        parent: None,
        body_slot: None,
        projection_ordinal: Some(0),
        read_facts: WordReadFacts::None,
    };
    let old = fx237_test_owners(vec![address("/word/comments.xml")]);
    let new = vec![address("/word/comments.xml")];
    let matched = indexed_inventory_matches(&old, &new, &WordPublication::ModernFormValues);
    assert_eq!(
        matched,
        indexed_inventory_matches(&old, &new, &WordPublication::FormValues)
    );
    let route = form_owner_route(&new[0].location).unwrap();
    let mut before = FormSources::default();
    let mut after = FormSources::default();
    before.xml.insert(route.clone(), Some(b"<w:p/>".to_vec()));
    after.xml.insert(route, Some(b"<w:p/>".to_vec()));
    let empty = HashSet::new();
    assert!(
        !form_owner_certificates(&old, &new, &matched, &before, &after, &empty).contains(&(0, 0))
    );
    let mut eligible = HashSet::new();
    eligible.insert("/word/comments.xml".to_owned());
    assert!(
        form_owner_certificates(&old, &new, &matched, &before, &after, &eligible).contains(&(0, 0))
    );
    let other = vec![address("/word/comments2.xml")];
    let crossed = indexed_inventory_matches(&old, &other, &WordPublication::ModernFormValues);
    assert!(crossed[0].is_none());
    let duplicate = fx237_test_owners(vec![
        address("/word/comments.xml"),
        address("/word/comments.xml"),
    ]);
    let duplicated = indexed_inventory_matches(&duplicate, &new, &WordPublication::FormValues);
    assert!(
        !modern_form_owner_certificates(&duplicate, &new, &duplicated, &before, &after, &eligible)
            .contains(&(duplicated[0].unwrap(), 0))
    );
    let names = vec![
        "/word/comments.xml".to_owned(),
        "/word/Comments.xml".to_owned(),
    ];
    assert!(unique_part_name(&names, "/word/comments.xml").is_none());
    assert_eq!(
        unique_part_name(&["/word/comments.xml".to_owned()], "/WORD/comments.xml"),
        Some("/word/comments.xml")
    );
}

impl PyDocument {
    fn refuse_unsavable_body_edit(&self, py: Python<'_>) -> PyResult<()> {
        match self.inner.unsavable_body_edit() {
            Some(error) => Err(rdocx_to_pyerr(py, rdocx::Error::Other(error.to_owned()))),
            None => Ok(()),
        }
    }

    /// XML 1.0 text before the namespace refusal. Index stays a Python
    /// `IndexError` at the insert callers. A namespace `Other` is left for
    /// [`Self::refuse_unsavable_body_edit`] so the diagnostic stays one path.
    fn refuse_non_xml_paragraph_text(&self, py: Python<'_>, text: &str) -> PyResult<()> {
        match self.inner.preflight_checked_paragraph(None, text) {
            Err(rdocx::Error::Oxml(error)) => Err(rdocx_to_pyerr(py, rdocx::Error::Oxml(error))),
            Err(rdocx::Error::Other(_)) => Ok(()),
            Err(error) => Err(rdocx_to_pyerr(py, error)),
            Ok(()) => Ok(()),
        }
    }

    fn append_paragraph_candidate(
        slf: Py<Self>,
        py: Python<'_>,
        text: &str,
        style: Option<&str>,
        page_break: bool,
    ) -> PyResult<Py<PyParagraph>> {
        let mut document = slf.try_borrow_mut(py)?;
        let index = document.inner.paragraph_count();
        let style = style
            .map(|value| style_id_of_type(&document.inner, value, rdocx::StyleType::Paragraph))
            .transpose()?;
        document.refuse_non_xml_paragraph_text(py, text)?;
        document.refuse_unsavable_body_edit(py)?;
        // The same edit builds the paragraph read for the inventory and the
        // paragraph placed.
        let edit = |paragraph: &mut rdocx::Paragraph<'_>| {
            if let Some(style) = &style {
                paragraph.set_style(style);
            }
            if page_break {
                paragraph.add_run("").add_break(rdocx::BreakKind::Page);
            }
        };
        let mut appended = rdocx::Document::detached_text_paragraph(text);
        edit(&mut rdocx::Paragraph::detached(&mut appended));
        let slot = document.inner.content_count();
        let splice = document.inner.direct_body_paragraph_facts(&appended);
        if let Ok(Some(facts)) = splice
            && let Some(plan) = document.plan_body_splice(
                py,
                BodySplice {
                    slot,
                    removed: 0,
                    inserted: Some(SplicedBodyItem::Paragraph(facts.0, facts.1)),
                },
            )?
        {
            // Every fallible step precedes the in-place native append.
            let publication = crate::document::WordPublication::AppendBody;
            let prepared =
                document.prepare_body_splice(plan, "Document.add_paragraph", &publication)?;
            let path = document
                .revisions
                .capture_prepared(
                    &prepared.revision,
                    smallvec![PathSeg::Body(0), PathSeg::Para(index)],
                )
                .map_err(revision_to_pyerr)?;
            let result = Py::new(
                py,
                PyParagraph::new(slf.clone_ref(py), path)
                    .bind_prepared_splice(&document, &prepared)?,
            )?;
            edit(&mut document.inner.add_paragraph(text));
            debug_assert_eq!(prepared.plan.paragraph, index);
            document.commit_body_splice(prepared, &publication)?;
            return Ok(result);
        }
        let mut candidate = document.inner.clone_for_staging();
        edit(&mut candidate.add_paragraph(text));
        let prepared = document.prepare_word_revision(
            py,
            &candidate,
            "Document.add_paragraph",
            crate::document::WordPublication::AppendBody,
        )?;
        let path = document
            .revisions
            .capture_prepared(
                &prepared.revision,
                smallvec![PathSeg::Body(0), PathSeg::Para(index)],
            )
            .map_err(revision_to_pyerr)?;
        let result = Py::new(
            py,
            PyParagraph::new(slf.clone_ref(py), path)
                .bind_prepared(py, &document, &prepared, &candidate, None)?,
        )?;
        document.commit_word_revision(prepared)?;
        document.install_inner(candidate);
        Ok(result)
    }
}

#[test]
fn issue389_local_edits_do_not_scale_with_unrelated_package() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for count in [50usize, 800] {
            let mut native = rdocx::Document::new();
            for index in 0..count {
                native.add_paragraph(&format!("p{index}"));
            }
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            document.borrow_mut(py).ensure_word_authority(py)?;
            let path = {
                let borrowed = document.borrow(py);
                borrowed
                    .revisions
                    .capture(smallvec![PathSeg::Body(0), PathSeg::Para(count / 2)])
            };
            let paragraph = Py::new(
                py,
                crate::paragraph::PyParagraph::new(document.clone_ref(py), path)
                    .bind_current(py, None)?,
            )?;
            let xml = paragraph.borrow(py).xml(py)?;
            let changed = xml.replace(&format!(">p{}<", count / 2), ">changed<");
            assert_ne!(xml, changed);
            reset_fx260_word_visits();
            paragraph.borrow(py).replace_xml(py, &changed)?;
            assert!(
                fx260_word_visits() <= 8,
                "replace count={count}, visits={}",
                fx260_word_visits()
            );
            reset_fx260_word_visits();
            let removed = document.borrow_mut(py).remove_content(py, count - 1)?;
            assert!(removed);
            assert!(
                fx260_word_visits() <= 8,
                "remove count={count}, visits={}",
                fx260_word_visits()
            );
        }
        Ok(())
    })
    .unwrap();
}

#[test]
fn issue389_first_run_replacement_does_not_scan_unrelated_owners() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for count in [50usize, 800] {
            let mut native = rdocx::Document::new();
            for index in 0..count {
                native.add_paragraph(&format!("p{index}"));
            }
            native.insert_paragraph(count / 2, "");
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            document.borrow_mut(py).ensure_word_authority(py)?;
            let path = document.borrow(py).revisions.capture(
                smallvec![PathSeg::Body(0), PathSeg::Para(count / 2)]);
            let paragraph = crate::paragraph::PyParagraph::new(document.clone_ref(py), path)
                .bind_current(py, None)?;
            let changed = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>x</w:t></w:r></w:p>"#;
            reset_fx260_word_visits();
            paragraph.replace_xml(py, changed)?;
            assert!(fx260_word_visits() <= 8, "first run count={count}, visits={}", fx260_word_visits());
            reset_fx260_word_visits();
            paragraph.replace_xml(py, &changed.replace(">x<", ">y<"))?;
            assert!(fx260_word_visits() <= 8, "follow-up count={count}, visits={}", fx260_word_visits());
        }
        Ok(())
    }).unwrap();
}

#[test]
fn issue389_non_tail_preparation_refusal_preserves_native_and_inventory() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_paragraph("first");
        native.add_paragraph("second");
        let mut document = PyDocument::from_document(native, py)?;
        document.ensure_word_authority(py)?;
        // Inject a retired inventory token to force the same preparation-error
        // boundary as a checked allocation or revision-budget refusal. This is
        // internal fault injection, not a normal authored document state.
        let scope = document.owners[0].owner.clone();
        let fault = document
            .revisions
            .prepare_local_scopes("test fault", &[scope], &[])
            .map_err(revision_to_pyerr)?;
        document
            .revisions
            .commit_scopes(fault)
            .map_err(revision_to_pyerr)?;
        let bytes = document.inner.to_bytes().unwrap();
        let owners = document.owners.len();
        let revision = document.revisions.current();
        assert!(document.remove_content(py, 0).is_err());
        assert_eq!(document.inner.to_bytes().unwrap(), bytes);
        assert_eq!(document.owners.len(), owners);
        assert_eq!(document.revisions.current(), revision);
        assert_eq!(document.indexes.by_generation.len(), owners);
        Ok(())
    })
    .unwrap();
}

#[test]
fn issue398_read_handles_visit_only_the_selected_owner_after_open() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut samples = Vec::new();
        let mut walks = Vec::new();
        for (paragraph_count, table_count) in [(50usize, 2usize), (400, 16)] {
            let mut native = rdocx::Document::new();
            for _ in 0..paragraph_count {
                native.add_paragraph("body text");
            }
            for _ in 0..table_count {
                let mut table = native.add_table(4, 3);
                table.cell(2, 1).unwrap().set_text("cell text");
            }
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let object = document.bind(py);
            let paragraphs = object.getattr("paragraphs")?;
            let tables = object.getattr("tables")?;
            let last = tables.get_item(table_count - 1)?;
            let row = last.getattr("rows")?.get_item(2)?;
            let cells = row.getattr("cells")?;
            let cell = cells.get_item(1)?;
            let cell_paragraphs = cell.getattr("paragraphs")?;
            let mut work = Vec::new();
            reset_fx260_word_visits();
            assert_eq!(
                paragraphs
                    .get_item(paragraph_count - 1)?
                    .getattr("text")?
                    .extract::<String>()?,
                "body text"
            );
            work.push(fx260_word_visits());
            reset_fx260_word_visits();
            cells.get_item(1)?;
            work.push(fx260_word_visits());
            reset_fx260_word_visits();
            assert_eq!(
                cell_paragraphs
                    .get_item(0)?
                    .getattr("text")?
                    .extract::<String>()?,
                "cell text"
            );
            work.push(fx260_word_visits());
            assert!(
                work.iter().all(|value| *value > 0 && *value <= 32),
                "{paragraph_count}: {work:?}"
            );
            samples.push(work);
            reset_fx260_word_visits();
            let mut read = 0;
            for paragraph in paragraphs.try_iter()? {
                paragraph?.getattr("text")?.extract::<String>()?;
                read += 1;
            }
            for table in tables.try_iter()? {
                for row in table?.getattr("rows")?.try_iter()? {
                    for cell in row?.getattr("cells")?.try_iter()? {
                        for paragraph in cell?.getattr("paragraphs")?.try_iter()? {
                            paragraph?.getattr("text")?.extract::<String>()?;
                            read += 1;
                        }
                    }
                }
            }
            assert_eq!(read, paragraph_count + table_count * 12);
            assert!(fx260_word_visits() <= read * 32);
            walks.push(fx260_word_visits());
            if paragraph_count == 400 {
                // Deliberately disable the projection, exercising the original
                // native whole-source fallback as a discriminating work control.
                document.borrow_mut(py).indexes.body_paragraphs = None;
                reset_fx260_word_visits();
                paragraphs.get_item(paragraph_count - 1)?;
                assert!(fx260_word_visits() >= paragraph_count);
            }
        }
        assert_eq!(samples[0], samples[1]);
        assert_eq!(walks[1], walks[0] * 8);
        Ok(())
    })
    .unwrap();
}

#[test]
fn issue398_route_hash_collisions_preserve_exact_first_match() {
    let addresses = (0..2)
        .map(|_| WordOwnerAddress {
            location: WordOwnerLocation::Section(0),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        })
        .collect::<Vec<_>>();
    let mut revisions = RevisionCounter::new();
    let states = revisions
        .initialize_scopes(&[
            RevisionScope::Owner,
            RevisionScope::Text,
            RevisionScope::Owner,
            RevisionScope::Text,
        ])
        .unwrap();
    let owners = word_owners_with_states(addresses, &states);
    let mut indexes =
        WordOwnerIndexes::prepare(&owners, WordIndexProjections::of(&rdocx::Document::new()))
            .unwrap();
    assert_eq!(
        indexes.find(&owners, &WordOwnerLocation::Section(0)),
        Some(0)
    );
    let unrelated = WordOwnerLocation::Section(1);
    indexes.by_route.insert(unrelated.route_hash(), vec![0, 1]);
    assert_eq!(indexes.find(&owners, &unrelated), None);
}

#[test]
fn fx283_open_and_positive_replace_do_not_allocate_live_authority() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_paragraph("water");
        let mut document = PyDocument::from_document(native, py)?;
        assert!(
            document.owners.is_empty(),
            "open must validate without live owners"
        );
        assert_eq!(
            document
                .try_replace_text(py, "absent", "none", None)?
                .extract::<usize>()?,
            0
        );
        assert_eq!(document.revisions.current(), 0);
        assert_eq!(
            document
                .try_replace_text(py, "water", "wine", Some(1))?
                .extract::<usize>()?,
            1
        );
        assert_eq!(document.revisions.current(), 1);
        assert!(
            document.owners.is_empty(),
            "positive replacement must remain dormant"
        );
        assert_eq!(document.inner.paragraph(0).unwrap().text(), "wine");
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx297_owned_cell_decline_moves_actual_table_for_five_properties() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut observations = Vec::new();
        for property in 0..5 {
            let native = fx283_native_xml(py, "<w:p><w:r><w:t>prefix</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>selected</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>neighbor</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let body = document.bind(py).getattr("paragraphs")?.get_item(0)?;
            let run = body.getattr("runs")?.get_item(0)?;
            let table = document.bind(py).getattr("tables")?.get_item(0)?;
            let cell = table.call_method1("cell", (0, 0))?;
            let held = cell.getattr("paragraphs")?.get_item(0)?;
            let neighbor = table.call_method1("cell", (0, 1))?;
            // A real public content publisher resets active optional pieces.
            // Never clear/seed cache state to manufacture this positive premise.
            run.call_method0("add_tab")?;
            assert!(document.borrow(py).pieces.as_ref().unwrap().context.is_none());
            assert_eq!(body.getattr("text")?.extract::<String>()?, "prefix\t");
            let (mut expected, serial, scopes) = {
                let borrowed = document.borrow(py);
                let scopes = borrowed.owners.iter().map(|owner| (owner.owner.generation(), [owner.content.as_ref(), owner.properties.as_ref(), owner.grid.as_ref()].map(|state| state.map(RevisionState::generation)))).collect::<Vec<_>>();
                (borrowed.inner.clone_for_staging(), borrowed.revisions.current(), scopes)
            };
            {
                let mut table = expected.table_mut(0).unwrap();
                let mut cell = table.cell(0, 0).unwrap();
                match property {
                    0 => cell.set_width(rdocx::Length::emu(6350)),
                    1 => cell.set_vertical_alignment(rdocx::VerticalAlignment::Center),
                    2 => cell.set_shading_checked("123456").unwrap(),
                    3 => cell.set_border_checked(rdocx::CellBorderEdge::Top, rdocx::BorderStyle::Single, 4, "123456").unwrap(),
                    4 => cell.set_margins_checked(rdocx::Length::emu(635), rdocx::Length::emu(1270), rdocx::Length::emu(1905), rdocx::Length::emu(2540)).unwrap(),
                    _ => unreachable!(),
                }
            }
            FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]);
            FX297_CELL_LOCAL_RESULTS.set([0; 2]);
            match property {
                0 => cell.setattr("width", 6350i64)?,
                1 => cell.setattr("vertical_alignment", 1)?,
                2 => cell.setattr("shading", "123456")?,
                3 => {
                    let args = PyDict::new(py); args.set_item("size", 4)?; args.set_item("color", "123456")?;
                    cell.call_method("set_border", ("top", "single"), Some(&args))?;
                }
                4 => {
                    let args = PyDict::new(py);
                    for (name, value) in [("top", 635), ("right", 1270), ("bottom", 1905), ("left", 2540)] { args.set_item(name, value)?; }
                    cell.call_method("set_margins", (), Some(&args))?;
                }
                _ => unreachable!(),
            }
            let calls = FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]);
            let publication = FX297_CELL_LOCAL_RESULTS.replace([0; 2]);
            assert_eq!(publication, [0, 1], "actual Native Some followed by real publisher false is mandatory");
            assert_eq!(held.getattr("text")?.extract::<String>()?, "selected");
            assert_eq!(neighbor.getattr("text")?.extract::<String>()?, "neighbor");
            let fresh = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
            assert_eq!(fresh.getattr("text")?.extract::<String>()?, "selected");
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.revisions.current(), serial);
            let after_scopes = borrowed.owners.iter().map(|owner| (owner.owner.generation(), [owner.content.as_ref(), owner.properties.as_ref(), owner.grid.as_ref()].map(|state| state.map(RevisionState::generation)))).collect::<Vec<_>>();
            assert_eq!(after_scopes, scopes, "noncommitting property owner scopes");
            // Compare exact values to the actual selected producer, never a
            // fingerprint-masking comparator. This holds under either Body
            // key policy. Separate Body-key controls pin the key policy.
            let rebuilt = borrowed.pieces.as_ref().and_then(|pieces| pieces.assemble(&borrowed.inner).1);
            let (expected_owners, projection) = rebuilt.unwrap_or_else(|| (word_owner_locations(&borrowed.inner, None).unwrap(), WordIndexProjections::of(&borrowed.inner)));
            assert_eq!(borrowed.owners.len(), expected_owners.len());
            for (actual, expected) in borrowed.owners.iter().zip(&expected_owners) {
                assert_eq!(actual.location, expected.location);
                assert_eq!(actual.parent, expected.parent);
                assert_eq!(actual.body_slot, expected.body_slot);
                assert_eq!(actual.projection_ordinal, expected.projection_ordinal);
                assert_eq!(actual.read_facts, expected.read_facts);
            }
            assert_eq!(borrowed.indexes.body_paragraphs, projection.body_paragraphs);
            assert_eq!(borrowed.indexes.cell_paragraphs, projection.cell_paragraphs);
            assert_eq!(borrowed.indexes.by_generation.len(), borrowed.owners.len());
            assert!(expected.saves_as(&borrowed.inner).unwrap());
            let actual_bytes = borrowed.inner.to_bytes().unwrap();
            assert_eq!(actual_bytes, expected.to_bytes().unwrap());
            let reopened = rdocx::Document::from_bytes(&actual_bytes).unwrap();
            assert_eq!(reopened.table(0).unwrap().cell(0, 0).unwrap().text(), "selected");
            assert_eq!(reopened.table(0).unwrap().cell(0, 1).unwrap().text(), "neighbor");
            eprintln!("F297_OWNED_CELL_SEMANTIC_READY property={property} callback={} local_false={}", calls[property], publication[1]);
            observations.push((property, calls));
        }
        eprintln!("F297_OWNED_CELL_ALL_FIVE_SEMANTIC_READY");
        for (property, calls) in observations {
            // The old real Some/false path repeats this actual fixed setter.
            assert_eq!(calls[property], 1, "one real property computation after an owned decline");
        }
        Ok(())
    }).unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx297_owned_cell_decline_keeps_related_mismatch_and_first_refusal() {
    // Existing invalid-value/physical-membership/real commit-refusal controls.
    // Their legacy test-only cache-off subcase is not a new positive premise.
    fx283_property_validation_matches_fallback_and_preserves_other_edges();
    fx283_empty_cell_birth_and_refused_commit_publish_atomically();
    fx283_complete_table_membership_compares_native_inventory_and_projected_cells();
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new(); native.add_paragraph("body remains");
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let header = document.bind(py).call_method1("section", (0,))?.getattr("header")?;
        let table = header.call_method1("add_table", (1, 1))?;
        let cell = table.call_method1("cell", (0, 0))?;
        FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]); FX297_CELL_LOCAL_RESULTS.set([0; 2]);
        cell.setattr("shading", "123456")?;
        let calls = FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]);
        let publication = FX297_CELL_LOCAL_RESULTS.replace([0; 2]);
        assert_eq!(calls[2], 1, "Related keeps its one complete original checked fallback");
        assert_eq!(publication, [0, 0], "Related must not manufacture a direct Body Some/false join");
        let before = document.borrow_mut(py).inner.to_bytes().unwrap();
        FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]);
        let error = cell.setattr("shading", "not-a-color").unwrap_err();
        assert!(error.is_instance_of::<pyo3::exceptions::PyValueError>(py));
        assert_eq!(error.value(py).str()?.to_cow()?, "Cell.shading must contain exactly six ASCII hexadecimal digits, optionally preceded by one #");
        assert_eq!(FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]), [0; 5], "conversion refuses before any actual property callback");
        assert_eq!(document.borrow_mut(py).inner.to_bytes().unwrap(), before);
        assert_eq!(document.borrow(py).inner.paragraph(0).unwrap().text(), "body remains");
        eprintln!("F297_DECLINE_REFUSAL_SEMANTIC_READY related_and_actual_refusals");
        Ok(())
    }).unwrap();
    fx297_owned_cell_decline_join_legs();
}

/// Each leg reaches an actual Native Some or Err on the direct Body path.
/// The physical slot leg fails without the slot join, the Related leg fails
/// without the related-owner join and the setter leg fails on any replay.
#[cfg(all(test, debug_assertions))]
fn fx297_owned_cell_decline_join_legs() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let table_xml = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>selected</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        // Slot leg. Direct Native mutation without a binding revision turns
        // [p, T] into [T2, T, p2]. The stale owner slot 1 still holds T, so
        // the Native candidate is Some and the publisher declines on the block
        // count. Path table 0 now resolves to T2 at slot 0, so the old full
        // replay edits T2 and the computed T must not be installed.
        let native = fx283_native_xml(py, &format!("<w:p><w:r><w:t>prefix</w:t></w:r></w:p>{table_xml}"));
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
        let held = cell.getattr("paragraphs")?.get_item(0)?;
        let (serial, mut expected) = {
            let mut borrowed = document.borrow_mut(py);
            let serial = borrowed.revisions.current();
            borrowed.inner.insert_table(0, 1, 1);
            assert!(borrowed.inner.remove_content(1));
            borrowed.inner.add_paragraph("p2");
            assert_eq!(borrowed.revisions.current(), serial);
            assert_eq!(borrowed.inner.content_index_of_table(0), Some(0));
            assert_eq!(borrowed.inner.content_index_of_table(1), Some(1));
            let mut expected = borrowed.inner.clone_for_staging();
            expected.table_mut(0).unwrap().cell(0, 0).unwrap().set_shading_checked("123456").unwrap();
            (serial, expected)
        };
        FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]); FX297_CELL_LOCAL_RESULTS.set([0; 2]);
        cell.setattr("shading", "123456")?;
        let calls = FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]);
        let publication = FX297_CELL_LOCAL_RESULTS.replace([0; 2]);
        assert_eq!(publication, [0, 1], "actual Native Some at stale slot 1, then real publisher false");
        assert_eq!(calls, [0, 0, 2, 0, 0], "slot mismatch drops the computed table and replays the old path");
        {
            let mut borrowed = document.borrow_mut(py);
            assert_ne!(borrowed.revisions.current(), serial, "old conservative publication");
            assert_eq!(borrowed.inner.table(0).unwrap().cell(0, 0).unwrap().shading_fill(), Some("123456"));
            assert_eq!(borrowed.inner.table(1).unwrap().cell(0, 0).unwrap().shading_fill(), None, "computed T stays uninstalled");
            assert!(expected.saves_as(&borrowed.inner).unwrap());
            assert_eq!(borrowed.inner.to_bytes().unwrap(), expected.to_bytes().unwrap());
        }
        // Held outcomes observed on Base 44d5c373 for this exact history.
        assert_eq!(held.getattr("text").unwrap_err().to_string(), "RuntimeError: stale paragraph handle was created at document revision 0, but the document is now at revision 1 (a structural change invalidated it). First invalidated by Cell property edit at committed revision 1. Re-fetch it from its current physical owner.");
        assert_eq!(cell.getattr("text").unwrap_err().to_string(), "RuntimeError: stale cell handle was created at document revision 0, but the document is now at revision 1 (a structural change invalidated it). First invalidated by Cell property edit at committed revision 1. Re-fetch it with row.cells[i].");
        eprintln!("F297_DECLINE_JOIN_SEMANTIC_READY leg=slot callback={} local_false={}", calls[2], publication[1]);

        // Related leg. A related story handle on the direct Body table, built
        // by the crate-private story-table constructor that production uses,
        // reaches the Native candidate and a real decline after the actual
        // add_tab reset. Its old fallback replays through edit_story_table.
        let native = fx283_native_xml(py, &format!("{table_xml}<w:p><w:r><w:t>suffix</w:t></w:r></w:p>"));
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let run = document.bind(py).getattr("paragraphs")?.get_item(0)?.getattr("runs")?.get_item(0)?;
        let body_table = |document: &rdocx::Document| {
            let body = document.stories().unwrap().into_iter().find(|story| story.kind() == rdocx::StoryKind::Body).unwrap();
            document.story_items(&body).unwrap().into_iter().find(|item| item.kind() == rdocx::StoryItemKind::Table).unwrap().location().clone()
        };
        let location = body_table(&document.borrow(py).inner);
        let path = document.borrow(py).revisions.capture(smallvec![PathSeg::Body(location.index_path()[0])]);
        let related = Py::new(py, PyTable::for_story(document.clone_ref(py), path, location).bind_current(py, None)?)?;
        let cell = related.bind(py).call_method1("cell", (0, 0))?;
        let held = cell.getattr("paragraphs")?.get_item(0)?;
        run.call_method0("add_tab")?;
        assert!(document.borrow(py).pieces.as_ref().unwrap().context.is_none());
        let (serial, mut expected) = {
            let borrowed = document.borrow(py);
            let mut expected = borrowed.inner.clone_for_staging();
            let location = body_table(&expected);
            expected.edit_story_table(&location, |table| {
                table.cell(0, 0).unwrap().set_shading_checked("123456")
            }).unwrap();
            (borrowed.revisions.current(), expected)
        };
        FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]); FX297_CELL_LOCAL_RESULTS.set([0; 2]);
        cell.setattr("shading", "123456")?;
        let calls = FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]);
        let publication = FX297_CELL_LOCAL_RESULTS.replace([0; 2]);
        assert_eq!(publication, [0, 1], "actual Native Some, then real publisher false, for a Related owner");
        assert_eq!(calls, [0, 0, 2, 0, 0], "a Related owner keeps its complete original replay");
        {
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.revisions.current(), serial);
            assert!(expected.saves_as(&borrowed.inner).unwrap());
            assert_eq!(borrowed.inner.to_bytes().unwrap(), expected.to_bytes().unwrap());
        }
        assert_eq!(held.getattr("text")?.extract::<String>()?, "selected");
        assert_eq!(run.getattr("text")?.extract::<String>()?, "suffix\t");
        eprintln!("F297_DECLINE_JOIN_SEMANTIC_READY leg=related callback={} local_false={}", calls[2], publication[1]);

        // Setter leg. A real local success first proves the direct Body route.
        // Then a checked setter Err inside the Native candidate propagates
        // with no decline and no replay.
        let native = fx283_native_xml(py, &format!("<w:p><w:r><w:t>prefix</w:t></w:r></w:p>{table_xml}"));
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
        let held = cell.getattr("paragraphs")?.get_item(0)?;
        FX297_CELL_PROPERTY_CALLBACKS.set([0; 5]); FX297_CELL_LOCAL_RESULTS.set([0; 2]);
        cell.setattr("width", 6350i64)?;
        assert_eq!(FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]), [1, 0, 0, 0, 0]);
        assert_eq!(FX297_CELL_LOCAL_RESULTS.replace([0; 2]), [1, 0], "actual direct Body local publication premise");
        let (serial, before) = {
            let mut borrowed = document.borrow_mut(py);
            (borrowed.revisions.current(), borrowed.inner.to_bytes().unwrap())
        };
        let args = PyDict::new(py); args.set_item("size", 97)?; args.set_item("color", "123456")?;
        let error = cell.call_method("set_border", ("top", "single"), Some(&args)).unwrap_err();
        let calls = FX297_CELL_PROPERTY_CALLBACKS.replace([0; 5]);
        let publication = FX297_CELL_LOCAL_RESULTS.replace([0; 2]);
        assert!(error.is_instance_of::<pyo3::exceptions::PyRuntimeError>(py));
        assert_eq!(error.to_string(), "RuntimeError: table border width must be 1 through 96 for a visible edge, or 0 through 96 for an invisible edge");
        assert_eq!(calls, [0, 0, 0, 1, 0], "an Err never authorizes a second setter call");
        assert_eq!(publication, [0, 0], "an Err is neither a local publication nor a decline");
        {
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.revisions.current(), serial);
            assert_eq!(borrowed.inner.to_bytes().unwrap(), before);
        }
        assert_eq!(held.getattr("text")?.extract::<String>()?, "selected");
        assert!(cell.call_method1("border", ("top",))?.is_none());
        eprintln!("F297_DECLINE_JOIN_SEMANTIC_READY leg=setter_error callback={}", calls[3]);
        Ok(())
    }).unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx297_candidate_pieces_keep_real_carry_reset_and_scope_policy() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_paragraph("prefix");
        native.add_table(1, 1);
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        assert!(document.borrow(py).pieces.is_none());
        assert_eq!(
            document
                .borrow_mut(py)
                .try_replace_text(py, "missing", "unused", None)?
                .extract::<usize>()?,
            0
        );
        assert!(
            document.borrow(py).pieces.is_none(),
            "a no-op must remain dormant"
        );
        let body = document.bind(py).getattr("paragraphs")?.get_item(0)?;
        let run = body.getattr("runs")?.get_item(0)?;
        let table = document.bind(py).getattr("tables")?.get_item(0)?;
        let cell = table.call_method1("cell", (0, 0))?;
        let serial = document.borrow(py).revisions.current();
        cell.setattr("shading", "123456")?;
        {
            let borrowed = document.borrow(py);
            assert_eq!(borrowed.revisions.current(), serial);
            assert!(borrowed.pending_pieces.is_none());
            assert!(
                borrowed.pieces.as_ref().unwrap().context.is_some(),
                "actual prepared property pieces carry through install"
            );
        }
        run.call_method0("add_tab")?;
        assert!(
            document
                .borrow(py)
                .pieces
                .as_ref()
                .unwrap()
                .context
                .is_none(),
            "actual run publisher resets active pieces"
        );
        assert_eq!(body.getattr("text")?.extract::<String>()?, "prefix\t");
        assert_eq!(cell.getattr("text")?.extract::<String>()?, "");
        cell.setattr("vertical_alignment", 1)?;
        table.setattr("style", "TableGrid")?;
        assert!(
            document
                .borrow(py)
                .pieces
                .as_ref()
                .unwrap()
                .context
                .is_none(),
            "actual Table.style retains its reset"
        );
        assert!(document.borrow(py).pending_pieces.is_none());
        let saved = document.borrow_mut(py).inner.to_bytes().unwrap();
        assert_eq!(
            rdocx::Document::from_bytes(&saved)
                .unwrap()
                .paragraph(0)
                .unwrap()
                .text(),
            "prefix\t"
        );
        eprintln!("F297_CARRY_RESET_SEMANTIC_READY real_publishers_and_dormant_noop");
        Ok(())
    })
    .unwrap();
    fx268_changed_existing_context_uses_full_inventory_before_publication();
}

#[cfg(debug_assertions)]
#[test]
fn fx297_body_lookup_keys_cover_real_full_piece_and_projection_producers() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let native = fx283_native_xml(py, "<w:p><w:r><w:t>physical prefix</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>physical cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
        let body = native.stories().unwrap().into_iter().find(|story| story.kind() == rdocx::StoryKind::Body).unwrap();
        let lookup = rdocx::StoryId::new(body.kind(), body.part_name(), body.owner_index());
        assert_ne!(body, lookup, "actual public story must have a nonzero physical fingerprint");
        assert!(!native.story_items(&body).unwrap().is_empty());
        let error = native.story_items(&lookup).err().expect("relative lookup key grants no physical Native authority");
        assert!(matches!(error, rdocx::Error::Story(rdocx::StoryError::Stale { .. })));
        let full = word_owner_locations(&native, None).unwrap();
        let (_, inventory) = WordPieces::default().assemble(&native);
        let (piece, piece_projection) = inventory.expect("actual cold piece inventory positive premise");
        let full_projection = WordIndexProjections::of(&native);
        assert_eq!(full.len(), piece.len());
        assert!(full.iter().any(|owner| matches!(owner.location, WordOwnerLocation::Cell { .. })));
        // Public XML, physical source and saved/reopened accessors stay real.
        let mut copy = native.clone_for_staging();
        let bytes = copy.to_bytes().unwrap();
        let reopened = rdocx::Document::from_bytes(&bytes).unwrap();
        assert_eq!(reopened.paragraph(0).unwrap().text(), "physical prefix");
        assert_eq!(reopened.table(0).unwrap().cell(0, 0).unwrap().text(), "physical cell");
        eprintln!("F297_BODY_KEY_SEMANTIC_READY full={} piece={} native_physical_negative=true", full.len(), piece.len());
        // Direct exact values, with NO fingerprint-masking comparison helper.
        // Old full physical Body keys differ from piece relative keys here.
        assert_eq!(full, piece, "one ordinary internal Body key policy after both actual producer joins");
        assert_eq!(full_projection.body_paragraphs, piece_projection.body_paragraphs);
        assert_eq!(full_projection.cell_paragraphs, piece_projection.cell_paragraphs);
        assert_eq!(full_projection.table_slots, piece_projection.table_slots);
        Ok(())
    }).unwrap();
}

#[cfg(all(test, debug_assertions))]
fn fx297_relative_body(location: &rdocx::ContentLocation) -> bool {
    let story = location.story();
    story.kind() == rdocx::StoryKind::Body
        && story == &rdocx::StoryId::new(story.kind(), story.part_name(), story.owner_index())
}

/// Every Body key in one producer value is relative and every standalone
/// TableCell story equals the physical Native snapshot.
#[cfg(all(test, debug_assertions))]
fn fx297_assert_key_domains(document: &rdocx::Document, addresses: &[WordOwnerAddress]) -> usize {
    let (_, cells, _, _) = document.story_owner_snapshots().unwrap();
    let mut body = 0;
    for address in addresses {
        let location = match &address.location {
            WordOwnerLocation::Paragraph(location)
            | WordOwnerLocation::Table(location)
            | WordOwnerLocation::Run(location, _)
            | WordOwnerLocation::Hyperlink(location, _) => Some(location),
            WordOwnerLocation::Cell {
                table,
                row,
                cell,
                story,
            } => {
                assert!(
                    cells
                        .iter()
                        .any(|(physical_table, r, c, physical_story)| r == row
                            && c == cell
                            && physical_table.index_path() == table.index_path()
                            && physical_story == story),
                    "standalone TableCell identity remains physical"
                );
                Some(table)
            }
            WordOwnerLocation::Section(_) => None,
        };
        if let Some(location) = location
            && location.story().kind() == rdocx::StoryKind::Body
        {
            assert!(
                fx297_relative_body(location),
                "internal Body key is relative"
            );
            body += 1;
        }
    }
    body
}

/// The fresh full producer and the cold piece producer agree exactly. The
/// piece inventory must be present, or absent where its optional source
/// proof actually fails.
#[cfg(all(test, debug_assertions))]
fn fx297_assert_exact_body_key_producers(
    document: &rdocx::Document,
    piece_inventory: bool,
) -> Vec<WordOwnerAddress> {
    let full = word_owner_locations(document, None).unwrap();
    let mut sources = FormSources::default();
    assert_eq!(
        full,
        word_owner_locations(document, Some(&mut sources)).unwrap()
    );
    let projection = WordIndexProjections::of(document);
    let (_, inventory) = WordPieces::default().assemble(document);
    assert_eq!(
        inventory.is_some(),
        piece_inventory,
        "actual cold piece inventory premise"
    );
    if let Some((piece, piece_projection)) = inventory {
        assert_eq!(
            full, piece,
            "both actual producer values agree without a masking comparator"
        );
        assert_eq!(projection.body_paragraphs, piece_projection.body_paragraphs);
        assert_eq!(projection.cell_paragraphs, piece_projection.cell_paragraphs);
        assert_eq!(projection.table_slots, piece_projection.table_slots);
    }
    assert!(fx297_assert_key_domains(document, &full) > 0);
    for location in projection.body_paragraphs.iter().flatten().flatten() {
        assert!(fx297_relative_body(location));
    }
    full
}

/// Exact stored owner, scope generation and index values.
#[cfg(all(test, debug_assertions))]
#[allow(clippy::type_complexity)]
fn fx297_stored_word_state(
    document: &PyDocument,
) -> (
    Vec<(WordOwnerAddress, u64, [Option<u64>; 3])>,
    Option<Vec<Option<rdocx::ContentLocation>>>,
    Vec<Option<rdocx::ContentLocation>>,
    Vec<((usize, usize, usize), Vec<rdocx::ContentLocation>)>,
) {
    let owners = document
        .owners
        .iter()
        .map(|owner| {
            (
                WordOwnerAddress {
                    location: owner.location.clone(),
                    parent: owner.parent,
                    body_slot: owner.body_slot,
                    projection_ordinal: owner.projection_ordinal,
                    read_facts: owner.read_facts.clone(),
                },
                owner.owner.generation(),
                [
                    owner.content.as_ref(),
                    owner.properties.as_ref(),
                    owner.grid.as_ref(),
                ]
                .map(|state| state.map(RevisionState::generation)),
            )
        })
        .collect();
    let mut cells = document
        .indexes
        .cell_paragraphs
        .iter()
        .map(|(key, value)| (*key, value.clone()))
        .collect::<Vec<_>>();
    cells.sort_by_key(|(key, _)| *key);
    (
        owners,
        document.indexes.body_paragraphs.clone(),
        document.indexes.body_tables.clone(),
        cells,
    )
}

/// Stored owners and indexes, as the last real publisher, splice, reset or
/// activation wrote them, equal the fresh producers exactly. No fingerprint
/// is masked, so a physical stored Body key fails here.
#[cfg(all(test, debug_assertions))]
fn fx297_assert_stored_body_keys(document: &PyDocument, piece_inventory: bool) -> usize {
    let full = fx297_assert_exact_body_key_producers(&document.inner, piece_inventory);
    let (owners, body_paragraphs, body_tables, _) = fx297_stored_word_state(document);
    let stored = owners
        .into_iter()
        .map(|(address, _, _)| address)
        .collect::<Vec<_>>();
    assert_eq!(
        stored, full,
        "stored owners equal the fresh producer exactly"
    );
    let projection = WordIndexProjections::of(&document.inner);
    assert_eq!(body_paragraphs, projection.body_paragraphs);
    assert_eq!(document.indexes.cell_paragraphs, projection.cell_paragraphs);
    let tables = projection
        .table_slots
        .iter()
        .map(|slot| {
            slot.and_then(|slot| {
                full.iter().find_map(|address| match &address.location {
                    WordOwnerLocation::Table(location) if address.body_slot == Some(slot) => {
                        Some(location.clone())
                    }
                    _ => None,
                })
            })
        })
        .collect::<Vec<_>>();
    assert_eq!(body_tables, tables, "stored body table index entries");
    for location in body_tables.iter().flatten() {
        assert!(fx297_relative_body(location));
    }
    fx297_assert_key_domains(&document.inner, &stored)
}

/// The same package with a changed root declaration, optionally with a
/// malformed run in its first header.
#[cfg(all(test, debug_assertions))]
fn fx297_rewritten_package(py: Python<'_>, bytes: &[u8], bad_header: bool) -> rdocx::Document {
    let scope = PyDict::new(py);
    scope.set_item("seed", PyBytes::new(py, bytes)).unwrap();
    scope.set_item("bad", bad_header).unwrap();
    py.run(c"import io, zipfile\nsource=zipfile.ZipFile(io.BytesIO(seed))\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:\n    for name in source.namelist():\n        data=source.read(name)\n        if name=='word/document.xml':\n            assert data.count(b'<w:document ')==1\n            data=data.replace(b'<w:document ',b'<w:document xmlns:fx297=\"urn:fx297-context\" ',1)\n        if bad and name=='word/header1.xml':\n            assert b'<w:r>' in data\n            data=data.replace(b'<w:r>',b'<w:r><w:rPr><w:sz w:val=\"bad\"/></w:rPr>',1)\n        archive.writestr(name,data)\nresult=output.getvalue()", Some(&scope), Some(&scope)).unwrap();
    rdocx::Document::from_bytes(
        &scope
            .get_item("result")
            .unwrap()
            .unwrap()
            .extract::<Vec<u8>>()
            .unwrap(),
    )
    .unwrap()
}

#[cfg(debug_assertions)]
#[test]
fn fx297_body_lookup_keys_keep_direct_fact_context_and_publication_histories() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        // Open a saved serialization, so a later same-byte reopen keeps
        // exactly the same root declarations and body context.
        let mut native = fx283_native_xml(py, "<w:p><w:r><w:t>prefix</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>selected</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
        let native = rdocx::Document::from_bytes(&native.to_bytes().unwrap()).unwrap();
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let table = document.bind(py).getattr("tables")?.get_item(0)?;
        let cell = table.call_method1("cell", (0, 0))?;
        let fresh_text = |index: usize| -> PyResult<String> {
            document.bind(py).getattr("paragraphs")?.get_item(index)?.getattr("text")?.extract()
        };
        // First activation writes the stored state through the cold producer.
        let mut checked = vec![fx297_assert_stored_body_keys(&document.borrow(py), true)];
        // Same-byte main part replacement inside the live document. Every
        // part is a new allocation, the context stays compatible and the
        // binding revision is unchanged. The next real publisher reads it.
        {
            let mut borrowed = document.borrow_mut(py);
            let current = borrowed.revisions.current();
            let bytes = borrowed.inner.to_bytes().unwrap();
            let before = borrowed.inner.body_item_context();
            borrowed.inner = rdocx::Document::from_bytes(&bytes).unwrap();
            let after = borrowed.inner.body_item_context();
            assert!(before.read_facts_compatible(&after), "{before:?} {after:?}");
            assert_eq!(borrowed.inner.to_bytes().unwrap(), bytes);
            assert_eq!(borrowed.revisions.current(), current);
        }
        // Local cell graft. The real Cell.text publisher places its new
        // owners under the stored Body table key without a whole-body read.
        word_whole_body_work();
        cell.setattr("text", "grafted")?;
        assert_eq!(word_whole_body_work().0, 0, "actual local graft premise");
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        // Cell.text commits a revision, so body handles are taken after it.
        let held = document.bind(py).getattr("paragraphs")?.get_item(0)?;
        let run = held.getattr("runs")?.get_item(0)?;
        let serial = {
            let mut borrowed = document.borrow_mut(py);
            let serial = borrowed.revisions.current();
            // Direct Native fact mutation with the binding revision unchanged.
            // It is not a binding publisher. The binding keeps its last
            // published read fact for held and fresh paragraph reads until a
            // real publisher runs, exactly as Base 44d5c373 does here.
            borrowed.inner.paragraph_mut(0).unwrap().set_text("direct fact").unwrap();
            assert_eq!(borrowed.revisions.current(), serial);
            fx297_assert_exact_body_key_producers(&borrowed.inner, true);
            serial
        };
        assert_eq!(held.getattr("text")?.extract::<String>()?, "prefix");
        assert_eq!(fresh_text(0)?, "prefix");
        assert_eq!(run.getattr("text")?.extract::<String>()?, "direct fact");
        // The actual add_tab publisher reads the current model and resets
        // active optional pieces. Held and fresh reads then see the fact.
        run.call_method0("add_tab")?;
        assert!(document.borrow(py).pieces.as_ref().unwrap().context.is_none());
        assert_eq!(document.borrow(py).revisions.current(), serial);
        assert_eq!(held.getattr("text")?.extract::<String>()?, "direct fact\t");
        assert_eq!(fresh_text(0)?, "direct fact\t");
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        cell.setattr("shading", "123456")?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        // Suffix paragraph splice, then detached table insertion and placement.
        document.bind(py).call_method1("add_paragraph", ("suffix",))?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        document.bind(py).call_method1("add_table", (1, 1))?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        // Plain local paragraph publication through a fresh handle.
        document.bind(py).getattr("paragraphs")?.get_item(1)?.setattr("text", "plain local")?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        cell.setattr("width", 6350i64)?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        assert_eq!(cell.getattr("text")?.extract::<String>()?, "grafted");
        // Forms preparation always takes the full producer with raw sources.
        {
            let mut borrowed = document.borrow_mut(py);
            let candidate = borrowed.inner.clone_for_staging();
            word_whole_body_work();
            let prepared = borrowed.prepare_word_revision(py, &candidate, "F-X297.forms", WordPublication::FormValues)?;
            assert!(word_whole_body_work().0 > 0, "forms take the authoritative full inventory");
            borrowed.commit_word_revision(prepared)?;
            borrowed.install_inner(candidate);
        }
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        // Saved, reopened and fresh accessors.
        let saved = document.borrow_mut(py).inner.to_bytes().unwrap();
        let reopened = Py::new(py, PyDocument::from_document(rdocx::Document::from_bytes(&saved).unwrap(), py)?)?;
        let fresh_cell = reopened.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
        assert_eq!(fresh_cell.getattr("text")?.extract::<String>()?, "grafted");
        assert_eq!(reopened.bind(py).getattr("paragraphs")?.get_item(0)?.getattr("text")?.extract::<String>()?, "direct fact\t");
        assert_eq!(reopened.bind(py).getattr("paragraphs")?.get_item(1)?.getattr("text")?.extract::<String>()?, "plain local");
        checked.push(fx297_assert_stored_body_keys(&reopened.borrow(py), true));
        assert!(checked.iter().all(|count| *count > 0));
        eprintln!("F297_BODY_KEY_HISTORY_SEMANTIC_READY stored_body_keys={checked:?}");
        Ok(())
    }).unwrap();
    // Existing changed-context case requires real full-reader work. The key
    // policy itself is pinned by the scenario control below.
    fx268_changed_existing_context_uses_full_inventory_before_publication();
}

#[cfg(debug_assertions)]
#[test]
fn fx297_body_lookup_keys_match_across_original_scenarios_and_piece_states() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let source = fx283_native_xml(py, "<w:p><w:r><w:t>prefix</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>first cell</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>second cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>").to_bytes().unwrap();
        let changed_context = fx297_rewritten_package(py, &source, false).to_bytes().unwrap();
        let mut checked = Vec::new();
        // The four original scenarios. Each candidate is paired with a
        // reference whose optional blocks are cleared before the same real
        // publisher. Stored values are compared exactly, never unfingerprinted.
        for scenario in ["ordinary", "direct-fact-change", "changed-context", "cache-only-negative"] {
            let mut paired = Vec::new();
            for reference in [false, true] {
                let document = Py::new(py, PyDocument::from_document(rdocx::Document::from_bytes(&source).unwrap(), py)?)?;
                let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
                let paragraph = cell.getattr("paragraphs")?.get_item(0)?;
                let run = paragraph.getattr("runs")?.get_item(0)?;
                assert_eq!(run.getattr("text")?.extract::<String>()?, "first cell");
                let serial = document.borrow(py).revisions.current();
                assert!(document.borrow(py).pieces.as_ref().is_some_and(|pieces| !pieces.blocks.is_empty()), "real optional blocks before perturbation");
                match scenario {
                    "direct-fact-change" => document.borrow_mut(py).inner.table_mut(0).unwrap().cell(0, 0).unwrap().try_set_text("direct external").unwrap(),
                    "changed-context" => {
                        let mut borrowed = document.borrow_mut(py);
                        let before = borrowed.inner.body_item_context();
                        borrowed.inner = rdocx::Document::from_bytes(&changed_context).unwrap();
                        assert!(!before.read_facts_compatible(&borrowed.inner.body_item_context()));
                    }
                    // Explicit optional-state perturbation, never mandatory state.
                    "cache-only-negative" if !reference => document.borrow_mut(py).pieces.as_mut().unwrap().blocks.clear(),
                    _ => {}
                }
                assert_eq!(document.borrow(py).revisions.current(), serial);
                if reference {
                    document.borrow_mut(py).pieces.as_mut().unwrap().blocks.clear();
                }
                let inventory = {
                    let borrowed = document.borrow(py);
                    borrowed.pieces.as_ref().unwrap().assemble(&borrowed.inner).1.is_some()
                };
                assert_eq!(inventory, scenario != "changed-context", "{scenario} publisher producer premise");
                cell.setattr("shading", "123456")?;
                let held = paragraph.getattr("text").map(|value| value.extract::<String>().unwrap()).map_err(|error| error.to_string());
                let held_run = run.getattr("text").map(|value| value.extract::<String>().unwrap()).map_err(|error| error.to_string());
                let fresh = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
                let value = fresh.getattr("text")?.extract::<String>()?;
                assert_eq!(value, if scenario == "direct-fact-change" { "direct external" } else { "first cell" });
                let state = fx297_stored_word_state(&document.borrow(py));
                checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
                if scenario == "changed-context" && !reference {
                    // Changed existing context versus a cold first activation
                    // of the same final model. Old physical full keys differ
                    // from the cold relative piece keys here.
                    let mut cold = PyDocument::from_document(document.borrow(py).inner.clone_for_staging(), py)?;
                    cold.ensure_word_authority(py)?;
                    let cold_addresses = fx297_stored_word_state(&cold).0.into_iter().map(|(address, _, _)| address).collect::<Vec<_>>();
                    let changed_addresses = state.0.iter().map(|(address, _, _)| WordOwnerAddress {
                        location: address.location.clone(),
                        parent: address.parent,
                        body_slot: address.body_slot,
                        projection_ordinal: address.projection_ordinal,
                        read_facts: address.read_facts.clone(),
                    }).collect::<Vec<_>>();
                    assert_eq!(changed_addresses, cold_addresses, "changed-existing full keys equal cold piece keys");
                    assert_eq!(cold.indexes.body_paragraphs, state.1);
                    assert_eq!(cold.indexes.body_tables, state.2);
                }
                let saved = document.borrow_mut(py).inner.to_bytes().unwrap();
                let reopened = rdocx::Document::from_bytes(&saved).unwrap();
                assert_eq!(reopened.table(0).unwrap().cell(0, 0).unwrap().text(), value);
                assert_eq!(reopened.table(0).unwrap().cell(0, 1).unwrap().text(), "second cell");
                paired.push((state, held, held_run, saved));
            }
            assert_eq!(paired[0].0, paired[1].0, "{scenario} exact stored owner/index/generation state");
            assert_eq!(paired[0].1, paired[1].1, "{scenario} held paragraph outcome");
            assert_eq!(paired[0].2, paired[1].2, "{scenario} held run outcome");
            assert_eq!(paired[0].3, paired[1].3, "{scenario} saved bytes");
            eprintln!("F297_BODY_KEY_SCENARIO_SEMANTIC_READY scenario={scenario}");
        }
        // Partial pieces. A direct suffix insertion without a revision keeps
        // the context, so aligned blocks are reused and only changed or new
        // blocks are read again.
        let document = Py::new(py, PyDocument::from_document(rdocx::Document::from_bytes(&source).unwrap(), py)?)?;
        let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 1))?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        document.borrow_mut(py).inner.add_paragraph("direct suffix");
        {
            let borrowed = document.borrow(py);
            word_piece_work();
            let (_, inventory) = borrowed.pieces.as_ref().unwrap().assemble(&borrowed.inner);
            let reads = word_piece_work();
            let blocks = borrowed.inner.body_children().len();
            assert!(inventory.is_some());
            assert!(reads > 0 && reads < blocks, "partial piece premise, {reads} of {blocks} blocks read");
        }
        cell.setattr("shading", "654321")?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        // Absent pieces. Case-equivalent story parts fail the optional piece
        // proof, so activation and publication take the full producer.
        let document = Py::new(py, PyDocument::from_document(fx268_piece_context_input(py, Some("Header1.xml")), py)?)?;
        let held = document.bind(py).getattr("paragraphs")?.get_item(1)?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), false));
        word_whole_body_work();
        held.setattr("text", "absent pieces")?;
        assert!(word_whole_body_work().0 > 0, "absent piece inventory premise");
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), false));
        // Source failure. A changed context forces the full producer, which
        // fails on a malformed header run. The refusal is atomic.
        let good = fx268_piece_context_input(py, Some("header1.xml"));
        let malformed = fx297_rewritten_package(py, &good.clone_for_staging().to_bytes().unwrap(), true);
        let expected_error = word_owner_locations(&malformed, None).err().map(|error| rdocx_to_pyerr(py, error).to_string());
        assert!(expected_error.is_some(), "malformed related source premise");
        let good_copy = good.clone_for_staging();
        let document = Py::new(py, PyDocument::from_document(good, py)?)?;
        let held = document.bind(py).getattr("paragraphs")?.get_item(0)?;
        checked.push(fx297_assert_stored_body_keys(&document.borrow(py), true));
        let (serial, state, bytes) = {
            let mut borrowed = document.borrow_mut(py);
            borrowed.inner = malformed;
            let bytes = borrowed.inner.to_bytes().unwrap();
            (borrowed.revisions.current(), fx297_stored_word_state(&borrowed), bytes)
        };
        let error = held.setattr("text", "refused").unwrap_err().to_string();
        assert_eq!(Some(error), expected_error, "the authoritative reader's first error");
        {
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.revisions.current(), serial);
            assert_eq!(fx297_stored_word_state(&borrowed), state, "refused publication keeps stored state");
            assert_eq!(borrowed.inner.to_bytes().unwrap(), bytes);
            let stored = borrowed.owners.iter().map(|owner| WordOwnerAddress {
                location: owner.location.clone(),
                parent: owner.parent,
                body_slot: owner.body_slot,
                projection_ordinal: owner.projection_ordinal,
                read_facts: owner.read_facts.clone(),
            }).collect::<Vec<_>>();
            checked.push(fx297_assert_key_domains(&good_copy, &stored));
        }
        assert_eq!(held.getattr("text")?.extract::<String>()?, "one");
        assert!(checked.iter().all(|count| *count > 0));
        eprintln!("F297_BODY_KEY_PIECE_STATES_SEMANTIC_READY stored_body_keys={checked:?}");
        Ok(())
    }).unwrap();
}

#[test]
fn fx283_cell_properties_do_not_compare_unrelated_body_pieces() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        for _ in 0..80 {
            native.add_paragraph("unrelated");
        }
        native.add_table(2, 2);
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let cell = document
            .bind(py)
            .getattr("tables")?
            .get_item(0)?
            .call_method1("cell", (0, 0))?;
        word_piece_work();
        cell.setattr("shading", "123456")?;
        let work = word_piece_work();
        assert!(work <= 3, "setter compared or rebuilt {work} pieces");
        Ok(())
    })
    .unwrap();
}

/// F-X298: Native append installs the other document's slot Arcs, so one
/// part appended twice reaches one payload from two body slots. A cached
/// Python handle on the second occurrence must edit that occurrence, exactly
/// as on a reference holding two independently opened equal parts.
#[cfg(test)]
#[test]
fn fx298_cached_handles_edit_their_own_aliased_occurrence() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let part = "<w:p><w:r><w:t>shared</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:sdtContent></w:sdt><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        let lead = "<w:p><w:r><w:t>lead</w:t></w:r></w:p>";
        let shared = fx283_native_xml(py, part);
        let mut aliased = fx283_native_xml(py, lead);
        aliased.append(&shared);
        aliased.append(&shared);
        let mut reference = fx283_native_xml(py, lead);
        reference.append(&fx283_native_xml(py, part));
        reference.append(&fx283_native_xml(py, part));
        let slots = aliased.body_children();
        let width = shared.body_children().len();
        assert!((1..=width).all(|slot| std::sync::Arc::ptr_eq(&slots[slot], &slots[slot + width])));
        let mut outputs = Vec::new();
        for native in [aliased, reference] {
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let paragraphs = document.bind(py).getattr("paragraphs")?;
            let texts = paragraphs
                .try_iter()?
                .map(|paragraph| paragraph?.getattr("text")?.extract::<String>())
                .collect::<PyResult<Vec<_>>>()?;
            let second = |text: &str| {
                texts
                    .iter()
                    .enumerate()
                    .filter(|(_, value)| *value == text)
                    .nth(1)
                    .map(|(index, _)| index)
            };
            // Capture every handle before any edit, so each edit is made
            // through a cached projection.
            let shared_handle = paragraphs.get_item(second("shared").unwrap())?;
            let controlled_handle = second("controlled")
                .map(|index| paragraphs.get_item(index))
                .transpose()?;
            let cell = document
                .bind(py)
                .getattr("tables")?
                .get_item(1)?
                .call_method1("cell", (0, 0))?;
            eprintln!("FX298_BINDING_ALIAS_SEMANTIC_READY");
            shared_handle.setattr("text", "second shared")?;
            if let Some(handle) = controlled_handle {
                handle.setattr("text", "second controlled")?;
            }
            cell.setattr("text", "second cell")?;
            let borrowed = document.borrow(py);
            let native = &borrowed.inner;
            let paragraphs = native
                .paragraphs()
                .iter()
                .map(|paragraph| paragraph.text())
                .collect::<Vec<_>>();
            let cells = (0..native.table_count())
                .map(|table| native.table(table).unwrap().cell(0, 0).unwrap().text())
                .collect::<Vec<_>>();
            outputs.push((paragraphs, cells, format!("{:?}", native.body_children())));
        }
        assert_eq!(outputs[0].0[1], "shared", "the first occurrence keeps its text");
        assert_eq!(outputs[0].1, ["cell", "second cell"]);
        assert_eq!(outputs[0], outputs[1]);
        Ok(())
    })
    .unwrap();
}

/// Alignment comparisons, same-owner pointer hits, pure guard nodes and
/// owner rereads since the last read. Reading resets all. A piece copy of a
/// block model shows as a piece that does not hold its current slot.
#[cfg(all(test, debug_assertions))]
fn fx298_piece_work() -> [usize; 4] {
    [
        word_piece_alignments(),
        WORD_PIECE_POINTER_WORK[0].swap(0, std::sync::atomic::Ordering::Relaxed),
        WORD_PIECE_POINTER_WORK[1].swap(0, std::sync::atomic::Ordering::Relaxed),
        word_piece_work(),
    ]
}

/// The cold piece inventory equals the full owner producer exactly.
#[cfg(all(test, debug_assertions))]
fn fx298_assert_full_inventory(
    document: &rdocx::Document,
    inventory: Option<(Vec<WordOwnerAddress>, WordIndexProjections)>,
) {
    let (piece, projection) = inventory.expect("piece inventory premise");
    assert_eq!(piece, word_owner_locations(document, None).unwrap());
    let full = WordIndexProjections::of(document);
    assert_eq!(projection.body_paragraphs, full.body_paragraphs);
    assert_eq!(projection.cell_paragraphs, full.cell_paragraphs);
    assert_eq!(projection.table_slots, full.table_slots);
}

/// Every stored piece holds the value of its current slot. Returns how many
/// hold the current slot allocation itself.
#[cfg(all(test, debug_assertions))]
fn fx298_pieces_on_current_slots(document: &PyDocument) -> usize {
    let Some(pieces) = document.pieces.as_ref() else {
        return 0;
    };
    let slots = document.inner.body_children();
    if pieces.blocks.is_empty() {
        return 0;
    }
    assert_eq!(pieces.blocks.len(), slots.len());
    pieces
        .blocks
        .iter()
        .zip(slots)
        .filter(|(piece, slot)| {
            assert_eq!(piece.block.as_ref(), slot.as_ref(), "piece value");
            std::sync::Arc::ptr_eq(&piece.block, slot)
        })
        .count()
}

#[cfg(debug_assertions)]
#[test]
fn fx298_new_pieces_share_current_slots() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        // Plain opened paragraphs, where opened facts may offer a model.
        let plain = fx283_native_xml(py, "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        assert!(plain.opened_plain_body_paragraph_facts().unwrap().is_some());
        // Mixed blocks, where every block owner is read.
        let mixed = fx283_native_xml(py, "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r><w:t>two</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:sdtContent></w:sdt><w:tbl><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:proofErr w:type='gramStart'/>");
        assert!(matches!(mixed.body_children()[4].as_ref(), rdocx_oxml::BodyContent::RawXml(_)));
        let mut shared = Vec::new();
        for native in [&plain, &mixed] {
            fx298_piece_work();
            let (pieces, inventory) = WordPieces::default().assemble(native);
            let work = fx298_piece_work();
            fx298_assert_full_inventory(native, inventory);
            let slots = native.body_children();
            assert_eq!(pieces.blocks.len(), slots.len());
            for (piece, slot) in pieces.blocks.iter().zip(slots) {
                assert_eq!(piece.block.as_ref(), slot.as_ref());
            }
            eprintln!("FX298_NEW_PIECE_SEMANTIC_READY slots={} work={work:?}", slots.len());
            shared.push(
                pieces
                    .blocks
                    .iter()
                    .zip(slots)
                    .filter(|(piece, slot)| std::sync::Arc::ptr_eq(&piece.block, slot))
                    .count(),
            );
        }
        assert_eq!(shared, [2, 5], "every new piece holds its current slot");
        // The real local cell publisher installs a new table slot. Its
        // replacement piece holds that installed slot.
        let document = Py::new(py, PyDocument::from_document(mixed, py)?)?;
        let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 0))?;
        cell.setattr("shading", "123456")?;
        word_whole_body_work();
        cell.setattr("text", "local")?;
        assert_eq!(word_whole_body_work().0, 0, "local cell publisher premise");
        let borrowed = document.borrow(py);
        assert_eq!(cell.getattr("text")?.extract::<String>()?, "local");
        fx297_assert_stored_body_keys(&borrowed, true);
        let saved = rdocx::Document::from_bytes(&borrowed.inner.clone_for_staging().to_bytes().unwrap()).unwrap();
        assert_eq!(saved.table(0).unwrap().cell(0, 0).unwrap().text(), "local");
        let piece = &borrowed.pieces.as_ref().unwrap().blocks[3];
        assert!(std::sync::Arc::ptr_eq(&piece.block, &borrowed.inner.body_children()[3]));
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_same_owner_pure_alignment_skips_payload_equality() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        // One run with one text, two runs with four children, raw bytes.
        let native = fx283_native_xml(py, "<w:p><w:r><w:t>alpha</w:t></w:r></w:p><w:p><w:r><w:t>beta</w:t><w:tab/><w:t>gamma</w:t></w:r><w:r><w:br/></w:r></w:p><w:proofErr w:type='gramStart'/>");
        let (first, _) = WordPieces::default().assemble(&native);
        fx298_piece_work();
        let (second, inventory) = first.assemble(&native);
        let work = fx298_piece_work();
        fx298_assert_full_inventory(&native, inventory);
        for ((old, new), slot) in first.blocks.iter().zip(&second.blocks).zip(native.body_children()) {
            assert_eq!(old.block.as_ref(), slot.as_ref(), "old value reference");
            assert!(std::sync::Arc::ptr_eq(old, new), "qualified whole piece carry");
        }
        eprintln!("FX298_POINTER_HIT_SEMANTIC_READY work={work:?}");
        // Prefix and qualification each align three blocks, all by pointer.
        // The guard visits 3, 7 and 1 nodes per alignment.
        assert_eq!(work, [6, 6, 22, 0]);
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_equal_new_slot_misses_pointer_and_keeps_old_piece() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = fx283_native_xml(py, "<w:p><w:r><w:t>same</w:t></w:r></w:p><w:p><w:r><w:t>other</w:t></w:r></w:p><w:p><w:r><w:t>same</w:t></w:r></w:p>");
        let (first, _) = WordPieces::default().assemble(&native);
        // A mutable access copies the shared slot into an equal new value.
        native.paragraph_mut(0).unwrap();
        let old = std::sync::Arc::clone(&first.blocks[0].block);
        let current = std::sync::Arc::clone(&native.body_children()[0]);
        assert_eq!(old.as_ref(), current.as_ref());
        assert!(!std::sync::Arc::ptr_eq(&old, &current));
        let mut previous = first;
        for repeat in 0..2 {
            fx298_piece_work();
            let (next, inventory) = previous.assemble(&native);
            let work = fx298_piece_work();
            fx298_assert_full_inventory(&native, inventory);
            for (piece, slot) in next.blocks.iter().zip(native.body_children()) {
                assert_eq!(piece.block.as_ref(), slot.as_ref());
            }
            eprintln!("FX298_EQUAL_NEW_SEMANTIC_READY repeat={repeat} work={work:?}");
            // The old whole piece and its old allocation are kept.
            assert!(std::sync::Arc::ptr_eq(&next.blocks[0], &previous.blocks[0]));
            assert!(std::sync::Arc::ptr_eq(&next.blocks[0].block, &old));
            assert!(!std::sync::Arc::ptr_eq(&next.blocks[0].block, &current));
            // Slot 0 runs payload equality twice, the other two hit.
            assert_eq!(work, [6, 4, 12, 0], "repeat {repeat}");
            previous = next;
        }
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_unsupported_same_owner_values_run_full_equality() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let blocks = [
            "<w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r><w:t>formatted</w:t></w:r></w:p>",
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p>",
            "<w:p><w:fldSimple w:instr=' PAGE '><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>",
            "<w:p><w:r><w:t>opaque</w:t></w:r><w:proofErr w:type='spellStart'/></w:p>",
            "<w:p><w:hyperlink w:anchor='target'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
            "<w:sdt><w:sdtContent><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:sdtContent></w:sdt>",
            "<w:tbl><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        ];
        let native = fx283_native_xml(py, &blocks.concat());
        let field = native
            .body_children()
            .iter()
            .position(|slot| matches!(slot.as_ref(), rdocx_oxml::BodyContent::Paragraph(p) if p.runs.iter().flat_map(|run| &run.content).any(|content| matches!(content, rdocx_oxml::text::RunContent::Field(_)))))
            .expect("typed field premise");
        let (first, _) = WordPieces::default().assemble(&native);
        assert_eq!(first.blocks.len(), blocks.len());
        assert!(first.blocks[field].owners.as_ref().is_some_and(|owners| owners.holds_field));
        for (piece, slot) in first.blocks.iter().zip(native.body_children()) {
            assert!(std::sync::Arc::ptr_eq(&piece.block, slot), "same-owner premise");
            assert!(!pure_primitive_block(slot));
        }
        fx298_piece_work();
        let (second, inventory) = first.assemble(&native);
        let work = fx298_piece_work();
        fx298_assert_full_inventory(&native, inventory);
        for (piece, slot) in second.blocks.iter().zip(native.body_children()) {
            assert_eq!(piece.block.as_ref(), slot.as_ref());
        }
        // The field holder is never carried. Its owners are read again.
        assert!(!std::sync::Arc::ptr_eq(&first.blocks[field], &second.blocks[field]));
        eprintln!("FX298_UNSUPPORTED_SEMANTIC_READY field={field} work={work:?}");
        // Every alignment runs payload equality. No pointer hit.
        assert_eq!(work[..2], [2 * blocks.len(), 0], "{work:?}");
        assert!(work[3] >= 1, "{work:?}");
        // Every piece holds its current slot, including the field holder
        // rebuilt on the prefix branch.
        for (piece, slot) in second.blocks.iter().zip(native.body_children()) {
            assert!(std::sync::Arc::ptr_eq(&piece.block, slot), "prefix piece slot");
        }
        // A changed first block ends the prefix, so the field holder aligns
        // in the suffix and is rebuilt on the suffix branch.
        let mut changed = native.clone_for_staging();
        changed.paragraph_mut(0).unwrap().set_text("changed").unwrap();
        let slots = changed.body_children();
        assert!(!std::sync::Arc::ptr_eq(&slots[0], &native.body_children()[0]));
        assert!((1..blocks.len()).all(|slot| std::sync::Arc::ptr_eq(&slots[slot], &native.body_children()[slot])));
        fx298_piece_work();
        let (third, inventory) = first.assemble(&changed);
        let work = fx298_piece_work();
        fx298_assert_full_inventory(&changed, inventory);
        assert_eq!(changed.paragraph(0).unwrap().text(), "changed");
        for (piece, slot) in third.blocks.iter().zip(slots) {
            assert_eq!(piece.block.as_ref(), slot.as_ref());
        }
        assert!(!std::sync::Arc::ptr_eq(&first.blocks[field], &third.blocks[field]));
        eprintln!("FX298_UNSUPPORTED_SUFFIX_SEMANTIC_READY work={work:?}");
        // The prefix stops at slot 0, the suffix aligns the six later blocks
        // and stops there, and qualification compares the six again. The
        // same-owner later blocks visit the guard (18 nodes) and decline.
        // Slot 0 and the field holder are read again.
        assert_eq!(work, [2 * blocks.len(), 0, 18, 2], "{work:?}");
        for (piece, slot) in third.blocks.iter().zip(slots) {
            assert!(std::sync::Arc::ptr_eq(&piece.block, slot), "suffix piece slot");
        }
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_old_held_and_new_current_copy_on_write() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let native = fx283_native_xml(py, "<w:p><w:r><w:t>zero</w:t></w:r></w:p><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        document.borrow_mut(py).ensure_word_authority(py)?;
        let held = document.borrow(py).inner.clone_for_staging();
        let held_bytes = held.clone_for_staging().to_bytes().unwrap();
        let handle = document.bind(py).getattr("paragraphs")?.get_item(1)?;
        handle.setattr("text", "changed")?;
        // Held, current, fresh and saved state first.
        assert_eq!(held.clone_for_staging().to_bytes().unwrap(), held_bytes);
        assert_eq!(held.paragraph(1).unwrap().text(), "one");
        let borrowed = document.borrow(py);
        assert_eq!(borrowed.inner.paragraph(1).unwrap().text(), "changed");
        fx297_assert_stored_body_keys(&borrowed, true);
        let reopened = rdocx::Document::from_bytes(&borrowed.inner.clone_for_staging().to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened.paragraphs().iter().map(|p| p.text()).collect::<Vec<_>>(),
            ["zero", "changed", "two"]
        );
        eprintln!("FX298_HELD_COW_SEMANTIC_READY");
        // Then custody. Unchanged slots are one allocation in the held
        // root, the current root and the pieces. The edited slot is new.
        let slots = borrowed.inner.body_children();
        let pieces = &borrowed.pieces.as_ref().unwrap().blocks;
        for slot in [0, 2] {
            assert!(std::sync::Arc::ptr_eq(&held.body_children()[slot], &slots[slot]));
            assert!(std::sync::Arc::ptr_eq(&pieces[slot].block, &slots[slot]));
        }
        assert!(!std::sync::Arc::ptr_eq(&held.body_children()[1], &slots[1]));
        assert!(std::sync::Arc::ptr_eq(&pieces[1].block, &slots[1]));
        assert_eq!(fx298_pieces_on_current_slots(&borrowed), 3);
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_selected_owner_lookup_takes_earliest_bucket_member() {
    // Two owners share one route. A reordered bucket with a foreign member
    // still selects the lower index, as the linear search does.
    let addresses = [1, 0, 2, 0]
        .into_iter()
        .map(|section| WordOwnerAddress {
            location: WordOwnerLocation::Section(section),
            parent: None,
            body_slot: None,
            projection_ordinal: None,
            read_facts: WordReadFacts::None,
        })
        .collect::<Vec<_>>();
    let mut revisions = RevisionCounter::new();
    let states = revisions
        .initialize_scopes(&[RevisionScope::Owner, RevisionScope::Text].repeat(4))
        .unwrap();
    let owners = word_owners_with_states(addresses, &states);
    let mut indexes =
        WordOwnerIndexes::prepare(&owners, WordIndexProjections::of(&rdocx::Document::new()))
            .unwrap();
    let selected = WordOwnerLocation::Section(0);
    indexes
        .by_route
        .insert(selected.route_hash(), vec![3, 0, 1]);
    let linear = owners
        .iter()
        .position(|owner| owner.location.same_route(&selected));
    assert_eq!(linear, Some(1));
    assert_eq!(indexes.earliest(&owners, &selected), linear);
    assert_eq!(
        indexes.earliest(&owners, &WordOwnerLocation::Section(3)),
        None
    );
    // Through the real paragraph text publisher, the first and the last
    // body paragraph cost the same selection work.
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let body = (0..40)
            .map(|index| format!("<w:p><w:r><w:t>p{index}</w:t></w:r></w:p>"))
            .collect::<String>();
        let mut visits = Vec::new();
        for target in [0, 39] {
            let document = Py::new(
                py,
                PyDocument::from_document(fx283_native_xml(py, &body), py)?,
            )?;
            document.borrow_mut(py).ensure_word_authority(py)?;
            let handle = document.bind(py).getattr("paragraphs")?.get_item(target)?;
            {
                // A foreign member ahead of the selected owner, as a hash
                // collision places it.
                let mut borrowed = document.borrow_mut(py);
                let route = borrowed
                    .owners
                    .iter()
                    .find(|owner| {
                        owner.body_slot == Some(target)
                            && matches!(owner.location, WordOwnerLocation::Paragraph(_))
                    })
                    .unwrap()
                    .location
                    .route_hash();
                let foreign = if target == 0 { 1 } else { 0 };
                borrowed
                    .indexes
                    .by_route
                    .get_mut(&route)
                    .unwrap()
                    .insert(0, foreign);
            }
            word_splice_work();
            handle.setattr("text", "edited")?;
            let work = word_splice_work().0;
            let borrowed = document.borrow(py);
            assert_eq!(borrowed.inner.paragraph(target).unwrap().text(), "edited");
            assert_eq!(borrowed.inner.paragraphs().len(), 40);
            fx297_assert_stored_body_keys(&borrowed, true);
            eprintln!("FX298_SELECTED_SEMANTIC_READY target={target} visits={work}");
            visits.push(work);
        }
        assert_eq!(
            visits[0], visits[1],
            "selection work does not follow position"
        );
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_owner_splice_matches_real_full_inventory() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let lead = "<w:p><w:r><w:t>lead</w:t></w:r></w:p>";
        let part = "<w:p><w:r><w:t>same</w:t></w:r></w:p><w:p><w:r><w:t>same</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:sdtContent></w:sdt><w:tbl><w:tblGrid><w:gridCol w:w='2000'/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        let mut outputs = Vec::new();
        let mut shared_pieces = Vec::new();
        for aliased in [true, false] {
            let shared = fx283_native_xml(py, part);
            let mut native = fx283_native_xml(py, lead);
            native.append(&shared);
            native.append(&if aliased { shared } else { fx283_native_xml(py, part) });
            let slots = native.body_children();
            assert_eq!(slots.len(), 9);
            assert_eq!(
                (1..5).all(|slot| std::sync::Arc::ptr_eq(&slots[slot], &slots[slot + 4])),
                aliased
            );
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let bound = document.bind(py);
            let held = bound.getattr("paragraphs")?.get_item(6)?;
            let mut steps = Vec::new();
            let mut record = |name: &str, result: String| -> PyResult<()> {
                let rebuilds = word_whole_body_work().0;
                let borrowed = document.borrow(py);
                let keys = fx297_assert_stored_body_keys(&borrowed, true);
                let current = fx298_pieces_on_current_slots(&borrowed);
                let held_text = held.getattr("text").map(|text| text.extract::<String>().unwrap()).map_err(|error| error.to_string());
                steps.push((
                    name.to_owned(),
                    result,
                    rebuilds,
                    keys,
                    borrowed.inner.paragraphs().iter().map(|p| p.text()).collect::<Vec<_>>(),
                    borrowed.inner.table_count(),
                    held_text,
                    borrowed.revisions.current(),
                    borrowed.inner.body_children().len(),
                ));
                if aliased {
                    shared_pieces.push((name.to_owned(), current));
                }
                // The checks above rebuild the inventory. Count only the next step.
                word_whole_body_work();
                Ok(())
            };
            word_whole_body_work();
            let paragraph = bound.call_method1("insert_paragraph", (3, "inserted"))?;
            record("insert_paragraph", paragraph.getattr("text")?.extract()?)?;
            let paragraph = bound.call_method1("add_paragraph", ("tail",))?;
            record("add_paragraph", paragraph.getattr("text")?.extract()?)?;
            bound.call_method0("add_page_break")?;
            record("add_page_break", String::new())?;
            bound.call_method1("add_table", (1, 1))?;
            record("add_table", String::new())?;
            bound.call_method1("insert_table", (1, 1, 1))?;
            record("insert_table", String::new())?;
            let removed = bound.call_method1("remove_content", (7,))?;
            record("remove_content", removed.extract::<bool>()?.to_string())?;
            let removed = bound.call_method1("remove_content_range", (2, 4))?;
            record("remove_content_range", removed.extract::<usize>()?.to_string())?;
            let refused = bound.call_method1("remove_content_range", (5, 2)).expect_err("reversed range refusal").to_string();
            record("refused_range", refused)?;
            let saved = document.borrow(py).inner.clone_for_staging().to_bytes().unwrap();
            let reopened = rdocx::Document::from_bytes(&saved).unwrap();
            let reopened_text = reopened.paragraphs().iter().map(|p| p.text()).collect::<Vec<_>>();
            eprintln!("FX298_A3_SEMANTIC_READY aliased={aliased} steps={}", steps.len());
            outputs.push((steps, saved, reopened_text));
        }
        assert_eq!(outputs[0], outputs[1], "aliased slots publish as independent allocations");
        // Splice consumers took the prepared path, and each stored piece holds
        // its current slot afterwards.
        let splices = outputs[0].0.iter().filter(|step| step.2 == 0).count();
        eprintln!("FX298_A3_PIECES splices={splices} shared={shared_pieces:?}");
        assert_eq!(splices, outputs[0].0.len(), "{:?}", outputs[0].0);
        for ((name, current), step) in shared_pieces.iter().zip(&outputs[0].0) {
            if step.2 == 0 && name != "refused_range" {
                assert_eq!(*current, step.8, "{name}");
            }
        }
        Ok(())
    })
    .unwrap();
}

#[cfg(debug_assertions)]
#[test]
fn fx298_piece_sharing_reduces_real_work_at_two_sizes() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut visits = Vec::new();
        for size in [8usize, 64] {
            let body = (0..size).map(|index| format!("<w:p><w:r><w:t>p{index}</w:t></w:r></w:p>")).collect::<String>();
            let document = Py::new(py, PyDocument::from_document(fx283_native_xml(py, &body), py)?)?;
            document.borrow_mut(py).ensure_word_authority(py)?;
            let middle = size / 2;
            // Generic paragraph text publication, through piece alignment.
            let handle = document.bind(py).getattr("paragraphs")?.get_item(middle)?;
            fx298_piece_work();
            word_splice_work();
            handle.setattr("text", "edited")?;
            let text_work = fx298_piece_work();
            let text_visits = word_splice_work().0;
            // Prepared body splice, through the real insert consumer.
            let inserted = document.bind(py).call_method1("insert_paragraph", (middle, "inserted"))?;
            let insert_work = fx298_piece_work();
            let insert_visits = word_splice_work().0;
            assert_eq!(inserted.getattr("text")?.extract::<String>()?, "inserted");
            let borrowed = document.borrow(py);
            let mut expected = (0..size).map(|index| format!("p{index}")).collect::<Vec<_>>();
            expected[middle] = "edited".into();
            expected.insert(middle, "inserted".into());
            assert_eq!(borrowed.inner.paragraphs().iter().map(|p| p.text()).collect::<Vec<_>>(), expected);
            fx297_assert_stored_body_keys(&borrowed, true);
            let reopened = rdocx::Document::from_bytes(&borrowed.inner.clone_for_staging().to_bytes().unwrap()).unwrap();
            assert_eq!(reopened.paragraphs().iter().map(|p| p.text()).collect::<Vec<_>>(), expected);
            eprintln!("FX298_A4_SEMANTIC_READY size={size} text={text_work:?} visits={text_visits} insert={insert_work:?} visits={insert_visits}");
            // Every piece, the edited and the inserted one included, holds its
            // current slot, so no piece copies a block model.
            assert_eq!(fx298_pieces_on_current_slots(&borrowed), size + 1);
            // Every unchanged block aligns by pointer, prefix and suffix and
            // then qualification. Only the edited block is read again. The
            // prepared splice aligns and reads nothing.
            assert_eq!(text_work, [2 * size, 2 * size - 2, 3 * (2 * size - 2), 1]);
            assert_eq!(insert_work, [0; 4]);
            visits.push((text_visits, insert_visits));
        }
        // The mandatory owner and index work still follows the body size.
        assert!(visits[1].0 > visits[0].0 && visits[1].1 > visits[0].1, "{visits:?}");
        Ok(())
    })
    .unwrap();
}

#[cfg(test)]
fn fx283_native_xml(py: Python<'_>, content: &str) -> rdocx::Document {
    let seed = rdocx::Document::new().to_bytes().unwrap();
    let scope = PyDict::new(py);
    scope.set_item("seed", PyBytes::new(py, &seed)).unwrap();
    scope.set_item("xml", format!("<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><w:body>{content}<w:sectPr/></w:body></w:document>")).unwrap();
    py.run(c"import io, zipfile\nsource=zipfile.ZipFile(io.BytesIO(seed))\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:\n    for name in source.namelist():\n        archive.writestr(name, xml.encode() if name=='word/document.xml' else source.read(name))\nresult=output.getvalue()", Some(&scope), Some(&scope)).unwrap();
    rdocx::Document::from_bytes(
        &scope
            .get_item("result")
            .unwrap()
            .unwrap()
            .extract::<Vec<u8>>()
            .unwrap(),
    )
    .unwrap()
}

#[test]
fn fx283_first_properties_relocate_held_paragraphs_and_text_retires_descendants() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for properties in ["", "<w:tcPr/>", "<w:tcPr><w:tcW w:w='1000' w:type='dxa'/></w:tcPr>"] {
            let native = fx283_native_xml(py, &format!("<w:tbl><w:tr><w:tc>{properties}<w:p><w:r><w:t>first</w:t></w:r></w:p><w:p><w:r><w:t>later</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>neighbor</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"));
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let table = document.bind(py).getattr("tables")?.get_item(0)?;
            let cell = table.call_method1("cell", (0, 0))?;
            let neighbor = table.call_method1("cell", (0, 1))?;
            let paragraphs = cell.getattr("paragraphs")?;
            let first = paragraphs.get_item(0)?;
            let later = paragraphs.get_item(1)?;
            let run = first.getattr("runs")?.get_item(0)?;
            let serial = document.borrow(py).revisions.current();
            word_piece_work();
            cell.setattr("shading", "123456")?;
            assert!(word_piece_work() <= 3);
            cell.setattr("vertical_alignment", 1)?;
            assert_eq!(document.borrow(py).revisions.current(), serial);
            assert_eq!(first.getattr("text")?.extract::<String>()?, "first");
            assert_eq!(later.getattr("text")?.extract::<String>()?, "later");
            assert_eq!(run.getattr("text")?.extract::<String>()?, "first");
            word_piece_work();
            cell.setattr("text", "after")?;
            assert!(word_piece_work() <= 3);
            assert_eq!(cell.getattr("text")?.extract::<String>()?, "after\nlater");
            assert_eq!(neighbor.getattr("text")?.extract::<String>()?, "neighbor");
            assert!(first.getattr("text").is_err());
            assert!(later.getattr("text").is_err());
            assert!(run.getattr("text").is_err());
            let fresh = cell.getattr("paragraphs")?.get_item(1)?;
            word_piece_work();
            fresh.setattr("text", "later changed")?;
            assert!(word_piece_work() <= 3);
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.inner.table(0).unwrap().cell(0, 0).unwrap().text(), "after\nlater changed");
            let reopened = rdocx::Document::from_bytes(&borrowed.inner.to_bytes().unwrap()).unwrap();
            assert_eq!(reopened.table(0).unwrap().cell(0, 0).unwrap().text(), "after\nlater changed");
            assert_eq!(borrowed.indexes.by_generation.len(), borrowed.owners.len());
        }
        Ok(())
    }).unwrap();
}

#[test]
fn fx283_empty_cell_birth_and_refused_commit_publish_atomically() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let native = fx283_native_xml(py, "<w:tbl><w:tr><w:tc/></w:tr></w:tbl>");
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let cell = document
            .bind(py)
            .getattr("tables")?
            .get_item(0)?
            .call_method1("cell", (0, 0))?;
        let before = document.borrow_mut(py).inner.to_bytes().unwrap();
        let serial = document.borrow(py).revisions.current();
        FX283_REFUSE_LOCAL_COMMIT.set(true);
        let refused = cell.setattr("text", "born");
        FX283_REFUSE_LOCAL_COMMIT.set(false);
        assert!(refused.is_err());
        assert_eq!(document.borrow_mut(py).inner.to_bytes().unwrap(), before);
        assert_eq!(document.borrow(py).revisions.current(), serial);
        assert_eq!(cell.getattr("text")?.extract::<String>()?, "");
        word_piece_work();
        cell.setattr("text", "born")?;
        assert!(word_piece_work() <= 3);
        let paragraph = cell.getattr("paragraphs")?.get_item(0)?;
        assert_eq!(
            paragraph
                .getattr("runs")?
                .get_item(0)?
                .getattr("text")?
                .extract::<String>()?,
            "born"
        );
        let document = document.borrow(py);
        assert_eq!(document.indexes.by_generation.len(), document.owners.len());
        for (index, owner) in document.owners.iter().enumerate() {
            if matches!(owner.location, WordOwnerLocation::Run(..)) {
                assert!(
                    document
                        .indexes
                        .runs_by_parent
                        .get(&owner.parent.unwrap())
                        .unwrap()
                        .contains(&index)
                );
            }
        }
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx283_dormant_activation_preserves_serial_and_all_factory_ingresses() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for factory in [
            "paragraphs",
            "tables",
            "section",
            "pictures",
            "stories",
            "comments",
            "story_items",
            "header_footer_variants",
            "hyperlinks",
            "revisions",
        ] {
            let mut native = rdocx::Document::new();
            native.add_paragraph("water");
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            for (old, new) in [("water", "wine"), ("wine", "water")] {
                assert_eq!(
                    document
                        .borrow_mut(py)
                        .try_replace_text(py, old, new, None)?
                        .extract::<usize>()?,
                    1
                );
            }
            assert!(
                document
                    .borrow_mut(py)
                    .try_replace_text(py, "water", "wine", Some(2))
                    .is_err()
            );
            assert_eq!(
                document
                    .borrow_mut(py)
                    .try_replace_text(py, "missing", "wine", None)?
                    .extract::<usize>()?,
                0
            );
            let bytes = document.borrow_mut(py).inner.to_bytes().unwrap();
            {
                let borrowed = document.borrow(py);
                assert!(borrowed.owners.is_empty());
                assert!(borrowed.pieces.is_none());
                assert!(borrowed.snapshot_scope.is_none());
                assert!(borrowed.removal_scope.is_none());
                assert!(borrowed.pending_pieces.is_none());
                assert_eq!(borrowed.revisions.current(), 2);
            }
            match factory {
                "section" => {
                    document.bind(py).call_method1("section", (0,))?;
                }
                "pictures" => {
                    document.bind(py).call_method0("pictures")?;
                }
                _ => {
                    document.bind(py).getattr(factory)?;
                }
            }
            let mut borrowed = document.borrow_mut(py);
            assert_eq!(borrowed.revisions.current(), 2);
            assert!(borrowed.pieces.is_some());
            assert!(!borrowed.owners.is_empty());
            assert_eq!(borrowed.indexes.by_generation.len(), borrowed.owners.len());
            assert_eq!(borrowed.inner.to_bytes().unwrap(), bytes);
        }
        let mut native = rdocx::Document::new();
        native.add_paragraph("current");
        let mut document = PyDocument::from_document(native, py)?;
        let held = document.revisions.current_document_scope();
        assert!(document.ensure_word_authority(py).is_err());
        assert!(document.owners.is_empty());
        assert!(document.pieces.is_none());
        drop(held);
        document.ensure_word_authority(py)?;
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx285_reply_late_publication_refusal_preserves_held_owners() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_paragraph("target");
        native.add_paragraph("neighbor");
        let parent = native
            .add_comment_on_text("target", 0, "Ada", None, "root", None)
            .unwrap();
        let document = Py::new(py, PyDocument::from_document(native, py)?)?;
        let bound = document.bind(py);
        let paragraphs = bound.getattr("paragraphs")?;
        let held = paragraphs.get_item(0)?;
        let neighbor = paragraphs.get_item(1)?;
        let run = held.getattr("runs")?.get_item(0)?;
        let comment = bound.getattr("comments")?.get_item(0)?;
        let item = comment
            .getattr("anchor")?
            .getattr("start")?
            .getattr("item")?;
        let mut inner = document.borrow_mut(py);
        let before = inner.inner.to_bytes().unwrap();
        let previous_epoch = inner.revisions.current_document_scope();
        let serial = inner.revisions.current();
        let index = |ordinal| -> PyResult<usize> {
            let location = inner
                .paragraph_route(&ParagraphLocation::Body(ordinal), None)
                .map_err(|error| rdocx_to_pyerr(py, error))?;
            Ok(inner
                .indexes
                .find(&inner.owners, &WordOwnerLocation::Paragraph(location))
                .expect("held direct paragraph must have an actual owner"))
        };
        let (first, second) = (index(0)?, index(1)?);
        assert_ne!(first, second);
        let duplicate = inner.owners[first].owner.clone();
        let original = std::mem::replace(&mut inner.owners[second].owner, duplicate);
        let error = inner
            .reply_to(
                parent,
                "Ben",
                "reply",
                Some("2026-09-29T10:45:00Z"),
                Some("BX"),
                py,
            )
            .unwrap_err();
        assert!(error.is_instance_of::<PyValueError>(py));
        assert_eq!(
            error.value(py).str()?.extract::<String>()?,
            "scope occurs more than once in one transaction"
        );
        assert_eq!(inner.revisions.current(), serial);
        assert!(
            inner
                .revisions
                .current_document_scope()
                .same_state(&previous_epoch)
        );
        assert!(previous_epoch.first_cause().is_none());
        assert!(original.first_cause().is_none());
        assert!(
            inner
                .owners
                .iter()
                .flat_map(WordOwner::scope_states)
                .all(|state| state.first_cause().is_none())
        );
        assert!(inner.pending_pieces.is_none());
        assert_eq!(inner.inner.to_bytes().unwrap(), before);
        inner.owners[second].owner = original;
        drop(inner);

        assert_eq!(held.getattr("text")?.extract::<String>()?, "target");
        assert_eq!(neighbor.getattr("text")?.extract::<String>()?, "neighbor");
        assert_eq!(run.getattr("text")?.extract::<String>()?, "target");
        assert_eq!(item.getattr("text")?.extract::<String>()?, "target");
        assert_eq!(comment.getattr("id")?.extract::<i32>()?, parent);
        assert_eq!(bound.getattr("comments")?.len()?, 1);
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx285_cold_owner_index_preserves_order_routes_and_scope_lineage() {
    use RevisionScope::{Document, Grid, Owner, Text};
    use WordOwnerLocation::{Cell, Hyperlink, Paragraph, Run, Section, Table};

    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let paragraph = "<w:p><w:r><w:t>body</w:t></w:r></w:p>";
        let table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>outer</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>";
        for (body, mixed) in [(String::new(), false), (paragraph.to_owned(), false), (format!("{paragraph}{table}"), true)] {
            let mut native = fx283_native_xml(py, &body);
            if mixed {
                native.set_header("related header");
                let relationship = native.add_hyperlink_relationship("https://example.com/ordinary");
                native.paragraph_mut(0).unwrap().add_hyperlink("linked", &relationship);
            }
            let input = native.to_bytes().unwrap();
            let mut unchanged = rdocx::Document::from_bytes(&input).unwrap();
            let bytes = unchanged.to_bytes().unwrap();
            let mut document = PyDocument::from_document(rdocx::Document::from_bytes(&input).unwrap(), py)?;
            let (addresses, projections, _) = validate_word_facts(&document.inner, py)?;
            assert!(document.owners.is_empty());
            assert!(document.indexes.by_generation.is_empty());
            let epoch = document.revisions.current_document_scope();
            let initial_generation = epoch.generation();
            drop(epoch);
            let serial = document.revisions.current();
            document.ensure_word_authority(py)?;
            assert_eq!(document.owners.len(), addresses.len());

            let mut expected_generation = initial_generation + 1;
            let mut expected_index = IndexMap::default();
            let mut kinds = [false; 6];
            let mut expected_scopes = Vec::new();
            for (ordinal, (address, owner)) in addresses.iter().zip(&document.owners).enumerate() {
                assert_eq!(owner.location, address.location);
                assert_eq!(owner.parent, address.parent);
                assert_eq!(owner.body_slot, address.body_slot);
                assert_eq!(owner.projection_ordinal, address.projection_ordinal);
                assert_eq!(owner.read_facts, address.read_facts);
                let (kind, scopes): (usize, &[RevisionScope]) = match &address.location {
                    Paragraph(_) => (0, &[Owner, Text, Text]),
                    Run(..) => (1, &[Owner, Text]),
                    Table(_) => (2, &[Owner, Grid]),
                    Cell { .. } => (3, &[Owner, Text]),
                    Section(_) => (4, &[Owner, Text]),
                    Hyperlink(..) => (5, &[Owner]),
                };
                kinds[kind] = true;
                assert!(expected_index.insert(expected_generation, ordinal).is_none());
                let expected = scopes.iter().map(|scope| {
                    let row = (expected_generation, *scope);
                    expected_generation += 1;
                    row
                }).collect::<Vec<_>>();
                let actual = owner.scope_states().map(|state| (state.generation(), state.scope())).collect::<Vec<_>>();
                assert_eq!(actual, expected);
                expected_scopes.extend(expected);
            }
            if mixed {
                assert!(kinds.into_iter().all(|present| present));
                assert!(document.owners.iter().any(|owner| {
                    matches!(&owner.location, Paragraph(route) if route.story().kind() == rdocx::StoryKind::Header)
                }));
                assert!(document.owners.iter().any(|owner| {
                    matches!(&owner.location, Cell { table, .. } if table.story().kind() == rdocx::StoryKind::TableCell || table.index_path().len() > 1)
                }));
            }
            assert_eq!(document.indexes.by_generation, expected_index);
            assert_eq!(document.revisions.current(), serial);
            let snapshot = document.snapshot_scope.as_ref().unwrap();
            assert_eq!((snapshot.generation(), snapshot.scope()), (expected_generation, Text));
            let removal = document.removal_scope.as_ref().unwrap();
            assert_eq!((removal.generation(), removal.scope()), (expected_generation + 1, Document));
            let expected_reindex = WordOwnerIndexes::prepare(&document.owners, projections)?;
            assert_eq!(document.indexes.by_route, expected_reindex.by_route);
            assert_eq!(document.indexes.direct_body_paragraphs, expected_reindex.direct_body_paragraphs);
            assert_eq!(document.indexes.body_paragraphs, expected_reindex.body_paragraphs);
            assert_eq!(document.indexes.body_tables, expected_reindex.body_tables);
            assert_eq!(document.indexes.cell_paragraphs, expected_reindex.cell_paragraphs);
            assert_eq!(document.indexes.paragraphs_by_parent, expected_reindex.paragraphs_by_parent);
            assert_eq!(document.indexes.tables_by_parent, expected_reindex.tables_by_parent);
            assert_eq!(document.indexes.cells_by_parent, expected_reindex.cells_by_parent);
            assert_eq!(document.indexes.runs_by_parent, expected_reindex.runs_by_parent);
            document.ensure_word_authority(py)?;
            assert_eq!(document.indexes.by_generation, expected_index);
            assert_eq!(document.inner.to_bytes().unwrap(), bytes);
            assert_eq!(document.owners.iter().flat_map(WordOwner::scope_states).map(|state| (state.generation(), state.scope())).collect::<Vec<_>>(), expected_scopes);
            let mut companion = PyDocument::from_document(rdocx::Document::from_bytes(&input).unwrap(), py)?;
            companion.ensure_word_authority(py)?;
            let paragraph = rdocx::Document::detached_text_paragraph("new first");
            let direct = if let Some(facts) = companion.inner.direct_body_paragraph_facts(&paragraph).unwrap() {
                companion.plan_body_splice(py, BodySplice {
                    slot: 0,
                    removed: 0,
                    inserted: Some(SplicedBodyItem::Paragraph(facts.0, facts.1)),
                })?.is_some()
            } else {
                false
            };
            if !mixed && !body.is_empty() {
                assert!(direct, "one ordinary active insert must reach the splice planner");
            }
            let native = Py::new(py, document)?;
            let result = PyDocument::insert_paragraph(native.clone_ref(py), py, 0, "new first", None)?;
            assert_eq!(result.bind(py).getattr("text")?.extract::<String>()?, "new first");
            let mut document = native.borrow_mut(py);
            assert_eq!(document.revisions.current(), serial + 1);
            let next = document.owners.iter().filter(|owner| owner.owner.generation() > expected_generation + 1).map(|owner| owner.owner.generation()).min().unwrap();
            // Conservative publication reserves the next document epoch,
            // every old owner scope and the old snapshot before first birth.
            assert_eq!(next, expected_generation + expected_scopes.len() as u64 + 4);
            for (ordinal, owner) in document.owners.iter().enumerate() {
                assert_eq!(document.indexes.by_generation.get(&owner.owner.generation()), Some(&ordinal));
            }
            assert_eq!(document.indexes.by_generation.len(), document.owners.len());
            let reopen = rdocx::Document::from_bytes(&document.inner.to_bytes().unwrap()).unwrap();
            assert_eq!(reopen.paragraphs()[0].text(), "new first");
        }
        Ok(())
    }).unwrap();
}

#[test]
fn fx285_cold_splice_early_exits_preserve_opening_authority_contract() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        const INDEX: usize = 1_000_000;
        let mut native = rdocx::Document::new();
        native.add_paragraph("ordinary before");
        let input = native.to_bytes().unwrap();
        let mut unchanged = rdocx::Document::from_bytes(&input).unwrap();
        let bytes = unchanged.to_bytes().unwrap();
        let make = || PyDocument::from_document(rdocx::Document::from_bytes(&input).unwrap(), py);
        let insert = Py::new(py, make()?)?;
        let error =
            PyDocument::insert_paragraph(insert.clone_ref(py), py, INDEX, "unreachable", None)
                .unwrap_err();
        assert!(error.is_instance_of::<PyIndexError>(py));
        assert_eq!(
            error.value(py).str()?.extract::<String>()?,
            "content index out of range"
        );
        {
            let mut untouched = insert.borrow_mut(py);
            assert!(untouched.snapshot_scope.is_none());
            assert!(untouched.removal_scope.is_none());
            assert!(untouched.pieces.is_none());
            assert!(untouched.owners.is_empty());
            assert!(untouched.indexes.by_generation.is_empty());
            assert_eq!(untouched.revisions.current(), 0);
            assert_eq!(untouched.inner.to_bytes().unwrap(), bytes);
        }
        let mut held_receiver = make()?;
        let epoch = held_receiver.revisions.current_document_scope();
        let error = held_receiver.ensure_word_authority(py).unwrap_err();
        assert!(error.is_instance_of::<PyValueError>(py));
        assert_eq!(
            error.value(py).str()?.extract::<String>()?,
            "initial owner inventory was already initialized"
        );
        assert!(held_receiver.snapshot_scope.is_none());
        assert!(held_receiver.removal_scope.is_none());
        assert!(held_receiver.pieces.is_none());
        assert!(held_receiver.pending_pieces.is_none());
        assert!(held_receiver.owners.is_empty());
        assert!(held_receiver.indexes.by_generation.is_empty());
        assert_eq!(held_receiver.revisions.current(), 0);
        assert!(
            held_receiver
                .revisions
                .current_document_scope()
                .same_state(&epoch)
        );
        assert_eq!(held_receiver.inner.to_bytes().unwrap(), bytes);
        drop(epoch);
        held_receiver.ensure_word_authority(py)?;

        let mut remove = make()?;
        let mut explicit = make()?;
        assert!(!remove.remove_content(py, INDEX)?);
        explicit.ensure_word_authority(py)?;
        assert_eq!(remove.indexes.by_generation, explicit.indexes.by_generation);
        assert_eq!(
            held_receiver.indexes.by_generation,
            explicit.indexes.by_generation
        );
        let generation = |state: Option<&RevisionState>| state.map(RevisionState::generation);
        assert_eq!(
            generation(remove.snapshot_scope.as_ref()),
            generation(explicit.snapshot_scope.as_ref())
        );
        assert_eq!(
            generation(remove.removal_scope.as_ref()),
            generation(explicit.removal_scope.as_ref())
        );
        assert_eq!(
            generation(held_receiver.snapshot_scope.as_ref()),
            generation(explicit.snapshot_scope.as_ref())
        );
        assert_eq!(
            generation(held_receiver.removal_scope.as_ref()),
            generation(explicit.removal_scope.as_ref())
        );
        assert!(remove.pieces.is_some());
        assert_eq!(remove.revisions.current(), 0);
        assert_eq!(remove.inner.to_bytes().unwrap(), bytes);
        assert!(!remove.remove_content(py, INDEX)?);
        assert_eq!(remove.indexes.by_generation, explicit.indexes.by_generation);
        assert_eq!(remove.inner.to_bytes().unwrap(), bytes);
        Ok(())
    })
    .unwrap();
}
#[test]
fn fx268_cold_splice_plan_state_after_ensure_and_handle_capture() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for count in [250, 1000] {
            for capture in [false, true] {
                let mut seed = rdocx::Document::new();
                seed.add_paragraph("first");
                let scope = PyDict::new(py);
                scope.set_item("seed", PyBytes::new(py, &seed.to_bytes().unwrap()))?;
                let rpr = r#"<w:rPr><w:rFonts w:ascii="Arial" w:cs="Arial" w:eastAsia="Arial" w:hAnsi="Arial"/><w:b w:val="0"/><w:i w:val="0"/><w:smallCaps w:val="0"/><w:strike w:val="0"/><w:color w:val="000000"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:u w:val="none"/><w:shd w:fill="auto" w:val="clear"/><w:vertAlign w:val="baseline"/><w:rtl w:val="0"/></w:rPr>"#;
                let body = (0..count).map(|i| format!("<w:p>{}</w:p>", (0..6).map(|k| format!("<w:r>{rpr}<w:t xml:space='preserve'>run {k} of paragraph {i} </w:t></w:r>")).collect::<String>())).collect::<String>();
                scope.set_item("body", body)?;
                py.run(c"import io,zipfile\nsource=zipfile.ZipFile(io.BytesIO(seed))\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:\n    for name in source.namelist():\n        data=source.read(name)\n        if name=='word/document.xml': data=data.replace(b'<w:sectPr',body.encode()+b'<w:sectPr',1)\n        archive.writestr(name,data)\nresult=output.getvalue()", Some(&scope), Some(&scope))?;
                let bytes=scope.get_item("result")?.unwrap().extract::<Vec<u8>>()?;
                let native=rdocx::Document::from_bytes(&bytes).unwrap();
                let document=Py::new(py,PyDocument::from_document(native,py)?)?;
                document.borrow_mut(py).ensure_word_authority(py)?;
                word_transaction_work(); word_transaction_outputs(); word_piece_work(); word_splice_work();
                if capture { let _held=document.bind(py).getattr("paragraphs")?.get_item(20)?; }
                let capture_work=word_transaction_work();
                let capture_outputs=word_transaction_outputs();
                for remove in [false,true] {
                    let mut borrowed=document.borrow_mut(py);
                    let inserted=if remove {None} else {
                        let paragraph=rdocx::Document::detached_text_paragraph("inserted");
                        let facts=borrowed.inner.direct_body_paragraph_facts(&paragraph).unwrap().unwrap();
                        Some(SplicedBodyItem::Paragraph(facts.0,facts.1))
                    };
                    let plan=borrowed.plan_body_splice(py,BodySplice{slot:10,removed:usize::from(remove),inserted})?;
                    let is_some=plan.is_some();
                    if let Some(plan)=plan { let _prepared=borrowed.prepare_body_splice(plan,"diagnostic",&WordPublication::Conservative)?; }
                    eprintln!("COLD_SPLICE_DIAGNOSTIC count={count} capture={capture} remove={remove} prepared={is_some} capture_work={capture_work:?} capture_outputs={capture_outputs:?} plan_work={:?} plan_outputs={:?} piece_work={} splice_work={:?}",word_transaction_work(),word_transaction_outputs(),word_piece_work(),word_splice_work());
                }
            }
        }
        Ok(())
    }).unwrap();
}

#[test]
fn fx268_opened_rich_batch_preserves_owners_without_fragment_writers() {
    Python::initialize();
    Python::attach(|py| {
        let rpr = r#"<w:rPr><w:rFonts w:ascii="Arial" w:cs="Arial" w:eastAsia="Arial" w:hAnsi="Arial"/><w:b w:val="0"/><w:i w:val="0"/><w:smallCaps w:val="0"/><w:strike w:val="0"/><w:color w:val="000000"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:u w:val="none"/><w:shd w:fill="auto" w:val="clear"/><w:vertAlign w:val="baseline"/><w:rtl w:val="0"/></w:rPr>"#;
        let body = (0..3).map(|i| format!("<w:p>{}</w:p>", (0..6).map(|k| format!("<w:r>{rpr}<w:t xml:space='preserve'>run {k} of paragraph {i} </w:t></w:r>")).collect::<String>())).collect::<String>();
        let native = fx283_native_xml(py, &body);
        let expected = word_owner_locations(&native, None).unwrap();
        let batch = native
            .opened_plain_body_paragraph_facts()
            .unwrap()
            .expect("actual rich407 parsed formatting is eligible");
        assert_eq!(batch.len(), 3);
        for (block, facts) in native.body_children().iter().zip(&batch) {
            let rdocx_oxml::BodyContent::Paragraph(paragraph) = block.as_ref() else {
                unreachable!()
            };
            assert_eq!(
                native
                    .direct_body_paragraph_facts(paragraph)
                    .unwrap()
                    .as_ref(),
                Some(facts)
            );
        }
        let (pieces, _) = WordPieces::default().assemble(&native);
        WORD_OPENED_BATCH_CALLS.store(0, std::sync::atomic::Ordering::Relaxed);
        let _ = pieces.assemble(&native);
        assert_eq!(
            WORD_OPENED_BATCH_CALLS.load(std::sync::atomic::Ordering::Relaxed),
            0,
            "warm pieces never run a whole-opening batch proof"
        );
        let mut document = PyDocument::from_document(native, py).unwrap();
        rdocx::take_direct_fragment_bytes();
        document.ensure_word_authority(py).unwrap();
        let bytes = rdocx::take_direct_fragment_bytes();
        assert_eq!(document.owners.len(), expected.len());
        for (owner, expected) in document.owners.iter().zip(expected) {
            let actual = WordOwnerAddress {
                location: owner.location.clone(),
                parent: owner.parent,
                body_slot: owner.body_slot,
                projection_ordinal: owner.projection_ordinal,
                read_facts: owner.read_facts.clone(),
            };
            assert_eq!(
                body_unfingerprinted_address(&actual),
                body_unfingerprinted_address(&expected)
            );
        }
        assert_eq!(
            bytes, 0,
            "cold opening must not invoke per-paragraph fragment writers"
        );
    });
}

#[test]
fn fx268_opened_batch_optional_grammar_retains_full_fallback() {
    Python::initialize();
    Python::attach(|py| {
        for (content, eligible) in [
            ("", true),
            ("<w:p/>", true),
            ("<w:p><w:r/></w:p>", false),
            ("<w:p><w:r></w:r></w:p>", true),
            ("<w:p><w:r><w:t></w:t></w:r></w:p>", true),
            (
                "<w:p><w:r><w:t/></w:r></w:p><w:p><w:r><w:t/></w:r></w:p>",
                false,
            ),
            (
                "<w:p><w:r><w:t>same</w:t></w:r></w:p><w:p><w:r><w:t>same</w:t></w:r></w:p>",
                true,
            ),
            (
                "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>ppr</w:t></w:r></w:p>",
                false,
            ),
            (
                "<w:p><w:r><w:rPr><w:lang w:val='en'/></w:rPr><w:t>extra modeled</w:t></w:r></w:p>",
                false,
            ),
            (
                "<w:p><w:r><w:rPr><w:rFonts xmlns:x='urn:producer' x:tag='kept' w:ascii='Arial'/></w:rPr><w:t>attribute</w:t></w:r></w:p>",
                false,
            ),
            (
                "<w:p><w:r><w:rPr><w:shd xmlns:x='urn:producer' x:tag='kept' w:val='clear'/></w:rPr><w:t>shading</w:t></w:r></w:p>",
                false,
            ),
            (
                "<w:p xmlns:x='urn:producer' x:tag='kept'><w:r><w:t>root</w:t></w:r></w:p>",
                false,
            ),
            (
                "<q:p xmlns:q='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:w='urn:foreign'><q:r><q:t>alias</q:t></q:r></q:p>",
                true,
            ),
            (
                "<q:p xmlns:q='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:w='urn:foreign' w:producer='kept'><q:r><q:t>retained</q:t></q:r></q:p>",
                false,
            ),
            ("<w:p><w:r><w:t>nonascii é</w:t></w:r></w:p>", false),
            ("<w:p><w:r><w:t>punctuation.</w:t></w:r></w:p>", false),
            ("<w:p><w:r><w:tab/></w:r></w:p>", false),
            (
                "<w:p><w:r><w:fldSimple w:instr='PAGE'><w:r><w:t>1</w:t></w:r></w:fldSimple></w:r></w:p>",
                false,
            ),
            (
                "<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>control</w:t></w:r></w:p></w:sdtContent></w:sdt>",
                false,
            ),
            (
                "<w:p><w:ins w:id='9' w:author='Old'><w:r><w:t>revision</w:t></w:r></w:ins></w:p>",
                false,
            ),
        ] {
            let native = fx283_native_xml(py, content);
            assert_eq!(
                native
                    .opened_plain_body_paragraph_facts()
                    .unwrap()
                    .is_some(),
                eligible,
                "{content}"
            );
            let expected = word_owner_locations(&native, None).unwrap();
            let (_, actual, _) = {
                let (owners, projections, pieces) = validate_word_facts(&native, py).unwrap();
                (projections, owners, pieces)
            };
            assert_eq!(
                actual
                    .iter()
                    .map(body_unfingerprinted_address)
                    .collect::<Vec<_>>(),
                expected
                    .iter()
                    .map(body_unfingerprinted_address)
                    .collect::<Vec<_>>(),
                "{content}"
            );
        }
        let mut native = fx283_native_xml(py, "<w:p><w:r><w:t>opened</w:t></w:r></w:p>");
        native.add_paragraph("changed");
        assert!(
            native
                .opened_plain_body_paragraph_facts()
                .unwrap()
                .is_none()
        );
        let expected = word_owner_locations(&native, None).unwrap();
        let actual = validate_word_facts(&native, py).unwrap().0;
        assert_eq!(
            actual
                .iter()
                .map(body_unfingerprinted_address)
                .collect::<Vec<_>>(),
            expected
                .iter()
                .map(body_unfingerprinted_address)
                .collect::<Vec<_>>()
        );
        assert!(
            rdocx::Document::new()
                .opened_plain_body_paragraph_facts()
                .unwrap()
                .is_none(),
            "an authored document has no actual opening proof"
        );
        native.add_paragraph("invalid\0text");
        assert!(
            native
                .opened_plain_body_paragraph_facts()
                .unwrap()
                .is_none()
        );
        let expected = word_owner_locations(&native, None);
        let actual = validate_word_facts(&native, py).map(|facts| facts.0);
        match (expected, actual) {
            (Ok(expected), Ok(actual)) => assert_eq!(
                actual
                    .iter()
                    .map(body_unfingerprinted_address)
                    .collect::<Vec<_>>(),
                expected
                    .iter()
                    .map(body_unfingerprinted_address)
                    .collect::<Vec<_>>()
            ),
            (Err(expected), Err(actual)) => assert_eq!(actual.to_string(), expected.to_string()),
            _ => panic!("full reader and fallback must retain the same caller-text outcome"),
        }
    });
}

#[test]
fn fx283_plain_piece_facts_match_full_owner_source() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for content in [
            "<w:p><w:r><w:t>plain</w:t></w:r></w:p>",
            "<w:p><w:r><w:rPr><w:rFonts w:ascii='Arial'/><w:b w:val='0'/><w:color w:val='000000'/><w:sz w:val='20'/></w:rPr><w:t xml:space='preserve'>rich </w:t></w:r></w:p>",
            "<q:p xmlns:q='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:w='urn:opaque'><q:r><q:rPr><q:b/></q:rPr><q:t>alias</q:t></q:r></q:p>",
            "<w:p><w:pPr><w:keepNext/><x:opaque xmlns:x='urn:producer'/></w:pPr><w:r><w:t>property raw</w:t></w:r></w:p>",
            "<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>control fallback</w:t></w:r></w:p></w:sdtContent></w:sdt>",
        ] {
            let document = fx283_native_xml(py, content);
            for block in document.body_children() {
                let original = document.body_item_owners(block).unwrap();
                let relationships = link_relationships(&original.links);
                let expected = word_owner_facts(
                    (original.snapshots, original.cells, original.paragraphs, original.links),
                    |snapshot| word_table_facts(snapshot.xml()),
                ).unwrap().unwrap();
                let actual = word_block_owners(&document, block).unwrap().unwrap();
                assert_eq!(actual.relationships, relationships);
                assert_eq!(actual.cell_stories, original.cell_stories);
                assert_eq!(actual.text_boxes, original.text_boxes);
                assert_eq!(actual.paragraphs, original.paragraph_routes);
                assert_eq!(actual.tables, original.tables);
                assert_eq!(actual.cell_paragraphs, original.cell_paragraphs);
                assert_eq!(actual.holds_field, original.holds_field);
                let addresses = |facts| word_piece_owner_addresses(facts, document.section_count())
                    .iter().map(body_unfingerprinted_address).collect::<Vec<_>>();
                assert_eq!(addresses(actual.facts), addresses(expected), "{content}");
            }
        }
        let document = fx283_native_xml(py, "<w:p><w:r><w:t>selected</w:t></w:r></w:p>");
        rdocx::take_direct_fragment_bytes();
        assert!(word_block_owners(&document, &document.body_children()[0]).unwrap().is_some());
        assert!(rdocx::take_direct_fragment_bytes() > 0, "existing checked direct-fragment producer was selected");
        // Caller-assembled invalid text is compared with the full actual source
        // route, rather than using model shape as a successful writer proof.
        let mut paragraph = rdocx_oxml::CT_P::new();
        paragraph.add_run("invalid\0text");
        let block = rdocx_oxml::BodyContent::Paragraph(Box::new(paragraph));
        let original = document.body_item_owners(&block).map(|_| ());
        let actual = word_block_owners(&document, &block).map(|_| ());
        assert_eq!(actual.err().map(|error| error.to_string()), original.err().map(|error| error.to_string()));
        Ok(())
    }).unwrap();
}

#[test]
fn fx283_open_retains_missing_link_error_and_unbound_link_removal_activates() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for content in [
            "<w:p><w:r><w:t>plain</w:t></w:r></w:p>",
            "<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl>",
            "<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:sdtContent></w:sdt>",
            "<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>",
            "<q:p xmlns:q='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:w='urn:opaque'><q:r><q:t>alias</q:t></q:r><w:producerOnly/></q:p>",
            "<w:p><w:hyperlink w:anchor='inside'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
            "<w:p><w:hyperlink r:id='missing'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
        ] {
            let native = fx283_native_xml(py, content);
            let legacy_error = validate_word_facts(&native, py)
                .err()
                .map(|error| error.to_string());
            let eager_error = PyDocument::from_document(native.clone_for_staging(), py)
                .err()
                .map(|error| error.to_string());
            assert_eq!(eager_error, legacy_error, "{content}");
        }
        for target in ["header1.xml", "Header1.xml"] {
            let native = fx268_piece_context_input(py, Some(target));
            let legacy_error = validate_word_facts(&native, py)
                .err()
                .map(|error| error.to_string());
            let eager_error = PyDocument::from_document(native.clone_for_staging(), py)
                .err()
                .map(|error| error.to_string());
            assert_eq!(eager_error, legacy_error, "target={target}");
        }
        // The native opener retains the related part. The binding must still
        // refuse its malformed selected paragraph before first activation.
        let mut header = fx268_piece_context_input(py, Some("header1.xml"));
        let scope = PyDict::new(py);
        scope.set_item("seed", PyBytes::new(py, &header.to_bytes().unwrap()))?;
        py.run(
            c"import io, zipfile\nsource=zipfile.ZipFile(io.BytesIO(seed))\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:\n    for name in source.namelist():\n        data=source.read(name)\n        if name=='word/header1.xml':\n            data=data.replace(b'<w:r>',b'<w:r><w:rPr><w:sz w:val=\"bad\"/></w:rPr>',1)\n        archive.writestr(name,data)\nresult=output.getvalue()",
            Some(&scope),
            Some(&scope),
        )?;
        let malformed = rdocx::Document::from_bytes(
            &scope.get_item("result")?.unwrap().extract::<Vec<u8>>()?,
        ).unwrap();
        let legacy_error = validate_word_facts(&malformed, py)
            .err()
            .map(|error| error.to_string());
        let eager_error = PyDocument::from_document(malformed, py)
            .err()
            .map(|error| error.to_string());
        assert!(legacy_error.is_some(), "malformed related paragraph must be selected");
        assert_eq!(eager_error, legacy_error);
        let native = fx283_native_xml(
            py,
            "<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        #[cfg(debug_assertions)]
        word_piece_work();
        let dormant = PyDocument::from_document(native, py)?;
        #[cfg(debug_assertions)]
        assert_eq!(word_piece_work(), 0);
        assert!(dormant.owners.is_empty());
        assert!(dormant.pieces.is_none());
        assert!(dormant.pending_pieces.is_none());
        assert!(dormant.snapshot_scope.is_none());
        let missing = fx283_native_xml(
            py,
            "<w:p><w:hyperlink r:id='missing'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
        );
        assert!(PyDocument::from_document(missing, py).is_err());
        let native = fx283_native_xml(
            py,
            "<w:p><w:hyperlink w:anchor='inside'><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>",
        );
        let mut document = PyDocument::from_document(native, py)?;
        assert!(document.owners.is_empty());
        let story = PyStory::new("body".into(), "/word/document.xml".into(), 0);
        let record = Py::new(
            py,
            PyHyperlink {
                story,
                index_path: vec![0],
                text: "link".into(),
                url: None,
                anchor: Some("inside".into()),
                relationship_id: None,
                position: None,
                owner: None,
            },
        )?;
        document.remove_hyperlink(py, record.borrow(py))?;
        assert_eq!(document.inner.paragraph(0).unwrap().text(), "link");
        assert!(document.inner.story_link_snapshots().unwrap().is_empty());
        assert!(document.snapshot_scope.is_some());
        assert_eq!(document.revisions.current(), 1);
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx283_property_validation_matches_fallback_and_preserves_other_edges() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_table(1, 1);
        let local = Py::new(
            py,
            PyDocument::from_document(native.clone_for_staging(), py)?,
        )?;
        let fallback = Py::new(py, PyDocument::from_document(native, py)?)?;
        for document in [&local, &fallback] {
            let cell = document
                .bind(py)
                .getattr("tables")?
                .get_item(0)?
                .call_method1("cell", (0, 0))?;
            if std::ptr::eq(document, &fallback) {
                document
                    .borrow_mut(py)
                    .pieces
                    .as_mut()
                    .unwrap()
                    .blocks
                    .clear();
            }
            for emu in [
                634i64,
                635,
                636,
                -634,
                -635,
                i64::from(i32::MAX) * 635 + 635,
                i64::from(i32::MIN) * 635 - 635,
            ] {
                cell.setattr("width", emu)?;
                let actual = document
                    .borrow(py)
                    .inner
                    .table(0)
                    .unwrap()
                    .cell(0, 0)
                    .unwrap()
                    .width()
                    .unwrap()
                    .to_emu();
                assert_eq!(actual, ((emu / 635) as i32 as i64) * 635);
            }
            let kwargs = PyDict::new(py);
            kwargs.set_item("size", 4)?;
            kwargs.set_item("color", "123456")?;
            cell.call_method("set_border", ("top", "single"), Some(&kwargs))?;
            cell.call_method("set_border", ("left", "double"), Some(&kwargs))?;
            let margins = PyDict::new(py);
            for (name, value) in [
                ("top", 635),
                ("right", 1270),
                ("bottom", 1905),
                ("left", 2540),
            ] {
                margins.set_item(name, value)?;
            }
            cell.call_method("set_margins", (), Some(&margins))?;
            let before = document.borrow_mut(py).inner.to_bytes().unwrap();
            assert!(cell.setattr("shading", "invalid").is_err());
            kwargs.set_item("size", 97)?;
            assert!(
                cell.call_method("set_border", ("top", "single"), Some(&kwargs))
                    .is_err()
            );
            margins.set_item("left", -635)?;
            assert!(cell.call_method("set_margins", (), Some(&margins)).is_err());
            assert_eq!(document.borrow_mut(py).inner.to_bytes().unwrap(), before);
            assert_eq!(document.borrow(py).revisions.current(), 0);
            cell.setattr("shading", "ABCDEF")?;
        }
        assert_eq!(
            local.borrow_mut(py).inner.to_bytes().unwrap(),
            fallback.borrow_mut(py).inner.to_bytes().unwrap()
        );
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx283_direct_image_publishers_and_serializers_leave_no_dormant_facts() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let scope = PyDict::new(py);
        py.run(c"import base64\npng=base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVQI12P4z8AAAAIAAeIhvDMAAAAASUVORK5CYII=')\nclass ShortStream:\n    def write(self, value): return 0\nstream=ShortStream()", Some(&scope), Some(&scope))?;
        let png = scope.get_item("png")?.unwrap().extract::<Vec<u8>>()?;
        for publisher in 0..3 {
            let mut native = rdocx::Document::new();
            native.add_picture(&png, "before.png", rdocx::Length::emu(1270), rdocx::Length::emu(1905));
            let picture = native.pictures().unwrap().remove(0);
            let relationship = picture.relationship_id;
            let mut document = PyDocument::from_document(native, py)?;
            assert!(document.replace_image(py, "missing", &png).is_err());
            match publisher {
                0 => document.replace_image(py, &relationship, &png)?,
                1 => {
                    let story = Py::new(py, PyStory::new("body".into(), "/word/document.xml".into(), 0))?;
                    document.replace_image_for_story(py, story.borrow(py), &relationship, &png)?;
                }
                _ => { assert_eq!(document.set_picture_sizes_for_relationship(py, &relationship, 2540, 3175)?, 1); }
            }
            assert!(document.owners.is_empty()); assert!(document.pieces.is_none());
            assert!(document.pending_pieces.is_none()); assert_eq!(document.revisions.current(), 0);
            let bytes = document.serialize(py)?.as_bytes().to_vec();
            assert!(document.save(&scope.get_item("stream")?.unwrap(), py).is_err());
            assert!(document.owners.is_empty()); assert!(document.pieces.is_none());
            let reopened = rdocx::Document::from_bytes(&bytes).unwrap();
            let expected = reopened.pictures().unwrap().remove(0);
            document.ensure_word_authority(py)?;
            assert_eq!(document.revisions.current(), 0);
            let actual = document.inner.pictures().unwrap().remove(0);
            assert_eq!((actual.width, actual.height, actual.bytes), (expected.width, expected.height, expected.bytes));
            assert_eq!(document.indexes.by_generation.len(), document.owners.len());
        }
        Ok(())
    }).unwrap();
}

#[test]
fn fx283_unbound_link_retarget_then_first_activation_reads_current_source() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let mut native = rdocx::Document::new();
        native.add_paragraph("before");
        let story = native
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == rdocx::StoryKind::Body)
            .unwrap();
        native
            .add_hyperlink_to_story(&story, "link", "https://before.example")
            .unwrap();
        let (location, info) = native.story_link_snapshots().unwrap().remove(0);
        let record = Py::new(
            py,
            PyHyperlink {
                story: PyStory::new("body".into(), "/word/document.xml".into(), 0),
                index_path: location.index_path().to_vec(),
                text: info.text,
                url: info.url,
                anchor: info.anchor,
                relationship_id: info.rel_id,
                position: None,
                owner: None,
            },
        )?;
        let mut document = PyDocument::from_document(native, py)?;
        document.set_hyperlink_url(py, record.borrow(py), "https://after.example")?;
        assert!(document.owners.is_empty());
        assert!(document.pieces.is_none());
        assert_eq!(document.revisions.current(), 0);
        let bytes = document.serialize(py)?.as_bytes().to_vec();
        let reopened = rdocx::Document::from_bytes(&bytes).unwrap();
        assert_eq!(
            reopened.story_link_snapshots().unwrap()[0].1.url.as_deref(),
            Some("https://after.example")
        );
        document.ensure_word_authority(py)?;
        assert_eq!(
            document.inner.story_link_snapshots().unwrap()[0]
                .1
                .url
                .as_deref(),
            Some("https://after.example")
        );
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx283_complete_table_membership_compares_native_inventory_and_projected_cells() {
    let document = rdocx::Document::new();
    let facts = |xml: &str| {
        let table = rdocx_oxml::table::CT_Tbl::from_xml_fragment_checked(xml.as_bytes()).unwrap();
        word_block_owners(&document, &rdocx_oxml::BodyContent::Table(Box::new(table)))
            .unwrap()
            .unwrap()
    };
    let namespace = rdocx_oxml::namespace::W_NS;
    let flat = facts(&format!(
        r#"<w:tbl xmlns:w="{namespace}"><w:tr><w:tc/><w:tc><w:p/></w:tc></w:tr></w:tbl>"#
    ));
    assert_eq!((flat.cell_stories, flat.facts.cells.len()), (2, 2));
    assert!(
        flat.local_table_membership,
        "empty direct physical cells remain eligible"
    );
    let mut duplicate = flat.facts.clone();
    duplicate.cells[1].3.set_owner_index(0);
    assert!(!duplicate.has_complete_table_membership(2));
    let mut coordinate = flat.facts.clone();
    coordinate.cells[1].2 = 0;
    assert!(!coordinate.has_complete_table_membership(2));
    for row in [false, true] {
        for before in [false, true] {
            for empty in [false, true] {
                let mut controlled = if empty {
                    "<w:tc/>".to_owned()
                } else {
                    "<w:tc><w:p><w:r><w:t>controlled</w:t></w:r></w:p></w:tc>".to_owned()
                };
                let mut clean = "<w:tc><w:p/></w:tc>".to_owned();
                if row {
                    controlled = format!("<w:tr>{controlled}</w:tr>");
                    clean = format!("<w:tr>{clean}</w:tr>");
                }
                controlled =
                    format!("<w:sdt><w:sdtPr/><w:sdtContent>{controlled}</w:sdtContent></w:sdt>");
                let mut content = if before {
                    format!("{controlled}{clean}")
                } else {
                    format!("{clean}{controlled}")
                };
                if !row {
                    content = format!("<w:tr>{content}</w:tr>");
                }
                let owners = facts(&format!(
                    r#"<w:tbl xmlns:w="{namespace}">{content}</w:tbl>"#
                ));
                assert_eq!((owners.cell_stories, owners.facts.cells.len()), (2, 1));
                assert_eq!(owners.facts.cells[0].3.owner_index(), usize::from(before));
                assert!(
                    !owners.local_table_membership,
                    "row={row}, before={before}, empty={empty}"
                );
            }
        }
    }
}

#[test]
fn fx268_picture_bridge_preserves_binding_publication_and_refusal() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let scope = PyDict::new(py);
        py.run(c"import base64\npng=base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVQI12P4z8AAAAIAAeIhvDMAAAAASUVORK5CYII=')", Some(&scope), Some(&scope))?;
        for (cell_target, text_edit) in [(false, false), (true, false), (true, true)] {
            let mut native = rdocx::Document::new();
            native.add_paragraph("body");
            native.add_table(1, 2).cell(0, 1).unwrap().set_text("selected");
            scope.set_item("seed", PyBytes::new(py, &native.to_bytes().unwrap()))?;
            py.run(c"import io,zipfile\nsource=zipfile.ZipFile(io.BytesIO(seed))\noutput=io.BytesIO()\nwith zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:\n    for name in source.namelist():\n        data=source.read(name)\n        if name=='word/document.xml' and b'xmlns:w14=' not in data.split(b'>',1)[0]: data=data.replace(b'<w:document ',b'<w:document xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ',1)\n        archive.writestr(name,data)\nresult=output.getvalue()", Some(&scope), Some(&scope))?;
            let bytes = scope.get_item("result")?.unwrap().extract::<Vec<u8>>()?;
            let native = rdocx::Document::from_bytes(&bytes).unwrap();
            let document = Py::new(py, PyDocument::from_document(native, py)?)?;
            let held = document.bind(py).getattr("paragraphs")?.get_item(0)?;
            let target = if cell_target {
                let cell = document.bind(py).getattr("tables")?.get_item(0)?.call_method1("cell", (0, 1))?;
                let run = cell.getattr("paragraphs")?.get_item(0)?.getattr("runs")?.get_item(0)?;
                run.setattr("bold", true)?;
                if text_edit { run.setattr("text", "current selected")?; }
                cell
            } else { document.bind(py).as_any().clone() };
            let before = document.borrow_mut(py).inner.to_bytes().unwrap();
            assert!(target.call_method1("add_picture", (PyBytes::new(py, b"invalid"),)).is_err());
            assert_eq!(document.borrow_mut(py).inner.to_bytes().unwrap(), before);
            assert_eq!(held.getattr("text")?.extract::<String>()?, "body");
            let legacy_story = {
                let native = &document.borrow(py).inner;
                if cell_target {
                    let slot = native.content_index_of_table(0).unwrap();
                    let table = native.direct_body_item_location(slot).unwrap().unwrap();
                    native.story_table_cell(&table, 0, 1).unwrap()
                } else {
                    native.stories().unwrap().into_iter()
                        .find(|story| story.kind() == rdocx::StoryKind::Body).unwrap()
                }
            };
            let image = scope.get_item("png")?.unwrap().extract::<Vec<u8>>()?;
            let (mut legacy, legacy_location, legacy_inventory) = document.borrow(py).inner
                .clone_for_staging()
                .insert_picture_to_story_with_options_and_inventory_owned(
                    &legacy_story, None, &image, "picture", None, None, None,
                ).unwrap();
            word_transaction_work(); word_transaction_outputs();
            target.call_method1("add_picture", (scope.get_item("png")?.unwrap(),))?;
            let actual_work = word_transaction_work();
            let actual_outputs = word_transaction_outputs();
            eprintln!("CELL_PICTURE_BINDING cell={cell_target} text_edit={text_edit} work={actual_work:?} outputs={actual_outputs:?}");
            assert!(held.getattr("text").is_err());
            let actual = document.borrow(py).inner.pictures().unwrap();
            assert_eq!(actual, legacy_inventory);
            assert_eq!(actual[0].location, legacy_location);
            assert_eq!(document.borrow_mut(py).inner.to_bytes().unwrap(), legacy.to_bytes().unwrap());
            assert_eq!(actual.len(), 1);
            let bytes = document.borrow_mut(py).inner.to_bytes().unwrap();
            let reopened = rdocx::Document::from_bytes(&bytes).unwrap();
            assert_eq!(actual, reopened.pictures().unwrap());
            if cell_target {
                assert_eq!(actual[0].location.story().kind(), rdocx::StoryKind::TableCell);
                assert_eq!(reopened.table(0).unwrap().cell(0, 1).unwrap().paragraphs().next().unwrap().text(), if text_edit { "current selected" } else { "selected" });
                assert!(reopened.part_xml("/word/document.xml").unwrap().contains("<w:b"));
            } else {
                assert_eq!(actual[0].location.story().kind(), rdocx::StoryKind::Body);
            }
            // Cell debug saves are already a byte fixed point. They skip the two
            // retained-main source-block writes required by the document's root order.
            assert_eq!(
                actual_outputs["ordinary.assembled_current_writer"][0],
                18,
                "actual initial ordinary output reduction after complete semantics: {actual_outputs:?}"
            );
            assert_eq!(actual_outputs["ordinary.normalized_opening_copy"][0], if cell_target { 5 } else { 7 });
            assert_eq!(actual_outputs["picture.normalized_opening_copy"][0], 1);
            assert_eq!(actual_outputs["picture.canonical_record_copy"][0], 1);
        }
        Ok(())
    }).unwrap();
}

#[test]
fn fx268_selector_binding_matches_legacy_current_and_fallback_contracts() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        for case in [
            "bound",
            "bold",
            "text",
            "header",
            "absent",
            "mismatch",
            "invalid",
            "constructed",
            "numeric_stale",
            "unknown_kind",
            "unknown_story",
            "nested",
            "foreign",
            "stale",
        ] {
            let mut results = Vec::new();
            for fast in [false, true] {
                let mut native = rdocx::Document::new();
                native.add_paragraph("alpha outside");
                native.add_paragraph("alpha selected");
                if case == "header" {
                    native.set_header("alpha header");
                }
                let document = Py::new(py, PyDocument::from_document(native, py)?)?;
                let snapshots = document.bind(py).getattr("story_items")?;
                let mut item = snapshots
                    .try_iter()?
                    .map(|item| -> PyResult<PyStoryItem> {
                        Ok(item?.extract::<PyRef<'_, PyStoryItem>>()?.clone())
                    })
                    .collect::<PyResult<Vec<_>>>()?
                    .into_iter()
                    .find(|item| {
                        item.kind == "paragraph"
                            && if case == "header" {
                                item.story.kind == "header"
                            } else {
                                item.story.kind == "body" && item.index_path == [1]
                            }
                    })
                    .unwrap();
                assert!(item.binding.is_some());
                assert_eq!(item.index_path.len(), 1);
                if matches!(case, "bold" | "text") {
                    let run = document
                        .bind(py)
                        .getattr("paragraphs")?
                        .get_item(1)?
                        .getattr("runs")?
                        .get_item(0)?;
                    if case == "bold" {
                        run.setattr("bold", true)?;
                    } else {
                        run.setattr("text", "current selected")?;
                    }
                }
                let foreign = if case == "foreign" {
                    Some(Py::new(
                        py,
                        PyDocument::from_document(rdocx::Document::new(), py)?,
                    )?)
                } else {
                    None
                };
                match case {
                    "constructed" | "numeric_stale" => {
                        item.binding = None;
                        item.story.binding = None;
                        item.document = None;
                        if case == "numeric_stale" {
                            item.revision += 1;
                        }
                    }
                    "unknown_kind" => item.kind = "unknown".to_owned(),
                    "unknown_story" => item.story.kind = "unknown".to_owned(),
                    "nested" => item.index_path.push(0),
                    "foreign" => {
                        let mut other = foreign.as_ref().unwrap().borrow_mut(py);
                        other.ensure_word_authority(py)?;
                        item.binding = Some(other.capture_snapshot(smallvec![])?);
                    }
                    "stale" => {
                        document
                            .bind(py)
                            .call_method1("add_paragraph", ("later",))?;
                    }
                    _ => {}
                }
                let held = document
                    .bind(py)
                    .getattr("paragraphs")?
                    .get_item(0)?
                    .getattr("runs")?
                    .get_item(0)?;
                let revision = document.borrow(py).revisions.current();
                let before = document.borrow_mut(py).inner.to_bytes().unwrap();
                let (old, new, expect) = match case {
                    "absent" => ("absent", "omega", Some(0)),
                    "mismatch" => ("alpha", "omega", Some(2)),
                    "invalid" | "foreign" | "stale" | "numeric_stale" => {
                        ("alpha", "bad\0text", None)
                    }
                    "text" => ("current", "omega", Some(1)),
                    _ => ("alpha", "omega", Some(1)),
                };
                let result = if fast {
                    document
                        .borrow_mut(py)
                        .replace_text_at(py, &item, old, new, expect)
                } else {
                    let location = document.borrow(py).native_location(py, &item);
                    match location {
                        Ok(location) => document.borrow_mut(py).scoped_replacement(
                            py,
                            "Document.replace_text_at",
                            |candidate| {
                                candidate.try_replace_text_at_owned(&location, old, new, expect)
                            },
                        ),
                        Err(error) => Err(error),
                    }
                };
                let outcome = match result {
                    Ok(count) => format!("count:{count}"),
                    Err(error) => format!("{}:{error}", error.get_type(py).name()?),
                };
                if matches!(case, "bound" | "bold" | "header" | "constructed") {
                    assert_eq!(
                        outcome, "count:1",
                        "actual successful current selector, {case}"
                    );
                }
                let saved = document.borrow_mut(py).inner.to_bytes().unwrap();
                if !outcome.starts_with("count:1") {
                    assert_eq!(saved, before, "{case}");
                    assert_eq!(document.borrow(py).revisions.current(), revision, "{case}");
                    assert_eq!(
                        held.getattr("text")?.extract::<String>()?,
                        "alpha outside",
                        "{case}"
                    );
                }
                if matches!(case, "foreign" | "stale" | "numeric_stale") {
                    assert!(
                        !outcome.starts_with("count:"),
                        "real refusal discriminator: {case}"
                    );
                }
                let reopened = rdocx::Document::from_bytes(&saved).unwrap();
                assert_eq!(reopened.paragraph(0).unwrap().text(), "alpha outside");
                results.push((outcome, saved));
            }
            eprintln!("selector_binding_case={case} actual={}", results[1].0);
            assert_eq!(
                results[0], results[1],
                "actual legacy versus selector binding, {case}"
            );
        }
        Ok(())
    })
    .unwrap();
}

/// Runs each probe statement against the shared scope and returns
/// `ok:<repr of value>` or `<exception class>:<message>` for each.
#[cfg(test)]
fn fx304_probe(
    py: Python<'_>,
    scope: &Bound<'_, PyDict>,
    probes: &[String],
) -> PyResult<Vec<String>> {
    scope.set_item("fx304_probes", probes.to_vec())?;
    py.run(
        c"fx304_results = []\nfor fx304_probe in fx304_probes:\n    fx304_scope = dict(globals())\n    fx304_scope.pop('value', None)\n    try:\n        exec(fx304_probe, fx304_scope)\n        fx304_results.append('ok:' + repr(fx304_scope.get('value'))[:120])\n    except BaseException as error:\n        fx304_results.append(type(error).__name__ + ':' + str(error))",
        Some(scope),
        Some(scope),
    )?;
    scope.get_item("fx304_results")?.unwrap().extract()
}

/// The interpreter loaded in this process, refused unless it is a
/// GIL-enabled CPython 3.12 matching the frozen build identity named by
/// `FX304_FROZEN_IDENTITY`: version, prefix, the dladdr-resolved loaded
/// library and its hash, and the effective PyO3 link library and version.
#[cfg(test)]
fn fx304_admit_interpreter(py: Python<'_>) -> PyResult<String> {
    let scope = PyDict::new(py);
    scope.set_item("frozen_path", std::env::var("FX304_FROZEN_IDENTITY").ok())?;
    py.run(
        cr#"import ctypes, hashlib, json, os, sys, sysconfig
gil = sysconfig.get_config_var('Py_GIL_DISABLED')
query = getattr(sys, '_is_gil_enabled', None)
class Info(ctypes.Structure):
    _fields_ = [('fname', ctypes.c_char_p), ('fbase', ctypes.c_void_p), ('sname', ctypes.c_char_p), ('saddr', ctypes.c_void_p)]
info = Info()
found = ctypes.CDLL(None).dladdr(ctypes.cast(ctypes.pythonapi.Py_IsInitialized, ctypes.c_void_p), ctypes.byref(info))
library = os.path.realpath(info.fname.decode()) if found else None
with open(library, 'rb') as handle:
    digest = hashlib.sha256(handle.read()).hexdigest()
actual = {'implementation': sys.implementation.name, 'version': sys.version, 'base_prefix': sys.base_prefix, 'gil_disabled': gil, 'gil_query': query() if query else None, 'library': library, 'library_sha256': digest}
mismatch = []
if frozen_path is None:
    mismatch.append('FX304_FROZEN_IDENTITY unset')
else:
    with open(frozen_path) as handle:
        frozen = json.load(handle)
    mismatch += [key for key, value in sorted(frozen['runtime'].items()) if actual.get(key) != value]
    pyo3 = frozen['pyo3']
    if os.path.realpath(os.path.join(pyo3['lib_dir'], 'lib' + pyo3['lib_name'] + '.dylib')) != library:
        mismatch.append('pyo3 link library')
    if pyo3['version'] != '%d.%d' % sys.version_info[:2]:
        mismatch.append('pyo3 version')
admitted = not mismatch and actual['implementation'] == 'cpython' and sys.version_info[:2] == (3, 12) and gil in (None, 0) and (query is None or query())
identity = json.dumps({'actual': actual, 'mismatch': mismatch}, sort_keys=True)"#,
        Some(&scope),
        Some(&scope),
    )?;
    let identity: String = scope.get_item("identity")?.unwrap().extract()?;
    assert!(
        scope.get_item("admitted")?.unwrap().extract::<bool>()?,
        "interpreter admission refused: {identity}"
    );
    Ok(identity)
}

/// One worker observation of one armed native stage: the phase when the
/// worker requested attachment, before and after its Python work, and the
/// outcome of that work.
#[cfg(test)]
type Fx304Record = ((u64, u8), (u64, u8), (u64, u8), String);

/// Arms `tag` once, runs `operation` with a worker thread that requests
/// attachment once the stage is inside, and returns the operation result,
/// the final phase and the worker record. Asserts nothing.
#[cfg(test)]
fn fx304_observe<T>(
    py: Python<'_>,
    tag: &'static str,
    held: Option<Py<PyAny>>,
    held_probe: &str,
    operation: impl FnOnce(Python<'_>) -> PyResult<T>,
) -> PyResult<(PyResult<T>, (u64, u8), Fx304Record)> {
    use std::sync::Arc;
    use std::sync::atomic::{AtomicBool, Ordering};
    let identity = fx304_admit_interpreter(py)?;
    let probe = std::ffi::CString::new(format!(
        "fx304_total = sum(range(5000))\ntry:\n    {held_probe}\n    fx304_outcome = 'ok:' + repr(value)[:80]\nexcept BaseException as error:\n    fx304_outcome = type(error).__name__ + ':' + str(error)"
    ))
    .unwrap();
    let invocation = fx304_native_state().0 + 1;
    let ready = Arc::new(AtomicBool::new(false));
    let worker_ready = Arc::clone(&ready);
    let worker = std::thread::spawn(move || -> Fx304Record {
        worker_ready.store(true, Ordering::SeqCst);
        let deadline = std::time::Instant::now() + std::time::Duration::from_secs(120);
        let requested = loop {
            let state = fx304_native_state();
            if state.0 == invocation && state.1 >= 2 {
                break state;
            }
            if std::time::Instant::now() > deadline {
                return (
                    state,
                    state,
                    state,
                    "missed: no armed native entry".to_owned(),
                );
            }
            std::hint::spin_loop();
        };
        Python::attach(|py| {
            let before = fx304_native_state();
            let scope = PyDict::new(py);
            if let Some(held) = &held {
                scope.set_item("held", held.bind(py)).unwrap();
            }
            let outcome = match py.run(&probe, Some(&scope), Some(&scope)) {
                Ok(()) => scope
                    .get_item("fx304_outcome")
                    .unwrap()
                    .unwrap()
                    .extract::<String>()
                    .unwrap(),
                Err(error) => format!("probe failed: {error}"),
            };
            let after = fx304_native_state();
            (requested, before, after, outcome)
        })
    });
    while !ready.load(Ordering::SeqCst) {
        std::hint::spin_loop();
    }
    *FX304_NATIVE.lock().unwrap() = (tag, invocation, 1);
    let result = operation(py);
    let final_state = {
        let mut state = FX304_NATIVE.lock().unwrap();
        if state.2 == 2 {
            state.2 = 4;
        }
        (state.1, state.2)
    };
    let record = py.detach(|| worker.join()).expect("fx304 worker panicked");
    FX304_NATIVE.lock().unwrap().0 = "";
    eprintln!(
        "FX304_RECORD tag={tag} invocation={invocation} interpreter=[{identity}] result_ok={} final={final_state:?} requested={:?} before={:?} after={:?} outcome={:?}",
        result.is_ok(),
        record.0,
        record.1,
        record.2,
        record.3
    );
    Ok((result, final_state, record))
}

/// The progress verdict: exactly one entry and exit of the armed stage, a
/// worker request inside it and completed Python work wholly inside it.
#[cfg(test)]
fn fx304_assert_progress(final_state: (u64, u8), record: &Fx304Record) {
    let invocation = final_state.0;
    assert_eq!(final_state.1, 3, "one native entry and exit");
    assert_eq!(
        record.0,
        (invocation, 2),
        "worker request inside the native interval"
    );
    assert_eq!(
        (record.1, record.2),
        ((invocation, 2), (invocation, 2)),
        "completed Python work inside the native interval, outcome {:?}",
        record.3
    );
}

#[cfg(test)]
fn fx304_large_word_package(paragraphs: usize) -> Vec<u8> {
    let mut native = rdocx::Document::new();
    for index in 0..paragraphs {
        native.add_paragraph(&format!(
            "Paragraph {index} carries enough ordinary text to make parsing real work."
        ));
    }
    native.to_bytes().unwrap()
}

#[cfg(test)]
const FX304_WORD_PARAGRAPHS: usize = 20_000;

/// Held Word children reach the document root through checked borrows: a
/// live root guard refuses them with RuntimeError, compatible shared reads
/// succeed, conditional and no-access branches keep their behaviour, and
/// releasing the guard leaves every held, fresh and saved value unchanged.
#[test]
fn fx304_word_root_guard_controls() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let document = Py::new(py, PyDocument::from_document(rdocx::Document::new(), py)?)?;
        let scope = PyDict::new(py);
        scope.set_item("doc", document.bind(py))?;
        py.run(
            c"p = doc.add_paragraph('alpha')\ndoc.add_paragraph('beta')\ndoc.add_paragraph('gamma')\ntable = doc.add_table(2, 2)\ntable.cell(0, 0).text = 'cell'\ndoc.add_table(1, 1).cell(0, 0).text = 'second'\ndoc.core_properties.author = 'Author'\ndoc.core_properties.title = 'Title'\ndoc.custom_properties['k'] = 'v'\ndoc.settings.track_revisions = True\nparas = doc.paragraphs\ntexts = [paragraph.text for paragraph in paras]\nit = iter(paras)\nfirst = next(it).text\ntables = doc.tables\ntit = iter(tables)\nfirst_table = next(tit).cell(0, 0).text\nt = tables[0]\ncell = t.cell(0, 0)\ncore = doc.core_properties\napp = doc.app_properties\ncustom = doc.custom_properties\nsettings = doc.settings\nbefore = doc.to_bytes()",
            Some(&scope),
            Some(&scope),
        )?;
        let app = [
            "company", "manager", "template", "application", "application_version",
            "presentation_format", "pages", "words", "characters", "characters_with_spaces",
            "lines", "paragraphs", "slides", "notes", "total_time", "hidden_slides",
            "multimedia_clips", "scale_crop", "links_up_to_date", "shared_document",
            "hyperlinks_changed",
        ];
        let core = [
            "author", "category", "comments", "content_status", "identifier", "keywords",
            "language", "last_modified_by", "revision", "subject", "title", "version",
        ];
        let mut reads: Vec<String> = [
            "value = p.text",
            "value = len(paras)",
            "value = paras[1].text",
            "value = len(tables)",
            "value = cell.text",
            "value = len(cell.tables)",
            "value = cell.paragraphs[0].text",
            "value = settings.track_revisions",
            "value = settings.odd_and_even_pages_header_footer",
            "value = len(custom)",
            "value = custom.get('k').value",
            "value = custom.get('missing')",
            "value = 'k' in custom",
            "value = custom['k'].value",
            "value = core.created",
        ]
        .into_iter()
        .map(str::to_owned)
        .collect();
        reads.extend(app.iter().map(|name| format!("value = app.{name}")));
        reads.extend(core.iter().map(|name| format!("value = core.{name}")));
        let premise = fx304_probe(py, &scope, &reads)?;
        assert!(premise.iter().all(|value| value.starts_with("ok:")), "{premise:?}");
        assert_eq!(premise[0], "ok:'alpha'");
        assert_eq!(premise[13], "ok:'v'");
        let controls = ["value = '' in custom".to_owned(), "value = doc.word_count()".to_owned()];
        let mut exclusive_probes = reads.clone();
        exclusive_probes.push("value = next(it).text".to_owned());
        exclusive_probes.push("value = next(tit).cell(0, 0).text".to_owned());
        exclusive_probes.extend(controls.iter().cloned());
        let exclusive = {
            let _root = document.try_borrow_mut(py)?;
            fx304_probe(py, &scope, &exclusive_probes)?
        };
        eprintln!("fx304_word_exclusive={exclusive:?}");
        let after_next = fx304_probe(
            py,
            &scope,
            &[
                "value = next(it).text".to_owned(),
                "value = (first_table, next(tit).cell(0, 0).text)".to_owned(),
            ],
        )?;
        let writes: Vec<String> = [
            "p.text = 'changed'",
            "core.author = 'Changed'",
            "custom['k'] = 'w'",
            "settings.track_revisions = False",
            "doc.default_font_size = None",
        ]
        .into_iter()
        .map(str::to_owned)
        .collect();
        let (shared_reads, shared_writes) = {
            let _root = document.try_borrow(py)?;
            (fx304_probe(py, &scope, &reads)?, fx304_probe(py, &scope, &writes)?)
        };
        eprintln!("fx304_word_shared_writes={shared_writes:?}");
        let post = fx304_probe(py, &scope, &reads)?;
        let unchanged = fx304_probe(
            py,
            &scope,
            &["value = doc.to_bytes() == before and [x.text for x in type(doc).from_bytes(before).paragraphs] == texts".to_owned()],
        )?;
        assert_eq!(shared_reads, premise, "compatible shared reads");
        assert_eq!(post, premise, "held state after the guards");
        assert_eq!(unchanged, ["ok:True"], "saved and reopened state");
        assert_eq!(
            after_next,
            [premise[2].clone(), "ok:('cell', 'second')".to_owned()],
            "count refusal keeps both iterator indexes"
        );
        assert_eq!(exclusive[exclusive_probes.len() - 2], "ok:False", "empty name needs no root");
        assert_eq!(
            exclusive[exclusive_probes.len() - 1],
            "RuntimeError:Already mutably borrowed",
            "generated receiver"
        );
        for (probe, outcome) in exclusive_probes.iter().zip(&exclusive).take(exclusive_probes.len() - 2) {
            assert_eq!(outcome, "RuntimeError:Already mutably borrowed", "{probe}");
        }
        for (probe, outcome) in writes.iter().zip(&shared_writes) {
            assert_eq!(outcome, "RuntimeError:Already borrowed", "{probe}");
        }
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx304_word_native_default() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let class = py.get_type::<PyDocument>();
        let (result, final_state, record) =
            fx304_observe(py, "word-default", None, "value = fx304_total", |_| {
                class.call0()
            })?;
        let created = result?;
        let explicit = class.call1((py.None(),))?;
        assert_eq!(
            created.getattr("paragraphs")?.len()?,
            explicit.getattr("paragraphs")?.len()?
        );
        assert!(
            created
                .call_method0("to_bytes")?
                .extract::<Vec<u8>>()?
                .starts_with(b"PK")
        );
        fx304_assert_progress(final_state, &record);
        assert_eq!(record.3, "ok:12497500");
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx304_word_native_path_open() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let package = fx304_large_word_package(FX304_WORD_PARAGRAPHS);
        let directory = std::env::temp_dir().join(format!("fx304-word-{}", std::process::id()));
        std::fs::create_dir_all(&directory).unwrap();
        let path = directory.join("large.docx");
        std::fs::write(&path, &package).unwrap();
        let class = py.get_type::<PyDocument>();
        let (result, final_state, record) =
            fx304_observe(py, "word-path-open", None, "value = fx304_total", |_| {
                class.call1((path.clone(),))
            })?;
        let opened = result?;
        let reopened = class.call_method1("open", (path.clone(),))?;
        std::fs::remove_dir_all(&directory).unwrap();
        let count = opened.getattr("paragraphs")?.len()?;
        assert!(count >= FX304_WORD_PARAGRAPHS);
        assert_eq!(reopened.getattr("paragraphs")?.len()?, count);
        assert_eq!(
            opened
                .getattr("paragraphs")?
                .get_item(count - 1)?
                .getattr("text")?
                .extract::<String>()?,
            format!(
                "Paragraph {} carries enough ordinary text to make parsing real work.",
                FX304_WORD_PARAGRAPHS - 1
            )
        );
        fx304_assert_progress(final_state, &record);
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx304_word_native_stream_open() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let package = fx304_large_word_package(FX304_WORD_PARAGRAPHS);
        let class = py.get_type::<PyDocument>();
        let stream = py
            .import("io")?
            .getattr("BytesIO")?
            .call1((PyBytes::new(py, &package),))?;
        stream.call_method1("seek", (17,))?;
        let (result, final_state, record) =
            fx304_observe(py, "word-stream-open", None, "value = fx304_total", |_| {
                class.call_method1("open", (stream.clone(),))
            })?;
        let opened = result?;
        let from_bytes = class.call_method1("from_bytes", (PyBytes::new(py, &package),))?;
        assert_eq!(
            opened.call_method0("to_bytes")?.extract::<Vec<u8>>()?,
            from_bytes.call_method0("to_bytes")?.extract::<Vec<u8>>()?
        );
        assert!(opened.getattr("paragraphs")?.len()? >= FX304_WORD_PARAGRAPHS);
        fx304_assert_progress(final_state, &record);
        Ok(())
    })
    .unwrap();
}

#[test]
fn fx304_word_native_bytes_open() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let package = fx304_large_word_package(FX304_WORD_PARAGRAPHS);
        let class = py.get_type::<PyDocument>();
        let bytes = PyBytes::new(py, &package);
        let (result, final_state, record) =
            fx304_observe(py, "word-bytes-open", None, "value = fx304_total", |_| {
                class.call_method1("from_bytes", (bytes.clone(),))
            })?;
        let opened = result?;
        assert!(opened.getattr("paragraphs")?.len()? >= FX304_WORD_PARAGRAPHS);
        let refused = class
            .call_method1("from_bytes", (PyBytes::new(py, b"not a package"),))
            .unwrap_err();
        // The public rdocx module is absent from the libtest, so the
        // binding's documented fallback class is RuntimeError in both arms.
        assert_eq!(refused.get_type(py).name()?.to_string(), "RuntimeError");
        assert_eq!(
            refused.value(py).to_string(),
            "OPC package error: ZIP error: invalid Zip archive: end of central directory not found"
        );
        fx304_assert_progress(final_state, &record);
        Ok(())
    })
    .unwrap();
}

/// The stream save keeps its generated mutable root guard through the
/// detached serialization, so a held paragraph refuses with RuntimeError
/// while the worker runs, and the single write still receives the package.
#[test]
fn fx304_word_native_stream_save() {
    Python::initialize();
    Python::attach(|py| -> PyResult<()> {
        let package = fx304_large_word_package(FX304_WORD_PARAGRAPHS);
        let class = py.get_type::<PyDocument>();
        let document = class.call_method1("from_bytes", (PyBytes::new(py, &package),))?;
        let held = document.getattr("paragraphs")?.get_item(0)?;
        let held_text = held.getattr("text")?.extract::<String>()?;
        let expected = document.call_method0("to_bytes")?.extract::<Vec<u8>>()?;
        let stream = py.import("io")?.getattr("BytesIO")?.call0()?;
        let (result, final_state, record) = fx304_observe(
            py,
            "word-stream-save",
            Some(held.clone().unbind()),
            "value = held.text",
            |_| document.call_method1("save", (stream.clone(),)),
        )?;
        result?;
        assert_eq!(
            stream.call_method0("getvalue")?.extract::<Vec<u8>>()?,
            expected
        );
        assert_eq!(held.getattr("text")?.extract::<String>()?, held_text);
        fx304_assert_progress(final_state, &record);
        assert_eq!(record.3, "RuntimeError:Already mutably borrowed");
        Ok(())
    })
    .unwrap();
}
