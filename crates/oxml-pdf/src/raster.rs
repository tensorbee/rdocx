//! Page-to-image rendering using tiny-skia software rasterizer.

use std::collections::HashSet;
use std::error::Error;
use std::fmt;
use std::io::Cursor;
use std::sync::Arc;

use jpeg_encoder::{ColorType as JpegColorType, Encoder as JpegEncoder};
use oxml_layout::{
    Effect, LayoutResult, LineCap, LineJoin, PageFrame, Paint as LayoutPaint, Path as LayoutPath,
    PathCommand, PositionedElement, Stroke as LayoutStroke,
};
use tiny_skia::{
    FillRule, Mask, Paint, PathBuilder, Pixmap, PixmapPaint, Stroke, StrokeDash, Transform,
};
use zune_jpeg::JpegDecoder;
use zune_jpeg::zune_core::bytestream::ZCursor;
use zune_jpeg::zune_core::colorspace::ColorSpace;
use zune_jpeg::zune_core::options::DecoderOptions;

/// Image container and encoding options for raster output.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RasterFormat {
    /// Encode each selected page as a PNG.
    Png {
        /// Leave unpainted pixels transparent instead of compositing on white.
        transparent_background: bool,
    },
    /// Encode each selected page as an opaque JPEG.
    Jpeg {
        /// JPEG quality from 1 through 100.
        quality: u8,
    },
    /// Encode selected pages into one opaque, uncompressed, multi-page TIFF.
    Tiff,
}

/// Options for raster image export.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RasterOptions {
    /// Dots per inch. Must be finite and positive.
    pub dpi: f64,
    /// Requested image container and format-specific options.
    pub format: RasterFormat,
}

/// Encoded raster output.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RasterOutput {
    /// One image per selected page, used for PNG and JPEG.
    SeparatePages(Vec<Vec<u8>>),
    /// One multi-directory TIFF stream for every selected page.
    MultiPageTiff(Vec<u8>),
}

/// A reason a raster export request could not be completed.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum RasterError {
    /// DPI was NaN, infinite, zero, or negative.
    InvalidDpi,
    /// No page was selected.
    EmptyPageSelection,
    /// A selected zero-based page index does not exist.
    PageOutOfRange {
        page_index: usize,
        page_count: usize,
    },
    /// A selected zero-based page index appears more than once.
    DuplicatePage { page_index: usize },
    /// JPEG quality must be in the inclusive 1 through 100 range.
    InvalidJpegQuality { quality: u8 },
    /// The requested raster dimensions cannot be represented.
    InvalidDimensions,
    /// The rendered pixmap could not be encoded into the requested format.
    EncodeFailed { format: &'static str },
}

impl fmt::Display for RasterError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidDpi => formatter.write_str("raster DPI must be finite and positive"),
            Self::EmptyPageSelection => formatter.write_str("at least one raster page is required"),
            Self::PageOutOfRange {
                page_index,
                page_count,
            } => write!(
                formatter,
                "raster page index {page_index} is out of range for {page_count} pages"
            ),
            Self::DuplicatePage { page_index } => {
                write!(
                    formatter,
                    "raster page index {page_index} was selected more than once"
                )
            }
            Self::InvalidJpegQuality { quality } => {
                write!(formatter, "JPEG quality {quality} is outside 1 through 100")
            }
            Self::InvalidDimensions => {
                formatter.write_str("raster dimensions are invalid for the requested format")
            }
            Self::EncodeFailed { format } => write!(formatter, "{format} raster encoding failed"),
        }
    }
}

impl Error for RasterError {}

/// Rendered page pixels without an encoded image container.
///
/// `rgb` is packed RGB888 (`width * height * 3`, stride `width * 3`), row-major
/// top-to-bottom, left-to-right, and matches [`render_page_to_png`] after
/// decoding to RGB over white for the same layout, page and DPI.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RgbPage {
    /// Pixel width.
    pub width: u32,
    /// Pixel height.
    pub height: u32,
    /// Packed RGB888 pixels, row-major, stride `width * 3`.
    pub rgb: Vec<u8>,
}

/// Maximum pixel count admitted by [`render_page_to_rgb`] (64 megapixels,
/// 192 MiB packed RGB888) so oversized DPI or page dimensions return `None`
/// instead of aborting on allocation failure.
const MAX_RGB_PAGE_PIXELS: usize = 64 * 1024 * 1024;

/// Render a single page to packed RGB888 pixels without PNG encoding.
///
/// Same geometry, white background and antialiasing as [`render_page_to_png`],
/// skipping the PNG encoder, PNG decoder and intermediate byte array. Returns
/// `None` for out-of-range page indexes, non-finite or non-positive DPI or page
/// dimensions, or pixel counts exceeding 64 megapixels.
pub fn render_page_to_rgb(layout: &LayoutResult, page_index: usize, dpi: f64) -> Option<RgbPage> {
    if !dpi.is_finite() || dpi <= 0.0 {
        return None;
    }
    let page = layout.pages.get(page_index)?;
    if !page.width.is_finite()
        || !page.height.is_finite()
        || page.width <= 0.0
        || page.height <= 0.0
    {
        return None;
    }
    let scale = dpi / 72.0;
    let width_f = (page.width * scale).ceil();
    let height_f = (page.height * scale).ceil();
    if !width_f.is_finite()
        || !height_f.is_finite()
        || width_f <= 0.0
        || height_f <= 0.0
        || width_f > u32::MAX as f64
        || height_f > u32::MAX as f64
    {
        return None;
    }
    let pixels = usize::try_from(width_f as u32)
        .ok()?
        .checked_mul(usize::try_from(height_f as u32).ok()?)?;
    if pixels == 0 || pixels > MAX_RGB_PAGE_PIXELS {
        return None;
    }
    let rgb_len = pixels.checked_mul(3)?;
    let mut images = RasterImageMemo::new(&layout.fonts);
    let pixmap =
        render_page_to_pixmap_with_background(page, &layout.fonts, dpi, false, &mut images)?;
    let width = pixmap.width();
    let height = pixmap.height();
    // Decode-side semantics of `render_page_to_png`: tiny-skia's `encode_png`
    // demultiplies with `PremultipliedColorU8::demultiply`, matching what a PNG
    // decoder returns, and a straight-alpha pixel is then flattened over white
    // (`(c * a + 255 * (255 - a)) / 255`). Reproducing both keeps this entry
    // point pixel-identical to decoding the PNG.
    let rgba = pixmap.take_demultiplied();
    let mut rgb = Vec::with_capacity(rgb_len);
    for px in rgba.chunks_exact(4) {
        let a = px[3] as u32;
        if a == 255 {
            rgb.extend_from_slice(&px[..3]);
        } else if a == 0 {
            rgb.extend_from_slice(&[255, 255, 255]);
        } else {
            let inv = 255 - a;
            for c in &px[..3] {
                rgb.push(((*c as u32 * a + 255 * inv) / 255) as u8);
            }
        }
    }
    Some(RgbPage { width, height, rgb })
}

/// Render a single page to PNG bytes.
///
/// # Arguments
/// * `layout` - The layout result containing all pages and font data
/// * `page_index` - 0-based page index to render
/// * `dpi` - Dots per inch (72 = 1:1 with points, 150 = 2x, 300 = 4.17x)
pub fn render_page_to_png(layout: &LayoutResult, page_index: usize, dpi: f64) -> Option<Vec<u8>> {
    let page = layout.pages.get(page_index)?;
    let mut images = RasterImageMemo::new(&layout.fonts);
    let pixmap =
        render_page_to_pixmap_with_background(page, &layout.fonts, dpi, false, &mut images)?;
    pixmap.encode_png().ok()
}

/// Render all pages to PNG bytes.
pub fn render_all_pages(layout: &LayoutResult, dpi: f64) -> Vec<Vec<u8>> {
    let window = crate::two_job_window();
    let mut memo = RasterImageMemo::new(&layout.fonts);
    let mut images = Vec::new();
    let mut page_index = 0;
    while let Some(page) = layout.pages.get(page_index) {
        let later = layout
            .pages
            .get(page_index + 1)
            .filter(|later| window && direct_raster_page(page) && direct_raster_page(later));
        if later.is_none() {
            images.extend(legacy_png_job(layout, page_index, dpi, &mut memo));
            #[cfg(test)]
            crate::fx305_consumed("legacy", page_index);
            page_index += 1;
            continue;
        }
        // An omitted earlier page is normal progress, not an error.
        match legacy_png_pair(layout, page_index, dpi, &mut memo) {
            Some((earlier, later)) => {
                images.extend(earlier);
                #[cfg(test)]
                crate::fx305_consumed("legacy", page_index);
                let later = later.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
                images.extend(later);
            }
            None => {
                // Worker creation failed before either page job started.
                images.extend(legacy_png_job(layout, page_index, dpi, &mut memo));
                #[cfg(test)]
                crate::fx305_consumed("legacy", page_index);
                images.extend(legacy_png_job(layout, page_index + 1, dpi, &mut memo));
            }
        }
        #[cfg(test)]
        crate::fx305_consumed("legacy", page_index + 1);
        page_index += 2;
    }
    images
}

/// The legacy all-pages operation for one page, `None` when it is omitted.
fn legacy_png_job<'a>(
    layout: &'a LayoutResult,
    page_index: usize,
    dpi: f64,
    images: &mut RasterImageMemo<'a>,
) -> Option<Vec<u8>> {
    #[cfg(test)]
    let job = crate::fx305_job("legacy", page_index);
    let page = layout.pages.get(page_index)?;
    let pixmap = render_page_to_pixmap_with_background(page, &layout.fonts, dpi, false, images);
    #[cfg(test)]
    if let Some(pixmap) = &pixmap {
        job.workspace(pixmap.data().len());
    }
    let png = pixmap.and_then(|pixmap| pixmap.encode_png().ok());
    #[cfg(test)]
    job.done(png.as_ref().map_or(0, Vec::capacity));
    png
}

/// Render two adjacent legacy pages, the later on the one worker.
///
/// `None` means the worker was not created and neither job started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has kept or omitted the earlier page.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
#[allow(clippy::type_complexity)]
fn legacy_png_pair<'a>(
    layout: &'a LayoutResult,
    earlier: usize,
    dpi: f64,
    images: &mut RasterImageMemo<'a>,
) -> Option<(Option<Vec<u8>>, std::thread::Result<Option<Vec<u8>>>)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                // A worker page owns a fresh memo dropped with its job.
                legacy_png_job(
                    layout,
                    earlier + 1,
                    dpi,
                    &mut RasterImageMemo::new(&layout.fonts),
                )
            })
            .ok()?;
        let earlier = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            legacy_png_job(layout, earlier, dpi, images)
        }));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
#[allow(clippy::type_complexity)]
fn legacy_png_pair(
    _: &LayoutResult,
    _: usize,
    _: f64,
    _: &mut RasterImageMemo<'_>,
) -> Option<(Option<Vec<u8>>, std::thread::Result<Option<Vec<u8>>>)> {
    None
}

/// Render selected zero-based pages to the requested raster image format.
pub fn render_pages(
    layout: &LayoutResult,
    page_indices: &[usize],
    options: RasterOptions,
) -> Result<RasterOutput, RasterError> {
    validate_request(layout, page_indices, options)?;
    let mut memo = RasterImageMemo::new(&layout.fonts);

    match options.format {
        RasterFormat::Png { .. } | RasterFormat::Jpeg { .. } => {
            let window = crate::two_job_window();
            let mut images = Vec::new();
            let mut position = 0;
            while let Some(&page_index) = page_indices.get(position) {
                // Validated indices exist. Pairs follow caller order.
                let later = page_indices.get(position + 1).copied().filter(|&later| {
                    window
                        && direct_raster_page(&layout.pages[page_index])
                        && direct_raster_page(&layout.pages[later])
                });
                let Some(later_index) = later else {
                    images.push(page_image_job(layout, page_index, options, &mut memo)?);
                    #[cfg(test)]
                    crate::fx305_consumed("raster", page_index);
                    position += 1;
                    continue;
                };
                match page_image_pair(layout, page_index, later_index, options, &mut memo) {
                    Some((earlier, later)) => {
                        images.push(earlier?);
                        #[cfg(test)]
                        crate::fx305_consumed("raster", page_index);
                        let later =
                            later.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
                        images.push(later?);
                    }
                    None => {
                        // Worker creation failed before either page job started.
                        images.push(page_image_job(layout, page_index, options, &mut memo)?);
                        #[cfg(test)]
                        crate::fx305_consumed("raster", page_index);
                        images.push(page_image_job(layout, later_index, options, &mut memo)?);
                    }
                }
                #[cfg(test)]
                crate::fx305_consumed("raster", later_index);
                position += 2;
            }
            Ok(RasterOutput::SeparatePages(images))
        }
        RasterFormat::Tiff => encode_tiff(layout, page_indices, options.dpi, &mut memo)
            .map(RasterOutput::MultiPageTiff),
    }
}

/// One selected page's complete rendering and PNG or JPEG encoding.
fn page_image_job<'a>(
    layout: &'a LayoutResult,
    page_index: usize,
    options: RasterOptions,
    images: &mut RasterImageMemo<'a>,
) -> Result<Vec<u8>, RasterError> {
    #[cfg(test)]
    let job = crate::fx305_job("raster", page_index);
    let image = match options.format {
        RasterFormat::Png {
            transparent_background,
        } => {
            let pixmap = render_selected_pixmap(
                layout,
                page_index,
                options.dpi,
                transparent_background,
                images,
            )?;
            #[cfg(test)]
            job.workspace(pixmap.data().len());
            pixmap
                .encode_png()
                .map_err(|_| RasterError::EncodeFailed { format: "PNG" })
        }
        RasterFormat::Jpeg { quality } => {
            let pixmap = render_selected_pixmap(layout, page_index, options.dpi, false, images)?;
            #[cfg(test)]
            job.workspace(pixmap.data().len());
            encode_jpeg(&pixmap, quality)
        }
        RasterFormat::Tiff => unreachable!("TIFF keeps its sequential container encoder"),
    };
    #[cfg(test)]
    job.done(image.as_ref().map_or(0, Vec::capacity));
    image
}

/// Render and encode two selected pages, the later on the one worker.
///
/// `None` means the worker was not created and neither job started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has kept the earlier image.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
#[allow(clippy::type_complexity)]
fn page_image_pair<'a>(
    layout: &'a LayoutResult,
    earlier: usize,
    later: usize,
    options: RasterOptions,
    images: &mut RasterImageMemo<'a>,
) -> Option<(
    Result<Vec<u8>, RasterError>,
    std::thread::Result<Result<Vec<u8>, RasterError>>,
)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                // A worker page owns a fresh memo dropped with its job.
                page_image_job(
                    layout,
                    later,
                    options,
                    &mut RasterImageMemo::new(&layout.fonts),
                )
            })
            .ok()?;
        let earlier = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            page_image_job(layout, earlier, options, images)
        }));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
#[allow(clippy::type_complexity)]
fn page_image_pair(
    _: &LayoutResult,
    _: usize,
    _: usize,
    _: RasterOptions,
    _: &mut RasterImageMemo<'_>,
) -> Option<(
    Result<Vec<u8>, RasterError>,
    std::thread::Result<Result<Vec<u8>, RasterError>>,
)> {
    None
}

/// Whether a page lies wholly in the direct raster job domain.
///
/// The page has no background and only filled rectangles, lines, text runs and
/// empty or sniffed PNG/JPEG images. Groups, marked content, paths, other
/// images and any other element keep the complete sequential route.
fn direct_raster_page(page: &PageFrame) -> bool {
    page.background.is_none()
        && page.elements.iter().all(|element| match element {
            PositionedElement::FilledRect { .. }
            | PositionedElement::Line { .. }
            | PositionedElement::Text(_)
            | PositionedElement::MultilingualText(_) => true,
            PositionedElement::Image { data, .. } => {
                data.is_empty()
                    || matches!(
                        oxml_media::ImageFormat::sniff(data),
                        Some(oxml_media::ImageFormat::Png | oxml_media::ImageFormat::Jpeg)
                    )
            }
            _ => false,
        })
}

fn validate_request(
    layout: &LayoutResult,
    page_indices: &[usize],
    options: RasterOptions,
) -> Result<(), RasterError> {
    if !options.dpi.is_finite() || options.dpi <= 0.0 {
        return Err(RasterError::InvalidDpi);
    }
    if page_indices.is_empty() {
        return Err(RasterError::EmptyPageSelection);
    }
    if let RasterFormat::Jpeg { quality } = options.format
        && !(1..=100).contains(&quality)
    {
        return Err(RasterError::InvalidJpegQuality { quality });
    }
    let page_count = layout.pages.len();
    let mut seen = HashSet::with_capacity(page_indices.len());
    for &page_index in page_indices {
        if page_index >= page_count {
            return Err(RasterError::PageOutOfRange {
                page_index,
                page_count,
            });
        }
        if !seen.insert(page_index) {
            return Err(RasterError::DuplicatePage { page_index });
        }
    }
    Ok(())
}

fn render_selected_pixmap<'a>(
    layout: &'a LayoutResult,
    page_index: usize,
    dpi: f64,
    transparent_background: bool,
    images: &mut RasterImageMemo<'a>,
) -> Result<Pixmap, RasterError> {
    let page = layout
        .pages
        .get(page_index)
        .ok_or(RasterError::InvalidDimensions)?;
    render_page_to_pixmap_with_background(page, &layout.fonts, dpi, transparent_background, images)
        .ok_or(RasterError::InvalidDimensions)
}

fn encode_jpeg(pixmap: &Pixmap, quality: u8) -> Result<Vec<u8>, RasterError> {
    let width = u16::try_from(pixmap.width()).map_err(|_| RasterError::InvalidDimensions)?;
    let height = u16::try_from(pixmap.height()).map_err(|_| RasterError::InvalidDimensions)?;
    let rgb = opaque_rgb(pixmap);
    let mut output = Vec::new();
    JpegEncoder::new(&mut output, quality)
        .encode(&rgb, width, height, JpegColorType::Rgb)
        .map_err(|_| RasterError::EncodeFailed { format: "JPEG" })?;
    Ok(output)
}

fn encode_tiff<'a>(
    layout: &'a LayoutResult,
    page_indices: &[usize],
    dpi: f64,
    images: &mut RasterImageMemo<'a>,
) -> Result<Vec<u8>, RasterError> {
    let mut cursor = Cursor::new(Vec::new());
    {
        let mut encoder = tiff::encoder::TiffEncoder::new(&mut cursor)
            .map_err(|_| RasterError::EncodeFailed { format: "TIFF" })?;
        for &page_index in page_indices {
            let pixmap = render_selected_pixmap(layout, page_index, dpi, false, images)?;
            let rgb = opaque_rgb(&pixmap);
            encoder
                .write_image::<tiff::encoder::colortype::RGB8>(
                    pixmap.width(),
                    pixmap.height(),
                    &rgb,
                )
                .map_err(|_| RasterError::EncodeFailed { format: "TIFF" })?;
        }
    }
    Ok(cursor.into_inner())
}

fn opaque_rgb(pixmap: &Pixmap) -> Vec<u8> {
    let mut rgb = Vec::with_capacity(pixmap.width() as usize * pixmap.height() as usize * 3);
    for pixel in pixmap.pixels() {
        let alpha = pixel.alpha();
        rgb.push(pixel.red().saturating_add(255 - alpha));
        rgb.push(pixel.green().saturating_add(255 - alpha));
        rgb.push(pixel.blue().saturating_add(255 - alpha));
    }
    rgb
}

/// Render a page to a Pixmap.
#[cfg(test)]
fn render_page_to_pixmap(
    page: &PageFrame,
    fonts: &[oxml_layout::FontData],
    dpi: f64,
) -> Option<Pixmap> {
    render_page_to_pixmap_with_background(page, fonts, dpi, false, &mut RasterImageMemo::new(fonts))
}

fn render_page_to_pixmap_with_background<'a>(
    page: &'a PageFrame,
    fonts: &[oxml_layout::FontData],
    dpi: f64,
    transparent_background: bool,
    images: &mut RasterImageMemo<'a>,
) -> Option<Pixmap> {
    let scale = dpi / 72.0; // points to pixels
    let width = (page.width * scale).ceil() as u32;
    let height = (page.height * scale).ceil() as u32;

    let mut pixmap = Pixmap::new(width, height)?;

    if !transparent_background {
        pixmap.fill(tiny_skia::Color::WHITE);
    }

    let transform = Transform::from_scale(scale as f32, scale as f32);

    if let Some(background) = &page.background {
        let path = LayoutPath::rect(oxml_layout::Rect {
            x: 0.0,
            y: 0.0,
            width: page.width,
            height: page.height,
        });
        render_path(&mut pixmap, &path, Some(background), None, transform, None);
    }
    render_elements(&mut pixmap, fonts, &page.elements, transform, None, images);

    Some(pixmap)
}

const MAX_ELEMENT_NESTING_DEPTH: usize = 64;
const MAX_RASTER_LAYER_DEPTH: usize = 16;

fn render_elements<'a>(
    pixmap: &mut Pixmap,
    fonts: &[oxml_layout::FontData],
    elements: &'a [PositionedElement],
    transform: Transform,
    mask: Option<&Mask>,
    images: &mut RasterImageMemo<'a>,
) {
    render_elements_at_depth(pixmap, fonts, elements, transform, mask, images, 0, 0);
}

#[allow(clippy::too_many_arguments)]
fn render_elements_at_depth<'a>(
    pixmap: &mut Pixmap,
    fonts: &[oxml_layout::FontData],
    elements: &'a [PositionedElement],
    transform: Transform,
    mask: Option<&Mask>,
    images: &mut RasterImageMemo<'a>,
    depth: usize,
    layer_depth: usize,
) {
    if depth >= MAX_ELEMENT_NESTING_DEPTH {
        return;
    }
    for element in elements {
        match element {
            PositionedElement::FilledRect { rect, color } => {
                let Some(rect) = tiny_skia::Rect::from_xywh(
                    rect.x as f32,
                    rect.y as f32,
                    rect.width as f32,
                    rect.height as f32,
                ) else {
                    continue;
                };
                let mut paint = solid_paint(*color);
                paint.anti_alias = false;
                pixmap.fill_rect(rect, &paint, transform, mask);
            }
            PositionedElement::Line {
                start,
                end,
                width,
                color,
                dash_pattern,
            } => {
                let mut builder = PathBuilder::new();
                builder.move_to(start.x as f32, start.y as f32);
                builder.line_to(end.x as f32, end.y as f32);
                let Some(path) = builder.finish() else {
                    continue;
                };
                let dash = dash_pattern
                    .and_then(|(on, off)| StrokeDash::new(vec![on as f32, off as f32], 0.0));
                let stroke = Stroke {
                    width: *width as f32,
                    dash,
                    ..Stroke::default()
                };
                pixmap.stroke_path(&path, &solid_paint(*color), &stroke, transform, mask);
            }
            PositionedElement::Text(glyph_run) => {
                if let Some(font_data) = fonts.iter().find(|font| font.id == glyph_run.font_id) {
                    render_glyph_run(pixmap, glyph_run, font_data, transform, mask);
                }
            }
            PositionedElement::MultilingualText(glyph_run) => {
                if glyph_run.is_valid()
                    && let Some(font_data) = fonts.iter().find(|font| font.id == glyph_run.font_id)
                {
                    render_positioned_glyph_run(
                        pixmap,
                        &glyph_run.legacy_projection(),
                        font_data,
                        transform,
                        mask,
                        &glyph_run.x_offsets,
                        &glyph_run.y_offsets,
                        &glyph_run.y_advances,
                    );
                }
            }
            PositionedElement::Image {
                rect,
                data,
                content_type,
                ..
            } => {
                if !data.is_empty() {
                    render_image(pixmap, rect, data, content_type, transform, mask, images);
                }
            }
            PositionedElement::LinkAnnotation { .. } => {}
            PositionedElement::Path(element) => render_path(
                pixmap,
                &element.path,
                element.fill.as_ref(),
                element.stroke.as_ref(),
                transform,
                mask,
            ),
            PositionedElement::Group(group) => {
                let child_transform = transform.pre_concat(layout_transform(group.transform));
                let child_mask = match group.clip.as_ref() {
                    Some(clip) => {
                        let Some(path) = build_path(clip) else {
                            continue;
                        };
                        let mut child_mask = match mask {
                            Some(parent) => parent.clone(),
                            None => {
                                let Some(mask) = Mask::new(pixmap.width(), pixmap.height()) else {
                                    continue;
                                };
                                mask
                            }
                        };
                        if mask.is_some() {
                            child_mask.intersect_path(
                                &path,
                                fill_rule(clip.fill_rule),
                                true,
                                child_transform,
                            );
                        } else {
                            child_mask.fill_path(
                                &path,
                                fill_rule(clip.fill_rule),
                                true,
                                child_transform,
                            );
                        }
                        Some(child_mask)
                    }
                    None => None,
                };
                let child_mask_ref = child_mask.as_ref().or(mask);
                let opacity = if group.opacity.is_finite() {
                    group.opacity.clamp(0.0, 1.0) as f32
                } else {
                    1.0
                };
                if opacity == 0.0 {
                    continue;
                }
                if opacity == 1.0 && group.effects.is_empty() {
                    render_elements_at_depth(
                        pixmap,
                        fonts,
                        &group.children,
                        child_transform,
                        child_mask_ref,
                        images,
                        depth + 1,
                        layer_depth,
                    );
                } else if layer_depth < MAX_RASTER_LAYER_DEPTH
                    && let Some(mut layer) = Pixmap::new(pixmap.width(), pixmap.height())
                {
                    // The Gaussian silhouette and its foreground form one clipped layer.
                    let clip_composited = group
                        .effects
                        .iter()
                        .any(|effect| matches!(effect, Effect::GaussianRectShadow { .. }));
                    let (foreground_mask, effect_mask, composited_mask) = if clip_composited {
                        (None, None, child_mask_ref)
                    } else {
                        (child_mask_ref, mask, None)
                    };
                    render_elements_at_depth(
                        &mut layer,
                        fonts,
                        &group.children,
                        child_transform,
                        foreground_mask,
                        images,
                        depth + 1,
                        layer_depth + 1,
                    );
                    if group.effects.is_empty() {
                        pixmap.draw_pixmap(
                            0,
                            0,
                            layer.as_ref(),
                            &PixmapPaint {
                                opacity,
                                ..PixmapPaint::default()
                            },
                            Transform::identity(),
                            None,
                        );
                    } else if let Some(mut composited) =
                        Pixmap::new(pixmap.width(), pixmap.height())
                    {
                        render_group_effects(
                            &mut composited,
                            &layer,
                            group,
                            &group.effects,
                            child_transform,
                            effect_mask,
                            (images, depth + 1, layer_depth + 1),
                        );
                        composited.draw_pixmap(
                            0,
                            0,
                            layer.as_ref(),
                            &PixmapPaint::default(),
                            Transform::identity(),
                            None,
                        );
                        apply_linear_opacity_masks(
                            &mut composited,
                            &group.effects,
                            child_transform,
                        );
                        pixmap.draw_pixmap(
                            0,
                            0,
                            composited.as_ref(),
                            &PixmapPaint {
                                opacity,
                                ..PixmapPaint::default()
                            },
                            Transform::identity(),
                            composited_mask,
                        );
                    }
                }
            }
            PositionedElement::MarkedContent { children, .. } => {
                render_elements_at_depth(
                    pixmap,
                    fonts,
                    children,
                    transform,
                    mask,
                    images,
                    depth + 1,
                    layer_depth,
                );
            }
            _ => {}
        }
    }
}

// Render one mask per effect, not one copy of the children. The mask shader
// uses only alpha, then multiplies the complete premultiplied painted group.
fn apply_linear_opacity_masks(pixmap: &mut Pixmap, effects: &[Effect], transform: Transform) {
    for effect in effects {
        let Effect::LinearOpacityMask {
            bounds,
            start,
            end,
            stops,
        } = effect
        else {
            continue;
        };
        if !effect.linear_opacity_mask_is_valid() {
            pixmap.data_mut().fill(0);
            return;
        }
        let rect = tiny_skia::Rect::from_xywh(
            bounds.x as f32,
            bounds.y as f32,
            bounds.width as f32,
            bounds.height as f32,
        );
        let shader = tiny_skia::LinearGradient::new(
            tiny_skia::Point::from_xy(start.x as f32, start.y as f32),
            tiny_skia::Point::from_xy(end.x as f32, end.y as f32),
            stops
                .iter()
                .map(|stop| {
                    tiny_skia::GradientStop::new(
                        stop.offset as f32,
                        tiny_skia::Color::from_rgba(1.0, 1.0, 1.0, stop.color.a as f32).unwrap(),
                    )
                })
                .collect(),
            tiny_skia::SpreadMode::Pad,
            Transform::identity(),
        );
        let Some((rect, shader)) = rect.zip(shader) else {
            pixmap.data_mut().fill(0);
            return;
        };
        let Some(mut alpha) = Pixmap::new(pixmap.width(), pixmap.height()) else {
            pixmap.data_mut().fill(0);
            return;
        };
        let paint = Paint {
            shader,
            anti_alias: true,
            ..Paint::default()
        };
        alpha.fill_rect(rect, &paint, transform, None);
        for (pixel, mask) in pixmap
            .data_mut()
            .chunks_exact_mut(4)
            .zip(alpha.data().chunks_exact(4))
        {
            for component in pixel {
                *component = ((u16::from(*component) * u16::from(mask[3]) + 127) / 255) as u8;
            }
        }
    }
}

fn render_group_effects<'a>(
    pixmap: &mut Pixmap,
    layer: &Pixmap,
    group: &'a oxml_layout::GroupElement,
    effects: &[Effect],
    transform: Transform,
    mask: Option<&Mask>,
    context: (&mut RasterImageMemo<'a>, usize, usize),
) {
    for effect in effects {
        if let Effect::GaussianRectShadow {
            bounds,
            dx,
            dy,
            blur,
            color,
            rotate_with_shape,
        } = effect
        {
            render_gaussian_rectangle(
                pixmap,
                *bounds,
                (*dx, *dy),
                *blur,
                *color,
                *rotate_with_shape,
                transform,
            );
        } else if let Effect::TransformedOuterShadow {
            transform: affine,
            dx,
            dy,
            blur,
            color,
        } = effect
        {
            let affine = layout_transform(*affine).post_translate(*dx as f32, *dy as f32);
            let (scale_x, scale_y) = transform.get_scale();
            let radius = blur.max(0.0) * (f64::from(scale_x) + f64::from(scale_y)) * 0.5;
            if let Some(grid) =
                ShadowSampleGrid::new(pixmap.width(), pixmap.height(), radius, MAX_RGB_PAGE_PIXELS)
            {
                render_projected_group_shadow(
                    pixmap,
                    group,
                    transform.pre_concat(affine),
                    grid,
                    *color,
                    mask,
                    (&mut *context.0, context.1, context.2),
                );
            }
        } else if let Effect::OuterShadow {
            dx,
            dy,
            blur,
            color,
        } = effect
        {
            let Some((left, top, right, bottom)) = alpha_bounds(layer) else {
                continue;
            };
            let blur_radius =
                shadow_blur_pixels(*blur, transform, layer.width().max(layer.height()));
            let source_width = right - left + 1;
            let source_height = bottom - top + 1;
            let width = source_width.saturating_add(blur_radius.saturating_mul(2));
            let height = source_height.saturating_add(blur_radius.saturating_mul(2));
            let Some(pixel_count) = width.checked_mul(height) else {
                continue;
            };
            let mut alpha = vec![0_u8; pixel_count];
            for y in 0..source_height {
                let source_start = ((top + y) * layer.width() as usize + left) * 4;
                let source = &layer.data()[source_start..source_start + source_width * 4];
                let target_start = (y + blur_radius) * width + blur_radius;
                for (target, pixel) in alpha[target_start..target_start + source_width]
                    .iter_mut()
                    .zip(source.chunks_exact(4))
                {
                    *target = pixel[3];
                }
            }
            box_blur_alpha(&mut alpha, width, height, blur_radius);

            let (Ok(shadow_width), Ok(shadow_height)) =
                (u32::try_from(width), u32::try_from(height))
            else {
                continue;
            };
            let Some(mut shadow) = Pixmap::new(shadow_width, shadow_height) else {
                continue;
            };
            color_shadow(&mut shadow, &alpha, *color);

            let mut origin = tiny_skia::Point::from_xy(0.0, 0.0);
            let mut offset = tiny_skia::Point::from_xy(*dx as f32, *dy as f32);
            transform.map_point(&mut origin);
            transform.map_point(&mut offset);
            pixmap.draw_pixmap(
                left as i32 - blur_radius as i32 + (offset.x - origin.x).round() as i32,
                top as i32 - blur_radius as i32 + (offset.y - origin.y).round() as i32,
                shadow.as_ref(),
                &PixmapPaint::default(),
                Transform::identity(),
                mask,
            );
        }
    }
}

fn shadow_blur_pixels(blur: f64, transform: Transform, max_dimension: u32) -> usize {
    let (scale_x, scale_y) = transform.get_scale();
    let scale = ((scale_x + scale_y) * 0.5).max(0.0);
    ((blur as f32 * scale).max(0.0).ceil() as usize).min(max_dimension as usize)
}

fn color_shadow(pixmap: &mut Pixmap, alpha: &[u8], color: oxml_layout::Color) {
    let color_alpha = color.a.clamp(0.0, 1.0);
    for (pixel, &source_alpha) in pixmap.data_mut().chunks_exact_mut(4).zip(alpha) {
        let alpha = (f64::from(source_alpha) * color_alpha).round() as u8;
        pixel[0] = (color.r.clamp(0.0, 1.0) * f64::from(alpha)).round() as u8;
        pixel[1] = (color.g.clamp(0.0, 1.0) * f64::from(alpha)).round() as u8;
        pixel[2] = (color.b.clamp(0.0, 1.0) * f64::from(alpha)).round() as u8;
        pixel[3] = alpha;
    }
}

#[derive(Clone, Copy)]
struct ShadowSampleGrid {
    width: u32,
    height: u32,
    inset: u32,
    scale: f64,
    half_width: f64,
}

impl ShadowSampleGrid {
    fn new(width: u32, height: u32, radius: f64, sample_budget: usize) -> Option<Self> {
        // The box spans this many physical pixels on either side of each output
        // sample. Expanding the viewport captures source alpha beyond its edge.
        let support = radius + 0.5;
        let width = f64::from(width);
        let height = f64::from(height);
        let area_width = width + 2.0 * support;
        let area_height = height + 2.0 * support;
        let (sampled_w, sampled_h, inset, scale) =
            if (area_width + 2.0) * (area_height + 2.0) <= sample_budget as f64 {
                (
                    (width + support).ceil() + support.ceil(),
                    (height + support).ceil() + support.ceil(),
                    support.ceil(),
                    1.0,
                )
            } else {
                // Each axis may grow by two samples when we round both edges
                // outward. Solve (w*s+2)*(h*s+2) <= budget for the sample scale.
                let room = sample_budget.checked_sub(4)? as f64;
                let linear = 2.0 * (area_width + area_height);
                let scale = 2.0 * room
                    / (linear + (linear * linear + 4.0 * area_width * area_height * room).sqrt());
                let inset = (support * scale).ceil();
                (
                    ((width + support) * scale).ceil() + inset,
                    ((height + support) * scale).ceil() + inset,
                    inset,
                    scale,
                )
            };
        if !scale.is_finite() || scale <= 0.0 {
            return None;
        }
        let width = sampled_w as u32;
        let height = sampled_h as u32;
        let samples = (width as usize).checked_mul(height as usize)?;
        (samples != 0 && samples <= sample_budget).then_some(Self {
            width,
            height,
            inset: inset as u32,
            scale,
            half_width: support * scale,
        })
    }
}

fn render_projected_group_shadow<'a>(
    pixmap: &mut Pixmap,
    group: &'a oxml_layout::GroupElement,
    projection: Transform,
    grid: ShadowSampleGrid,
    color: oxml_layout::Color,
    mask: Option<&Mask>,
    (images, depth, layer_depth): (&mut RasterImageMemo<'a>, usize, usize),
) {
    let Some(mut projected) = Pixmap::new(grid.width, grid.height) else {
        return;
    };
    let scale = grid.scale as f32;
    let inset = grid.inset as f32;
    let capture = projection
        .post_scale(scale, scale)
        .post_translate(inset, inset);
    let clip = if let Some(clip) = &group.clip {
        let Some(path) = build_path(clip) else {
            return;
        };
        let Some(mut mask) = Mask::new(grid.width, grid.height) else {
            return;
        };
        mask.fill_path(&path, fill_rule(clip.fill_rule), true, capture);
        Some(mask)
    } else {
        None
    };
    render_elements_at_depth(
        &mut projected,
        images.fonts,
        &group.children,
        capture,
        clip.as_ref(),
        images,
        depth,
        layer_depth,
    );
    let mut alpha: Vec<_> = projected
        .data()
        .chunks_exact(4)
        .map(|pixel| pixel[3])
        .collect();
    blur_projected_alpha(&mut alpha, grid);
    color_shadow(&mut projected, &alpha, color);
    let inverse_scale = scale.recip();
    pixmap.draw_pixmap(
        0,
        0,
        projected.as_ref(),
        &PixmapPaint {
            quality: tiny_skia::FilterQuality::Bilinear,
            ..PixmapPaint::default()
        },
        Transform::from_translate(-inset, -inset).post_scale(inverse_scale, inverse_scale),
        mask,
    );
}

fn alpha_bounds(layer: &Pixmap) -> Option<(usize, usize, usize, usize)> {
    let width = layer.width() as usize;
    let mut left = width;
    let mut top = layer.height() as usize;
    let mut right = 0;
    let mut bottom = 0;
    let mut found = false;
    for (index, pixel) in layer.data().chunks_exact(4).enumerate() {
        if pixel[3] == 0 {
            continue;
        }
        let x = index % width;
        let y = index / width;
        left = left.min(x);
        top = top.min(y);
        right = right.max(x);
        bottom = bottom.max(y);
        found = true;
    }
    found.then_some((left, top, right, bottom))
}

const MAX_PDF_SHADOW_DIM: f64 = 1024.0;
const PDF_SHADOW_TARGET_SCALE: f64 = 2.0;

/// Rasterize shadow effects on `group` into
/// a tight group-local `(Rect, DecodedImage)` soft-masked RGBA image for PDF
/// embedding. `group_world_transform` is the accumulated transform active inside
/// `group` (`group.transform.then(parent_transform)`), used so
/// `GaussianRectShadow { rotate_with_shape: false, .. }` keeps page/slide axes
/// even when the group is rotated or flipped. Returns `None` when the group has
/// no shadow effects, is transparent, or produces no visible alpha.
pub(crate) fn render_group_shadow_for_pdf(
    group: &oxml_layout::GroupElement,
    fonts: &[oxml_layout::FontData],
    group_world_transform: oxml_layout::Transform,
) -> Option<(oxml_layout::Rect, crate::image::DecodedImage)> {
    if !group.opacity.is_finite() || group.opacity <= 0.0 {
        return None;
    }
    let mut shadow_effects: Vec<Effect> = Vec::new();
    for effect in &group.effects {
        match *effect {
            Effect::OuterShadow { .. } | Effect::TransformedOuterShadow { .. } => {
                shadow_effects.push(effect.clone());
            }
            Effect::GaussianRectShadow {
                bounds,
                dx,
                dy,
                blur,
                color,
                rotate_with_shape,
            } => {
                let a = group_world_transform.a;
                let b = group_world_transform.b;
                let c = group_world_transform.c;
                let d = group_world_transform.d;
                let scale = a.hypot(b);
                let cross_scale = c.hypot(d);
                if ![a, b, c, d, scale, cross_scale]
                    .into_iter()
                    .all(f64::is_finite)
                    || scale == 0.0
                    || (scale - cross_scale).abs() > scale * 1e-6
                    || (a * c + b * d).abs() > scale * scale * 1e-6
                {
                    continue;
                }
                let (local_dx, local_dy) = if rotate_with_shape {
                    (dx, dy)
                } else {
                    let det = a * d - b * c;
                    if !det.is_finite() || det.abs() <= 1e-12 {
                        continue;
                    }
                    (
                        (d * scale * dx - c * scale * dy) / det,
                        (-b * scale * dx + a * scale * dy) / det,
                    )
                };
                shadow_effects.push(Effect::GaussianRectShadow {
                    bounds,
                    dx: local_dx,
                    dy: local_dy,
                    blur,
                    color,
                    rotate_with_shape: true,
                });
            }
            _ => {}
        }
    }
    if shadow_effects.is_empty() {
        return None;
    }

    let mut bounds: Option<(f64, f64, f64, f64)> = None;
    accumulate_elements_bounds(
        &group.children,
        oxml_layout::Transform::IDENTITY,
        &mut bounds,
        0,
    );
    for effect in &shadow_effects {
        if let Effect::GaussianRectShadow { bounds: rect, .. } = effect {
            extend_bounds_rect(&mut bounds, *rect, oxml_layout::Transform::IDENTITY);
        }
    }
    let (mut min_x, mut min_y, mut max_x, mut max_y) = bounds?;
    let source = oxml_layout::Rect {
        x: min_x,
        y: min_y,
        width: max_x - min_x,
        height: max_y - min_y,
    };
    for effect in &shadow_effects {
        if let Effect::TransformedOuterShadow { transform, .. } = effect {
            let projected = transform.transform_rect_bbox(source);
            min_x = min_x.min(projected.x);
            min_y = min_y.min(projected.y);
            max_x = max_x.max(projected.x + projected.width);
            max_y = max_y.max(projected.y + projected.height);
        }
    }
    let mut pad_left = 2.0_f64;
    let mut pad_top = 2.0_f64;
    let mut pad_right = 2.0_f64;
    let mut pad_bottom = 2.0_f64;
    for effect in &shadow_effects {
        let (dx, dy, blur) = match *effect {
            Effect::OuterShadow { dx, dy, blur, .. }
            | Effect::TransformedOuterShadow { dx, dy, blur, .. }
            | Effect::GaussianRectShadow { dx, dy, blur, .. } => (dx, dy, blur.max(0.0)),
            _ => continue,
        };
        if !dx.is_finite() || !dy.is_finite() || !blur.is_finite() {
            continue;
        }
        pad_left = pad_left.max(blur + (-dx).max(0.0) + 2.0);
        pad_top = pad_top.max(blur + (-dy).max(0.0) + 2.0);
        pad_right = pad_right.max(blur + dx.max(0.0) + 2.0);
        pad_bottom = pad_bottom.max(blur + dy.max(0.0) + 2.0);
    }
    min_x -= pad_left;
    min_y -= pad_top;
    max_x += pad_right;
    max_y += pad_bottom;
    let span_w = max_x - min_x;
    let span_h = max_y - min_y;
    if !span_w.is_finite() || !span_h.is_finite() || span_w <= 0.0 || span_h <= 0.0 {
        return None;
    }

    let max_span = span_w.max(span_h);
    let scale = PDF_SHADOW_TARGET_SCALE.min(MAX_PDF_SHADOW_DIM / max_span);
    if !scale.is_finite() || scale <= 0.0 {
        return None;
    }
    let pm_w = (span_w * scale).ceil().clamp(1.0, MAX_PDF_SHADOW_DIM) as u32;
    let pm_h = (span_h * scale).ceil().clamp(1.0, MAX_PDF_SHADOW_DIM) as u32;
    let local_transform = Transform::from_translate(-min_x as f32, -min_y as f32)
        .post_scale(scale as f32, scale as f32);

    let mut layer = Pixmap::new(pm_w, pm_h)?;
    let mut images = RasterImageMemo::new(fonts);
    if shadow_effects
        .iter()
        .any(|e| matches!(e, Effect::OuterShadow { .. }))
    {
        let clip_mask = group
            .clip
            .as_ref()
            .and_then(|clip| build_path(clip).map(|path| (clip.fill_rule, path)))
            .and_then(|(rule, path)| {
                let mut mask = Mask::new(pm_w, pm_h)?;
                mask.fill_path(&path, fill_rule(rule), true, local_transform);
                Some(mask)
            });
        render_elements_at_depth(
            &mut layer,
            fonts,
            &group.children,
            local_transform,
            clip_mask.as_ref(),
            &mut images,
            0,
            0,
        );
    }

    let mut shadow_pm = Pixmap::new(pm_w, pm_h)?;
    render_group_effects(
        &mut shadow_pm,
        &layer,
        group,
        &shadow_effects,
        local_transform,
        None,
        (&mut images, 0, 0),
    );
    let (left, top, right, bottom) = alpha_bounds(&shadow_pm)?;
    let tight_w = right - left + 1;
    let tight_h = bottom - top + 1;
    let pixel_count = tight_w.checked_mul(tight_h)?;
    let mut rgb = Vec::with_capacity(pixel_count.checked_mul(3)?);
    let mut alpha = Vec::with_capacity(pixel_count);
    let full_w = shadow_pm.width() as usize;
    let src = shadow_pm.data();
    for y in top..=bottom {
        let row = &src[(y * full_w + left) * 4..(y * full_w + right + 1) * 4];
        for px in row.chunks_exact(4) {
            let a = px[3];
            alpha.push(a);
            if a == 0 {
                rgb.extend_from_slice(&[0, 0, 0]);
            } else {
                let a16 = u16::from(a);
                let unpre = |c: u8| ((u16::from(c) * 255 + a16 / 2) / a16).min(255) as u8;
                rgb.extend_from_slice(&[unpre(px[0]), unpre(px[1]), unpre(px[2])]);
            }
        }
    }

    let rect = oxml_layout::Rect {
        x: min_x + left as f64 / scale,
        y: min_y + top as f64 / scale,
        width: tight_w as f64 / scale,
        height: tight_h as f64 / scale,
    };
    let decoded = crate::image::DecodedImage {
        data: rgb,
        alpha: Some(alpha),
        width: u32::try_from(tight_w).ok()?,
        height: u32::try_from(tight_h).ok()?,
        color_space: "DeviceRGB",
        is_jpeg: false,
        invert_cmyk: false,
    };
    Some((rect, decoded))
}

fn extend_bounds_point(bounds: &mut Option<(f64, f64, f64, f64)>, x: f64, y: f64) {
    if !x.is_finite() || !y.is_finite() {
        return;
    }
    match bounds {
        Some((min_x, min_y, max_x, max_y)) => {
            *min_x = min_x.min(x);
            *min_y = min_y.min(y);
            *max_x = max_x.max(x);
            *max_y = max_y.max(y);
        }
        None => *bounds = Some((x, y, x, y)),
    }
}

fn extend_bounds_rect(
    bounds: &mut Option<(f64, f64, f64, f64)>,
    rect: oxml_layout::Rect,
    t: oxml_layout::Transform,
) {
    let corners = [
        oxml_layout::Point {
            x: rect.x,
            y: rect.y,
        },
        oxml_layout::Point {
            x: rect.x + rect.width,
            y: rect.y,
        },
        oxml_layout::Point {
            x: rect.x + rect.width,
            y: rect.y + rect.height,
        },
        oxml_layout::Point {
            x: rect.x,
            y: rect.y + rect.height,
        },
    ];
    for pt in corners {
        let p = t.apply(pt);
        extend_bounds_point(bounds, p.x, p.y);
    }
}

fn accumulate_elements_bounds(
    elements: &[PositionedElement],
    transform: oxml_layout::Transform,
    bounds: &mut Option<(f64, f64, f64, f64)>,
    depth: usize,
) {
    if depth >= MAX_ELEMENT_NESTING_DEPTH {
        return;
    }
    for element in elements {
        match element {
            PositionedElement::FilledRect { rect, .. } | PositionedElement::Image { rect, .. } => {
                extend_bounds_rect(bounds, *rect, transform);
            }
            PositionedElement::Line {
                start, end, width, ..
            } => {
                let half = width.max(1.0) * 0.5 + 1.0;
                let rect = oxml_layout::Rect {
                    x: start.x.min(end.x) - half,
                    y: start.y.min(end.y) - half,
                    width: (start.x - end.x).abs() + half * 2.0,
                    height: (start.y - end.y).abs() + half * 2.0,
                };
                extend_bounds_rect(bounds, rect, transform);
            }
            PositionedElement::Path(element) => {
                let pad = element
                    .stroke
                    .as_ref()
                    .map_or(0.0, |s| s.width.max(1.0) * 0.5 + 1.0);
                let mut local: Option<(f64, f64, f64, f64)> = None;
                for cmd in &element.path.commands {
                    match *cmd {
                        oxml_layout::PathCommand::MoveTo(p)
                        | oxml_layout::PathCommand::LineTo(p) => {
                            extend_bounds_point(&mut local, p.x, p.y);
                        }
                        oxml_layout::PathCommand::CurveTo { c1, c2, to } => {
                            extend_bounds_point(&mut local, c1.x, c1.y);
                            extend_bounds_point(&mut local, c2.x, c2.y);
                            extend_bounds_point(&mut local, to.x, to.y);
                        }
                        oxml_layout::PathCommand::Close => {}
                    }
                }
                if let Some((x0, y0, x1, y1)) = local {
                    extend_bounds_rect(
                        bounds,
                        oxml_layout::Rect {
                            x: x0 - pad,
                            y: y0 - pad,
                            width: (x1 - x0) + pad * 2.0,
                            height: (y1 - y0) + pad * 2.0,
                        },
                        transform,
                    );
                }
            }
            PositionedElement::Text(run) => {
                let w: f64 = run.advances.iter().copied().sum();
                let rect = oxml_layout::Rect {
                    x: run.origin.x,
                    y: run.origin.y - run.font_size,
                    width: w.max(run.font_size * 0.5),
                    height: run.font_size * 1.35,
                };
                extend_bounds_rect(bounds, rect, transform);
            }
            PositionedElement::MultilingualText(run) => {
                let w: f64 = run.x_advances.iter().copied().sum();
                let rect = oxml_layout::Rect {
                    x: run.origin.x,
                    y: run.origin.y - run.font_size,
                    width: w.max(run.font_size * 0.5),
                    height: run.font_size * 1.35,
                };
                extend_bounds_rect(bounds, rect, transform);
            }
            PositionedElement::Group(group) => {
                let child_t = group.transform.then(transform);
                accumulate_elements_bounds(&group.children, child_t, bounds, depth + 1);
            }
            PositionedElement::MarkedContent { children, .. } => {
                accumulate_elements_bounds(children, transform, bounds, depth + 1);
            }
            _ => {}
        }
    }
}

fn render_gaussian_rectangle(
    pixmap: &mut Pixmap,
    bounds: oxml_layout::Rect,
    offset: (f64, f64),
    blur: f64,
    color: oxml_layout::Color,
    rotate_with_shape: bool,
    transform: Transform,
) {
    let a = f64::from(transform.sx);
    let b = f64::from(transform.ky);
    let c = f64::from(transform.kx);
    let d = f64::from(transform.sy);
    let scale = a.hypot(b);
    let cross_scale = c.hypot(d);
    let [right, bottom] = [bounds.x + bounds.width, bounds.y + bounds.height];
    if ![
        a,
        b,
        c,
        d,
        scale,
        cross_scale,
        bounds.x,
        bounds.y,
        right,
        bottom,
        offset.0,
        offset.1,
        blur,
        color.r,
        color.g,
        color.b,
        color.a,
    ]
    .into_iter()
    .all(f64::is_finite)
        || bounds.width <= 0.0
        || bounds.height <= 0.0
        || blur < 0.0
        || scale == 0.0
        || (scale - cross_scale).abs() > scale * 1e-6
        || (a * c + b * d).abs() > scale * scale * 1e-6
    {
        return;
    }
    let (dx, dy) = if rotate_with_shape {
        (a * offset.0 + c * offset.1, b * offset.0 + d * offset.1)
    } else {
        (scale * offset.0, scale * offset.1)
    };
    let e = f64::from(transform.tx) + dx;
    let f = f64::from(transform.ty) + dy;
    let radius = blur * scale;
    let physical = oxml_layout::Transform { a, b, c, d, e, f }.transform_rect_bbox(bounds);
    let edges = [
        physical.x - radius,
        physical.y - radius,
        physical.x + physical.width + radius,
        physical.y + physical.height + radius,
    ];
    if !edges.into_iter().all(f64::is_finite) || !e.is_finite() || !f.is_finite() {
        return;
    }
    let color_u8 = |value: f64| (value.clamp(0.0, 1.0) * 255.0).round() as u8;
    let sigma = blur / 3.0;
    if radius == 0.0 || sigma == 0.0 {
        let Some(rect) = tiny_skia::Rect::from_xywh(
            bounds.x as f32,
            bounds.y as f32,
            bounds.width as f32,
            bounds.height as f32,
        ) else {
            return;
        };
        let mut paint = Paint {
            anti_alias: true,
            ..Paint::default()
        };
        paint.set_color_rgba8(
            color_u8(color.r),
            color_u8(color.g),
            color_u8(color.b),
            color_u8(color.a),
        );
        pixmap.fill_rect(
            rect,
            &paint,
            Transform::from_row(
                transform.sx,
                transform.ky,
                transform.kx,
                transform.sy,
                e as f32,
                f as f32,
            ),
            None,
        );
        return;
    }

    let left_px = edges[0].floor().clamp(0.0, f64::from(pixmap.width())) as usize;
    let top_px = edges[1].floor().clamp(0.0, f64::from(pixmap.height())) as usize;
    let right_px = edges[2].ceil().clamp(0.0, f64::from(pixmap.width())) as usize;
    let bottom_px = edges[3].ceil().clamp(0.0, f64::from(pixmap.height())) as usize;
    let stride = pixmap.width() as usize;
    let determinant = a * d - b * c;
    if determinant == 0.0 || !determinant.is_finite() {
        return;
    }
    let alpha = color.a.clamp(0.0, 1.0);
    let rgb = [color.r, color.g, color.b].map(|channel| channel.clamp(0.0, 1.0));
    let pixels = pixmap.data_mut();
    for y in top_px..bottom_px {
        let cy = y as f64 + 0.5;
        for x in left_px..right_px {
            let cx = x as f64 + 0.5;
            if cx < edges[0] || cx >= edges[2] || cy < edges[1] || cy >= edges[3] {
                continue;
            }
            let local_x = (d * (cx - e) - c * (cy - f)) / determinant;
            let local_y = (a * (cy - f) - b * (cx - e)) / determinant;
            let coverage_x = Effect::gaussian_edge_cdf((right - local_x) / sigma)
                - Effect::gaussian_edge_cdf((bounds.x - local_x) / sigma);
            let coverage_y = Effect::gaussian_edge_cdf((bottom - local_y) / sigma)
                - Effect::gaussian_edge_cdf((bounds.y - local_y) / sigma);
            let index = y * stride + x;
            let opacity = (coverage_x * coverage_y * alpha).clamp(0.0, 1.0);
            let source_alpha = color_u8(opacity);
            if source_alpha == 0 {
                continue;
            }
            let pixel = &mut pixels[index * 4..index * 4 + 4];
            let keep = 255 - u16::from(source_alpha);
            for (i, dst) in pixel.iter_mut().enumerate() {
                let src = if i < 3 {
                    (rgb[i] * f64::from(source_alpha)).round() as u16
                } else {
                    u16::from(source_alpha)
                };
                *dst = (src + (u16::from(*dst) * keep + 127) / 255).min(255) as u8;
            }
        }
    }
}

fn box_blur_alpha(alpha: &mut [u8], width: usize, height: usize, radius: usize) {
    if radius == 0 || width == 0 || height == 0 {
        return;
    }
    let mut horizontal = vec![0_u8; alpha.len()];
    let mut prefix = vec![0_u64; width.max(height) + 1];
    let diameter = radius.saturating_mul(2).saturating_add(1) as u64;

    for y in 0..height {
        let row = &alpha[y * width..(y + 1) * width];
        let target = &mut horizontal[y * width..(y + 1) * width];
        prefix[0] = 0;
        for (index, value) in row.iter().enumerate() {
            prefix[index + 1] = prefix[index] + u64::from(*value);
        }
        for (x, target) in target.iter_mut().enumerate() {
            let left = x.saturating_sub(radius);
            let right = (x + radius + 1).min(width);
            *target = ((prefix[right] - prefix[left]) / diameter) as u8;
        }
    }

    for x in 0..width {
        prefix[0] = 0;
        for y in 0..height {
            prefix[y + 1] = prefix[y] + u64::from(horizontal[y * width + x]);
        }
        for y in 0..height {
            let top = y.saturating_sub(radius);
            let bottom = (y + radius + 1).min(height);
            alpha[y * width + x] = ((prefix[bottom] - prefix[top]) / diameter) as u8;
        }
    }
}

fn blur_projected_alpha(alpha: &mut [u8], grid: ShadowSampleGrid) {
    let inner = grid.half_width - 0.5;
    if inner <= 0.0 {
        return;
    }
    let width = grid.width as usize;
    let height = grid.height as usize;
    let radius = inner.floor() as usize;
    let edge_weight = inner.fract();
    if edge_weight == 0.0 {
        box_blur_alpha(alpha, width, height, radius);
        return;
    }

    // Samples are piecewise constant on the reduced grid. Integrate the partial
    // cells at both ends of the box and use the full declared width even when
    // part of the box is outside the captured source.
    let diameter = 2.0 * grid.half_width;
    let box_value = |prefix: &[u64], index: usize| {
        let len = prefix.len() - 1;
        let first = index.saturating_sub(radius);
        let end = (index + radius + 1).min(len);
        let mut sum = (prefix[end] - prefix[first]) as f64;
        if index > radius {
            sum += (prefix[first] - prefix[first - 1]) as f64 * edge_weight;
        }
        if end < len {
            sum += (prefix[end + 1] - prefix[end]) as f64 * edge_weight;
        }
        (sum / diameter) as u8
    };
    let mut horizontal = vec![0_u8; alpha.len()];
    let mut prefix = vec![0_u64; width.max(height) + 1];
    for (row, target) in alpha
        .chunks_exact(width)
        .zip(horizontal.chunks_exact_mut(width))
    {
        for (x, value) in row.iter().enumerate() {
            prefix[x + 1] = prefix[x] + u64::from(*value);
        }
        for (x, pixel) in target.iter_mut().enumerate() {
            *pixel = box_value(&prefix[..=width], x);
        }
    }
    for x in 0..width {
        for y in 0..height {
            prefix[y + 1] = prefix[y] + u64::from(horizontal[y * width + x]);
        }
        for y in 0..height {
            alpha[y * width + x] = box_value(&prefix[..=height], y);
        }
    }
}

fn render_path(
    pixmap: &mut Pixmap,
    path: &LayoutPath,
    fill: Option<&LayoutPaint>,
    stroke: Option<&LayoutStroke>,
    transform: Transform,
    mask: Option<&Mask>,
) {
    let Some(path_geometry) = build_path(path) else {
        return;
    };
    let fill_texture = fill.and_then(grid_texture);
    if let Some(paint) =
        fill.and_then(|paint| raster_paint_with_texture(paint, fill_texture.as_ref()))
    {
        let paint_mask =
            fill.and_then(|paint| gradient_domain_mask(pixmap, paint, transform, mask));
        pixmap.fill_path(
            &path_geometry,
            &paint,
            fill_rule(path.fill_rule),
            transform,
            paint_mask.as_ref().or(mask),
        );
    }
    let stroke_texture = stroke.and_then(|stroke| grid_texture(&stroke.paint));
    if let Some(stroke) = stroke
        && let Some(paint) = raster_paint_with_texture(&stroke.paint, stroke_texture.as_ref())
    {
        let paint_mask = gradient_domain_mask(pixmap, &stroke.paint, transform, mask);
        let stroke = raster_stroke(stroke);
        pixmap.stroke_path(
            &path_geometry,
            &paint,
            &stroke,
            transform,
            paint_mask.as_ref().or(mask),
        );
    }
}

fn build_path(path: &LayoutPath) -> Option<tiny_skia::Path> {
    let mut builder = PathBuilder::new();
    for command in &path.commands {
        match command {
            PathCommand::MoveTo(point) => builder.move_to(point.x as f32, point.y as f32),
            PathCommand::LineTo(point) => builder.line_to(point.x as f32, point.y as f32),
            PathCommand::CurveTo { c1, c2, to } => builder.cubic_to(
                c1.x as f32,
                c1.y as f32,
                c2.x as f32,
                c2.y as f32,
                to.x as f32,
                to.y as f32,
            ),
            PathCommand::Close => builder.close(),
        }
    }
    builder.finish()
}

fn fill_rule(rule: oxml_layout::FillRule) -> FillRule {
    match rule {
        oxml_layout::FillRule::NonZero => FillRule::Winding,
        oxml_layout::FillRule::EvenOdd => FillRule::EvenOdd,
    }
}

fn grid_texture(paint: &LayoutPaint) -> Option<Pixmap> {
    let LayoutPaint::Grid {
        bounds,
        columns,
        rows,
        colors,
    } = paint
    else {
        return None;
    };
    oxml_layout::Paint::grid(*bounds, *columns, *rows, colors.clone())?;
    let mut pixmap = Pixmap::new(u32::from(*columns), u32::from(*rows))?;
    for (pixel, color) in pixmap.pixels_mut().iter_mut().zip(colors) {
        let a = (color.a * 255.0).round() as u8;
        *pixel = tiny_skia::PremultipliedColorU8::from_rgba(
            (color.r * f64::from(a)).round() as u8,
            (color.g * f64::from(a)).round() as u8,
            (color.b * f64::from(a)).round() as u8,
            a,
        )?;
    }
    Some(pixmap)
}

fn raster_paint_with_texture<'a>(
    paint: &LayoutPaint,
    texture: Option<&'a Pixmap>,
) -> Option<Paint<'a>> {
    if let LayoutPaint::Grid {
        bounds,
        columns,
        rows,
        ..
    } = paint
    {
        let texture = texture?;
        let transform = Transform::from_row(
            (bounds.width / f64::from(*columns)) as f32,
            0.0,
            0.0,
            (bounds.height / f64::from(*rows)) as f32,
            bounds.x as f32,
            bounds.y as f32,
        );
        return Some(Paint {
            shader: tiny_skia::Pattern::new(
                texture.as_ref(),
                tiny_skia::SpreadMode::Repeat,
                tiny_skia::FilterQuality::Nearest,
                1.0,
                transform,
            ),
            ..Paint::default()
        });
    }
    raster_paint(paint)
}

fn raster_paint(paint: &LayoutPaint) -> Option<Paint<'static>> {
    match paint {
        LayoutPaint::Solid(color) => Some(solid_paint(*color)),
        LayoutPaint::Linear {
            start, end, stops, ..
        } => {
            let shader = tiny_skia::LinearGradient::new(
                tiny_skia::Point::from_xy(start.x as f32, start.y as f32),
                tiny_skia::Point::from_xy(end.x as f32, end.y as f32),
                gradient_stops(stops),
                tiny_skia::SpreadMode::Pad,
                Transform::identity(),
            )?;
            Some(Paint {
                shader,
                ..Paint::default()
            })
        }
        LayoutPaint::Radial {
            center,
            radius,
            focal,
            stops,
            ..
        } => {
            let shader = tiny_skia::RadialGradient::new(
                tiny_skia::Point::from_xy(focal.x as f32, focal.y as f32),
                0.0,
                tiny_skia::Point::from_xy(center.x as f32, center.y as f32),
                *radius as f32,
                gradient_stops(stops),
                tiny_skia::SpreadMode::Pad,
                Transform::identity(),
            )?;
            Some(Paint {
                shader,
                ..Paint::default()
            })
        }
        LayoutPaint::Tile { .. } | LayoutPaint::Grid { .. } => None,
    }
}

fn gradient_domain_mask(
    pixmap: &Pixmap,
    paint: &LayoutPaint,
    transform: Transform,
    parent: Option<&Mask>,
) -> Option<Mask> {
    let path = match paint {
        LayoutPaint::Linear {
            start, end, extend, ..
        } if *extend != (true, true) => linear_domain_path(
            pixmap.width(),
            pixmap.height(),
            *start,
            *end,
            *extend,
            transform,
        )?,
        LayoutPaint::Radial {
            center,
            radius,
            extend,
            ..
        } if !extend.1 => build_path(&LayoutPath::ellipse(oxml_layout::Rect {
            x: center.x - radius,
            y: center.y - radius,
            width: radius * 2.0,
            height: radius * 2.0,
        }))?,
        _ => return None,
    };
    let mut domain = match parent {
        Some(parent) => parent.clone(),
        None => Mask::new(pixmap.width(), pixmap.height())?,
    };
    if parent.is_some() {
        domain.intersect_path(&path, FillRule::Winding, true, transform);
    } else {
        domain.fill_path(&path, FillRule::Winding, true, transform);
    }
    Some(domain)
}

fn linear_domain_path(
    width: u32,
    height: u32,
    start: oxml_layout::Point,
    end: oxml_layout::Point,
    extend: (bool, bool),
    transform: Transform,
) -> Option<tiny_skia::Path> {
    let inverse = transform.invert()?;
    let mut corners = [
        tiny_skia::Point::from_xy(0.0, 0.0),
        tiny_skia::Point::from_xy(width as f32, 0.0),
        tiny_skia::Point::from_xy(width as f32, height as f32),
        tiny_skia::Point::from_xy(0.0, height as f32),
    ];
    inverse.map_points(&mut corners);

    let dx = (end.x - start.x) as f32;
    let dy = (end.y - start.y) as f32;
    let length_squared = dx * dx + dy * dy;
    if !length_squared.is_finite() || length_squared <= f32::EPSILON {
        return None;
    }
    let length = length_squared.sqrt();
    let normal_x = -dy / length;
    let normal_y = dx / length;
    let mut min_t = f32::INFINITY;
    let mut max_t = f32::NEG_INFINITY;
    let mut min_normal = f32::INFINITY;
    let mut max_normal = f32::NEG_INFINITY;
    for corner in corners {
        let x = corner.x - start.x as f32;
        let y = corner.y - start.y as f32;
        let t = (x * dx + y * dy) / length_squared;
        let normal = x * normal_x + y * normal_y;
        min_t = min_t.min(t);
        max_t = max_t.max(t);
        min_normal = min_normal.min(normal);
        max_normal = max_normal.max(normal);
    }
    let min_t = if extend.0 { min_t - 1.0 } else { 0.0 };
    let max_t = if extend.1 { max_t + 1.0 } else { 1.0 };
    let min_normal = min_normal - 1.0;
    let max_normal = max_normal + 1.0;
    let point = |t: f32, normal: f32| {
        tiny_skia::Point::from_xy(
            start.x as f32 + dx * t + normal_x * normal,
            start.y as f32 + dy * t + normal_y * normal,
        )
    };
    let mut builder = PathBuilder::new();
    let first = point(min_t, min_normal);
    builder.move_to(first.x, first.y);
    for corner in [
        point(max_t, min_normal),
        point(max_t, max_normal),
        point(min_t, max_normal),
    ] {
        builder.line_to(corner.x, corner.y);
    }
    builder.close();
    builder.finish()
}

fn gradient_stops(stops: &[oxml_layout::GradientStop]) -> Vec<tiny_skia::GradientStop> {
    let mut normalized: Vec<(f64, oxml_layout::Color)> = stops
        .iter()
        .map(|stop| {
            let offset = if stop.offset.is_nan() {
                0.0
            } else {
                stop.offset.clamp(0.0, 1.0)
            };
            (offset, stop.color)
        })
        .collect();
    normalized.sort_by(|left, right| left.0.total_cmp(&right.0));

    let mut deduplicated: Vec<(f64, oxml_layout::Color)> = Vec::with_capacity(normalized.len());
    for stop in normalized {
        if let Some(previous) = deduplicated.last_mut()
            && previous.0 == stop.0
        {
            *previous = stop;
        } else {
            deduplicated.push(stop);
        }
    }

    deduplicated
        .into_iter()
        .map(|(offset, color)| tiny_skia::GradientStop::new(offset as f32, skia_color(color)))
        .collect()
}

fn solid_paint(color: oxml_layout::Color) -> Paint<'static> {
    let mut paint = Paint::default();
    paint.set_color_rgba8(
        (color.r.clamp(0.0, 1.0) * 255.0) as u8,
        (color.g.clamp(0.0, 1.0) * 255.0) as u8,
        (color.b.clamp(0.0, 1.0) * 255.0) as u8,
        (color.a.clamp(0.0, 1.0) * 255.0) as u8,
    );
    paint
}

fn skia_color(color: oxml_layout::Color) -> tiny_skia::Color {
    tiny_skia::Color::from_rgba(
        color.r.clamp(0.0, 1.0) as f32,
        color.g.clamp(0.0, 1.0) as f32,
        color.b.clamp(0.0, 1.0) as f32,
        color.a.clamp(0.0, 1.0) as f32,
    )
    .unwrap_or(tiny_skia::Color::TRANSPARENT)
}

fn raster_stroke(stroke: &LayoutStroke) -> Stroke {
    Stroke {
        width: stroke.width as f32,
        line_cap: match stroke.cap {
            LineCap::Butt => tiny_skia::LineCap::Butt,
            LineCap::Round => tiny_skia::LineCap::Round,
            LineCap::Square => tiny_skia::LineCap::Square,
        },
        line_join: match stroke.join {
            LineJoin::Miter => tiny_skia::LineJoin::Miter,
            LineJoin::Round => tiny_skia::LineJoin::Round,
            LineJoin::Bevel => tiny_skia::LineJoin::Bevel,
        },
        dash: stroke.dash.as_ref().and_then(|dash| {
            StrokeDash::new(dash.iter().map(|value| *value as f32).collect(), 0.0)
        }),
        ..Stroke::default()
    }
}

fn layout_transform(transform: oxml_layout::Transform) -> Transform {
    Transform::from_row(
        transform.a as f32,
        transform.b as f32,
        transform.c as f32,
        transform.d as f32,
        transform.e as f32,
        transform.f as f32,
    )
}

/// Render a glyph run by extracting glyph outlines from the font.
fn render_glyph_run(
    pixmap: &mut Pixmap,
    glyph_run: &oxml_layout::GlyphRun,
    font_data: &oxml_layout::FontData,
    transform: Transform,
    mask: Option<&Mask>,
) {
    render_positioned_glyph_run(pixmap, glyph_run, font_data, transform, mask, &[], &[], &[]);
}

#[allow(clippy::too_many_arguments)]
fn render_positioned_glyph_run(
    pixmap: &mut Pixmap,
    glyph_run: &oxml_layout::GlyphRun,
    font_data: &oxml_layout::FontData,
    transform: Transform,
    mask: Option<&Mask>,
    x_offsets: &[f64],
    y_offsets: &[f64],
    y_advances: &[f64],
) {
    let Some(face) = crate::font::instanced_face(font_data) else {
        return;
    };

    let upem = face.units_per_em() as f64;
    let scale = glyph_run.font_size / upem;
    let scale_x = scale
        * glyph_run
            .horizontal_scale
            .filter(|s| s.is_finite() && *s > 0.0)
            .unwrap_or(1.0);

    let mut paint = Paint::default();
    paint.set_color_rgba8(
        (glyph_run.color.r * 255.0) as u8,
        (glyph_run.color.g * 255.0) as u8,
        (glyph_run.color.b * 255.0) as u8,
        (glyph_run.color.a * 255.0) as u8,
    );
    paint.anti_alias = true;

    let mut x = glyph_run.origin.x;
    let mut y = glyph_run.origin.y;

    for (i, &glyph_id) in glyph_run.glyph_ids.iter().enumerate() {
        let gid = ttf_parser::GlyphId(glyph_id);

        // Build path from glyph outline
        let mut builder = GlyphPathBuilder::new();
        if face.outline_glyph(gid, &mut builder).is_some()
            && let Some(path) = builder.finish()
        {
            // Transform: translate to glyph position, scale from font units to points,
            // and flip Y (font coordinates are Y-up, pixmap is Y-down)
            let position_x = x + x_offsets.get(i).copied().unwrap_or(0.0);
            let position_y = y - y_offsets.get(i).copied().unwrap_or(0.0);
            let glyph_transform = if font_data.synthetic_italic {
                transform
                    .pre_translate(glyph_run.origin.x as f32, glyph_run.origin.y as f32)
                    .pre_concat(Transform::from_row(1.0, 0.0, -0.212_556_56, 1.0, 0.0, 0.0))
                    .pre_translate(
                        (position_x - glyph_run.origin.x) as f32,
                        (position_y - glyph_run.origin.y) as f32,
                    )
            } else {
                transform.pre_translate(position_x as f32, position_y as f32)
            };
            let outline_transform = glyph_transform.pre_scale(scale_x as f32, -(scale as f32));
            pixmap.fill_path(&path, &paint, FillRule::Winding, outline_transform, mask);
            if font_data.synthetic_bold
                && let Some(path) =
                    path.transform(Transform::from_scale(scale_x as f32, scale as f32))
            {
                // Round joins use a fixed path-unit tolerance in tiny-skia.
                // Stroke in points so the tolerance matches other painted paths.
                let stroke = Stroke {
                    width: (glyph_run.font_size / 24.0) as f32,
                    line_cap: tiny_skia::LineCap::Round,
                    line_join: tiny_skia::LineJoin::Round,
                    ..Stroke::default()
                };
                pixmap.stroke_path(
                    &path,
                    &paint,
                    &stroke,
                    glyph_transform.pre_scale(1.0, -1.0),
                    mask,
                );
            }
        }

        if i < glyph_run.advances.len() {
            x += glyph_run.advances[i];
        }
        y -= y_advances.get(i).copied().unwrap_or(0.0);
    }
}

/// Convert a glyph outline to a tiny-skia Path.
struct GlyphPathBuilder {
    pb: PathBuilder,
}

impl GlyphPathBuilder {
    fn new() -> Self {
        GlyphPathBuilder {
            pb: PathBuilder::new(),
        }
    }

    fn finish(self) -> Option<tiny_skia::Path> {
        self.pb.finish()
    }
}

impl ttf_parser::OutlineBuilder for GlyphPathBuilder {
    fn move_to(&mut self, x: f32, y: f32) {
        self.pb.move_to(x, y);
    }

    fn line_to(&mut self, x: f32, y: f32) {
        self.pb.line_to(x, y);
    }

    fn quad_to(&mut self, x1: f32, y1: f32, x: f32, y: f32) {
        self.pb.quad_to(x1, y1, x, y);
    }

    fn curve_to(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, x: f32, y: f32) {
        self.pb.cubic_to(x1, y1, x2, y2, x, y);
    }

    fn close(&mut self) {
        self.pb.close();
    }
}

/// Render an image onto the pixmap.
fn render_image<'a>(
    pixmap: &mut Pixmap,
    rect: &oxml_layout::Rect,
    data: &'a Arc<[u8]>,
    content_type: &'a str,
    transform: Transform,
    mask: Option<&Mask>,
    images: &mut RasterImageMemo<'a>,
) {
    let Some(img_pixmap) = images.image(data, content_type) else {
        return;
    };
    let (width, height) = (img_pixmap.width(), img_pixmap.height());

    // Calculate the transform to position and scale the image. Prepared
    // pixels never have a zero dimension.
    let sx = rect.width as f32 / width as f32;
    let sy = rect.height as f32 / height as f32;

    let img_transform = transform
        .pre_translate(rect.x as f32, rect.y as f32)
        .pre_scale(sx, sy);

    let pattern = tiny_skia::Pattern::new(
        (*img_pixmap).as_ref(),
        tiny_skia::SpreadMode::Pad,
        tiny_skia::FilterQuality::Bilinear,
        1.0,
        Transform::identity(),
    );

    let paint = Paint {
        shader: pattern,
        ..Paint::default()
    };

    let fill_rect = tiny_skia::Rect::from_xywh(0.0, 0.0, width as f32, height as f32);
    if let Some(fill_rect) = fill_rect {
        pixmap.fill_rect(fill_rect, &paint, img_transform, mask);
    }
}

/// The current decode and RGBA conversion of one image, factored from its
/// paint. Zero or oversized decoded dimensions are refused before RGBA
/// allocation.
pub(crate) fn prepare_image_pixmap(
    data: &[u8],
    route: crate::image::ImageDecodeRoute,
    fonts: &[oxml_layout::FontData],
) -> Option<Pixmap> {
    let decoded = crate::image::decode_selected_image_with_fonts(data, route, fonts)?;
    if decoded.width == 0 || decoded.height == 0 {
        return None;
    }
    let pixel_count = usize::try_from(decoded.width)
        .ok()?
        .checked_mul(usize::try_from(decoded.height).ok()?)?;
    if pixel_count > crate::image::MAX_RASTER_PIXELS {
        return None;
    }
    let rgba_capacity = pixel_count.checked_mul(4)?;

    // Create a pixmap from the decoded image data
    if decoded.is_jpeg {
        decode_jpeg_pixmap(data, decoded.width, decoded.height)
    } else if decoded.color_space == "DeviceRGB" {
        // Convert RGB to RGBA
        let mut rgba = Vec::with_capacity(rgba_capacity);
        if let Some(alpha) = &decoded.alpha {
            for (rgb, &a) in decoded.data.chunks_exact(3).zip(alpha.iter()) {
                let color = tiny_skia::ColorU8::from_rgba(rgb[0], rgb[1], rgb[2], a).premultiply();
                rgba.extend_from_slice(&[color.red(), color.green(), color.blue(), color.alpha()]);
            }
        } else {
            for rgb in decoded.data.chunks_exact(3) {
                rgba.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
            }
        }
        let size = tiny_skia::IntSize::from_wh(decoded.width, decoded.height);
        size.and_then(|s| Pixmap::from_vec(rgba, s))
    } else if decoded.color_space == "DeviceGray" {
        // Convert grayscale (with optional tRNS / soft-mask alpha) to premultiplied RGBA
        let mut rgba = Vec::with_capacity(rgba_capacity);
        if let Some(alpha) = &decoded.alpha {
            for (&gray, &a) in decoded.data.iter().zip(alpha.iter()) {
                let color = tiny_skia::ColorU8::from_rgba(gray, gray, gray, a).premultiply();
                rgba.extend_from_slice(&[color.red(), color.green(), color.blue(), color.alpha()]);
            }
        } else {
            for &gray in &decoded.data {
                rgba.push(gray);
                rgba.push(gray);
                rgba.push(gray);
                rgba.push(255);
            }
        }
        let size = tiny_skia::IntSize::from_wh(decoded.width, decoded.height);
        size.and_then(|s| Pixmap::from_vec(rgba, s))
    } else {
        None
    }
}

/// One public raster operation's most recent successful image preparation.
/// A hit needs the same MIME, route and immutable bytes. A failure is never
/// stored and leaves the earlier success in place.
struct RasterImageMemo<'a> {
    fonts: &'a [oxml_layout::FontData],
    recent: Option<RasterImageEntry<'a>>,
}

struct RasterImageEntry<'a> {
    source: &'a Arc<[u8]>,
    content_type: &'a str,
    route: crate::image::ImageDecodeRoute,
    pixels: Arc<Pixmap>,
}

impl<'a> RasterImageMemo<'a> {
    fn new(fonts: &'a [oxml_layout::FontData]) -> Self {
        Self {
            fonts,
            recent: None,
        }
    }

    fn image(&mut self, data: &'a Arc<[u8]>, content_type: &'a str) -> Option<Arc<Pixmap>> {
        let route = crate::image::image_decode_route(data, content_type);
        if let Some(entry) = &self.recent
            && entry.route == route
            && entry.content_type == content_type
            && (Arc::ptr_eq(entry.source, data) || **entry.source == **data)
        {
            return Some(Arc::clone(&entry.pixels));
        }
        #[cfg(test)]
        fx301_raster_count(|counts| counts.preparations += 1);
        let pixels = Arc::new(prepare_image_pixmap(data, route, self.fonts)?);
        #[cfg(test)]
        fx301_raster_count(|counts| {
            counts.live_bytes += pixels.data().len();
            counts.peak_live_bytes = counts.peak_live_bytes.max(counts.live_bytes);
        });
        self.recent = Some(RasterImageEntry {
            source: data,
            content_type,
            route,
            pixels: Arc::clone(&pixels),
        });
        Some(pixels)
    }
}

#[cfg(test)]
impl Drop for RasterImageEntry<'_> {
    fn drop(&mut self) {
        let bytes = self.pixels.data().len();
        fx301_raster_count(|counts| counts.live_bytes = counts.live_bytes.saturating_sub(bytes));
    }
}

/// Raster memo observations of one installed F-X305 probe, which caller and
/// worker jobs of one test share.
#[cfg(test)]
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) struct Fx301RasterCounts {
    pub(crate) preparations: usize,
    pub(crate) live_bytes: usize,
    pub(crate) peak_live_bytes: usize,
}

#[cfg(test)]
static FX301_RASTER_COUNTS: std::sync::Mutex<Vec<(usize, Fx301RasterCounts)>> =
    std::sync::Mutex::new(Vec::new());

#[cfg(test)]
fn fx301_raster_count(update: impl FnOnce(&mut Fx301RasterCounts)) {
    let Some(probe) = crate::fx305_probe() else {
        return;
    };
    let key = Arc::as_ptr(&probe) as usize;
    let mut counts = FX301_RASTER_COUNTS.lock().unwrap();
    // Only a probe registered by an F-X301 control records, so another test's
    // probe, or a later probe at a reused address, never pollutes a count.
    if let Some(index) = counts.iter().position(|(owner, _)| *owner == key) {
        update(&mut counts[index].1);
    }
}

/// Start recording observations under `probe` while it is alive.
#[cfg(test)]
pub(crate) fn fx301_register_raster_counts(probe: &crate::Fx305Probe) {
    let key = std::ptr::from_ref(probe) as usize;
    let mut counts = FX301_RASTER_COUNTS.lock().unwrap();
    counts.retain(|(owner, _)| *owner != key);
    counts.push((key, Fx301RasterCounts::default()));
}

/// Take and clear the observations recorded under `probe`.
#[cfg(test)]
pub(crate) fn fx301_take_raster_counts(probe: &crate::Fx305Probe) -> Fx301RasterCounts {
    let key = std::ptr::from_ref(probe) as usize;
    let mut counts = FX301_RASTER_COUNTS.lock().unwrap();
    counts
        .iter()
        .position(|(owner, _)| *owner == key)
        .map(|index| counts.swap_remove(index).1)
        .unwrap_or_default()
}

fn decode_jpeg_pixmap(data: &[u8], width: u32, height: u32) -> Option<Pixmap> {
    if width == 0 || height == 0 {
        return None;
    }
    let pixel_count = usize::try_from(width)
        .ok()?
        .checked_mul(usize::try_from(height).ok()?)?;
    if pixel_count > crate::image::MAX_RASTER_PIXELS {
        return None;
    }
    let probe_options = DecoderOptions::default()
        .set_max_width(usize::try_from(width).ok()?)
        .set_max_height(usize::try_from(height).ok()?);
    let mut header_decoder = JpegDecoder::new_with_options(ZCursor::new(data), probe_options);
    header_decoder.decode_headers().ok()?;
    let is_four_channel = header_decoder
        .info()
        .is_some_and(|info| info.components == 4);
    let out_cs = if is_four_channel {
        match header_decoder.input_colorspace() {
            Some(ColorSpace::CMYK) => ColorSpace::CMYK,
            Some(ColorSpace::YCCK) => ColorSpace::YCCK,
            _ => ColorSpace::RGBA,
        }
    } else {
        ColorSpace::RGBA
    };
    let max_w = usize::try_from(width).ok()?;
    let max_h = usize::try_from(height).ok()?;
    let options = DecoderOptions::default()
        .jpeg_set_out_colorspace(out_cs)
        .set_max_width(max_w)
        .set_max_height(max_h);
    let mut decoder = JpegDecoder::new_with_options(ZCursor::new(data), options);
    let decoded = match decoder.decode() {
        Ok(bytes) => bytes,
        Err(_) if out_cs == ColorSpace::RGBA => {
            // `zune-jpeg` rejects `RGB -> RGBA` on 3-channel Adobe APP14 RGB
            // JPEGs while decoding them cleanly with `ColorSpace::RGB`.
            let rgb_options = DecoderOptions::default()
                .jpeg_set_out_colorspace(ColorSpace::RGB)
                .set_max_width(max_w)
                .set_max_height(max_h);
            decoder = JpegDecoder::new_with_options(ZCursor::new(data), rgb_options);
            decoder.decode().ok()?
        }
        Err(_) => return None,
    };
    let (decoded_width, decoded_height) = decoder.dimensions()?;
    if decoded_width != width as usize || decoded_height != height as usize {
        return None;
    }
    let rgba = match out_cs {
        ColorSpace::CMYK | ColorSpace::YCCK => {
            if decoded.len() != pixel_count.checked_mul(4)? {
                return None;
            }
            let adobe_inverted =
                out_cs == ColorSpace::YCCK || crate::image::jpeg_has_adobe_app14(data);
            let mut out = Vec::with_capacity(decoded.len());
            for chunk in decoded.chunks_exact(4) {
                let (c, m, y, k) = if out_cs == ColorSpace::YCCK {
                    // Adobe YCCK stores YCbCr(C_ink, M_ink, Y_ink) and K_inv = 255 - K_ink.
                    let yy = f32::from(chunk[0]);
                    let cb = f32::from(chunk[1]) - 128.0;
                    let cr = f32::from(chunk[2]) - 128.0;
                    let c_ink = (yy + 1.402 * cr).round().clamp(0.0, 255.0) as u16;
                    let m_ink = (yy - 0.344_136 * cb - 0.714_136 * cr)
                        .round()
                        .clamp(0.0, 255.0) as u16;
                    let y_ink = (yy + 1.772 * cb).round().clamp(0.0, 255.0) as u16;
                    (255 - c_ink, 255 - m_ink, 255 - y_ink, u16::from(chunk[3]))
                } else if adobe_inverted {
                    (
                        u16::from(chunk[0]),
                        u16::from(chunk[1]),
                        u16::from(chunk[2]),
                        u16::from(chunk[3]),
                    )
                } else {
                    (
                        u16::from(255 - chunk[0]),
                        u16::from(255 - chunk[1]),
                        u16::from(255 - chunk[2]),
                        u16::from(255 - chunk[3]),
                    )
                };
                out.push(((c * k + 127) / 255) as u8);
                out.push(((m * k + 127) / 255) as u8);
                out.push(((y * k + 127) / 255) as u8);
                out.push(255);
            }
            out
        }
        _ => {
            if decoded.len() == pixel_count.checked_mul(4)? {
                decoded
            } else if decoded.len() == pixel_count.checked_mul(3)? {
                let mut out = Vec::with_capacity(pixel_count.checked_mul(4)?);
                for rgb in decoded.chunks_exact(3) {
                    out.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
                }
                out
            } else {
                return None;
            }
        }
    };
    let size = tiny_skia::IntSize::from_wh(width, height)?;
    Pixmap::from_vec(rgba, size)
}

#[cfg(test)]
mod tests {
    use std::io::Cursor;

    use super::{
        RasterFormat, RasterOptions, RasterOutput, decode_jpeg_pixmap, render_page_to_pixmap,
        render_pages,
    };
    use oxml_layout::{
        Color, Effect, FillRule, GradientStop, GroupElement, LayoutResult, MediaId, PageFrame,
        Paint, Path, PathCommand, PathElement, Point, PositionedElement, Rect, Stroke, Transform,
    };

    // Source-built, two-glyph TrueType font. A is a known rectangle, with
    // unchanged600-unit advance and an optional single ital/slnt gvar tuple.
    // Independent hb-subset14.4 instances prove the selected top points shift
    // by140units. No production outline renderer generates the expected path.
    fn fx195_axis_font(axis: Option<[u8; 4]>) -> Vec<u8> {
        let mut head = vec![0; 54];
        head[0..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
        head[4..8].copy_from_slice(&0x0001_0000u32.to_be_bytes());
        head[12..16].copy_from_slice(&0x5f0f_3cf5u32.to_be_bytes());
        head[18..20].copy_from_slice(&1000u16.to_be_bytes());
        for (offset, value) in [(36, 50i16), (38, 0), (40, 590), (42, 700), (50, 1)] {
            head[offset..offset + 2].copy_from_slice(&value.to_be_bytes());
        }
        let mut hhea = vec![0; 36];
        hhea[0..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
        for (offset, value) in [(4, 800i16), (6, -200), (10, 600), (18, 1), (34, 2)] {
            hhea[offset..offset + 2].copy_from_slice(&value.to_be_bytes());
        }
        let mut maxp = vec![0; 32];
        maxp[0..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
        for (offset, value) in [(4, 2u16), (6, 4), (8, 1)] {
            maxp[offset..offset + 2].copy_from_slice(&value.to_be_bytes());
        }
        let mut glyf = Vec::new();
        for value in [1i16, 50, 0, 450, 700, 3, 0] {
            glyf.extend_from_slice(&value.to_be_bytes());
        }
        glyf.extend_from_slice(&[1; 4]); // Four on-curve points.
        for value in [50i16, 400, 0, -400, 0, 0, 700, 0] {
            glyf.extend_from_slice(&value.to_be_bytes());
        }
        while !glyf.len().is_multiple_of(4) {
            glyf.push(0);
        }
        let mut cmap = vec![0, 0, 0, 1, 0, 3, 0, 1, 0, 0, 0, 12];
        for value in [
            4u16, 32, 0, 4, 4, 1, 0, 65, 65535, 0, 65, 65535, 65472, 1, 0, 0,
        ] {
            cmap.extend_from_slice(&value.to_be_bytes());
        }
        let mut names = Vec::new();
        let mut strings = Vec::new();
        for (id, value) in [
            (1u16, "FX195Axis"),
            (2, "Regular"),
            (4, "FX195Axis Regular"),
            (6, "FX195Axis-Regular"),
            (256, "Axis"),
        ] {
            let text: Vec<u8> = value.encode_utf16().flat_map(u16::to_be_bytes).collect();
            for value in [3, 1, 0x409, id, text.len() as u16, strings.len() as u16] {
                names.extend_from_slice(&value.to_be_bytes());
            }
            strings.extend_from_slice(&text);
        }
        let mut name = vec![0, 0, 0, 5, 0, 66];
        name.extend(names);
        name.extend(strings);
        let mut os2 = vec![0; 78];
        for (offset, value) in [
            (2, 600i16),
            (4, 400),
            (6, 5),
            (62, 64),
            (64, 65),
            (66, 65),
            (68, 800),
            (70, -200),
            (74, 800),
            (76, 200),
        ] {
            os2[offset..offset + 2].copy_from_slice(&value.to_be_bytes());
        }
        let mut post = vec![0; 32];
        post[0..4].copy_from_slice(&0x0003_0000u32.to_be_bytes());
        let mut tables = vec![
            (*b"head", head),
            (*b"hhea", hhea),
            (*b"maxp", maxp),
            (*b"glyf", glyf),
            (*b"cmap", cmap),
            (*b"name", name),
            (*b"OS/2", os2),
            (*b"post", post),
            (*b"hmtx", vec![2, 88, 0, 0, 2, 88, 0, 50]),
            (*b"loca", vec![0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 36]),
        ];
        if let Some(axis) = axis {
            let ital = axis == *b"ital";
            assert!(ital || axis == *b"slnt");
            let mut fvar = Vec::new();
            for value in [1u16, 0, 16, 2, 1, 20, 0, 8] {
                fvar.extend_from_slice(&value.to_be_bytes());
            }
            fvar.extend_from_slice(&axis);
            for value in [
                if ital { 0i32 } else { -12 * 65536 },
                0,
                if ital { 65536 } else { 0 },
            ] {
                fvar.extend_from_slice(&value.to_be_bytes());
            }
            fvar.extend_from_slice(&[0, 0, 1, 0]); // Flags and nameID256.
            // Glyph0 has no tuple. Glyph1 changes the top two x coordinates,
            // leaving y and the four phantom metric points unchanged.
            let mut gvar = vec![
                0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 2, 0, 1, 0, 0, 0, 32, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 28, 0, 1, 0, 10, 0, 18, 128, 0,
            ];
            gvar.extend_from_slice(&(if ital { 16384i16 } else { -16384 }).to_be_bytes());
            gvar.push(0x47); // Eight signed-word x deltas, all points.
            for value in [0i16, 0, 140, 140, 0, 0, 0, 0] {
                gvar.extend_from_slice(&value.to_be_bytes());
            }
            gvar.push(0x87); // Eight zero y deltas.
            tables.push((*b"fvar", fvar));
            tables.push((*b"gvar", gvar));
        }
        tables.sort_by_key(|(tag, _)| *tag);
        let count = tables.len() as u16;
        let power = 1u16 << (15 - count.leading_zeros());
        let mut font = Vec::from(0x0001_0000u32.to_be_bytes());
        for value in [
            count,
            power * 16,
            power.trailing_zeros() as u16,
            count * 16 - power * 16,
        ] {
            font.extend_from_slice(&value.to_be_bytes());
        }
        font.resize(12 + tables.len() * 16, 0);
        let mut head_offset = 0;
        for (index, (tag, mut table)) in tables.into_iter().enumerate() {
            let length = table.len();
            let offset = font.len();
            if tag == *b"head" {
                head_offset = offset;
            }
            while !table.len().is_multiple_of(4) {
                table.push(0);
            }
            let checksum = table.chunks_exact(4).fold(0u32, |sum, word| {
                sum.wrapping_add(u32::from_be_bytes(word.try_into().unwrap()))
            });
            let record = 12 + index * 16;
            font[record..record + 4].copy_from_slice(&tag);
            for (field, value) in [(4, checksum), (8, offset as u32), (12, length as u32)] {
                font[record + field..record + field + 4].copy_from_slice(&value.to_be_bytes());
            }
            font.extend(table);
        }
        let checksum = font.chunks_exact(4).fold(0u32, |sum, word| {
            sum.wrapping_add(u32::from_be_bytes(word.try_into().unwrap()))
        });
        font[head_offset + 8..head_offset + 12]
            .copy_from_slice(&0xb1b0_afbau32.wrapping_sub(checksum).to_be_bytes());
        font
    }

    #[test]
    fn fx195_italic_axes_render_independently_known_slanted_geometry() {
        let mut mismatches = Vec::new();
        for axis in [*b"ital", *b"slnt"] {
            let bytes = fx195_axis_font(Some(axis));
            let face = ttf_parser::Face::parse(&bytes, 0).unwrap();
            assert!(face.is_variable());
            assert_eq!(face.glyph_index('A'), Some(ttf_parser::GlyphId(1)));
            assert_eq!(face.glyph_hor_advance(ttf_parser::GlyphId(1)), Some(600));
            let mut fonts =
                oxml_layout::FontManager::new_with_fonts(vec![("FX195 axis".into(), bytes)]);
            let id = fonts.resolve_font(Some("FX195 axis"), false, true).unwrap();
            let shaped = fonts.shape_text(id, "A", 125.0).unwrap();
            assert_eq!(shaped.width, 75.0);
            let run = oxml_layout::GlyphRun {
                origin: Point { x: 10.0, y: 100.0 },
                font_id: id,
                font_size: 125.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text: "A".into(),
                source: None,
                color: Color::BLACK,
                bold: false,
                italic: true,
                field_kind: None,
                field_source: None,
                tab_aligned: None,
                horizontal_scale: None,
                note: None,
                note_reference_source: None,
            };
            let actual = render_page_to_pixmap(
                &PageFrame::new(1, 120.0, 120.0, vec![PositionedElement::Text(run)]),
                &fonts.all_font_data(),
                144.0,
            )
            .unwrap();
            let expected = PositionedElement::Path(PathElement {
                path: Path {
                    commands: vec![
                        PathCommand::MoveTo(Point { x: 16.25, y: 100.0 }),
                        PathCommand::LineTo(Point { x: 66.25, y: 100.0 }),
                        PathCommand::LineTo(Point { x: 83.75, y: 12.5 }),
                        PathCommand::LineTo(Point { x: 33.75, y: 12.5 }),
                        PathCommand::Close,
                    ],
                    fill_rule: FillRule::NonZero,
                },
                fill: Some(Paint::Solid(Color::BLACK)),
                stroke: None,
            });
            let expected =
                render_page_to_pixmap(&PageFrame::new(1, 120.0, 120.0, vec![expected]), &[], 144.0)
                    .unwrap();
            let differing_bytes = actual
                .data()
                .iter()
                .zip(expected.data())
                .filter(|(a, b)| a != b)
                .count();
            if differing_bytes != 0 {
                mismatches.push((axis, differing_bytes));
            }
        }
        assert!(
            mismatches.is_empty(),
            "selected axis geometry mismatches {mismatches:?}"
        );
    }

    #[test]
    fn fx195_regular_only_styles_match_analytic_synthesis_geometry() {
        let bytes = fx195_axis_font(None);
        let face = ttf_parser::Face::parse(&bytes, 0).unwrap();
        assert!(!face.is_variable());
        assert!(!face.is_bold());
        assert!(!face.is_italic());
        assert_eq!(face.glyph_hor_advance(ttf_parser::GlyphId(1)), Some(600));
        let mut fonts =
            oxml_layout::FontManager::new_with_fonts(vec![("FX195 rectangle".into(), bytes)]);
        let mut mismatches = Vec::new();
        for (bold, italic) in [(false, false), (true, false), (false, true), (true, true)] {
            let id = fonts
                .resolve_font(Some("FX195 rectangle"), bold, italic)
                .unwrap();
            let shaped = fonts.shape_text(id, "A", 125.0).unwrap();
            assert_eq!(
                shaped.width, 75.0,
                "synthesis must preserve the independent advance"
            );
            let run = oxml_layout::GlyphRun {
                origin: Point { x: 10.0, y: 100.0 },
                font_id: id,
                font_size: 125.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text: "A".into(),
                source: None,
                color: Color::BLACK,
                bold,
                italic,
                field_kind: None,
                field_source: None,
                tab_aligned: None,
                horizontal_scale: None,
                note: None,
                note_reference_source: None,
            };
            let actual = render_page_to_pixmap(
                &PageFrame::new(1, 120.0, 120.0, vec![PositionedElement::Text(run)]),
                &fonts.all_font_data(),
                144.0,
            )
            .unwrap();
            let stroke = bold.then(|| Stroke {
                paint: Paint::Solid(Color::BLACK),
                width: 125.0 / 24.0,
                cap: oxml_layout::LineCap::Round,
                join: oxml_layout::LineJoin::Round,
                dash: None,
            });
            let rectangle = PositionedElement::Path(PathElement {
                path: Path::rect(Rect {
                    x: 16.25,
                    y: 12.5,
                    width: 50.0,
                    height: 87.5,
                }),
                fill: Some(Paint::Solid(Color::BLACK)),
                stroke,
            });
            // The analytic transform fixes baseline100 while shifting higher
            // points right by tan(12deg) times their baseline distance. Stroke
            // is transformed with the same outline, including round joins.
            let shear = if italic { 0.212_556_561_670_022_1 } else { 0.0 };
            let expected = PositionedElement::Group(GroupElement {
                transform: Transform {
                    c: -shear,
                    e: 100.0 * shear,
                    ..Transform::IDENTITY
                },
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children: vec![rectangle],
            });
            let expected =
                render_page_to_pixmap(&PageFrame::new(1, 120.0, 120.0, vec![expected]), &[], 144.0)
                    .unwrap();
            // One8-bit coverage level accommodates different f32 transform
            // evaluation order, without accepting a geometric stroke delta.
            let worst = actual
                .data()
                .iter()
                .zip(expected.data())
                .map(|(a, b)| a.abs_diff(*b))
                .max()
                .unwrap();
            if worst > 1 {
                mismatches.push((bold, italic, worst));
            }
        }
        assert!(
            mismatches.is_empty(),
            "analytic synthesis mismatches {mismatches:?}"
        );
    }

    #[test]
    fn fx195_combined_pdf_synthesis_matches_independent_painted_rectangle() {
        let mut fonts = oxml_layout::FontManager::new_with_fonts(vec![(
            "FX195 rectangle".into(),
            fx195_axis_font(None),
        )]);
        let id = fonts
            .resolve_font(Some("FX195 rectangle"), true, true)
            .unwrap();
        let shaped = fonts.shape_text(id, "A", 125.0).unwrap();
        assert_eq!(shaped.width, 75.0);
        let run = oxml_layout::GlyphRun {
            origin: Point { x: 10.0, y: 100.0 },
            font_id: id,
            font_size: 125.0,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            text: "A".into(),
            source: None,
            color: Color::BLACK,
            bold: true,
            italic: true,
            field_kind: None,
            field_source: None,
            tab_aligned: None,
            horizontal_scale: None,
            note: None,
            note_reference_source: None,
        };
        let shear = 0.212_556_561_670_022_1;
        let analytic = PositionedElement::Group(GroupElement {
            transform: Transform {
                c: -shear,
                e: 100.0 * shear,
                ..Transform::IDENTITY
            },
            clip: None,
            opacity: 1.0,
            effects: vec![],
            children: vec![PositionedElement::Path(PathElement {
                path: Path::rect(Rect {
                    x: 16.25,
                    y: 12.5,
                    width: 50.0,
                    height: 87.5,
                }),
                fill: Some(Paint::Solid(Color::BLACK)),
                stroke: Some(Stroke {
                    paint: Paint::Solid(Color::BLACK),
                    width: 125.0 / 24.0,
                    cap: oxml_layout::LineCap::Round,
                    join: oxml_layout::LineJoin::Round,
                    dash: None,
                }),
            })],
        });
        let layout = oxml_layout::LayoutResult::new(
            vec![
                PageFrame::new(1, 120.0, 120.0, vec![PositionedElement::Text(run)]).into(),
                PageFrame::new(2, 120.0, 120.0, vec![analytic]).into(),
            ],
            fonts.all_font_data(),
            None,
            vec![],
        );
        let pdf = crate::render_to_pdf_checked(&layout).unwrap();
        let base = std::env::temp_dir().join(format!("oxml-fx195-combined-{}", std::process::id()));
        let pdf_path = base.with_extension("pdf");
        std::fs::write(&pdf_path, pdf).unwrap();
        let version = std::process::Command::new("pdftoppm")
            .arg("-v")
            .output()
            .expect("pdftoppm is required for independent PDF geometry");
        assert!(version.status.success());
        eprintln!("{}", String::from_utf8_lossy(&version.stderr));
        let output = std::process::Command::new("pdftoppm")
            .args(["-png", "-r", "576", "-f", "1", "-l", "2"])
            .arg(&pdf_path)
            .arg(&base)
            .output()
            .unwrap();
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        let actual_path = base.with_file_name(format!(
            "{}-1.png",
            base.file_name().unwrap().to_string_lossy()
        ));
        let expected_path = base.with_file_name(format!(
            "{}-2.png",
            base.file_name().unwrap().to_string_lossy()
        ));
        let actual = tiny_skia::Pixmap::load_png(&actual_path).unwrap();
        let expected = tiny_skia::Pixmap::load_png(&expected_path).unwrap();
        assert_eq!(
            (actual.width(), actual.height()),
            (expected.width(), expected.height())
        );
        let ink = |image: &tiny_skia::Pixmap, x: u32, y: u32| {
            image
                .pixel(x, y)
                .is_some_and(|p| p.red() < 128 && p.green() < 128 && p.blue() < 128)
        };
        let mut distant = 0;
        for (a, b) in [(&actual, &expected), (&expected, &actual)] {
            for y in 1..a.height() - 1 {
                for x in 1..a.width() - 1 {
                    if ink(a, x, y)
                        && !(y - 1..=y + 1).any(|ny| (x - 1..=x + 1).any(|nx| ink(b, nx, ny)))
                    {
                        distant += 1;
                    }
                }
            }
        }
        // One pixel at576dpi permits antialias and TrueType edge rounding,
        // while refusing a differently transformed 1/24em painted stroke.
        assert_eq!(
            distant, 0,
            "PDF stroke differs from independent geometry; artifacts at {base:?}"
        );
        for path in [pdf_path, actual_path, expected_path] {
            std::fs::remove_file(path).unwrap();
        }
    }

    #[test]
    fn fx195_regular_only_bold_adds_ink_without_changing_advances() {
        let mut fonts = oxml_layout::FontManager::new_with_fonts(vec![(
            "FX195 regular only".into(),
            include_bytes!("../../oxml-layout/fonts/LiberationMono-Regular.ttf").to_vec(),
        )]);
        let mut widths = Vec::new();
        let mut ink = Vec::new();
        for bold in [false, true] {
            let id = fonts
                .resolve_font(Some("FX195 regular only"), bold, false)
                .unwrap();
            let shaped = fonts.shape_text(id, "Hill", 48.0).unwrap();
            widths.push(shaped.width);
            let run = oxml_layout::GlyphRun {
                origin: Point { x: 12.0, y: 60.0 },
                font_id: id,
                font_size: 48.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text: "Hill".into(),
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
            };
            let page = PageFrame::new(1, 160.0, 80.0, vec![PositionedElement::Text(run)]);
            let pixmap = render_page_to_pixmap(&page, &fonts.all_font_data(), 144.0).unwrap();
            ink.push(
                pixmap
                    .pixels()
                    .iter()
                    .map(|pixel| 255_u64 - u64::from(pixel.red()))
                    .sum::<u64>(),
            );
        }
        assert_eq!(
            widths[0], widths[1],
            "synthetic paint must preserve shaped advances"
        );
        assert!(
            ink[1] > ink[0],
            "regular-only bold must add actual stroke ink: {ink:?}"
        );
    }

    fn rgb(pixel: tiny_skia::PremultipliedColorU8) -> (u8, u8, u8) {
        (pixel.red(), pixel.green(), pixel.blue())
    }

    fn color(r: f32, g: f32, b: f32) -> Color {
        Color {
            r: r.into(),
            g: g.into(),
            b: b.into(),
            a: 1.0,
        }
    }

    fn solid_path(path: Path, color: Color) -> PositionedElement {
        PositionedElement::Path(PathElement {
            path,
            fill: Some(Paint::Solid(color)),
            stroke: None,
        })
    }

    fn page(elements: Vec<PositionedElement>) -> PageFrame {
        PageFrame::new(1, 32.0, 32.0, elements)
    }

    fn layout(pages: Vec<PageFrame>) -> LayoutResult {
        LayoutResult::new(
            pages.into_iter().map(Into::into).collect(),
            Vec::new(),
            None,
            Vec::new(),
        )
    }

    fn assert_near_rgb(actual: (u8, u8, u8), expected: (u8, u8, u8), tolerance: u8) {
        for (actual, expected) in [actual.0, actual.1, actual.2]
            .into_iter()
            .zip([expected.0, expected.1, expected.2])
        {
            let delta = actual.abs_diff(expected);
            assert!(
                delta <= tolerance,
                "channel {actual} differed from {expected} by {delta}, tolerance {tolerance}"
            );
        }
    }

    fn decode_tiff_pages(bytes: &[u8]) -> Vec<(u32, u32, Vec<u8>)> {
        let mut decoder =
            tiff::decoder::Decoder::new(Cursor::new(bytes)).expect("decode TIFF header");
        let mut pages = Vec::new();
        loop {
            let (width, height) = decoder.dimensions().expect("TIFF dimensions");
            let tiff::decoder::DecodingResult::U8(data) =
                decoder.read_image().expect("read TIFF image")
            else {
                panic!("TIFF image should decode as RGB8");
            };
            pages.push((width, height, data));
            if !decoder.more_images() {
                break;
            }
            decoder.next_image().expect("advance TIFF image");
        }
        pages
    }

    fn append_png_chunk(png: &mut Vec<u8>, kind: &[u8; 4], data: &[u8]) {
        png.extend_from_slice(&(data.len() as u32).to_be_bytes());
        png.extend_from_slice(kind);
        png.extend_from_slice(data);
        let mut crc = 0xffff_ffff_u32;
        for byte in kind.iter().chain(data) {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                crc = (crc >> 1) ^ (0xedb8_8320 & 0_u32.wrapping_sub(crc & 1));
            }
        }
        png.extend_from_slice(&(!crc).to_be_bytes());
    }

    fn one_pixel_rgba_png(pixel: [u8; 4]) -> Vec<u8> {
        let mut ihdr = Vec::with_capacity(13);
        ihdr.extend_from_slice(&1_u32.to_be_bytes());
        ihdr.extend_from_slice(&1_u32.to_be_bytes());
        ihdr.extend_from_slice(&[8, 6, 0, 0, 0]);
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        append_png_chunk(&mut png, b"IHDR", &ihdr);
        append_png_chunk(
            &mut png,
            b"IDAT",
            &miniz_oxide::deflate::compress_to_vec_zlib(
                &[0, pixel[0], pixel[1], pixel[2], pixel[3]],
                6,
            ),
        );
        append_png_chunk(&mut png, b"IEND", &[]);
        png
    }

    fn transparent_pixel_layout(stored_rgb: [u8; 3]) -> LayoutResult {
        let mut frame = page(vec![
            PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 32.0,
                    height: 32.0,
                },
                color: Color {
                    r: 0.0,
                    g: 32.0 / 255.0,
                    b: 96.0 / 255.0,
                    a: 1.0,
                },
            },
            PositionedElement::Image {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 32.0,
                    height: 32.0,
                },
                data: one_pixel_rgba_png([stored_rgb[0], stored_rgb[1], stored_rgb[2], 0]).into(),
                content_type: "image/png".to_owned(),
                media_id: MediaId(1),
            },
        ]);
        frame.background = None;
        layout(vec![frame])
    }

    #[test]
    fn image_export_options_produce_the_declared_formats_and_exact_pages() {
        let layout = layout(vec![
            page(vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 32.0,
                    height: 32.0,
                },
                color: color(1.0, 0.0, 0.0),
            }]),
            page(vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 32.0,
                    height: 32.0,
                },
                color: color(0.0, 1.0, 0.0),
            }]),
            page(vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 32.0,
                    height: 32.0,
                },
                color: color(0.0, 0.0, 1.0),
            }]),
        ]);

        let png = render_pages(
            &layout,
            &[2, 0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Png {
                    transparent_background: false,
                },
            },
        )
        .expect("selected PNG pages render");
        let RasterOutput::SeparatePages(png_pages) = png else {
            panic!("PNG renders as separate pages");
        };
        assert_eq!(png_pages.len(), 2);
        let png_page_2 = tiny_skia::Pixmap::decode_png(&png_pages[0]).expect("decode page 2 PNG");
        let png_page_0 = tiny_skia::Pixmap::decode_png(&png_pages[1]).expect("decode page 0 PNG");
        assert_eq!((png_page_2.width(), png_page_2.height()), (32, 32));
        assert_eq!((png_page_0.width(), png_page_0.height()), (32, 32));
        assert_eq!(rgb(png_page_2.pixel(16, 16).unwrap()), (0, 0, 255));
        assert_eq!(rgb(png_page_0.pixel(16, 16).unwrap()), (255, 0, 0));

        let jpeg = render_pages(
            &layout,
            &[2, 0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Jpeg { quality: 80 },
            },
        )
        .expect("selected JPEG pages render");
        let RasterOutput::SeparatePages(jpeg_pages) = jpeg else {
            panic!("JPEG renders as separate pages");
        };
        assert_eq!(jpeg_pages.len(), 2);
        let jpeg_page_2 = decode_jpeg_pixmap(&jpeg_pages[0], 32, 32).expect("decode page 2 JPEG");
        let jpeg_page_0 = decode_jpeg_pixmap(&jpeg_pages[1], 32, 32).expect("decode page 0 JPEG");
        assert_ne!(jpeg_pages[0], jpeg_pages[1]);
        assert_near_rgb(rgb(jpeg_page_2.pixel(16, 16).unwrap()), (0, 0, 255), 8);
        assert_near_rgb(rgb(jpeg_page_0.pixel(16, 16).unwrap()), (255, 0, 0), 8);

        let tiff = render_pages(
            &layout,
            &[2, 0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Tiff,
            },
        )
        .expect("selected TIFF pages render");
        let RasterOutput::MultiPageTiff(tiff) = tiff else {
            panic!("TIFF renders as one multi-page stream");
        };
        assert!(tiff.starts_with(b"II*\0") || tiff.starts_with(b"MM\0*"));
        let tiff_pages = decode_tiff_pages(&tiff);
        assert_eq!(tiff_pages.len(), 2);
        assert_eq!((tiff_pages[0].0, tiff_pages[0].1), (32, 32));
        assert_eq!((tiff_pages[1].0, tiff_pages[1].1), (32, 32));
        let first_center = 3 * (16 * 32 + 16);
        let second_center = 3 * (16 * 32 + 16);
        assert_eq!(
            &tiff_pages[0].2[first_center..first_center + 3],
            &[0, 0, 255]
        );
        assert_eq!(
            &tiff_pages[1].2[second_center..second_center + 3],
            &[255, 0, 0]
        );
    }

    #[test]
    fn transparent_png_keeps_clear_pixels_but_authored_background_paints() {
        let blank = layout(vec![PageFrame::new(1, 1.0, 1.0, Vec::new())]);
        let transparent = render_pages(
            &blank,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Png {
                    transparent_background: true,
                },
            },
        )
        .expect("transparent PNG renders");
        let RasterOutput::SeparatePages(pages) = transparent else {
            panic!("PNG renders as separate pages");
        };
        let clear = tiny_skia::Pixmap::decode_png(&pages[0]).expect("decode transparent PNG");
        assert_eq!(clear.pixel(0, 0).unwrap().alpha(), 0);

        let opaque = render_pages(
            &blank,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Png {
                    transparent_background: false,
                },
            },
        )
        .expect("opaque PNG renders");
        let RasterOutput::SeparatePages(pages) = opaque else {
            panic!("PNG renders as separate pages");
        };
        let white = tiny_skia::Pixmap::decode_png(&pages[0]).expect("decode opaque PNG");
        assert_eq!(white.pixel(0, 0).unwrap().alpha(), 255);

        let mut painted = PageFrame::new(1, 1.0, 1.0, Vec::new());
        painted.background = Some(Paint::Solid(color(0.0, 0.0, 1.0)));
        let painted = render_pages(
            &layout(vec![painted]),
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Png {
                    transparent_background: true,
                },
            },
        )
        .expect("painted transparent PNG renders");
        let RasterOutput::SeparatePages(pages) = painted else {
            panic!("PNG renders as separate pages");
        };
        let blue = tiny_skia::Pixmap::decode_png(&pages[0]).expect("decode painted PNG");
        assert_eq!(blue.pixel(0, 0).unwrap().alpha(), 255);
    }

    #[test]
    fn straight_alpha_images_composite_with_premultiplied_pixels() {
        let white_storage = transparent_pixel_layout([255, 255, 255]);
        let black_storage = transparent_pixel_layout([0, 0, 0]);

        for format in [
            RasterFormat::Png {
                transparent_background: false,
            },
            RasterFormat::Jpeg { quality: 90 },
            RasterFormat::Tiff,
        ] {
            let white = render_pages(&white_storage, &[0], RasterOptions { dpi: 72.0, format })
                .expect("transparent white storage renders");
            let black = render_pages(&black_storage, &[0], RasterOptions { dpi: 72.0, format })
                .expect("transparent black storage renders");
            assert_eq!(
                white, black,
                "stored RGB must not affect transparent pixels"
            );
        }
    }

    #[test]
    fn jpeg_quality_is_validated_and_changes_the_encoded_result() {
        let layout = layout(vec![page(vec![PositionedElement::FilledRect {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 32.0,
                height: 32.0,
            },
            color: color(1.0, 0.0, 0.0),
        }])]);

        for quality in [0, 101] {
            assert!(
                render_pages(
                    &layout,
                    &[0],
                    RasterOptions {
                        dpi: 72.0,
                        format: RasterFormat::Jpeg { quality },
                    },
                )
                .is_err()
            );
        }

        let low = render_pages(
            &layout,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Jpeg { quality: 30 },
            },
        )
        .expect("low-quality JPEG renders");
        let high = render_pages(
            &layout,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Jpeg { quality: 90 },
            },
        )
        .expect("high-quality JPEG renders");
        assert_ne!(low, high);
    }

    #[test]
    fn existing_png_entry_points_equal_opaque_option_defaults() {
        let layout = layout(vec![page(vec![PositionedElement::FilledRect {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 32.0,
                height: 32.0,
            },
            color: Color::BLACK,
        }])]);
        let old_page = super::render_page_to_png(&layout, 0, 72.0).expect("old page API renders");
        let new_page = render_pages(
            &layout,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Png {
                    transparent_background: false,
                },
            },
        )
        .expect("new page API renders");
        let RasterOutput::SeparatePages(pages) = new_page else {
            panic!("PNG renders as separate pages");
        };
        assert_eq!(old_page, pages[0]);
        assert_eq!(super::render_all_pages(&layout, 72.0), pages);
    }

    #[test]
    fn rgb_entry_matches_png_decoded_rgb() {
        let mut fonts = oxml_layout::FontManager::new_deterministic().unwrap();
        let font = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let rich_page = PageFrame::new(
            1,
            120.0,
            90.0,
            vec![
                // Semi-transparent fill directly on white background (no opaque backdrop).
                PositionedElement::FilledRect {
                    rect: Rect {
                        x: 4.0,
                        y: 4.0,
                        width: 24.0,
                        height: 16.0,
                    },
                    color: Color {
                        r: 0.9,
                        g: 0.2,
                        b: 0.1,
                        a: 0.37,
                    },
                },
                // Deterministic shaped text run (antialiased outlines).
                crate::tests::fx305_text(&fonts, font, "RGB parity", 12.0),
                // Diagonal line (antialiased stroke over white).
                PositionedElement::Line {
                    start: Point { x: 8.0, y: 50.0 },
                    end: Point { x: 108.0, y: 82.0 },
                    width: 1.5,
                    color: Color {
                        r: 0.1,
                        g: 0.3,
                        b: 0.7,
                        a: 0.75,
                    },
                    dash_pattern: None,
                },
                // Embedded RGBA image.
                crate::tests::fx305_image(68.0, crate::tests::fx305_rgba_png(8, 8, 2), "image/png"),
            ],
        );
        let non_square = PageFrame::new(
            2,
            40.0,
            20.0,
            vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 20.0,
                    y: 0.0,
                    width: 20.0,
                    height: 10.0,
                },
                color: Color {
                    r: 0.1,
                    g: 0.4,
                    b: 0.8,
                    a: 1.0,
                },
            }],
        );
        let layout = LayoutResult::new(
            vec![rich_page.into(), non_square.into()],
            fonts.all_font_data(),
            None,
            vec![],
        );
        for (index, dpi) in [(0usize, 72.0), (0, 150.0), (1, 72.0), (1, 150.0)] {
            let rgb = super::render_page_to_rgb(&layout, index, dpi).expect("rgb renders");
            let png = super::render_page_to_png(&layout, index, dpi).expect("png renders");
            let decoded = decode_png_rgb_independently(&png);
            assert_eq!((rgb.width, rgb.height), decoded.0);
            assert_eq!(rgb.rgb, decoded.1, "page {index} at {dpi} dpi");
            assert_eq!(rgb.rgb.len(), (rgb.width * rgb.height * 3) as usize);
        }

        // Verify semi-transparent rect on white blended to a non-white, non-pure-red tone.
        let page1 = super::render_page_to_rgb(&layout, 0, 72.0).expect("page 1 renders");
        let p1 = |x: usize, y: usize| {
            let offset = (y * page1.width as usize + x) * 3;
            &page1.rgb[offset..offset + 3]
        };
        assert_eq!(p1(0, 0), &[255, 255, 255]);
        assert!(p1(10, 10)[0] > 200 && p1(10, 10)[1] > 120 && p1(10, 10)[1] < 220);

        // Verify non-square row-major order (width=40, height=20 at 72 DPI):
        // top-left (x=2, y=2) is white background, top-right (x=30, y=2) is blue,
        // bottom-right (x=30, y=15) is white background.
        let page2 = super::render_page_to_rgb(&layout, 1, 72.0).expect("page 2 renders");
        assert_eq!((page2.width, page2.height), (40, 20));
        let pixel = |x: usize, y: usize| {
            let offset = (y * page2.width as usize + x) * 3;
            &page2.rgb[offset..offset + 3]
        };
        assert_eq!(pixel(2, 2), &[255, 255, 255]);
        assert_eq!(pixel(30, 15), &[255, 255, 255]);
        assert!(pixel(30, 2)[2] > pixel(30, 2)[0] + 100);
    }

    #[test]
    fn rgb_entry_handles_white_background_invalid_pages_and_bounds() {
        let blank = layout(vec![PageFrame::new(1, 8.0, 4.0, Vec::new())]);
        let page = super::render_page_to_rgb(&blank, 0, 72.0).expect("blank renders");
        assert_eq!((page.width, page.height), (8, 4));
        assert!(page.rgb.iter().all(|&byte| byte == 255));

        assert_eq!(super::render_page_to_rgb(&blank, 1, 72.0), None);
        assert_eq!(super::render_page_to_rgb(&blank, usize::MAX, 72.0), None);
        for bad_dpi in [0.0, -72.0, f64::NAN, f64::INFINITY, f64::NEG_INFINITY, 1e9] {
            assert_eq!(
                super::render_page_to_rgb(&blank, 0, bad_dpi),
                None,
                "dpi {bad_dpi:?} must return None"
            );
        }
        // Discriminate the 64-megapixel cap strictly below tiny-skia's i32::MAX / 4 limit.
        let over_cap = layout(vec![PageFrame::new(1, 8192.0, 8193.0, Vec::new())]);
        assert_eq!(super::render_page_to_rgb(&over_cap, 0, 72.0), None);

        // Reject non-finite and non-positive page dimensions.
        for (w, h) in [
            (0.0, 10.0),
            (10.0, 0.0),
            (-10.0, 10.0),
            (10.0, -10.0),
            (f64::NAN, 10.0),
            (10.0, f64::NAN),
            (f64::INFINITY, 10.0),
            (10.0, f64::NEG_INFINITY),
        ] {
            let invalid = layout(vec![PageFrame::new(1, w, h, Vec::new())]);
            assert_eq!(
                super::render_page_to_rgb(&invalid, 0, 72.0),
                None,
                "dimensions ({w:?}, {h:?}) must return None"
            );
        }
    }

    /// Decode PNG through `crate::image::decode_image` (independent of tiny-skia's
    /// PNG decoder) and flatten any alpha channel over white.
    fn decode_png_rgb_independently(png_bytes: &[u8]) -> ((u32, u32), Vec<u8>) {
        let decoded =
            crate::image::decode_image(png_bytes, "image/png").expect("independent PNG decodes");
        assert_eq!(decoded.color_space, "DeviceRGB");
        let rgb = match decoded.alpha {
            None => decoded.data,
            Some(alpha) => {
                let mut out = Vec::with_capacity(decoded.data.len());
                for (px, a) in decoded.data.chunks_exact(3).zip(alpha) {
                    let a = a as u32;
                    let inv = 255 - a;
                    out.push(((px[0] as u32 * a + 255 * inv) / 255) as u8);
                    out.push(((px[1] as u32 * a + 255 * inv) / 255) as u8);
                    out.push(((px[2] as u32 * a + 255 * inv) / 255) as u8);
                }
                out
            }
        };
        ((decoded.width, decoded.height), rgb)
    }

    #[test]
    fn half_alpha_over_white_rasterises_to_midpoint() {
        let page = PageFrame::new(
            1,
            1.0,
            1.0,
            vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 1.0,
                    height: 1.0,
                },
                color: Color {
                    r: 0.0,
                    g: 0.0,
                    b: 0.0,
                    a: 0.5,
                },
            }],
        );

        let pixmap = render_page_to_pixmap(&page, &[], 72.0).expect("one-pixel page");
        let pixel = pixmap.pixel(0, 0).expect("one-pixel page has one pixel");
        assert_eq!((pixel.red(), pixel.green(), pixel.blue()), (128, 128, 128));
    }

    #[test]
    fn jpeg_is_decoded_before_raster_composition() {
        let jpeg = vec![
            0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x01,
            0x00, 0x60, 0x00, 0x60, 0x00, 0x00, 0xff, 0xdb, 0x00, 0x43, 0x00, 0x08, 0x06, 0x06,
            0x07, 0x06, 0x05, 0x08, 0x07, 0x07, 0x07, 0x09, 0x09, 0x08, 0x0a, 0x0c, 0x14, 0x0d,
            0x0c, 0x0b, 0x0b, 0x0c, 0x19, 0x12, 0x13, 0x0f, 0x14, 0x1d, 0x1a, 0x1f, 0x1e, 0x1d,
            0x1a, 0x1c, 0x1c, 0x20, 0x24, 0x2e, 0x27, 0x20, 0x22, 0x2c, 0x23, 0x1c, 0x1c, 0x28,
            0x37, 0x29, 0x2c, 0x30, 0x31, 0x34, 0x34, 0x34, 0x1f, 0x27, 0x39, 0x3d, 0x38, 0x32,
            0x3c, 0x2e, 0x33, 0x34, 0x32, 0xff, 0xdb, 0x00, 0x43, 0x01, 0x09, 0x09, 0x09, 0x0c,
            0x0b, 0x0c, 0x18, 0x0d, 0x0d, 0x18, 0x32, 0x21, 0x1c, 0x21, 0x32, 0x32, 0x32, 0x32,
            0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32,
            0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32,
            0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32, 0x32,
            0x32, 0x32, 0x32, 0x32, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x00, 0x19, 0x00, 0x06, 0x03,
            0x01, 0x22, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01, 0xff, 0xc4, 0x00, 0x1f, 0x00,
            0x00, 0x01, 0x05, 0x01, 0x01, 0x01, 0x01, 0x01, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0a, 0x0b,
            0xff, 0xc4, 0x00, 0xb5, 0x10, 0x00, 0x02, 0x01, 0x03, 0x03, 0x02, 0x04, 0x03, 0x05,
            0x05, 0x04, 0x04, 0x00, 0x00, 0x01, 0x7d, 0x01, 0x02, 0x03, 0x00, 0x04, 0x11, 0x05,
            0x12, 0x21, 0x31, 0x41, 0x06, 0x13, 0x51, 0x61, 0x07, 0x22, 0x71, 0x14, 0x32, 0x81,
            0x91, 0xa1, 0x08, 0x23, 0x42, 0xb1, 0xc1, 0x15, 0x52, 0xd1, 0xf0, 0x24, 0x33, 0x62,
            0x72, 0x82, 0x09, 0x0a, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x25, 0x26, 0x27, 0x28, 0x29,
            0x2a, 0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48,
            0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58, 0x59, 0x5a, 0x63, 0x64, 0x65, 0x66,
            0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x83, 0x84,
            0x85, 0x86, 0x87, 0x88, 0x89, 0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99,
            0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5,
            0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca,
            0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda, 0xe1, 0xe2, 0xe3, 0xe4, 0xe5,
            0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf1, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9,
            0xfa, 0xff, 0xc4, 0x00, 0x1f, 0x01, 0x00, 0x03, 0x01, 0x01, 0x01, 0x01, 0x01, 0x01,
            0x01, 0x01, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x02, 0x03, 0x04, 0x05,
            0x06, 0x07, 0x08, 0x09, 0x0a, 0x0b, 0xff, 0xc4, 0x00, 0xb5, 0x11, 0x00, 0x02, 0x01,
            0x02, 0x04, 0x04, 0x03, 0x04, 0x07, 0x05, 0x04, 0x04, 0x00, 0x01, 0x02, 0x77, 0x00,
            0x01, 0x02, 0x03, 0x11, 0x04, 0x05, 0x21, 0x31, 0x06, 0x12, 0x41, 0x51, 0x07, 0x61,
            0x71, 0x13, 0x22, 0x32, 0x81, 0x08, 0x14, 0x42, 0x91, 0xa1, 0xb1, 0xc1, 0x09, 0x23,
            0x33, 0x52, 0xf0, 0x15, 0x62, 0x72, 0xd1, 0x0a, 0x16, 0x24, 0x34, 0xe1, 0x25, 0xf1,
            0x17, 0x18, 0x19, 0x1a, 0x26, 0x27, 0x28, 0x29, 0x2a, 0x35, 0x36, 0x37, 0x38, 0x39,
            0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57,
            0x58, 0x59, 0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75,
            0x76, 0x77, 0x78, 0x79, 0x7a, 0x82, 0x83, 0x84, 0x85, 0x86, 0x87, 0x88, 0x89, 0x8a,
            0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6,
            0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5, 0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2,
            0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7,
            0xd8, 0xd9, 0xda, 0xe2, 0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf2, 0xf3,
            0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9, 0xfa, 0xff, 0xda, 0x00, 0x0c, 0x03, 0x01, 0x00,
            0x02, 0x11, 0x03, 0x11, 0x00, 0x3f, 0x00, 0xaf, 0xf0, 0x53, 0xfe, 0x44, 0xdb, 0xcf,
            0xfb, 0x08, 0x3f, 0xfe, 0x8b, 0x8e, 0x8a, 0x3e, 0x0a, 0x7f, 0xc8, 0x9b, 0x79, 0xff,
            0x00, 0x61, 0x07, 0xff, 0x00, 0xd1, 0x71, 0xd1, 0x40, 0x07, 0xc1, 0x4f, 0xf9, 0x13,
            0x6f, 0x3f, 0xec, 0x20, 0xff, 0x00, 0xfa, 0x2e, 0x3a, 0x28, 0xf8, 0x29, 0xff, 0x00,
            0x22, 0x6d, 0xe7, 0xfd, 0x84, 0x1f, 0xff, 0x00, 0x45, 0xc7, 0x45, 0x00, 0x7f, 0xff,
            0xd9,
        ];
        let image = PositionedElement::Image {
            rect: Rect {
                x: 0.0,
                y: 0.0,
                width: 6.0,
                height: 25.0,
            },
            data: jpeg.clone().into(),
            content_type: "image/jpeg".to_owned(),
            media_id: MediaId(1),
        };
        let decoded =
            decode_jpeg_pixmap(&jpeg, 6, 25).expect("valid JPEG fixture must decode to a pixmap");
        assert_eq!(rgb(decoded.pixel(0, 0).unwrap()), (1, 1, 1));
        assert_eq!(rgb(decoded.pixel(5, 0).unwrap()), (192, 192, 192));
        let pixmap = render_page_to_pixmap(&PageFrame::new(1, 6.0, 25.0, vec![image]), &[], 72.0)
            .expect("JPEG page must rasterise");

        assert_eq!(rgb(pixmap.pixel(0, 0).unwrap()), (1, 1, 1));
        assert_eq!(rgb(pixmap.pixel(5, 0).unwrap()), (192, 192, 192));
    }

    #[test]
    fn rotated_rectangle_has_a_filled_interior_and_empty_corner() {
        let element = PositionedElement::Group(GroupElement {
            transform: Transform::rotate_about(45.0, 16.0, 16.0),
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: vec![solid_path(
                Path::rect(Rect {
                    x: 10.0,
                    y: 12.0,
                    width: 12.0,
                    height: 8.0,
                }),
                Color::BLACK,
            )],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(16, 16).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(9, 9).unwrap()), (255, 255, 255));
    }

    #[test]
    fn dashed_line_contains_deterministic_gaps() {
        let element = PositionedElement::Line {
            start: Point { x: 2.0, y: 4.5 },
            end: Point { x: 30.0, y: 4.5 },
            width: 1.0,
            color: Color::BLACK,
            dash_pattern: Some((4.0, 4.0)),
        };
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(3, 4).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(7, 4).unwrap()), (255, 255, 255));
        assert_eq!(rgb(pixmap.pixel(11, 4).unwrap()), (0, 0, 0));
    }

    #[test]
    fn nested_group_transforms_apply_child_before_parent() {
        let translated = |transform, children| {
            PositionedElement::Group(GroupElement {
                transform,
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children,
            })
        };
        let leaf = solid_path(
            Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 2.0,
                height: 2.0,
            }),
            Color::BLACK,
        );
        let element = translated(
            Transform {
                e: 4.0,
                ..Transform::IDENTITY
            },
            vec![translated(
                Transform {
                    e: 3.0,
                    ..Transform::IDENTITY
                },
                vec![translated(
                    Transform {
                        f: 5.0,
                        ..Transform::IDENTITY
                    },
                    vec![leaf],
                )],
            )],
        );
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(7, 5).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(1, 1).unwrap()), (255, 255, 255));
    }

    #[test]
    fn group_clip_masks_children_and_preserves_outside_pixels() {
        let element = PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: Some(Path::rect(Rect {
                x: 4.0,
                y: 4.0,
                width: 8.0,
                height: 12.0,
            })),
            opacity: 1.0,
            effects: Vec::new(),
            children: vec![PositionedElement::Group(GroupElement {
                transform: Transform::IDENTITY,
                clip: Some(Path::rect(Rect {
                    x: 8.0,
                    y: 4.0,
                    width: 8.0,
                    height: 12.0,
                })),
                opacity: 1.0,
                effects: Vec::new(),
                children: vec![solid_path(
                    Path::rect(Rect {
                        x: 0.0,
                        y: 0.0,
                        width: 24.0,
                        height: 24.0,
                    }),
                    Color::BLACK,
                )],
            })],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(10, 10).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(6, 10).unwrap()), (255, 255, 255));
        assert_eq!(rgb(pixmap.pixel(14, 10).unwrap()), (255, 255, 255));
    }

    #[test]
    fn group_opacity_is_applied_once_to_the_composited_subtree() {
        let element = PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 0.5,
            effects: Vec::new(),
            children: vec![
                solid_path(
                    Path::rect(Rect {
                        x: 2.0,
                        y: 2.0,
                        width: 12.0,
                        height: 12.0,
                    }),
                    Color::BLACK,
                ),
                solid_path(
                    Path::rect(Rect {
                        x: 8.0,
                        y: 2.0,
                        width: 12.0,
                        height: 12.0,
                    }),
                    Color::BLACK,
                ),
            ],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(4, 4).unwrap()), (128, 128, 128));
        assert_eq!(rgb(pixmap.pixel(10, 4).unwrap()), (128, 128, 128));
    }

    #[test]
    fn outer_shadow_is_coloured_offset_and_behind_group_content() {
        let element = PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: vec![Effect::OuterShadow {
                dx: 4.0,
                dy: 0.0,
                blur: 0.0,
                color: Color {
                    r: 1.0,
                    g: 0.0,
                    b: 0.0,
                    a: 1.0,
                },
            }],
            children: vec![solid_path(
                Path::rect(Rect {
                    x: 4.0,
                    y: 4.0,
                    width: 8.0,
                    height: 8.0,
                }),
                Color::BLACK,
            )],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(6, 6).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(14, 6).unwrap()), (255, 0, 0));
        assert_eq!(rgb(pixmap.pixel(2, 6).unwrap()), (255, 255, 255));
    }

    #[test]
    fn transformed_outer_shadow_preserves_alpha_in_raster_and_pdf() {
        let group = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: vec![Effect::TransformedOuterShadow {
                transform: Transform {
                    a: 2.0,
                    c: 0.5,
                    ..Transform::IDENTITY
                },
                dx: 8.0,
                dy: 0.0,
                blur: 0.0,
                color: Color::from_hex("FF0000"),
            }],
            children: [3.0, 9.0]
                .into_iter()
                .map(|x| {
                    solid_path(
                        Path::rect(Rect {
                            x,
                            y: 6.0,
                            width: 2.0,
                            height: 4.0,
                        }),
                        Color::BLACK,
                    )
                })
                .collect(),
        };
        let raster = render_page_to_pixmap(
            &PageFrame::new(1, 48.0, 32.0, vec![PositionedElement::Group(group.clone())]),
            &[],
            72.0,
        )
        .unwrap();
        assert_eq!(rgb(raster.pixel(20, 8).unwrap()), (255, 0, 0));
        assert_eq!(rgb(raster.pixel(26, 8).unwrap()), (255, 255, 255));
        assert_eq!(rgb(raster.pixel(32, 8).unwrap()), (255, 0, 0));

        let (bounds, pdf) =
            super::render_group_shadow_for_pdf(&group, &[], Transform::IDENTITY).unwrap();
        let alpha = pdf.alpha.unwrap();
        let pdf_alpha_at = |x: f64, y: f64| {
            let row = ((y - bounds.y) * f64::from(pdf.height) / bounds.height) as usize;
            let column = ((x - bounds.x) * f64::from(pdf.width) / bounds.width) as usize;
            alpha[row * pdf.width as usize + column]
        };
        assert_eq!(pdf_alpha_at(20.5, 8.5), 255);
        assert_eq!(pdf_alpha_at(26.5, 8.5), 0);
        assert_eq!(pdf_alpha_at(32.5, 8.5), 255);
    }

    #[test]
    fn transformed_outer_shadow_keeps_projected_and_original_off_page_alpha() {
        let [projected_off_page, original_off_page] =
            [(5.0, -1.0, 10.0, 22.0, 18), (-12.0, 1.0, 2.0, 20.0, 12)].map(
                |(x, a, e, dx, sample)| {
                    let group = GroupElement {
                        transform: Transform::IDENTITY,
                        clip: None,
                        opacity: 1.0,
                        effects: vec![Effect::TransformedOuterShadow {
                            transform: Transform {
                                a,
                                e,
                                ..Transform::IDENTITY
                            },
                            dx,
                            dy: 0.0,
                            blur: 0.0,
                            color: Color::from_hex("FF0000"),
                        }],
                        children: vec![PositionedElement::FilledRect {
                            rect: Rect {
                                x,
                                y: 6.0,
                                width: 10.0,
                                height: 8.0,
                            },
                            color: Color::BLACK,
                        }],
                    };
                    let raster = render_page_to_pixmap(
                        &page(vec![PositionedElement::Group(group.clone())]),
                        &[],
                        72.0,
                    )
                    .unwrap();
                    let (bounds, pdf) =
                        super::render_group_shadow_for_pdf(&group, &[], Transform::IDENTITY)
                            .unwrap();
                    let alpha = pdf.alpha.unwrap();
                    let row = ((8.5 - bounds.y) * f64::from(pdf.height) / bounds.height) as usize;
                    let column = ((f64::from(sample) + 0.5 - bounds.x) * f64::from(pdf.width)
                        / bounds.width) as usize;
                    (
                        rgb(raster.pixel(sample, 8).unwrap()),
                        alpha[row * pdf.width as usize + column],
                    )
                },
            );
        let red = ((255, 0, 0), 255);
        assert_eq!([projected_off_page, original_off_page], [red, red]);
    }

    #[test]
    fn transformed_outer_shadow_keeps_declared_blur_wider_than_the_page() {
        let group = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: vec![Effect::TransformedOuterShadow {
                transform: Transform::IDENTITY,
                dx: -50.0,
                dy: 0.0,
                blur: 48.0,
                color: Color::from_hex("FF0000"),
            }],
            children: vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 2.0,
                    y: 6.0,
                    width: 15.0,
                    height: 20.0,
                },
                color: Color::BLACK,
            }],
        };
        let raster = render_page_to_pixmap(
            &page(vec![PositionedElement::Group(group.clone())]),
            &[],
            72.0,
        )
        .unwrap();
        let (r, g, b) = rgb(raster.pixel(0, 16).unwrap());
        assert_eq!(r, 255);
        assert!(
            g < 255 && g == b,
            "declared blur should reach the page edge: {g}, {b}"
        );
        assert_eq!(rgb(raster.pixel(16, 1).unwrap()), (255, 255, 255));

        let (bounds, pdf) =
            super::render_group_shadow_for_pdf(&group, &[], Transform::IDENTITY).unwrap();
        assert!(bounds.x < 0.0 && (0.0..16.0).contains(&(bounds.x + bounds.width)));
        let alpha = pdf.alpha.unwrap();
        let row = ((16.5 - bounds.y) * f64::from(pdf.height) / bounds.height) as usize;
        let column = ((0.5 - bounds.x) * f64::from(pdf.width) / bounds.width) as usize;
        assert!(alpha[row * pdf.width as usize + column] > 0);
    }

    #[test]
    fn downsampled_shadow_grid_keeps_physical_support_and_pixel_budget() {
        let budget = 12_000;
        let grid = super::ShadowSampleGrid::new(32, 32, 96.0, budget).unwrap();
        assert!(grid.scale < 1.0);
        assert!(grid.width as usize * grid.height as usize <= budget);
        assert!(f64::from(grid.inset) / grid.scale >= 96.5);
        assert!(f64::from(grid.width - grid.inset) / grid.scale >= 128.5);
        let mut pixmap = tiny_skia::Pixmap::new(32, 32).unwrap();
        pixmap.fill(tiny_skia::Color::WHITE);
        let group = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: -96.0,
                    y: -100.0,
                    width: 14.0,
                    height: 220.0,
                },
                color: Color::BLACK,
            }],
        };
        let mut images = super::RasterImageMemo::new(&[]);
        super::render_projected_group_shadow(
            &mut pixmap,
            &group,
            tiny_skia::Transform::identity(),
            grid,
            Color::from_hex("FF0000"),
            None,
            (&mut images, 0, 0),
        );
        let (r, g, b) = rgb(pixmap.pixel(0, 16).unwrap());
        assert_eq!(r, 255);
        assert!(
            g < 255 && g == b,
            "downsampled blur should reach the edge: {g}, {b}"
        );
        assert_eq!(rgb(pixmap.pixel(22, 16).unwrap()), (255, 255, 255));
    }

    #[test]
    fn transformed_outer_shadow_keeps_blur_support_outside_page() {
        let group = PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: vec![Effect::TransformedOuterShadow {
                transform: Transform {
                    e: 1.0,
                    ..Transform::IDENTITY
                },
                dx: 2.0,
                dy: 0.0,
                blur: 4.0,
                color: Color::from_hex("FF0000"),
            }],
            children: vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: -6.0,
                    y: 6.0,
                    width: 2.0,
                    height: 8.0,
                },
                color: Color::BLACK,
            }],
        });
        let raster = render_page_to_pixmap(&page(vec![group]), &[], 72.0).unwrap();
        let (r, g, b) = rgb(raster.pixel(0, 8).unwrap());
        assert_eq!(r, 255);
        assert!(
            g < 255 && g == b,
            "blur should reach the page edge: {g}, {b}"
        );
        assert_eq!(rgb(raster.pixel(4, 8).unwrap()), (255, 255, 255));
    }

    #[test]
    fn outer_shadow_blur_extends_alpha_and_obeys_group_opacity() {
        let element = PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 0.5,
            effects: vec![Effect::OuterShadow {
                dx: 0.0,
                dy: 0.0,
                blur: 2.0,
                color: Color::BLACK,
            }],
            children: vec![solid_path(
                Path::rect(Rect {
                    x: 12.0,
                    y: 12.0,
                    width: 4.0,
                    height: 4.0,
                }),
                Color::BLACK,
            )],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(13, 13).unwrap()), (128, 128, 128));
        let blurred = rgb(pixmap.pixel(10, 13).unwrap());
        assert!(blurred.0 < 255 && blurred.0 > 128, "{blurred:?}");
        assert_eq!(blurred.0, blurred.1);
        assert_eq!(blurred.1, blurred.2);
        assert_eq!(rgb(pixmap.pixel(8, 13).unwrap()), (255, 255, 255));
    }

    #[test]
    fn path_fill_rule_selects_the_tiny_skia_rule() {
        let nested = |fill_rule| Path {
            commands: vec![
                PathCommand::MoveTo(Point { x: 2.0, y: 2.0 }),
                PathCommand::LineTo(Point { x: 14.0, y: 2.0 }),
                PathCommand::LineTo(Point { x: 14.0, y: 14.0 }),
                PathCommand::LineTo(Point { x: 2.0, y: 14.0 }),
                PathCommand::Close,
                PathCommand::MoveTo(Point { x: 5.0, y: 5.0 }),
                PathCommand::LineTo(Point { x: 11.0, y: 5.0 }),
                PathCommand::LineTo(Point { x: 11.0, y: 11.0 }),
                PathCommand::LineTo(Point { x: 5.0, y: 11.0 }),
                PathCommand::Close,
            ],
            fill_rule,
        };
        let nonzero = render_page_to_pixmap(
            &page(vec![solid_path(nested(FillRule::NonZero), Color::BLACK)]),
            &[],
            72.0,
        )
        .unwrap();
        let evenodd = render_page_to_pixmap(
            &page(vec![solid_path(nested(FillRule::EvenOdd), Color::BLACK)]),
            &[],
            72.0,
        )
        .unwrap();

        assert_eq!(rgb(nonzero.pixel(8, 8).unwrap()), (0, 0, 0));
        assert_eq!(rgb(evenodd.pixel(8, 8).unwrap()), (255, 255, 255));
    }

    #[test]
    fn linear_and_radial_gradients_sample_expected_colours() {
        let stops = vec![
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
        ];
        let linear = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 16.0,
                height: 8.0,
            }),
            fill: Some(Paint::linear(
                Point { x: 0.0, y: 0.0 },
                Point { x: 16.0, y: 0.0 },
                stops.clone(),
                (true, true),
            )),
            stroke: None,
        });
        let radial = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 16.0,
                width: 16.0,
                height: 16.0,
            }),
            fill: Some(Paint::radial(
                Point { x: 8.0, y: 24.0 },
                8.0,
                Point { x: 8.0, y: 24.0 },
                stops,
                (true, true),
            )),
            stroke: None,
        });
        let pixmap = render_page_to_pixmap(&page(vec![linear, radial]), &[], 72.0).unwrap();

        let linear_start = rgb(pixmap.pixel(1, 4).unwrap());
        let linear_end = rgb(pixmap.pixel(14, 4).unwrap());
        assert!(linear_start.0 > linear_start.2);
        assert!(linear_end.2 > linear_end.0);
        let radial_center = rgb(pixmap.pixel(8, 24).unwrap());
        let radial_edge = rgb(pixmap.pixel(1, 24).unwrap());
        assert!(radial_center.0 > radial_center.2);
        assert!(radial_edge.2 > radial_edge.0);
    }

    #[test]
    fn translated_group_gradient_uses_local_coordinates_exactly_once() {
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
        let element = PositionedElement::Group(GroupElement {
            transform: Transform {
                e: 12.0,
                ..Transform::IDENTITY
            },
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: vec![PositionedElement::Path(PathElement {
                path: Path::rect(Rect {
                    x: 0.0,
                    y: 2.0,
                    width: 8.0,
                    height: 8.0,
                }),
                fill: Some(Paint::linear(
                    Point { x: 0.0, y: 0.0 },
                    Point { x: 8.0, y: 0.0 },
                    vec![
                        GradientStop {
                            offset: 0.0,
                            color: red,
                        },
                        GradientStop {
                            offset: 1.0,
                            color: blue,
                        },
                    ],
                    (true, true),
                )),
                stroke: None,
            })],
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        let start = rgb(pixmap.pixel(13, 6).unwrap());
        let end = rgb(pixmap.pixel(18, 6).unwrap());
        assert!(
            start.0 > start.2,
            "expected red-dominant start, got {start:?}"
        );
        assert!(end.2 > end.0, "expected blue-dominant end, got {end:?}");
        assert_eq!(rgb(pixmap.pixel(9, 6).unwrap()), (255, 255, 255));
    }

    #[test]
    fn gradient_extend_flags_leave_outside_regions_unpainted() {
        let stops = vec![
            GradientStop {
                offset: 0.0,
                color: Color::BLACK,
            },
            GradientStop {
                offset: 1.0,
                color: Color::WHITE,
            },
        ];
        let linear = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 32.0,
                height: 12.0,
            }),
            fill: Some(Paint::linear(
                Point { x: 8.0, y: 0.0 },
                Point { x: 24.0, y: 0.0 },
                stops.clone(),
                (false, false),
            )),
            stroke: None,
        });
        let radial = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 16.0,
                width: 32.0,
                height: 16.0,
            }),
            fill: Some(Paint::radial(
                Point { x: 16.0, y: 24.0 },
                6.0,
                Point { x: 16.0, y: 24.0 },
                stops,
                (false, false),
            )),
            stroke: None,
        });
        let pixmap = render_page_to_pixmap(&page(vec![linear, radial]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(4, 6).unwrap()), (255, 255, 255));
        assert_ne!(rgb(pixmap.pixel(12, 6).unwrap()), (255, 255, 255));
        assert_ne!(rgb(pixmap.pixel(16, 24).unwrap()), (255, 255, 255));
        assert_eq!(rgb(pixmap.pixel(24, 24).unwrap()), (255, 255, 255));
    }

    #[test]
    fn gradient_stops_are_sorted_clamped_and_last_repeated_offset_wins() {
        let element = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 16.0,
                height: 8.0,
            }),
            fill: Some(Paint::linear(
                Point { x: 0.0, y: 0.0 },
                Point { x: 16.0, y: 0.0 },
                vec![
                    GradientStop {
                        offset: 2.0,
                        color: Color {
                            r: 0.0,
                            g: 0.0,
                            b: 1.0,
                            a: 1.0,
                        },
                    },
                    GradientStop {
                        offset: -1.0,
                        color: Color {
                            r: 1.0,
                            g: 0.0,
                            b: 0.0,
                            a: 1.0,
                        },
                    },
                    GradientStop {
                        offset: f64::NAN,
                        color: Color {
                            r: 0.0,
                            g: 1.0,
                            b: 0.0,
                            a: 1.0,
                        },
                    },
                ],
                (true, true),
            )),
            stroke: None,
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        let start = rgb(pixmap.pixel(1, 4).unwrap());
        let end = rgb(pixmap.pixel(14, 4).unwrap());
        assert!(start.1 > start.0 && start.1 > start.2);
        assert!(end.2 > end.0 && end.2 > end.1);
    }

    #[test]
    fn page_background_replaces_the_white_default() {
        let mut painted = page(Vec::new());
        painted.background = Some(Paint::Solid(Color {
            r: 0.0,
            g: 1.0,
            b: 0.0,
            a: 1.0,
        }));
        let painted = render_page_to_pixmap(&painted, &[], 72.0).unwrap();
        let defaulted = render_page_to_pixmap(&page(Vec::new()), &[], 72.0).unwrap();
        let mut gradient = page(Vec::new());
        gradient.background = Some(Paint::linear(
            Point { x: 0.0, y: 0.0 },
            Point { x: 32.0, y: 0.0 },
            vec![
                GradientStop {
                    offset: 0.0,
                    color: Color::BLACK,
                },
                GradientStop {
                    offset: 1.0,
                    color: Color::WHITE,
                },
            ],
            (true, true),
        ));
        let gradient = render_page_to_pixmap(&gradient, &[], 72.0).unwrap();

        assert_eq!(rgb(painted.pixel(4, 4).unwrap()), (0, 255, 0));
        assert_eq!(rgb(defaulted.pixel(4, 4).unwrap()), (255, 255, 255));
        assert!(gradient.pixel(4, 4).unwrap().red() < gradient.pixel(28, 4).unwrap().red());
    }

    #[test]
    fn path_dash_array_contains_deterministic_gaps() {
        let mut stroke = Stroke::new(Paint::Solid(Color::BLACK), 1.0);
        stroke.dash = Some(vec![4.0, 4.0]);
        let element = PositionedElement::Path(PathElement {
            path: Path {
                commands: vec![
                    PathCommand::MoveTo(Point { x: 2.0, y: 8.5 }),
                    PathCommand::LineTo(Point { x: 30.0, y: 8.5 }),
                ],
                fill_rule: FillRule::NonZero,
            },
            fill: None,
            stroke: Some(stroke),
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();

        assert_eq!(rgb(pixmap.pixel(3, 8).unwrap()), (0, 0, 0));
        assert_eq!(rgb(pixmap.pixel(7, 8).unwrap()), (255, 255, 255));
    }
    #[test]
    fn fx205_colour_grid_repeats_source_pixels_and_preserves_alpha() {
        let bounds = Rect {
            x: 0.0,
            y: 0.0,
            width: 8.0,
            height: 8.0,
        };
        let paint = Paint::grid(
            bounds,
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
        let element = PositionedElement::Path(PathElement {
            path: Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 32.0,
                height: 32.0,
            }),
            fill: Some(paint),
            stroke: None,
        });
        let pixmap = render_page_to_pixmap(&page(vec![element]), &[], 72.0).unwrap();
        assert_eq!(rgb(pixmap.pixel(1, 1).unwrap()), (255, 0, 0));
        assert_near_rgb(rgb(pixmap.pixel(5, 1).unwrap()), (127, 127, 255), 1);
        assert_eq!(rgb(pixmap.pixel(9, 1).unwrap()), (255, 0, 0));
        assert!(Paint::grid(bounds, 0, 1, Vec::new()).is_none());
        assert!(Paint::grid(bounds, 2, 1, vec![Color::BLACK]).is_none());
    }

    fn linear_test_mask(width: f64) -> Effect {
        Effect::LinearOpacityMask {
            bounds: Rect {
                x: 0.0,
                y: 0.0,
                width,
                height: 16.0,
            },
            start: Point { x: 0.0, y: 0.0 },
            end: Point { x: width, y: 0.0 },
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
        }
    }

    #[test]
    fn linear_opacity_masks_multiply_complete_overlapping_scene_under_transform() {
        let black = || {
            solid_path(
                Path::rect(Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 16.0,
                    height: 16.0,
                }),
                Color::BLACK,
            )
        };
        let mut group = GroupElement {
            transform: Transform {
                a: 1.5,
                b: 0.0,
                c: 0.0,
                d: 1.0,
                e: 2.0,
                f: 3.0,
            },
            clip: Some(Path::rect(Rect {
                x: 0.0,
                y: 0.0,
                width: 16.0,
                height: 12.0,
            })),
            opacity: 0.5,
            effects: vec![linear_test_mask(16.0), linear_test_mask(16.0)],
            children: vec![black(), black()],
        };
        let render =
            |g| render_page_to_pixmap(&page(vec![PositionedElement::Group(g)]), &[], 72.0).unwrap();
        let image = render(group.clone());
        // Device center14.5 maps to local8.333. Both opaque children are
        // composited once before the two masks and one group opacity.
        let alpha = (1.0_f64 - (14.5 - 2.0) / 24.0).powi(2) * 0.5;
        let expected = (255.0 * (1.0 - alpha)).round() as i16;
        let pixel = image.pixel(14, 8).unwrap();
        assert!((i16::from(pixel.red()) - expected).abs() <= 2);
        assert_eq!(rgb(image.pixel(14, 17).unwrap()), (255, 255, 255));
        if let Effect::LinearOpacityMask { stops, .. } = &mut group.effects[0] {
            stops[0].color.a = f64::NAN;
        }
        let invalid = render(group);
        assert_eq!(rgb(invalid.pixel(14, 8).unwrap()), (255, 255, 255));
    }

    #[test]
    fn linear_opacity_mask_includes_shadow_and_transparent_background() {
        let g = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: vec![
                Effect::OuterShadow {
                    dx: 4.0,
                    dy: 0.0,
                    blur: 0.0,
                    color: Color::BLACK,
                },
                linear_test_mask(24.0),
            ],
            children: vec![solid_path(
                Path::rect(Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 16.0,
                    height: 16.0,
                }),
                Color::BLACK,
            )],
        };
        let p = page(vec![PositionedElement::Group(g)]);
        let image = super::render_page_to_pixmap_with_background(
            &p,
            &[],
            72.0,
            true,
            &mut super::RasterImageMemo::new(&[]),
        )
        .unwrap();
        // x18 is outside the child, inside its shadow and mask.
        let alpha = image.pixel(18, 8).unwrap().alpha();
        assert!((54..=62).contains(&alpha), "{alpha}");
        assert_eq!(image.pixel(25, 8).unwrap().alpha(), 0);
    }

    fn fx305_direct_pages(count: usize) -> LayoutResult {
        let mut fonts = oxml_layout::FontManager::new_deterministic().unwrap();
        let font = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let pages = (0..count)
            .map(|index| {
                PageFrame::new(
                    index + 1,
                    120.0,
                    90.0,
                    vec![
                        crate::tests::fx305_text(&fonts, font, &format!("Page {index}"), 12.0),
                        PositionedElement::FilledRect {
                            rect: oxml_layout::Rect {
                                x: 5.0 + index as f64 * 3.0,
                                y: 40.0,
                                width: 20.0,
                                height: 10.0,
                            },
                            color: color(0.1, 0.4, 0.7),
                        },
                        crate::tests::fx305_image(
                            60.0,
                            crate::tests::fx305_rgba_png(4, 4, index as u8),
                            "image/png",
                        ),
                    ],
                )
                .into()
            })
            .collect();
        LayoutResult::new(pages, fonts.all_font_data(), None, vec![])
    }

    fn fx301_image(x: f64, data: &std::sync::Arc<[u8]>, content_type: &str) -> PositionedElement {
        PositionedElement::Image {
            rect: oxml_layout::Rect {
                x,
                y: 10.0,
                width: 16.0,
                height: 12.0,
            },
            data: std::sync::Arc::clone(data),
            content_type: content_type.to_owned(),
            media_id: MediaId::from_bytes(data),
        }
    }

    fn fx301_page(elements: Vec<PositionedElement>) -> std::sync::Arc<PageFrame> {
        PageFrame::new(1, 60.0, 40.0, elements).into()
    }

    const FX301_FNV_OFFSET: u64 = 0xcbf2_9ce4_8422_2325;

    fn fx301_hash_bytes(seed: u64, bytes: &[u8]) -> u64 {
        bytes.iter().fold(seed, |hash, byte| {
            (hash ^ u64::from(*byte)).wrapping_mul(0x0000_0100_0000_01b3)
        })
    }

    fn fx301_png_pixels_fnv(pages: &[Vec<u8>]) -> u64 {
        pages.iter().fold(FX301_FNV_OFFSET, |hash, page| {
            let pixmap = tiny_skia::Pixmap::decode_png(page).expect("decode opaque F301 page");
            assert_eq!((pixmap.width(), pixmap.height()), (60, 40));
            assert!(
                pixmap
                    .data()
                    .iter()
                    .skip(3)
                    .step_by(4)
                    .all(|alpha| *alpha == 255)
            );
            fx301_hash_bytes(hash, pixmap.data())
        })
    }

    fn fx301_counted<T>(
        force_sequential: bool,
        fail_spawn: bool,
        render: impl FnOnce() -> T,
    ) -> (T, super::Fx301RasterCounts) {
        let probe = std::sync::Arc::new(crate::Fx305Probe {
            force_sequential,
            fail_spawn,
            ..crate::Fx305Probe::default()
        });
        super::fx301_register_raster_counts(&probe);
        let installed = crate::fx305_install(Some(std::sync::Arc::clone(&probe)));
        let value = render();
        drop(installed);
        (value, super::fx301_take_raster_counts(&probe))
    }

    // PNG compression can differ when the workspace unifies flate2 backends.
    // Preserve the historical decoded pixels and compare exact PNG bytes for
    // routes sharing the same encoder in each build.
    const FX301_DIRECT_PIXELS: u64 = 14828079529323674517;
    const FX301_SEQUENCE_PIXELS: u64 = 7540710330726780733;
    const FX301_TIFF_BYTES: u64 = 2034456691696215465;

    #[test]
    fn fx301_recent_pixels_keep_each_paint_context() {
        use crate::tests::{fx305_broken_png, fx305_expect_parallel, fx305_rgba_png};
        let a: std::sync::Arc<[u8]> = fx305_rgba_png(5, 3, 17).into();
        let b: std::sync::Arc<[u8]> = fx305_rgba_png(3, 5, 90).into();
        let broken: std::sync::Arc<[u8]> = fx305_broken_png().into();
        let slot = 5 * 3 * 4;
        let png = RasterOptions {
            dpi: 72.0,
            format: RasterFormat::Png {
                transparent_background: false,
            },
        };
        let tiff = RasterOptions {
            dpi: 72.0,
            format: RasterFormat::Tiff,
        };

        // Pages 0 to 4 are direct and each draws A twice.
        let direct = LayoutResult::new(
            (0..5)
                .map(|_| {
                    fx301_page(vec![
                        fx301_image(2.0, &a, "image/png"),
                        fx301_image(30.0, &a, "image/png"),
                    ])
                })
                .collect(),
            vec![],
            None,
            vec![],
        );
        let all: Vec<usize> = (0..5).collect();
        let parallel = fx305_expect_parallel();
        let mut separate = Vec::new();
        for (name, force_sequential, fail_spawn, window_pairs) in [
            ("window off", true, false, false),
            ("default", false, false, parallel),
            ("fail spawn", false, true, false),
        ] {
            // Old work prepared every occurrence. One operation memo serves
            // every calling-thread page, each worker page prepares in its own.
            let expected = if window_pairs { 3 } else { 1 };
            let (pages, counts) =
                fx301_counted(force_sequential, fail_spawn, || {
                    match render_pages(&direct, &all, png).unwrap() {
                        RasterOutput::SeparatePages(pages) => pages,
                        RasterOutput::MultiPageTiff(_) => unreachable!(),
                    }
                });
            assert_eq!(fx301_png_pixels_fnv(&pages), FX301_DIRECT_PIXELS, "{name}");
            assert_eq!(counts.preparations, expected, "{name} render_pages");
            assert_eq!(counts.live_bytes, 0, "{name} memos dropped");
            assert_eq!(
                counts.peak_live_bytes,
                if window_pairs { 2 * slot } else { slot },
                "{name} concurrent memo slots"
            );
            let (legacy, counts) = fx301_counted(force_sequential, fail_spawn, || {
                super::render_all_pages(&direct, 72.0)
            });
            assert_eq!(legacy, pages, "{name} legacy PNG bytes");
            separate.push(pages);
            assert_eq!(counts.preparations, expected, "{name} render_all_pages");
            let (container, counts) = fx301_counted(force_sequential, fail_spawn, || {
                match render_pages(&direct, &all, tiff).unwrap() {
                    RasterOutput::MultiPageTiff(bytes) => bytes,
                    RasterOutput::SeparatePages(_) => unreachable!(),
                }
            });
            assert_eq!(
                fx301_hash_bytes(FX301_FNV_OFFSET, &container),
                FX301_TIFF_BYTES,
                "{name}"
            );
            assert_eq!(counts.preparations, 1, "{name} tiff");
        }
        assert!(separate.iter().all(|pages| *pages == separate[0]));

        // One slot: A,B,A prepares three times, A,invalid,A prepares A, tries
        // the invalid image and then hits A, and an invalid image is retried.
        // Each paint context keeps its own crop, mask and group output.
        let crop_group = |child: PositionedElement, opacity: f64| {
            PositionedElement::Group(GroupElement {
                transform: Transform::IDENTITY,
                clip: Some(Path::rect(oxml_layout::Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 12.0,
                    height: 8.0,
                })),
                opacity,
                effects: vec![],
                children: vec![child],
            })
        };
        let sequences = LayoutResult::new(
            vec![
                fx301_page(vec![
                    fx301_image(1.0, &a, "image/png"),
                    fx301_image(20.0, &b, "image/png"),
                    fx301_image(40.0, &a, "image/png"),
                ]),
                fx301_page(vec![
                    fx301_image(1.0, &a, "image/png"),
                    fx301_image(20.0, &broken, "image/png"),
                    crop_group(fx301_image(4.0, &a, "image/png"), 0.5),
                    fx301_image(30.0, &broken, "image/png"),
                    fx301_image(40.0, &broken, "image/png"),
                ]),
                fx301_page(vec![
                    fx301_image(1.0, &std::sync::Arc::from(&[][..]), "image/png"),
                    crop_group(fx301_image(4.0, &b, "image/png"), 0.0),
                    PositionedElement::MarkedContent {
                        structure: None,
                        children: vec![fx301_image(20.0, &a, "image/png")],
                    },
                ]),
            ],
            vec![],
            None,
            vec![],
        );
        let pages: Vec<usize> = (0..3).collect();
        let (outputs, counts) = fx301_counted(true, false, || {
            match render_pages(&sequences, &pages, png).unwrap() {
                RasterOutput::SeparatePages(pages) => pages,
                RasterOutput::MultiPageTiff(_) => unreachable!(),
            }
        });
        assert_eq!(fx301_png_pixels_fnv(&outputs), FX301_SEQUENCE_PIXELS);
        // Page 0 prepares A, B, A. Page 1 hits A, tries the invalid image three
        // times and hits A between them. Page 2 skips the empty image and the
        // transparent group and hits A in the marked content.
        assert_eq!(counts.preparations, 3 + 3);
        // A fresh public call starts empty, the legacy single page included.
        let (single, counts) = fx301_counted(true, false, || {
            super::render_page_to_png(&sequences, 1, 72.0).unwrap()
        });
        assert_eq!(
            single, outputs[1],
            "single-page and selected-page PNG bytes"
        );
        assert_eq!(counts.preparations, 1 + 3);
    }

    #[test]
    fn fx305_bounded_jobs_and_pending_results() {
        use crate::tests::{fx305_expect_parallel, fx305_run};
        use crate::{Fx305Probe, render_to_pdf_checked};
        let layout = fx305_direct_pages(8);
        let all: Vec<usize> = (0..8).collect();
        let options = RasterOptions {
            dpi: 36.0,
            format: RasterFormat::Png {
                transparent_background: false,
            },
        };
        let (expected, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || render_pages(&layout, &all, options).unwrap(),
        );
        // The first earlier job stalls until its later job is done, and each
        // worker waits until its caller partner started, so the two jobs of
        // the first pair overlap in time. No other job may start, and no
        // result from another pair may be pending when a job starts.
        let stalled = Fx305Probe {
            stall: vec![("raster", 0)],
            partner_gate: true,
            ..Fx305Probe::default()
        };
        let (output, probe) = fx305_run(stalled, || render_pages(&layout, &all, options).unwrap());
        assert_eq!(output, expected);
        let window = if fx305_expect_parallel() { 2 } else { 1 };
        {
            let state = probe.state.lock().unwrap();
            let pairs = [(0, 1), (2, 3), (4, 5), (6, 7)];
            let (mut violations, live) = crate::tests::fx305_window_violations(
                &state,
                "raster",
                &pairs,
                fx305_expect_parallel(),
            );
            if state.started_during_stall != vec![window] {
                violations.push(format!(
                    "started_during_stall {:?}",
                    state.started_during_stall
                ));
            }
            if state.started.len() != 8 {
                violations.push(format!("started {}", state.started.len()));
            }
            let workers = state
                .completed
                .iter()
                .filter(|(_, _, worker)| *worker)
                .count();
            if workers != if fx305_expect_parallel() { 4 } else { 0 } {
                violations.push(format!("worker jobs {workers}"));
            }
            println!(
                "fx305 raster ledger live_peak={live:?} max_held_bytes={} \
                 capacities={:?} workspace={:?}",
                state.max_held_bytes, state.capacities, state.workspace
            );
            assert!(
                violations.is_empty(),
                "raster window violations {violations:?}"
            );
            assert_eq!(state.max_held_bytes > 0, fx305_expect_parallel());
        }

        // The same bound holds for PDF page content after fonts and images.
        let (expected_pdf, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || render_to_pdf_checked(&layout).unwrap(),
        );
        let stalled = Fx305Probe {
            stall: vec![("page", 0)],
            partner_gate: true,
            ..Fx305Probe::default()
        };
        let (pdf, probe) = fx305_run(stalled, || render_to_pdf_checked(&layout).unwrap());
        assert!(pdf == expected_pdf);
        let state = probe.state.lock().unwrap();
        let [observed] = state.started_during_stall[..] else {
            panic!("one stall: {:?}", state.started_during_stall);
        };
        let pages_started = state.started[..observed]
            .iter()
            .filter(|(stage, _)| *stage == "page")
            .count();
        let pairs = [(0, 1), (2, 3), (4, 5), (6, 7)];
        let (mut violations, live) =
            crate::tests::fx305_window_violations(&state, "page", &pairs, fx305_expect_parallel());
        if pages_started != window {
            violations.push(format!("pages started during stall {pages_started}"));
        }
        println!(
            "fx305 page ledger live_peak={live:?} max_held_bytes={}",
            state.max_held_bytes
        );
        assert!(
            violations.is_empty(),
            "page window violations {violations:?}"
        );
    }

    #[test]
    fn fx305_raster_errors_and_frontier() {
        use super::{RasterError, render_all_pages};
        use crate::Fx305Probe;
        use crate::tests::{fx305_expect_parallel, fx305_panic, fx305_run};
        let direct = fx305_direct_pages(3);
        let png = RasterOptions {
            dpi: 36.0,
            format: RasterFormat::Png {
                transparent_background: true,
            },
        };
        let jpeg = RasterOptions {
            dpi: 72.0,
            format: RasterFormat::Jpeg { quality: 60 },
        };
        // Earlier failed page versus a later panicking page.
        let zero = PageFrame::new(1, 0.0, 50.0, vec![]);
        let wide = PageFrame::new(1, 70_000.0, 1.0, vec![]);
        for (first, options) in [(zero.clone(), png), (wide, jpeg)] {
            let layout = layout(vec![first, direct.pages[1].as_ref().clone()]);
            for force_sequential in [true, false] {
                let probe = Fx305Probe {
                    force_sequential,
                    panic_job: vec![("raster", 1)],
                    ..Fx305Probe::default()
                };
                let (result, probe) = fx305_run(probe, || render_pages(&layout, &[0, 1], options));
                assert_eq!(result, Err(RasterError::InvalidDimensions));
                let ran_later = probe.state.lock().unwrap().started.contains(&("raster", 1));
                assert_eq!(ran_later, !force_sequential && fx305_expect_parallel());
            }
        }
        // An earlier consumer panic precedes a later job panic.
        for force_sequential in [true, false] {
            let probe = Fx305Probe {
                force_sequential,
                panic_job: vec![("raster", 2)],
                panic_consumer: vec![("raster", 0)],
                ..Fx305Probe::default()
            };
            let (message, _) = fx305_panic(probe, || render_pages(&direct, &[0, 2, 1], png));
            assert_eq!(
                message.as_deref(),
                Some("fx305 injected consumer panic raster 0")
            );
            let probe = Fx305Probe {
                force_sequential,
                panic_job: vec![("legacy", 1)],
                panic_consumer: vec![("legacy", 0)],
                ..Fx305Probe::default()
            };
            let (message, _) = fx305_panic(probe, || render_all_pages(&direct, 36.0));
            assert_eq!(
                message.as_deref(),
                Some("fx305 injected consumer panic legacy 0")
            );
        }
        // Legacy omission order: an earlier skipped page is normal progress.
        let skipping = layout(vec![
            zero,
            direct.pages[0].as_ref().clone(),
            direct.pages[1].as_ref().clone(),
        ]);
        let (expected, _) = fx305_run(
            Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            },
            || render_all_pages(&skipping, 36.0),
        );
        assert_eq!(expected.len(), 2);
        let (images, _) = fx305_run(
            Fx305Probe {
                stall: vec![("legacy", 0)],
                ..Fx305Probe::default()
            },
            || render_all_pages(&skipping, 36.0),
        );
        assert_eq!(images, expected);
        // Validation order and TIFF stay sequential with no job.
        for (pages, options, error) in [
            (
                &[][..],
                RasterOptions {
                    dpi: f64::NAN,
                    format: RasterFormat::Tiff,
                },
                RasterError::InvalidDpi,
            ),
            (
                &[0, 0][..],
                RasterOptions {
                    dpi: 72.0,
                    format: RasterFormat::Jpeg { quality: 0 },
                },
                RasterError::InvalidJpegQuality { quality: 0 },
            ),
        ] {
            let (result, probe) = fx305_run(Fx305Probe::default(), || {
                render_pages(&direct, pages, options)
            });
            assert_eq!(result, Err(error));
            assert!(probe.state.lock().unwrap().started.is_empty());
        }
        let tiff = RasterOptions {
            dpi: 24.0,
            format: RasterFormat::Tiff,
        };
        let (output, probe) = fx305_run(Fx305Probe::default(), || {
            render_pages(&direct, &[2, 0, 1], tiff).unwrap()
        });
        assert!(matches!(output, RasterOutput::MultiPageTiff(_)));
        assert!(probe.state.lock().unwrap().started.is_empty());
    }

    #[test]
    fn fx507_raster_bounds_deep_groups_and_oversized_jpeg_dimensions() {
        // Build a real valid 4x4 JPEG so oversized-dimension rejection proves
        // the upfront MAX_RASTER_PIXELS guard fires before decoding.
        let tiny_page = PageFrame::new(
            1,
            4.0,
            4.0,
            vec![PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 4.0,
                    height: 4.0,
                },
                color: Color::BLACK,
            }],
        );
        let jpeg_layout = LayoutResult::new(vec![tiny_page.into()], Vec::new(), None, Vec::new());
        let RasterOutput::SeparatePages(jpeg_pages) = render_pages(
            &jpeg_layout,
            &[0],
            RasterOptions {
                dpi: 72.0,
                format: RasterFormat::Jpeg { quality: 80 },
            },
        )
        .unwrap() else {
            panic!("expected JPEG page output");
        };
        let valid_jpeg = &jpeg_pages[0];
        assert!(decode_jpeg_pixmap(valid_jpeg, 4, 4).is_some());
        assert!(decode_jpeg_pixmap(valid_jpeg, 0, 4).is_none());

        // Real valid 4100x4096 JPEG (16,793,600 > MAX_RASTER_PIXELS = 16,777,216):
        // reverting the MAX_RASTER_PIXELS guard would let zune-jpeg decode it and
        // return Some(pixmap), so this assertion strictly discriminates the cap.
        let mut oversized_jpeg = Vec::new();
        super::JpegEncoder::new(&mut oversized_jpeg, 10)
            .encode(
                &vec![128u8; 4100 * 4096],
                4100,
                4096,
                super::JpegColorType::Luma,
            )
            .unwrap();
        assert!(decode_jpeg_pixmap(&oversized_jpeg, 4100, 4096).is_none());
        assert!(
            super::prepare_image_pixmap(&oversized_jpeg, crate::image::ImageDecodeRoute::Jpeg, &[])
                .is_none()
        );

        let center_is_painted = |depth: usize, opacity: f64| -> bool {
            let mut elem = PositionedElement::FilledRect {
                rect: Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 16.0,
                    height: 16.0,
                },
                color: Color::BLACK,
            };
            for _ in 0..depth {
                elem = PositionedElement::Group(GroupElement {
                    transform: Transform::IDENTITY,
                    clip: None,
                    opacity,
                    effects: Vec::new(),
                    children: vec![elem],
                });
            }
            let page = PageFrame::new(1, 16.0, 16.0, vec![elem]);
            let pixmap = render_page_to_pixmap(&page, &[], 72.0).unwrap();
            let px = pixmap.pixel(8, 8).unwrap();
            px.red() < 255 || px.green() < 255 || px.blue() < 255
        };

        // Opaque nesting depth 63 renders; depth 64 hits MAX_ELEMENT_NESTING_DEPTH.
        assert!(center_is_painted(63, 1.0));
        assert!(!center_is_painted(64, 1.0));

        // Translucent layer depth 16 renders; depth 17 hits MAX_RASTER_LAYER_DEPTH.
        assert!(center_is_painted(16, 0.99));
        assert!(!center_is_painted(17, 0.99));
    }

    #[test]
    fn fx549_decode_jpeg_pixmap_handles_adobe_cmyk_jpeg() {
        // Pure red in standard CMYK (C=0%, M=100%, Y=100%, K=0% -> [0, 255, 255, 0])
        // and pure white ([0, 0, 0, 0]), encoded both as Adobe CMYK and Adobe YCCK.
        let mut cmyk_red = Vec::new();
        super::JpegEncoder::new(&mut cmyk_red, 100)
            .encode(&[0u8, 255, 255, 0], 1, 1, super::JpegColorType::Cmyk)
            .unwrap();
        let mut ycck_red = Vec::new();
        super::JpegEncoder::new(&mut ycck_red, 100)
            .encode(&[0u8, 255, 255, 0], 1, 1, super::JpegColorType::CmykAsYcck)
            .unwrap();
        let mut ycck_white = Vec::new();
        super::JpegEncoder::new(&mut ycck_white, 100)
            .encode(&[0u8, 0, 0, 0], 1, 1, super::JpegColorType::CmykAsYcck)
            .unwrap();
        let pix_cmyk = decode_jpeg_pixmap(&cmyk_red, 1, 1).expect("CMYK JPEG must rasterize");
        let pix_ycck = decode_jpeg_pixmap(&ycck_red, 1, 1).expect("YCCK JPEG must rasterize");
        let pix_white =
            decode_jpeg_pixmap(&ycck_white, 1, 1).expect("YCCK white JPEG must rasterize");
        let px1 = pix_cmyk.pixel(0, 0).unwrap();
        let px2 = pix_ycck.pixel(0, 0).unwrap();
        let px3 = pix_white.pixel(0, 0).unwrap();
        assert!(
            px1.red() >= 245 && px1.green() <= 15 && px1.blue() <= 15 && px1.alpha() == 255,
            "Adobe CMYK red must rasterize to red RGBA, got {px1:?}"
        );
        assert!(
            px2.red() >= 245 && px2.green() <= 15 && px2.blue() <= 15 && px2.alpha() == 255,
            "Adobe YCCK red must rasterize to red RGBA, got {px2:?}"
        );
        assert!(
            px3.red() >= 245 && px3.green() >= 245 && px3.blue() >= 245 && px3.alpha() == 255,
            "Adobe YCCK white must rasterize to white RGBA, got {px3:?}"
        );

        // D2: 3-channel RGB JPEG with an Adobe APP14 marker (transform=0) and
        // standard component IDs (1, 2, 3) must decode as RGBA rather than
        // failing by requesting CMYK output.
        let mut rgb_jpeg = Vec::new();
        super::JpegEncoder::new(&mut rgb_jpeg, 100)
            .encode(&[240u8, 20, 30], 1, 1, super::JpegColorType::Rgb)
            .unwrap();
        let app14 = [
            0xff, 0xee, 0x00, 0x0e, b'A', b'd', b'o', b'b', b'e', 0x00, 0x64, 0x00, 0x00, 0x00,
            0x00, 0x00,
        ];
        let mut rgb_with_app14 = Vec::with_capacity(rgb_jpeg.len() + app14.len());
        rgb_with_app14.extend_from_slice(&rgb_jpeg[..2]);
        rgb_with_app14.extend_from_slice(&app14);
        rgb_with_app14.extend_from_slice(&rgb_jpeg[2..]);
        let pix_rgb = decode_jpeg_pixmap(&rgb_with_app14, 1, 1)
            .expect("3-channel JPEG with Adobe APP14 transform=0 must still rasterize");
        assert_eq!(pix_rgb.width(), 1);
        assert_eq!(pix_rgb.height(), 1);
    }

    #[test]
    fn fx554_raster_horizontal_scale_renders_narrower_ink_span() {
        let mut fm = oxml_layout::FontManager::new_deterministic().expect("bundled fonts");
        let font_id = fm.resolve_font(None, false, false).expect("default font");
        let shaped = fm.shape_text(font_id, "MMMMMM", 24.0).expect("shape");
        let fonts = fm.all_font_data();
        let make_layout = |scale: Option<f64>| {
            let sx = scale.unwrap_or(1.0);
            let run = oxml_layout::GlyphRun {
                origin: Point { x: 10.0, y: 36.0 },
                font_id,
                font_size: 24.0,
                glyph_ids: shaped.glyph_ids.clone(),
                advances: shaped.advances.iter().map(|a| a * sx).collect(),
                color: Color::BLACK,
                bold: false,
                italic: false,
                text: "MMMMMM".to_owned(),
                source: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
                horizontal_scale: scale,
            };
            LayoutResult::new(
                vec![PageFrame::new(1, 220.0, 60.0, vec![PositionedElement::Text(run)]).into()],
                fonts.clone(),
                None,
                Vec::new(),
            )
        };

        let ink_span = |scale: Option<f64>| -> u32 {
            let img = super::render_page_to_rgb(&make_layout(scale), 0, 72.0).expect("render");
            let mut min_x = img.width;
            let mut max_x = 0u32;
            for y in 0..img.height {
                for x in 0..img.width {
                    let off = ((y * img.width + x) * 3) as usize;
                    if img.rgb[off] < 200 || img.rgb[off + 1] < 200 || img.rgb[off + 2] < 200 {
                        min_x = min_x.min(x);
                        max_x = max_x.max(x);
                    }
                }
            }
            assert!(max_x > min_x, "expected visible ink for scale={scale:?}");
            max_x - min_x
        };

        let span_100 = ink_span(None);
        let span_50 = ink_span(Some(0.5));
        assert!(
            span_50 * 2 <= span_100 + 8 && span_50 >= span_100 / 3,
            "50% raster horizontal scale must halve ink span: span_100={span_100} span_50={span_50}"
        );
    }
}
