//! Image embedding for PDF output (JPEG pass-through, PNG decompression).

use oxml_media::{ImageFormat, probe};

/// Decoded image data ready for PDF embedding.
pub(crate) struct DecodedImage {
    /// Raw pixel data (RGB or grayscale) or JPEG bytes for pass-through.
    pub data: Vec<u8>,
    /// Alpha channel data (if present), for a soft mask.
    pub alpha: Option<Vec<u8>>,
    /// Image width in pixels.
    pub width: u32,
    /// Image height in pixels.
    pub height: u32,
    /// Color space: "DeviceRGB", "DeviceGray".
    pub color_space: &'static str,
    /// Whether data is raw JPEG (pass through with DCTDecode).
    pub is_jpeg: bool,
}

/// The shared decoder's paint eligibility. Classification may allocate a checked raster.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ImageDrawClass {
    Drawn,
    UnsupportedFormat { kind: &'static str },
    CouldNotDecode,
    NotThisDecoder,
}

/// Classify actual image bytes before considering a declared metafile MIME type.
pub fn classify_image_draw(data: &[u8], content_type: &str) -> ImageDrawClass {
    use ImageDrawClass::*;
    match ImageFormat::sniff(data) {
        Some(ImageFormat::Png | ImageFormat::Jpeg | ImageFormat::Tiff) => {
            if decode_image(data, content_type).is_some() {
                Drawn
            } else {
                CouldNotDecode
            }
        }
        Some(ImageFormat::Emf) => {
            if decode_emf(data).is_some() {
                Drawn
            } else {
                UnsupportedFormat { kind: "emf" }
            }
        }
        Some(ImageFormat::Wmf) => UnsupportedFormat { kind: "wmf" },
        Some(_) => NotThisDecoder,
        None => match content_type {
            "image/emf" | "image/x-emf" => UnsupportedFormat { kind: "emf" },
            "image/wmf" | "image/x-wmf" => UnsupportedFormat { kind: "wmf" },
            _ => NotThisDecoder,
        },
    }
}

/// Decode image bytes into a format suitable for PDF embedding.
///
/// JPEG images are passed through directly (the PDF viewer decodes them).
/// PNG images are decoded to raw RGB/RGBA pixels.
pub(crate) fn decode_image(data: &[u8], content_type: &str) -> Option<DecodedImage> {
    decode_selected_image(data, image_decode_route(data, content_type))
}

/// The backend decoder branch `decode_image` selects for these bytes and MIME.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum ImageDecodeRoute {
    Png,
    Jpeg,
    Tiff,
    Emf,
    Other,
}

/// Sniffed bytes override the declared MIME for PNG, JPEG, TIFF and EMF.
/// Otherwise a case-sensitive jpeg/jpg or tiff/tif MIME selects that route.
pub(crate) fn image_decode_route(data: &[u8], content_type: &str) -> ImageDecodeRoute {
    match ImageFormat::sniff(data) {
        Some(ImageFormat::Png) => ImageDecodeRoute::Png,
        Some(ImageFormat::Jpeg) => ImageDecodeRoute::Jpeg,
        Some(ImageFormat::Tiff) => ImageDecodeRoute::Tiff,
        Some(ImageFormat::Emf) => ImageDecodeRoute::Emf,
        _ if content_type.contains("jpeg") || content_type.contains("jpg") => {
            ImageDecodeRoute::Jpeg
        }
        _ if content_type.contains("tiff") || content_type.contains("tif") => {
            ImageDecodeRoute::Tiff
        }
        _ => ImageDecodeRoute::Other,
    }
}

/// Run the complete decoder of one already selected route.
pub(crate) fn decode_selected_image(data: &[u8], route: ImageDecodeRoute) -> Option<DecodedImage> {
    match route {
        ImageDecodeRoute::Png => decode_png(data),
        ImageDecodeRoute::Jpeg => decode_jpeg(data),
        ImageDecodeRoute::Tiff => decode_tiff(data),
        ImageDecodeRoute::Emf => decode_emf(data),
        ImageDecodeRoute::Other => decode_png_or_other(data),
    }
}

/// Maximum pixel count accepted by `decode_tiff` (16 megapixels = 64 MiB at 4 bpp).
const MAX_TIFF_PIXELS: usize = 16 * 1024 * 1024;
/// Maximum internal buffer size configured on the `tiff` decoder (64 MiB).
const MAX_TIFF_BUFFER_BYTES: usize = 64 * 1024 * 1024;

/// Decode a single- or multi-page TIFF (first IFD) into raw RGB/Gray + alpha.
fn decode_tiff(data: &[u8]) -> Option<DecodedImage> {
    let mut limits = tiff::decoder::Limits::default();
    limits.decoding_buffer_size = MAX_TIFF_BUFFER_BYTES;
    limits.intermediate_buffer_size = MAX_TIFF_BUFFER_BYTES;
    limits.ifd_value_size = 1024 * 1024;
    let mut decoder = tiff::decoder::Decoder::new(std::io::Cursor::new(data))
        .ok()?
        .with_limits(limits);
    let (width, height) = decoder.dimensions().ok()?;
    if width == 0 || height == 0 {
        return None;
    }
    let pixel_count = (width as usize).checked_mul(height as usize)?;
    if pixel_count > MAX_TIFF_PIXELS {
        return None;
    }
    let colortype = decoder.colortype().ok()?;
    let decoded = decoder.read_image().ok()?;
    let samples_u8: Vec<u8> = match decoded {
        tiff::decoder::DecodingResult::U8(v) => v,
        tiff::decoder::DecodingResult::U16(v) => v.into_iter().map(|s| (s >> 8) as u8).collect(),
        _ => return None,
    };
    match colortype {
        tiff::ColorType::RGB(8) | tiff::ColorType::RGB(16) => {
            if samples_u8.len() < pixel_count.checked_mul(3)? {
                return None;
            }
            Some(DecodedImage {
                data: samples_u8[..pixel_count * 3].to_vec(),
                alpha: None,
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        tiff::ColorType::RGBA(8) | tiff::ColorType::RGBA(16) => {
            if samples_u8.len() < pixel_count.checked_mul(4)? {
                return None;
            }
            let mut rgb = Vec::with_capacity(pixel_count * 3);
            let mut alpha = Vec::with_capacity(pixel_count);
            for chunk in samples_u8[..pixel_count * 4].chunks_exact(4) {
                rgb.extend_from_slice(&chunk[..3]);
                alpha.push(chunk[3]);
            }
            Some(DecodedImage {
                data: rgb,
                alpha: Some(alpha),
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        tiff::ColorType::Gray(8) | tiff::ColorType::Gray(16) => {
            if samples_u8.len() < pixel_count {
                return None;
            }
            Some(DecodedImage {
                data: samples_u8[..pixel_count].to_vec(),
                alpha: None,
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
            })
        }
        tiff::ColorType::GrayA(8) | tiff::ColorType::GrayA(16) => {
            if samples_u8.len() < pixel_count.checked_mul(2)? {
                return None;
            }
            let mut gray = Vec::with_capacity(pixel_count);
            let mut alpha = Vec::with_capacity(pixel_count);
            for chunk in samples_u8[..pixel_count * 2].chunks_exact(2) {
                gray.push(chunk[0]);
                alpha.push(chunk[1]);
            }
            Some(DecodedImage {
                data: gray,
                alpha: Some(alpha),
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
            })
        }
        tiff::ColorType::CMYK(8) | tiff::ColorType::CMYK(16) => {
            if samples_u8.len() < pixel_count.checked_mul(4)? {
                return None;
            }
            let mut rgb = Vec::with_capacity(pixel_count * 3);
            for chunk in samples_u8[..pixel_count * 4].chunks_exact(4) {
                let c = f32::from(chunk[0]) / 255.0;
                let m = f32::from(chunk[1]) / 255.0;
                let y = f32::from(chunk[2]) / 255.0;
                let k = f32::from(chunk[3]) / 255.0;
                rgb.push(((1.0 - c) * (1.0 - k) * 255.0).round() as u8);
                rgb.push(((1.0 - m) * (1.0 - k) * 255.0).round() as u8);
                rgb.push(((1.0 - y) * (1.0 - k) * 255.0).round() as u8);
            }
            Some(DecodedImage {
                data: rgb,
                alpha: None,
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        tiff::ColorType::Gray(1) => {
            let row_bytes = (width as usize).div_ceil(8);
            if samples_u8.len() < row_bytes.checked_mul(height as usize)? {
                return None;
            }
            let mut gray = Vec::with_capacity(pixel_count);
            for row in 0..height as usize {
                let row_slice = &samples_u8[row * row_bytes..(row + 1) * row_bytes];
                for col in 0..width as usize {
                    let bit = (row_slice[col / 8] >> (7 - (col % 8))) & 1;
                    gray.push(if bit != 0 { 255 } else { 0 });
                }
            }
            Some(DecodedImage {
                data: gray,
                alpha: None,
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
            })
        }
        _ => None,
    }
}

fn decode_jpeg(data: &[u8]) -> Option<DecodedImage> {
    let info = probe(data)?;
    if info.format != ImageFormat::Jpeg {
        return None;
    }

    Some(DecodedImage {
        data: data.to_vec(),
        alpha: None,
        width: info.width_px,
        height: info.height_px,
        color_space: "DeviceRGB",
        is_jpeg: true,
    })
}

fn decode_png_or_other(data: &[u8]) -> Option<DecodedImage> {
    // Use a minimal PNG decoder. We need to decode to raw pixels.
    // For simplicity, we'll parse the PNG ourselves for common cases,
    // or fall back to a basic RGBA decode.
    decode_png(data)
}

/// Minimal PNG decoding to raw RGB + optional alpha.
fn decode_png(data: &[u8]) -> Option<DecodedImage> {
    // Validate PNG signature
    if data.len() < 8 || &data[0..8] != b"\x89PNG\r\n\x1a\n" {
        return None;
    }

    let mut pos = 8;
    let mut width = 0u32;
    let mut height = 0u32;
    let mut bit_depth = 0u8;
    let mut color_type = 0u8;
    let mut interlace = 0u8;
    let mut idat_data = Vec::new();
    // Palette entries as RGB triples, for indexed images.
    let mut palette: Vec<u8> = Vec::new();
    // Per-palette-entry alpha. Only meaningful for indexed images, where tRNS
    // is a list of alpha bytes indexed the same way as PLTE.
    let mut palette_alpha: Vec<u8> = Vec::new();

    while pos + 8 <= data.len() {
        let chunk_len =
            u32::from_be_bytes([data[pos], data[pos + 1], data[pos + 2], data[pos + 3]]) as usize;
        let chunk_type = &data[pos + 4..pos + 8];
        let chunk_data_start = pos + 8;
        let chunk_data_end = chunk_data_start.checked_add(chunk_len)?;
        let chunk_end = chunk_data_end.checked_add(4)?;
        if chunk_end > data.len() {
            return None;
        }

        match chunk_type {
            b"IHDR" => {
                if chunk_len >= 13 {
                    let d = &data[chunk_data_start..];
                    width = u32::from_be_bytes([d[0], d[1], d[2], d[3]]);
                    height = u32::from_be_bytes([d[4], d[5], d[6], d[7]]);
                    bit_depth = d[8];
                    color_type = d[9];
                    interlace = d[12];
                }
            }
            b"IDAT" => {
                idat_data.extend_from_slice(&data[chunk_data_start..chunk_data_end]);
            }
            b"PLTE" => {
                palette.clear();
                palette.extend_from_slice(&data[chunk_data_start..chunk_data_end]);
            }
            b"tRNS" => {
                palette_alpha.clear();
                palette_alpha.extend_from_slice(&data[chunk_data_start..chunk_data_end]);
            }
            b"IEND" => break,
            _ => {}
        }

        pos = chunk_end;
    }

    if width == 0 || height == 0 || idat_data.is_empty() || bit_depth != 8 || interlace > 1 {
        return None;
    }

    // Decompress the IDAT data (zlib deflate)
    let decompressed = miniz_oxide::inflate::decompress_to_vec_zlib(&idat_data).ok()?;

    // Unfilter the scanlines
    let channels: usize = match color_type {
        0 => 1, // Grayscale
        2 => 3, // RGB
        3 => 1, // Indexed: one palette index per pixel
        4 => 2, // Grayscale + Alpha
        6 => 4, // RGBA
        _ => return None,
    };

    let width_usize = usize::try_from(width).ok()?;
    let height_usize = usize::try_from(height).ok()?;
    let stride = width_usize.checked_mul(channels)?;
    let output_bytes = stride.checked_mul(height_usize)?;
    let passes: &[(usize, usize, usize, usize)] = if interlace == 1 {
        &[
            (0, 0, 8, 8),
            (4, 0, 8, 8),
            (0, 4, 4, 8),
            (2, 0, 4, 4),
            (0, 2, 2, 4),
            (1, 0, 2, 2),
            (0, 1, 1, 2),
        ]
    } else {
        &[(0, 0, 1, 1)]
    };
    let mut expected = 0usize;
    for &(x0, y0, dx, dy) in passes {
        if x0 >= width_usize || y0 >= height_usize {
            continue;
        }
        let pass_width = (width_usize - 1 - x0) / dx + 1;
        let pass_height = (height_usize - 1 - y0) / dy + 1;
        expected = expected.checked_add(
            pass_width
                .checked_mul(channels)?
                .checked_add(1)?
                .checked_mul(pass_height)?,
        )?;
    }
    if decompressed.len() < expected {
        return None;
    }
    let mut unfiltered = vec![0u8; output_bytes];
    let mut cursor = 0usize;
    for &(x0, y0, dx, dy) in passes {
        if x0 >= width_usize || y0 >= height_usize {
            continue;
        }
        let pass_width = (width_usize - 1 - x0) / dx + 1;
        let pass_stride = pass_width.checked_mul(channels)?;
        let mut previous = vec![0u8; pass_stride];
        let mut row = vec![0u8; pass_stride];
        for y in (y0..height_usize).step_by(dy) {
            let filter = *decompressed.get(cursor)?;
            cursor = cursor.checked_add(1)?;
            let end = cursor.checked_add(pass_stride)?;
            let raw = decompressed.get(cursor..end)?;
            // Keep the established noninterlaced unknown-filter passthrough.
            // Adam7 has no such legacy representation and rejects bad filters.
            let filter = if interlace == 0 && filter > 4 {
                0
            } else {
                filter
            };
            unfilter_png_row(raw, &previous, &mut row, channels, filter)?;
            for (column, x) in (x0..width_usize).step_by(dx).enumerate() {
                let destination = y * stride + x * channels;
                unfiltered[destination..destination + channels]
                    .copy_from_slice(&row[column * channels..(column + 1) * channels]);
            }
            std::mem::swap(&mut row, &mut previous);
            cursor = end;
        }
    }

    // Separate color and alpha channels
    match color_type {
        0 => {
            // Grayscale
            Some(DecodedImage {
                data: unfiltered,
                alpha: None,
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
            })
        }
        2 => {
            // RGB
            Some(DecodedImage {
                data: unfiltered,
                alpha: None,
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        3 => {
            // Indexed colour: every byte is an index into the palette.
            // Word embeds these routinely, because most tools default to a
            // palette when an image has few colours.
            if palette.len() < 3 {
                return None;
            }
            let entries = palette.len() / 3;
            let pixel_count = unfiltered.len() / channels;
            let mut rgb = Vec::with_capacity(pixel_count * 3);
            let mut alpha = Vec::with_capacity(pixel_count);
            let mut all_opaque = true;
            for &index in unfiltered.iter().take(pixel_count) {
                let i = index as usize;
                if i < entries {
                    rgb.extend_from_slice(&palette[i * 3..i * 3 + 3]);
                } else {
                    // An index past the end of the palette is malformed. Emit
                    // black rather than dropping the whole image.
                    rgb.extend_from_slice(&[0, 0, 0]);
                }
                // tRNS may cover only the first few entries. Anything it does
                // not mention is opaque.
                let a = palette_alpha.get(i).copied().unwrap_or(255);
                if a != 255 {
                    all_opaque = false;
                }
                alpha.push(a);
            }
            Some(DecodedImage {
                data: rgb,
                // Match the RGBA path: no SMask when nothing is transparent.
                alpha: if all_opaque { None } else { Some(alpha) },
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        4 => {
            // Grayscale + Alpha
            let pixel_count = unfiltered.len() / channels;
            let mut gray = Vec::with_capacity(pixel_count);
            let mut alpha = Vec::with_capacity(pixel_count);
            for i in 0..pixel_count {
                gray.push(unfiltered[i * 2]);
                alpha.push(unfiltered[i * 2 + 1]);
            }
            Some(DecodedImage {
                data: gray,
                alpha: Some(alpha),
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
            })
        }
        6 => {
            // RGBA
            let pixel_count = unfiltered.len() / channels;
            let mut rgb = Vec::with_capacity(pixel_count * 3);
            let mut alpha = Vec::with_capacity(pixel_count);
            let mut all_opaque = true;
            for i in 0..pixel_count {
                rgb.push(unfiltered[i * 4]);
                rgb.push(unfiltered[i * 4 + 1]);
                rgb.push(unfiltered[i * 4 + 2]);
                let a = unfiltered[i * 4 + 3];
                alpha.push(a);
                if a != 255 {
                    all_opaque = false;
                }
            }
            // Skip alpha channel if fully opaque — avoids unnecessary SMask
            // that can cause subtle color rendering differences in PDF viewers
            Some(DecodedImage {
                data: rgb,
                alpha: if all_opaque { None } else { Some(alpha) },
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
            })
        }
        _ => None,
    }
}

/// A qualified PNG's concatenated IDAT stream, embedded unchanged with the PDF
/// PNG predictor. Only [`try_pdf_png_stream`] constructs it.
pub(crate) struct PngPredictorStream {
    /// Every IDAT chunk body, in order. Still zlib compressed.
    pub idat: Vec<u8>,
    pub width: u32,
    pub height: u32,
    /// 1 for grayscale, 3 for RGB.
    pub colors: u8,
}

/// Prove that `encoded`'s complete zlib stream reconstructs exactly the
/// ordinary decoder's `decoded` pixels, so the PDF reader can apply the same
/// PNG predictors. Every failure declines to the raw writer path. It is never
/// an image refusal and does not validate CRCs the ordinary decoder ignores.
pub(crate) fn try_pdf_png_stream(
    encoded: &[u8],
    decoded: &DecodedImage,
) -> Option<PngPredictorStream> {
    use miniz_oxide::inflate::TINFLStatus;
    use miniz_oxide::inflate::core::{DecompressorOxide, decompress, inflate_flags};
    #[cfg(test)]
    fx306_proof_work(0, 1);

    if encoded.get(..8)? != b"\x89PNG\r\n\x1a\n" {
        return None;
    }
    // Exactly IHDR, one or more consecutive IDAT, then an empty IEND that ends
    // the container. Any other chunk declines before it is listed, so the
    // scratch list holds only those three kinds, at most one entry per chunk
    // the accepted image already has. Order is checked once the list is whole.
    let mut chunks = Vec::new();
    let mut pos = 8usize;
    while pos < encoded.len() {
        let header = encoded.get(pos..pos.checked_add(8)?)?;
        let length = usize::try_from(u32::from_be_bytes(header[..4].try_into().ok()?)).ok()?;
        let body_start = pos.checked_add(8)?;
        let body_end = body_start.checked_add(length)?;
        let chunk_end = body_end.checked_add(4)?;
        if chunk_end > encoded.len() {
            return None;
        }
        let kind: [u8; 4] = header[4..8].try_into().ok()?;
        if !matches!(&kind, b"IHDR" | b"IDAT" | b"IEND") {
            return None;
        }
        chunks.push((kind, &encoded[body_start..body_end]));
        pos = chunk_end;
    }
    let (first, rest) = chunks.split_first()?;
    let (last, idats) = rest.split_last()?;
    if first.0 != *b"IHDR"
        || first.1.len() != 13
        || last.0 != *b"IEND"
        || !last.1.is_empty()
        || idats.is_empty()
        || idats.iter().any(|(kind, _)| kind != b"IDAT")
    {
        return None;
    }
    let ihdr = first.1;
    let width = u32::from_be_bytes(ihdr[0..4].try_into().ok()?);
    let height = u32::from_be_bytes(ihdr[4..8].try_into().ok()?);
    let (colors, color_space) = match ihdr[9] {
        0 => (1u8, "DeviceGray"),
        2 => (3u8, "DeviceRGB"),
        _ => return None,
    };
    if width == 0
        || height == 0
        || i32::try_from(width).is_err()
        || i32::try_from(height).is_err()
        || ihdr[8] != 8
        || ihdr[10..13] != [0, 0, 0]
        || decoded.is_jpeg
        || decoded.alpha.is_some()
        || decoded.width != width
        || decoded.height != height
        || decoded.color_space != color_space
    {
        return None;
    }
    let stride = usize::try_from(width)
        .ok()?
        .checked_mul(usize::from(colors))?;
    let rows = usize::try_from(height).ok()?;
    if decoded.data.len() != stride.checked_mul(rows)? {
        return None;
    }
    let expected = stride.checked_add(1)?.checked_mul(rows)?;

    let idat_len = idats
        .iter()
        .try_fold(0usize, |total, (_, body)| total.checked_add(body.len()))?;
    let mut idat = Vec::new();
    idat.try_reserve_exact(idat_len).ok()?;
    for (_, body) in idats {
        idat.extend_from_slice(body);
    }
    // One slot past the expected size exposes extra decoded bytes.
    let mut filtered = Vec::new();
    filtered.try_reserve_exact(expected.checked_add(1)?).ok()?;
    filtered.resize(expected + 1, 0);
    let mut inflater = DecompressorOxide::new();
    let (status, consumed, written) = decompress(
        &mut inflater,
        &idat,
        &mut filtered,
        0,
        inflate_flags::TINFL_FLAG_PARSE_ZLIB_HEADER
            | inflate_flags::TINFL_FLAG_USING_NON_WRAPPING_OUTPUT_BUF
            | inflate_flags::TINFL_FLAG_COMPUTE_ADLER32,
    );
    #[cfg(test)]
    fx306_proof_work(2, written);
    if status != TINFLStatus::Done || consumed != idat.len() || written != expected {
        return None;
    }

    let mut previous = Vec::new();
    previous.try_reserve_exact(stride).ok()?;
    previous.resize(stride, 0);
    let mut row = Vec::new();
    row.try_reserve_exact(stride).ok()?;
    row.resize(stride, 0);
    for (index, line) in filtered[..expected].chunks_exact(stride + 1).enumerate() {
        let filter = line[0];
        if filter > 4 {
            return None;
        }
        unfilter_png_row(&line[1..], &previous, &mut row, usize::from(colors), filter)?;
        #[cfg(test)]
        fx306_proof_work(3, 1);
        let start = index.checked_mul(stride)?;
        if decoded.data.get(start..start.checked_add(stride)?)? != row.as_slice() {
            return None;
        }
        std::mem::swap(&mut row, &mut previous);
    }
    #[cfg(test)]
    fx306_proof_work(1, 1);
    Some(PngPredictorStream {
        idat,
        width,
        height,
        colors,
    })
}

#[cfg(test)]
thread_local! {
    /// Predictor proof work on this thread: attempts, qualified streams,
    /// inflated bytes and reconstructed rows.
    pub(crate) static FX306_PROOF_WORK: std::cell::Cell<[usize; 4]> =
        const { std::cell::Cell::new([0; 4]) };
}

#[cfg(test)]
fn fx306_proof_work(slot: usize, amount: usize) {
    FX306_PROOF_WORK.with(|work| {
        let mut counts = work.get();
        counts[slot] += amount;
        work.set(counts);
    });
}

fn unfilter_png_row(
    raw: &[u8],
    previous: &[u8],
    out: &mut [u8],
    channels: usize,
    filter: u8,
) -> Option<()> {
    for (i, &value) in raw.iter().enumerate() {
        let left = if i >= channels { out[i - channels] } else { 0 };
        let up = previous[i];
        let upper_left = if i >= channels {
            previous[i - channels]
        } else {
            0
        };
        let predictor = match filter {
            0 => 0,
            1 => left,
            2 => up,
            3 => ((u16::from(left) + u16::from(up)) / 2) as u8,
            4 => paeth_predictor(i32::from(left), i32::from(up), i32::from(upper_left)),
            _ => return None,
        };
        out[i] = value.wrapping_add(predictor);
    }
    Some(())
}

// The player uses deterministic raster approximations, not exact native GDI coverage.
fn emf_rgba_bytes(width: u32, height: u32) -> Option<usize> {
    let bytes = u64::from(width)
        .checked_mul(u64::from(height))?
        .checked_mul(4)?;
    if bytes == 0 || bytes > 64 * 1024 * 1024 {
        return None;
    }
    usize::try_from(bytes).ok()
}
#[derive(Clone, Copy)]
struct EmfPen {
    color: tiny_skia::Color,
    width: f64,
    geometric: bool,
    style: u32,
}
impl EmfPen {
    fn cosmetic(color: tiny_skia::Color) -> Self {
        Self {
            color,
            width: 0.0,
            geometric: false,
            style: 0,
        }
    }
}
fn decode_emf(data: &[u8]) -> Option<DecodedImage> {
    let info = probe(data)?;
    if info.format != ImageFormat::Emf {
        return None;
    }
    let declared = usize::try_from(emf_u32(data, 48)?).ok()?;
    let data = data.get(..declared)?;
    let scale = (1024 / info.width_px.max(info.height_px)).clamp(1, 8);
    let (out_w, out_h) = (
        info.width_px.checked_mul(scale)?,
        info.height_px.checked_mul(scale)?,
    );
    emf_rgba_bytes(out_w, out_h)?;
    let bounds = (emf_i32(data, 8)?, emf_i32(data, 12)?);
    let positive_bounds = i64::from(emf_i32(data, 16)?) - i64::from(bounds.0) + 1 > 0
        && i64::from(emf_i32(data, 20)?) - i64::from(bounds.1) + 1 > 0;
    let origin = if positive_bounds {
        (f64::from(bounds.0), f64::from(bounds.1))
    } else {
        (
            f64::from(emf_i32(data, 24)?) * 96.0 / 2540.0,
            f64::from(emf_i32(data, 28)?) * 96.0 / 2540.0,
        )
    };
    // Invalid reference-device metrics use an explicit96dpi mapping approximation.
    let dpi = |pixels, mm| {
        if pixels > 0 && mm > 0 {
            f64::from(pixels) * 25.4 / f64::from(mm)
        } else {
            96.0
        }
    };
    let dpi = (
        dpi(emf_i32(data, 72)?, emf_i32(data, 80)?),
        dpi(emf_i32(data, 76)?, emf_i32(data, 84)?),
    );
    let mut pixmap = tiny_skia::Pixmap::new(out_w, out_h)?;
    let mut player = EmfPlayer {
        state: EmfState::default(),
        saved: Vec::new(),
        objects: std::collections::HashMap::new(),
        path: None,
        closed_path: None,
        origin,
        scale: f64::from(scale),
        dpi,
        drew: false,
    };
    let mut offset = usize::try_from(emf_u32(data, 4)?).ok()?;
    while offset + 8 <= data.len() {
        let kind = emf_u32(data, offset)?;
        let size = usize::try_from(emf_u32(data, offset + 4)?).ok()?;
        if size < 8 || size % 4 != 0 {
            return None;
        }
        let record = data.get(offset..offset.checked_add(size)?)?;
        if kind == 14 {
            break; // EMR_EOF
        }
        player.play(kind, record, &mut pixmap);
        offset += size;
    }
    if !player.drew || !pixmap.pixels().iter().any(|pixel| pixel.alpha() != 0) {
        return None;
    }

    let pixel_count = pixmap.width() as usize * pixmap.height() as usize;
    let mut rgb = Vec::with_capacity(pixel_count * 3);
    let mut alpha = Vec::with_capacity(pixel_count);
    for pixel in pixmap.pixels() {
        let colour = pixel.demultiply();
        rgb.extend_from_slice(&[colour.red(), colour.green(), colour.blue()]);
        alpha.push(colour.alpha());
    }
    let opaque = alpha.iter().all(|&value| value == 255);
    Some(DecodedImage {
        data: rgb,
        alpha: (!opaque).then_some(alpha),
        width: pixmap.width(),
        height: pixmap.height(),
        color_space: "DeviceRGB",
        is_jpeg: false,
    })
}

fn emf_u32(data: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        data.get(offset..offset.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn emf_i32(data: &[u8], offset: usize) -> Option<i32> {
    emf_u32(data, offset).map(|value| value as i32)
}

fn emf_i16(data: &[u8], offset: usize) -> Option<i16> {
    Some(i16::from_le_bytes(
        data.get(offset..offset.checked_add(2)?)?.try_into().ok()?,
    ))
}

fn emf_f32(data: &[u8], offset: usize) -> Option<f32> {
    emf_u32(data, offset).map(f32::from_bits)
}

/// A COLORREF is 0x00BBGGRR.
fn emf_colour(value: u32) -> tiny_skia::Color {
    tiny_skia::Color::from_rgba8(
        (value & 0xff) as u8,
        ((value >> 8) & 0xff) as u8,
        ((value >> 16) & 0xff) as u8,
        255,
    )
}

#[derive(Clone, Copy)]
enum EmfObject {
    /// A pen colour and logical width, or the null pen.
    Pen(Option<EmfPen>),
    /// A solid brush colour, or the null brush.
    Brush(Option<tiny_skia::Color>),
    Other,
}

const MAX_EMF_SAVEDC_DEPTH: usize = 64;
const MAX_EMF_CLIP_RECTS: usize = 65_536;

#[derive(Clone)]
struct EmfState {
    world: [f64; 6],
    window_origin: (f64, f64),
    window_extent: (f64, f64),
    viewport_origin: (f64, f64),
    viewport_extent: (f64, f64),
    map_mode: u32,
    pen: Option<EmfPen>,
    brush: Option<tiny_skia::Color>,
    fill_rule: tiny_skia::FillRule,
    current: (f64, f64),
    clip: Option<tiny_skia::Mask>,
}

impl Default for EmfState {
    fn default() -> Self {
        Self {
            world: [1.0, 0.0, 0.0, 1.0, 0.0, 0.0],
            window_origin: (0.0, 0.0),
            window_extent: (1.0, 1.0),
            viewport_origin: (0.0, 0.0),
            viewport_extent: (1.0, 1.0),
            map_mode: 1,
            pen: Some(EmfPen::cosmetic(tiny_skia::Color::BLACK)),
            brush: Some(tiny_skia::Color::WHITE),
            fill_rule: tiny_skia::FillRule::EvenOdd,
            current: (0.0, 0.0),
            clip: None,
        }
    }
}

struct EmfPlayer {
    state: EmfState,
    saved: Vec<EmfState>,
    objects: std::collections::HashMap<u32, EmfObject>,
    /// The figure being built inside BEGINPATH and ENDPATH.
    path: Option<tiny_skia::PathBuilder>,
    /// The path ENDPATH closed, for FILLPATH and STROKEPATH.
    closed_path: Option<tiny_skia::Path>,
    /// The picture frame's top-left corner in device pixels.
    origin: (f64, f64),
    scale: f64,
    dpi: (f64, f64),
    drew: bool,
}

impl EmfPlayer {
    /// Logical coordinates to raster pixels: world transform, then the
    /// window-to-viewport mapping, then the frame.
    fn map(&self, (x, y): (f64, f64)) -> (f32, f32) {
        let [m11, m12, m21, m22, dx, dy] = self.state.world;
        let page = (m11 * x + m21 * y + dx, m12 * x + m22 * y + dy);
        let state = &self.state;
        let (sx, sy) = match state.map_mode {
            2..=6 => {
                let divisor = [254.0, 2540.0, 100.0, 1000.0, 1440.0][(state.map_mode - 2) as usize];
                (self.dpi.0 / divisor, -self.dpi.1 / divisor)
            }
            7 | 8 => {
                let (sx, sy) = (
                    state.viewport_extent.0 / state.window_extent.0,
                    state.viewport_extent.1 / state.window_extent.1,
                );
                if state.map_mode == 7 {
                    let physical = (sx.abs() / self.dpi.0).min(sy.abs() / self.dpi.1);
                    (
                        sx.signum() * physical * self.dpi.0,
                        sy.signum() * physical * self.dpi.1,
                    )
                } else {
                    (sx, sy)
                }
            }
            _ => (1.0, 1.0),
        };
        let device = (
            (page.0 - state.window_origin.0) * sx + state.viewport_origin.0,
            (page.1 - state.window_origin.1) * sy + state.viewport_origin.1,
        );
        (
            ((device.0 - self.origin.0) * self.scale) as f32,
            ((device.1 - self.origin.1) * self.scale) as f32,
        )
    }

    /// How many raster pixels one logical unit spans, averaged over x and y.
    fn length_scale(&self) -> f64 {
        let zero = self.map((0.0, 0.0));
        let x = self.map((1.0, 0.0));
        let y = self.map((0.0, 1.0));
        let distance = |a: (f32, f32), b: (f32, f32)| f64::from((a.0 - b.0).hypot(a.1 - b.1));
        (distance(zero, x) + distance(zero, y)) / 2.0
    }

    fn play(&mut self, kind: u32, record: &[u8], pixmap: &mut tiny_skia::Pixmap) {
        let _ = self.play_record(kind, record, pixmap);
    }

    fn play_record(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let pair = |offset: usize| -> Option<(f64, f64)> {
            Some((
                f64::from(emf_i32(record, offset)?),
                f64::from(emf_i32(record, offset + 4)?),
            ))
        };
        match kind {
            9 => {
                let extent = pair(8)?;
                if matches!(self.state.map_mode, 7 | 8) && extent.0 != 0.0 && extent.1 != 0.0 {
                    self.state.window_extent = extent;
                }
            }
            10 => self.state.window_origin = pair(8)?,
            11 => {
                let extent = pair(8)?;
                if matches!(self.state.map_mode, 7 | 8) && extent.0 != 0.0 && extent.1 != 0.0 {
                    self.state.viewport_extent = extent;
                }
            }
            12 => self.state.viewport_origin = pair(8)?,
            17 => {
                let mode = emf_u32(record, 8)?;
                if (1..=8).contains(&mode) {
                    self.state.map_mode = mode;
                }
            }
            19 => {
                self.state.fill_rule = if emf_u32(record, 8)? == 2 {
                    tiny_skia::FillRule::Winding
                } else {
                    tiny_skia::FillRule::EvenOdd
                }
            }
            29 | 30 => {
                let (left, top) = pair(8)?;
                let (right, bottom) = pair(16)?;
                let mut builder = tiny_skia::PathBuilder::new();
                self.add_polyline(
                    &mut builder,
                    &[(left, top), (right, top), (right, bottom), (left, bottom)],
                    true,
                );
                let mode = if kind == 30 { 1 } else { 4 };
                self.apply_clip_path(builder.finish(), tiny_skia::FillRule::Winding, mode, pixmap)?;
            }
            31 | 32 => {
                if matches!(self.state.map_mode, 7 | 8) {
                    let (xn, xd, yn, yd) = (
                        emf_i32(record, 8)?,
                        emf_i32(record, 12)?,
                        emf_i32(record, 16)?,
                        emf_i32(record, 20)?,
                    );
                    if xn == 0 || xd == 0 || yn == 0 || yd == 0 {
                        return None;
                    }
                    let old = if kind == 31 {
                        self.state.viewport_extent
                    } else {
                        self.state.window_extent
                    };
                    let extent = (
                        old.0 * f64::from(xn) / f64::from(xd),
                        old.1 * f64::from(yn) / f64::from(yd),
                    );
                    if !extent.0.is_finite() || !extent.1.is_finite() {
                        return None;
                    }
                    if kind == 31 {
                        self.state.viewport_extent = extent;
                    } else {
                        self.state.window_extent = extent;
                    }
                }
            }
            33 => {
                if self.saved.len() >= MAX_EMF_SAVEDC_DEPTH {
                    return None;
                }
                self.saved.push(self.state.clone());
            }
            34 => {
                let relative = emf_i32(record, 8)?;
                if relative >= 0 {
                    return None;
                }
                let depth = usize::try_from(relative.unsigned_abs()).ok()?;
                let index = self.saved.len().checked_sub(depth)?;
                self.state = self.saved[index].clone();
                self.saved.truncate(index);
            }
            35 | 36 => {
                let mut xform = [0.0; 6];
                for (index, value) in xform.iter_mut().enumerate() {
                    *value = f64::from(emf_f32(record, 8 + index * 4)?);
                }
                let mode = if kind == 35 { 4 } else { emf_u32(record, 32)? };
                if !xform.iter().all(|value| value.is_finite()) || !(1..=4).contains(&mode) {
                    return None;
                }
                self.state.world = match mode {
                    1 => [1.0, 0.0, 0.0, 1.0, 0.0, 0.0],
                    2 => emf_multiply(xform, self.state.world),
                    3 => emf_multiply(self.state.world, xform),
                    _ => xform,
                };
            }
            37 => {
                let handle = emf_u32(record, 8)?;
                let object = if handle & 0x8000_0000 != 0 {
                    emf_stock_object(handle & 0x7fff_ffff)
                } else {
                    *self.objects.get(&handle)?
                };
                match object {
                    EmfObject::Pen(pen) => self.state.pen = pen,
                    EmfObject::Brush(brush) => self.state.brush = brush,
                    EmfObject::Other => {}
                }
            }
            38 | 95 => {
                let extended = kind == 95;
                let offset = if extended { 28 } else { 12 };
                let style = emf_u32(record, offset)?;
                if extended {
                    let count = usize::try_from(emf_u32(record, 48)?).ok()?;
                    record.get(52..52usize.checked_add(count.checked_mul(4)?)?)?;
                }
                let brush = if extended { emf_u32(record, 36)? } else { 0 };
                let color = emf_colour(emf_u32(record, if extended { 40 } else { 24 })?);
                let width = if extended {
                    f64::from(emf_u32(record, 32)?)
                } else {
                    f64::from(emf_i32(record, 16)?).abs()
                };
                let pen = (style & 0xf == 0 && brush == 0).then_some(EmfPen {
                    color,
                    width,
                    geometric: style & 0x10000 != 0,
                    style,
                });
                self.objects
                    .insert(emf_u32(record, 8)?, EmfObject::Pen(pen));
            }
            39 => {
                let style = emf_u32(record, 12)?;
                let color = emf_colour(emf_u32(record, 16)?);
                self.objects.insert(
                    emf_u32(record, 8)?,
                    EmfObject::Brush((style == 0).then_some(color)),
                );
            }
            40 => {
                self.objects.remove(&emf_u32(record, 8)?);
            }
            // Any other object creation still takes its handle slot.
            82 | 93 | 94 => {
                self.objects.insert(emf_u32(record, 8)?, EmfObject::Other);
            }
            27 => {
                self.state.current = pair(8)?;
                let (x, y) = self.map(self.state.current);
                if let Some(path) = &mut self.path {
                    path.move_to(x, y);
                }
            }
            54 => {
                let to = pair(8)?;
                self.figure(&[self.state.current, to], false, false, true, pixmap);
                self.state.current = to;
            }
            42..=44 => {
                let (left, top) = pair(8)?;
                let (right, bottom) = pair(16)?;
                let corner = if kind == 44 { pair(24)? } else { (0.0, 0.0) };
                let points = emf_box_outline(kind, left, top, right, bottom, corner);
                self.bezier_figure(&points, pixmap);
            }
            2..=6 | 85..=89 => {
                let wide = kind < 80;
                let count = usize::try_from(emf_u32(record, 24)?).ok()?;
                let points = emf_points(record, 28, count, wide)?;
                let base = if wide { kind } else { kind - 83 };
                if base == 2 && points.len() % 3 != 1 || base == 5 && points.len() % 3 != 0 {
                    return None;
                }
                match base {
                    // POLYBEZIER, POLYBEZIERTO
                    2 | 5 => {
                        let mut all = Vec::with_capacity(points.len() + 1);
                        if base == 5 {
                            all.push(self.state.current);
                        }
                        all.extend(points);
                        if base == 5
                            && let Some(last) = all.last()
                        {
                            self.state.current = *last;
                        }
                        if base == 2 && !all.is_empty() {
                            let point = self.map(all[0]);
                            if let Some(path) = &mut self.path {
                                path.move_to(point.0, point.1);
                            }
                        }
                        self.curve(&all, pixmap);
                    }
                    // POLYGON, POLYLINE, POLYLINETO
                    _ => {
                        let mut all = Vec::with_capacity(points.len() + 1);
                        if base == 6 {
                            all.push(self.state.current);
                        }
                        all.extend(points);
                        if base == 6
                            && let Some(last) = all.last()
                        {
                            self.state.current = *last;
                        }
                        self.figure(&all, base == 3, base == 3, base == 6, pixmap);
                    }
                }
            }
            7 | 8 | 90 | 91 => {
                let wide = kind < 80;
                let polygons = usize::try_from(emf_u32(record, 24)?).ok()?;
                let total = usize::try_from(emf_u32(record, 28)?).ok()?;
                record.get(32..32usize.checked_add(polygons.checked_mul(4)?)?)?;
                let counts = (0..polygons)
                    .map(|index| usize::try_from(emf_u32(record, 32 + index * 4)?).ok())
                    .collect::<Option<Vec<_>>>()?;
                let points = emf_points(record, 32 + polygons * 4, total, wide)?;
                let closed = matches!(kind, 8 | 91);
                let mut builder = tiny_skia::PathBuilder::new();
                let mut start = 0usize;
                for count in counts {
                    let figure = points.get(start..start.checked_add(count)?)?;
                    start += count;
                    self.add_polyline(&mut builder, figure, closed);
                }
                if let Some(path) = self.path.take() {
                    let mut combined = path;
                    if let Some(built) = builder.finish() {
                        combined.push_path(&built);
                    }
                    self.path = Some(combined);
                } else {
                    self.finish(builder, closed, pixmap);
                }
            }
            67 => {
                let mode = emf_u32(record, 8)?;
                let path = self.closed_path.take();
                self.apply_clip_path(path, self.state.fill_rule, mode, pixmap)?;
            }
            68 => {
                self.path = None;
                self.closed_path = None;
            }
            75 => {
                let rgn_size = usize::try_from(emf_u32(record, 8)?).ok()?;
                let mode = emf_u32(record, 12)?;
                if rgn_size == 0 {
                    if mode == 5 {
                        self.state.clip = None;
                    }
                    return Some(());
                }
                if rgn_size < 32 {
                    return None;
                }
                let rgn_data = record.get(16..16usize.checked_add(rgn_size)?)?;
                let header_size = emf_u32(rgn_data, 0)?;
                let rgn_type = emf_u32(rgn_data, 4)?;
                let rect_count = usize::try_from(emf_u32(rgn_data, 8)?).ok()?;
                if header_size != 32 || rgn_type != 1 || rect_count > MAX_EMF_CLIP_RECTS {
                    return None;
                }
                let required = 32usize.checked_add(rect_count.checked_mul(16)?)?;
                if required > rgn_data.len() {
                    return None;
                }
                let mut builder = tiny_skia::PathBuilder::new();
                for idx in 0..rect_count {
                    let base = 32 + idx * 16;
                    let left =
                        ((f64::from(emf_i32(rgn_data, base)?) - self.origin.0) * self.scale) as f32;
                    let top = ((f64::from(emf_i32(rgn_data, base + 4)?) - self.origin.1)
                        * self.scale) as f32;
                    let right = ((f64::from(emf_i32(rgn_data, base + 8)?) - self.origin.0)
                        * self.scale) as f32;
                    let bottom = ((f64::from(emf_i32(rgn_data, base + 12)?) - self.origin.1)
                        * self.scale) as f32;
                    if let Some(rect) = tiny_skia::Rect::from_ltrb(
                        left.min(right),
                        top.min(bottom),
                        left.max(right),
                        top.max(bottom),
                    ) {
                        builder.push_rect(rect);
                    }
                }
                self.apply_clip_path(builder.finish(), tiny_skia::FillRule::Winding, mode, pixmap)?;
            }
            59 => {
                self.path = Some(tiny_skia::PathBuilder::new());
                self.closed_path = None;
            }
            60 => {
                self.closed_path = self.path.take().and_then(tiny_skia::PathBuilder::finish);
            }
            61 => {
                if let Some(path) = &mut self.path {
                    path.close();
                }
            }
            62..=64 => {
                let path = self
                    .closed_path
                    .take()
                    .or_else(|| self.path.take().and_then(tiny_skia::PathBuilder::finish))?;
                let state = self.state.clone();
                if kind != 64 {
                    self.fill(&path, state.brush, pixmap);
                }
                if kind != 62 {
                    self.stroke(&path, state.pen, pixmap);
                }
            }
            81 => self.stretch_dib(record, pixmap)?,
            _ => {}
        }
        Some(())
    }

    fn add_polyline(
        &self,
        builder: &mut tiny_skia::PathBuilder,
        points: &[(f64, f64)],
        closed: bool,
    ) {
        for (index, point) in points.iter().enumerate() {
            let (x, y) = self.map(*point);
            if index == 0 {
                builder.move_to(x, y);
            } else {
                builder.line_to(x, y);
            }
        }
        if closed && points.len() > 2 {
            builder.close();
        }
    }

    /// Draws or, inside a path bracket, adds a poly line or polygon.
    fn figure(
        &mut self,
        points: &[(f64, f64)],
        closed: bool,
        filled: bool,
        continue_path: bool,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        if points.len() < 2 {
            return;
        }
        if let Some(mut path) = self.path.take() {
            for (index, point) in points.iter().enumerate() {
                let (x, y) = self.map(*point);
                if index == 0 && (!continue_path || path.last_point().is_none()) {
                    path.move_to(x, y);
                } else if index > 0 {
                    path.line_to(x, y);
                }
            }
            if closed {
                path.close();
            }
            self.path = Some(path);
            return;
        }
        let mut builder = tiny_skia::PathBuilder::new();
        self.add_polyline(&mut builder, points, closed);
        self.finish(builder, filled, pixmap);
    }

    /// Draws or adds a run of cubic Bezier segments: a start point, then
    /// three points per segment.
    fn curve(&mut self, points: &[(f64, f64)], pixmap: &mut tiny_skia::Pixmap) {
        let Some(first) = points.first() else {
            return;
        };
        let in_path = self.path.is_some();
        let mut builder = self.path.take().unwrap_or_default();
        let (x, y) = self.map(*first);
        if !in_path || builder.last_point().is_none() {
            builder.move_to(x, y);
        }
        for segment in points[1..].chunks_exact(3) {
            let [a, b, c] = [segment[0], segment[1], segment[2]].map(|point| self.map(point));
            builder.cubic_to(a.0, a.1, b.0, b.1, c.0, c.1);
        }
        if in_path {
            self.path = Some(builder);
        } else {
            self.finish(builder, false, pixmap);
        }
    }

    /// A closed outline of Bezier segments (rectangle, ellipse, rounded
    /// rectangle), drawn with the brush and the pen.
    fn bezier_figure(&mut self, points: &[(f64, f64)], pixmap: &mut tiny_skia::Pixmap) {
        let in_path = self.path.is_some();
        let mut builder = self.path.take().unwrap_or_default();
        let (x, y) = self.map(points[0]);
        builder.move_to(x, y);
        for segment in points[1..].chunks_exact(3) {
            let [a, b, c] = [segment[0], segment[1], segment[2]].map(|point| self.map(point));
            builder.cubic_to(a.0, a.1, b.0, b.1, c.0, c.1);
        }
        builder.close();
        if in_path {
            self.path = Some(builder);
        } else {
            self.finish(builder, true, pixmap);
        }
    }

    fn finish(
        &mut self,
        builder: tiny_skia::PathBuilder,
        filled: bool,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        let Some(path) = builder.finish() else {
            return;
        };
        let state = self.state.clone();
        if filled {
            self.fill(&path, state.brush, pixmap);
        }
        self.stroke(&path, state.pen, pixmap);
    }

    fn fill(
        &mut self,
        path: &tiny_skia::Path,
        brush: Option<tiny_skia::Color>,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        let Some(colour) = brush else {
            return;
        };
        let mut paint = tiny_skia::Paint::default();
        paint.set_color(colour);
        paint.anti_alias = true;
        pixmap.fill_path(
            path,
            &paint,
            self.state.fill_rule,
            tiny_skia::Transform::identity(),
            self.state.clip.as_ref(),
        );
        self.drew = true;
    }

    fn apply_clip_path(
        &mut self,
        path: Option<tiny_skia::Path>,
        fill_rule: tiny_skia::FillRule,
        mode: u32,
        pixmap: &tiny_skia::Pixmap,
    ) -> Option<()> {
        if !(1..=5).contains(&mode) {
            return None;
        }
        let mut incoming = tiny_skia::Mask::new(pixmap.width(), pixmap.height())?;
        if let Some(path) = path {
            incoming.fill_path(&path, fill_rule, true, tiny_skia::Transform::identity());
        }
        self.state.clip = combine_emf_clip_mask(self.state.clip.take(), incoming, mode);
        Some(())
    }

    fn stroke(
        &mut self,
        path: &tiny_skia::Path,
        pen: Option<EmfPen>,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        let Some(pen) = pen else {
            return;
        };
        // A zero width is one device pixel wide, whatever the transform.
        let width = if pen.width <= 0.0 {
            self.scale
        } else {
            (pen.width
                * if pen.geometric {
                    self.length_scale()
                } else {
                    self.scale
                })
            .max(1.0)
        };
        let mut paint = tiny_skia::Paint::default();
        paint.set_color(pen.color);
        paint.anti_alias = true;
        let stroke = tiny_skia::Stroke {
            width: width as f32,
            line_cap: match pen.style & 0xf00 {
                0x100 => tiny_skia::LineCap::Square,
                0x200 => tiny_skia::LineCap::Butt,
                _ => tiny_skia::LineCap::Round,
            },
            line_join: match pen.style & 0xf000 {
                0x1000 => tiny_skia::LineJoin::Bevel,
                0x2000 => tiny_skia::LineJoin::Miter,
                _ => tiny_skia::LineJoin::Round,
            },
            ..tiny_skia::Stroke::default()
        };
        pixmap.stroke_path(
            path,
            &paint,
            &stroke,
            tiny_skia::Transform::identity(),
            self.state.clip.as_ref(),
        );
        self.drew = true;
    }

    /// RGB ternary raster operations use the actual destination and solid pattern.
    /// Pixel-center nearest sampling preserves source crop, signs and affine basis.
    fn stretch_dib(&mut self, record: &[u8], pixmap: &mut tiny_skia::Pixmap) -> Option<()> {
        if record.len() < 80 {
            return None;
        }
        let rop = (emf_u32(record, 68)? >> 16) as u8;
        // D is an identity operation even without a source bitmap.
        if rop == 0xaa {
            return Some(());
        }
        let needs_source = ((rop ^ (rop >> 2)) & 0x33) != 0;
        let (bitmap, bottom_up) = if needs_source {
            if emf_u32(record, 64)? != 0 {
                return None;
            }
            let section = |offset, length| {
                let at = usize::try_from(emf_u32(record, offset)?).ok()?;
                let len = usize::try_from(emf_u32(record, length)?).ok()?;
                if at < 80 {
                    return None;
                }
                record.get(at..at.checked_add(len)?)
            };
            let info = section(48, 52)?;
            let bits = section(56, 60)?;
            (Some(emf_dib_pixmap(info, bits)?), emf_i32(info, 8)? > 0)
        } else {
            (None, false)
        };
        let pattern = if (rop & 15) != (rop >> 4) {
            self.state.brush?
        } else {
            tiny_skia::Color::BLACK
        }
        .to_color_u8();
        let p = [pattern.red(), pattern.green(), pattern.blue()];
        let dest = (
            f64::from(emf_i32(record, 24)?),
            f64::from(emf_i32(record, 28)?),
        );
        let size = (
            f64::from(emf_i32(record, 72)?),
            f64::from(emf_i32(record, 76)?),
        );
        let source = (
            f64::from(emf_i32(record, 32)?),
            f64::from(emf_i32(record, 36)?),
        );
        let span = (
            f64::from(emf_i32(record, 40)?),
            f64::from(emf_i32(record, 44)?),
        );
        if needs_source && (span.0 == 0.0 || span.1 == 0.0) || size.0 == 0.0 || size.1 == 0.0 {
            return None;
        }
        let a = self.map(dest);
        let b = self.map((dest.0 + size.0, dest.1));
        let c = self.map((dest.0, dest.1 + size.1));
        let (a, b, c) = (
            (f64::from(a.0), f64::from(a.1)),
            (f64::from(b.0), f64::from(b.1)),
            (f64::from(c.0), f64::from(c.1)),
        );
        let (bx, by, cx, cy) = (b.0 - a.0, b.1 - a.1, c.0 - a.0, c.1 - a.1);
        let determinant = bx * cy - by * cx;
        if ![a.0, a.1, bx, by, cx, cy, determinant]
            .iter()
            .all(|x| x.is_finite())
            || determinant == 0.0
        {
            return None;
        }
        let corners = [a, b, c, (a.0 + bx + cx, a.1 + by + cy)];
        let min_x = corners
            .iter()
            .map(|v| v.0)
            .fold(f64::INFINITY, f64::min)
            .floor()
            .max(0.0) as u32;
        let min_y = corners
            .iter()
            .map(|v| v.1)
            .fold(f64::INFINITY, f64::min)
            .floor()
            .max(0.0) as u32;
        let max_x = (corners
            .iter()
            .map(|v| v.0)
            .fold(f64::NEG_INFINITY, f64::max)
            .ceil()
            .max(0.0) as u32)
            .min(pixmap.width());
        let max_y = (corners
            .iter()
            .map(|v| v.1)
            .fold(f64::NEG_INFINITY, f64::max)
            .ceil()
            .max(0.0) as u32)
            .min(pixmap.height());
        let width = pixmap.width() as usize;
        for y in min_y..max_y {
            for x in min_x..max_x {
                let (dx, dy) = (f64::from(x) + 0.5 - a.0, f64::from(y) + 0.5 - a.1);
                let (u, v) = (
                    (dx * cy - dy * cx) / determinant,
                    (dy * bx - dx * by) / determinant,
                );
                if !(0.0..1.0).contains(&u) || !(0.0..1.0).contains(&v) {
                    continue;
                }
                let s = if let Some(bitmap) = &bitmap {
                    let sx = (source.0 + u * span.0).floor();
                    let sy = if bottom_up {
                        f64::from(bitmap.height()) - source.1 - span.1 + v * span.1
                    } else {
                        source.1 + v * span.1
                    }
                    .floor();
                    if sx < 0.0
                        || sy < 0.0
                        || sx >= f64::from(bitmap.width())
                        || sy >= f64::from(bitmap.height())
                    {
                        continue;
                    }
                    let color = bitmap.pixel(sx as u32, sy as u32)?.demultiply();
                    [color.red(), color.green(), color.blue()]
                } else {
                    [0; 3]
                };
                let at = (y as usize * width + x as usize) * 4;
                let coverage = self
                    .state
                    .clip
                    .as_ref()
                    .map_or(255u8, |mask| mask.data()[y as usize * width + x as usize]);
                if coverage == 0 {
                    continue;
                }
                let d = pixmap.pixels()[at / 4].demultiply();
                let d = [d.red(), d.green(), d.blue()];
                let pixel = &mut pixmap.data_mut()[at..at + 4];
                if coverage == 255 {
                    for channel in 0..3 {
                        pixel[channel] = emf_rop(rop, p[channel], s[channel], d[channel]);
                    }
                    pixel[3] = 255;
                } else {
                    let cov = u16::from(coverage);
                    let inv = 255u16 - cov;
                    for channel in 0..3 {
                        let out = u16::from(emf_rop(rop, p[channel], s[channel], d[channel]));
                        pixel[channel] =
                            ((out * cov + u16::from(pixel[channel]) * inv + 127) / 255) as u8;
                    }
                    pixel[3] = (cov + (u16::from(pixel[3]) * inv + 127) / 255).min(255) as u8;
                }
                self.drew = true;
            }
        }
        Some(())
    }
}

/// Combine an existing EMF clip mask with an incoming mask using Win32 `RGN_*` modes.
fn combine_emf_clip_mask(
    existing: Option<tiny_skia::Mask>,
    mut incoming: tiny_skia::Mask,
    mode: u32,
) -> Option<tiny_skia::Mask> {
    match mode {
        // RGN_COPY
        5 => Some(incoming),
        // RGN_AND
        1 => match existing {
            Some(mut current) => {
                for (dst, src) in current.data_mut().iter_mut().zip(incoming.data()) {
                    *dst = ((u16::from(*dst) * u16::from(*src) + 127) / 255) as u8;
                }
                Some(current)
            }
            None => Some(incoming),
        },
        // RGN_OR
        2 => match existing {
            Some(mut current) => {
                for (dst, src) in current.data_mut().iter_mut().zip(incoming.data()) {
                    let a = u16::from(*dst);
                    let b = u16::from(*src);
                    *dst = (a + b - (a * b + 127) / 255).min(255) as u8;
                }
                Some(current)
            }
            None => None,
        },
        // RGN_XOR
        3 => match existing {
            Some(mut current) => {
                for (dst, src) in current.data_mut().iter_mut().zip(incoming.data()) {
                    *dst = dst.abs_diff(*src);
                }
                Some(current)
            }
            None => {
                for byte in incoming.data_mut() {
                    *byte = 255 - *byte;
                }
                Some(incoming)
            }
        },
        // RGN_DIFF
        4 => match existing {
            Some(mut current) => {
                for (dst, src) in current.data_mut().iter_mut().zip(incoming.data()) {
                    *dst = ((u16::from(*dst) * u16::from(255 - *src) + 127) / 255) as u8;
                }
                Some(current)
            }
            None => {
                for byte in incoming.data_mut() {
                    *byte = 255 - *byte;
                }
                Some(incoming)
            }
        },
        _ => existing,
    }
}

/// `a` then `b`, as GDI XFORMs (eM11, eM12, eM21, eM22, eDx, eDy).
fn emf_multiply(a: [f64; 6], b: [f64; 6]) -> [f64; 6] {
    [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]
}

fn emf_stock_object(index: u32) -> EmfObject {
    let grey = |level: u8| tiny_skia::Color::from_rgba8(level, level, level, 255);
    match index {
        0 => EmfObject::Brush(Some(tiny_skia::Color::WHITE)),
        1 => EmfObject::Brush(Some(grey(0xc0))),
        2 => EmfObject::Brush(Some(grey(0x80))),
        3 => EmfObject::Brush(Some(grey(0x40))),
        4 => EmfObject::Brush(Some(tiny_skia::Color::BLACK)),
        5 => EmfObject::Brush(None),
        6 => EmfObject::Pen(Some(EmfPen::cosmetic(tiny_skia::Color::WHITE))),
        7 => EmfObject::Pen(Some(EmfPen::cosmetic(tiny_skia::Color::BLACK))),
        8 => EmfObject::Pen(None),
        _ => EmfObject::Other,
    }
}

fn emf_points(record: &[u8], offset: usize, count: usize, wide: bool) -> Option<Vec<(f64, f64)>> {
    let step = if wide { 8 } else { 4 };
    record.get(offset..offset.checked_add(count.checked_mul(step)?)?)?;
    (0..count)
        .map(|index| {
            let at = offset + index * step;
            Some(if wide {
                (
                    f64::from(emf_i32(record, at)?),
                    f64::from(emf_i32(record, at + 4)?),
                )
            } else {
                (
                    f64::from(emf_i16(record, at)?),
                    f64::from(emf_i16(record, at + 2)?),
                )
            })
        })
        .collect()
}

/// The outline of EMR_ELLIPSE (42), EMR_RECTANGLE (43) or EMR_ROUNDRECT (44)
/// as a start point and cubic Bezier segments, in logical coordinates, so a
/// rotating world transform keeps its shape.
fn emf_box_outline(
    kind: u32,
    left: f64,
    top: f64,
    right: f64,
    bottom: f64,
    corner: (f64, f64),
) -> Vec<(f64, f64)> {
    const KAPPA: f64 = 0.552_284_749_830_793_4;
    let line = |from: (f64, f64), to: (f64, f64)| {
        [
            (
                from.0 + (to.0 - from.0) / 3.0,
                from.1 + (to.1 - from.1) / 3.0,
            ),
            (
                from.0 + (to.0 - from.0) * 2.0 / 3.0,
                from.1 + (to.1 - from.1) * 2.0 / 3.0,
            ),
            to,
        ]
    };
    let (rx, ry) = match kind {
        42 => ((right - left) / 2.0, (bottom - top) / 2.0),
        44 => (
            (corner.0 / 2.0).min((right - left) / 2.0),
            (corner.1 / 2.0).min((bottom - top) / 2.0),
        ),
        _ => (0.0, 0.0),
    };
    let (kx, ky) = (rx * KAPPA, ry * KAPPA);
    let mut points = vec![(left + rx, top)];
    let push_line = |points: &mut Vec<(f64, f64)>, to: (f64, f64)| {
        let from = *points.last().expect("outline has a start");
        points.extend(line(from, to));
    };
    push_line(&mut points, (right - rx, top));
    points.extend([
        (right - rx + kx, top),
        (right, top + ry - ky),
        (right, top + ry),
    ]);
    push_line(&mut points, (right, bottom - ry));
    points.extend([
        (right, bottom - ry + ky),
        (right - rx + kx, bottom),
        (right - rx, bottom),
    ]);
    push_line(&mut points, (left + rx, bottom));
    points.extend([
        (left + rx - kx, bottom),
        (left, bottom - ry + ky),
        (left, bottom - ry),
    ]);
    push_line(&mut points, (left, top + ry));
    points.extend([
        (left, top + ry - ky),
        (left + rx - kx, top),
        (left + rx, top),
    ]);
    points
}

/// Every standard ternary ROP is an eight-entry Boolean table indexed P,S,D.
fn emf_rop(rop: u8, p: u8, s: u8, d: u8) -> u8 {
    let mut result = 0;
    for index in 0..8 {
        if rop & (1 << index) != 0 {
            result |= (if index & 4 != 0 { p } else { !p })
                & (if index & 2 != 0 { s } else { !s })
                & (if index & 1 != 0 { d } else { !d });
        }
    }
    result
}
fn emf_dib_pixmap(info: &[u8], bits: &[u8]) -> Option<tiny_skia::Pixmap> {
    let header = usize::try_from(emf_u32(info, 0)?).ok()?;
    if header < 40 {
        return None;
    }
    info.get(..header)?;
    let (width, height) = (emf_i32(info, 4)?, emf_i32(info, 8)?);
    if width <= 0 || height == 0 || info.get(12..14)? != 1u16.to_le_bytes() {
        return None;
    }
    let (width, rows) = (width as u32, height.unsigned_abs());
    let bytes = emf_rgba_bytes(width, rows)?;
    let depth = u16::from_le_bytes(info.get(14..16)?.try_into().ok()?);
    let compression = emf_u32(info, 16)?;
    if !matches!(depth, 1 | 4 | 8 | 24 | 32)
        || !(compression == 0 || compression == 3 && depth == 32)
    {
        return None;
    }
    let mut masks = [0x00ff0000u32, 0x0000ff00, 0x000000ff];
    if compression == 3 {
        for (i, mask) in masks.iter_mut().enumerate() {
            *mask = emf_u32(info, 40 + i * 4)?;
            if *mask == 0
                || (*mask >> mask.trailing_zeros()).count_ones()
                    != (*mask >> mask.trailing_zeros()).ilog2() + 1
            {
                return None;
            }
        }
        if masks[0] & masks[1] != 0 || masks[0] & masks[2] != 0 || masks[1] & masks[2] != 0 {
            return None;
        }
    }
    let colors = emf_u32(info, 32)?;
    let palette_count = if depth <= 8 {
        let limit = 1u32 << depth;
        if colors > limit {
            return None;
        }
        if colors == 0 { limit } else { colors }
    } else {
        0
    };
    let palette = info.get(header..header.checked_add(palette_count as usize * 4)?)?;
    let stride = (width as usize)
        .checked_mul(usize::from(depth))?
        .checked_add(31)?
        .checked_div(32)?
        .checked_mul(4)?;
    bits.get(..stride.checked_mul(rows as usize)?)?;
    let mut rgba = Vec::with_capacity(bytes);
    for y in 0..rows as usize {
        let row = if height > 0 { rows as usize - 1 - y } else { y };
        let line = &bits[row * stride..(row + 1) * stride];
        for x in 0..width as usize {
            let rgb = match depth {
                24 => [line[x * 3 + 2], line[x * 3 + 1], line[x * 3]],
                32 => {
                    let value = emf_u32(line, x * 4)?;
                    masks.map(|mask| {
                        let shift = mask.trailing_zeros();
                        let max = mask >> shift;
                        (((u64::from((value & mask) >> shift) * 255) + u64::from(max) / 2)
                            / u64::from(max)) as u8
                    })
                }
                _ => {
                    let bit = x * usize::from(depth);
                    let index = (line[bit / 8] >> (8 - usize::from(depth) - bit % 8))
                        & ((1u16 << depth) - 1) as u8;
                    let at = usize::from(index) * 4;
                    let color = palette.get(at..at + 3)?;
                    [color[2], color[1], color[0]]
                }
            };
            rgba.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
        }
    }
    tiny_skia::Pixmap::from_vec(rgba, tiny_skia::IntSize::from_wh(width, rows)?)
}

fn paeth_predictor(a: i32, b: i32, c: i32) -> u8 {
    let p = a + b - c;
    let pa = (p - a).abs();
    let pb = (p - b).abs();
    let pc = (p - c).abs();
    if pa <= pb && pa <= pc {
        a as u8
    } else if pb <= pc {
        b as u8
    } else {
        c as u8
    }
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;

    #[test]
    fn fx301_decoder_key_is_current_and_policy_specific() {
        // The route of the F-X306 image identity key. The PDF decode memo
        // and its legs were removed as subsumed by that identity.
        // Unsniffed bytes select their route by MIME, so a route change misses.
        let unknown: &[u8] = b"not an image";
        assert_eq!(
            image_decode_route(unknown, "image/jpeg"),
            ImageDecodeRoute::Jpeg
        );
        assert_eq!(
            image_decode_route(unknown, "image/png"),
            ImageDecodeRoute::Other
        );
    }

    #[test]
    fn decode_jpeg_pass_through() {
        // Minimal JPEG: SOI + SOF0 header + EOI
        // SOI marker
        let mut jpeg = vec![0xFF, 0xD8];
        // APP0 marker (dummy)
        jpeg.extend_from_slice(&[0xFF, 0xE0, 0x00, 0x02]);
        // SOF0 marker: length=17, precision=8, height=2, width=3, components=3
        jpeg.extend_from_slice(&[
            0xFF, 0xC0, 0x00, 0x11, 0x08, 0x00, 0x02, 0x00, 0x03, 0x03, 0x01, 0x11, 0x00, 0x02,
            0x11, 0x00, 0x03, 0x11, 0x00,
        ]);
        // EOI
        jpeg.extend_from_slice(&[0xFF, 0xD9]);

        let result = decode_image(&jpeg, "image/jpeg");
        assert!(result.is_some());
        let decoded = result.unwrap();
        assert!(decoded.is_jpeg);
        assert_eq!(decoded.width, 3);
        assert_eq!(decoded.height, 2);
        assert_eq!(decoded.color_space, "DeviceRGB");
        assert!(decoded.alpha.is_none());
    }

    #[test]
    fn decode_invalid_data_returns_none() {
        let result = decode_image(b"not an image", "image/png");
        assert!(result.is_none());
    }

    /// Build a PNG chunk. The decoder does not verify CRCs, so a zero CRC is
    /// enough to keep these fixtures readable.
    fn png_chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
        let mut c = Vec::new();
        c.extend_from_slice(&(body.len() as u32).to_be_bytes());
        c.extend_from_slice(kind);
        c.extend_from_slice(body);
        c.extend_from_slice(&[0, 0, 0, 0]);
        c
    }

    /// Build an 8-bit indexed PNG from a palette and one index per pixel.
    fn indexed_png(
        width: u32,
        height: u32,
        palette: &[u8],
        trns: Option<&[u8]>,
        indices: &[u8],
    ) -> Vec<u8> {
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&width.to_be_bytes());
        ihdr.extend_from_slice(&height.to_be_bytes());
        ihdr.push(8); // bit depth
        ihdr.push(3); // colour type: indexed
        ihdr.extend_from_slice(&[0, 0, 0]); // compression, filter, interlace

        // One filter byte per scanline, filter 0 meaning no filtering.
        let mut raw = Vec::new();
        for y in 0..height as usize {
            raw.push(0);
            raw.extend_from_slice(&indices[y * width as usize..(y + 1) * width as usize]);
        }
        let idat = miniz_oxide::deflate::compress_to_vec_zlib(&raw, 6);

        let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
        out.extend_from_slice(&png_chunk(b"IHDR", &ihdr));
        if !palette.is_empty() {
            out.extend_from_slice(&png_chunk(b"PLTE", palette));
        }
        if let Some(t) = trns {
            out.extend_from_slice(&png_chunk(b"tRNS", t));
        }
        out.extend_from_slice(&png_chunk(b"IDAT", &idat));
        out.extend_from_slice(&png_chunk(b"IEND", &[]));
        out
    }

    /// Indexed PNGs used to fall into the catch-all and be dropped, so any
    /// document containing one lost that image with no warning.
    #[test]
    fn indexed_png_expands_palette_to_rgb() {
        // red, green, blue
        let palette = [255, 0, 0, 0, 255, 0, 0, 0, 255];
        let png = indexed_png(2, 2, &palette, None, &[0, 1, 2, 0]);

        let decoded = decode_image(&png, "image/png").expect("indexed PNG must decode");
        assert_eq!((decoded.width, decoded.height), (2, 2));
        assert_eq!(decoded.color_space, "DeviceRGB");
        assert!(!decoded.is_jpeg);
        assert_eq!(
            decoded.data,
            vec![255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 0, 0]
        );
        assert!(
            decoded.alpha.is_none(),
            "a fully opaque image should not carry an alpha channel"
        );
    }

    /// tRNS on an indexed image is per palette entry, and it may cover only
    /// the first few entries.
    #[test]
    fn indexed_png_honours_trns_alpha() {
        let palette = [255, 0, 0, 0, 255, 0];
        // Entry 0 fully transparent. Entry 1 is not mentioned, so opaque.
        let png = indexed_png(2, 1, &palette, Some(&[0]), &[0, 1]);

        let decoded = decode_image(&png, "image/png").expect("indexed PNG must decode");
        assert_eq!(decoded.data, vec![255, 0, 0, 0, 255, 0]);
        assert_eq!(decoded.alpha, Some(vec![0, 255]));
    }

    /// Colour type 3 without a PLTE chunk is malformed. Returning None is
    /// right, but it must not be confused with the palette case above.
    #[test]
    fn indexed_png_without_palette_is_rejected() {
        let png = indexed_png(1, 1, &[], None, &[0]);
        assert!(decode_image(&png, "image/png").is_none());
    }

    /// An index past the end of the palette is malformed input. It should not
    /// panic and should not discard the rest of the image.
    #[test]
    fn indexed_png_out_of_range_index_falls_back_to_black() {
        let palette = [255, 0, 0]; // a single entry, so index 5 is invalid
        let png = indexed_png(2, 1, &palette, None, &[0, 5]);

        let decoded = decode_image(&png, "image/png").expect("should still decode");
        assert_eq!(decoded.data, vec![255, 0, 0, 0, 0, 0]);
    }

    fn fx281_png(
        width: usize,
        height: usize,
        color_type: u8,
        interlaced: bool,
        bad_filter: bool,
    ) -> (Vec<u8>, Vec<u8>) {
        let channels = match color_type {
            0 | 3 => 1,
            2 => 3,
            4 => 2,
            6 => 4,
            _ => unreachable!(),
        };
        let pixel = |x: usize, y: usize, c: usize| {
            if color_type == 3 {
                ((x + y) % 3) as u8
            } else {
                ((x * 17 + y * 29 + c * 71) % 256) as u8
            }
        };
        let expected = (0..height)
            .flat_map(|y| (0..width).flat_map(move |x| (0..channels).map(move |c| pixel(x, y, c))))
            .collect::<Vec<_>>();
        let passes: &[(usize, usize, usize, usize)] = if interlaced {
            &[
                (0, 0, 8, 8),
                (4, 0, 8, 8),
                (0, 4, 4, 8),
                (2, 0, 4, 4),
                (0, 2, 2, 4),
                (1, 0, 2, 2),
                (0, 1, 1, 2),
            ]
        } else {
            &[(0, 0, 1, 1)]
        };
        let mut raw = Vec::new();
        for (pass, &(x0, y0, dx, dy)) in passes.iter().enumerate() {
            let xs = (x0..width).step_by(dx).collect::<Vec<_>>();
            if xs.is_empty() {
                continue;
            }
            let mut previous = vec![0u8; xs.len() * channels];
            for (row, y) in (y0..height).step_by(dy).enumerate() {
                let current = xs
                    .iter()
                    .flat_map(|&x| (0..channels).map(move |c| pixel(x, y, c)))
                    .collect::<Vec<_>>();
                let filter = if bad_filter {
                    5
                } else {
                    ((pass + row) % 5) as u8
                };
                raw.push(filter);
                for (i, &value) in current.iter().enumerate() {
                    let a = if i >= channels {
                        current[i - channels]
                    } else {
                        0
                    };
                    let b = previous[i];
                    let c = if i >= channels {
                        previous[i - channels]
                    } else {
                        0
                    };
                    let predictor = match filter {
                        1 => a,
                        2 => b,
                        3 => ((u16::from(a) + u16::from(b)) / 2) as u8,
                        4 => {
                            let p = i32::from(a) + i32::from(b) - i32::from(c);
                            let da = (p - i32::from(a)).abs();
                            let db = (p - i32::from(b)).abs();
                            let dc = (p - i32::from(c)).abs();
                            if da <= db && da <= dc {
                                a
                            } else if db <= dc {
                                b
                            } else {
                                c
                            }
                        }
                        _ => 0,
                    };
                    raw.push(value.wrapping_sub(predictor));
                }
                previous = current;
            }
        }
        let mut ihdr = Vec::new();
        ihdr.extend_from_slice(&(width as u32).to_be_bytes());
        ihdr.extend_from_slice(&(height as u32).to_be_bytes());
        ihdr.extend_from_slice(&[8, color_type, 0, 0, u8::from(interlaced)]);
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        png.extend_from_slice(&png_chunk(b"IHDR", &ihdr));
        if color_type == 3 {
            png.extend_from_slice(&png_chunk(
                b"PLTE",
                &[200, 30, 30, 20, 210, 40, 30, 40, 220],
            ));
            png.extend_from_slice(&png_chunk(b"tRNS", &[0, 128, 255]));
        }
        png.extend_from_slice(&png_chunk(
            b"IDAT",
            &miniz_oxide::deflate::compress_to_vec_zlib(&raw, 6),
        ));
        png.extend_from_slice(&png_chunk(b"IEND", &[]));
        (png, expected)
    }

    #[test]
    fn fx281_adam7_reconstructs_odd_and_empty_passes_with_all_filters() {
        for (width, height) in [(1, 1), (2, 3), (9, 11)] {
            for interlaced in [false, true] {
                let (png, expected) = fx281_png(width, height, 6, interlaced, false);
                let decoded =
                    decode_image(&png, "image/png").expect("valid Adam7 passes must decode");
                assert_eq!(
                    (decoded.width, decoded.height),
                    (width as u32, height as u32)
                );
                assert_eq!(
                    decoded.data,
                    expected
                        .chunks_exact(4)
                        .flat_map(|p| p[..3].iter().copied())
                        .collect::<Vec<_>>(),
                    "all spatial pixels at {width}x{height}, interlaced={interlaced}"
                );
                assert_eq!(
                    decoded.alpha,
                    Some(expected.chunks_exact(4).map(|p| p[3]).collect())
                );
            }
        }
    }

    #[test]
    fn fx281_bad_adam7_filter_refuses_and_sniff_overrides_declared_jpeg() {
        let (bad, _) = fx281_png(9, 11, 6, true, true);
        assert!(
            decode_image(&bad, "image/png").is_none(),
            "invalid Adam7 filter is decode failure"
        );
        let (png, expected) = fx281_png(2, 3, 6, false, false);
        let decoded = decode_image(&png, "image/jpeg")
            .expect("PNG bytes keep sniff priority over declared JPEG");
        assert_eq!(
            decoded.data,
            expected
                .chunks_exact(4)
                .flat_map(|p| p[..3].iter().copied())
                .collect::<Vec<_>>()
        );
    }
    #[test]
    fn fx281_adam7_preserves_all_existing_eight_bit_channel_layouts() {
        for color_type in [0, 2, 3, 4, 6] {
            let (png, expected) = fx281_png(9, 11, color_type, true, false);
            let decoded = decode_image(&png, "image/png")
                .expect("every existing8bit channel layout supports Adam7");
            let (data, alpha) = match color_type {
                0 | 2 => (expected, None),
                3 => {
                    let palette = [[200, 30, 30], [20, 210, 40], [30, 40, 220]];
                    let data = expected
                        .iter()
                        .flat_map(|&index| palette[usize::from(index)])
                        .collect();
                    let alpha = expected
                        .iter()
                        .map(|&index| [0, 128, 255][usize::from(index)])
                        .collect();
                    (data, Some(alpha))
                }
                4 => (
                    expected.chunks_exact(2).map(|p| p[0]).collect(),
                    Some(expected.chunks_exact(2).map(|p| p[1]).collect()),
                ),
                6 => (
                    expected
                        .chunks_exact(4)
                        .flat_map(|p| p[..3].iter().copied())
                        .collect(),
                    Some(expected.chunks_exact(4).map(|p| p[3]).collect()),
                ),
                _ => unreachable!(),
            };
            assert_eq!(decoded.data, data, "color_type={color_type}");
            assert_eq!(decoded.alpha, alpha, "color_type={color_type}");
            assert_eq!(
                decoded.color_space,
                if matches!(color_type, 0 | 4) {
                    "DeviceGray"
                } else {
                    "DeviceRGB"
                }
            );
        }
    }

    fn fx281_rectangle_emf(width: i32, height: i32) -> Vec<u8> {
        let mut records = Vec::new();
        for words in [
            vec![39, 24, 1, 0, 0x001e1ec8, 0],
            vec![37, 12, 1],
            vec![43, 24, 10, 10, width - 10, height - 10],
            vec![14, 20, 0, 16, 20],
        ] {
            for word in words {
                records.extend_from_slice(&(word as u32).to_le_bytes());
            }
        }
        let mut header = vec![0u8; 88];
        for (offset, value) in [
            (0, 1i32),
            (4, 88),
            (16, width - 1),
            (20, height - 1),
            (32, width * 2645 / 100),
            (36, height * 2645 / 100),
            (44, 0x10000),
            (48, (88 + records.len()) as i32),
            (52, 5),
            (72, 1024),
            (76, 768),
            (80, 270),
            (84, 203),
        ] {
            header[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
        }
        header[40..44].copy_from_slice(b" EMF");
        header[56..58].copy_from_slice(&2u16.to_le_bytes());
        header.extend(records);
        header
    }

    #[test]
    fn fx281_emf_rectangle_draws_at_integral_scale() {
        let decoded = decode_image(&fx281_rectangle_emf(200, 100), "image/emf")
            .expect("supported brush and rectangle records must paint");
        assert_eq!(
            (decoded.width, decoded.height),
            (1000, 500),
            "integer1024/200scale5, no fractional ceil"
        );
        let red = decoded
            .data
            .chunks_exact(3)
            .filter(|p| p[0] > 150 && p[1] < 80 && p[2] < 80)
            .count();
        assert!(red >= 1000 * 500 * 2 / 3, "painted red pixels={red}");
        let center = (250 * 1000 + 500) * 3;
        assert_eq!(&decoded.data[center..center + 3], &[200, 30, 30]);
        assert_eq!(
            decoded.alpha.as_ref().unwrap()[0],
            0,
            "clear margin stays transparent"
        );
    }

    #[test]
    fn fx281_emf_without_paint_and_over_cap_bounds_stay_undrawn() {
        let mut no_paint = fx281_rectangle_emf(200, 100);
        no_paint[124..128].copy_from_slice(&999u32.to_le_bytes());
        assert!(decode_image(&no_paint, "image/emf").is_none());
        let oversized = fx281_rectangle_emf(100001, 100001);
        assert_eq!(probe(&oversized).unwrap().width_px, 100001);
        assert!(
            decode_image(&oversized, "image/emf").is_none(),
            "readable metadata is not raster allocation permission"
        );
    }
    fn fx281_record(words: &[u32]) -> Vec<u8> {
        words.iter().flat_map(|word| word.to_le_bytes()).collect()
    }
    fn fx281_records(records: Vec<Vec<u8>>) -> Vec<u8> {
        let mut emf = fx281_rectangle_emf(20, 20);
        emf.truncate(88);
        for record in records {
            emf.extend(record);
        }
        emf.extend(fx281_record(&[14, 20, 0, 16, 20]));
        let size = emf.len() as u32;
        emf[48..52].copy_from_slice(&size.to_le_bytes());
        emf
    }
    fn fx281_player() -> super::EmfPlayer {
        super::EmfPlayer {
            state: super::EmfState::default(),
            saved: Vec::new(),
            objects: std::collections::HashMap::new(),
            path: None,
            closed_path: None,
            origin: (0.0, 0.0),
            scale: 1.0,
            dpi: (100.0, 200.0),
            drew: false,
        }
    }
    fn fx281_dib(depth: u16, bottom: bool) -> (Vec<u8>, Vec<u8>) {
        let palette = if depth <= 8 { 1usize << depth } else { 0 };
        let mut info = vec![0u8; 40 + palette * 4];
        info[0..4].copy_from_slice(&40u32.to_le_bytes());
        info[4..8].copy_from_slice(&2i32.to_le_bytes());
        info[8..12].copy_from_slice(&(if bottom { 2i32 } else { -2i32 }).to_le_bytes());
        info[12..14].copy_from_slice(&1u16.to_le_bytes());
        info[14..16].copy_from_slice(&depth.to_le_bytes());
        for (i, color) in [
            [0, 0, 255, 0],
            [0, 255, 0, 0],
            [255, 0, 0, 0],
            [0, 255, 255, 0],
        ]
        .iter()
        .enumerate()
        .take(palette)
        {
            info[40 + i * 4..44 + i * 4].copy_from_slice(color);
        }
        let stride = (2usize * depth as usize).div_ceil(32) * 4;
        let mut bits = vec![0; stride * 2];
        for y in 0..2 {
            let row = if bottom { 1 - y } else { y };
            for x in 0..2 {
                let index = y * 2 + x;
                let rgb = [[255, 0, 0], [0, 255, 0], [0, 0, 255], [255, 255, 0]][index];
                let at = row * stride;
                match depth {
                    24 => {
                        bits[at + x * 3..at + x * 3 + 3].copy_from_slice(&[rgb[2], rgb[1], rgb[0]])
                    }
                    32 => bits[at + x * 4..at + x * 4 + 4].copy_from_slice(&[
                        rgb[2],
                        rgb[1],
                        rgb[0],
                        (index * 70) as u8,
                    ]),
                    _ => {
                        let index = if depth == 1 { index % 2 } else { index };
                        let bit = x * depth as usize;
                        bits[at + bit / 8] |= (index as u8) << (8 - depth as usize - bit % 8);
                    }
                }
            }
        }
        (info, bits)
    }
    fn fx281_stretch(
        info: &[u8],
        bits: &[u8],
        source: [i32; 4],
        dest: [i32; 4],
        rop: u32,
    ) -> Vec<u8> {
        let mut record = vec![0; 80];
        let info_at = 80;
        let bits_at = 80 + info.len();
        for (at, value) in [
            (0, 81),
            (4, (bits_at + bits.len()) as u32),
            (24, dest[0] as u32),
            (28, dest[1] as u32),
            (32, source[0] as u32),
            (36, source[1] as u32),
            (40, source[2] as u32),
            (44, source[3] as u32),
            (48, info_at as u32),
            (52, info.len() as u32),
            (56, bits_at as u32),
            (60, bits.len() as u32),
            (68, rop),
            (72, dest[2] as u32),
            (76, dest[3] as u32),
        ] {
            record[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        record.extend(info);
        record.extend(bits);
        while !record.len().is_multiple_of(4) {
            record.push(0);
        }
        let len = record.len() as u32;
        record[4..8].copy_from_slice(&len.to_le_bytes());
        record
    }
    #[test]
    fn fx281_classifier_is_public_sniff_first_and_metafiles_are_bounded() {
        use crate::{ImageDrawClass as Class, classify_image_draw};
        assert_eq!(
            classify_image_draw(&fx281_rectangle_emf(200, 100), "image/jpeg"),
            Class::Drawn
        );
        for mime in ["image/emf", "image/x-emf", "image/wmf", "image/x-wmf"] {
            for bytes in [b"".as_slice(), b"random"] {
                assert!(matches!(
                    classify_image_draw(bytes, mime),
                    Class::UnsupportedFormat { .. }
                ));
            }
        }
        let (png, _) = fx281_png(2, 3, 6, true, false);
        assert_eq!(classify_image_draw(&png, "image/emf"), Class::Drawn);
        assert_eq!(
            classify_image_draw(&png[..png.len() / 2], "image/emf"),
            Class::CouldNotDecode
        );
        assert_eq!(
            classify_image_draw(b"BMrecognized", "image/emf"),
            Class::NotThisDecoder
        );
        assert_eq!(
            classify_image_draw(&fx281_rectangle_emf(100001, 100001), "image/emf"),
            Class::UnsupportedFormat { kind: "emf" }
        );
        assert_eq!(super::emf_rgba_bytes(4096, 4096), Some(64 * 1024 * 1024));
        assert_eq!(super::emf_rgba_bytes(4097, 4096), None);
        assert_eq!(super::emf_rgba_bytes(u32::MAX, u32::MAX), None);
    }
    #[test]
    fn fx281_emf_state_mapping_and_negative_restore_are_atomic() {
        let mut player = fx281_player();
        let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
        player.state.viewport_origin = (3.0, 4.0);
        player.play_record(33, &[], &mut pix).unwrap();
        player.state.viewport_origin = (10.0, 20.0);
        player.play_record(33, &[], &mut pix).unwrap();
        player.state.viewport_origin = (30.0, 40.0);
        for value in [0, 1, -3, i32::MIN] {
            assert!(
                player
                    .play_record(34, &fx281_record(&[34, 12, value as u32]), &mut pix)
                    .is_none()
            );
            assert_eq!(player.state.viewport_origin, (30.0, 40.0));
            assert_eq!(player.saved.len(), 2);
        }
        player
            .play_record(34, &fx281_record(&[34, 12, (-2i32) as u32]), &mut pix)
            .unwrap();
        assert_eq!(player.state.viewport_origin, (3.0, 4.0));
        assert!(player.saved.is_empty());
        player.state.viewport_origin = (0.0, 0.0);
        player.state.map_mode = 2;
        assert_eq!(player.map((254.0, 254.0)), (100.0, -200.0));
        player
            .play_record(9, &fx281_record(&[9, 16, 100, 100]), &mut pix)
            .unwrap();
        assert_eq!(player.state.window_extent, (1.0, 1.0));
        player.state.map_mode = 7;
        player.state.window_extent = (100.0, 100.0);
        player.state.viewport_extent = (200.0, 200.0);
        assert_eq!(player.map((10.0, 10.0)), (10.0, 20.0));
        player.state.map_mode = 8;
        assert_eq!(player.map((10.0, 10.0)), (20.0, 20.0));
        player.state.map_mode = 1;
        player.state.world = [0.0, 1.0, -1.0, 0.0, 5.0, 6.0];
        assert_eq!(player.map((2.0, 3.0)), (2.0, 8.0));
    }
    #[test]
    fn fx281_emf_solid_shapes_curves_and_paths_share_one_player() {
        let brush = fx281_record(&[39, 24, 1, 0, 0x001e1ec8, 0]);
        let select = fx281_record(&[37, 12, 1]);
        for kind in [42, 43, 44] {
            let mut words = vec![kind, 24, 2, 2, 18, 18];
            if kind == 44 {
                words[1] = 32;
                words.extend([4, 4]);
            }
            assert!(
                decode_image(
                    &fx281_records(vec![brush.clone(), select.clone(), fx281_record(&words)]),
                    "image/emf"
                )
                .is_some(),
                "shape{kind}"
            );
        }
        for kind in [2, 3, 4, 5, 6, 85, 86, 87, 88, 89] {
            let points = [(2i32, 2i32), (4, 16), (16, 16), (18, 2)];
            let wide = kind < 80;
            let mut record = fx281_record(&[kind, 0, 0, 0, 20, 20, 4]);
            let points = if matches!(kind, 5 | 88) {
                &points[..3]
            } else {
                &points[..]
            };
            record[24..28].copy_from_slice(&(points.len() as u32).to_le_bytes());
            for &(x, y) in points {
                if wide {
                    record.extend(x.to_le_bytes());
                    record.extend(y.to_le_bytes());
                } else {
                    record.extend((x as i16).to_le_bytes());
                    record.extend((y as i16).to_le_bytes());
                }
            }
            let len = record.len() as u32;
            record[4..8].copy_from_slice(&len.to_le_bytes());
            assert!(
                decode_image(&fx281_records(vec![record]), "image/emf").is_some(),
                "poly{kind}"
            );
        }
        let rectangle = fx281_record(&[43, 24, 2, 2, 18, 18]);
        assert!(
            decode_image(
                &fx281_records(vec![
                    brush.clone(),
                    select.clone(),
                    fx281_record(&[59, 8]),
                    rectangle.clone(),
                    fx281_record(&[60, 8])
                ]),
                "image/emf"
            )
            .is_none()
        );
        assert!(
            decode_image(
                &fx281_records(vec![
                    brush,
                    select,
                    fx281_record(&[59, 8]),
                    rectangle,
                    fx281_record(&[60, 8]),
                    fx281_record(&[62, 24, 0, 0, 20, 20])
                ]),
                "image/emf"
            )
            .is_some()
        );
        for style in [1, 2, 5, 6, 7] {
            assert!(
                decode_image(
                    &fx281_records(vec![
                        fx281_record(&[38, 28, 1, style, 1, 0, 255]),
                        fx281_record(&[37, 12, 1]),
                        fx281_record(&[37, 12, 0x80000005]),
                        fx281_record(&[43, 24, 2, 2, 18, 18])
                    ]),
                    "image/emf"
                )
                .is_none()
            );
        }
        assert!(
            decode_image(
                &fx281_records(vec![
                    fx281_record(&[39, 24, 1, 2, 255, 0]),
                    fx281_record(&[37, 12, 1]),
                    fx281_record(&[37, 12, 0x80000008]),
                    fx281_record(&[43, 24, 2, 2, 18, 18])
                ]),
                "image/emf"
            )
            .is_none()
        );
    }
    #[test]
    fn fx281_dib_depths_rgb_opacity_masks_and_source_limits() {
        for depth in [1, 4, 8, 24, 32] {
            for bottom in [false, true] {
                let (info, bits) = fx281_dib(depth, bottom);
                let pix = super::emf_dib_pixmap(&info, &bits).unwrap();
                assert_eq!(pix.pixel(0, 0).unwrap().demultiply().red(), 255);
                assert_eq!(pix.pixel(1, 0).unwrap().demultiply().green(), 255);
                assert!(pix.pixels().iter().all(|p| p.alpha() == 255));
            }
        }
        let (mut info, bits) = fx281_dib(32, false);
        info[16..20].copy_from_slice(&3u32.to_le_bytes());
        info.extend(
            [0x00ff0000u32, 0x0000ff00, 0x000000ff]
                .iter()
                .flat_map(|v| v.to_le_bytes()),
        );
        assert!(super::emf_dib_pixmap(&info, &bits).is_some());
        info[44..48].copy_from_slice(&0x00ff0000u32.to_le_bytes());
        assert!(super::emf_dib_pixmap(&info, &bits).is_none());
        info[4..8].copy_from_slice(&100000i32.to_le_bytes());
        info[8..12].copy_from_slice(&100000i32.to_le_bytes());
        assert!(super::emf_dib_pixmap(&info, &[]).is_none());
        for (rop, expected) in [
            (0xcc, 0x5a),
            (0xf0, 0x33),
            (0x55, !0xc3u8),
            (0x66, 0x5a ^ 0xc3),
            (0xc0, 0x5a & 0x33),
        ] {
            assert_eq!(super::emf_rop(rop, 0x33, 0x5a, 0xc3), expected);
        }
    }
    #[test]
    fn fx281_stretch_dib_keeps_crop_orientation_mirrors_rop_and_affine_basis() {
        for bottom in [false, true] {
            let (info, bits) = fx281_dib(32, bottom);
            for (source, dest, expected) in [
                ([0, 0, 2, 2], [2, 2, 8, 8], [255, 0, 0]),
                ([2, 0, -2, 2], [2, 2, 8, 8], [0, 255, 0]),
                ([0, 0, 2, 2], [10, 2, -8, 8], [0, 255, 0]),
                ([1, 0, 1, 2], [2, 2, 8, 8], [0, 255, 0]),
            ] {
                let emf =
                    fx281_records(vec![fx281_stretch(&info, &bits, source, dest, 0x00cc0020)]);
                let decoded = decode_image(&emf, "image/emf").unwrap();
                let at = (3 * 8 * decoded.width as usize + 3 * 8) * 3;
                assert_eq!(
                    &decoded.data[at..at + 3],
                    &expected,
                    "bottom={bottom},source={source:?},dest={dest:?}"
                );
            }
            let mut player = fx281_player();
            player.state.world = [1.0, 0.0, 1.0, 1.0, 0.0, 0.0];
            let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
            player
                .stretch_dib(
                    &fx281_stretch(&info, &bits, [0, 0, 2, 2], [2, 2, 8, 8], 0x00cc0020),
                    &mut pix,
                )
                .unwrap();
            assert_eq!(pix.pixel(4, 9).unwrap().alpha(), 0);
            assert_eq!(pix.pixel(12, 6).unwrap().alpha(), 255);
            let mut record = fx281_stretch(&info, &bits, [0, 0, 2, 2], [2, 2, 8, 8], 0x00f00021);
            player.state.world = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];
            player.state.brush = Some(tiny_skia::Color::from_rgba8(200, 30, 30, 255));
            player.stretch_dib(&record, &mut pix).unwrap();
            assert_eq!(pix.pixel(3, 3).unwrap().demultiply().red(), 200);
            record[68..72].copy_from_slice(&0x00cc0020u32.to_le_bytes());
            record[64..68].copy_from_slice(&1u32.to_le_bytes());
            assert!(player.stretch_dib(&record, &mut pix).is_none());
            record[64..68].copy_from_slice(&0u32.to_le_bytes());
            record[52..56].copy_from_slice(&39u32.to_le_bytes());
            assert!(player.stretch_dib(&record, &mut pix).is_none());
        }
    }
    #[test]
    fn fx281_connected_line_and_polyline_to_path_retains_fill_area() {
        for polyline in [false, true] {
            let mut records = vec![
                fx281_record(&[39, 24, 1, 0, 255, 0]),
                fx281_record(&[37, 12, 1]),
                fx281_record(&[37, 12, 0x80000008]),
                fx281_record(&[59, 8]),
                fx281_record(&[27, 16, 2, 2]),
            ];
            if polyline {
                records.push(fx281_record(&[54, 16, 18, 2]));
                records.push(fx281_record(&[6, 44, 0, 0, 20, 20, 2, 18, 18, 2, 18]));
            } else {
                for (x, y) in [(18, 2), (18, 18), (2, 18)] {
                    records.push(fx281_record(&[54, 16, x, y]));
                }
            }
            records.extend([
                fx281_record(&[61, 8]),
                fx281_record(&[60, 8]),
                fx281_record(&[62, 24, 0, 0, 20, 20]),
            ]);
            let decoded = decode_image(&fx281_records(records), "image/emf")
                .expect("connected closed path must retain a filled interior");
            let at = (10 * 8 * decoded.width as usize + 10 * 8) * 3;
            assert_eq!(
                &decoded.data[at..at + 3],
                &[255, 0, 0],
                "polyline={polyline}"
            );
        }
    }
    #[test]
    fn fx281_non_to_polyline_and_bezier_keep_current_but_to_records_advance_it() {
        for kind in [2, 4, 5, 6, 85, 87, 88, 89] {
            let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
            let to = matches!(kind, 5 | 6 | 88 | 89);
            let bezier = matches!(kind, 2 | 5 | 85 | 88);
            let points = [(2i32, 2i32), (4, 16), (16, 16), (18, 2)];
            let count = if bezier && to { 3 } else { 4 };
            let mut record = fx281_record(&[kind, 0, 0, 0, 20, 20, count]);
            for &(x, y) in &points[..count as usize] {
                if kind < 80 {
                    record.extend(x.to_le_bytes());
                    record.extend(y.to_le_bytes());
                } else {
                    record.extend((x as i16).to_le_bytes());
                    record.extend((y as i16).to_le_bytes());
                }
            }
            let length = record.len() as u32;
            record[4..8].copy_from_slice(&length.to_le_bytes());
            let mut player = fx281_player();
            player.state.current = (25.0, 4.0);
            player.play_record(kind, &record, &mut pix).unwrap();
            assert_eq!(
                player.state.current,
                if to {
                    (
                        f64::from(points[count as usize - 1].0),
                        f64::from(points[count as usize - 1].1),
                    )
                } else {
                    (25.0, 4.0)
                },
                "kind={kind}"
            );
            player
                .play_record(54, &fx281_record(&[54, 16, 25, 20]), &mut pix)
                .unwrap();
            if !to {
                assert!(
                    pix.pixel(25, 6).unwrap().alpha() > 0,
                    "following LineTo must begin at the preserved MoveTo seed, kind={kind}"
                );
            }
        }
    }
    #[test]
    fn fx281_destination_rop_preserves_full_rgba_and_drawing_flag() {
        let (info, bits) = fx281_dib(32, false);
        let record = fx281_stretch(&info, &bits, [0, 0, 2, 2], [2, 2, 8, 8], 0x00aa0029);
        for color in [
            tiny_skia::Color::TRANSPARENT,
            tiny_skia::Color::from_rgba8(20, 40, 60, 100),
            tiny_skia::Color::WHITE,
        ] {
            let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
            pix.fill(color);
            let before = pix.data().to_vec();
            let mut player = fx281_player();
            player.stretch_dib(&record, &mut pix).unwrap();
            assert!(
                pix.data() == before,
                "destination identity must preserve full RGBA"
            );
            assert!(!player.drew);
        }
        let emf = fx281_records(vec![record]);
        assert!(decode_image(&emf, "image/emf").is_none());
        assert_eq!(
            crate::classify_image_draw(&emf, "image/emf"),
            crate::ImageDrawClass::UnsupportedFormat { kind: "emf" }
        );
    }
    #[test]
    fn fx281_emf_polyfigures_extended_solid_pen_and_signed_vertical_crop() {
        for kind in [7, 8, 90, 91] {
            let mut record = fx281_record(&[kind, 0, 0, 0, 20, 20, 1, 4, 4]);
            for (x, y) in [(2i32, 2i32), (18, 2), (18, 18), (2, 18)] {
                if kind < 80 {
                    record.extend(x.to_le_bytes());
                    record.extend(y.to_le_bytes());
                } else {
                    record.extend((x as i16).to_le_bytes());
                    record.extend((y as i16).to_le_bytes());
                }
            }
            let len = record.len() as u32;
            record[4..8].copy_from_slice(&len.to_le_bytes());
            assert!(
                decode_image(&fx281_records(vec![record]), "image/emf").is_some(),
                "polyfigure{kind}"
            );
        }
        for (style, brush, drawn) in [(0x10000, 0, true), (0x10001, 0, false), (0x10000, 2, false)]
        {
            let pen = fx281_record(&[95, 52, 1, 0, 0, 0, 0, style, 2, brush, 255, 0, 0]);
            let emf = fx281_records(vec![
                pen,
                fx281_record(&[37, 12, 1]),
                fx281_record(&[27, 16, 2, 2]),
                fx281_record(&[54, 16, 18, 18]),
            ]);
            assert_eq!(decode_image(&emf, "image/emf").is_some(), drawn);
        }
        for bottom in [false, true] {
            let (info, bits) = fx281_dib(32, bottom);
            for (source, expected) in [
                ([0, 1, 2, 1], if bottom { [255, 0, 0] } else { [0, 0, 255] }),
                ([0, 2, 2, -2], [0, 0, 255]),
            ] {
                let decoded = decode_image(
                    &fx281_records(vec![fx281_stretch(
                        &info,
                        &bits,
                        source,
                        [2, 2, 8, 8],
                        0x00cc0020,
                    )]),
                    "image/emf",
                )
                .unwrap();
                let at = (3 * 8 * decoded.width as usize + 3 * 8) * 3;
                assert_eq!(
                    &decoded.data[at..at + 3],
                    &expected,
                    "bottom={bottom},source={source:?}"
                );
            }
            let clipped = decode_image(
                &fx281_records(vec![fx281_stretch(
                    &info,
                    &bits,
                    [1, 0, 2, 2],
                    [2, 2, 8, 8],
                    0x00cc0020,
                )]),
                "image/emf",
            )
            .unwrap();
            assert_eq!(
                clipped.alpha.as_ref().unwrap()[3 * 8 * clipped.width as usize + 9 * 8],
                0
            );
            assert!(
                decode_image(
                    &fx281_records(vec![fx281_stretch(
                        &info,
                        &bits,
                        [3, 0, 1, 2],
                        [2, 2, 8, 8],
                        0x00cc0020
                    )]),
                    "image/emf"
                )
                .is_none()
            );
        }
    }
    #[test]
    fn fx281_source_independent_rop_omits_bitmap_but_source_dependent_rop_refuses() {
        for (rop, expected) in [
            (0x00, [0, 0, 0]),
            (0xff, [255, 255, 255]),
            (0xf0, [200, 30, 30]),
            (0x55, [235, 215, 195]),
            (0x5a, [20 ^ 200, 40 ^ 30, 60 ^ 30]),
        ] {
            let record = fx281_stretch(&[], &[], [0, 0, 0, 0], [2, 2, 8, 8], rop << 16);
            let mut player = fx281_player();
            player.state.brush = Some(tiny_skia::Color::from_rgba8(200, 30, 30, 255));
            let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
            pix.fill(tiny_skia::Color::from_rgba8(20, 40, 60, 255));
            player
                .stretch_dib(&record, &mut pix)
                .expect("source-independent ROP permits no bitmap");
            let color = pix.pixel(3, 3).unwrap().demultiply();
            assert_eq!(
                [color.red(), color.green(), color.blue()],
                expected,
                "rop={rop:x}"
            );
            assert_eq!(color.alpha(), 255);
            assert!(player.drew);
        }
        let mut player = fx281_player();
        player.state.brush = None;
        let mut pix = tiny_skia::Pixmap::new(32, 32).unwrap();
        let before = pix.data().to_vec();
        assert!(
            player
                .stretch_dib(
                    &fx281_stretch(&[], &[], [0, 0, 0, 0], [2, 2, 8, 8], 0x00cc0020),
                    &mut pix
                )
                .is_none()
        );
        assert!(pix.data() == before && !player.drew);
        assert!(
            player
                .stretch_dib(
                    &fx281_stretch(&[], &[], [0, 0, 0, 0], [2, 2, 8, 8], 0x00f00021),
                    &mut pix
                )
                .is_none()
        );
        assert!(pix.data() == before && !player.drew);
        player
            .stretch_dib(
                &fx281_stretch(&[], &[], [0, 0, 0, 0], [2, 2, 8, 8], 0x00aa0029),
                &mut pix,
            )
            .unwrap();
        assert!(pix.data() == before && !player.drew);
        let black = fx281_records(vec![fx281_stretch(
            &[],
            &[],
            [0, 0, 0, 0],
            [2, 2, 8, 8],
            0x00000042,
        )]);
        assert_eq!(
            crate::classify_image_draw(&black, "image/emf"),
            crate::ImageDrawClass::Drawn
        );
    }

    /// The IHDR body and concatenated IDAT bodies of a fixture PNG.
    fn fx306_parts(png: &[u8]) -> (Vec<u8>, Vec<u8>) {
        let (mut ihdr, mut idat, mut pos) = (Vec::new(), Vec::new(), 8);
        while pos + 8 <= png.len() {
            let length = u32::from_be_bytes(png[pos..pos + 4].try_into().unwrap()) as usize;
            let body = &png[pos + 8..pos + 8 + length];
            match &png[pos + 4..pos + 8] {
                b"IHDR" => ihdr = body.to_vec(),
                b"IDAT" => idat.extend_from_slice(body),
                _ => {}
            }
            pos += 12 + length;
        }
        (ihdr, idat)
    }

    /// A PNG from an IHDR, extra chunks before IDAT, IDAT split into the given
    /// pieces and bytes after IEND.
    fn fx306_png(
        ihdr: &[u8],
        extra: &[(&[u8; 4], &[u8])],
        idat: &[&[u8]],
        trailer: &[u8],
    ) -> Vec<u8> {
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        png.extend_from_slice(&png_chunk(b"IHDR", ihdr));
        for (kind, body) in extra {
            png.extend_from_slice(&png_chunk(kind, body));
        }
        for piece in idat {
            png.extend_from_slice(&png_chunk(b"IDAT", piece));
        }
        png.extend_from_slice(&png_chunk(b"IEND", &[]));
        png.extend_from_slice(trailer);
        png
    }

    fn fx306_image(x: f64, data: Vec<u8>) -> oxml_layout::PositionedElement {
        oxml_layout::PositionedElement::Image {
            rect: oxml_layout::Rect {
                x,
                y: 10.0,
                width: 20.0,
                height: 20.0,
            },
            media_id: oxml_layout::MediaId::from_bytes(&data),
            data: data.into(),
            content_type: "image/png".to_owned(),
        }
    }

    #[test]
    fn fx306_png_passthrough_qualifies_complete_stream() {
        use crate::tests::{fx306_pdf_objects, fx306_refs};
        // Distinct dimensions name each fixture's XObject.
        let rgb = fx281_png(7, 5, 2, false, false).0;
        let gray = fx281_png(6, 5, 0, false, false).0;
        let (multi_ihdr, multi_idat) = fx306_parts(&fx281_png(9, 5, 2, false, false).0);
        let third = multi_idat.len() / 3;
        let multi = fx306_png(
            &multi_ihdr,
            &[],
            &[
                &multi_idat[..third],
                &multi_idat[third..2 * third],
                &multi_idat[2 * third..],
            ],
            &[],
        );
        let rgba = fx281_png(5, 6, 6, false, false).0;
        let palette = fx281_png(4, 7, 3, false, false).0;
        let adam7 = fx281_png(11, 10, 2, true, false).0;
        let loose = fx281_png(8, 3, 2, false, true).0;
        let (gamma_ihdr, gamma_idat) = fx306_parts(&fx281_png(3, 3, 2, false, false).0);
        let gamma = fx306_png(
            &gamma_ihdr,
            &[(b"gAMA", &[0, 0, 177, 143])],
            &[&gamma_idat],
            &[],
        );
        let (tail_ihdr, mut tail_idat) = fx306_parts(&fx281_png(10, 2, 2, false, false).0);
        tail_idat.extend_from_slice(b"junk");
        let compressed_tail = fx306_png(&tail_ihdr, &[], &[&tail_idat], &[]);
        let (extra_ihdr, extra_idat) = fx306_parts(&fx281_png(2, 9, 2, false, false).0);
        let mut extra_raw = miniz_oxide::inflate::decompress_to_vec_zlib(&extra_idat).unwrap();
        extra_raw.extend_from_slice(&[0, 1, 2, 3, 4, 5, 6]);
        let decoded_tail = fx306_png(
            &extra_ihdr,
            &[],
            &[&miniz_oxide::deflate::compress_to_vec_zlib(&extra_raw, 6)],
            &[],
        );
        // Exactly one decoded byte too many fills the sentinel slot and still
        // ends the zlib stream, so only the output length declines it.
        let (one_ihdr, one_idat) = fx306_parts(&fx281_png(2, 11, 2, false, false).0);
        let mut one_raw = miniz_oxide::inflate::decompress_to_vec_zlib(&one_idat).unwrap();
        one_raw.push(0);
        let one_byte_tail = fx306_png(
            &one_ihdr,
            &[],
            &[&miniz_oxide::deflate::compress_to_vec_zlib(&one_raw, 6)],
            &[],
        );
        let (trailer_ihdr, trailer_idat) = fx306_parts(&fx281_png(12, 2, 2, false, false).0);
        let container_tail = fx306_png(&trailer_ihdr, &[], &[&trailer_idat], b"tail");
        let (adler_ihdr, mut adler_idat) = fx306_parts(&fx281_png(13, 2, 2, false, false).0);
        let last = adler_idat.len() - 1;
        adler_idat[last] ^= 0xff;
        let bad_adler = fx306_png(&adler_ihdr, &[], &[&adler_idat], &[]);
        let (cut_ihdr, cut_idat) = fx306_parts(&fx281_png(14, 4, 2, false, false).0);
        let truncated = fx306_png(&cut_ihdr, &[], &[&cut_idat[..cut_idat.len() / 2]], &[]);
        // An IHDR declaring bit depth 16 over 8-bit rows. The ordinary
        // decoder refuses any depth but 8, so this is an invalid decode that
        // keeps the old omission and never reaches the proof.
        let mut deep_ihdr = fx281_png(15, 2, 2, false, false).0;
        deep_ihdr[24] = 16;
        let fixtures: Vec<(&str, Vec<u8>, bool)> = vec![
            ("rgb", rgb, true),
            ("gray", gray, true),
            ("multi-idat", multi, true),
            ("rgba", rgba, false),
            ("palette", palette, false),
            ("adam7", adam7, false),
            ("loose-filter", loose, false),
            ("ancillary", gamma, false),
            ("compressed-tail", compressed_tail, false),
            ("decoded-tail", decoded_tail, false),
            ("one-byte-tail", one_byte_tail, false),
            ("container-tail", container_tail, false),
            ("bad-adler", bad_adler, false),
            ("truncated", truncated, false),
            ("invalid-depth-16", deep_ihdr, false),
        ];
        let page = oxml_layout::PageFrame::new(
            1,
            612.0,
            792.0,
            fixtures
                .iter()
                .enumerate()
                .map(|(index, (_, png, _))| fx306_image(index as f64 * 30.0, png.clone()))
                .collect(),
        );
        let layout = oxml_layout::LayoutResult::new(vec![page.into()], vec![], None, vec![]);
        let pdf = crate::render_to_pdf_checked(&layout).unwrap();
        let objects = fx306_pdf_objects(&pdf);
        let masks = objects
            .values()
            .filter_map(|(dict, _)| dict.split("/SMask ").nth(1).map(fx306_refs))
            .map(|refs| refs[0])
            .collect::<Vec<_>>();
        let image = |width: u32, height: u32| {
            let found = objects
                .iter()
                .filter(|(number, (dict, _))| {
                    !masks.contains(number)
                        && dict.contains("/Subtype /Image")
                        && dict.contains(&format!("/Width {width}\n"))
                        && dict.contains(&format!("/Height {height}\n"))
                })
                .map(|(_, object)| object.clone())
                .collect::<Vec<_>>();
            assert!(found.len() <= 1);
            found.into_iter().next()
        };
        let mut qualified = Vec::new();
        for (label, png, qualifies) in &fixtures {
            let ordinary = decode_image(png, "image/png");
            let (ihdr, idat) = fx306_parts(png);
            let width = u32::from_be_bytes(ihdr[0..4].try_into().unwrap());
            let height = u32::from_be_bytes(ihdr[4..8].try_into().unwrap());
            let object = image(width, height);
            // The ordinary decoder stays the acceptance authority.
            let Some(ordinary) = ordinary else {
                assert!(object.is_none(), "{label} keeps the old omission");
                assert!(!qualifies, "{label}");
                continue;
            };
            let (dict, stream) = object.unwrap_or_else(|| panic!("{label} is drawn"));
            let stream = stream.unwrap();
            let inflated = miniz_oxide::inflate::decompress_to_vec_zlib(&stream).unwrap();
            // Exact pixels through whichever filter the dictionary declares.
            let channels = if ordinary.color_space == "DeviceGray" {
                1
            } else {
                3
            };
            let stride = width as usize * channels;
            let pixels = if dict.contains("/Predictor 15") {
                let mut previous = vec![0u8; stride];
                let mut out = Vec::new();
                for line in inflated.chunks_exact(stride + 1) {
                    let mut row = vec![0u8; stride];
                    unfilter_png_row(&line[1..], &previous, &mut row, channels, line[0]).unwrap();
                    out.extend_from_slice(&row);
                    previous = row;
                }
                out
            } else {
                inflated
            };
            assert_eq!(pixels, ordinary.data, "{label} pixels");
            assert_eq!(
                dict.contains("/SMask"),
                ordinary.alpha.is_some(),
                "{label} soft mask"
            );
            qualified.push((*label, dict.contains("/DecodeParms"), stream == idat));
        }
        // Only the complete qualified domain embeds its own unchanged stream.
        // The bad Adler, truncated and depth 16 fixtures are invalid ordinary
        // decodes, absent here, and keep their old omission.
        assert_eq!(
            qualified,
            vec![
                ("rgb", true, true),
                ("gray", true, true),
                ("multi-idat", true, true),
                ("rgba", false, false),
                ("palette", false, false),
                ("adam7", false, false),
                ("loose-filter", false, false),
                ("ancillary", false, false),
                ("compressed-tail", false, false),
                ("decoded-tail", false, false),
                ("one-byte-tail", false, false),
                ("container-tail", false, false),
            ]
        );
        let text = String::from_utf8_lossy(&pdf);
        assert_eq!(text.matches("/Predictor 15").count(), 3);
        assert_eq!(text.matches("/Colors 1").count(), 1);
        assert_eq!(text.matches("/Colors 3").count(), 2);
        // fx306 additive legs begin
        // The private proof on the same fixtures, after ordinary success.
        for (label, png, qualifies) in &fixtures {
            let Some(ordinary) = decode_image(png, "image/png") else {
                continue;
            };
            let proof = try_pdf_png_stream(png, &ordinary);
            assert_eq!(proof.is_some(), *qualifies, "{label}");
            if let Some(proof) = proof {
                let (ihdr, idat) = fx306_parts(png);
                assert_eq!(proof.idat, idat, "{label}");
                assert_eq!(proof.width, ordinary.width);
                assert_eq!(proof.height, ordinary.height);
                assert_eq!(proof.colors, if ihdr[9] == 0 { 1 } else { 3 });
            }
        }
        let rgb = &fixtures[0].1;
        let decoded = decode_image(rgb, "image/png").unwrap();
        // Row equality, not the header, decides: same size, different pixels.
        let other = decode_image(&fx281_png(7, 5, 2, false, false).0, "image/png").unwrap();
        let mut changed = DecodedImage {
            data: other.data.clone(),
            ..other
        };
        changed.data[17] ^= 1;
        assert!(try_pdf_png_stream(rgb, &changed).is_none());
        let shifted = DecodedImage {
            width: 5,
            height: 7,
            ..decode_image(rgb, "image/png").unwrap()
        };
        assert!(try_pdf_png_stream(rgb, &shifted).is_none());
        let jpeg = DecodedImage {
            is_jpeg: true,
            ..decode_image(rgb, "image/png").unwrap()
        };
        assert!(try_pdf_png_stream(rgb, &jpeg).is_none());
        // A soft mask or another colour space is not this stream's image.
        let masked = DecodedImage {
            alpha: Some(vec![255; 35]),
            ..decode_image(rgb, "image/png").unwrap()
        };
        assert!(try_pdf_png_stream(rgb, &masked).is_none());
        let gray_space = DecodedImage {
            color_space: "DeviceGray",
            ..decode_image(rgb, "image/png").unwrap()
        };
        assert!(try_pdf_png_stream(rgb, &gray_space).is_none());
        // A stream the ordinary decoder rejects never qualifies against a
        // borrowed decoded result, whatever its header says.
        for broken in [&fixtures[12].1, &fixtures[13].1] {
            assert!(try_pdf_png_stream(broken, &decoded).is_none());
        }
        // Zero CRC fixtures qualify: the proof claims no CRC validation.
        assert_eq!(&rgb[29..33], &[0, 0, 0, 0]);
        assert!(try_pdf_png_stream(rgb, &decoded).is_some());
        // fx306 additive legs end
    }

    fn fx412_wrap_emf(width: i32, height: i32, records: &[Vec<u8>]) -> Vec<u8> {
        let mut body = Vec::new();
        for rec in records {
            body.extend_from_slice(rec);
        }
        // EMR_EOF
        for word in [14u32, 20, 0, 16, 20] {
            body.extend_from_slice(&word.to_le_bytes());
        }
        let mut header = vec![0u8; 88];
        for (offset, value) in [
            (0, 1i32),
            (4, 88),
            (16, width - 1),
            (20, height - 1),
            (32, width * 2645 / 100),
            (36, height * 2645 / 100),
            (44, 0x10000),
            (48, (88 + body.len()) as i32),
            (52, (records.len() + 2) as i32),
            (72, 1024),
            (76, 768),
            (80, 270),
            (84, 203),
        ] {
            header[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
        }
        header[40..44].copy_from_slice(b" EMF");
        header[56..58].copy_from_slice(&8u16.to_le_bytes());
        header.extend(body);
        header
    }

    fn fx412_words(words: &[u32]) -> Vec<u8> {
        let mut out = Vec::with_capacity(words.len() * 4);
        for &w in words {
            out.extend_from_slice(&w.to_le_bytes());
        }
        out
    }

    fn fx412_stretch_dib_solid_red(width: i32, height: i32) -> Vec<u8> {
        // 1x1 24-bit BGR solid red (B=0, G=0, R=255, padded to 4 bytes).
        let mut bmi = vec![0u8; 40];
        bmi[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi[4..8].copy_from_slice(&1i32.to_le_bytes());
        bmi[8..12].copy_from_slice(&1i32.to_le_bytes());
        bmi[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi[14..16].copy_from_slice(&24u16.to_le_bytes());
        let bits = [0u8, 0u8, 255u8, 0u8];
        let total = 80 + bmi.len() + bits.len();
        let mut rec = vec![0u8; 80];
        for (off, val) in [
            (0usize, 81u32),             // EMR_STRETCHDIBITS
            (4, total as u32),           // nSize
            (24, 0),                     // xDest
            (28, 0),                     // yDest
            (32, 0),                     // xSrc
            (36, 0),                     // ySrc
            (40, 1),                     // cxSrc
            (44, 1),                     // cySrc
            (48, 80),                    // offBmiSrc
            (52, bmi.len() as u32),      // cbBmiSrc
            (56, 80 + bmi.len() as u32), // offBitsSrc
            (60, bits.len() as u32),     // cbBitsSrc
            (64, 0),                     // iUsageSrc = DIB_RGB_COLORS
            (68, 0x00CC_0020),           // SRCCOPY
            (72, width as u32),          // cxDest
            (76, height as u32),         // cyDest
        ] {
            rec[off..off + 4].copy_from_slice(&val.to_le_bytes());
        }
        rec.extend_from_slice(&bmi);
        rec.extend_from_slice(&bits);
        rec
    }

    #[test]
    fn emf_clipping_limits_fills_and_bitmaps_until_reset_or_restore() {
        let records = vec![
            // Select NULL_PEN (stock 8) so rectangle fills have no outline bleed.
            fx412_words(&[37, 12, 0x8000_0008]),
            // Create green (1), blue (2), yellow (3), purple (4) brushes (0x00BBGGRR).
            fx412_words(&[39, 24, 1, 0, 0x0000_CC00, 0]),
            fx412_words(&[39, 24, 2, 0, 0x00CC_0000, 0]),
            fx412_words(&[39, 24, 3, 0, 0x0000_CCCC, 0]),
            fx412_words(&[39, 24, 4, 0, 0x00CC_00CC, 0]),
            // 1. BEGINPATH -> RECTANGLE(20, 20, 60, 60) -> ENDPATH -> SELECTCLIPPATH(RGN_COPY=5).
            fx412_words(&[59, 8]),
            fx412_words(&[43, 24, 20, 20, 60, 60]),
            fx412_words(&[60, 8]),
            fx412_words(&[67, 12, 5]),
            // STRETCHDIBITS solid red across full 100x100 canvas (clipped to [20..60]).
            fx412_stretch_dib_solid_red(100, 100),
            // 2. SAVEDC -> EXCLUDECLIPRECT(30, 30, 50, 50) -> green full-canvas rectangle.
            fx412_words(&[33, 8]),
            fx412_words(&[29, 24, 30, 30, 50, 50]),
            fx412_words(&[37, 12, 1]),
            fx412_words(&[43, 24, 0, 0, 100, 100]),
            // 3. RESTOREDC(-1) -> INTERSECTCLIPRECT(35, 35, 60, 60) -> blue full-canvas rectangle.
            fx412_words(&[34, 12, (-1i32) as u32]),
            fx412_words(&[30, 24, 35, 35, 60, 60]),
            fx412_words(&[37, 12, 2]),
            fx412_words(&[43, 24, 0, 0, 100, 100]),
            // 4. EXTSELECTCLIPRGN(RGN_COPY=5, device rect [5, 5, 15, 15]) -> yellow fill.
            fx412_words(&[
                75, 64, 48, 5, // kind, size, cbRgnData=48 (32+16), iMode=RGN_COPY
                32, 1, 1, 16, // RGNDATAHEADER: dwSize, RDH_RECTANGLES, nCount=1, nRgnSize=16
                5, 5, 15, 15, // rcBound
                5, 5, 15, 15, // rect[0]
            ]),
            fx412_words(&[37, 12, 3]),
            fx412_words(&[43, 24, 0, 0, 100, 100]),
            // 5. EXTSELECTCLIPRGN(cbRgnData=0, RGN_COPY=5) resets clip -> purple [85..95].
            fx412_words(&[75, 16, 0, 5]),
            fx412_words(&[37, 12, 4]),
            fx412_words(&[43, 24, 85, 85, 95, 95]),
        ];

        let emf = fx412_wrap_emf(100, 100, &records);
        let decoded = decode_image(&emf, "image/emf").expect("clipped EMF decodes");
        let scale = decoded.width / 100;
        let sample = |lx: u32, ly: u32| -> ([u8; 3], u8) {
            let px = (lx * scale + scale / 2) as usize;
            let py = (ly * scale + scale / 2) as usize;
            let idx = py * decoded.width as usize + px;
            let rgb = [
                decoded.data[idx * 3],
                decoded.data[idx * 3 + 1],
                decoded.data[idx * 3 + 2],
            ];
            let a = decoded.alpha.as_ref().map_or(255, |alpha| alpha[idx]);
            (rgb, a)
        };

        // Outside all clips and draws: remains transparent.
        assert_eq!(
            sample(75, 75).1,
            0,
            "outside clip must remain unclipped/transparent"
        );
        // Inside initial clip [20..60], excluded from green [30..50], outside blue [35..60]: red bitmap.
        assert_eq!(
            sample(32, 32),
            ([255, 0, 0], 255),
            "STRETCHDIBITS pixel inside path clip"
        );
        // Inside [20..60] minus [30..50] minus [35..60]: green fill.
        assert_eq!(
            sample(25, 25),
            ([0, 204, 0], 255),
            "EXCLUDECLIPRECT kept outer green band"
        );
        // After RESTOREDC + INTERSECTCLIPRECT [35..60]: blue fill.
        assert_eq!(
            sample(45, 45),
            ([0, 0, 204], 255),
            "RESTOREDC + INTERSECTCLIPRECT painted blue"
        );
        // EXTSELECTCLIPRGN device rect [5..15]: yellow fill.
        assert_eq!(
            sample(10, 10),
            ([204, 204, 0], 255),
            "EXTSELECTCLIPRGN painted yellow rect"
        );
        // After empty RGN_COPY reset: purple rect at [85..95].
        assert_eq!(
            sample(90, 90),
            ([204, 0, 204], 255),
            "empty EXTSELECTCLIPRGN reset clip"
        );
    }

    #[test]
    fn emf_clipping_rejects_malformed_region_counts_and_bounds_savedc() {
        let mut records = Vec::new();
        // Malformed EMR_EXTSELECTCLIPRGN claiming nCount = 0x7FFF_FFFF in a 48-byte payload.
        records.push(fx412_words(&[
            75,
            64,
            48,
            5,
            32,
            1,
            0x7FFF_FFFF,
            16,
            0,
            0,
            10,
            10,
            0,
            0,
            10,
            10,
        ]));
        // Truncated EMR_EXTSELECTCLIPRGN with cbRgnData = 16 (< 32).
        records.push(fx412_words(&[75, 32, 16, 5, 32, 1, 1, 16]));
        // Excessive SAVEDC nesting (> MAX_EMF_SAVEDC_DEPTH) must remain bounded.
        for _ in 0..128 {
            records.push(fx412_words(&[33, 8]));
        }
        // Valid red rectangle still draws after malformed clipping records.
        records.push(fx412_words(&[39, 24, 1, 0, 0x0000_00FF, 0]));
        records.push(fx412_words(&[37, 12, 1]));
        records.push(fx412_words(&[43, 24, 10, 10, 50, 50]));

        let emf = fx412_wrap_emf(60, 60, &records);
        let decoded = decode_image(&emf, "image/emf").expect("bounded malformed clip EMF decodes");
        let scale = decoded.width / 60;
        let idx = (30 * scale) as usize * decoded.width as usize + (30 * scale) as usize;
        assert_eq!(
            [
                decoded.data[idx * 3],
                decoded.data[idx * 3 + 1],
                decoded.data[idx * 3 + 2]
            ],
            [255, 0, 0]
        );
    }

    #[test]
    fn fx413c_decode_tiff_rgb_and_classify_drawn() {
        let mut cursor = std::io::Cursor::new(Vec::new());
        {
            let mut encoder =
                tiff::encoder::TiffEncoder::new(&mut cursor).expect("create TIFF encoder");
            let pixels: [u8; 12] = [255, 0, 0, 0, 255, 0, 0, 0, 255, 10, 20, 30];
            encoder
                .write_image::<tiff::encoder::colortype::RGB8>(2, 2, &pixels)
                .expect("encode 2x2 RGB TIFF");
        }
        let bytes = cursor.into_inner();
        assert_eq!(
            classify_image_draw(&bytes, "image/tiff"),
            ImageDrawClass::Drawn
        );
        let decoded = decode_image(&bytes, "image/tiff").expect("TIFF decodes");
        assert_eq!((decoded.width, decoded.height), (2, 2));
        assert_eq!(decoded.color_space, "DeviceRGB");
        assert_eq!(&decoded.data[..6], &[255, 0, 0, 0, 255, 0]);
        // Truncated/invalid TIFF bytes must safely return None without panicking.
        assert!(decode_image(b"II*\0\x08\0\0\0", "image/tiff").is_none());
    }
}
