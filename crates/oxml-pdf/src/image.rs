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
    /// Color space: "DeviceRGB", "DeviceGray", "DeviceCMYK".
    pub color_space: &'static str,
    /// Whether data is raw JPEG (pass through with DCTDecode).
    pub is_jpeg: bool,
    /// Whether a 4-channel JPEG carries an Adobe APP14 marker with inverted
    /// CMYK/YCCK components requiring PDF `/Decode [1 0 1 0 1 0 1 0]`.
    pub invert_cmyk: bool,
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
    classify_image_draw_with_fonts(data, content_type, &[])
}

/// Classify actual image bytes with caller-supplied layout fonts available for
/// EMF/WMF text records.
pub fn classify_image_draw_with_fonts(
    data: &[u8],
    content_type: &str,
    fonts: &[oxml_layout::FontData],
) -> ImageDrawClass {
    use ImageDrawClass::*;
    match ImageFormat::sniff(data) {
        Some(
            ImageFormat::Png
            | ImageFormat::Jpeg
            | ImageFormat::Gif
            | ImageFormat::Tiff
            | ImageFormat::Bmp,
        ) => {
            if decode_image(data, content_type).is_some() {
                Drawn
            } else {
                CouldNotDecode
            }
        }
        Some(ImageFormat::Emf) => {
            if decode_emf(data, fonts).is_some() {
                Drawn
            } else {
                UnsupportedFormat { kind: "emf" }
            }
        }
        Some(ImageFormat::Wmf) => {
            if decode_wmf(data, fonts).is_some() {
                Drawn
            } else {
                UnsupportedFormat { kind: "wmf" }
            }
        }
        Some(_) => NotThisDecoder,
        None => {
            if data.starts_with(b"\x1f\x8b")
                && let Some(inflated) = inflate_gzip_bounded(data)
            {
                match ImageFormat::sniff(&inflated) {
                    Some(ImageFormat::Emf) => {
                        return if decode_emf(&inflated, fonts).is_some() {
                            Drawn
                        } else {
                            UnsupportedFormat { kind: "emf" }
                        };
                    }
                    Some(ImageFormat::Wmf) => {
                        return if decode_wmf(&inflated, fonts).is_some() {
                            Drawn
                        } else {
                            UnsupportedFormat { kind: "wmf" }
                        };
                    }
                    _ => {}
                }
            }
            match content_type {
                "image/emf" | "image/x-emf" => UnsupportedFormat { kind: "emf" },
                "image/wmf" | "image/x-wmf" => UnsupportedFormat { kind: "wmf" },
                _ => NotThisDecoder,
            }
        }
    }
}

/// Decode image bytes into a format suitable for PDF embedding.
///
/// JPEG images are passed through directly (the PDF viewer decodes them).
/// PNG images are decoded to raw RGB/RGBA pixels.
pub(crate) fn decode_image(data: &[u8], content_type: &str) -> Option<DecodedImage> {
    decode_image_with_fonts(data, content_type, &[])
}

/// Decode image bytes with caller-supplied font data available for EMF/WMF text.
pub(crate) fn decode_image_with_fonts(
    data: &[u8],
    content_type: &str,
    fonts: &[oxml_layout::FontData],
) -> Option<DecodedImage> {
    decode_selected_image_with_fonts(data, image_decode_route(data, content_type), fonts)
}

/// The backend decoder branch `decode_image` selects for these bytes and MIME.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum ImageDecodeRoute {
    Png,
    Jpeg,
    Gif,
    Tiff,
    Bmp,
    Emf,
    Wmf,
    GzipMetafile,
    Other,
}

/// Sniffed bytes override the declared MIME for PNG, JPEG, GIF, TIFF, BMP, EMF,
/// WMF and gzipped EMZ/WMZ metafiles without decompressing on route lookup.
/// Otherwise a case-sensitive jpeg/jpg, gif, tiff/tif or bmp MIME selects that route.
pub(crate) fn image_decode_route(data: &[u8], content_type: &str) -> ImageDecodeRoute {
    match ImageFormat::sniff(data) {
        Some(ImageFormat::Png) => ImageDecodeRoute::Png,
        Some(ImageFormat::Jpeg) => ImageDecodeRoute::Jpeg,
        Some(ImageFormat::Gif) => ImageDecodeRoute::Gif,
        Some(ImageFormat::Tiff) => ImageDecodeRoute::Tiff,
        Some(ImageFormat::Bmp) => ImageDecodeRoute::Bmp,
        Some(ImageFormat::Emf) => ImageDecodeRoute::Emf,
        Some(ImageFormat::Wmf) => ImageDecodeRoute::Wmf,
        _ => {
            if data.starts_with(b"\x1f\x8b") {
                ImageDecodeRoute::GzipMetafile
            } else if content_type.contains("jpeg") || content_type.contains("jpg") {
                ImageDecodeRoute::Jpeg
            } else if content_type.contains("gif") {
                ImageDecodeRoute::Gif
            } else if content_type.contains("tiff") || content_type.contains("tif") {
                ImageDecodeRoute::Tiff
            } else if content_type.contains("bmp") {
                ImageDecodeRoute::Bmp
            } else {
                ImageDecodeRoute::Other
            }
        }
    }
}

/// Run the complete decoder of one already selected route with font data for metafiles.
pub(crate) fn decode_selected_image_with_fonts(
    data: &[u8],
    route: ImageDecodeRoute,
    fonts: &[oxml_layout::FontData],
) -> Option<DecodedImage> {
    match route {
        ImageDecodeRoute::Png => decode_png(data),
        ImageDecodeRoute::Jpeg => decode_jpeg(data),
        ImageDecodeRoute::Gif => decode_gif(data),
        ImageDecodeRoute::Tiff => decode_tiff(data),
        ImageDecodeRoute::Bmp => decode_bmp(data),
        ImageDecodeRoute::Emf => decode_emf(data, fonts),
        ImageDecodeRoute::Wmf => decode_wmf(data, fonts),
        ImageDecodeRoute::GzipMetafile => {
            let inflated = inflate_gzip_bounded(data)?;
            match ImageFormat::sniff(&inflated) {
                Some(ImageFormat::Emf) => decode_emf(&inflated, fonts),
                Some(ImageFormat::Wmf) => decode_wmf(&inflated, fonts),
                _ => None,
            }
        }
        ImageDecodeRoute::Other => decode_png_or_other(data),
    }
}

/// Maximum pixel count accepted by image decoders and raster pixmap preparation (16 megapixels).
pub(crate) const MAX_RASTER_PIXELS: usize = 16 * 1024 * 1024;

/// Decode a Windows BMP (`BITMAPFILEHEADER` + DIB) into raw DeviceRGB pixels.
fn decode_bmp(data: &[u8]) -> Option<DecodedImage> {
    if data.len() < 54 || &data[0..2] != b"BM" {
        return None;
    }
    let pixel_offset = usize::try_from(u32::from_le_bytes(data[10..14].try_into().ok()?)).ok()?;
    if pixel_offset < 14 || pixel_offset > data.len() {
        return None;
    }
    let pixmap = emf_dib_pixmap_inner(&data[14..], &data[pixel_offset..], false)?;
    let width = pixmap.width();
    let height = pixmap.height();
    let pixel_count = usize::try_from(width)
        .ok()?
        .checked_mul(usize::try_from(height).ok()?)?;
    if pixel_count == 0 || pixel_count > MAX_RASTER_PIXELS {
        return None;
    }
    let mut rgb = Vec::with_capacity(pixel_count.checked_mul(3)?);
    for chunk in pixmap.data().chunks_exact(4) {
        rgb.extend_from_slice(&chunk[..3]);
    }
    Some(DecodedImage {
        data: rgb,
        alpha: None,
        width,
        height,
        color_space: "DeviceRGB",
        is_jpeg: false,
        invert_cmyk: false,
    })
}

/// Decode the first frame of a GIF image onto its logical screen canvas.
fn decode_gif(data: &[u8]) -> Option<DecodedImage> {
    let mut options = gif::DecodeOptions::new();
    options.set_color_output(gif::ColorOutput::RGBA);
    options.check_frame_consistency(false);
    options.set_memory_limit(gif::MemoryLimit::Bytes(std::num::NonZeroU64::new(
        u64::try_from(MAX_RASTER_PIXELS.checked_mul(4)?).ok()?,
    )?));
    let mut decoder = options.read_info(std::io::Cursor::new(data)).ok()?;
    let width = u32::from(decoder.width());
    let height = u32::from(decoder.height());
    if width == 0 || height == 0 {
        return None;
    }
    let width_usize = usize::try_from(width).ok()?;
    let height_usize = usize::try_from(height).ok()?;
    let pixel_count = width_usize.checked_mul(height_usize)?;
    if pixel_count > MAX_RASTER_PIXELS {
        return None;
    }

    let frame = decoder.read_next_frame().ok()??;
    let frame_w = usize::from(frame.width);
    let frame_h = usize::from(frame.height);
    let frame_left = usize::from(frame.left);
    let frame_top = usize::from(frame.top);
    let expected_frame_bytes = frame_w.checked_mul(frame_h)?.checked_mul(4)?;
    if frame.buffer.len() < expected_frame_bytes {
        return None;
    }

    let mut canvas = vec![0u8; pixel_count.checked_mul(4)?];
    for row in 0..frame_h {
        let dst_y = match frame_top.checked_add(row) {
            Some(y) if y < height_usize => y,
            _ => continue,
        };
        let copy_cols = frame_w.min(width_usize.saturating_sub(frame_left));
        if copy_cols == 0 {
            continue;
        }
        let src_start = row.checked_mul(frame_w)?.checked_mul(4)?;
        let dst_start = dst_y
            .checked_mul(width_usize)?
            .checked_add(frame_left)?
            .checked_mul(4)?;
        let bytes = copy_cols.checked_mul(4)?;
        canvas[dst_start..dst_start + bytes]
            .copy_from_slice(&frame.buffer[src_start..src_start + bytes]);
    }

    let mut rgb = Vec::with_capacity(pixel_count.checked_mul(3)?);
    let mut alpha = Vec::with_capacity(pixel_count);
    let mut all_opaque = true;
    for chunk in canvas.chunks_exact(4) {
        rgb.extend_from_slice(&chunk[..3]);
        alpha.push(chunk[3]);
        if chunk[3] != 255 {
            all_opaque = false;
        }
    }
    Some(DecodedImage {
        data: rgb,
        alpha: if all_opaque { None } else { Some(alpha) },
        width,
        height,
        color_space: "DeviceRGB",
        is_jpeg: false,
        invert_cmyk: false,
    })
}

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
    if pixel_count > MAX_RASTER_PIXELS {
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
            })
        }
        _ => None,
    }
}

/// Detect whether a JPEG stream carries an Adobe APP14 marker (`0xFFEE` with
/// `"Adobe"` identifier and length >= 12), which indicates inverted CMYK/YCCK
/// channels in 4-component JPEGs per Adobe Technical Note 5116 and PDF
/// ISO 32000-1.
pub(crate) fn jpeg_has_adobe_app14(data: &[u8]) -> bool {
    if data.len() < 4 || data[0] != 0xff || data[1] != 0xd8 {
        return false;
    }
    let mut offset = 2usize;
    while offset < data.len() {
        if data[offset] != 0xff {
            return false;
        }
        while offset < data.len() && data[offset] == 0xff {
            offset += 1;
        }
        if offset >= data.len() {
            return false;
        }
        let marker = data[offset];
        offset += 1;
        // Stop at SOS (start of scan) or EOI or zero marker.
        if marker == 0x00 || marker == 0xd9 || marker == 0xda {
            return false;
        }
        // Standalone markers with no length field.
        if marker == 0x01 || marker == 0xd8 || (0xd0..=0xd7).contains(&marker) {
            continue;
        }
        let Some(len_bytes) = data.get(offset..offset + 2) else {
            return false;
        };
        let seg_len = usize::from(u16::from_be_bytes([len_bytes[0], len_bytes[1]]));
        if seg_len < 2 {
            return false;
        }
        let Some(seg_end) = offset.checked_add(seg_len) else {
            return false;
        };
        let Some(payload) = data.get(offset + 2..seg_end) else {
            return false;
        };
        if marker == 0xee && payload.len() >= 12 && payload.starts_with(b"Adobe") {
            return true;
        }
        offset = seg_end;
    }
    false
}

fn decode_jpeg(data: &[u8]) -> Option<DecodedImage> {
    let info = probe(data)?;
    if info.format != ImageFormat::Jpeg {
        return None;
    }
    let color_space = match info.channels {
        1 => "DeviceGray",
        4 => "DeviceCMYK",
        _ => "DeviceRGB",
    };
    let invert_cmyk = info.channels == 4 && jpeg_has_adobe_app14(data);

    Some(DecodedImage {
        data: data.to_vec(),
        alpha: None,
        width: info.width_px,
        height: info.height_px,
        color_space,
        is_jpeg: true,
        invert_cmyk,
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
    // Raw `tRNS` chunk payload: palette alpha bytes for indexed PNGs, 2-byte
    // key for grayscale PNGs, or 6-byte key for RGB PNGs.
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

    // Validate PNG color_type / bit_depth pairs (ISO/IEC 15948 Table 11.1).
    let channels: usize = match (color_type, bit_depth) {
        (0, 1 | 2 | 4 | 8 | 16) => 1, // Grayscale
        (2, 8 | 16) => 3,             // RGB
        (3, 1 | 2 | 4 | 8) => 1,      // Indexed
        (4, 8 | 16) => 2,             // Grayscale + Alpha
        (6, 8 | 16) => 4,             // RGBA
        _ => return None,
    };

    if width == 0 || height == 0 || idat_data.is_empty() || interlace > 1 {
        return None;
    }

    let width_usize = usize::try_from(width).ok()?;
    let height_usize = usize::try_from(height).ok()?;
    let pixel_count = width_usize.checked_mul(height_usize)?;
    if pixel_count > MAX_RASTER_PIXELS {
        return None;
    }

    let stride = width_usize.checked_mul(channels)?;
    let output_bytes = stride.checked_mul(height_usize)?;
    let bits_per_pixel = usize::from(bit_depth).checked_mul(channels)?;
    let filter_bpp = bits_per_pixel.div_ceil(8);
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
        let pass_byte_stride = pass_width.checked_mul(bits_per_pixel)?.div_ceil(8);
        expected =
            expected.checked_add(pass_byte_stride.checked_add(1)?.checked_mul(pass_height)?)?;
    }
    // Bound PNG IDAT inflation strictly to the declared image dimensions plus a
    // small trailing slack so ordinary trailing-byte fixtures remain valid
    // while oversized deflated payloads fail cleanly without unbounded allocation.
    let inflate_limit = expected.saturating_add(64 * 1024);
    let decompressed =
        miniz_oxide::inflate::decompress_to_vec_zlib_with_limit(&idat_data, inflate_limit).ok()?;
    if decompressed.len() < expected {
        return None;
    }
    let trns_gray_key = (color_type == 0 && palette_alpha.len() >= 2)
        .then(|| u16::from_be_bytes([palette_alpha[0], palette_alpha[1]]));
    let trns_rgb_key = (color_type == 2 && palette_alpha.len() >= 6).then(|| {
        (
            u16::from_be_bytes([palette_alpha[0], palette_alpha[1]]),
            u16::from_be_bytes([palette_alpha[2], palette_alpha[3]]),
            u16::from_be_bytes([palette_alpha[4], palette_alpha[5]]),
        )
    });
    let mut trns_alpha =
        (trns_gray_key.is_some() || trns_rgb_key.is_some()).then(|| vec![255u8; pixel_count]);
    let mut trns_any_transparent = false;

    let mut unfiltered = vec![0u8; output_bytes];
    let mut cursor = 0usize;
    for &(x0, y0, dx, dy) in passes {
        if x0 >= width_usize || y0 >= height_usize {
            continue;
        }
        let pass_width = (width_usize - 1 - x0) / dx + 1;
        let pass_byte_stride = pass_width.checked_mul(bits_per_pixel)?.div_ceil(8);
        let mut previous = vec![0u8; pass_byte_stride];
        let mut row = vec![0u8; pass_byte_stride];
        for y in (y0..height_usize).step_by(dy) {
            let filter = *decompressed.get(cursor)?;
            cursor = cursor.checked_add(1)?;
            let end = cursor.checked_add(pass_byte_stride)?;
            let raw = decompressed.get(cursor..end)?;
            // Keep the established noninterlaced unknown-filter passthrough.
            // Adam7 has no such legacy representation and rejects bad filters.
            let filter = if interlace == 0 && filter > 4 {
                0
            } else {
                filter
            };
            unfilter_png_row(raw, &previous, &mut row, filter_bpp, filter)?;
            for (column, x) in (x0..width_usize).step_by(dx).enumerate() {
                let destination = y * stride + x * channels;
                let pixel_idx = y * width_usize + x;
                match bit_depth {
                    8 => {
                        let src = &row[column * channels..(column + 1) * channels];
                        unfiltered[destination..destination + channels].copy_from_slice(src);
                        if let Some(alpha) = trns_alpha.as_mut() {
                            let is_trns = if let Some(gk) = trns_gray_key {
                                u16::from(src[0]) == gk
                            } else if let Some((rk, gk, bk)) = trns_rgb_key {
                                u16::from(src[0]) == rk
                                    && u16::from(src[1]) == gk
                                    && u16::from(src[2]) == bk
                            } else {
                                false
                            };
                            if is_trns {
                                alpha[pixel_idx] = 0;
                                trns_any_transparent = true;
                            }
                        }
                    }
                    16 => {
                        let base = column * channels * 2;
                        for ch in 0..channels {
                            unfiltered[destination + ch] = row[base + ch * 2];
                        }
                        if let Some(alpha) = trns_alpha.as_mut() {
                            let is_trns = if let Some(gk) = trns_gray_key {
                                u16::from_be_bytes([row[base], row[base + 1]]) == gk
                            } else if let Some((rk, gk, bk)) = trns_rgb_key {
                                u16::from_be_bytes([row[base], row[base + 1]]) == rk
                                    && u16::from_be_bytes([row[base + 2], row[base + 3]]) == gk
                                    && u16::from_be_bytes([row[base + 4], row[base + 5]]) == bk
                            } else {
                                false
                            };
                            if is_trns {
                                alpha[pixel_idx] = 0;
                                trns_any_transparent = true;
                            }
                        }
                    }
                    1 | 2 | 4 => {
                        let bd = usize::from(bit_depth);
                        let pixels_per_byte = 8 / bd;
                        let byte_val = row[column / pixels_per_byte];
                        let shift = 8 - bd - (column % pixels_per_byte) * bd;
                        let mask = (1u8 << bd) - 1;
                        let sample = (byte_val >> shift) & mask;
                        if let Some(alpha) = trns_alpha.as_mut()
                            && trns_gray_key == Some(u16::from(sample))
                        {
                            alpha[pixel_idx] = 0;
                            trns_any_transparent = true;
                        }
                        unfiltered[destination] = if color_type == 3 {
                            sample
                        } else {
                            match bit_depth {
                                1 => sample * 255,
                                2 => sample * 85,
                                4 => sample * 17,
                                _ => sample,
                            }
                        };
                    }
                    _ => return None,
                }
            }
            std::mem::swap(&mut row, &mut previous);
            cursor = end;
        }
    }

    // Separate color and alpha channels
    match color_type {
        0 => {
            // Grayscale (with optional 2-byte tRNS single-color transparency)
            Some(DecodedImage {
                data: unfiltered,
                alpha: trns_alpha.filter(|_| trns_any_transparent),
                width,
                height,
                color_space: "DeviceGray",
                is_jpeg: false,
                invert_cmyk: false,
            })
        }
        2 => {
            // RGB (with optional 6-byte tRNS single-color transparency)
            Some(DecodedImage {
                data: unfiltered,
                alpha: trns_alpha.filter(|_| trns_any_transparent),
                width,
                height,
                color_space: "DeviceRGB",
                is_jpeg: false,
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
                invert_cmyk: false,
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
const MAX_METAFILE_DECOMPRESSED_BYTES: usize = 16 * 1024 * 1024;
const MAX_METAFILE_HEADER_DIM: u32 = 65_536;
const MAX_METAFILE_RECORDS: usize = 262_144;
const MAX_METAFILE_TEXT_CHARS: usize = 4_096;

/// Bounded RFC 1952 gzip decompression for EMZ/WMZ metafile payloads.
fn inflate_gzip_bounded(data: &[u8]) -> Option<Vec<u8>> {
    if data.len() < 18 || data[0] != 0x1f || data[1] != 0x8b || data[2] != 8 {
        return None;
    }
    let flags = data[3];
    let mut offset = 10usize;
    let trailer_start = data.len().checked_sub(8)?;
    if flags & 0x04 != 0 {
        let xlen = usize::from(u16::from_le_bytes(
            data.get(offset..offset.checked_add(2)?)?.try_into().ok()?,
        ));
        offset = offset.checked_add(2)?.checked_add(xlen)?;
    }
    if flags & 0x08 != 0 {
        while *data.get(offset)? != 0 {
            offset = offset.checked_add(1)?;
        }
        offset = offset.checked_add(1)?;
    }
    if flags & 0x10 != 0 {
        while *data.get(offset)? != 0 {
            offset = offset.checked_add(1)?;
        }
        offset = offset.checked_add(1)?;
    }
    if flags & 0x02 != 0 {
        offset = offset.checked_add(2)?;
    }
    if offset > trailer_start {
        return None;
    }
    miniz_oxide::inflate::decompress_to_vec_with_limit(
        &data[offset..trailer_start],
        MAX_METAFILE_DECOMPRESSED_BYTES,
    )
    .ok()
}

fn unwrap_gzip_metafile(data: &[u8]) -> Option<std::borrow::Cow<'_, [u8]>> {
    if data.starts_with(b"\x1f\x8b") {
        Some(std::borrow::Cow::Owned(inflate_gzip_bounded(data)?))
    } else {
        Some(std::borrow::Cow::Borrowed(data))
    }
}

/// Computes bounded output canvas dimensions and uniform raster scale for a
/// metafile. Small metafiles upscale up to 8x toward 1024 px, medium metafiles
/// stay 1:1 within 64 MiB, and valid high-DPI printer-DC metafiles (up to
/// 65,536 px per axis) downscale proportionally into 2048 px.
fn metafile_canvas_size(width_px: u32, height_px: u32) -> Option<(u32, u32, f64)> {
    if width_px == 0
        || height_px == 0
        || width_px > MAX_METAFILE_HEADER_DIM
        || height_px > MAX_METAFILE_HEADER_DIM
    {
        return None;
    }
    let max_dim = width_px.max(height_px);
    if max_dim <= 1024 {
        let scale = (1024 / max_dim).clamp(1, 8);
        let out_w = width_px.checked_mul(scale)?;
        let out_h = height_px.checked_mul(scale)?;
        emf_rgba_bytes(out_w, out_h)?;
        return Some((out_w, out_h, f64::from(scale)));
    }
    if emf_rgba_bytes(width_px, height_px).is_some() {
        return Some((width_px, height_px, 1.0));
    }
    let scale = 2048.0 / f64::from(max_dim);
    let out_w = ((f64::from(width_px) * scale).round() as u32).max(1);
    let out_h = ((f64::from(height_px) * scale).round() as u32).max(1);
    emf_rgba_bytes(out_w, out_h)?;
    Some((out_w, out_h, scale))
}

#[derive(Clone)]
enum EmfDashStyle {
    Solid,
    Dash,
    Dot,
    DashDot,
    DashDotDot,
    Custom(Vec<f32>),
}

#[derive(Clone)]
struct EmfPen {
    color: tiny_skia::Color,
    width: f64,
    geometric: bool,
    style: u32,
    dash: EmfDashStyle,
}
impl EmfPen {
    fn cosmetic(color: tiny_skia::Color) -> Self {
        Self {
            color,
            width: 0.0,
            geometric: false,
            style: 0,
            dash: EmfDashStyle::Solid,
        }
    }
}

#[derive(Clone)]
struct EmfFont {
    height: i32,
    escapement: i32,
    weight: i32,
    italic: bool,
    family: String,
}

impl Default for EmfFont {
    fn default() -> Self {
        Self {
            height: -12,
            escapement: 0,
            weight: 400,
            italic: false,
            family: String::new(),
        }
    }
}

fn finish_metafile_pixmap(pixmap: tiny_skia::Pixmap, drew: bool) -> Option<DecodedImage> {
    if !drew || !pixmap.pixels().iter().any(|pixel| pixel.alpha() != 0) {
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
        invert_cmyk: false,
    })
}

const MAX_EMF_PLUS_METAFILE_DEPTH: usize = 2;
const MAX_EMF_PLUS_PATH_POINTS: usize = 65_536;
const MAX_EMF_PLUS_RECTS_OR_POINTS: usize = 65_536;

fn decode_emf(data: &[u8], fonts: &[oxml_layout::FontData]) -> Option<DecodedImage> {
    decode_emf_inner(data, fonts, 0)
}

fn decode_emf_inner(
    data: &[u8],
    fonts: &[oxml_layout::FontData],
    depth: usize,
) -> Option<DecodedImage> {
    let raw = unwrap_gzip_metafile(data)?;
    let data = raw.as_ref();
    let info = probe(data)?;
    if info.format != ImageFormat::Emf {
        return None;
    }
    let declared = usize::try_from(emf_u32(data, 48)?).ok()?;
    let data = data.get(..declared)?;
    let (out_w, out_h, scale) = metafile_canvas_size(info.width_px, info.height_px)?;
    // Invalid reference-device metrics use an explicit 96 dpi mapping approximation.
    let dpi_calc = |pixels, mm| {
        if pixels > 0 && mm > 0 {
            f64::from(pixels) * 25.4 / f64::from(mm)
        } else {
            96.0
        }
    };
    let dpi = (
        dpi_calc(emf_i32(data, 72)?, emf_i32(data, 80)?),
        dpi_calc(emf_i32(data, 76)?, emf_i32(data, 84)?),
    );
    let bounds = (emf_i32(data, 8)?, emf_i32(data, 12)?);
    let positive_bounds = i64::from(emf_i32(data, 16)?) - i64::from(bounds.0) + 1 > 0
        && i64::from(emf_i32(data, 20)?) - i64::from(bounds.1) + 1 > 0;
    let origin = if positive_bounds {
        (f64::from(bounds.0), f64::from(bounds.1))
    } else {
        (
            f64::from(emf_i32(data, 24)?) * dpi.0 / 2540.0,
            f64::from(emf_i32(data, 28)?) * dpi.1 / 2540.0,
        )
    };
    let mut pixmap = tiny_skia::Pixmap::new(out_w, out_h)?;
    let mut player = EmfPlayer {
        state: EmfState::default(),
        saved: Vec::new(),
        objects: std::collections::HashMap::new(),
        path: None,
        closed_path: None,
        origin,
        scale,
        dpi,
        drew: false,
    };
    let mut emf_plus_stream: Vec<u8> = Vec::new();
    let mut emf_plus_overflow = false;
    let mut offset = usize::try_from(emf_u32(data, 4)?).ok()?;
    let mut records = 0usize;
    while offset + 8 <= data.len() && records < MAX_METAFILE_RECORDS {
        records += 1;
        let kind = emf_u32(data, offset)?;
        let size = usize::try_from(emf_u32(data, offset + 4)?).ok()?;
        if size < 8 || size % 4 != 0 {
            return None;
        }
        let record = data.get(offset..offset.checked_add(size)?)?;
        if kind == 14 {
            break; // EMR_EOF
        }
        if kind == 70 && !emf_plus_overflow {
            // EMR_COMMENT: dataSize@8, commentIdentifier@12 == b"EMF+"
            if let Some(data_size) = emf_u32(record, 8).and_then(|n| usize::try_from(n).ok())
                && data_size >= 4
                && record.get(12..16) == Some(b"EMF+")
                && let Some(end) = 12usize.checked_add(data_size)
                && let Some(chunk) = record.get(16..end)
            {
                if emf_plus_stream
                    .len()
                    .checked_add(chunk.len())
                    .is_some_and(|total| total <= MAX_METAFILE_DECOMPRESSED_BYTES)
                {
                    emf_plus_stream.extend_from_slice(chunk);
                } else {
                    emf_plus_overflow = true;
                    emf_plus_stream.clear();
                }
            }
        }
        player.play_with_fonts(kind, record, &mut pixmap, fonts);
        offset += size;
    }
    if !player.drew && !emf_plus_stream.is_empty() {
        let mut plus = EmfPlusPlayer::new(origin, scale, dpi, depth);
        plus.play(&emf_plus_stream, &mut pixmap, fonts);
        player.drew = plus.drew;
    }
    finish_metafile_pixmap(pixmap, player.drew)
}

#[derive(Clone)]
struct EmfPlusState {
    world: [f64; 6],
    page_unit: u8,
    page_scale: f64,
}

impl Default for EmfPlusState {
    fn default() -> Self {
        Self {
            world: [1.0, 0.0, 0.0, 1.0, 0.0, 0.0],
            page_unit: 2,
            page_scale: 1.0,
        }
    }
}

#[derive(Clone)]
enum EmfPlusBrush {
    Solid(tiny_skia::Color),
    LinearGradient {
        rect: (f64, f64, f64, f64),
        start: tiny_skia::Color,
        end: tiny_skia::Color,
    },
}

impl EmfPlusBrush {
    fn fallback_color(&self) -> tiny_skia::Color {
        match *self {
            Self::Solid(c) => c,
            Self::LinearGradient { start, .. } => start,
        }
    }
}

#[derive(Clone)]
struct EmfPlusPen {
    width: f64,
    unit: u8,
    color: tiny_skia::Color,
}

#[derive(Clone)]
struct EmfPlusPathData {
    points: Vec<(f64, f64)>,
    types: Vec<u8>,
}

#[derive(Clone)]
struct EmfPlusFont {
    em_size: f64,
    size_unit: u8,
    bold: bool,
    italic: bool,
    family: String,
}

enum EmfPlusObject {
    Brush(EmfPlusBrush),
    Pen(EmfPlusPen),
    Path(EmfPlusPathData),
    Image(tiny_skia::Pixmap),
    Font(EmfPlusFont),
}

struct EmfPlusPendingObject {
    obj_type: u8,
    total_size: usize,
    data: Vec<u8>,
}

struct EmfPlusPlayer {
    state: EmfPlusState,
    saved: Vec<(u32, EmfPlusState)>,
    objects: [Option<EmfPlusObject>; 64],
    pending: [Option<EmfPlusPendingObject>; 64],
    origin: (f64, f64),
    scale: f64,
    logical_dpi: (f64, f64),
    depth: usize,
    drew: bool,
}

impl EmfPlusPlayer {
    fn new(origin: (f64, f64), scale: f64, dpi: (f64, f64), depth: usize) -> Self {
        Self {
            state: EmfPlusState::default(),
            saved: Vec::new(),
            objects: std::array::from_fn(|_| None),
            pending: std::array::from_fn(|_| None),
            origin,
            scale,
            logical_dpi: dpi,
            depth,
            drew: false,
        }
    }

    fn unit_to_device(&self, unit: u8) -> (f64, f64) {
        match unit {
            3 => (self.logical_dpi.0 / 72.0, self.logical_dpi.1 / 72.0), // Point
            4 => self.logical_dpi,                                       // Inch
            5 => (self.logical_dpi.0 / 300.0, self.logical_dpi.1 / 300.0), // Document
            6 => (self.logical_dpi.0 / 25.4, self.logical_dpi.1 / 25.4), // Millimeter
            _ => (1.0, 1.0),                                             // World / Display / Pixel
        }
    }

    fn scale_src_rect(&self, rect: (f64, f64, f64, f64), src_unit: u8) -> (f64, f64, f64, f64) {
        if matches!(src_unit, 3..=6) {
            let (ux, uy) = self.unit_to_device(src_unit);
            (rect.0 * ux, rect.1 * uy, rect.2 * ux, rect.3 * uy)
        } else {
            rect
        }
    }

    fn map_point(&self, (x, y): (f64, f64)) -> (f32, f32) {
        let [m11, m12, m21, m22, dx, dy] = self.state.world;
        let wx = m11 * x + m21 * y + dx;
        let wy = m12 * x + m22 * y + dy;
        let (ux, uy) = self.unit_to_device(self.state.page_unit);
        let dev_x = wx * self.state.page_scale * ux;
        let dev_y = wy * self.state.page_scale * uy;
        (
            ((dev_x - self.origin.0) * self.scale) as f32,
            ((dev_y - self.origin.1) * self.scale) as f32,
        )
    }

    fn length_scale(&self) -> f64 {
        let z = self.map_point((0.0, 0.0));
        let x = self.map_point((1.0, 0.0));
        let y = self.map_point((0.0, 1.0));
        let dist = |a: (f32, f32), b: (f32, f32)| f64::from((a.0 - b.0).hypot(a.1 - b.1));
        (dist(z, x) + dist(z, y)) / 2.0
    }

    fn play(
        &mut self,
        stream: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) {
        let mut offset = 0usize;
        let mut records = 0usize;
        while offset + 12 <= stream.len() && records < MAX_METAFILE_RECORDS {
            records += 1;
            let Some(rec_type) = emf_u16(stream, offset) else {
                break;
            };
            let Some(flags) = emf_u16(stream, offset + 2) else {
                break;
            };
            let Some(rec_size) = emf_u32(stream, offset + 4).and_then(|v| usize::try_from(v).ok())
            else {
                break;
            };
            let Some(data_size) = emf_u32(stream, offset + 8).and_then(|v| usize::try_from(v).ok())
            else {
                break;
            };
            if rec_size < 12 || rec_size % 4 != 0 || data_size > rec_size - 12 {
                break;
            }
            let Some(rec_end) = offset.checked_add(rec_size) else {
                break;
            };
            if rec_end > stream.len() {
                break;
            }
            let payload = &stream[offset + 12..offset + 12 + data_size];
            if rec_type == 0x4002 {
                break; // EmfPlusEndOfFile
            }
            let _ = self.play_record(rec_type, flags, payload, pixmap, fonts);
            offset = rec_end;
        }
    }

    fn play_record(
        &mut self,
        rec_type: u16,
        flags: u16,
        payload: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) -> Option<()> {
        match rec_type {
            0x4001 => {
                // EmfPlusHeader: version@0, flags@4, logicalDpiX@8, logicalDpiY@12
                if payload.len() >= 16 {
                    let dx = emf_u32(payload, 8)?;
                    let dy = emf_u32(payload, 12)?;
                    if dx > 0 && dy > 0 && dx <= 10_000 && dy <= 10_000 {
                        self.logical_dpi = (f64::from(dx), f64::from(dy));
                    }
                }
            }
            0x4008 => self.play_object(flags, payload, fonts)?,
            0x4009 => {
                let color = emf_plus_argb(emf_u32(payload, 0)?);
                pixmap.fill(color);
                self.drew = true;
            }
            0x400A => {
                // FillRects
                let brush = self.resolve_brush(flags, emf_u32(payload, 0)?)?;
                let count = usize::try_from(emf_u32(payload, 4)?).ok()?;
                let rects = emf_plus_rects(payload, 8, count, flags & 0x4000 != 0)?;
                for rect in rects {
                    if let Some(path) = self.rect_path(rect) {
                        self.fill_path(&path, &brush, pixmap);
                    }
                }
            }
            0x400B => {
                // DrawRects
                let pen = self.resolve_pen((flags & 0xFF) as usize)?;
                let count = usize::try_from(emf_u32(payload, 0)?).ok()?;
                let rects = emf_plus_rects(payload, 4, count, flags & 0x4000 != 0)?;
                for rect in rects {
                    if let Some(path) = self.rect_path(rect) {
                        self.stroke_path(&path, &pen, pixmap);
                    }
                }
            }
            0x400C => {
                // FillPolygon
                if flags & 0x0800 != 0 {
                    return None; // EmfPlusPointR relative points not decoded
                }
                let brush = self.resolve_brush(flags, emf_u32(payload, 0)?)?;
                let count = usize::try_from(emf_u32(payload, 4)?).ok()?;
                let pts = emf_plus_points(payload, 8, count, flags & 0x4000 != 0)?;
                if let Some(path) = self.polyline_path(&pts, true) {
                    self.fill_path(&path, &brush, pixmap);
                }
            }
            0x400D => {
                // DrawLines
                if flags & 0x0800 != 0 {
                    return None; // EmfPlusPointR relative points not decoded
                }
                let pen = self.resolve_pen((flags & 0xFF) as usize)?;
                let count = usize::try_from(emf_u32(payload, 0)?).ok()?;
                let pts = emf_plus_points(payload, 4, count, flags & 0x4000 != 0)?;
                if let Some(path) = self.polyline_path(&pts, flags & 0x2000 != 0) {
                    self.stroke_path(&path, &pen, pixmap);
                }
            }
            0x400E => {
                // FillEllipse
                let brush = self.resolve_brush(flags, emf_u32(payload, 0)?)?;
                let rect = emf_plus_rect(payload, 4, flags & 0x4000 != 0)?;
                if let Some(path) = self.ellipse_path(rect) {
                    self.fill_path(&path, &brush, pixmap);
                }
            }
            0x400F => {
                // DrawEllipse
                let pen = self.resolve_pen((flags & 0xFF) as usize)?;
                let rect = emf_plus_rect(payload, 0, flags & 0x4000 != 0)?;
                if let Some(path) = self.ellipse_path(rect) {
                    self.stroke_path(&path, &pen, pixmap);
                }
            }
            0x4014 => {
                // FillPath
                let path_id = (flags & 0xFF) as usize;
                let brush = self.resolve_brush(flags, emf_u32(payload, 0)?)?;
                let path_data = match self.objects.get(path_id).and_then(Option::as_ref) {
                    Some(EmfPlusObject::Path(p)) => p.clone(),
                    _ => return None,
                };
                if let Some(path) = self.build_path(&path_data) {
                    self.fill_path(&path, &brush, pixmap);
                }
            }
            0x4015 => {
                // DrawPath
                let path_id = (flags & 0xFF) as usize;
                let pen_id = (emf_u32(payload, 0)? & 0xFF) as usize;
                let pen = self.resolve_pen(pen_id)?;
                let path_data = match self.objects.get(path_id).and_then(Option::as_ref) {
                    Some(EmfPlusObject::Path(p)) => p.clone(),
                    _ => return None,
                };
                if let Some(path) = self.build_path(&path_data) {
                    self.stroke_path(&path, &pen, pixmap);
                }
            }
            0x401A => {
                // DrawImage: img_attr_id@0, src_unit@4, src_rect@8..24, dst_rect@24..
                let img_id = (flags & 0xFF) as usize;
                let src_unit = (emf_u32(payload, 4)? & 0xFF) as u8;
                let src_rect = self.scale_src_rect(emf_plus_rect(payload, 8, false)?, src_unit);
                let dst_rect = emf_plus_rect(payload, 24, flags & 0x4000 != 0)?;
                let (x, y, w, h) = dst_rect;
                let tl = self.map_point((x, y));
                let tr = self.map_point((x + w, y));
                let bl = self.map_point((x, y + h));
                self.draw_image_parallelogram(img_id, src_rect, (tl, tr, bl), pixmap)?;
            }
            0x401B => {
                // DrawImagePoints: img_attr_id@0, src_unit@4, src_rect@8..24, count@24, 3 pts@28..
                if flags & 0x0800 != 0 {
                    return None; // EmfPlusPointR relative points not decoded
                }
                let img_id = (flags & 0xFF) as usize;
                let src_unit = (emf_u32(payload, 4)? & 0xFF) as u8;
                let src_rect = self.scale_src_rect(emf_plus_rect(payload, 8, false)?, src_unit);
                let count = usize::try_from(emf_u32(payload, 24)?).ok()?;
                if count != 3 {
                    return None;
                }
                let pts = emf_plus_points(payload, 28, 3, flags & 0x4000 != 0)?;
                let tl = self.map_point(pts[0]);
                let tr = self.map_point(pts[1]);
                let bl = self.map_point(pts[2]);
                self.draw_image_parallelogram(img_id, src_rect, (tl, tr, bl), pixmap)?;
            }
            0x401C => {
                // DrawString: brush_id_or_color@0, format_id@4, length@8, layout_rect@12..28, utf16@28..
                let font_id = (flags & 0xFF) as usize;
                let brush = self.resolve_brush(flags, emf_u32(payload, 0)?)?;
                let len = usize::try_from(emf_u32(payload, 8)?).ok()?;
                if len == 0 || len > MAX_METAFILE_TEXT_CHARS {
                    return None;
                }
                let rect = emf_plus_rect(payload, 12, false)?;
                let text = emf_plus_utf16(payload, 28, len)?;
                let font = match self.objects.get(font_id).and_then(Option::as_ref) {
                    Some(EmfPlusObject::Font(f)) => f.clone(),
                    _ => return None,
                };
                self.draw_string(&font, brush.fallback_color(), rect, &text, pixmap, fonts);
            }
            0x4025 => {
                // Save
                let stack_index = emf_u32(payload, 0)?;
                if self.saved.len() < MAX_EMF_SAVEDC_DEPTH {
                    self.saved.push((stack_index, self.state.clone()));
                }
            }
            0x4026 => {
                // Restore
                let stack_index = emf_u32(payload, 0)?;
                if let Some(pos) = self.saved.iter().rposition(|(id, _)| *id == stack_index) {
                    let (_, restored) = self.saved.remove(pos);
                    self.saved.truncate(pos);
                    self.state = restored;
                }
            }
            0x402A => {
                // SetWorldTransform
                let m = emf_plus_matrix(payload, 0)?;
                self.state.world = m;
            }
            0x402B => {
                // ResetWorldTransform
                self.state.world = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];
            }
            0x402C => {
                // MultiplyWorldTransform
                let m = emf_plus_matrix(payload, 0)?;
                self.apply_world_multiply(m, flags & 0x2000 != 0);
            }
            0x402D => {
                // TranslateWorldTransform
                let dx = emf_plus_f32(payload, 0)?;
                let dy = emf_plus_f32(payload, 4)?;
                self.apply_world_multiply([1.0, 0.0, 0.0, 1.0, dx, dy], flags & 0x2000 != 0);
            }
            0x402E => {
                // ScaleWorldTransform
                let sx = emf_plus_f32(payload, 0)?;
                let sy = emf_plus_f32(payload, 4)?;
                self.apply_world_multiply([sx, 0.0, 0.0, sy, 0.0, 0.0], flags & 0x2000 != 0);
            }
            0x402F => {
                // RotateWorldTransform
                let angle_deg = emf_plus_f32(payload, 0)?;
                let (s, c) = angle_deg.to_radians().sin_cos();
                self.apply_world_multiply([c, s, -s, c, 0.0, 0.0], flags & 0x2000 != 0);
            }
            0x4030 => {
                // SetPageTransform
                let page_scale = emf_plus_f32(payload, 0)?;
                if page_scale > 0.0 {
                    self.state.page_unit = (flags & 0xFF) as u8;
                    self.state.page_scale = page_scale;
                }
            }
            _ => {}
        }
        Some(())
    }

    fn apply_world_multiply(&mut self, m: [f64; 6], append: bool) {
        self.state.world = if append {
            emf_plus_mat_mul(self.state.world, m)
        } else {
            emf_plus_mat_mul(m, self.state.world)
        };
    }

    fn play_object(
        &mut self,
        flags: u16,
        payload: &[u8],
        fonts: &[oxml_layout::FontData],
    ) -> Option<()> {
        let obj_id = (flags & 0xFF) as usize;
        if obj_id >= 64 {
            return None;
        }
        let obj_type = ((flags >> 8) & 0x7F) as u8;
        let is_cont = flags & 0x8000 != 0;
        if is_cont {
            let matching_pending = self.pending[obj_id]
                .as_ref()
                .is_some_and(|p| p.obj_type == obj_type);
            if !matching_pending {
                let total_size = usize::try_from(emf_u32(payload, 0)?).ok()?;
                if total_size == 0 || total_size > MAX_METAFILE_DECOMPRESSED_BYTES {
                    self.pending[obj_id] = None;
                    return None;
                }
                let mut data = Vec::with_capacity(total_size.min(65_536));
                let first_chunk = payload.get(4..)?;
                let take = first_chunk.len().min(total_size);
                data.extend_from_slice(&first_chunk[..take]);
                if data.len() >= total_size {
                    self.pending[obj_id] = None;
                    self.decode_and_store_object(obj_id, obj_type, &data[..total_size], fonts);
                } else {
                    self.pending[obj_id] = Some(EmfPlusPendingObject {
                        obj_type,
                        total_size,
                        data,
                    });
                }
            } else if let Some(pending) = self.pending[obj_id].as_mut() {
                // Every EmfPlusObject record with continuation bit 0x8000 set
                // carries the 4-byte TotalObjectSize prefix per [MS-EMFPLUS] 2.3.5.1.
                let chunk_total = usize::try_from(emf_u32(payload, 0)?).ok()?;
                if chunk_total != pending.total_size {
                    self.pending[obj_id] = None;
                    return None;
                }
                let chunk = payload.get(4..)?;
                let remaining = pending.total_size.saturating_sub(pending.data.len());
                let take = chunk.len().min(remaining);
                pending.data.extend_from_slice(&chunk[..take]);
                if pending.data.len() >= pending.total_size {
                    let finished = self.pending[obj_id].take()?;
                    self.decode_and_store_object(
                        obj_id,
                        finished.obj_type,
                        &finished.data[..finished.total_size],
                        fonts,
                    );
                }
            }
            return Some(());
        }

        if let Some(mut pending) = self.pending[obj_id].take()
            && pending.obj_type == obj_type
        {
            let remaining = pending.total_size.saturating_sub(pending.data.len());
            let take = payload.len().min(remaining);
            pending.data.extend_from_slice(&payload[..take]);
            if pending.data.len() >= pending.total_size {
                self.decode_and_store_object(
                    obj_id,
                    obj_type,
                    &pending.data[..pending.total_size],
                    fonts,
                );
            }
            return Some(());
        }

        self.decode_and_store_object(obj_id, obj_type, payload, fonts);
        Some(())
    }

    fn decode_and_store_object(
        &mut self,
        obj_id: usize,
        obj_type: u8,
        data: &[u8],
        fonts: &[oxml_layout::FontData],
    ) {
        let parsed = match obj_type {
            0x01 => parse_emf_plus_brush(data).map(EmfPlusObject::Brush),
            0x02 => parse_emf_plus_pen(data).map(EmfPlusObject::Pen),
            0x03 => parse_emf_plus_path(data).map(EmfPlusObject::Path),
            0x05 => parse_emf_plus_image(data, fonts, self.depth).map(EmfPlusObject::Image),
            0x06 => parse_emf_plus_font(data).map(EmfPlusObject::Font),
            _ => None,
        };
        self.objects[obj_id] = parsed;
    }

    fn resolve_brush(&self, flags: u16, brush_or_color: u32) -> Option<EmfPlusBrush> {
        if flags & 0x8000 != 0 {
            Some(EmfPlusBrush::Solid(emf_plus_argb(brush_or_color)))
        } else {
            let id = (brush_or_color & 0xFF) as usize;
            match self.objects.get(id).and_then(Option::as_ref) {
                Some(EmfPlusObject::Brush(b)) => Some(b.clone()),
                _ => None,
            }
        }
    }

    fn resolve_pen(&self, pen_id: usize) -> Option<EmfPlusPen> {
        match self.objects.get(pen_id).and_then(Option::as_ref) {
            Some(EmfPlusObject::Pen(p)) => Some(p.clone()),
            _ => None,
        }
    }

    fn rect_path(&self, (x, y, w, h): (f64, f64, f64, f64)) -> Option<tiny_skia::Path> {
        if w == 0.0 || h == 0.0 {
            return None;
        }
        let corners = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)];
        self.polyline_path(&corners, true)
    }

    fn polyline_path(&self, pts: &[(f64, f64)], closed: bool) -> Option<tiny_skia::Path> {
        if pts.len() < 2 {
            return None;
        }
        let mut pb = tiny_skia::PathBuilder::new();
        let (x0, y0) = self.map_point(pts[0]);
        pb.move_to(x0, y0);
        for &pt in &pts[1..] {
            let (x, y) = self.map_point(pt);
            pb.line_to(x, y);
        }
        if closed {
            pb.close();
        }
        pb.finish()
    }

    fn ellipse_path(&self, (x, y, w, h): (f64, f64, f64, f64)) -> Option<tiny_skia::Path> {
        if w == 0.0 || h == 0.0 {
            return None;
        }
        let cx = x + w * 0.5;
        let cy = y + h * 0.5;
        let rx = w * 0.5;
        let ry = h * 0.5;
        const K: f64 = 0.552_284_749_830_793_6;
        let mut pb = tiny_skia::PathBuilder::new();
        let p = |px, py| self.map_point((px, py));
        let (sx, sy) = p(cx + rx, cy);
        pb.move_to(sx, sy);
        let segs = [
            (
                (cx + rx, cy + ry * K),
                (cx + rx * K, cy + ry),
                (cx, cy + ry),
            ),
            (
                (cx - rx * K, cy + ry),
                (cx - rx, cy + ry * K),
                (cx - rx, cy),
            ),
            (
                (cx - rx, cy - ry * K),
                (cx - rx * K, cy - ry),
                (cx, cy - ry),
            ),
            (
                (cx + rx * K, cy - ry),
                (cx + rx, cy - ry * K),
                (cx + rx, cy),
            ),
        ];
        for (c1, c2, end) in segs {
            let (a, b) = p(c1.0, c1.1);
            let (c, d) = p(c2.0, c2.1);
            let (e, f) = p(end.0, end.1);
            pb.cubic_to(a, b, c, d, e, f);
        }
        pb.close();
        pb.finish()
    }

    fn build_path(&self, data: &EmfPlusPathData) -> Option<tiny_skia::Path> {
        if data.points.is_empty() || data.points.len() != data.types.len() {
            return None;
        }
        let mut pb = tiny_skia::PathBuilder::new();
        let mut i = 0usize;
        while i < data.points.len() {
            let ty = data.types[i];
            let kind = ty & 0x0F;
            let close = ty & 0x80 != 0;
            match kind {
                0 => {
                    let (x, y) = self.map_point(data.points[i]);
                    pb.move_to(x, y);
                    i += 1;
                }
                1 => {
                    let (x, y) = self.map_point(data.points[i]);
                    if pb.last_point().is_none() {
                        pb.move_to(x, y);
                    } else {
                        pb.line_to(x, y);
                    }
                    if close {
                        pb.close();
                    }
                    i += 1;
                }
                3 if i + 2 < data.points.len() => {
                    let (x1, y1) = self.map_point(data.points[i]);
                    let (x2, y2) = self.map_point(data.points[i + 1]);
                    let (x3, y3) = self.map_point(data.points[i + 2]);
                    if pb.last_point().is_none() {
                        pb.move_to(x1, y1);
                    }
                    pb.cubic_to(x1, y1, x2, y2, x3, y3);
                    if data.types[i + 2] & 0x80 != 0 {
                        pb.close();
                    }
                    i += 3;
                }
                _ => {
                    i += 1;
                }
            }
        }
        pb.finish()
    }

    fn fill_path(
        &mut self,
        path: &tiny_skia::Path,
        brush: &EmfPlusBrush,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        let mut paint = tiny_skia::Paint {
            anti_alias: true,
            ..Default::default()
        };
        match *brush {
            EmfPlusBrush::Solid(color) => {
                if color.alpha() == 0.0 {
                    return;
                }
                paint.set_color(color);
            }
            EmfPlusBrush::LinearGradient { rect, start, end } => {
                let p0 = self.map_point((rect.0, rect.1));
                let p1 = self.map_point((rect.0 + rect.2, rect.1 + rect.3));
                if let Some(shader) = tiny_skia::LinearGradient::new(
                    tiny_skia::Point::from_xy(p0.0, p0.1),
                    tiny_skia::Point::from_xy(p1.0, p1.1),
                    vec![
                        tiny_skia::GradientStop::new(0.0, start),
                        tiny_skia::GradientStop::new(1.0, end),
                    ],
                    tiny_skia::SpreadMode::Pad,
                    tiny_skia::Transform::identity(),
                ) {
                    paint.shader = shader;
                } else {
                    paint.set_color(start);
                }
            }
        }
        pixmap.fill_path(
            path,
            &paint,
            tiny_skia::FillRule::EvenOdd,
            tiny_skia::Transform::identity(),
            None,
        );
        self.drew = true;
    }

    fn stroke_path(
        &mut self,
        path: &tiny_skia::Path,
        pen: &EmfPlusPen,
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        if pen.color.alpha() == 0.0 {
            return;
        }
        let mut paint = tiny_skia::Paint {
            anti_alias: true,
            ..Default::default()
        };
        paint.set_color(pen.color);
        let width_px = if pen.width <= 0.0 {
            1.0
        } else if pen.unit == 0 {
            (pen.width * self.length_scale()).max(1.0)
        } else {
            let (ux, uy) = self.unit_to_device(pen.unit);
            (pen.width * ((ux + uy) * 0.5) * self.scale).max(1.0)
        };
        let stroke = tiny_skia::Stroke {
            width: width_px.min(512.0) as f32,
            ..Default::default()
        };
        pixmap.stroke_path(
            path,
            &paint,
            &stroke,
            tiny_skia::Transform::identity(),
            None,
        );
        self.drew = true;
    }

    fn draw_image_parallelogram(
        &mut self,
        img_id: usize,
        src_rect: (f64, f64, f64, f64),
        dst: ((f32, f32), (f32, f32), (f32, f32)),
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let Some(EmfPlusObject::Image(src_pm)) = self.objects.get(img_id).and_then(Option::as_ref)
        else {
            return None;
        };
        let (sx, sy, sw, sh) = src_rect;
        if sw.abs() < 1e-6 || sh.abs() < 1e-6 {
            return None;
        }
        let (tl, tr, bl) = dst;
        // Map source (sx, sy) -> tl, (sx + sw, sy) -> tr, (sx, sy + sh) -> bl.
        let a = ((tr.0 - tl.0) as f64 / sw) as f32;
        let b = ((tr.1 - tl.1) as f64 / sw) as f32;
        let c = ((bl.0 - tl.0) as f64 / sh) as f32;
        let d = ((bl.1 - tl.1) as f64 / sh) as f32;
        let tx = tl.0 - a * (sx as f32) - c * (sy as f32);
        let ty = tl.1 - b * (sx as f32) - d * (sy as f32);
        let transform = tiny_skia::Transform::from_row(a, b, c, d, tx, ty);
        if !a.is_finite()
            || !b.is_finite()
            || !c.is_finite()
            || !d.is_finite()
            || !tx.is_finite()
            || !ty.is_finite()
        {
            return None;
        }
        // Clip destination to the exact parallelogram so source sub-rects stay bounded.
        let mut clip_pb = tiny_skia::PathBuilder::new();
        let br = (tr.0 + bl.0 - tl.0, tr.1 + bl.1 - tl.1);
        clip_pb.move_to(tl.0, tl.1);
        clip_pb.line_to(tr.0, tr.1);
        clip_pb.line_to(br.0, br.1);
        clip_pb.line_to(bl.0, bl.1);
        clip_pb.close();
        let clip_path = clip_pb.finish()?;
        let mut mask = tiny_skia::Mask::new(pixmap.width(), pixmap.height())?;
        mask.fill_path(
            &clip_path,
            tiny_skia::FillRule::Winding,
            true,
            tiny_skia::Transform::identity(),
        );
        pixmap.draw_pixmap(
            0,
            0,
            src_pm.as_ref(),
            &tiny_skia::PixmapPaint {
                quality: tiny_skia::FilterQuality::Bilinear,
                ..Default::default()
            },
            transform,
            Some(&mask),
        );
        self.drew = true;
        Some(())
    }

    fn draw_string(
        &mut self,
        font: &EmfPlusFont,
        color: tiny_skia::Color,
        layout_rect: (f64, f64, f64, f64),
        text: &str,
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) {
        if text.is_empty()
            || fonts.is_empty()
            || color.alpha() == 0.0
            || !font.em_size.is_finite()
            || font.em_size <= 0.0
        {
            return;
        }
        let family_lower = font.family.to_ascii_lowercase();
        let chosen = fonts
            .iter()
            .find(|f| {
                !family_lower.is_empty()
                    && f.family.to_ascii_lowercase() == family_lower
                    && f.bold == font.bold
                    && f.italic == font.italic
            })
            .or_else(|| {
                fonts.iter().find(|f| {
                    !family_lower.is_empty() && f.family.to_ascii_lowercase() == family_lower
                })
            })
            .or_else(|| fonts.iter().find(|f| !f.bold && !f.italic))
            .or_else(|| fonts.first());
        let Some(font_data) = chosen else {
            return;
        };
        let Ok(face) = ttf_parser::Face::parse(&font_data.data, font_data.face_index) else {
            return;
        };
        let upem = f64::from(face.units_per_em());
        if upem <= 0.0 {
            return;
        }
        let px_size = if font.size_unit == 0 {
            font.em_size * self.length_scale()
        } else {
            let (ux, uy) = self.unit_to_device(font.size_unit);
            font.em_size * ((ux + uy) * 0.5) * self.scale
        }
        .clamp(1.0, 2048.0);
        let glyph_scale = (px_size / upem) as f32;
        let ascender = f64::from(face.ascender()) / upem * px_size;
        let (rx, ry) = self.map_point((layout_rect.0, layout_rect.1));
        let mut pen_x = 0.0f64;
        let mut paint = tiny_skia::Paint {
            anti_alias: true,
            ..Default::default()
        };
        paint.set_color(color);
        for ch in text.chars() {
            if let Some(gid) = face.glyph_index(ch) {
                let mut builder = MetafileGlyphBuilder(tiny_skia::PathBuilder::new());
                if face.outline_glyph(gid, &mut builder).is_some()
                    && let Some(path) = builder.0.finish()
                {
                    let transform = tiny_skia::Transform::from_scale(glyph_scale, -glyph_scale)
                        .post_translate(rx + pen_x as f32, ry + ascender as f32);
                    pixmap.fill_path(&path, &paint, tiny_skia::FillRule::Winding, transform, None);
                    self.drew = true;
                }
                pen_x += f64::from(face.glyph_hor_advance(gid).unwrap_or(0)) / upem * px_size;
            } else {
                pen_x += px_size * 0.5;
            }
        }
    }
}

fn emf_plus_argb(argb: u32) -> tiny_skia::Color {
    tiny_skia::Color::from_rgba8(
        ((argb >> 16) & 0xFF) as u8,
        ((argb >> 8) & 0xFF) as u8,
        (argb & 0xFF) as u8,
        ((argb >> 24) & 0xFF) as u8,
    )
}

fn emf_plus_f32(data: &[u8], offset: usize) -> Option<f64> {
    let bytes: [u8; 4] = data.get(offset..offset.checked_add(4)?)?.try_into().ok()?;
    let val = f64::from(f32::from_le_bytes(bytes));
    val.is_finite().then_some(val)
}

fn emf_plus_matrix(data: &[u8], offset: usize) -> Option<[f64; 6]> {
    Some([
        emf_plus_f32(data, offset)?,
        emf_plus_f32(data, offset + 4)?,
        emf_plus_f32(data, offset + 8)?,
        emf_plus_f32(data, offset + 12)?,
        emf_plus_f32(data, offset + 16)?,
        emf_plus_f32(data, offset + 20)?,
    ])
}

fn emf_plus_mat_mul(a: [f64; 6], b: [f64; 6]) -> [f64; 6] {
    [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]
}

fn emf_plus_rect(data: &[u8], offset: usize, compact: bool) -> Option<(f64, f64, f64, f64)> {
    if compact {
        Some((
            f64::from(emf_i16(data, offset)?),
            f64::from(emf_i16(data, offset + 2)?),
            f64::from(emf_i16(data, offset + 4)?),
            f64::from(emf_i16(data, offset + 6)?),
        ))
    } else {
        Some((
            emf_plus_f32(data, offset)?,
            emf_plus_f32(data, offset + 4)?,
            emf_plus_f32(data, offset + 8)?,
            emf_plus_f32(data, offset + 12)?,
        ))
    }
}

fn emf_plus_rects(
    data: &[u8],
    offset: usize,
    count: usize,
    compact: bool,
) -> Option<Vec<(f64, f64, f64, f64)>> {
    if count > MAX_EMF_PLUS_RECTS_OR_POINTS {
        return None;
    }
    let step = if compact { 8usize } else { 16usize };
    let end = offset.checked_add(count.checked_mul(step)?)?;
    if end > data.len() {
        return None;
    }
    let mut out = Vec::with_capacity(count);
    for i in 0..count {
        out.push(emf_plus_rect(data, offset + i * step, compact)?);
    }
    Some(out)
}

fn emf_plus_points(
    data: &[u8],
    offset: usize,
    count: usize,
    compact: bool,
) -> Option<Vec<(f64, f64)>> {
    if count > MAX_EMF_PLUS_RECTS_OR_POINTS {
        return None;
    }
    let step = if compact { 4usize } else { 8usize };
    let end = offset.checked_add(count.checked_mul(step)?)?;
    if end > data.len() {
        return None;
    }
    let mut out = Vec::with_capacity(count);
    for i in 0..count {
        let base = offset + i * step;
        if compact {
            out.push((
                f64::from(emf_i16(data, base)?),
                f64::from(emf_i16(data, base + 2)?),
            ));
        } else {
            out.push((emf_plus_f32(data, base)?, emf_plus_f32(data, base + 4)?));
        }
    }
    Some(out)
}

fn emf_plus_utf16(data: &[u8], offset: usize, len: usize) -> Option<String> {
    let end = offset.checked_add(len.checked_mul(2)?)?;
    if end > data.len() {
        return None;
    }
    let units: Vec<u16> = (0..len)
        .filter_map(|i| emf_u16(data, offset + i * 2))
        .take_while(|&u| u != 0)
        .collect();
    Some(String::from_utf16_lossy(&units))
}

fn parse_emf_plus_brush(data: &[u8]) -> Option<EmfPlusBrush> {
    let brush_type = emf_u32(data, 4)?;
    match brush_type {
        0 => Some(EmfPlusBrush::Solid(emf_plus_argb(emf_u32(data, 8)?))),
        1 => Some(EmfPlusBrush::Solid(emf_plus_argb(emf_u32(data, 12)?))),
        4 => {
            let rect = emf_plus_rect(data, 16, false)?;
            let start = emf_plus_argb(emf_u32(data, 32)?);
            let end = emf_plus_argb(emf_u32(data, 36)?);
            Some(EmfPlusBrush::LinearGradient { rect, start, end })
        }
        _ => None,
    }
}

fn parse_emf_plus_pen(data: &[u8]) -> Option<EmfPlusPen> {
    let pen_flags = emf_u32(data, 8)?;
    let unit = (emf_u32(data, 12)? & 0xFF) as u8;
    let width = emf_plus_f32(data, 16)?;
    let mut off = 20usize;
    if pen_flags & 0x0001 != 0 {
        off = off.checked_add(24)?;
    }
    for bit in [0x0002u32, 0x0004, 0x0008, 0x0010, 0x0020, 0x0040, 0x0080] {
        if pen_flags & bit != 0 {
            off = off.checked_add(4)?;
        }
    }
    if pen_flags & 0x0100 != 0 {
        let count = usize::try_from(emf_u32(data, off)?).ok()?;
        off = off.checked_add(4)?.checked_add(count.checked_mul(4)?)?;
    }
    if pen_flags & 0x0200 != 0 {
        off = off.checked_add(4)?;
    }
    if pen_flags & 0x0400 != 0 {
        let count = usize::try_from(emf_u32(data, off)?).ok()?;
        off = off.checked_add(4)?.checked_add(count.checked_mul(4)?)?;
    }
    for bit in [0x0800u32, 0x1000] {
        if pen_flags & bit != 0 {
            let sz = usize::try_from(emf_u32(data, off)?).ok()?;
            off = off.checked_add(4)?.checked_add(sz)?;
        }
    }
    let brush = parse_emf_plus_brush(data.get(off..)?)?;
    Some(EmfPlusPen {
        width,
        unit,
        color: brush.fallback_color(),
    })
}

fn parse_emf_plus_path(data: &[u8]) -> Option<EmfPlusPathData> {
    let count = usize::try_from(emf_u32(data, 4)?).ok()?;
    let path_flags = emf_u32(data, 8)?;
    if count == 0 || count > MAX_EMF_PLUS_PATH_POINTS {
        return None;
    }
    if path_flags & 0x0800 != 0 {
        // Relative point encoding (EmfPlusPointR) is not decoded; skip cleanly.
        return None;
    }
    let compact = path_flags & 0x4000 != 0;
    let points = emf_plus_points(data, 12, count, compact)?;
    let step = if compact { 4usize } else { 8usize };
    let types_off = 12usize.checked_add(count.checked_mul(step)?)?;
    let types = if path_flags & 0x1000 != 0 {
        // RLE-compressed path point types.
        let mut expanded = Vec::with_capacity(count);
        let mut cursor = types_off;
        while expanded.len() < count && cursor + 2 <= data.len() {
            let run_byte = data[cursor];
            let ptype = data[cursor + 1];
            cursor += 2;
            let run_len = usize::from(run_byte & 0x3F);
            if run_len == 0 {
                break;
            }
            let take = run_len.min(count - expanded.len());
            expanded.extend(std::iter::repeat_n(ptype, take));
        }
        if expanded.len() != count {
            return None;
        }
        expanded
    } else {
        data.get(types_off..types_off.checked_add(count)?)?.to_vec()
    };
    Some(EmfPlusPathData { points, types })
}

fn parse_emf_plus_image(
    data: &[u8],
    fonts: &[oxml_layout::FontData],
    depth: usize,
) -> Option<tiny_skia::Pixmap> {
    let img_type = emf_u32(data, 4)?;
    match img_type {
        1 => {
            // Bitmap: w@8, h@12, stride@16, pixfmt@20, btype@24, data@28..
            let width = u32::try_from(emf_i32(data, 8)?).ok()?;
            let height = u32::try_from(emf_i32(data, 12)?).ok()?;
            let stride = emf_i32(data, 16)?;
            let pixfmt = emf_u32(data, 20)?;
            let btype = emf_u32(data, 24)?;
            let body = data.get(28..)?;
            if btype == 1 {
                // Only raster routes are allowed for BitmapDataTypeCompressed;
                // refuse nested metafiles here so depth cannot reset to 0.
                let route = image_decode_route(body, "");
                if matches!(
                    route,
                    ImageDecodeRoute::Emf | ImageDecodeRoute::Wmf | ImageDecodeRoute::GzipMetafile
                ) {
                    return None;
                }
                let decoded = decode_selected_image_with_fonts(body, route, fonts)?;
                return decoded_image_to_pixmap(decoded);
            }
            if btype != 0 || width == 0 || height == 0 {
                return None;
            }
            let pixels = usize::try_from(width)
                .ok()?
                .checked_mul(usize::try_from(height).ok()?)?;
            if pixels > MAX_RASTER_PIXELS {
                return None;
            }
            let bpp: usize = match pixfmt {
                0x0026_200A | 0x000E_200B | 0x0002_2009 => 4,
                0x0002_1808 => 3,
                _ => return None,
            };
            let abs_stride = usize::try_from(stride.unsigned_abs()).ok()?;
            let row_bytes = usize::try_from(width).ok()?.checked_mul(bpp)?;
            if abs_stride < row_bytes {
                return None;
            }
            let total_bytes = abs_stride.checked_mul(usize::try_from(height).ok()?)?;
            if total_bytes > body.len() {
                return None;
            }
            let bottom_up = stride < 0;
            let mut pm = tiny_skia::Pixmap::new(width, height)?;
            let w_usize = usize::try_from(width).ok()?;
            let h_usize = usize::try_from(height).ok()?;
            let dst = pm.data_mut();
            for row in 0..h_usize {
                let src_row = if bottom_up { h_usize - 1 - row } else { row };
                let row_slice = &body[src_row * abs_stride..src_row * abs_stride + row_bytes];
                for col in 0..w_usize {
                    let s = col * bpp;
                    let (b, g, r, a) = match pixfmt {
                        0x0026_200A => (
                            row_slice[s],
                            row_slice[s + 1],
                            row_slice[s + 2],
                            row_slice[s + 3],
                        ),
                        0x000E_200B => {
                            // Already premultiplied BGRA; clamp channels to alpha so
                            // tiny_skia's premultiplied invariant (r, g, b <= a) holds.
                            let a = row_slice[s + 3];
                            let out = &mut dst[(row * w_usize + col) * 4..][..4];
                            out[0] = row_slice[s + 2].min(a);
                            out[1] = row_slice[s + 1].min(a);
                            out[2] = row_slice[s].min(a);
                            out[3] = a;
                            continue;
                        }
                        0x0002_2009 | 0x0002_1808 => {
                            (row_slice[s], row_slice[s + 1], row_slice[s + 2], 255)
                        }
                        _ => return None,
                    };
                    let c = tiny_skia::ColorU8::from_rgba(r, g, b, a).premultiply();
                    let out = &mut dst[(row * w_usize + col) * 4..][..4];
                    out[0] = c.red();
                    out[1] = c.green();
                    out[2] = c.blue();
                    out[3] = c.alpha();
                }
            }
            Some(pm)
        }
        2 => {
            // Metafile: mtype@8, msize@12, data@16..
            if depth >= MAX_EMF_PLUS_METAFILE_DEPTH {
                return None;
            }
            let mtype = emf_u32(data, 8)?;
            let msize = usize::try_from(emf_u32(data, 12)?).ok()?;
            let raw = data.get(16..16usize.checked_add(msize)?)?;
            let decoded = match mtype {
                1 | 2 => decode_wmf(raw, fonts)?,
                3..=5 => decode_emf_inner(raw, fonts, depth + 1)?,
                _ => return None,
            };
            decoded_image_to_pixmap(decoded)
        }
        _ => None,
    }
}

fn parse_emf_plus_font(data: &[u8]) -> Option<EmfPlusFont> {
    let em_size = emf_plus_f32(data, 4)?;
    let size_unit = (emf_u32(data, 8)? & 0xFF) as u8;
    let style = emf_u32(data, 12)?;
    let len = usize::try_from(emf_u32(data, 20)?).ok()?;
    if len > 256 {
        return None;
    }
    let family = emf_plus_utf16(data, 24, len)?;
    Some(EmfPlusFont {
        em_size,
        size_unit,
        bold: style & 0x01 != 0,
        italic: style & 0x02 != 0,
        family,
    })
}

fn decode_wmf(data: &[u8], fonts: &[oxml_layout::FontData]) -> Option<DecodedImage> {
    let raw = unwrap_gzip_metafile(data)?;
    let data = raw.as_ref();
    let info = probe(data)?;
    if info.format != ImageFormat::Wmf {
        return None;
    }
    let (out_w, out_h, scale) = metafile_canvas_size(info.width_px, info.height_px)?;
    let mut state = EmfState::default();
    let mut offset;
    if data.starts_with(b"\xd7\xcd\xc6\x9a") {
        let left = f64::from(emf_i16(data, 6)?);
        let top = f64::from(emf_i16(data, 8)?);
        let right = f64::from(emf_i16(data, 10)?);
        let bottom = f64::from(emf_i16(data, 12)?);
        state.map_mode = 8; // MM_ANISOTROPIC
        state.window_origin = (left, top);
        state.window_extent = ((right - left), (bottom - top));
        state.viewport_origin = (0.0, 0.0);
        state.viewport_extent = (f64::from(info.width_px), f64::from(info.height_px));
        if state.window_extent.0 == 0.0 || state.window_extent.1 == 0.0 {
            return None;
        }
        offset = 22 + 18;
    } else {
        state.window_extent = (f64::from(info.width_px), f64::from(info.height_px));
        state.viewport_extent = (f64::from(info.width_px), f64::from(info.height_px));
        offset = 18;
    }
    let mut pixmap = tiny_skia::Pixmap::new(out_w, out_h)?;
    let mut player = EmfPlayer {
        state,
        saved: Vec::new(),
        objects: std::collections::HashMap::new(),
        path: None,
        closed_path: None,
        origin: (0.0, 0.0),
        scale,
        dpi: (96.0, 96.0),
        drew: false,
    };
    let mut wmf_slots: Vec<Option<EmfObject>> = Vec::new();
    let mut records = 0usize;
    while offset + 6 <= data.len() && records < MAX_METAFILE_RECORDS {
        records += 1;
        let size_words = usize::try_from(emf_u32(data, offset)?).ok()?;
        let func = emf_u16(data, offset + 4)?;
        if size_words < 3 {
            return None;
        }
        let size_bytes = size_words.checked_mul(2)?;
        let record = data.get(offset..offset.checked_add(size_bytes)?)?;
        if func == 0x0000 {
            break; // META_EOF
        }
        let _ = wmf_play_record(
            &mut player,
            &mut wmf_slots,
            func,
            record,
            &mut pixmap,
            fonts,
        );
        offset += size_bytes;
    }
    finish_metafile_pixmap(pixmap, player.drew)
}

fn emf_u16(data: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        data.get(offset..offset.checked_add(2)?)?.try_into().ok()?,
    ))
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

fn emf_hatch_colour(value: u32) -> tiny_skia::Color {
    tiny_skia::Color::from_rgba8(
        (value & 0xff) as u8,
        ((value >> 8) & 0xff) as u8,
        ((value >> 16) & 0xff) as u8,
        90,
    )
}

#[derive(Clone)]
enum EmfObject {
    /// A pen colour, logical width and dash style, or the null pen.
    Pen(Option<EmfPen>),
    /// A solid or hatch-tinted brush colour, or the null brush.
    Brush(Option<tiny_skia::Color>),
    /// A logical GDI font.
    Font(EmfFont),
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
    font: EmfFont,
    fill_rule: tiny_skia::FillRule,
    current: (f64, f64),
    clip: Option<tiny_skia::Mask>,
    text_color: tiny_skia::Color,
    bk_color: tiny_skia::Color,
    bk_mode: u32,
    text_align: u32,
    arc_cw: bool,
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
            font: EmfFont::default(),
            fill_rule: tiny_skia::FillRule::EvenOdd,
            current: (0.0, 0.0),
            clip: None,
            text_color: tiny_skia::Color::BLACK,
            bk_color: tiny_skia::Color::WHITE,
            bk_mode: 1,
            text_align: 0,
            arc_cw: false,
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

    fn play_with_fonts(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) {
        let _ = self.play_record_with_fonts(kind, record, pixmap, fonts);
    }

    #[cfg(test)]
    fn play_record(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        self.play_record_with_fonts(kind, record, pixmap, &[])
    }

    fn play_record_with_fonts(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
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
            18 => {
                let mode = emf_u32(record, 8)?;
                if matches!(mode, 1 | 2) {
                    self.state.bk_mode = mode;
                }
            }
            19 => {
                self.state.fill_rule = if emf_u32(record, 8)? == 2 {
                    tiny_skia::FillRule::Winding
                } else {
                    tiny_skia::FillRule::EvenOdd
                }
            }
            22 => self.state.text_align = emf_u32(record, 8)?,
            24 => self.state.text_color = emf_colour(emf_u32(record, 8)?),
            25 => self.state.bk_color = emf_colour(emf_u32(record, 8)?),
            57 => {
                let dir = emf_u32(record, 8)?;
                if matches!(dir, 1 | 2) {
                    self.state.arc_cw = dir == 2;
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
                    self.objects.get(&handle)?.clone()
                };
                match object {
                    EmfObject::Pen(pen) => self.state.pen = pen,
                    EmfObject::Brush(brush) => self.state.brush = brush,
                    EmfObject::Font(font) => self.state.font = font,
                    EmfObject::Other => {}
                }
            }
            38 | 95 => {
                let extended = kind == 95;
                let offset = if extended { 28 } else { 12 };
                let style = emf_u32(record, offset)?;
                let custom_dashes = if extended {
                    let count = usize::try_from(emf_u32(record, 48)?).ok()?;
                    let dash_bytes = record.get(52..52usize.checked_add(count.checked_mul(4)?)?)?;
                    if count > 0 && count <= 64 {
                        let mut arr = Vec::with_capacity(count);
                        for i in 0..count {
                            let val = emf_u32(dash_bytes, i * 4)?;
                            arr.push(val as f32);
                        }
                        Some(arr)
                    } else {
                        None
                    }
                } else {
                    None
                };
                let brush = if extended { emf_u32(record, 36)? } else { 0 };
                let color = emf_colour(emf_u32(record, if extended { 40 } else { 24 })?);
                let width = if extended {
                    f64::from(emf_u32(record, 32)?)
                } else {
                    f64::from(emf_i32(record, 16)?).abs()
                };
                let pen_style = style & 0xf;
                let dash = if brush != 0 || pen_style == 5 {
                    None
                } else {
                    match pen_style {
                        0 | 6 => Some(EmfDashStyle::Solid),
                        1 => Some(EmfDashStyle::Dash),
                        2 => Some(EmfDashStyle::Dot),
                        3 => Some(EmfDashStyle::DashDot),
                        4 => Some(EmfDashStyle::DashDotDot),
                        7 => custom_dashes
                            .filter(|arr| arr.iter().all(|v| *v > 0.0 && v.is_finite()))
                            .map(EmfDashStyle::Custom),
                        _ => None,
                    }
                };
                let pen = dash.map(|dash| EmfPen {
                    color,
                    width,
                    geometric: style & 0x10000 != 0,
                    style,
                    dash,
                });
                self.objects
                    .insert(emf_u32(record, 8)?, EmfObject::Pen(pen));
            }
            39 => {
                let style = emf_u32(record, 12)?;
                let raw_color = emf_u32(record, 16)?;
                let brush = match style {
                    0 => Some(emf_colour(raw_color)),
                    2 => Some(emf_hatch_colour(raw_color)),
                    _ => None,
                };
                self.objects
                    .insert(emf_u32(record, 8)?, EmfObject::Brush(brush));
            }
            40 => {
                self.objects.remove(&emf_u32(record, 8)?);
            }
            82 => {
                let handle = emf_u32(record, 8)?;
                let font = parse_emf_logfontw(record.get(12..)?)?;
                self.objects.insert(handle, EmfObject::Font(font));
            }
            // Monochrome and DIB pattern brushes decode average RGB as a solid fallback
            // when DIB_RGB_COLORS data is present, otherwise reserve the handle slot.
            93 | 94 => {
                let handle = emf_u32(record, 8)?;
                let brush = (record.len() >= 32)
                    .then(|| -> Option<tiny_skia::Color> {
                        let usage = emf_u32(record, 12)?;
                        if usage != 0 {
                            return None;
                        }
                        let off_bmi = usize::try_from(emf_u32(record, 16)?).ok()?;
                        let cb_bmi = usize::try_from(emf_u32(record, 20)?).ok()?;
                        let off_bits = usize::try_from(emf_u32(record, 24)?).ok()?;
                        let cb_bits = usize::try_from(emf_u32(record, 28)?).ok()?;
                        if off_bmi < 32 || off_bits < 32 || cb_bmi < 40 || cb_bits == 0 {
                            return None;
                        }
                        let info = record.get(off_bmi..off_bmi.checked_add(cb_bmi)?)?;
                        let bits = record.get(off_bits..off_bits.checked_add(cb_bits)?)?;
                        let pm = emf_dib_pixmap(info, bits)?;
                        pixmap_average_color(&pm)
                    })
                    .flatten();
                let obj = match brush {
                    Some(color) => EmfObject::Brush(Some(color)),
                    None => EmfObject::Other,
                };
                self.objects.insert(handle, obj);
            }
            45..=47 | 55 => {
                let (left, top) = pair(8)?;
                let (right, bottom) = pair(16)?;
                let start = pair(24)?;
                let end = pair(32)?;
                self.arc_figure(kind, (left, top, right, bottom), start, end, pixmap);
            }
            56 | 92 => {
                self.play_polydraw(record, kind == 56, pixmap)?;
            }
            71 | 72 | 74 => {
                self.play_rgn_draw(kind, record, pixmap)?;
            }
            76 | 77 | 114 | 115 => {
                self.play_bitblt_or_alpha(kind, record, pixmap)?;
            }
            80 => {
                self.play_set_dibits_to_device(record, pixmap)?;
            }
            118 => {
                self.play_gradient_fill(record, pixmap)?;
            }
            83 | 84 => {
                self.play_ext_text_out(record, kind == 84, pixmap, fonts)?;
            }
            108 => {
                self.play_small_text_out(record, pixmap, fonts)?;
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
        let max_stroke = f64::from(pixmap.width().max(pixmap.height())).max(1.0) * 4.0;
        let width = width.min(max_stroke);
        if !width.is_finite() || width <= 0.0 {
            return;
        }
        let mut paint = tiny_skia::Paint::default();
        paint.set_color(pen.color);
        paint.anti_alias = true;
        let u = (width as f32).max(1.0);
        let dash = match &pen.dash {
            EmfDashStyle::Solid => None,
            EmfDashStyle::Dash => tiny_skia::StrokeDash::new(vec![3.0 * u, 1.5 * u], 0.0),
            EmfDashStyle::Dot => tiny_skia::StrokeDash::new(vec![u, 1.5 * u], 0.0),
            EmfDashStyle::DashDot => {
                tiny_skia::StrokeDash::new(vec![3.0 * u, 1.5 * u, u, 1.5 * u], 0.0)
            }
            EmfDashStyle::DashDotDot => {
                tiny_skia::StrokeDash::new(vec![3.0 * u, 1.5 * u, u, 1.5 * u, u, 1.5 * u], 0.0)
            }
            EmfDashStyle::Custom(pattern) => {
                let factor = (if pen.geometric {
                    self.length_scale()
                } else {
                    self.scale
                } as f32)
                    .max(0.5);
                let mut scaled: Vec<f32> = pattern.iter().map(|v| (v * factor).max(0.5)).collect();
                if scaled.len() % 2 == 1 {
                    let copy = scaled.clone();
                    scaled.extend(copy);
                }
                tiny_skia::StrokeDash::new(scaled, 0.0)
            }
        };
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
            dash,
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

    fn arc_figure(
        &mut self,
        kind: u32,
        (left, top, right, bottom): (f64, f64, f64, f64),
        start_rad: (f64, f64),
        end_rad: (f64, f64),
        pixmap: &mut tiny_skia::Pixmap,
    ) {
        let rx = (right - left).abs() / 2.0;
        let ry = (bottom - top).abs() / 2.0;
        if rx <= 0.0 || ry <= 0.0 {
            return;
        }
        let cx = (left + right) / 2.0;
        let cy = (top + bottom) / 2.0;
        let a_start = ((start_rad.1 - cy) / ry).atan2((start_rad.0 - cx) / rx);
        let a_end = ((end_rad.1 - cy) / ry).atan2((end_rad.0 - cx) / rx);
        let tau = std::f64::consts::TAU;
        // Default GDI arc direction is counter-clockwise in standard Y-down
        // page space, which corresponds to decreasing angle theta.
        let mut sweep = if self.state.arc_cw {
            (a_end - a_start).rem_euclid(tau)
        } else {
            -((a_start - a_end).rem_euclid(tau))
        };
        if sweep.abs() < 1e-6 {
            sweep = if self.state.arc_cw { tau } else { -tau };
        }
        let segments = ((sweep.abs() / std::f64::consts::FRAC_PI_2).ceil() as usize).clamp(1, 8);
        let step = sweep / segments as f64;
        let k = (4.0 / 3.0) * (step / 4.0).tan();
        let pt = |angle: f64| (cx + rx * angle.cos(), cy + ry * angle.sin());
        let first = pt(a_start);
        let last = pt(a_start + sweep);
        let in_path = self.path.is_some();
        let mut builder = self.path.take().unwrap_or_default();
        if kind == 55 {
            let (cur_x, cur_y) = self.map(self.state.current);
            if !in_path || builder.last_point().is_none() {
                builder.move_to(cur_x, cur_y);
            }
            let (fx, fy) = self.map(first);
            builder.line_to(fx, fy);
            self.state.current = last;
        } else {
            let (fx, fy) = self.map(first);
            builder.move_to(fx, fy);
        }
        for i in 0..segments {
            let t0 = a_start + step * i as f64;
            let t1 = t0 + step;
            let p0 = pt(t0);
            let p3 = pt(t1);
            let p1 = (p0.0 - k * rx * t0.sin(), p0.1 + k * ry * t0.cos());
            let p2 = (p3.0 + k * rx * t1.sin(), p3.1 - k * ry * t1.cos());
            let [m1, m2, m3] = [p1, p2, p3].map(|p| self.map(p));
            builder.cubic_to(m1.0, m1.1, m2.0, m2.1, m3.0, m3.1);
        }
        let filled = matches!(kind, 46 | 47);
        if kind == 47 {
            let (mx, my) = self.map((cx, cy));
            builder.line_to(mx, my);
            builder.close();
        } else if kind == 46 {
            builder.close();
        }
        if in_path {
            self.path = Some(builder);
        } else {
            self.finish(builder, filled, pixmap);
        }
    }

    fn play_polydraw(
        &mut self,
        record: &[u8],
        wide: bool,
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let count = usize::try_from(emf_u32(record, 24)?).ok()?;
        let step = if wide { 8usize } else { 4usize };
        let points_end = 28usize.checked_add(count.checked_mul(step)?)?;
        let types = record.get(points_end..points_end.checked_add(count)?)?;
        let points = emf_points(record, 28, count, wide)?;
        // Validate every POLYDRAW point type before mutating or consuming an open path.
        let mut check = 0usize;
        while check < count {
            match types[check] & !0x01 {
                0x06 | 0x02 => check += 1,
                0x04 if check + 2 < count => check += 3,
                _ => return None,
            }
        }
        let in_path = self.path.is_some();
        let mut builder = self.path.take().unwrap_or_default();
        let mut i = 0usize;
        while i < count {
            let ty = types[i];
            let close = ty & 0x01 != 0;
            match ty & !0x01 {
                0x06 => {
                    let (x, y) = self.map(points[i]);
                    builder.move_to(x, y);
                    self.state.current = points[i];
                    i += 1;
                }
                0x02 => {
                    let (x, y) = self.map(points[i]);
                    if builder.last_point().is_none() {
                        let (cx, cy) = self.map(self.state.current);
                        builder.move_to(cx, cy);
                    }
                    builder.line_to(x, y);
                    self.state.current = points[i];
                    if close {
                        builder.close();
                    }
                    i += 1;
                }
                0x04 if i + 2 < count => {
                    if builder.last_point().is_none() {
                        let (cx, cy) = self.map(self.state.current);
                        builder.move_to(cx, cy);
                    }
                    let [a, b, c] = [points[i], points[i + 1], points[i + 2]].map(|p| self.map(p));
                    builder.cubic_to(a.0, a.1, b.0, b.1, c.0, c.1);
                    self.state.current = points[i + 2];
                    if types[i + 2] & 0x01 != 0 {
                        builder.close();
                    }
                    i += 3;
                }
                _ => return None,
            }
        }
        if in_path {
            self.path = Some(builder);
        } else {
            self.finish(builder, false, pixmap);
        }
        Some(())
    }

    fn play_rgn_draw(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let rgn_size = usize::try_from(emf_u32(record, 24)?).ok()?;
        let (rgn_offset, brush) = match kind {
            71 => {
                // EMR_FILLRGN: rgnSize@24, ihBrush@28, rgnData@32
                let handle = emf_u32(record, 28)?;
                let b = self.resolve_brush_handle(handle);
                (32usize, b)
            }
            72 => {
                // EMR_FRAMERGN: rgnSize@24, ihBrush@28, szlStroke@32..40, rgnData@40
                let handle = emf_u32(record, 28)?;
                let b = self.resolve_brush_handle(handle);
                (40usize, b)
            }
            _ => {
                // EMR_PAINTRGN: rgnSize@24, rgnData@28
                (28usize, self.state.brush)
            }
        };
        if rgn_size < 32 {
            return None;
        }
        let rgn_data = record.get(rgn_offset..rgn_offset.checked_add(rgn_size)?)?;
        let path = self.rgn_data_to_path(rgn_data)?;
        if kind == 72 {
            if let Some(color) = brush {
                let w = f64::from(emf_i32(record, 32)?)
                    .abs()
                    .max(f64::from(emf_i32(record, 36)?).abs());
                self.stroke(
                    &path,
                    Some(EmfPen {
                        color,
                        width: w,
                        geometric: true,
                        style: 0,
                        dash: EmfDashStyle::Solid,
                    }),
                    pixmap,
                );
            }
        } else {
            self.fill(&path, brush, pixmap);
        }
        Some(())
    }

    fn resolve_brush_handle(&self, handle: u32) -> Option<tiny_skia::Color> {
        let obj = if handle & 0x8000_0000 != 0 {
            emf_stock_object(handle & 0x7fff_ffff)
        } else {
            self.objects.get(&handle)?.clone()
        };
        match obj {
            EmfObject::Brush(b) => b,
            _ => None,
        }
    }

    fn rgn_data_to_path(&self, rgn_data: &[u8]) -> Option<tiny_skia::Path> {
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
            let left = f64::from(emf_i32(rgn_data, base)?);
            let top = f64::from(emf_i32(rgn_data, base + 4)?);
            let right = f64::from(emf_i32(rgn_data, base + 8)?);
            let bottom = f64::from(emf_i32(rgn_data, base + 12)?);
            self.add_polyline(
                &mut builder,
                &[(left, top), (right, top), (right, bottom), (left, bottom)],
                true,
            );
        }
        builder.finish()
    }

    fn play_bitblt_or_alpha(
        &mut self,
        kind: u32,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let min_len = if kind == 76 { 100 } else { 108 };
        if record.len() < min_len {
            return None;
        }
        let dest = (
            f64::from(emf_i32(record, 24)?),
            f64::from(emf_i32(record, 28)?),
        );
        let size = (
            f64::from(emf_i32(record, 32)?),
            f64::from(emf_i32(record, 36)?),
        );
        let op = emf_u32(record, 40)?;
        let source = (
            f64::from(emf_i32(record, 44)?),
            f64::from(emf_i32(record, 48)?),
        );
        let span = if kind == 76 {
            size
        } else {
            (
                f64::from(emf_i32(record, 100)?),
                f64::from(emf_i32(record, 104)?),
            )
        };
        let usage_src = emf_u32(record, 80)?;
        let off_bmi = usize::try_from(emf_u32(record, 84)?).ok()?;
        let cb_bmi = usize::try_from(emf_u32(record, 88)?).ok()?;
        let off_bits = usize::try_from(emf_u32(record, 92)?).ok()?;
        let cb_bits = usize::try_from(emf_u32(record, 96)?).ok()?;
        let is_alpha = kind == 114;
        let is_transparent = kind == 115;
        let rop = if is_alpha || is_transparent {
            0xcc
        } else {
            (op >> 16) as u8
        };
        if !is_alpha && !is_transparent && rop == 0xaa {
            return Some(());
        }
        let needs_source = is_alpha || is_transparent || ((rop ^ (rop >> 2)) & 0x33) != 0;
        let bitmap = if needs_source && cb_bmi > 0 && cb_bits > 0 {
            if usage_src != 0 || off_bmi < min_len || off_bits < min_len {
                return None;
            }
            let info = record.get(off_bmi..off_bmi.checked_add(cb_bmi)?)?;
            let bits = record.get(off_bits..off_bits.checked_add(cb_bits)?)?;
            let keep_alpha = is_alpha && ((op >> 24) & 0xff) != 0;
            let mut pm = emf_dib_pixmap_inner(info, bits, keep_alpha)?;
            if is_transparent {
                let tr = (op & 0xff) as u8;
                let tg = ((op >> 8) & 0xff) as u8;
                let tb = ((op >> 16) & 0xff) as u8;
                for px in pm.data_mut().chunks_exact_mut(4) {
                    if px[0] == tr && px[1] == tg && px[2] == tb {
                        px.copy_from_slice(&[0, 0, 0, 0]);
                    }
                }
            }
            Some(pm)
        } else if needs_source {
            return None;
        } else {
            None
        };
        let alpha_params = if is_transparent {
            Some((255u8, true))
        } else {
            is_alpha.then_some((((op >> 16) & 0xff) as u8, ((op >> 24) & 0xff) != 0))
        };
        // BitBlt, StretchBlt, AlphaBlend, and TransparentBlt specify ySrc from
        // the top-left of the decoded source bitmap (already flipped into top-down Pixmap rows).
        self.blit_dib(
            dest,
            size,
            source,
            span,
            bitmap.as_ref(),
            false,
            rop,
            alpha_params,
            pixmap,
        )
    }

    fn play_set_dibits_to_device(
        &mut self,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        if record.len() < 76 || emf_u32(record, 64)? != 0 {
            return None;
        }
        let off_bmi = usize::try_from(emf_u32(record, 48)?).ok()?;
        let cb_bmi = usize::try_from(emf_u32(record, 52)?).ok()?;
        let off_bits = usize::try_from(emf_u32(record, 56)?).ok()?;
        let cb_bits = usize::try_from(emf_u32(record, 60)?).ok()?;
        if off_bmi < 76 || off_bits < 76 || cb_bmi < 40 || cb_bits == 0 {
            return None;
        }
        let info = record.get(off_bmi..off_bmi.checked_add(cb_bmi)?)?;
        let bits = record.get(off_bits..off_bits.checked_add(cb_bits)?)?;
        let bi_height = emf_i32(info, 8)?;
        if bi_height == 0 {
            return None;
        }
        let bottom_up = bi_height > 0;
        let full_h = bi_height.unsigned_abs();
        let start_scan = emf_u32(record, 68)?;
        let c_scans = emf_u32(record, 72)?;
        let dest_x = f64::from(emf_i32(record, 24)?);
        let dest_y = f64::from(emf_i32(record, 28)?);
        let src_x = f64::from(emf_i32(record, 32)?);
        let src_y = f64::from(emf_i32(record, 36)?);
        let span_x = f64::from(emf_i32(record, 40)?);
        let span_y = f64::from(emf_i32(record, 44)?);
        if span_x < 0.0 || span_y < 0.0 {
            return None;
        }
        if c_scans == 0 || span_x == 0.0 || span_y == 0.0 {
            return Some(());
        }
        if c_scans < full_h {
            let band_h_i32 = i32::try_from(c_scans).ok()?;
            let mut patched = info.to_vec();
            let signed_h = if bottom_up { band_h_i32 } else { -band_h_i32 };
            patched[8..12].copy_from_slice(&signed_h.to_le_bytes());
            let bitmap = emf_dib_pixmap(&patched, bits)?;
            let lo = src_y.max(f64::from(start_scan));
            let hi = (src_y + span_y).min(f64::from(start_scan) + f64::from(c_scans));
            if hi <= lo {
                return Some(());
            }
            let band_span_y = hi - lo;
            let band_src_y = lo - f64::from(start_scan);
            let band_dest_y = if bottom_up {
                dest_y + (src_y + span_y - hi)
            } else {
                dest_y + (lo - src_y)
            };
            self.blit_dib(
                (dest_x, band_dest_y),
                (span_x, band_span_y),
                (src_x, band_src_y),
                (span_x, band_span_y),
                Some(&bitmap),
                bottom_up,
                0xcc,
                None,
                pixmap,
            )
        } else {
            let bitmap = emf_dib_pixmap(info, bits)?;
            self.blit_dib(
                (dest_x, dest_y),
                (span_x, span_y),
                (src_x, src_y),
                (span_x, span_y),
                Some(&bitmap),
                bottom_up,
                0xcc,
                None,
                pixmap,
            )
        }
    }

    fn play_gradient_fill(&mut self, record: &[u8], pixmap: &mut tiny_skia::Pixmap) -> Option<()> {
        let n_ver = usize::try_from(emf_u32(record, 24)?).ok()?;
        let n_tri = usize::try_from(emf_u32(record, 28)?).ok()?;
        let mode = emf_u32(record, 32)?;
        if n_ver == 0 || n_tri == 0 || n_ver > 4096 || n_tri > 4096 || !matches!(mode, 0 | 1) {
            return None;
        }
        let ver_start = 36usize;
        let tri_start = ver_start.checked_add(n_ver.checked_mul(16)?)?;
        let tri_end = tri_start.checked_add(n_tri.checked_mul(8)?)?;
        if tri_end > record.len() {
            return None;
        }
        let vertex = |idx: usize| -> Option<((f64, f64), tiny_skia::Color)> {
            if idx >= n_ver {
                return None;
            }
            let base = ver_start + idx * 16;
            let x = f64::from(emf_i32(record, base)?);
            let y = f64::from(emf_i32(record, base + 4)?);
            let r = (emf_u16(record, base + 8)? >> 8) as u8;
            let g = (emf_u16(record, base + 10)? >> 8) as u8;
            let b = (emf_u16(record, base + 12)? >> 8) as u8;
            Some(((x, y), tiny_skia::Color::from_rgba8(r, g, b, 255)))
        };
        for i in 0..n_tri {
            let base = tri_start + i * 8;
            let i0 = usize::try_from(emf_u32(record, base)?).ok()?;
            let i1 = usize::try_from(emf_u32(record, base + 4)?).ok()?;
            let (p0, c0) = vertex(i0)?;
            let (p1, c1) = vertex(i1)?;
            let m0 = self.map(p0);
            let m_end = if mode == 0 {
                self.map((p1.0, p0.1))
            } else {
                self.map((p0.0, p1.1))
            };
            let mut pb = tiny_skia::PathBuilder::new();
            self.add_polyline(&mut pb, &[p0, (p1.0, p0.1), p1, (p0.0, p1.1)], true);
            let Some(path) = pb.finish() else {
                continue;
            };
            let end_pt = tiny_skia::Point::from_xy(m_end.0, m_end.1);
            let shader = tiny_skia::LinearGradient::new(
                tiny_skia::Point::from_xy(m0.0, m0.1),
                end_pt,
                vec![
                    tiny_skia::GradientStop::new(0.0, c0),
                    tiny_skia::GradientStop::new(1.0, c1),
                ],
                tiny_skia::SpreadMode::Pad,
                tiny_skia::Transform::identity(),
            );
            let mut paint = tiny_skia::Paint {
                anti_alias: true,
                ..tiny_skia::Paint::default()
            };
            if let Some(shader) = shader {
                paint.shader = shader;
            } else {
                paint.set_color(c0);
            }
            pixmap.fill_path(
                &path,
                &paint,
                tiny_skia::FillRule::Winding,
                tiny_skia::Transform::identity(),
                self.state.clip.as_ref(),
            );
            self.drew = true;
        }
        Some(())
    }

    fn play_ext_text_out(
        &mut self,
        record: &[u8],
        wide: bool,
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) -> Option<()> {
        if record.len() < 76 {
            return None;
        }
        let ref_pt = (
            f64::from(emf_i32(record, 36)?),
            f64::from(emf_i32(record, 40)?),
        );
        let n_chars = usize::try_from(emf_u32(record, 44)?).ok()?;
        if n_chars > MAX_METAFILE_TEXT_CHARS {
            return None;
        }
        let off_string = usize::try_from(emf_u32(record, 48)?).ok()?;
        let options = emf_u32(record, 52)?;
        let clip_rect = (
            f64::from(emf_i32(record, 56)?),
            f64::from(emf_i32(record, 60)?),
            f64::from(emf_i32(record, 64)?),
            f64::from(emf_i32(record, 68)?),
        );
        let off_dx = usize::try_from(emf_u32(record, 72)?).ok()?;
        if options & 0x0002 != 0 {
            let mut pb = tiny_skia::PathBuilder::new();
            self.add_polyline(
                &mut pb,
                &[
                    (clip_rect.0, clip_rect.1),
                    (clip_rect.2, clip_rect.1),
                    (clip_rect.2, clip_rect.3),
                    (clip_rect.0, clip_rect.3),
                ],
                true,
            );
            if let Some(path) = pb.finish() {
                self.fill(&path, Some(self.state.bk_color), pixmap);
            }
        }
        if n_chars == 0 {
            return Some(());
        }
        let has_pdy = options & 0x2000 != 0;
        let dx_stride = if has_pdy { 8usize } else { 4usize };
        let dx_dy = if off_dx >= 76
            && off_dx
                .checked_add(n_chars.checked_mul(dx_stride)?)
                .is_some_and(|end| end <= record.len())
        {
            let mut v = Vec::with_capacity(n_chars);
            for i in 0..n_chars {
                let dx = f64::from(emf_i32(record, off_dx + i * dx_stride)?);
                let dy = if has_pdy {
                    f64::from(emf_i32(record, off_dx + i * dx_stride + 4)?)
                } else {
                    0.0
                };
                v.push((dx, dy));
            }
            Some(v)
        } else {
            None
        };
        if options & 0x0010 != 0 {
            let bytes = record.get(off_string..off_string.checked_add(n_chars.checked_mul(2)?)?)?;
            let gids: Vec<u16> = bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            self.draw_text_input(
                ref_pt,
                MetafileText::Glyphs(&gids),
                dx_dy.as_deref(),
                pixmap,
                fonts,
            );
            return Some(());
        }
        let text = if wide {
            let bytes = record.get(off_string..off_string.checked_add(n_chars.checked_mul(2)?)?)?;
            let units: Vec<u16> = bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        } else {
            let bytes = record.get(off_string..off_string.checked_add(n_chars)?)?;
            bytes.iter().map(|&b| char::from(b)).collect()
        };
        self.draw_text_input(
            ref_pt,
            MetafileText::Chars(&text),
            dx_dy.as_deref(),
            pixmap,
            fonts,
        );
        Some(())
    }

    fn play_small_text_out(
        &mut self,
        record: &[u8],
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) -> Option<()> {
        if record.len() < 36 {
            return None;
        }
        let ref_pt = (
            f64::from(emf_i32(record, 8)?),
            f64::from(emf_i32(record, 12)?),
        );
        let n_chars = usize::try_from(emf_u32(record, 16)?).ok()?;
        if n_chars > MAX_METAFILE_TEXT_CHARS {
            return None;
        }
        let options = emf_u32(record, 20)?;
        let no_rect = options & 0x0100 != 0;
        let text_offset = if no_rect {
            36usize
        } else {
            if record.len() < 52 {
                return None;
            }
            if options & 0x0002 != 0 {
                let left = f64::from(emf_i32(record, 36)?);
                let top = f64::from(emf_i32(record, 40)?);
                let right = f64::from(emf_i32(record, 44)?);
                let bottom = f64::from(emf_i32(record, 48)?);
                let mut pb = tiny_skia::PathBuilder::new();
                self.add_polyline(
                    &mut pb,
                    &[(left, top), (right, top), (right, bottom), (left, bottom)],
                    true,
                );
                if let Some(path) = pb.finish() {
                    self.fill(&path, Some(self.state.bk_color), pixmap);
                }
            }
            52usize
        };
        if n_chars == 0 {
            return Some(());
        }
        let small_chars = options & 0x0200 != 0;
        if options & 0x0010 != 0 {
            let gids: Vec<u16> = if small_chars {
                let bytes = record.get(text_offset..text_offset.checked_add(n_chars)?)?;
                bytes.iter().map(|&b| u16::from(b)).collect()
            } else {
                let bytes =
                    record.get(text_offset..text_offset.checked_add(n_chars.checked_mul(2)?)?)?;
                bytes
                    .chunks_exact(2)
                    .map(|c| u16::from_le_bytes([c[0], c[1]]))
                    .collect()
            };
            self.draw_text_input(ref_pt, MetafileText::Glyphs(&gids), None, pixmap, fonts);
        } else if small_chars {
            let bytes = record.get(text_offset..text_offset.checked_add(n_chars)?)?;
            let text: String = bytes.iter().map(|&b| char::from(b)).collect();
            self.draw_text_input(ref_pt, MetafileText::Chars(&text), None, pixmap, fonts);
        } else {
            let bytes =
                record.get(text_offset..text_offset.checked_add(n_chars.checked_mul(2)?)?)?;
            let units: Vec<u16> = bytes
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            let text = String::from_utf16_lossy(&units);
            self.draw_text_input(ref_pt, MetafileText::Chars(&text), None, pixmap, fonts);
        }
        Some(())
    }

    fn draw_text(
        &mut self,
        ref_pt: (f64, f64),
        text: &str,
        dx: Option<&[f64]>,
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) {
        let dx_dy: Option<Vec<(f64, f64)>> =
            dx.map(|arr| arr.iter().map(|&step| (step, 0.0)).collect());
        self.draw_text_input(
            ref_pt,
            MetafileText::Chars(text),
            dx_dy.as_deref(),
            pixmap,
            fonts,
        );
    }

    fn draw_text_input(
        &mut self,
        ref_pt: (f64, f64),
        input: MetafileText<'_>,
        dx_dy: Option<&[(f64, f64)]>,
        pixmap: &mut tiny_skia::Pixmap,
        fonts: &[oxml_layout::FontData],
    ) {
        let is_empty = match input {
            MetafileText::Chars(s) => s.is_empty(),
            MetafileText::Glyphs(g) => g.is_empty(),
        };
        if is_empty || fonts.is_empty() {
            return;
        }
        let target_bold = self.state.font.weight >= 600;
        let target_italic = self.state.font.italic;
        let family_lower = self.state.font.family.to_ascii_lowercase();
        let chosen = fonts
            .iter()
            .find(|f| {
                !family_lower.is_empty()
                    && f.family.to_ascii_lowercase() == family_lower
                    && f.bold == target_bold
                    && f.italic == target_italic
            })
            .or_else(|| {
                fonts.iter().find(|f| {
                    !family_lower.is_empty() && f.family.to_ascii_lowercase() == family_lower
                })
            })
            .or_else(|| fonts.iter().find(|f| !f.bold && !f.italic))
            .or_else(|| fonts.first());
        let Some(font_data) = chosen else {
            return;
        };
        // Raw ETO_GLYPH_INDEX glyph IDs are font-specific; never index a fallback family.
        if matches!(input, MetafileText::Glyphs(_))
            && !family_lower.is_empty()
            && font_data.family.to_ascii_lowercase() != family_lower
        {
            return;
        }
        let Ok(face) = ttf_parser::Face::parse(&font_data.data, font_data.face_index) else {
            return;
        };
        let upem = f64::from(face.units_per_em());
        if upem <= 0.0 {
            return;
        }
        let ls = self.length_scale();
        let logical_h = if self.state.font.height < 0 {
            f64::from(self.state.font.height.unsigned_abs())
        } else if self.state.font.height > 0 {
            f64::from(self.state.font.height) * 0.85
        } else {
            12.0
        };
        let px_size = (logical_h * ls).clamp(1.0, 2048.0);
        let glyph_scale = (px_size / upem) as f32;
        let ascender = f64::from(face.ascender()) / upem * px_size;
        let descender = f64::from(face.descender()) / upem * px_size;
        let mut steps: Vec<(Option<ttf_parser::GlyphId>, f64, f64)> = Vec::new();
        let mut total_w = 0.0f64;
        let mut total_dy = 0.0f64;
        match input {
            MetafileText::Chars(text) => {
                steps.reserve(text.chars().count());
                for (idx, ch) in text.chars().enumerate() {
                    let gid = face.glyph_index(ch);
                    let (adv_x, adv_y) = if let Some(arr) = dx_dy
                        && let Some(&(sx, sy)) = arr.get(idx)
                    {
                        (sx * ls, sy * ls)
                    } else if let Some(g) = gid {
                        (
                            f64::from(face.glyph_hor_advance(g).unwrap_or(0)) / upem * px_size,
                            0.0,
                        )
                    } else {
                        (px_size * 0.5, 0.0)
                    };
                    steps.push((gid, adv_x, adv_y));
                    total_w += adv_x;
                    total_dy += adv_y;
                }
            }
            MetafileText::Glyphs(gids) => {
                let num_glyphs = face.number_of_glyphs();
                steps.reserve(gids.len());
                for (idx, &raw_gid) in gids.iter().enumerate() {
                    let gid = (raw_gid < num_glyphs).then_some(ttf_parser::GlyphId(raw_gid));
                    let (adv_x, adv_y) = if let Some(arr) = dx_dy
                        && let Some(&(sx, sy)) = arr.get(idx)
                    {
                        (sx * ls, sy * ls)
                    } else if let Some(g) = gid {
                        (
                            f64::from(face.glyph_hor_advance(g).unwrap_or(0)) / upem * px_size,
                            0.0,
                        )
                    } else {
                        (px_size * 0.5, 0.0)
                    };
                    steps.push((gid, adv_x, adv_y));
                    total_w += adv_x;
                    total_dy += adv_y;
                }
            }
        }
        let align = self.state.text_align;
        let origin_pt = if align & 0x01 != 0 {
            self.state.current
        } else {
            ref_pt
        };
        let (rx, ry) = self.map(origin_pt);
        let x_shift = match align & 0x06 {
            0x06 => -total_w / 2.0, // TA_CENTER
            0x02 => -total_w,       // TA_RIGHT
            _ => 0.0,               // TA_LEFT
        };
        let y_shift = match align & 0x18 {
            0x18 => 0.0,       // TA_BASELINE
            0x08 => descender, // TA_BOTTOM (descender is <= 0)
            _ => ascender,     // TA_TOP
        };
        let angle_rad = -(f64::from(self.state.font.escapement) / 10.0).to_radians();
        let (sin_a, cos_a) = angle_rad.sin_cos();
        let mut pen_x = x_shift;
        let mut pen_y = 0.0f64;
        let mut paint = tiny_skia::Paint::default();
        paint.set_color(self.state.text_color);
        paint.anti_alias = true;
        for (gid, adv_x, adv_y) in steps {
            if let Some(gid) = gid {
                let mut builder = MetafileGlyphBuilder(tiny_skia::PathBuilder::new());
                if face.outline_glyph(gid, &mut builder).is_some()
                    && let Some(path) = builder.0.finish()
                {
                    let cur_y = y_shift + pen_y;
                    let gx = rx + (pen_x * cos_a - cur_y * sin_a) as f32;
                    let gy = ry + (pen_x * sin_a + cur_y * cos_a) as f32;
                    let mut transform = tiny_skia::Transform::from_scale(glyph_scale, -glyph_scale);
                    if self.state.font.escapement != 0 {
                        transform =
                            transform.post_rotate(-(self.state.font.escapement as f32) / 10.0);
                    }
                    transform = transform.post_translate(gx, gy);
                    pixmap.fill_path(
                        &path,
                        &paint,
                        tiny_skia::FillRule::Winding,
                        transform,
                        self.state.clip.as_ref(),
                    );
                    self.drew = true;
                }
            }
            pen_x += adv_x;
            pen_y += adv_y;
        }
        if align & 0x01 != 0 && ls > 0.0 {
            let logical_dx = total_w / ls;
            let logical_dy = total_dy / ls;
            self.state.current.0 += logical_dx * cos_a - logical_dy * sin_a;
            self.state.current.1 += logical_dx * sin_a + logical_dy * cos_a;
        }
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
        self.blit_dib(
            dest,
            size,
            source,
            span,
            bitmap.as_ref(),
            bottom_up,
            rop,
            None,
            pixmap,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn blit_dib(
        &mut self,
        dest: (f64, f64),
        size: (f64, f64),
        source: (f64, f64),
        span: (f64, f64),
        bitmap: Option<&tiny_skia::Pixmap>,
        bottom_up: bool,
        rop: u8,
        alpha_blend: Option<(u8, bool)>,
        pixmap: &mut tiny_skia::Pixmap,
    ) -> Option<()> {
        let needs_source = alpha_blend.is_some() || ((rop ^ (rop >> 2)) & 0x33) != 0;
        if alpha_blend.is_none() && rop == 0xaa {
            return Some(());
        }
        let pattern = if alpha_blend.is_none() && (rop & 15) != (rop >> 4) {
            self.state.brush?
        } else {
            tiny_skia::Color::BLACK
        }
        .to_color_u8();
        let p = [pattern.red(), pattern.green(), pattern.blue()];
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
                let (s_premul, s_straight, src_alpha) = if let Some(bitmap) = bitmap {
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
                    let raw = bitmap.pixel(sx as u32, sy as u32)?;
                    let straight = raw.demultiply();
                    (
                        [raw.red(), raw.green(), raw.blue()],
                        [straight.red(), straight.green(), straight.blue()],
                        raw.alpha(),
                    )
                } else {
                    ([0; 3], [0; 3], 255u8)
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
                if let Some((const_alpha, use_src_alpha)) = alpha_blend {
                    let const_cov = (u16::from(const_alpha) * u16::from(coverage) + 127) / 255;
                    let eff_a = if use_src_alpha {
                        (u16::from(src_alpha) * const_cov + 127) / 255
                    } else {
                        const_cov
                    };
                    if eff_a == 0 {
                        continue;
                    }
                    let inv = 255u16 - eff_a;
                    let pixel = &mut pixmap.data_mut()[at..at + 4];
                    for channel in 0..3 {
                        // AC_SRC_ALPHA DIBs already store premultiplied RGB; scale only by
                        // constant alpha and clip coverage so alpha is never applied twice.
                        let premul_s = if use_src_alpha {
                            (u16::from(s_premul[channel]) * const_cov + 127) / 255
                        } else {
                            (u16::from(s_straight[channel]) * eff_a + 127) / 255
                        };
                        pixel[channel] = (premul_s + (u16::from(pixel[channel]) * inv + 127) / 255)
                            .min(255) as u8;
                    }
                    pixel[3] = (eff_a + (u16::from(pixel[3]) * inv + 127) / 255).min(255) as u8;
                    self.drew = true;
                    continue;
                }
                let s = s_straight;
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

enum MetafileText<'a> {
    Chars(&'a str),
    Glyphs(&'a [u16]),
}

fn pixmap_average_color(pm: &tiny_skia::Pixmap) -> Option<tiny_skia::Color> {
    let pixels = pm.pixels();
    let count = pixels.len() as u64;
    if count == 0 {
        return None;
    }
    let (mut sr, mut sg, mut sb) = (0u64, 0u64, 0u64);
    for px in pixels {
        let straight = px.demultiply();
        sr += u64::from(straight.red());
        sg += u64::from(straight.green());
        sb += u64::from(straight.blue());
    }
    Some(tiny_skia::Color::from_rgba8(
        (sr / count) as u8,
        (sg / count) as u8,
        (sb / count) as u8,
        255,
    ))
}

struct MetafileGlyphBuilder(tiny_skia::PathBuilder);

impl ttf_parser::OutlineBuilder for MetafileGlyphBuilder {
    fn move_to(&mut self, x: f32, y: f32) {
        self.0.move_to(x, y);
    }

    fn line_to(&mut self, x: f32, y: f32) {
        self.0.line_to(x, y);
    }

    fn quad_to(&mut self, x1: f32, y1: f32, x: f32, y: f32) {
        self.0.quad_to(x1, y1, x, y);
    }

    fn curve_to(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, x: f32, y: f32) {
        self.0.cubic_to(x1, y1, x2, y2, x, y);
    }

    fn close(&mut self) {
        self.0.close();
    }
}

fn parse_emf_logfontw(data: &[u8]) -> Option<EmfFont> {
    if data.len() < 92 {
        return None;
    }
    let height = emf_i32(data, 0)?;
    let escapement = emf_i32(data, 8)?;
    let weight = emf_i32(data, 16)?;
    let italic = *data.get(20)? != 0;
    let name_bytes = data.get(28..92)?;
    let units: Vec<u16> = name_bytes
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .take_while(|&u| u != 0)
        .collect();
    Some(EmfFont {
        height,
        escapement,
        weight,
        italic,
        family: String::from_utf16_lossy(&units),
    })
}

fn wmf_alloc_slot(slots: &mut Vec<Option<EmfObject>>, obj: EmfObject) {
    if let Some(empty) = slots.iter_mut().find(|slot| slot.is_none()) {
        *empty = Some(obj);
    } else if slots.len() < 4096 {
        slots.push(Some(obj));
    }
}

fn wmf_play_record(
    player: &mut EmfPlayer,
    slots: &mut Vec<Option<EmfObject>>,
    func: u16,
    record: &[u8],
    pixmap: &mut tiny_skia::Pixmap,
    fonts: &[oxml_layout::FontData],
) -> Option<()> {
    match func {
        // META_SETBKCOLOR
        0x0201 => player.state.bk_color = emf_colour(emf_u32(record, 6)?),
        // META_SETBKMODE
        0x0102 => {
            let mode = u32::from(emf_u16(record, 6)?);
            if matches!(mode, 1 | 2) {
                player.state.bk_mode = mode;
            }
        }
        // META_SETMAPMODE
        0x0103 => {
            let mode = u32::from(emf_u16(record, 6)?);
            if (1..=8).contains(&mode) {
                player.state.map_mode = mode;
            }
        }
        // META_SETPOLYFILLMODE
        0x0106 => {
            player.state.fill_rule = if emf_u16(record, 6)? == 2 {
                tiny_skia::FillRule::Winding
            } else {
                tiny_skia::FillRule::EvenOdd
            };
        }
        // META_SETTEXTCOLOR
        0x0209 => player.state.text_color = emf_colour(emf_u32(record, 6)?),
        // META_SETTEXTALIGN
        0x012e => player.state.text_align = u32::from(emf_u16(record, 6)?),
        // META_SETWINDOWORG (y, x)
        0x020b => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            player.state.window_origin = (x, y);
        }
        // META_SETWINDOWEXT (y, x)
        0x020c => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            if x != 0.0 && y != 0.0 {
                player.state.window_extent = (x, y);
            }
        }
        // META_SETVIEWPORTORG (y, x)
        0x020d => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            player.state.viewport_origin = (x, y);
        }
        // META_SETVIEWPORTEXT (y, x)
        0x020e => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            if x != 0.0 && y != 0.0 {
                player.state.viewport_extent = (x, y);
            }
        }
        // META_OFFSETWINDOWORG (dy, dx)
        0x020f => {
            let dy = f64::from(emf_i16(record, 6)?);
            let dx = f64::from(emf_i16(record, 8)?);
            player.state.window_origin.0 += dx;
            player.state.window_origin.1 += dy;
        }
        // META_SCALEWINDOWEXT (yd, yn, xd, xn)
        0x0410 => {
            let yd = f64::from(emf_i16(record, 6)?);
            let yn = f64::from(emf_i16(record, 8)?);
            let xd = f64::from(emf_i16(record, 10)?);
            let xn = f64::from(emf_i16(record, 12)?);
            if xd != 0.0 && xn != 0.0 && yd != 0.0 && yn != 0.0 {
                let new_w = player.state.window_extent.0 * xn / xd;
                let new_h = player.state.window_extent.1 * yn / yd;
                if new_w.is_finite() && new_h.is_finite() && new_w != 0.0 && new_h != 0.0 {
                    player.state.window_extent = (new_w, new_h);
                }
            }
        }
        // META_SAVEDC
        0x001e => {
            if player.saved.len() >= MAX_EMF_SAVEDC_DEPTH {
                return None;
            }
            player.saved.push(player.state.clone());
        }
        // META_RESTOREDC
        0x0127 => {
            let val = i32::from(emf_i16(record, 6)?);
            let index = if val < 0 {
                player
                    .saved
                    .len()
                    .checked_sub(val.unsigned_abs() as usize)?
            } else if val > 0 {
                (val as usize).checked_sub(1)?
            } else {
                return None;
            };
            if index >= player.saved.len() {
                return None;
            }
            player.state = player.saved[index].clone();
            player.saved.truncate(index);
        }
        // META_INTERSECTCLIPRECT (0x0416) / META_EXCLUDECLIPRECT (0x0415): bottom, right, top, left
        0x0415 | 0x0416 => {
            let bottom = f64::from(emf_i16(record, 6)?);
            let right = f64::from(emf_i16(record, 8)?);
            let top = f64::from(emf_i16(record, 10)?);
            let left = f64::from(emf_i16(record, 12)?);
            let mut pb = tiny_skia::PathBuilder::new();
            player.add_polyline(
                &mut pb,
                &[(left, top), (right, top), (right, bottom), (left, bottom)],
                true,
            );
            let mode = if func == 0x0416 { 1 } else { 4 };
            player.apply_clip_path(pb.finish(), tiny_skia::FillRule::Winding, mode, pixmap)?;
        }
        // META_CREATEPENINDIRECT: style@6 (u16), widthX@8 (i16), widthY@10 (i16), color@12 (u32)
        0x02fa => {
            let style = u32::from(emf_u16(record, 6)?);
            let width = f64::from(emf_i16(record, 8)?).abs();
            let color = emf_colour(emf_u32(record, 12)?);
            let dash = match style & 0xf {
                0 | 6 => Some(EmfDashStyle::Solid),
                1 => Some(EmfDashStyle::Dash),
                2 => Some(EmfDashStyle::Dot),
                3 => Some(EmfDashStyle::DashDot),
                4 => Some(EmfDashStyle::DashDotDot),
                _ => None,
            };
            let pen = dash.map(|dash| EmfPen {
                color,
                width,
                geometric: true,
                style,
                dash,
            });
            wmf_alloc_slot(slots, EmfObject::Pen(pen));
        }
        // META_CREATEBRUSHINDIRECT: style@6 (u16), color@8 (u32), hatch@12 (u16)
        0x02fc => {
            let style = emf_u16(record, 6)?;
            let raw_color = emf_u32(record, 8)?;
            let brush = match style {
                0 => Some(emf_colour(raw_color)),
                2 => Some(emf_hatch_colour(raw_color)),
                _ => None,
            };
            wmf_alloc_slot(slots, EmfObject::Brush(brush));
        }
        // META_CREATEFONTINDIRECT: height@6(i16), width@8, esc@10, ori@12, weight@14, italic@16(u8), ..., name@24..
        0x02fb => {
            if record.len() < 24 {
                return None;
            }
            let height = i32::from(emf_i16(record, 6)?);
            let escapement = i32::from(emf_i16(record, 10)?);
            let weight = i32::from(emf_i16(record, 14)?);
            let italic = *record.get(16)? != 0;
            let name_slice = record.get(24..record.len().min(56))?;
            let family: String = name_slice
                .iter()
                .take_while(|&&b| b != 0)
                .map(|&b| char::from(b))
                .collect();
            wmf_alloc_slot(
                slots,
                EmfObject::Font(EmfFont {
                    height,
                    escapement,
                    weight,
                    italic,
                    family,
                }),
            );
        }
        // META_DIBCREATEPATTERNBRUSH (0x0142): style@6(u16), colorUsage@8(u16), dib@10..
        // Skip BS_PATTERN (0x0003) whose payload is a Bitmap16 rather than a DIB.
        0x0142 => {
            let brush = (record.len() >= 10
                && emf_u16(record, 6) != Some(3)
                && emf_u16(record, 8) == Some(0))
            .then(|| record.get(10..).and_then(wmf_inline_dib))
            .flatten()
            .and_then(|(pm, _)| pixmap_average_color(&pm));
            let obj = match brush {
                Some(color) => EmfObject::Brush(Some(color)),
                None => EmfObject::Other,
            };
            wmf_alloc_slot(slots, obj);
        }
        // Palette / region placeholders still occupy a WMF slot.
        0x00f7 | 0x01f9 | 0x06ff => {
            wmf_alloc_slot(slots, EmfObject::Other);
        }
        // META_SELECTOBJECT
        0x012d => {
            let idx = usize::from(emf_u16(record, 6)?);
            if let Some(Some(obj)) = slots.get(idx).cloned() {
                match obj {
                    EmfObject::Pen(pen) => player.state.pen = pen,
                    EmfObject::Brush(brush) => player.state.brush = brush,
                    EmfObject::Font(font) => player.state.font = font,
                    EmfObject::Other => {}
                }
            }
        }
        // META_DELETEOBJECT
        0x01f0 => {
            let idx = usize::from(emf_u16(record, 6)?);
            if let Some(slot) = slots.get_mut(idx) {
                *slot = None;
            }
        }
        // META_MOVETO (y, x)
        0x0214 => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            player.state.current = (x, y);
        }
        // META_LINETO (y, x)
        0x0213 => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            let to = (x, y);
            player.figure(&[player.state.current, to], false, false, true, pixmap);
            player.state.current = to;
        }
        // META_ELLIPSE (0x0418), META_RECTANGLE (0x041b), META_ROUNDRECT (0x061c)
        0x0418 | 0x041b | 0x061c => {
            let (corner, base) = if func == 0x061c {
                let ry = f64::from(emf_i16(record, 6)?);
                let rx = f64::from(emf_i16(record, 8)?);
                ((rx, ry), 10usize)
            } else {
                ((0.0, 0.0), 6usize)
            };
            let bottom = f64::from(emf_i16(record, base)?);
            let right = f64::from(emf_i16(record, base + 2)?);
            let top = f64::from(emf_i16(record, base + 4)?);
            let left = f64::from(emf_i16(record, base + 6)?);
            let emf_kind = match func {
                0x0418 => 42,
                0x041b => 43,
                _ => 44,
            };
            let pts = emf_box_outline(emf_kind, left, top, right, bottom, corner);
            player.bezier_figure(&pts, pixmap);
        }
        // META_ARC (0x0817), META_PIE (0x081a), META_CHORD (0x0830)
        0x0817 | 0x081a | 0x0830 => {
            let end_y = f64::from(emf_i16(record, 6)?);
            let end_x = f64::from(emf_i16(record, 8)?);
            let start_y = f64::from(emf_i16(record, 10)?);
            let start_x = f64::from(emf_i16(record, 12)?);
            let bottom = f64::from(emf_i16(record, 14)?);
            let right = f64::from(emf_i16(record, 16)?);
            let top = f64::from(emf_i16(record, 18)?);
            let left = f64::from(emf_i16(record, 20)?);
            let emf_kind = match func {
                0x0817 => 45,
                0x0830 => 46,
                _ => 47,
            };
            player.arc_figure(
                emf_kind,
                (left, top, right, bottom),
                (start_x, start_y),
                (end_x, end_y),
                pixmap,
            );
        }
        // META_POLYGON (0x0324), META_POLYLINE (0x0325)
        0x0324 | 0x0325 => {
            let count = usize::from(emf_u16(record, 6)?);
            let pts = emf_points(record, 8, count, false)?;
            let closed = func == 0x0324;
            player.figure(&pts, closed, closed, false, pixmap);
        }
        // META_POLYPOLYGON (0x0538)
        0x0538 => {
            let n_poly = usize::from(emf_u16(record, 6)?);
            if 8usize.checked_add(n_poly.checked_mul(2)?)? > record.len() {
                return None;
            }
            let mut counts = Vec::with_capacity(n_poly);
            let mut total = 0usize;
            for i in 0..n_poly {
                let c = usize::from(emf_u16(record, 8 + i * 2)?);
                total = total.checked_add(c)?;
                counts.push(c);
            }
            let pts = emf_points(record, 8 + n_poly * 2, total, false)?;
            let mut builder = tiny_skia::PathBuilder::new();
            let mut start = 0usize;
            for c in counts {
                let slice = pts.get(start..start.checked_add(c)?)?;
                start += c;
                player.add_polyline(&mut builder, slice, true);
            }
            player.finish(builder, true, pixmap);
        }
        // META_PATBLT (0x061d): rop@6(u32), height@10(i16), width@12(i16), y@14(i16), x@16(i16)
        0x061d => {
            let rop = (emf_u32(record, 6)? >> 16) as u8;
            let h = f64::from(emf_i16(record, 10)?);
            let w = f64::from(emf_i16(record, 12)?);
            let y = f64::from(emf_i16(record, 14)?);
            let x = f64::from(emf_i16(record, 16)?);
            let needs_pattern = (rop & 15) != (rop >> 4);
            if w != 0.0 && h != 0.0 && (!needs_pattern || player.state.brush.is_some()) {
                let _ = player.blit_dib(
                    (x, y),
                    (w, h),
                    (0.0, 0.0),
                    (0.0, 0.0),
                    None,
                    false,
                    rop,
                    None,
                    pixmap,
                );
            }
        }
        // META_STRETCHDIB (0x0f43): rop@6(u32), usage@10(u16), srcH@12, srcW@14, srcY@16, srcX@18, dstH@20, dstW@22, dstY@24, dstX@26, dib@28..
        0x0f43 => {
            if record.len() < 28 + 40 || emf_u16(record, 10)? != 0 {
                return None;
            }
            let rop = (emf_u32(record, 6)? >> 16) as u8;
            let src_h = f64::from(emf_i16(record, 12)?);
            let src_w = f64::from(emf_i16(record, 14)?);
            let src_y = f64::from(emf_i16(record, 16)?);
            let src_x = f64::from(emf_i16(record, 18)?);
            let dst_h = f64::from(emf_i16(record, 20)?);
            let dst_w = f64::from(emf_i16(record, 22)?);
            let dst_y = f64::from(emf_i16(record, 24)?);
            let dst_x = f64::from(emf_i16(record, 26)?);
            let dib = record.get(28..)?;
            let (bmp, bottom_up) = wmf_inline_dib(dib)?;
            player.blit_dib(
                (dst_x, dst_y),
                (dst_w, dst_h),
                (src_x, src_y),
                (src_w, src_h),
                Some(&bmp),
                bottom_up,
                rop,
                None,
                pixmap,
            )?;
        }
        // META_DIBSTRETCHBLT (0x0b41): rop@6(u32), srcH@10, srcW@12, srcY@14, srcX@16, dstH@18, dstW@20, dstY@22, dstX@24, dib@26..
        0x0b41 => {
            if record.len() < 26 + 40 {
                return None;
            }
            let rop = (emf_u32(record, 6)? >> 16) as u8;
            let src_h = f64::from(emf_i16(record, 10)?);
            let src_w = f64::from(emf_i16(record, 12)?);
            let src_y = f64::from(emf_i16(record, 14)?);
            let src_x = f64::from(emf_i16(record, 16)?);
            let dst_h = f64::from(emf_i16(record, 18)?);
            let dst_w = f64::from(emf_i16(record, 20)?);
            let dst_y = f64::from(emf_i16(record, 22)?);
            let dst_x = f64::from(emf_i16(record, 24)?);
            let dib = record.get(26..)?;
            let (bmp, _) = wmf_inline_dib(dib)?;
            player.blit_dib(
                (dst_x, dst_y),
                (dst_w, dst_h),
                (src_x, src_y),
                (src_w, src_h),
                Some(&bmp),
                false,
                rop,
                None,
                pixmap,
            )?;
        }
        // META_DIBBITBLT (0x0940): rop@6(u32), srcY@10, srcX@12, dstH@14, dstW@16, dstY@18, dstX@20, dib@22..
        0x0940 => {
            if record.len() < 22 + 40 {
                return None;
            }
            let rop = (emf_u32(record, 6)? >> 16) as u8;
            let src_y = f64::from(emf_i16(record, 10)?);
            let src_x = f64::from(emf_i16(record, 12)?);
            let dst_h = f64::from(emf_i16(record, 14)?);
            let dst_w = f64::from(emf_i16(record, 16)?);
            let dst_y = f64::from(emf_i16(record, 18)?);
            let dst_x = f64::from(emf_i16(record, 20)?);
            let dib = record.get(22..)?;
            let (bmp, _) = wmf_inline_dib(dib)?;
            player.blit_dib(
                (dst_x, dst_y),
                (dst_w, dst_h),
                (src_x, src_y),
                (dst_w, dst_h),
                Some(&bmp),
                false,
                rop,
                None,
                pixmap,
            )?;
        }
        // META_TEXTOUT (0x0521): len@6(u16), string@8.., y, x after padded string
        0x0521 => {
            let len = usize::from(emf_u16(record, 6)?);
            if len == 0 || len > MAX_METAFILE_TEXT_CHARS {
                return None;
            }
            let padded = (len + 1) & !1;
            let bytes = record.get(8..8usize.checked_add(len)?)?;
            let text: String = bytes.iter().map(|&b| char::from(b)).collect();
            let coord_at = 8usize.checked_add(padded)?;
            let y = f64::from(emf_i16(record, coord_at)?);
            let x = f64::from(emf_i16(record, coord_at + 2)?);
            player.draw_text((x, y), &text, None, pixmap, fonts);
        }
        // META_EXTTEXTOUT (0x0a32): y@6, x@8, len@10(u16), fwOpts@12(u16), [rect@14..22 if ETO_OPAQUE|ETO_CLIPPED], string
        0x0a32 => {
            let y = f64::from(emf_i16(record, 6)?);
            let x = f64::from(emf_i16(record, 8)?);
            let len = usize::from(emf_u16(record, 10)?);
            if len > MAX_METAFILE_TEXT_CHARS {
                return None;
            }
            let opts = emf_u16(record, 12)?;
            let mut cursor = 14usize;
            if opts & 0x0006 != 0 {
                let left = f64::from(emf_i16(record, 14)?);
                let top = f64::from(emf_i16(record, 16)?);
                let right = f64::from(emf_i16(record, 18)?);
                let bottom = f64::from(emf_i16(record, 20)?);
                if opts & 0x0002 != 0 {
                    let mut pb = tiny_skia::PathBuilder::new();
                    player.add_polyline(
                        &mut pb,
                        &[(left, top), (right, top), (right, bottom), (left, bottom)],
                        true,
                    );
                    if let Some(path) = pb.finish() {
                        player.fill(&path, Some(player.state.bk_color), pixmap);
                    }
                }
                cursor = 22;
            }
            if len > 0 {
                let bytes = record.get(cursor..cursor.checked_add(len)?)?;
                let text: String = bytes.iter().map(|&b| char::from(b)).collect();
                player.draw_text((x, y), &text, None, pixmap, fonts);
            }
        }
        _ => {}
    }
    Some(())
}

/// Splits a packed WMF DIB (BITMAPINFOHEADER + optional palette/masks + pixel bits)
/// and decodes it via `emf_dib_pixmap`.
fn wmf_inline_dib(dib: &[u8]) -> Option<(tiny_skia::Pixmap, bool)> {
    let header = usize::try_from(emf_u32(dib, 0)?).ok()?;
    if header < 40 || header > dib.len() {
        return None;
    }
    let height = emf_i32(dib, 8)?;
    let depth = emf_u16(dib, 14)?;
    let compression = emf_u32(dib, 16)?;
    if matches!(compression, 4 | 5) {
        return Some((
            emf_dib_pixmap(dib.get(..header)?, dib.get(header..)?)?,
            height > 0,
        ));
    }
    let colors = emf_u32(dib, 32)?;
    let extra = if depth > 0 && depth <= 8 {
        let limit = 1u32 << depth;
        if colors > limit {
            return None;
        }
        (if colors == 0 { limit } else { colors }) as usize * 4
    } else if compression == 3 && header == 40 {
        12
    } else {
        0
    };
    let bits_offset = header.checked_add(extra)?;
    let info = dib.get(..bits_offset)?;
    let bits = dib.get(bits_offset..)?;
    Some((emf_dib_pixmap(info, bits)?, height > 0))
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
        10..=17 => EmfObject::Font(EmfFont::default()),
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
    emf_dib_pixmap_inner(info, bits, false)
}

fn decoded_image_to_pixmap(decoded: DecodedImage) -> Option<tiny_skia::Pixmap> {
    let bytes = emf_rgba_bytes(decoded.width, decoded.height)?;
    let pixels = bytes / 4;
    if decoded.is_jpeg {
        let mut jpeg = zune_jpeg::JpegDecoder::new(std::io::Cursor::new(&decoded.data));
        let samples = jpeg.decode().ok()?;
        let mut rgba = Vec::with_capacity(bytes);
        if samples.len() == pixels.checked_mul(3)? {
            for rgb in samples.chunks_exact(3) {
                rgba.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
            }
        } else if samples.len() == pixels {
            for &g in &samples {
                rgba.extend_from_slice(&[g, g, g, 255]);
            }
        } else {
            return None;
        }
        return tiny_skia::Pixmap::from_vec(
            rgba,
            tiny_skia::IntSize::from_wh(decoded.width, decoded.height)?,
        );
    }
    let mut rgba = Vec::with_capacity(bytes);
    if decoded.color_space == "DeviceRGB" {
        if let Some(alpha) = &decoded.alpha {
            for (rgb, &a) in decoded.data.chunks_exact(3).zip(alpha.iter()) {
                let c = tiny_skia::ColorU8::from_rgba(rgb[0], rgb[1], rgb[2], a).premultiply();
                rgba.extend_from_slice(&[c.red(), c.green(), c.blue(), c.alpha()]);
            }
        } else {
            for rgb in decoded.data.chunks_exact(3) {
                rgba.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
            }
        }
    } else if decoded.color_space == "DeviceGray" {
        if let Some(alpha) = &decoded.alpha {
            for (&g, &a) in decoded.data.iter().zip(alpha.iter()) {
                let c = tiny_skia::ColorU8::from_rgba(g, g, g, a).premultiply();
                rgba.extend_from_slice(&[c.red(), c.green(), c.blue(), c.alpha()]);
            }
        } else {
            for &g in &decoded.data {
                rgba.extend_from_slice(&[g, g, g, 255]);
            }
        }
    } else {
        return None;
    }
    tiny_skia::Pixmap::from_vec(
        rgba,
        tiny_skia::IntSize::from_wh(decoded.width, decoded.height)?,
    )
}

fn decode_dib_rle(
    bits: &[u8],
    palette: &[u8],
    width: usize,
    rows: usize,
    is_rle8: bool,
    bottom_up: bool,
) -> Option<Vec<u8>> {
    let mut rgba = vec![0u8; width.checked_mul(rows)?.checked_mul(4)?];
    let mut x = 0usize;
    let mut y = 0usize;
    let mut pos = 0usize;
    let put = |rgba: &mut [u8], x: usize, y: usize, index: u8| -> Option<()> {
        if x >= width || y >= rows {
            return Some(());
        }
        let dst_y = if bottom_up { rows - 1 - y } else { y };
        let at = (dst_y * width + x) * 4;
        let p = usize::from(index) * 4;
        let color = palette.get(p..p + 3)?;
        rgba[at] = color[2];
        rgba[at + 1] = color[1];
        rgba[at + 2] = color[0];
        rgba[at + 3] = 255;
        Some(())
    };
    while pos + 1 < bits.len() {
        let count = usize::from(bits[pos]);
        let val = bits[pos + 1];
        pos += 2;
        if count > 0 {
            if is_rle8 {
                for _ in 0..count {
                    put(&mut rgba, x, y, val)?;
                    x = x.saturating_add(1);
                }
            } else {
                let hi = val >> 4;
                let lo = val & 0x0f;
                for i in 0..count {
                    put(&mut rgba, x, y, if i % 2 == 0 { hi } else { lo })?;
                    x = x.saturating_add(1);
                }
            }
        } else {
            match val {
                0 => {
                    x = 0;
                    y = y.saturating_add(1);
                }
                1 => break,
                2 => {
                    let dx = usize::from(*bits.get(pos)?);
                    let dy = usize::from(*bits.get(pos + 1)?);
                    pos += 2;
                    x = x.saturating_add(dx);
                    y = y.saturating_add(dy);
                }
                abs_count => {
                    let n = usize::from(abs_count);
                    if is_rle8 {
                        let slice = bits.get(pos..pos.checked_add(n)?)?;
                        for &idx in slice {
                            put(&mut rgba, x, y, idx)?;
                            x = x.saturating_add(1);
                        }
                        pos = pos.checked_add((n + 1) & !1)?;
                    } else {
                        let byte_len = n.div_ceil(2);
                        let slice = bits.get(pos..pos.checked_add(byte_len)?)?;
                        for i in 0..n {
                            let b = slice[i / 2];
                            let idx = if i % 2 == 0 { b >> 4 } else { b & 0x0f };
                            put(&mut rgba, x, y, idx)?;
                            x = x.saturating_add(1);
                        }
                        pos = pos.checked_add((byte_len + 1) & !1)?;
                    }
                }
            }
        }
    }
    Some(rgba)
}

fn emf_dib_pixmap_inner(info: &[u8], bits: &[u8], keep_alpha: bool) -> Option<tiny_skia::Pixmap> {
    let header = usize::try_from(emf_u32(info, 0)?).ok()?;
    if header < 40 {
        return None;
    }
    info.get(..header)?;
    let compression = emf_u32(info, 16)?;
    if compression == 4 {
        let options = zune_jpeg::zune_core::options::DecoderOptions::default()
            .jpeg_set_out_colorspace(zune_jpeg::zune_core::colorspace::ColorSpace::RGBA);
        let mut dec = zune_jpeg::JpegDecoder::new_with_options(
            zune_jpeg::zune_core::bytestream::ZCursor::new(bits),
            options,
        );
        dec.decode_headers().ok()?;
        let (w, h) = dec.dimensions()?;
        let w_u32 = u32::try_from(w).ok()?;
        let h_u32 = u32::try_from(h).ok()?;
        emf_rgba_bytes(w_u32, h_u32)?;
        let rgba = dec.decode().ok()?;
        return tiny_skia::Pixmap::from_vec(rgba, tiny_skia::IntSize::from_wh(w_u32, h_u32)?);
    }
    if compression == 5 {
        return decoded_image_to_pixmap(decode_png(bits)?);
    }
    let (width, height) = (emf_i32(info, 4)?, emf_i32(info, 8)?);
    if width <= 0 || height == 0 || info.get(12..14)? != 1u16.to_le_bytes() {
        return None;
    }
    let (width, rows) = (width as u32, height.unsigned_abs());
    let bytes = emf_rgba_bytes(width, rows)?;
    let depth = u16::from_le_bytes(info.get(14..16)?.try_into().ok()?);
    let valid_combo = match compression {
        0 => matches!(depth, 1 | 4 | 8 | 16 | 24 | 32),
        1 => depth == 8,
        2 => depth == 4,
        3 => matches!(depth, 16 | 32),
        _ => false,
    };
    if !valid_combo {
        return None;
    }
    let mut masks = if depth == 16 {
        [0x7c00u32, 0x03e0, 0x001f]
    } else {
        [0x00ff0000u32, 0x0000ff00, 0x000000ff]
    };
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
    if matches!(compression, 1 | 2) {
        let rgba = decode_dib_rle(
            bits,
            palette,
            width as usize,
            rows as usize,
            compression == 1,
            height > 0,
        )?;
        return tiny_skia::Pixmap::from_vec(rgba, tiny_skia::IntSize::from_wh(width, rows)?);
    }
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
            let (rgb, a) = match depth {
                16 => {
                    let value = u32::from(emf_u16(line, x * 2)?);
                    (
                        masks.map(|mask| {
                            let shift = mask.trailing_zeros();
                            let max = mask >> shift;
                            (((u64::from((value & mask) >> shift) * 255) + u64::from(max) / 2)
                                / u64::from(max)) as u8
                        }),
                        255u8,
                    )
                }
                24 => ([line[x * 3 + 2], line[x * 3 + 1], line[x * 3]], 255u8),
                32 => {
                    let value = emf_u32(line, x * 4)?;
                    let a = if keep_alpha && compression == 0 {
                        (value >> 24) as u8
                    } else {
                        255u8
                    };
                    (
                        masks.map(|mask| {
                            let shift = mask.trailing_zeros();
                            let max = mask >> shift;
                            (((u64::from((value & mask) >> shift) * 255) + u64::from(max) / 2)
                                / u64::from(max)) as u8
                        }),
                        a,
                    )
                }
                _ => {
                    let bit = x * usize::from(depth);
                    let index = (line[bit / 8] >> (8 - usize::from(depth) - bit % 8))
                        & ((1u16 << depth) - 1) as u8;
                    let at = usize::from(index) * 4;
                    let color = palette.get(at..at + 3)?;
                    ([color[2], color[1], color[0]], 255u8)
                }
            };
            if a == 255 {
                rgba.extend_from_slice(&[rgb[0], rgb[1], rgb[2], 255]);
            } else {
                // AC_SRC_ALPHA 32-bpp DIBs already carry premultiplied RGB channels;
                // clamp each channel to alpha so tiny-skia's invariant holds without
                // premultiplying twice.
                rgba.extend_from_slice(&[rgb[0].min(a), rgb[1].min(a), rgb[2].min(a), a]);
            }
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
            Class::CouldNotDecode
        );
        assert_eq!(
            classify_image_draw(b"RIFF\x10\x00\x00\x00WEBP", "image/emf"),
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
        for (style, drawn) in [(1, true), (2, true), (5, false), (6, true), (7, false)] {
            assert_eq!(
                decode_image(
                    &fx281_records(vec![
                        fx281_record(&[38, 28, 1, style, 1, 0, 255]),
                        fx281_record(&[37, 12, 1]),
                        fx281_record(&[37, 12, 0x80000005]),
                        fx281_record(&[43, 24, 2, 2, 18, 18])
                    ]),
                    "image/emf"
                )
                .is_some(),
                drawn,
                "pen style {style}"
            );
        }
        // BS_HATCHED (2) renders a translucent hatch tint; BS_NULL (1) stays undrawn.
        for (brush_style, drawn) in [(2, true), (1, false)] {
            assert_eq!(
                decode_image(
                    &fx281_records(vec![
                        fx281_record(&[39, 24, 1, brush_style, 255, 0]),
                        fx281_record(&[37, 12, 1]),
                        fx281_record(&[37, 12, 0x80000008]),
                        fx281_record(&[43, 24, 2, 2, 18, 18])
                    ]),
                    "image/emf"
                )
                .is_some(),
                drawn,
                "brush style {brush_style}"
            );
        }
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
        for (style, brush, drawn) in [
            (0x10000, 0, true),
            (0x10001, 0, true),
            (0x10005, 0, false),
            (0x10000, 2, false),
        ] {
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
        // An IHDR declaring bit depth 16 over 8-bit rows. The inflated row bytes
        // are half what 16-bit rows require, so the ordinary decoder rejects it
        // as truncated and it never reaches the proof.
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
        // The bad Adler, truncated and mismatched depth-16 fixtures are invalid
        // ordinary decodes, absent here, and keep their old omission.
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

    #[test]
    fn fx496_decode_gif_opaque_and_transparent_and_reject_malformed() {
        // 1. Opaque 2x2 GIF89a with red/blue checkerboard via gif::Encoder.
        let mut opaque_buf = Vec::new();
        {
            let palette = [220, 40, 40, 40, 80, 220];
            let mut encoder = gif::Encoder::new(&mut opaque_buf, 2, 2, &palette).unwrap();
            let frame = gif::Frame::from_indexed_pixels(2, 2, vec![0, 1, 1, 0], None);
            encoder.write_frame(&frame).unwrap();
        }
        assert_eq!(
            classify_image_draw(&opaque_buf, "image/gif"),
            ImageDrawClass::Drawn
        );
        let decoded = decode_image(&opaque_buf, "image/gif").expect("opaque GIF decodes");
        assert_eq!((decoded.width, decoded.height), (2, 2));
        assert_eq!(decoded.color_space, "DeviceRGB");
        assert!(decoded.alpha.is_none());
        assert_eq!(&decoded.data[..6], &[220, 40, 40, 40, 80, 220]);

        // 2. Transparent 2x2 GIF89a (index 0 transparent).
        let mut trans_buf = Vec::new();
        {
            let palette = [0, 0, 0, 10, 200, 30];
            let mut encoder = gif::Encoder::new(&mut trans_buf, 2, 2, &palette).unwrap();
            let frame = gif::Frame::from_indexed_pixels(2, 2, vec![0, 1, 1, 0], Some(0));
            encoder.write_frame(&frame).unwrap();
        }
        let trans = decode_image(&trans_buf, "image/gif").expect("transparent GIF decodes");
        let alpha = trans.alpha.expect("transparent GIF emits SMask alpha");
        assert_eq!(alpha, vec![0, 255, 255, 0]);
        assert_eq!(&trans.data[3..6], &[10, 200, 30]);

        // 3. Sub-frame offset (1, 1) on a 3x3 canvas leaves border transparent.
        let mut sub_buf = Vec::new();
        {
            let palette = [0, 0, 0, 250, 120, 60];
            let mut encoder = gif::Encoder::new(&mut sub_buf, 3, 3, &palette).unwrap();
            let mut frame = gif::Frame::from_indexed_pixels(2, 2, vec![1, 1, 1, 1], None);
            frame.left = 1;
            frame.top = 1;
            encoder.write_frame(&frame).unwrap();
        }
        let sub = decode_image(&sub_buf, "image/gif").expect("sub-frame GIF decodes");
        assert_eq!((sub.width, sub.height), (3, 3));
        let sub_alpha = sub
            .alpha
            .expect("sub-frame GIF preserves canvas transparency");
        assert_eq!(sub_alpha, vec![0, 0, 0, 0, 255, 255, 0, 255, 255]);
        assert_eq!(&sub.data[4 * 3..4 * 3 + 3], &[250, 120, 60]);

        // 4. Oversized GIF (> 16 MP logical screen) is rejected without decoding.
        let mut huge_gif = b"GIF89a".to_vec();
        huge_gif.extend_from_slice(&5000u16.to_le_bytes());
        huge_gif.extend_from_slice(&5000u16.to_le_bytes());
        huge_gif.extend_from_slice(&[0, 0, 0, 0x3B]);
        assert!(decode_image(&huge_gif, "image/gif").is_none());

        // 5. Malformed GIF returns CouldNotDecode / None without panicking.
        assert_eq!(
            classify_image_draw(b"GIF89a\x02\x00\x02\x00", "image/gif"),
            ImageDrawClass::CouldNotDecode
        );
        assert!(decode_image(b"GIF89a\x02\x00\x02\x00", "image/gif").is_none());
    }

    #[test]
    fn fx496_decode_png_1_2_4_16_bit_and_interlaced() {
        let make_png = |w: u32,
                        h: u32,
                        bit_depth: u8,
                        color_type: u8,
                        interlace: u8,
                        plte: Option<&[u8]>,
                        trns: Option<&[u8]>,
                        scanlines: &[u8]|
         -> Vec<u8> {
            fn chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
                let mut out = Vec::new();
                out.extend_from_slice(&(body.len() as u32).to_be_bytes());
                out.extend_from_slice(kind);
                out.extend_from_slice(body);
                out.extend_from_slice(&0u32.to_be_bytes());
                out
            }
            let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
            let mut ihdr = Vec::new();
            ihdr.extend_from_slice(&w.to_be_bytes());
            ihdr.extend_from_slice(&h.to_be_bytes());
            ihdr.extend_from_slice(&[bit_depth, color_type, 0, 0, interlace]);
            out.extend_from_slice(&chunk(b"IHDR", &ihdr));
            if let Some(p) = plte {
                out.extend_from_slice(&chunk(b"PLTE", p));
            }
            if let Some(t) = trns {
                out.extend_from_slice(&chunk(b"tRNS", t));
            }
            let idat = miniz_oxide::deflate::compress_to_vec_zlib(scanlines, 6);
            out.extend_from_slice(&chunk(b"IDAT", &idat));
            out.extend_from_slice(&chunk(b"IEND", &[]));
            out
        };

        // 1-bit grayscale 3x2: row 0 = [1,0,1] (0b1010_0000), row 1 = [0,1,0] (0b0100_0000)
        let png1 = make_png(3, 2, 1, 0, 0, None, None, &[0, 0b1010_0000, 0, 0b0100_0000]);
        let d1 = decode_image(&png1, "image/png").expect("1-bit grayscale PNG decodes");
        assert_eq!(d1.color_space, "DeviceGray");
        assert_eq!(d1.data, vec![255, 0, 255, 0, 255, 0]);
        assert!(try_pdf_png_stream(&png1, &d1).is_none());

        // 2-bit grayscale 4x1: samples [0, 1, 2, 3] => [0, 85, 170, 255]
        let png2 = make_png(4, 1, 2, 0, 0, None, None, &[0, 0b00_01_10_11]);
        let d2 = decode_image(&png2, "image/png").expect("2-bit grayscale PNG decodes");
        assert_eq!(d2.data, vec![0, 85, 170, 255]);

        // 4-bit indexed 2x1 with tRNS: indices [0, 1] -> palette RGB + alpha [0, 255]
        let png4 = make_png(
            2,
            1,
            4,
            3,
            0,
            Some(&[10, 20, 30, 200, 150, 100]),
            Some(&[0, 255]),
            &[0, 0x01],
        );
        let d4 = decode_image(&png4, "image/png").expect("4-bit indexed PNG decodes");
        assert_eq!(d4.color_space, "DeviceRGB");
        assert_eq!(d4.data, vec![10, 20, 30, 200, 150, 100]);
        assert_eq!(d4.alpha, Some(vec![0, 255]));

        // 16-bit RGBA 2x1: pixel0=(0xAA11, 0xBB22, 0xCC33, 0xFF00), pixel1=(0x1100, 0x2200, 0x3300, 0x8000)
        let png16 = make_png(
            2,
            1,
            16,
            6,
            0,
            None,
            None,
            &[
                0, 0xAA, 0x11, 0xBB, 0x22, 0xCC, 0x33, 0xFF, 0x00, 0x11, 0x00, 0x22, 0x00, 0x33,
                0x00, 0x80, 0x00,
            ],
        );
        let d16 = decode_image(&png16, "image/png").expect("16-bit RGBA PNG decodes");
        assert_eq!(d16.color_space, "DeviceRGB");
        assert_eq!(d16.data, vec![0xAA, 0xBB, 0xCC, 0x11, 0x22, 0x33]);
        assert_eq!(d16.alpha, Some(vec![0xFF, 0x80]));

        // Adam7 interlaced 1-bit grayscale 2x2:
        // Pass 1 (0,0): [1] -> 0x80; Pass 2..4 empty; Pass 5 (0,1): empty; Pass 6 (1,0): [0] -> 0x00;
        // Pass 7 (0..2, 1): [0, 1] -> 0x40.
        let adam7_1 = make_png(2, 2, 1, 0, 1, None, None, &[0, 0x80, 0, 0x00, 0, 0x40]);
        let da1 = decode_image(&adam7_1, "image/png").expect("Adam7 1-bit PNG decodes");
        assert_eq!(da1.color_space, "DeviceGray");
        assert_eq!(da1.data, vec![255, 0, 0, 255]);

        // Adam7 interlaced 16-bit RGB 2x2 with a 2-pixel Sub-filtered row (filter=1, bpp=6):
        // Pass 1 (0,0): filter 0, (0x1000, 0x2000, 0x3000)
        // Pass 6 (1,0): filter 0, (0x4000, 0x5000, 0x6000)
        // Pass 7 (0..2, 1): filter 1 (Sub, bpp=6):
        //   pixel (0,1) = (0x1011, 0x2022, 0x3033)
        //   pixel (1,1) raw delta = (0x0102, 0x0304, 0x0506) -> with bpp=6 reconstructs (0x1113, 0x2326, 0x3539)
        //   (if bpp were mistakenly 3 instead of 6, byte 6 would add byte 3=0x22 instead of byte 0=0x10 -> 0x23 != 0x11).
        let adam7_16 = make_png(
            2,
            2,
            16,
            2,
            1,
            None,
            None,
            &[
                0, 0x10, 0x00, 0x20, 0x00, 0x30, 0x00, // Pass 1
                0, 0x40, 0x00, 0x50, 0x00, 0x60, 0x00, // Pass 6
                1, 0x10, 0x11, 0x20, 0x22, 0x30, 0x33, 0x01, 0x02, 0x03, 0x04, 0x05,
                0x06, // Pass 7
            ],
        );
        let da16 = decode_image(&adam7_16, "image/png").expect("Adam7 16-bit RGB PNG decodes");
        assert_eq!(da16.color_space, "DeviceRGB");
        assert_eq!(
            da16.data,
            vec![
                0x10, 0x20, 0x30, 0x40, 0x50, 0x60, 0x10, 0x20, 0x30, 0x11, 0x23, 0x35
            ]
        );

        // Invalid combination (color_type=2 RGB with bit_depth=4) must return None.
        let invalid = make_png(2, 1, 4, 2, 0, None, None, &[0, 0, 0, 0]);
        assert!(decode_image(&invalid, "image/png").is_none());
    }

    #[test]
    fn fx512_emf_dashed_pens_hatched_brushes_arcs_polydraw_gradient_bitblt_and_hires() {
        // 1. Custom userstyle dashed pen (EMR_EXTCREATEPEN with style 0x10007 and 2 dashes).
        let custom_pen = fx281_record(&[
            95,
            60,
            1,
            0,
            0,
            0,
            0,
            0x10007,
            2,
            0,
            0x0000_00FF,
            0,
            2,
            4,
            2,
        ]);
        let emf_dash = fx281_records(vec![
            custom_pen,
            fx281_record(&[37, 12, 1]),
            fx281_record(&[27, 16, 1, 10]),
            fx281_record(&[54, 16, 19, 10]),
        ]);
        assert!(decode_image(&emf_dash, "image/emf").is_some());

        // 2. EMR_ARC (45), EMR_CHORD (46), EMR_PIE (47), EMR_ARCTO (55).
        for kind in [45, 46, 47, 55] {
            let arc = fx281_record(&[kind, 40, 2, 2, 18, 18, 18, 10, 10, 2]);
            let emf = fx281_records(vec![
                fx281_record(&[39, 24, 1, 0, 0x00FF_0000, 0]),
                fx281_record(&[37, 12, 1]),
                arc,
            ]);
            assert!(decode_image(&emf, "image/emf").is_some(), "arc kind {kind}");
        }

        // 3. EMR_POLYDRAW16 (92): 3 points (MOVETO, LINETO, LINETO|CLOSEFIGURE).
        let mut pd = fx281_record(&[92, 0, 0, 0, 20, 20, 3]);
        for (x, y) in [(2i16, 2i16), (18, 2), (10, 18)] {
            pd.extend(x.to_le_bytes());
            pd.extend(y.to_le_bytes());
        }
        pd.extend_from_slice(&[0x06, 0x02, 0x03, 0x00]); // padded to 4-byte boundary
        let pd_len = pd.len() as u32;
        pd[4..8].copy_from_slice(&pd_len.to_le_bytes());
        assert!(decode_image(&fx281_records(vec![pd]), "image/emf").is_some());

        // 4. EMR_GRADIENTFILL (118) horizontal gradient red -> blue.
        let mut gf = fx281_record(&[118, 0, 0, 0, 20, 20, 2, 1, 0]);
        // vertex 0: (2, 2), red=0xFF00, green=0, blue=0, alpha=0
        gf.extend(2i32.to_le_bytes());
        gf.extend(2i32.to_le_bytes());
        gf.extend(0xFF00u16.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        // vertex 1: (18, 18), red=0, green=0, blue=0xFF00, alpha=0
        gf.extend(18i32.to_le_bytes());
        gf.extend(18i32.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        gf.extend(0xFF00u16.to_le_bytes());
        gf.extend(0u16.to_le_bytes());
        // GRADIENT_RECT (0, 1)
        gf.extend(0u32.to_le_bytes());
        gf.extend(1u32.to_le_bytes());
        let gf_len = gf.len() as u32;
        gf[4..8].copy_from_slice(&gf_len.to_le_bytes());
        assert!(decode_image(&fx281_records(vec![gf]), "image/emf").is_some());

        // 5. EMR_BITBLT (76) with 16-bpp RGB555 DIB and EMR_ALPHABLEND (114) with 32-bpp alpha DIB.
        let mut bmi16 = vec![0u8; 40];
        bmi16[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi16[4..8].copy_from_slice(&2i32.to_le_bytes());
        bmi16[8..12].copy_from_slice(&(-2i32).to_le_bytes());
        bmi16[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi16[14..16].copy_from_slice(&16u16.to_le_bytes());
        let red555 = 0x7C00u16.to_le_bytes();
        let bits16 = [
            red555[0], red555[1], red555[0], red555[1], red555[0], red555[1], red555[0], red555[1],
        ];
        let mut bitblt = vec![0u8; 100];
        bitblt[0..4].copy_from_slice(&76u32.to_le_bytes());
        bitblt[24..28].copy_from_slice(&2i32.to_le_bytes());
        bitblt[28..32].copy_from_slice(&2i32.to_le_bytes());
        bitblt[32..36].copy_from_slice(&8i32.to_le_bytes());
        bitblt[36..40].copy_from_slice(&8i32.to_le_bytes());
        bitblt[40..44].copy_from_slice(&0x00CC_0020u32.to_le_bytes());
        bitblt[84..88].copy_from_slice(&100u32.to_le_bytes());
        bitblt[88..92].copy_from_slice(&(bmi16.len() as u32).to_le_bytes());
        bitblt[92..96].copy_from_slice(&((100 + bmi16.len()) as u32).to_le_bytes());
        bitblt[96..100].copy_from_slice(&(bits16.len() as u32).to_le_bytes());
        bitblt.extend_from_slice(&bmi16);
        bitblt.extend_from_slice(&bits16);
        let blt_len = bitblt.len() as u32;
        bitblt[4..8].copy_from_slice(&blt_len.to_le_bytes());
        let dec_blt = decode_image(&fx281_records(vec![bitblt]), "image/emf")
            .expect("EMR_BITBLT with 16bpp DIB must decode");
        assert!(
            dec_blt
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 200 && c[1] < 20)
        );

        // 6. Extended DIB formats: RLE8, RLE4 and BI_PNG.
        let mut bmi_rle8 = vec![0u8; 40 + 8];
        bmi_rle8[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi_rle8[4..8].copy_from_slice(&2i32.to_le_bytes());
        bmi_rle8[8..12].copy_from_slice(&2i32.to_le_bytes());
        bmi_rle8[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi_rle8[14..16].copy_from_slice(&8u16.to_le_bytes());
        bmi_rle8[16..20].copy_from_slice(&1u32.to_le_bytes()); // BI_RLE8
        bmi_rle8[32..36].copy_from_slice(&2u32.to_le_bytes());
        bmi_rle8[40..44].copy_from_slice(&[0, 255, 0, 0]); // idx 0 = green
        bmi_rle8[44..48].copy_from_slice(&[255, 0, 0, 0]); // idx 1 = blue
        let rle8_bits = [2, 0, 0, 0, 2, 1, 0, 1]; // row0=green, row1=blue, EOF
        let rle8_pix = emf_dib_pixmap(&bmi_rle8, &rle8_bits).expect("RLE8 DIB must decode");
        assert_eq!(rle8_pix.pixel(0, 0).unwrap().blue(), 255); // bottom-up: row1 is top
        assert_eq!(rle8_pix.pixel(0, 1).unwrap().green(), 255);

        let (png_bytes, _) = fx281_png(2, 2, 2, false, false);
        let mut bmi_png = vec![0u8; 40];
        bmi_png[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi_png[4..8].copy_from_slice(&2i32.to_le_bytes());
        bmi_png[8..12].copy_from_slice(&2i32.to_le_bytes());
        bmi_png[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi_png[16..20].copy_from_slice(&5u32.to_le_bytes()); // BI_PNG
        assert!(emf_dib_pixmap(&bmi_png, &png_bytes).is_some());

        // 7. Hi-res printer-DC EMF (6000x4000) downscales cleanly into <=2048px while
        //    100001x100001 remains rejected.
        let hires = fx281_rectangle_emf(6000, 4000);
        let dec_hires = decode_image(&hires, "image/emf").expect("6000x4000 EMF must downscale");
        assert!(dec_hires.width <= 2048 && dec_hires.height <= 2048);
        assert!(decode_image(&fx281_rectangle_emf(100_001, 100_001), "image/emf").is_none());

        // 8. Gzipped EMZ wrapper decodes transparently.
        let raw_emf = fx281_rectangle_emf(120, 80);
        let compressed = miniz_oxide::deflate::compress_to_vec(&raw_emf, 6);
        let mut emz = vec![0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 255];
        emz.extend_from_slice(&compressed);
        emz.extend_from_slice(&0u32.to_le_bytes());
        emz.extend_from_slice(&(raw_emf.len() as u32).to_le_bytes());
        assert_eq!(
            crate::classify_image_draw(&emz, "image/x-emf"),
            crate::ImageDrawClass::Drawn
        );
        assert!(decode_image(&emz, "image/x-emf").is_some());
    }

    #[test]
    fn fx512_wmf_placeable_standard_and_emf_text_with_fonts_decode() {
        // 1. Aldus Placeable WMF with red brush + rectangle + blue line.
        let mut wmf = Vec::new();
        wmf.extend_from_slice(&0x9AC6_CDD7u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        wmf.extend_from_slice(&0i16.to_le_bytes());
        wmf.extend_from_slice(&0i16.to_le_bytes());
        wmf.extend_from_slice(&1440i16.to_le_bytes());
        wmf.extend_from_slice(&1440i16.to_le_bytes());
        wmf.extend_from_slice(&1440u16.to_le_bytes()); // 96x96 px
        wmf.extend_from_slice(&0u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_HEADER (18 bytes)
        wmf.extend_from_slice(&[1, 0, 9, 0, 0, 3]);
        wmf.extend_from_slice(&40u32.to_le_bytes());
        wmf.extend_from_slice(&2u16.to_le_bytes());
        wmf.extend_from_slice(&8u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_CREATEBRUSHINDIRECT (0x02fc): 7 words (14 bytes), style=0, red=0x000000FF, hatch=0
        wmf.extend_from_slice(&7u32.to_le_bytes());
        wmf.extend_from_slice(&0x02FCu16.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        wmf.extend_from_slice(&0x0000_00FFu32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_SELECTOBJECT (0x012d): slot 0
        wmf.extend_from_slice(&4u32.to_le_bytes());
        wmf.extend_from_slice(&0x012Du16.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_RECTANGLE (0x041b): bottom=1200, right=1200, top=200, left=200
        wmf.extend_from_slice(&7u32.to_le_bytes());
        wmf.extend_from_slice(&0x041Bu16.to_le_bytes());
        wmf.extend_from_slice(&1200i16.to_le_bytes());
        wmf.extend_from_slice(&1200i16.to_le_bytes());
        wmf.extend_from_slice(&200i16.to_le_bytes());
        wmf.extend_from_slice(&200i16.to_le_bytes());
        // META_EOF
        wmf.extend_from_slice(&3u32.to_le_bytes());
        wmf.extend_from_slice(&0x0000u16.to_le_bytes());

        assert_eq!(
            crate::classify_image_draw(&wmf, "image/wmf"),
            crate::ImageDrawClass::Drawn
        );
        let dec_wmf = decode_image(&wmf, "image/wmf").expect("placeable WMF must decode");
        assert!(
            dec_wmf
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 200 && c[1] < 20)
        );

        // 2. EMF EMR_EXTTEXTOUTW (84) with ETO_OPAQUE background and font outline rendering.
        let mut txt = vec![0u8; 76];
        txt[0..4].copy_from_slice(&84u32.to_le_bytes());
        txt[36..40].copy_from_slice(&2i32.to_le_bytes()); // ref x
        txt[40..44].copy_from_slice(&2i32.to_le_bytes()); // ref y
        txt[44..48].copy_from_slice(&2u32.to_le_bytes()); // nChars = 2 ("Hi")
        txt[48..52].copy_from_slice(&76u32.to_le_bytes()); // offString = 76
        txt[52..56].copy_from_slice(&0x0002u32.to_le_bytes()); // ETO_OPAQUE
        txt[56..60].copy_from_slice(&1i32.to_le_bytes());
        txt[60..64].copy_from_slice(&1i32.to_le_bytes());
        txt[64..68].copy_from_slice(&18i32.to_le_bytes());
        txt[68..72].copy_from_slice(&18i32.to_le_bytes());
        txt.extend_from_slice(&(b'H' as u16).to_le_bytes());
        txt.extend_from_slice(&(b'i' as u16).to_le_bytes());
        let txt_len = txt.len() as u32;
        txt[4..8].copy_from_slice(&txt_len.to_le_bytes());
        let emf_txt = fx281_records(vec![
            fx281_record(&[25, 12, 0x0000_FF00]), // SETBKCOLOR green
            txt,
        ]);
        let dec_txt =
            decode_image(&emf_txt, "image/emf").expect("EMR_EXTTEXTOUTW opaque must draw");
        assert!(dec_txt.data.chunks_exact(3).any(|c| c[1] > 200));

        // 3. EMR_EXTTEXTOUTW with real FontData (no ETO_OPAQUE) exercises draw_text glyph outlines,
        //    and classify_image_draw_with_fonts agrees with decode_image_with_fonts.
        let mut txt_glyphs = vec![0u8; 76];
        txt_glyphs[0..4].copy_from_slice(&84u32.to_le_bytes());
        txt_glyphs[36..40].copy_from_slice(&2i32.to_le_bytes());
        txt_glyphs[40..44].copy_from_slice(&2i32.to_le_bytes());
        txt_glyphs[44..48].copy_from_slice(&1u32.to_le_bytes());
        txt_glyphs[48..52].copy_from_slice(&76u32.to_le_bytes());
        txt_glyphs.extend_from_slice(&(b'A' as u16).to_le_bytes());
        txt_glyphs.extend_from_slice(&[0, 0]);
        let tg_len = txt_glyphs.len() as u32;
        txt_glyphs[4..8].copy_from_slice(&tg_len.to_le_bytes());
        let emf_glyphs = fx281_records(vec![
            fx281_record(&[24, 12, 0x0000_00FF]), // SETTEXTCOLOR red
            txt_glyphs,
        ]);
        let (family, font_bytes) = oxml_layout::bundled_fonts::bundled_font_data()[0];
        let font_list = vec![oxml_layout::FontData {
            id: oxml_layout::FontId(0),
            family: family.to_owned(),
            data: std::sync::Arc::from(font_bytes),
            face_index: 0,
            bold: false,
            italic: false,
            synthetic_bold: false,
            synthetic_italic: false,
            variations: Vec::new(),
        }];
        assert_eq!(
            crate::classify_image_draw_with_fonts(&emf_glyphs, "image/emf", &font_list),
            crate::ImageDrawClass::Drawn
        );
        let dec_glyphs = decode_image_with_fonts(&emf_glyphs, "image/emf", &font_list)
            .expect("EMR_EXTTEXTOUTW with bundled font must paint glyph pixels");
        assert!(
            dec_glyphs
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 180 && c[2] < 40)
        );

        // 4. EMR_ALPHABLEND (114) with AC_SRC_ALPHA premultiplied 50% red (128,0,0,128)
        //    over white must composite once to ~(255, 127, 127), not double-premultiplied (191, 127, 127).
        let mut bmi32 = vec![0u8; 40];
        bmi32[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi32[4..8].copy_from_slice(&2i32.to_le_bytes());
        bmi32[8..12].copy_from_slice(&(-2i32).to_le_bytes());
        bmi32[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi32[14..16].copy_from_slice(&32u16.to_le_bytes());
        let mut bits32 = Vec::new();
        for _ in 0..4 {
            bits32.extend_from_slice(&[0u8, 0, 128, 128]); // BGRA premultiplied 50% red
        }
        let mut ab = vec![0u8; 108];
        ab[0..4].copy_from_slice(&114u32.to_le_bytes());
        ab[24..28].copy_from_slice(&2i32.to_le_bytes());
        ab[28..32].copy_from_slice(&2i32.to_le_bytes());
        ab[32..36].copy_from_slice(&10i32.to_le_bytes());
        ab[36..40].copy_from_slice(&10i32.to_le_bytes());
        ab[40..44].copy_from_slice(&0x01FF_0000u32.to_le_bytes()); // AC_SRC_ALPHA=1, SCA=255
        ab[84..88].copy_from_slice(&108u32.to_le_bytes());
        ab[88..92].copy_from_slice(&(bmi32.len() as u32).to_le_bytes());
        ab[92..96].copy_from_slice(&((108 + bmi32.len()) as u32).to_le_bytes());
        ab[96..100].copy_from_slice(&(bits32.len() as u32).to_le_bytes());
        ab[100..104].copy_from_slice(&2i32.to_le_bytes());
        ab[104..108].copy_from_slice(&2i32.to_le_bytes());
        ab.extend_from_slice(&bmi32);
        ab.extend_from_slice(&bits32);
        let ab_len = ab.len() as u32;
        ab[4..8].copy_from_slice(&ab_len.to_le_bytes());
        let emf_ab = fx281_records(vec![
            fx281_record(&[37, 12, 0x8000_0000]), // WHITE_BRUSH
            fx281_record(&[37, 12, 0x8000_0008]), // NULL_PEN
            fx281_record(&[43, 24, 0, 0, 20, 20]),
            ab,
        ]);
        let dec_ab = decode_image(&emf_ab, "image/emf").expect("EMR_ALPHABLEND must decode");
        let mid_idx = ((dec_ab.height / 3) * dec_ab.width + dec_ab.width / 3) as usize * 3;
        assert!(
            dec_ab.data[mid_idx] >= 250 && (120..=135).contains(&dec_ab.data[mid_idx + 1]),
            "AC_SRC_ALPHA premultiplied 50% red over white must yield ~(255,127,127), got {:?}",
            &dec_ab.data[mid_idx..mid_idx + 3]
        );

        // 5. EMR_STRETCHBLT (77) uses top-down ySrc on bottom-up DIBs and rejects DIB_PAL_COLORS.
        let (bu_info, bu_bits) = fx281_dib(32, true); // top row (y=0)=red, bottom row (y=1)=blue
        let make_stretchblt = |usage: u32| {
            let mut sb = vec![0u8; 108];
            sb[0..4].copy_from_slice(&77u32.to_le_bytes());
            sb[24..28].copy_from_slice(&2i32.to_le_bytes());
            sb[28..32].copy_from_slice(&2i32.to_le_bytes());
            sb[32..36].copy_from_slice(&10i32.to_le_bytes());
            sb[36..40].copy_from_slice(&10i32.to_le_bytes());
            sb[40..44].copy_from_slice(&0x00CC_0020u32.to_le_bytes());
            sb[48..52].copy_from_slice(&0i32.to_le_bytes()); // ySrc = 0 (top row = red)
            sb[80..84].copy_from_slice(&usage.to_le_bytes());
            sb[84..88].copy_from_slice(&108u32.to_le_bytes());
            sb[88..92].copy_from_slice(&(bu_info.len() as u32).to_le_bytes());
            sb[92..96].copy_from_slice(&((108 + bu_info.len()) as u32).to_le_bytes());
            sb[96..100].copy_from_slice(&(bu_bits.len() as u32).to_le_bytes());
            sb[100..104].copy_from_slice(&2i32.to_le_bytes());
            sb[104..108].copy_from_slice(&1i32.to_le_bytes()); // top 1 row only
            sb.extend_from_slice(&bu_info);
            sb.extend_from_slice(&bu_bits);
            let len = sb.len() as u32;
            sb[4..8].copy_from_slice(&len.to_le_bytes());
            sb
        };
        let dec_sb = decode_image(&fx281_records(vec![make_stretchblt(0)]), "image/emf")
            .expect("EMR_STRETCHBLT DIB_RGB_COLORS must decode");
        assert!(dec_sb.data.chunks_exact(3).any(|c| c[0] > 200 && c[2] < 20));
        assert!(!dec_sb.data.chunks_exact(3).any(|c| c[2] > 200 && c[0] < 20));
        assert!(
            decode_image(&fx281_records(vec![make_stretchblt(1)]), "image/emf").is_none(),
            "EMR_STRETCHBLT must reject DIB_PAL_COLORS"
        );

        // 6. EMR_FILLRGN (71) maps logical coords through world transform and EMR_FRAMERGN (72) handles i32::MIN safely.
        let mut rgn = vec![0u8; 32 + 16];
        rgn[0..4].copy_from_slice(&32u32.to_le_bytes());
        rgn[4..8].copy_from_slice(&1u32.to_le_bytes());
        rgn[8..12].copy_from_slice(&1u32.to_le_bytes());
        rgn[32..36].copy_from_slice(&0i32.to_le_bytes());
        rgn[36..40].copy_from_slice(&0i32.to_le_bytes());
        rgn[40..44].copy_from_slice(&4i32.to_le_bytes());
        rgn[44..48].copy_from_slice(&4i32.to_le_bytes());
        let mut fillrgn = fx281_record(&[71, 0, 0, 0, 20, 20, rgn.len() as u32, 0x8000_0004]);
        fillrgn.extend_from_slice(&rgn);
        let fr_len = fillrgn.len() as u32;
        fillrgn[4..8].copy_from_slice(&fr_len.to_le_bytes());
        // Translate world transform by (+12, +12) so logical (0..4, 0..4) lands at (12..16, 12..16).
        let set_xform = fx281_record(&[
            35,
            32,
            1.0f32.to_bits(),
            0.0f32.to_bits(),
            0.0f32.to_bits(),
            1.0f32.to_bits(),
            12.0f32.to_bits(),
            12.0f32.to_bits(),
        ]);
        let dec_rgn = decode_image(&fx281_records(vec![set_xform, fillrgn]), "image/emf")
            .expect("EMR_FILLRGN with world transform must decode");
        let alpha_rgn = dec_rgn.alpha.as_ref().expect("partial fill has alpha");
        let w_rgn = dec_rgn.width as usize;
        // Origin (2,2) scaled should be transparent while translated (14,14) scaled should be opaque.
        assert_eq!(
            alpha_rgn[(dec_rgn.height as usize / 10) * w_rgn + w_rgn / 10],
            0
        );
        assert_eq!(
            alpha_rgn[(dec_rgn.height as usize * 7 / 10) * w_rgn + w_rgn * 7 / 10],
            255
        );
        let mut framergn_min = fx281_record(&[
            72,
            0,
            0,
            0,
            20,
            20,
            rgn.len() as u32,
            0x8000_0004,
            i32::MIN as u32,
            1,
        ]);
        framergn_min.extend_from_slice(&rgn);
        let fm_len = framergn_min.len() as u32;
        framergn_min[4..8].copy_from_slice(&fm_len.to_le_bytes());
        assert!(decode_image(&fx281_records(vec![framergn_min]), "image/emf").is_some());

        // 7. BI_RLE4 and 16-bpp BI_BITFIELDS (RGB565) DIB decoding.
        let mut bmi_rle4 = vec![0u8; 40 + 8];
        bmi_rle4[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi_rle4[4..8].copy_from_slice(&2i32.to_le_bytes());
        bmi_rle4[8..12].copy_from_slice(&(-2i32).to_le_bytes());
        bmi_rle4[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi_rle4[14..16].copy_from_slice(&4u16.to_le_bytes());
        bmi_rle4[16..20].copy_from_slice(&2u32.to_le_bytes()); // BI_RLE4
        bmi_rle4[32..36].copy_from_slice(&2u32.to_le_bytes());
        bmi_rle4[40..44].copy_from_slice(&[0, 0, 255, 0]); // idx 0 = red
        bmi_rle4[44..48].copy_from_slice(&[255, 0, 0, 0]); // idx 1 = blue
        let rle4_pix = emf_dib_pixmap(&bmi_rle4, &[2, 0x01, 0, 0, 2, 0x10, 0, 1])
            .expect("RLE4 DIB must decode");
        assert_eq!(rle4_pix.pixel(0, 0).unwrap().red(), 255);
        assert_eq!(rle4_pix.pixel(1, 0).unwrap().blue(), 255);

        let mut bmi565 = vec![0u8; 40 + 12];
        bmi565[0..4].copy_from_slice(&40u32.to_le_bytes());
        bmi565[4..8].copy_from_slice(&1i32.to_le_bytes());
        bmi565[8..12].copy_from_slice(&(-1i32).to_le_bytes());
        bmi565[12..14].copy_from_slice(&1u16.to_le_bytes());
        bmi565[14..16].copy_from_slice(&16u16.to_le_bytes());
        bmi565[16..20].copy_from_slice(&3u32.to_le_bytes()); // BI_BITFIELDS
        bmi565[40..44].copy_from_slice(&0xF800u32.to_le_bytes());
        bmi565[44..48].copy_from_slice(&0x07E0u32.to_le_bytes());
        bmi565[48..52].copy_from_slice(&0x001Fu32.to_le_bytes());
        let green565 = 0x07E0u16.to_le_bytes();
        let pix565 = emf_dib_pixmap(&bmi565, &[green565[0], green565[1], 0, 0])
            .expect("16bpp BI_BITFIELDS must decode");
        assert_eq!(pix565.pixel(0, 0).unwrap().green(), 255);

        // 8. Standard non-placeable WMF with MM_ANISOTROPIC and no META_SETVIEWPORTEXT, plus WMZ.
        let mut std_wmf = Vec::new();
        std_wmf.extend_from_slice(&[1, 0, 9, 0, 0, 3]);
        std_wmf.extend_from_slice(&32u32.to_le_bytes());
        std_wmf.extend_from_slice(&1u16.to_le_bytes());
        std_wmf.extend_from_slice(&7u32.to_le_bytes());
        std_wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_SETMAPMODE (0x0103): MM_ANISOTROPIC (8)
        std_wmf.extend_from_slice(&4u32.to_le_bytes());
        std_wmf.extend_from_slice(&0x0103u16.to_le_bytes());
        std_wmf.extend_from_slice(&8u16.to_le_bytes());
        // META_SETWINDOWEXT (0x020c): y=100, x=100
        std_wmf.extend_from_slice(&5u32.to_le_bytes());
        std_wmf.extend_from_slice(&0x020Cu16.to_le_bytes());
        std_wmf.extend_from_slice(&100i16.to_le_bytes());
        std_wmf.extend_from_slice(&100i16.to_le_bytes());
        // META_RECTANGLE (0x041b): bottom=90, right=90, top=10, left=10
        std_wmf.extend_from_slice(&7u32.to_le_bytes());
        std_wmf.extend_from_slice(&0x041Bu16.to_le_bytes());
        std_wmf.extend_from_slice(&90i16.to_le_bytes());
        std_wmf.extend_from_slice(&90i16.to_le_bytes());
        std_wmf.extend_from_slice(&10i16.to_le_bytes());
        std_wmf.extend_from_slice(&10i16.to_le_bytes());
        // META_EOF
        std_wmf.extend_from_slice(&3u32.to_le_bytes());
        std_wmf.extend_from_slice(&0x0000u16.to_le_bytes());
        let dec_std = decode_image(&std_wmf, "image/wmf").expect("standard WMF must decode");
        assert!(dec_std.width >= 100 && dec_std.height >= 100);
        // Center pixel must be filled (proves MM_ANISOTROPIC did not collapse to 1x1 viewport).
        let center_idx = ((dec_std.height / 2) * dec_std.width + dec_std.width / 2) as usize;
        assert_eq!(
            dec_std.alpha.as_ref().map_or(255, |a| a[center_idx]),
            255,
            "standard WMF rectangle center must be opaque"
        );

        // 9. WMF NOP ROP (0x00AA0029) must not mark empty WMF as drawn, and wmf_inline_dib
        //    must decode BI_PNG with biBitCount == 0 without skipping 4 bytes.
        let (png_wmf, _) = fx281_png(2, 2, 2, false, false);
        let mut inline_png_dib = vec![0u8; 40];
        inline_png_dib[0..4].copy_from_slice(&40u32.to_le_bytes());
        inline_png_dib[4..8].copy_from_slice(&2i32.to_le_bytes());
        inline_png_dib[8..12].copy_from_slice(&2i32.to_le_bytes());
        inline_png_dib[12..14].copy_from_slice(&1u16.to_le_bytes());
        inline_png_dib[14..16].copy_from_slice(&0u16.to_le_bytes()); // biBitCount = 0
        inline_png_dib[16..20].copy_from_slice(&5u32.to_le_bytes()); // BI_PNG
        inline_png_dib.extend_from_slice(&png_wmf);
        assert!(wmf_inline_dib(&inline_png_dib).is_some());

        let mut nop_wmf = Vec::new();
        nop_wmf.extend_from_slice(&[1, 0, 9, 0, 0, 3]);
        nop_wmf.extend_from_slice(&64u32.to_le_bytes());
        nop_wmf.extend_from_slice(&0u16.to_le_bytes());
        nop_wmf.extend_from_slice(&40u32.to_le_bytes());
        nop_wmf.extend_from_slice(&0u16.to_le_bytes());
        nop_wmf.extend_from_slice(&5u32.to_le_bytes());
        nop_wmf.extend_from_slice(&0x020Cu16.to_le_bytes());
        nop_wmf.extend_from_slice(&20i16.to_le_bytes());
        nop_wmf.extend_from_slice(&20i16.to_le_bytes());
        // META_STRETCHDIB with NOP ROP 0x00AA0029
        let mut sd = Vec::new();
        sd.extend_from_slice(&0u32.to_le_bytes()); // size placeholder
        sd.extend_from_slice(&0x0F43u16.to_le_bytes());
        sd.extend_from_slice(&0x00AA_0029u32.to_le_bytes()); // NOP
        sd.extend_from_slice(&0u16.to_le_bytes()); // DIB_RGB_COLORS
        sd.extend_from_slice(&2i16.to_le_bytes());
        sd.extend_from_slice(&2i16.to_le_bytes());
        sd.extend_from_slice(&0i16.to_le_bytes());
        sd.extend_from_slice(&0i16.to_le_bytes());
        sd.extend_from_slice(&10i16.to_le_bytes());
        sd.extend_from_slice(&10i16.to_le_bytes());
        sd.extend_from_slice(&2i16.to_le_bytes());
        sd.extend_from_slice(&2i16.to_le_bytes());
        sd.extend_from_slice(&inline_png_dib);
        if sd.len() % 2 == 1 {
            sd.push(0);
        }
        let sd_words = (sd.len() / 2) as u32;
        sd[0..4].copy_from_slice(&sd_words.to_le_bytes());
        nop_wmf.extend_from_slice(&sd);
        nop_wmf.extend_from_slice(&3u32.to_le_bytes());
        nop_wmf.extend_from_slice(&0x0000u16.to_le_bytes());
        assert!(
            decode_image(&nop_wmf, "image/wmf").is_none(),
            "WMF NOP ROP must not paint or mark empty image as drawn"
        );

        let comp_wmf = miniz_oxide::deflate::compress_to_vec(&std_wmf, 6);
        let mut wmz = vec![0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 255];
        wmz.extend_from_slice(&comp_wmf);
        wmz.extend_from_slice(&0u32.to_le_bytes());
        wmz.extend_from_slice(&(std_wmf.len() as u32).to_le_bytes());
        assert_eq!(
            crate::classify_image_draw(&wmz, "image/x-wmf"),
            crate::ImageDrawClass::Drawn
        );
        assert!(decode_image(&wmz, "image/x-wmf").is_some());
    }

    #[test]
    fn fx507_png_decode_rejects_oversized_inflated_payload_and_accepts_bounded_tail() {
        let make_1x1_rgb_png = |raw_len: usize| -> Vec<u8> {
            let mut png = vec![0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a];
            let write_chunk = |out: &mut Vec<u8>, tag: &[u8; 4], data: &[u8]| {
                out.extend_from_slice(&(data.len() as u32).to_be_bytes());
                out.extend_from_slice(tag);
                out.extend_from_slice(data);
                // CRC is unchecked by decode_png; write placeholder.
                out.extend_from_slice(&0u32.to_be_bytes());
            };
            let mut ihdr = Vec::with_capacity(13);
            ihdr.extend_from_slice(&1u32.to_be_bytes()); // width = 1
            ihdr.extend_from_slice(&1u32.to_be_bytes()); // height = 1
            ihdr.push(8); // bit_depth = 8
            ihdr.push(2); // color_type = RGB
            ihdr.push(0); // compression
            ihdr.push(0); // filter
            ihdr.push(0); // interlace
            write_chunk(&mut png, b"IHDR", &ihdr);

            let mut raw = vec![0u8; raw_len];
            raw[0] = 0; // filter None
            raw[1] = 10;
            raw[2] = 20;
            raw[3] = 30;
            let idat = miniz_oxide::deflate::compress_to_vec_zlib(&raw, 6);
            write_chunk(&mut png, b"IDAT", &idat);
            write_chunk(&mut png, b"IEND", &[]);
            png
        };

        // 4 expected bytes + 1024 trailing bytes <= 4 + 64 KiB slack: accepted.
        let bounded = make_1x1_rgb_png(4 + 1024);
        let decoded = decode_png(&bounded).expect("bounded trailing tail should decode");
        assert_eq!((decoded.width, decoded.height), (1, 1));
        assert_eq!(decoded.data, vec![10, 20, 30]);

        // 4 expected bytes + 70 KiB trailing bytes > 4 + 64 KiB slack: rejected cleanly.
        let oversized = make_1x1_rgb_png(4 + 70 * 1024);
        assert!(
            decode_png(&oversized).is_none(),
            "PNG whose inflated IDAT exceeds expected + 64 KiB must be rejected"
        );
    }

    #[test]
    fn fx549_jpeg_grayscale_and_adobe_cmyk_decode_color_space_and_pdf_xobject() {
        // 1-channel grayscale JPEG -> DeviceGray, invert_cmyk = false.
        let mut gray_jpeg = Vec::new();
        jpeg_encoder::Encoder::new(&mut gray_jpeg, 90)
            .encode(&[128u8], 1, 1, jpeg_encoder::ColorType::Luma)
            .unwrap();
        let gray_dec = decode_image(&gray_jpeg, "image/jpeg").expect("grayscale JPEG decodes");
        assert_eq!(gray_dec.color_space, "DeviceGray");
        assert!(gray_dec.is_jpeg);
        assert!(!gray_dec.invert_cmyk);

        // 4-channel CMYK JPEG (jpeg_encoder emits Adobe APP14 marker for Cmyk).
        let mut cmyk_jpeg = Vec::new();
        jpeg_encoder::Encoder::new(&mut cmyk_jpeg, 95)
            .encode(&[0u8, 255, 255, 0], 1, 1, jpeg_encoder::ColorType::Cmyk)
            .unwrap();
        let cmyk_dec = decode_image(&cmyk_jpeg, "image/jpeg").expect("CMYK JPEG decodes");
        assert_eq!(cmyk_dec.color_space, "DeviceCMYK");
        assert!(cmyk_dec.is_jpeg);
        assert!(
            cmyk_dec.invert_cmyk,
            "Adobe APP14 CMYK JPEG must request /Decode [1 0 1 0 1 0 1 0]"
        );

        let pdf_for_jpeg = |bytes: &[u8]| -> String {
            let media_id = oxml_layout::MediaId(1);
            let layout = oxml_layout::LayoutResult::new(
                vec![std::sync::Arc::new(oxml_layout::PageFrame::new(
                    1,
                    100.0,
                    100.0,
                    vec![oxml_layout::PositionedElement::Image {
                        rect: oxml_layout::Rect {
                            x: 10.0,
                            y: 10.0,
                            width: 20.0,
                            height: 20.0,
                        },
                        media_id,
                        data: std::sync::Arc::from(bytes),
                        content_type: "image/jpeg".into(),
                    }],
                ))],
                Vec::new(),
                None,
                Vec::new(),
            );
            String::from_utf8_lossy(&crate::writer::write_pdf(&layout)).into_owned()
        };

        // 1-channel grayscale JPEG -> /ColorSpace /DeviceGray without /Decode.
        let gray_pdf = pdf_for_jpeg(&gray_jpeg);
        assert!(
            gray_pdf.contains("/ColorSpace /DeviceGray"),
            "PDF image XObject must use /DeviceGray for 1-channel JPEG"
        );
        assert!(
            !gray_pdf.contains("/Decode [1 0 1 0 1 0 1 0]"),
            "grayscale JPEG must not emit CMYK /Decode"
        );

        // Adobe APP14 CMYK JPEG -> /ColorSpace /DeviceCMYK and /Decode [1 0 1 0 1 0 1 0].
        let cmyk_pdf = pdf_for_jpeg(&cmyk_jpeg);
        assert!(
            cmyk_pdf.contains("/ColorSpace /DeviceCMYK"),
            "PDF image XObject must use /DeviceCMYK for 4-channel JPEG"
        );
        assert!(
            cmyk_pdf.contains("/Decode [1 0 1 0 1 0 1 0]"),
            "PDF image XObject must emit Adobe APP14 /Decode [1 0 1 0 1 0 1 0]"
        );

        // Non-Adobe 4-channel CMYK JPEG (APP14 stripped) -> /DeviceCMYK without /Decode.
        let mut non_adobe_cmyk = Vec::with_capacity(cmyk_jpeg.len());
        non_adobe_cmyk.extend_from_slice(&cmyk_jpeg[..2]);
        let mut off = 2usize;
        while off < cmyk_jpeg.len() {
            if cmyk_jpeg[off] != 0xff {
                non_adobe_cmyk.extend_from_slice(&cmyk_jpeg[off..]);
                break;
            }
            let marker = cmyk_jpeg[off + 1];
            if marker == 0xda || marker == 0xd9 {
                non_adobe_cmyk.extend_from_slice(&cmyk_jpeg[off..]);
                break;
            }
            let seg_len = usize::from(u16::from_be_bytes([cmyk_jpeg[off + 2], cmyk_jpeg[off + 3]]));
            let seg_end = off + 2 + seg_len;
            if marker != 0xee {
                non_adobe_cmyk.extend_from_slice(&cmyk_jpeg[off..seg_end]);
            }
            off = seg_end;
        }
        let non_adobe_dec =
            decode_image(&non_adobe_cmyk, "image/jpeg").expect("non-Adobe CMYK JPEG decodes");
        assert_eq!(non_adobe_dec.color_space, "DeviceCMYK");
        assert!(!non_adobe_dec.invert_cmyk);
        let non_adobe_pdf = pdf_for_jpeg(&non_adobe_cmyk);
        assert!(non_adobe_pdf.contains("/ColorSpace /DeviceCMYK"));
        assert!(
            !non_adobe_pdf.contains("/Decode [1 0 1 0 1 0 1 0]"),
            "non-Adobe CMYK JPEG must omit inverted /Decode"
        );
    }

    #[test]
    fn fx551_png_trns_grayscale_and_rgb_alpha_masks() {
        let make_png =
            |w: u32, h: u32, bit_depth: u8, color_type: u8, trns: &[u8], raw_rows: &[u8]| {
                let mut png = Vec::new();
                png.extend_from_slice(&[137, 80, 78, 71, 13, 10, 26, 10]);
                let push_chunk = |out: &mut Vec<u8>, kind: &[u8; 4], data: &[u8]| {
                    out.extend_from_slice(&(data.len() as u32).to_be_bytes());
                    out.extend_from_slice(kind);
                    out.extend_from_slice(data);
                    let mut crc_input = Vec::with_capacity(4 + data.len());
                    crc_input.extend_from_slice(kind);
                    crc_input.extend_from_slice(data);
                    let mut crc: u32 = 0xffff_ffff;
                    for &b in &crc_input {
                        crc ^= u32::from(b);
                        for _ in 0..8 {
                            crc = if crc & 1 != 0 {
                                (crc >> 1) ^ 0xedb8_8320
                            } else {
                                crc >> 1
                            };
                        }
                    }
                    out.extend_from_slice(&(!crc).to_be_bytes());
                };
                let mut ihdr = Vec::new();
                ihdr.extend_from_slice(&w.to_be_bytes());
                ihdr.extend_from_slice(&h.to_be_bytes());
                ihdr.extend_from_slice(&[bit_depth, color_type, 0, 0, 0]);
                push_chunk(&mut png, b"IHDR", &ihdr);
                if !trns.is_empty() {
                    push_chunk(&mut png, b"tRNS", trns);
                }
                let idat = miniz_oxide::deflate::compress_to_vec_zlib(raw_rows, 6);
                push_chunk(&mut png, b"IDAT", &idat);
                push_chunk(&mut png, b"IEND", &[]);
                png
            };

        // 1. 8-bit Grayscale 2x1 with tRNS key 0x00ff (white transparent, gray opaque).
        let gray8 = make_png(2, 1, 8, 0, &[0x00, 0xff], &[0, 0xff, 0x40]);
        let dec_gray8 = decode_image(&gray8, "image/png").expect("gray8 tRNS decodes");
        assert_eq!(dec_gray8.color_space, "DeviceGray");
        assert_eq!(dec_gray8.data, vec![0xff, 0x40]);
        assert_eq!(dec_gray8.alpha, Some(vec![0, 255]));

        // 2. 8-bit RGB 2x1 with tRNS key (255, 0, 255) (magenta transparent, green opaque).
        let rgb8 = make_png(
            2,
            1,
            8,
            2,
            &[0x00, 0xff, 0x00, 0x00, 0x00, 0xff],
            &[0, 255, 0, 255, 0, 200, 0],
        );
        let dec_rgb8 = decode_image(&rgb8, "image/png").expect("rgb8 tRNS decodes");
        assert_eq!(dec_rgb8.color_space, "DeviceRGB");
        assert_eq!(dec_rgb8.alpha, Some(vec![0, 255]));

        // 3. 16-bit Grayscale 2x1: pixel 0 is exact 0x8000 (transparent), pixel 1 is
        //    0x8001 (same high byte, must remain opaque!).
        let gray16 = make_png(2, 1, 16, 0, &[0x80, 0x00], &[0, 0x80, 0x00, 0x80, 0x01]);
        let dec_gray16 = decode_image(&gray16, "image/png").expect("gray16 tRNS decodes");
        assert_eq!(dec_gray16.alpha, Some(vec![0, 255]));

        // 4. All-opaque RGB tRNS (no pixel matches key) omits SMask (alpha == None).
        let rgb_opaque = make_png(
            1,
            1,
            8,
            2,
            &[0x00, 0xff, 0x00, 0x00, 0x00, 0xff],
            &[0, 10, 20, 30],
        );
        let dec_opaque = decode_image(&rgb_opaque, "image/png").expect("opaque rgb decodes");
        assert_eq!(dec_opaque.alpha, None);

        // 5. 1-bit Grayscale 2x1 with tRNS key 1 (white transparent, black opaque).
        let gray1 = make_png(2, 1, 1, 0, &[0x00, 0x01], &[0, 0b1000_0000]);
        let dec_gray1 = decode_image(&gray1, "image/png").expect("gray1 tRNS decodes");
        assert_eq!(dec_gray1.data, vec![255, 0]);
        assert_eq!(dec_gray1.alpha, Some(vec![0, 255]));

        // 6. 4-bit Grayscale 2x1 with tRNS key 0x000a (sample 10 transparent, sample 5 opaque).
        let gray4 = make_png(2, 1, 4, 0, &[0x00, 0x0a], &[0, 0xa5]);
        let dec_gray4 = decode_image(&gray4, "image/png").expect("gray4 tRNS decodes");
        assert_eq!(dec_gray4.data, vec![10 * 17, 5 * 17]);
        assert_eq!(dec_gray4.alpha, Some(vec![0, 255]));

        // 7. 16-bit RGB 2x1: pixel 0 matches exact (0x1234, 0x5678, 0x9abc) -> transparent;
        //    pixel 1 has same high bytes (0x1235, 0x5678, 0x9abc) -> must stay opaque.
        let rgb16 = make_png(
            2,
            1,
            16,
            2,
            &[0x12, 0x34, 0x56, 0x78, 0x9a, 0xbc],
            &[
                0, 0x12, 0x34, 0x56, 0x78, 0x9a, 0xbc, 0x12, 0x35, 0x56, 0x78, 0x9a, 0xbc,
            ],
        );
        let dec_rgb16 = decode_image(&rgb16, "image/png").expect("rgb16 tRNS decodes");
        assert_eq!(dec_rgb16.alpha, Some(vec![0, 255]));

        // 8. Adam7 interlaced 8-bit Grayscale 2x2 with tRNS key 0x00ee.
        let mut adam7_png = Vec::new();
        adam7_png.extend_from_slice(&[137, 80, 78, 71, 13, 10, 26, 10]);
        let push_chunk = |out: &mut Vec<u8>, kind: &[u8; 4], data: &[u8]| {
            out.extend_from_slice(&(data.len() as u32).to_be_bytes());
            out.extend_from_slice(kind);
            out.extend_from_slice(data);
            let mut crc: u32 = 0xffff_ffff;
            for &b in kind.iter().chain(data.iter()) {
                crc ^= u32::from(b);
                for _ in 0..8 {
                    crc = if crc & 1 != 0 {
                        (crc >> 1) ^ 0xedb8_8320
                    } else {
                        crc >> 1
                    };
                }
            }
            out.extend_from_slice(&(!crc).to_be_bytes());
        };
        push_chunk(
            &mut adam7_png,
            b"IHDR",
            &[0, 0, 0, 2, 0, 0, 0, 2, 8, 0, 0, 0, 1],
        );
        push_chunk(&mut adam7_png, b"tRNS", &[0x00, 0xee]);
        // Pass 1 (0,0): [0, 0xee]; Pass 6 (1,0): [0, 0x11]; Pass 7 (0,1)&(1,1): [0, 0x22, 0xee]
        let adam7_raw = [0, 0xee, 0, 0x11, 0, 0x22, 0xee];
        let adam7_idat = miniz_oxide::deflate::compress_to_vec_zlib(&adam7_raw, 6);
        push_chunk(&mut adam7_png, b"IDAT", &adam7_idat);
        push_chunk(&mut adam7_png, b"IEND", &[]);
        let dec_adam7 = decode_image(&adam7_png, "image/png").expect("adam7 gray8 tRNS decodes");
        assert_eq!(dec_adam7.data, vec![0xee, 0x11, 0x22, 0xee]);
        assert_eq!(dec_adam7.alpha, Some(vec![0, 255, 255, 0]));

        // 9. Direct rasterizer preserves DeviceGray tRNS alpha (S2).
        let pix = crate::raster::prepare_image_pixmap(&gray8, ImageDecodeRoute::Png, &[])
            .expect("gray8 tRNS rasterizes");
        assert_eq!(pix.pixels()[0].alpha(), 0);
        assert_eq!(pix.pixels()[1].alpha(), 255);
    }

    #[test]
    fn fx567_emf_wmf_six_records() {
        let (family, font_bytes) = oxml_layout::bundled_fonts::bundled_font_data()[0];
        let font_list = vec![oxml_layout::FontData {
            id: oxml_layout::FontId(0),
            family: family.to_owned(),
            data: std::sync::Arc::from(font_bytes),
            face_index: 0,
            bold: false,
            italic: false,
            synthetic_bold: false,
            synthetic_italic: false,
            variations: Vec::new(),
        }];
        let face = ttf_parser::Face::parse(font_bytes, 0).unwrap();
        let gid_h = face.glyph_index('H').unwrap().0;

        let make_logfont_record = |handle: u32, face_name: &str| -> Vec<u8> {
            let mut rec = vec![0u8; 104];
            rec[0..4].copy_from_slice(&82u32.to_le_bytes());
            rec[4..8].copy_from_slice(&104u32.to_le_bytes());
            rec[8..12].copy_from_slice(&handle.to_le_bytes());
            rec[12..16].copy_from_slice(&(-16i32).to_le_bytes());
            for (idx, u) in face_name.encode_utf16().take(31).enumerate() {
                let off = 40 + idx * 2;
                rec[off..off + 2].copy_from_slice(&u.to_le_bytes());
            }
            rec
        };

        let make_24bpp_dib = |w: i32, h: i32, bgr_rows: &[&[u8]]| -> (Vec<u8>, Vec<u8>) {
            let mut info = vec![0u8; 40];
            info[0..4].copy_from_slice(&40u32.to_le_bytes());
            info[4..8].copy_from_slice(&w.to_le_bytes());
            info[8..12].copy_from_slice(&h.to_le_bytes());
            info[12..14].copy_from_slice(&1u16.to_le_bytes());
            info[14..16].copy_from_slice(&24u16.to_le_bytes());
            let stride = ((w as usize) * 3).div_ceil(4) * 4;
            let mut bits = Vec::with_capacity(stride * bgr_rows.len());
            for row in bgr_rows {
                bits.extend_from_slice(row);
                bits.resize(bits.len() + (stride - row.len()), 0);
            }
            (info, bits)
        };

        // 1a. ETO_GLYPH_INDEX (0x0010) + ETO_PDY (0x2000) renders when font family matches,
        // and non-zero dy shifts the second glyph strictly lower than dy = 0.
        let make_ext_gid = |dy_first: i32| -> Vec<u8> {
            let mut rec = vec![0u8; 76];
            rec[0..4].copy_from_slice(&84u32.to_le_bytes());
            rec[36..40].copy_from_slice(&2i32.to_le_bytes());
            rec[40..44].copy_from_slice(&2i32.to_le_bytes());
            rec[44..48].copy_from_slice(&2u32.to_le_bytes());
            rec[48..52].copy_from_slice(&76u32.to_le_bytes());
            rec[52..56].copy_from_slice(&(0x0010u32 | 0x2000u32).to_le_bytes());
            rec[72..76].copy_from_slice(&80u32.to_le_bytes());
            rec.extend_from_slice(&gid_h.to_le_bytes());
            rec.extend_from_slice(&gid_h.to_le_bytes());
            rec.extend_from_slice(&8i32.to_le_bytes());
            rec.extend_from_slice(&dy_first.to_le_bytes());
            rec.extend_from_slice(&8i32.to_le_bytes());
            rec.extend_from_slice(&0i32.to_le_bytes());
            let len = rec.len() as u32;
            rec[4..8].copy_from_slice(&len.to_le_bytes());
            rec
        };
        let ext_gid_flat = make_ext_gid(0);
        let ext_gid_shifted = make_ext_gid(4);
        let max_red_y = |dec: &DecodedImage| -> u32 {
            let mut max_y = 0u32;
            for y in 0..dec.height {
                for x in 0..dec.width {
                    let off = ((y * dec.width + x) * 3) as usize;
                    if dec.data[off] > 180 && dec.data[off + 2] < 40 {
                        max_y = max_y.max(y);
                    }
                }
            }
            max_y
        };
        let emf_gid_flat = fx281_records(vec![
            make_logfont_record(1, family),
            fx281_record(&[37, 12, 1]),
            fx281_record(&[24, 12, 0x0000_00FF]),
            ext_gid_flat,
        ]);
        let emf_gid_shifted = fx281_records(vec![
            make_logfont_record(1, family),
            fx281_record(&[37, 12, 1]),
            fx281_record(&[24, 12, 0x0000_00FF]),
            ext_gid_shifted.clone(),
        ]);
        let dec_flat = decode_image_with_fonts(&emf_gid_flat, "image/emf", &font_list)
            .expect("flat ETO_GLYPH_INDEX must draw");
        let dec_shifted = decode_image_with_fonts(&emf_gid_shifted, "image/emf", &font_list)
            .expect("shifted ETO_GLYPH_INDEX + ETO_PDY must draw");
        assert!(
            max_red_y(&dec_shifted) > max_red_y(&dec_flat),
            "ETO_PDY dy=4 must shift second glyph vertically downward"
        );

        // 1b. Font-mismatch guard skips ETO_GLYPH_INDEX rather than drawing wrong glyphs.
        let emf_gid_mismatch = fx281_records(vec![
            make_logfont_record(1, "NonExistentCustomFont"),
            fx281_record(&[37, 12, 1]),
            fx281_record(&[24, 12, 0x0000_00FF]),
            ext_gid_shifted,
        ]);
        assert!(
            decode_image_with_fonts(&emf_gid_mismatch, "image/emf", &font_list).is_none(),
            "mismatched font family must not draw raw ETO_GLYPH_INDEX glyph IDs"
        );

        // 2a. EMR_SMALLTEXTOUT (108) with ETO_NO_RECT | ETO_SMALL_CHARS renders text.
        let mut small_txt = vec![0u8; 36];
        small_txt[0..4].copy_from_slice(&108u32.to_le_bytes());
        small_txt[8..12].copy_from_slice(&2i32.to_le_bytes());
        small_txt[12..16].copy_from_slice(&2i32.to_le_bytes());
        small_txt[16..20].copy_from_slice(&2u32.to_le_bytes());
        small_txt[20..24].copy_from_slice(&(0x0100u32 | 0x0200u32).to_le_bytes());
        small_txt.extend_from_slice(b"HI\0\0");
        let st_len = small_txt.len() as u32;
        small_txt[4..8].copy_from_slice(&st_len.to_le_bytes());
        let emf_small = fx281_records(vec![
            fx281_record(&[24, 12, 0x00FF_0000]), // blue
            small_txt,
        ]);
        let dec_small = decode_image_with_fonts(&emf_small, "image/emf", &font_list)
            .expect("EMR_SMALLTEXTOUT must draw");
        assert!(
            dec_small
                .data
                .chunks_exact(3)
                .any(|c| c[2] > 180 && c[0] < 40)
        );

        // 2b. EMR_SMALLTEXTOUT with Bounds + ETO_OPAQUE (text_offset=52) + UTF-16LE.
        let mut small_wide = vec![0u8; 52];
        small_wide[0..4].copy_from_slice(&108u32.to_le_bytes());
        small_wide[8..12].copy_from_slice(&2i32.to_le_bytes());
        small_wide[12..16].copy_from_slice(&2i32.to_le_bytes());
        small_wide[16..20].copy_from_slice(&1u32.to_le_bytes());
        small_wide[20..24].copy_from_slice(&0x0002u32.to_le_bytes()); // ETO_OPAQUE with Bounds
        small_wide[36..40].copy_from_slice(&1i32.to_le_bytes());
        small_wide[40..44].copy_from_slice(&1i32.to_le_bytes());
        small_wide[44..48].copy_from_slice(&18i32.to_le_bytes());
        small_wide[48..52].copy_from_slice(&18i32.to_le_bytes());
        small_wide.extend_from_slice(&(b'H' as u16).to_le_bytes());
        small_wide.extend_from_slice(&[0, 0]);
        let sw_len = small_wide.len() as u32;
        small_wide[4..8].copy_from_slice(&sw_len.to_le_bytes());
        let emf_small_wide = fx281_records(vec![
            fx281_record(&[25, 12, 0x0000_FF00]), // green bk_color
            fx281_record(&[24, 12, 0x0000_00FF]), // red text_color
            small_wide,
        ]);
        let dec_sw = decode_image_with_fonts(&emf_small_wide, "image/emf", &font_list)
            .expect("EMR_SMALLTEXTOUT Bounds + ETO_OPAQUE + UTF-16LE must draw");
        assert!(dec_sw.data.chunks_exact(3).any(|c| c[1] > 200 && c[0] < 40));
        assert!(dec_sw.data.chunks_exact(3).any(|c| c[0] > 180 && c[1] < 40));

        // 2c. EMR_SMALLTEXTOUT with ETO_NO_RECT | ETO_GLYPH_INDEX renders matched-font GIDs.
        let mut small_gid = vec![0u8; 36];
        small_gid[0..4].copy_from_slice(&108u32.to_le_bytes());
        small_gid[8..12].copy_from_slice(&2i32.to_le_bytes());
        small_gid[12..16].copy_from_slice(&2i32.to_le_bytes());
        small_gid[16..20].copy_from_slice(&1u32.to_le_bytes());
        small_gid[20..24].copy_from_slice(&(0x0100u32 | 0x0010u32).to_le_bytes());
        small_gid.extend_from_slice(&gid_h.to_le_bytes());
        small_gid.extend_from_slice(&[0, 0]);
        let sg_len = small_gid.len() as u32;
        small_gid[4..8].copy_from_slice(&sg_len.to_le_bytes());
        let emf_small_gid = fx281_records(vec![
            make_logfont_record(1, family),
            fx281_record(&[37, 12, 1]),
            fx281_record(&[24, 12, 0x00FF_0000]),
            small_gid,
        ]);
        let dec_sg = decode_image_with_fonts(&emf_small_gid, "image/emf", &font_list)
            .expect("EMR_SMALLTEXTOUT ETO_GLYPH_INDEX must draw");
        assert!(dec_sg.data.chunks_exact(3).any(|c| c[2] > 180 && c[0] < 40));

        // 3. META_PATBLT (0x061d) + META_DIBCREATEPATTERNBRUSH (0x0142) in WMF.
        let (dib_info, dib_bits) = make_24bpp_dib(2, 1, &[&[0, 200, 0, 0, 200, 0]]); // green
        let mut wmf_dib_rec = Vec::new();
        let dib_rec_bytes = 10 + dib_info.len() + dib_bits.len();
        let dib_rec_words = (dib_rec_bytes / 2) as u32;
        wmf_dib_rec.extend_from_slice(&dib_rec_words.to_le_bytes());
        wmf_dib_rec.extend_from_slice(&0x0142u16.to_le_bytes());
        wmf_dib_rec.extend_from_slice(&5u16.to_le_bytes()); // BS_DIBPATTERNPT
        wmf_dib_rec.extend_from_slice(&0u16.to_le_bytes()); // DIB_RGB_COLORS
        wmf_dib_rec.extend_from_slice(&dib_info);
        wmf_dib_rec.extend_from_slice(&dib_bits);

        let mut wmf = Vec::new();
        wmf.extend_from_slice(&0x9AC6_CDD7u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        wmf.extend_from_slice(&0i16.to_le_bytes());
        wmf.extend_from_slice(&0i16.to_le_bytes());
        wmf.extend_from_slice(&1440i16.to_le_bytes());
        wmf.extend_from_slice(&1440i16.to_le_bytes());
        wmf.extend_from_slice(&1440u16.to_le_bytes());
        wmf.extend_from_slice(&0u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        wmf.extend_from_slice(&[1, 0, 9, 0, 0, 3]);
        wmf.extend_from_slice(&80u32.to_le_bytes());
        wmf.extend_from_slice(&2u16.to_le_bytes());
        wmf.extend_from_slice(&40u32.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        wmf.extend_from_slice(&wmf_dib_rec);
        // META_SELECTOBJECT slot 0
        wmf.extend_from_slice(&4u32.to_le_bytes());
        wmf.extend_from_slice(&0x012Du16.to_le_bytes());
        wmf.extend_from_slice(&0u16.to_le_bytes());
        // META_PATBLT (0x061d): PATCOPY (0x00F00021), h=800, w=800, y=100, x=100
        wmf.extend_from_slice(&9u32.to_le_bytes());
        wmf.extend_from_slice(&0x061Du16.to_le_bytes());
        wmf.extend_from_slice(&0x00F0_0021u32.to_le_bytes());
        wmf.extend_from_slice(&800i16.to_le_bytes());
        wmf.extend_from_slice(&800i16.to_le_bytes());
        wmf.extend_from_slice(&100i16.to_le_bytes());
        wmf.extend_from_slice(&100i16.to_le_bytes());
        // META_EOF
        wmf.extend_from_slice(&3u32.to_le_bytes());
        wmf.extend_from_slice(&0x0000u16.to_le_bytes());
        let dec_patblt = decode_image(&wmf, "image/wmf").expect("WMF PATBLT + DIB brush decodes");
        assert!(
            dec_patblt
                .data
                .chunks_exact(3)
                .any(|c| c[1] > 180 && c[0] < 20 && c[2] < 20)
        );

        // 4. EMR_SETDIBITSTODEVICE (80) with banded scanlines (full biHeight=4, cScans=2).
        let (mut band_info, band_bits) = make_24bpp_dib(
            2,
            2,
            &[&[0, 0, 240, 0, 0, 240], &[0, 0, 240, 0, 0, 240]], // red band
        );
        band_info[8..12].copy_from_slice(&4i32.to_le_bytes()); // full image height 4, only 2 scanlines supplied
        let mut setdib = vec![0u8; 76];
        setdib[0..4].copy_from_slice(&80u32.to_le_bytes());
        setdib[24..28].copy_from_slice(&2i32.to_le_bytes()); // xDest
        setdib[28..32].copy_from_slice(&2i32.to_le_bytes()); // yDest
        setdib[32..36].copy_from_slice(&0i32.to_le_bytes()); // xSrc
        setdib[36..40].copy_from_slice(&0i32.to_le_bytes()); // ySrc
        setdib[40..44].copy_from_slice(&2i32.to_le_bytes()); // cxSrc
        setdib[44..48].copy_from_slice(&4i32.to_le_bytes()); // cySrc
        setdib[48..52].copy_from_slice(&76u32.to_le_bytes()); // offBmi
        setdib[52..56].copy_from_slice(&(band_info.len() as u32).to_le_bytes());
        let off_bits = (76 + band_info.len()) as u32;
        setdib[56..60].copy_from_slice(&off_bits.to_le_bytes());
        setdib[60..64].copy_from_slice(&(band_bits.len() as u32).to_le_bytes());
        setdib[64..68].copy_from_slice(&0u32.to_le_bytes()); // DIB_RGB_COLORS
        setdib[68..72].copy_from_slice(&0u32.to_le_bytes()); // iStartScan
        setdib[72..76].copy_from_slice(&2u32.to_le_bytes()); // cScans = 2
        setdib.extend_from_slice(&band_info);
        setdib.extend_from_slice(&band_bits);
        let sd_len = setdib.len() as u32;
        setdib[4..8].copy_from_slice(&sd_len.to_le_bytes());
        let emf_setdib = fx281_records(vec![setdib]);
        let dec_setdib =
            decode_image(&emf_setdib, "image/emf").expect("banded EMR_SETDIBITSTODEVICE decodes");
        assert!(
            dec_setdib
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 200 && c[1] < 20)
        );

        // 5. EMR_TRANSPARENTBLT (115) keys out magenta (255, 0, 255) over blue background.
        let (tr_info, tr_bits) = make_24bpp_dib(2, 1, &[&[255, 0, 255, 0, 220, 0]]); // px0=magenta(BGR), px1=green
        let mut trblt = vec![0u8; 108];
        trblt[0..4].copy_from_slice(&115u32.to_le_bytes());
        trblt[24..28].copy_from_slice(&0i32.to_le_bytes());
        trblt[28..32].copy_from_slice(&0i32.to_le_bytes());
        trblt[32..36].copy_from_slice(&20i32.to_le_bytes());
        trblt[36..40].copy_from_slice(&20i32.to_le_bytes());
        trblt[40..44].copy_from_slice(&0x00FF_00FFu32.to_le_bytes()); // crTransparent = magenta
        trblt[44..48].copy_from_slice(&0i32.to_le_bytes());
        trblt[48..52].copy_from_slice(&0i32.to_le_bytes());
        trblt[80..84].copy_from_slice(&0u32.to_le_bytes());
        trblt[84..88].copy_from_slice(&108u32.to_le_bytes());
        trblt[88..92].copy_from_slice(&(tr_info.len() as u32).to_le_bytes());
        let tr_off_bits = (108 + tr_info.len()) as u32;
        trblt[92..96].copy_from_slice(&tr_off_bits.to_le_bytes());
        trblt[96..100].copy_from_slice(&(tr_bits.len() as u32).to_le_bytes());
        trblt[100..104].copy_from_slice(&2i32.to_le_bytes());
        trblt[104..108].copy_from_slice(&1i32.to_le_bytes());
        trblt.extend_from_slice(&tr_info);
        trblt.extend_from_slice(&tr_bits);
        let tr_len = trblt.len() as u32;
        trblt[4..8].copy_from_slice(&tr_len.to_le_bytes());
        let emf_tr = fx281_records(vec![
            fx281_record(&[39, 24, 1, 0, 0x00FF_0000, 0]), // blue brush
            fx281_record(&[37, 12, 1]),
            fx281_record(&[43, 24, 0, 0, 20, 20]), // fill blue background
            trblt,
        ]);
        let dec_tr = decode_image(&emf_tr, "image/emf").expect("EMR_TRANSPARENTBLT decodes");
        assert!(
            dec_tr.data.chunks_exact(3).any(|c| c[2] > 200 && c[0] < 20),
            "magenta pixels must stay transparent revealing blue background"
        );
        assert!(
            dec_tr.data.chunks_exact(3).any(|c| c[1] > 180 && c[0] < 20),
            "non-key green pixels must paint"
        );
        assert!(
            !dec_tr
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 200 && c[2] > 200),
            "transparent key magenta must not appear in output"
        );

        // 6. EMR_CREATEDIBPATTERNBRUSHPT (94) paints average DIB color.
        let (pb_info, pb_bits) = make_24bpp_dib(2, 1, &[&[0, 120, 240, 0, 120, 240]]); // BGR -> RGB (240, 120, 0)
        let mut dib_brush = vec![0u8; 32];
        dib_brush[0..4].copy_from_slice(&94u32.to_le_bytes());
        dib_brush[8..12].copy_from_slice(&2u32.to_le_bytes()); // handle 2
        dib_brush[12..16].copy_from_slice(&0u32.to_le_bytes()); // DIB_RGB_COLORS
        dib_brush[16..20].copy_from_slice(&32u32.to_le_bytes());
        dib_brush[20..24].copy_from_slice(&(pb_info.len() as u32).to_le_bytes());
        let pb_off_bits = (32 + pb_info.len()) as u32;
        dib_brush[24..28].copy_from_slice(&pb_off_bits.to_le_bytes());
        dib_brush[28..32].copy_from_slice(&(pb_bits.len() as u32).to_le_bytes());
        dib_brush.extend_from_slice(&pb_info);
        dib_brush.extend_from_slice(&pb_bits);
        let db_len = dib_brush.len() as u32;
        dib_brush[4..8].copy_from_slice(&db_len.to_le_bytes());
        let emf_pb = fx281_records(vec![
            dib_brush,
            fx281_record(&[37, 12, 2]),
            fx281_record(&[43, 24, 2, 2, 18, 18]),
        ]);
        let dec_pb =
            decode_image(&emf_pb, "image/emf").expect("EMR_CREATEDIBPATTERNBRUSHPT decodes");
        assert!(
            dec_pb
                .data
                .chunks_exact(3)
                .any(|c| c[0] > 200 && (100..=140).contains(&c[1]) && c[2] < 20)
        );
    }

    #[test]
    fn fx586_bmp_decode_and_route() {
        // Build a minimal valid 2x1 24-bpp bottom-up BMP (pixel0 = RGB(240,120,10), pixel1 = RGB(20,80,200)).
        let mut dib_info = vec![0u8; 40];
        dib_info[0..4].copy_from_slice(&40u32.to_le_bytes()); // biSize
        dib_info[4..8].copy_from_slice(&2i32.to_le_bytes()); // biWidth
        dib_info[8..12].copy_from_slice(&1i32.to_le_bytes()); // biHeight (bottom-up)
        dib_info[12..14].copy_from_slice(&1u16.to_le_bytes()); // biPlanes
        dib_info[14..16].copy_from_slice(&24u16.to_le_bytes()); // biBitCount
        let dib_bits: [u8; 8] = [10, 120, 240, 200, 80, 20, 0, 0]; // 2*3 bytes padded to 4-byte stride
        let pixel_offset = (14 + dib_info.len()) as u32;
        let file_size = pixel_offset + dib_bits.len() as u32;
        let mut bmp = Vec::with_capacity(file_size as usize);
        bmp.extend_from_slice(b"BM");
        bmp.extend_from_slice(&file_size.to_le_bytes());
        bmp.extend_from_slice(&0u32.to_le_bytes());
        bmp.extend_from_slice(&pixel_offset.to_le_bytes());
        bmp.extend_from_slice(&dib_info);
        bmp.extend_from_slice(&dib_bits);

        assert_eq!(
            image_decode_route(&bmp, "application/octet-stream"),
            ImageDecodeRoute::Bmp
        );
        assert_eq!(
            classify_image_draw(&bmp, "application/octet-stream"),
            ImageDrawClass::Drawn
        );
        let dec = decode_image(&bmp, "image/bmp").expect("24-bpp BMP must decode");
        assert_eq!((dec.width, dec.height), (2, 1));
        assert_eq!(dec.color_space, "DeviceRGB");
        assert_eq!(dec.alpha, None);
        assert_eq!(dec.data, vec![240, 120, 10, 20, 80, 200]);

        // Truncated BMP fails closed.
        assert!(decode_image(&bmp[..20], "image/bmp").is_none());

        // 32-bpp BGRX BMP with zero 4th byte must decode as opaque DeviceRGB (alpha: None).
        let mut dib32 = vec![0u8; 40];
        dib32[0..4].copy_from_slice(&40u32.to_le_bytes());
        dib32[4..8].copy_from_slice(&1i32.to_le_bytes());
        dib32[8..12].copy_from_slice(&1i32.to_le_bytes());
        dib32[12..14].copy_from_slice(&1u16.to_le_bytes());
        dib32[14..16].copy_from_slice(&32u16.to_le_bytes());
        let bits32: [u8; 4] = [30, 140, 220, 0]; // BGRX -> RGB(220, 140, 30)
        let off32 = (14 + dib32.len()) as u32;
        let mut bmp32 = Vec::new();
        bmp32.extend_from_slice(b"BM");
        bmp32.extend_from_slice(&(off32 + 4).to_le_bytes());
        bmp32.extend_from_slice(&0u32.to_le_bytes());
        bmp32.extend_from_slice(&off32.to_le_bytes());
        bmp32.extend_from_slice(&dib32);
        bmp32.extend_from_slice(&bits32);
        let dec32 = decode_image(&bmp32, "image/bmp").expect("32-bpp BGRX BMP must decode");
        assert_eq!((dec32.width, dec32.height), (1, 1));
        assert_eq!(dec32.alpha, None);
        assert_eq!(dec32.data, vec![220, 140, 30]);

        // GIF with frame descriptor exceeding logical screen (2x2 frame inside 1x1 screen)
        // requires check_frame_consistency(false) to decode rather than rejecting.
        let oob_gif: Vec<u8> = vec![
            b'G', b'I', b'F', b'8', b'9', b'a', 1, 0, 1, 0, // logical screen 1x1
            0x80, 0, 0, // GCT flag, 2 colors
            255, 0, 0, 0, 255, 0,    // color 0 = red, color 1 = green
            0x2C, // Image Descriptor
            0, 0, 0, 0, // left=0, top=0
            2, 0, 2, 0,    // frame 2x2 > 1x1 logical screen!
            0x00, // no local color table
            2,    // LZW minimum code size
            2, 0x04, 0x5C, // LZW(4, 0, 0, 6, 5) = 4 zero pixels for 2x2 frame
            0x00, // block terminator
            0x3B, // trailer
        ];
        // Prove strict check_frame_consistency(true) rejects this GIF, while decode_image accepts it.
        let mut strict = gif::DecodeOptions::new();
        strict.set_color_output(gif::ColorOutput::RGBA);
        strict.check_frame_consistency(true);
        let mut strict_dec = strict.read_info(std::io::Cursor::new(&oob_gif)).unwrap();
        assert!(
            strict_dec.read_next_frame().is_err(),
            "strict check_frame_consistency(true) must reject out-of-bounds frame descriptor"
        );
        let dec_gif = decode_image(&oob_gif, "image/gif").expect(
            "GIF with frame exceeding logical screen must decode when frame consistency is relaxed",
        );
        assert_eq!((dec_gif.width, dec_gif.height), (1, 1));
        assert_eq!(dec_gif.data, vec![255, 0, 0]);
    }

    #[test]
    fn fx587_emf_plus_fallback_shapes_transforms_images_text_and_dual_guard() {
        fn build_emf_with_records(w: i32, h: i32, records: &[Vec<u8>]) -> Vec<u8> {
            let mut hdr = vec![0u8; 108];
            hdr[0..4].copy_from_slice(&1u32.to_le_bytes()); // EMR_HEADER
            hdr[4..8].copy_from_slice(&108u32.to_le_bytes());
            hdr[8..12].copy_from_slice(&0i32.to_le_bytes());
            hdr[12..16].copy_from_slice(&0i32.to_le_bytes());
            hdr[16..20].copy_from_slice(&(w - 1).to_le_bytes());
            hdr[20..24].copy_from_slice(&(h - 1).to_le_bytes());
            hdr[24..28].copy_from_slice(&0i32.to_le_bytes());
            hdr[28..32].copy_from_slice(&0i32.to_le_bytes());
            hdr[32..36].copy_from_slice(&(w * 26).to_le_bytes());
            hdr[36..40].copy_from_slice(&(h * 26).to_le_bytes());
            hdr[40..44].copy_from_slice(&0x464D_4520u32.to_le_bytes()); // " EMF"
            hdr[44..48].copy_from_slice(&0x0001_0000u32.to_le_bytes());
            hdr[72..76].copy_from_slice(&96i32.to_le_bytes());
            hdr[76..80].copy_from_slice(&96i32.to_le_bytes());
            hdr[80..84].copy_from_slice(&25i32.to_le_bytes());
            hdr[84..88].copy_from_slice(&25i32.to_le_bytes());

            let eof: [u8; 20] = [
                14, 0, 0, 0, 20, 0, 0, 0, 0, 0, 0, 0, 16, 0, 0, 0, 20, 0, 0, 0,
            ];
            let mut out = hdr;
            for rec in records {
                out.extend_from_slice(rec);
            }
            out.extend_from_slice(&eof);
            let total = out.len() as u32;
            out[48..52].copy_from_slice(&total.to_le_bytes());
            out[52..56].copy_from_slice(&((records.len() + 2) as u32).to_le_bytes());
            out
        }

        fn emr_comment_emf_plus(plus_bytes: &[u8]) -> Vec<u8> {
            let data_size = (4 + plus_bytes.len()) as u32;
            let padded_len = (16 + plus_bytes.len() + 3) & !3;
            let mut rec = vec![0u8; padded_len];
            rec[0..4].copy_from_slice(&70u32.to_le_bytes());
            rec[4..8].copy_from_slice(&(padded_len as u32).to_le_bytes());
            rec[8..12].copy_from_slice(&data_size.to_le_bytes());
            rec[12..16].copy_from_slice(b"EMF+");
            rec[16..16 + plus_bytes.len()].copy_from_slice(plus_bytes);
            rec
        }

        fn plus_rec(rec_type: u16, flags: u16, payload: &[u8]) -> Vec<u8> {
            let padded_payload = (payload.len() + 3) & !3;
            let rec_size = (12 + padded_payload) as u32;
            let mut out = vec![0u8; rec_size as usize];
            out[0..2].copy_from_slice(&rec_type.to_le_bytes());
            out[2..4].copy_from_slice(&flags.to_le_bytes());
            out[4..8].copy_from_slice(&rec_size.to_le_bytes());
            out[8..12].copy_from_slice(&(payload.len() as u32).to_le_bytes());
            out[12..12 + payload.len()].copy_from_slice(payload);
            out
        }

        // 1. EMF+Only stream: Header + Save/Translate/FillRects(inline ARGB) + Restore +
        //    Pen/DrawLines + Continuation-reassembled raw 32bppARGB Bitmap + DrawImage.
        let mut plus = Vec::new();
        let mut hdr_payload = vec![0u8; 16];
        hdr_payload[0..4].copy_from_slice(&0xDBC0_1002u32.to_le_bytes());
        hdr_payload[8..12].copy_from_slice(&96u32.to_le_bytes());
        hdr_payload[12..16].copy_from_slice(&96u32.to_le_bytes());
        plus.extend_from_slice(&plus_rec(0x4001, 0, &hdr_payload));

        // Save(1), Translate(4, 0), FillRects compact red (0, 0, 4, 4) -> lands at x=4..8, y=0..4
        plus.extend_from_slice(&plus_rec(0x4025, 0, &1u32.to_le_bytes()));
        let mut tr = Vec::new();
        tr.extend_from_slice(&4.0f32.to_le_bytes());
        tr.extend_from_slice(&0.0f32.to_le_bytes());
        plus.extend_from_slice(&plus_rec(0x402D, 0, &tr));

        let mut fill_rect = Vec::new();
        fill_rect.extend_from_slice(&0xFFFF_0000u32.to_le_bytes()); // opaque red ARGB
        fill_rect.extend_from_slice(&1u32.to_le_bytes());
        for v in [0i16, 0, 4, 4] {
            fill_rect.extend_from_slice(&v.to_le_bytes());
        }
        plus.extend_from_slice(&plus_rec(0x400A, 0xC000, &fill_rect)); // inline color + compact i16

        // Restore(1) -> back to identity; draw a 1x1 green raw 32bppARGB bitmap via 2-chunk continuation.
        plus.extend_from_slice(&plus_rec(0x4026, 0, &1u32.to_le_bytes()));
        let mut img_obj = Vec::new();
        img_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes()); // version
        img_obj.extend_from_slice(&1u32.to_le_bytes()); // ImageDataTypeBitmap
        img_obj.extend_from_slice(&1i32.to_le_bytes()); // width = 1
        img_obj.extend_from_slice(&1i32.to_le_bytes()); // height = 1
        img_obj.extend_from_slice(&4i32.to_le_bytes()); // stride = 4
        img_obj.extend_from_slice(&0x0026_200Au32.to_le_bytes()); // 32bppARGB
        img_obj.extend_from_slice(&0u32.to_le_bytes()); // BitmapDataTypePixel
        img_obj.extend_from_slice(&[0u8, 255, 0, 255]); // BGRA green

        let mut chunk1 = Vec::new();
        chunk1.extend_from_slice(&(img_obj.len() as u32).to_le_bytes());
        chunk1.extend_from_slice(&img_obj[..16]);
        let chunk2 = &img_obj[16..];
        // obj_id=3, obj_type=5 (Image) -> flags = (5 << 8) | 3 = 0x0503; continuation sets 0x8000
        plus.extend_from_slice(&plus_rec(0x4008, 0x8503, &chunk1));
        plus.extend_from_slice(&plus_rec(0x4008, 0x0503, chunk2));

        // DrawImage obj_id=3 from (0,0,1,1) onto (0,4,4,4) -> green at (1,5)
        let mut draw_img = Vec::new();
        draw_img.extend_from_slice(&0u32.to_le_bytes()); // img attr id
        draw_img.extend_from_slice(&2u32.to_le_bytes()); // UnitPixel
        for v in [0.0f32, 0.0, 1.0, 1.0, 0.0, 4.0, 4.0, 4.0] {
            draw_img.extend_from_slice(&v.to_le_bytes());
        }
        plus.extend_from_slice(&plus_rec(0x401A, 3, &draw_img));

        // Pen obj_id=2 (blue, width 2) + DrawLines at y=6 from x=5..8
        let mut pen_obj = Vec::new();
        pen_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        pen_obj.extend_from_slice(&0u32.to_le_bytes()); // type
        pen_obj.extend_from_slice(&0u32.to_le_bytes()); // flags
        pen_obj.extend_from_slice(&2u32.to_le_bytes()); // UnitPixel
        pen_obj.extend_from_slice(&2.0f32.to_le_bytes()); // width
        pen_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes()); // brush version
        pen_obj.extend_from_slice(&0u32.to_le_bytes()); // solid brush
        pen_obj.extend_from_slice(&0xFF00_00FFu32.to_le_bytes()); // blue ARGB
        plus.extend_from_slice(&plus_rec(0x4008, 0x0202, &pen_obj));

        let mut line_payload = Vec::new();
        line_payload.extend_from_slice(&2u32.to_le_bytes());
        for v in [5i16, 6, 8, 6] {
            line_payload.extend_from_slice(&v.to_le_bytes());
        }
        plus.extend_from_slice(&plus_rec(0x400D, 0x4002, &line_payload)); // pen 2 + compact i16
        plus.extend_from_slice(&plus_rec(0x4002, 0, &[])); // EmfPlusEndOfFile

        let emf = build_emf_with_records(8, 8, &[emr_comment_emf_plus(&plus)]);
        let dec = decode_image(&emf, "image/x-emf").expect("EMF+Only must decode");
        assert!(dec.width >= 8 && dec.height >= 8 && dec.width == dec.height);
        let s = (dec.width / 8) as usize;
        let w_px = dec.width as usize;
        let px = |x: usize, y: usize| {
            let sx = x * s + s / 2;
            let sy = y * s + s / 2;
            let idx = (sy * w_px + sx) * 3;
            (dec.data[idx], dec.data[idx + 1], dec.data[idx + 2])
        };
        assert_eq!(px(5, 1), (255, 0, 0), "translated red rect at (5,1)");
        assert_eq!(
            px(1, 5),
            (0, 255, 0),
            "continuation-reassembled green bitmap at (1,5)"
        );
        assert_eq!(px(6, 6), (0, 0, 255), "blue stroked line at (6,6)");

        // 2. Dual-mode guard: if GDI already drew (EMR_RECTANGLE), EMF+ fallback MUST NOT overwrite it.
        let mut gdi_rect = vec![0u8; 24];
        gdi_rect[0..4].copy_from_slice(&43u32.to_le_bytes()); // EMR_RECTANGLE
        gdi_rect[4..8].copy_from_slice(&24u32.to_le_bytes());
        gdi_rect[8..12].copy_from_slice(&0i32.to_le_bytes());
        gdi_rect[12..16].copy_from_slice(&0i32.to_le_bytes());
        gdi_rect[16..20].copy_from_slice(&8i32.to_le_bytes());
        gdi_rect[20..24].copy_from_slice(&8i32.to_le_bytes());
        let clear_plus = plus_rec(0x4009, 0, &0xFF00_FF00u32.to_le_bytes()); // green Clear
        let dual_emf = build_emf_with_records(8, 8, &[emr_comment_emf_plus(&clear_plus), gdi_rect]);
        let dual_dec = decode_image(&dual_emf, "image/x-emf").expect("dual EMF must decode");
        let dw = dual_dec.width as usize;
        let dh = dual_dec.height as usize;
        let center_idx = ((dh / 2) * dw + (dw / 2)) * 3;
        assert_ne!(
            (
                dual_dec.data[center_idx],
                dual_dec.data[center_idx + 1],
                dual_dec.data[center_idx + 2],
            ),
            (0, 255, 0),
            "dual EMF where GDI already drew must not be overwritten by EMF+ Clear"
        );

        // 3. D1 3-chunk continuation (middle chunk carries 4-byte TotalObjectSize),
        //    compressed PNG btype==1, DrawImagePoints parallelogram, LinearGradient brush,
        //    FillEllipse, RLE Path (0x1000), SetPageTransform, DrawString with font,
        //    D2 EmfPlusPointR (0x0800) skip, D3 nested EMF inside btype==1 refused,
        //    and S1 32bppPARGB clamping.
        let mut p3 = Vec::new();
        p3.extend_from_slice(&plus_rec(0x4001, 0, &hdr_payload));

        // 3-chunk continuation of a compressed 1x1 magenta PNG (btype == 1) in obj_id = 4.
        let mut png_raw = b"\x89PNG\r\n\x1a\n".to_vec();
        let mut ihdr = [0u8; 13];
        ihdr[0..4].copy_from_slice(&1u32.to_be_bytes());
        ihdr[4..8].copy_from_slice(&1u32.to_be_bytes());
        ihdr[8] = 8; // 8-bit
        ihdr[9] = 2; // RGB
        png_raw.extend_from_slice(&png_chunk(b"IHDR", &ihdr));
        let idat = miniz_oxide::deflate::compress_to_vec_zlib(&[0, 255, 0, 255], 6);
        png_raw.extend_from_slice(&png_chunk(b"IDAT", &idat));
        png_raw.extend_from_slice(&png_chunk(b"IEND", &[]));
        let mut png_obj = Vec::new();
        png_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        png_obj.extend_from_slice(&1u32.to_le_bytes()); // Bitmap
        png_obj.extend_from_slice(&1i32.to_le_bytes());
        png_obj.extend_from_slice(&1i32.to_le_bytes());
        png_obj.extend_from_slice(&4i32.to_le_bytes());
        png_obj.extend_from_slice(&0x0026_200Au32.to_le_bytes());
        png_obj.extend_from_slice(&1u32.to_le_bytes()); // BitmapDataTypeCompressed
        png_obj.extend_from_slice(&png_raw);
        let split1 = 20;
        let split2 = 44;
        let mut c1 = (png_obj.len() as u32).to_le_bytes().to_vec();
        c1.extend_from_slice(&png_obj[..split1]);
        let mut c2 = (png_obj.len() as u32).to_le_bytes().to_vec(); // middle chunk ALSO carries TotalObjectSize!
        c2.extend_from_slice(&png_obj[split1..split2]);
        let c3 = &png_obj[split2..];
        p3.extend_from_slice(&plus_rec(0x4008, 0x8504, &c1));
        p3.extend_from_slice(&plus_rec(0x4008, 0x8504, &c2));
        p3.extend_from_slice(&plus_rec(0x4008, 0x0504, c3));

        // DrawImagePoints obj_id=4 onto top-left 4x4 quadrant (0,0)-(4,0)-(0,4).
        let mut dip = Vec::new();
        dip.extend_from_slice(&0u32.to_le_bytes());
        dip.extend_from_slice(&2u32.to_le_bytes());
        for v in [0.0f32, 0.0, 1.0, 1.0] {
            dip.extend_from_slice(&v.to_le_bytes());
        }
        dip.extend_from_slice(&3u32.to_le_bytes());
        for v in [0i16, 0, 4, 0, 0, 4] {
            dip.extend_from_slice(&v.to_le_bytes());
        }
        p3.extend_from_slice(&plus_rec(0x401B, 0x4004, &dip));

        // LinearGradient brush obj_id=5 + RLE Path (0x1000) obj_id=6 filling (4,0)-(8,4).
        let mut grad = Vec::new();
        grad.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        grad.extend_from_slice(&4u32.to_le_bytes()); // LinearGradient
        grad.extend_from_slice(&0u32.to_le_bytes()); // flags
        grad.extend_from_slice(&0u32.to_le_bytes()); // wrap
        for v in [4.0f32, 0.0, 4.0, 4.0] {
            grad.extend_from_slice(&v.to_le_bytes());
        }
        grad.extend_from_slice(&0xFFFF_FF00u32.to_le_bytes()); // yellow
        grad.extend_from_slice(&0xFFFF_FF00u32.to_le_bytes()); // yellow
        p3.extend_from_slice(&plus_rec(0x4008, 0x0105, &grad));

        let mut path_obj = Vec::new();
        path_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        path_obj.extend_from_slice(&4u32.to_le_bytes()); // 4 points
        path_obj.extend_from_slice(&0x5000u32.to_le_bytes()); // compact i16 (0x4000) + RLE (0x1000)
        for v in [4i16, 0, 8, 0, 8, 4, 4, 4] {
            path_obj.extend_from_slice(&v.to_le_bytes());
        }
        // RLE: 1x Start(0x00), 2x Line(0x01), 1x Line+Close(0x81)
        path_obj.extend_from_slice(&[1, 0x00, 2, 0x01, 1, 0x81]);
        p3.extend_from_slice(&plus_rec(0x4008, 0x0306, &path_obj));
        p3.extend_from_slice(&plus_rec(0x4014, 0x0006, &5u32.to_le_bytes())); // FillPath(6, brush 5)

        // SetPageTransform(UnitPoint=3, scale=1.5) -> 1pt at 96dpi * 1.5 = 2.0px (non-identity!).
        // FillEllipse cyan at (0, 2, 2, 2) maps to (0..4, 4..8) only when 0x4030 is applied.
        p3.extend_from_slice(&plus_rec(0x4030, 3, &1.5f32.to_le_bytes()));
        let mut ell = Vec::new();
        ell.extend_from_slice(&0xFF00_FFFFu32.to_le_bytes()); // cyan inline
        for v in [0i16, 2, 2, 2] {
            ell.extend_from_slice(&v.to_le_bytes());
        }
        p3.extend_from_slice(&plus_rec(0x400E, 0xC000, &ell));
        // Reset page transform to UnitPixel scale=1.0
        p3.extend_from_slice(&plus_rec(0x4030, 2, &1.0f32.to_le_bytes()));

        // D2: EmfPlusPointR (0x0800) on FillPolygon (0x400C), DrawLines (0x400D), and
        // DrawImagePoints (0x401B) with full-length f32/i16 payloads targeting already-painted
        // quadrants (2,2) and (6,2) must be skipped cleanly rather than overwriting them.
        let mut rel_poly = Vec::new();
        rel_poly.extend_from_slice(&0xFF00_0000u32.to_le_bytes()); // opaque black inline
        rel_poly.extend_from_slice(&4u32.to_le_bytes());
        for v in [0.0f32, 0.0, 4.0, 0.0, 4.0, 4.0, 0.0, 4.0] {
            rel_poly.extend_from_slice(&v.to_le_bytes());
        }
        p3.extend_from_slice(&plus_rec(0x400C, 0x8800, &rel_poly));

        // Pen obj_id=2 (black, width 4) + DrawLines (0x400D) with 0x0800 across (6,2).
        let mut blk_pen = Vec::new();
        blk_pen.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        blk_pen.extend_from_slice(&0u32.to_le_bytes());
        blk_pen.extend_from_slice(&0u32.to_le_bytes());
        blk_pen.extend_from_slice(&2u32.to_le_bytes());
        blk_pen.extend_from_slice(&4.0f32.to_le_bytes());
        blk_pen.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        blk_pen.extend_from_slice(&0u32.to_le_bytes());
        blk_pen.extend_from_slice(&0xFF00_0000u32.to_le_bytes());
        p3.extend_from_slice(&plus_rec(0x4008, 0x0202, &blk_pen));
        let mut rel_line = Vec::new();
        rel_line.extend_from_slice(&2u32.to_le_bytes());
        for v in [4i16, 2, 8, 2] {
            rel_line.extend_from_slice(&v.to_le_bytes());
        }
        p3.extend_from_slice(&plus_rec(0x400D, 0x4802, &rel_line));

        // DrawImagePoints (0x401B) with 0x0800 trying to draw magenta obj_id=4 over yellow (4..8, 0..4).
        let mut rel_dip = Vec::new();
        rel_dip.extend_from_slice(&0u32.to_le_bytes());
        rel_dip.extend_from_slice(&2u32.to_le_bytes());
        for v in [0.0f32, 0.0, 1.0, 1.0] {
            rel_dip.extend_from_slice(&v.to_le_bytes());
        }
        rel_dip.extend_from_slice(&3u32.to_le_bytes());
        for v in [4i16, 0, 8, 0, 4, 4] {
            rel_dip.extend_from_slice(&v.to_le_bytes());
        }
        p3.extend_from_slice(&plus_rec(0x401B, 0x4804, &rel_dip));

        // D3: Nested EMF inside BitmapDataTypeCompressed (btype == 1) must be refused.
        let mut nested_emf_obj = Vec::new();
        nested_emf_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&1u32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&8i32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&8i32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&32i32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&0x0026_200Au32.to_le_bytes());
        nested_emf_obj.extend_from_slice(&1u32.to_le_bytes()); // btype==1 compressed
        nested_emf_obj.extend_from_slice(&emf);
        assert!(
            parse_emf_plus_image(&nested_emf_obj, &[], 0).is_none(),
            "D3: metafile payload inside BitmapDataTypeCompressed (btype==1) must be rejected"
        );

        // S1: 32bppPARGB with unclamped RGB > A must clamp channels to A without panicking.
        let mut pargb_obj = Vec::new();
        pargb_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        pargb_obj.extend_from_slice(&1u32.to_le_bytes());
        pargb_obj.extend_from_slice(&1i32.to_le_bytes());
        pargb_obj.extend_from_slice(&1i32.to_le_bytes());
        pargb_obj.extend_from_slice(&4i32.to_le_bytes());
        pargb_obj.extend_from_slice(&0x000E_200Bu32.to_le_bytes()); // 32bppPARGB
        pargb_obj.extend_from_slice(&0u32.to_le_bytes());
        pargb_obj.extend_from_slice(&[255u8, 200, 180, 100]); // B,G,R > A=100
        let pargb_pm = parse_emf_plus_image(&pargb_obj, &[], 0).expect("PARGB decodes safely");
        assert_eq!(
            pargb_pm.data(),
            &[100, 100, 100, 100],
            "S1: PARGB RGB channels must clamp to alpha"
        );

        // DrawString with bundled font in bottom-right quadrant (4,4) using obj_id=7.
        let mut font_obj = Vec::new();
        font_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
        font_obj.extend_from_slice(&4.0f32.to_le_bytes()); // em_size
        font_obj.extend_from_slice(&2u32.to_le_bytes()); // UnitPixel
        font_obj.extend_from_slice(&0u32.to_le_bytes()); // style
        font_obj.extend_from_slice(&0u32.to_le_bytes()); // reserved
        font_obj.extend_from_slice(&1u32.to_le_bytes()); // len = 1 ("A")
        font_obj.extend_from_slice(&[b'A', 0]);
        p3.extend_from_slice(&plus_rec(0x4008, 0x0607, &font_obj));
        let mut ds = Vec::new();
        ds.extend_from_slice(&0xFF00_0000u32.to_le_bytes()); // black inline
        ds.extend_from_slice(&0u32.to_le_bytes()); // format id
        ds.extend_from_slice(&1u32.to_le_bytes()); // len = 1 ("#")
        for v in [4.0f32, 4.0, 4.0, 4.0] {
            ds.extend_from_slice(&v.to_le_bytes());
        }
        ds.extend_from_slice(&[b'#', 0]);
        p3.extend_from_slice(&plus_rec(0x401C, 0x8007, &ds));
        p3.extend_from_slice(&plus_rec(0x4002, 0, &[]));

        let (family, font_bytes) = oxml_layout::bundled_fonts::bundled_font_data()[0];
        let bundled_fonts = vec![oxml_layout::FontData {
            id: oxml_layout::FontId(0),
            family: family.to_owned(),
            data: std::sync::Arc::from(font_bytes),
            face_index: 0,
            bold: false,
            italic: false,
            synthetic_bold: false,
            synthetic_italic: false,
            variations: Vec::new(),
        }];
        let emf3 = build_emf_with_records(8, 8, &[emr_comment_emf_plus(&p3)]);
        let dec3 =
            decode_image_with_fonts(&emf3, "image/x-emf", &bundled_fonts).expect("EMF+3 decodes");
        let s3 = (dec3.width / 8) as usize;
        let w3 = dec3.width as usize;
        let px3 = |x: usize, y: usize| {
            let sx = x * s3 + s3 / 2;
            let sy = y * s3 + s3 / 2;
            let idx = (sy * w3 + sx) * 3;
            (dec3.data[idx], dec3.data[idx + 1], dec3.data[idx + 2])
        };
        assert_eq!(
            px3(2, 2),
            (255, 0, 255),
            "D1 3-chunk PNG + DrawImagePoints must paint magenta at (2,2)"
        );
        assert_eq!(
            px3(6, 2),
            (255, 255, 0),
            "LinearGradient + RLE Path must paint yellow at (6,2)"
        );
        assert_eq!(
            px3(2, 6),
            (0, 255, 255),
            "SetPageTransform + FillEllipse must paint cyan at (2,6)"
        );
        // Verify DrawString painted dark glyph pixels in bottom-right (4..8, 4..8) quadrant.
        let mut dark_glyph_pixels = 0usize;
        for gy in (4 * s3)..(8 * s3) {
            for gx in (4 * s3)..(8 * s3) {
                let idx = (gy * w3 + gx) * 3;
                if dec3.data[idx] < 128 && dec3.data[idx + 1] < 128 && dec3.data[idx + 2] < 128 {
                    dark_glyph_pixels += 1;
                }
            }
        }
        assert!(
            dark_glyph_pixels > 0,
            "DrawString must rasterize glyph pixels in the bottom-right quadrant"
        );

        // Verify compressed JPEG (btype == 1 -> decoded_image_to_pixmap is_jpeg == true)
        // works for both RGB and grayscale JPEGs.
        for (color_type, pixels, label) in [
            (
                jpeg_encoder::ColorType::Rgb,
                vec![200u8, 40, 20],
                "RGB JPEG",
            ),
            (jpeg_encoder::ColorType::Luma, vec![128u8], "Grayscale JPEG"),
        ] {
            let mut jpeg_bytes = Vec::new();
            jpeg_encoder::Encoder::new(&mut jpeg_bytes, 90)
                .encode(&pixels, 1, 1, color_type)
                .unwrap();
            let mut jpg_obj = Vec::new();
            jpg_obj.extend_from_slice(&0xDBC0_1002u32.to_le_bytes());
            jpg_obj.extend_from_slice(&1u32.to_le_bytes());
            jpg_obj.extend_from_slice(&1i32.to_le_bytes());
            jpg_obj.extend_from_slice(&1i32.to_le_bytes());
            jpg_obj.extend_from_slice(&4i32.to_le_bytes());
            jpg_obj.extend_from_slice(&0x0026_200Au32.to_le_bytes());
            jpg_obj.extend_from_slice(&1u32.to_le_bytes()); // BitmapDataTypeCompressed
            jpg_obj.extend_from_slice(&jpeg_bytes);
            let jpg_pm = parse_emf_plus_image(&jpg_obj, &[], 0)
                .unwrap_or_else(|| panic!("{label} must decode through EMF+ btype==1"));
            assert_eq!((jpg_pm.width(), jpg_pm.height()), (1, 1));
        }
    }
}
