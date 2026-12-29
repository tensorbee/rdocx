//! Font loading, resolution, shaping, and metrics.
//!
//! Uses fontdb for system font discovery, ttf-parser for metrics,
//! and HarfRust for text shaping.

use std::collections::{HashMap, HashSet, VecDeque};
use std::ops::Range;
#[cfg(feature = "system-fonts")]
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex, OnceLock};

use std::sync::atomic::{AtomicUsize, Ordering};

use crate::error::{LayoutError, Result};
use crate::line::TextSegment;
use crate::output::{Diagnostic, FontId, SourceSpan};

/// Font data provided by the user or extracted from an OOXML file.
///
/// The font bytes are an immutable shared slice.
///
/// ```
/// use std::sync::Arc;
/// let borrowed = oxml_layout::FontFile {
///     family: "Family".into(),
///     data: Arc::from(&b"font"[..]),
/// };
/// let owned = oxml_layout::FontFile {
///     family: "Family".into(),
///     data: b"font".to_vec().into(),
/// };
/// assert_eq!(borrowed, owned);
/// ```
///
/// The earlier `Vec<u8>` construction no longer compiles.
///
/// ```compile_fail
/// let font = oxml_layout::FontFile {
///     family: "Family".into(),
///     data: b"font".to_vec(),
/// };
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FontFile {
    /// Font family name (e.g., "Calibri", "Arial").
    pub family: String,
    /// Raw font file bytes (TTF/OTF), shared immutably.
    pub data: Arc<[u8]>,
}

impl FontFile {
    /// Read supported caller font files in lexical path order.
    /// A missing directory, unreadable entry or malformed supported font fails
    /// instead of silently changing the requested fallback configuration.
    pub fn from_dir(path: &std::path::Path) -> Result<Vec<Self>> {
        let failed = |error: std::io::Error| {
            LayoutError::FontParse(format!("font directory {}: {error}", path.display()))
        };
        if !std::fs::metadata(path).map_err(failed)?.is_dir() {
            return Err(LayoutError::FontParse(format!(
                "font directory {} is not a directory",
                path.display()
            )));
        }
        let mut paths = std::fs::read_dir(path)
            .map_err(failed)?
            .map(|entry| entry.map(|entry| entry.path()).map_err(failed))
            .collect::<Result<Vec<_>>>()?;
        paths.sort();
        let mut fonts = Vec::new();
        for entry in paths {
            let supported = entry
                .extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| {
                    ["ttf", "otf", "ttc"]
                        .iter()
                        .any(|kind| ext.eq_ignore_ascii_case(kind))
                });
            if !supported {
                continue;
            }
            let data = std::fs::read(&entry).map_err(|error| {
                LayoutError::FontParse(format!("font file {}: {error}", entry.display()))
            })?;
            ttf_parser::Face::parse(&data, 0).map_err(|error| {
                LayoutError::FontParse(format!("font file {}: {error}", entry.display()))
            })?;
            let family = entry
                .file_stem()
                .and_then(|stem| stem.to_str())
                .ok_or_else(|| {
                    LayoutError::FontParse(format!(
                        "font filename {} is not UTF-8",
                        entry.display()
                    ))
                })?
                .to_owned();
            fonts.push(Self {
                family,
                data: data.into(),
            });
        }
        Ok(fonts)
    }
}

/// Key for caching resolved fonts.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
struct FontKey {
    family: Option<String>,
    bold: bool,
    italic: bool,
    document_alternates: bool,
}

/// Metrics for a font at a given size.
#[derive(Debug, Clone, Copy)]
pub struct FontMetrics {
    /// Ascent in points (positive, above baseline).
    pub ascent: f64,
    /// Descent in points (positive, below baseline).
    pub descent: f64,
    /// Line gap in points.
    pub line_gap: f64,
    /// Units per em.
    pub units_per_em: u16,
}

/// Result of shaping a text string.
#[derive(Debug, Clone)]
pub struct ShapedText {
    /// Glyph IDs from shaping.
    pub glyph_ids: Vec<u16>,
    /// Per-glyph advances in points.
    pub advances: Vec<f64>,
    /// Total width in points.
    pub width: f64,
}

/// Requested or resolved direction for one logical text span.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum TextDirection {
    #[default]
    Auto,
    LeftToRight,
    RightToLeft,
}

pub(crate) fn directional_level(
    direction: TextDirection,
    paragraph_level: unicode_bidi::Level,
) -> unicode_bidi::Level {
    let paragraph_number = paragraph_level.number();
    let number = match direction {
        TextDirection::Auto => paragraph_number,
        TextDirection::LeftToRight if paragraph_level.is_rtl() => paragraph_number + 1,
        TextDirection::LeftToRight => paragraph_number,
        TextDirection::RightToLeft if paragraph_level.is_rtl() => paragraph_number,
        TextDirection::RightToLeft => paragraph_number + 1,
    };
    unicode_bidi::Level::new(number).expect("one directional embedding fits the bidi level limit")
}

pub(crate) fn explicit_direction_levels(
    text: &str,
    direction: TextDirection,
    paragraph_level: unicode_bidi::Level,
) -> Result<Vec<unicode_bidi::Level>> {
    let local_base = match direction {
        TextDirection::Auto => paragraph_level,
        TextDirection::LeftToRight => unicode_bidi::Level::ltr(),
        TextDirection::RightToLeft => unicode_bidi::Level::rtl(),
    };
    let target_base = directional_level(direction, paragraph_level);
    let offset = target_base.number() - local_base.number();
    unicode_bidi::BidiInfo::new(text, Some(local_base))
        .levels
        .into_iter()
        .map(|level| {
            level
                .number()
                .checked_add(offset)
                .and_then(|number| unicode_bidi::Level::new(number).ok())
                .ok_or_else(|| {
                    LayoutError::Layout(
                        "run direction exceeded the Unicode bidi level limit".to_owned(),
                    )
                })
        })
        .collect()
}

/// Script identity used to select shaping behavior and deterministic fallback.
///
/// This enum keeps growing as scripts are added, and every addition is a
/// breaking change for a downstream exhaustive match. `#[non_exhaustive]`
/// takes that break once, at the pre-1.0 moment it is cheapest.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum TextScript {
    Latin,
    Arabic,
    Hebrew,
    Devanagari,
    Thai,
    Han,
    /// Hangul jamo, compatibility jamo and precomposed syllables.
    Hangul,
    /// Hiragana, Katakana and the Katakana phonetic extensions.
    Kana,
    Common,
}

/// One glyph interval mapped to an exclusive logical Unicode-scalar interval.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct GlyphCluster {
    pub glyph_start: u32,
    pub glyph_end: u32,
    pub char_start: u32,
    pub char_end: u32,
}

impl GlyphCluster {
    pub fn is_valid(&self) -> bool {
        self.glyph_start < self.glyph_end && self.char_start < self.char_end
    }

    pub fn char_range(&self) -> Range<u32> {
        self.char_start..self.char_end
    }
}

/// Explicit OpenType ligature feature switches for Word text shaping.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct OpenTypeLigatures {
    pub standard: bool,
    pub contextual: bool,
    pub historical: bool,
    pub discretional: bool,
}

impl OpenTypeLigatures {
    /// Disable optional Latin and contextual ligatures (`liga=0`, `clig=0`).
    /// Required script ligatures (`rlig`, such as Arabic Lam-Alef) stay active.
    pub const NONE: Self = Self {
        standard: false,
        contextual: false,
        historical: false,
        discretional: false,
    };
}

/// One script, font, and bidi-level span shaped with complete positioning data.
#[derive(Debug, Clone, Copy, PartialEq)]
enum SmallCapsMode {
    None,
    OpenTypeSmcp,
    FallbackUppercase { nominal_font_size: f64 },
}

/// Remap glyph clusters shaped from `text.to_uppercase()` back onto `text`'s
/// logical character indices (handling expanding mappings such as `ß` -> `SS`).
fn remap_uppercase_clusters(text: &str, clusters: &mut Vec<GlyphCluster>) -> Result<()> {
    let mut owners = Vec::new();
    for (index, character) in text.chars().enumerate() {
        owners.extend(character.to_uppercase().map(|_| index as u32));
    }
    for cluster in clusters.iter_mut() {
        let lo = cluster.char_start as usize;
        let hi = cluster.char_end as usize;
        cluster.char_start = *owners.get(lo).ok_or_else(|| {
            LayoutError::Shaping("uppercase cluster starts outside its logical owner".to_owned())
        })?;
        cluster.char_end = owners
            .get(
                hi.checked_sub(1)
                    .ok_or_else(|| LayoutError::Shaping("empty uppercase cluster".to_owned()))?,
            )
            .ok_or_else(|| {
                LayoutError::Shaping("uppercase cluster ends outside its logical owner".to_owned())
            })?
            + 1;
    }
    let mut merged: Vec<GlyphCluster> = Vec::new();
    for cluster in std::mem::take(clusters) {
        if let Some(last) = merged.last_mut()
            && last.char_start < cluster.char_end
            && cluster.char_start < last.char_end
        {
            last.glyph_end = cluster.glyph_end;
            last.char_start = last.char_start.min(cluster.char_start);
            last.char_end = last.char_end.max(cluster.char_end);
        } else {
            merged.push(cluster);
        }
    }
    *clusters = merged;
    Ok(())
}

#[derive(Debug, Clone)]
pub struct MultilingualTextSegment {
    base: TextSegment,
    logical_index: usize,
    language: Option<String>,
    script: TextScript,
    direction: TextDirection,
    bidi_level: u8,
    x_advances: Vec<f64>,
    y_advances: Vec<f64>,
    x_offsets: Vec<f64>,
    y_offsets: Vec<f64>,
    clusters: Vec<GlyphCluster>,
    break_after: bool,
    kerning: Option<bool>,
    ligatures: Option<OpenTypeLigatures>,
    legacy_shaping: bool,
    hyphenation_language: Option<String>,
    small_caps_mode: SmallCapsMode,
}

impl MultilingualTextSegment {
    #[allow(clippy::too_many_arguments)]
    pub fn new(
        base: TextSegment,
        logical_index: usize,
        language: Option<String>,
        script: TextScript,
        direction: TextDirection,
        bidi_level: u8,
        x_advances: Vec<f64>,
        y_advances: Vec<f64>,
        x_offsets: Vec<f64>,
        y_offsets: Vec<f64>,
        clusters: Vec<GlyphCluster>,
        break_after: bool,
    ) -> Result<Self> {
        Self::new_with_legacy_shaping(
            base,
            logical_index,
            language,
            script,
            direction,
            bidi_level,
            x_advances,
            y_advances,
            x_offsets,
            y_offsets,
            clusters,
            break_after,
            false,
        )
    }

    // Legacy guess-property shaping may order glyphs independently of layout
    // bidi levels. Validate full cluster coverage in its actual monotone order.
    // Public construction and genuine rich callers retain strict parity.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn new_with_legacy_shaping(
        base: TextSegment,
        logical_index: usize,
        language: Option<String>,
        script: TextScript,
        direction: TextDirection,
        bidi_level: u8,
        x_advances: Vec<f64>,
        y_advances: Vec<f64>,
        x_offsets: Vec<f64>,
        y_offsets: Vec<f64>,
        clusters: Vec<GlyphCluster>,
        break_after: bool,
        legacy_shaping: bool,
    ) -> Result<Self> {
        let glyph_count = base.glyph_ids.len();
        let char_count = base.text.chars().count();
        let valid_level = unicode_bidi::Level::new(bidi_level).is_ok();
        if x_advances.len() != glyph_count
            || y_advances.len() != glyph_count
            || x_offsets.len() != glyph_count
            || y_offsets.len() != glyph_count
            || base.advances.len() != glyph_count
            || !valid_level
            || !position_values_are_finite(
                &x_advances,
                &y_advances,
                &x_offsets,
                &y_offsets,
                base.width,
            )
            || !(cluster_ranges_are_valid(&clusters, glyph_count, char_count, bidi_level % 2 == 1)
                || (legacy_shaping
                    && cluster_ranges_are_valid(
                        &clusters,
                        glyph_count,
                        char_count,
                        bidi_level.is_multiple_of(2),
                    )))
        {
            return Err(LayoutError::Layout(
                "invalid multilingual glyph positioning or cluster range".to_owned(),
            ));
        }
        let mut span = Self {
            base,
            logical_index,
            language,
            script,
            direction,
            bidi_level,
            x_advances,
            y_advances,
            x_offsets,
            y_offsets,
            clusters,
            break_after,
            kerning: None,
            ligatures: None,
            legacy_shaping,
            hyphenation_language: None,
            small_caps_mode: SmallCapsMode::None,
        };
        if legacy_shaping {
            span.normalize_legacy_storage();
        }
        Ok(span)
    }

    /// Replace only compatible base/advance data while retaining shaping context.
    #[doc(hidden)]
    pub fn with_base_and_advances(
        mut self,
        base: TextSegment,
        x_advances: Vec<f64>,
    ) -> Result<Self> {
        if base.text != self.base.text
            || base.font_id != self.base.font_id
            || base.font_size.to_bits() != self.base.font_size.to_bits()
            || base.direction != self.base.direction
            || base.glyph_ids != self.base.glyph_ids
            || base.advances.len() != base.glyph_ids.len()
            || x_advances.len() != base.glyph_ids.len()
            || !base.advances.iter().all(|value| value.is_finite())
            || !position_values_are_finite(
                &x_advances,
                &self.y_advances,
                &self.x_offsets,
                &self.y_offsets,
                base.width,
            )
            || !(cluster_ranges_are_valid(
                &self.clusters,
                base.glyph_ids.len(),
                base.text.chars().count(),
                self.bidi_level % 2 == 1,
            ) || (self.legacy_shaping
                && cluster_ranges_are_valid(
                    &self.clusters,
                    base.glyph_ids.len(),
                    base.text.chars().count(),
                    self.bidi_level.is_multiple_of(2),
                )))
        {
            return Err(LayoutError::Layout(
                "incompatible multilingual base or advance replacement".into(),
            ));
        }
        self.base = base;
        self.x_advances = x_advances;
        if self.legacy_shaping {
            self.normalize_legacy_storage();
        }
        Ok(self)
    }

    #[doc(hidden)]
    pub fn with_hyphenation_language(mut self, language: Option<String>) -> Self {
        self.hyphenation_language = language;
        if self.legacy_shaping {
            self.normalize_legacy_storage();
        }
        self
    }

    /// Preserve the shaped payload while assigning its actual assembly order
    /// and the source producer's split, reflow and paint convention.
    #[doc(hidden)]
    pub fn with_logical_index_and_legacy_shaping(
        mut self,
        logical_index: usize,
        legacy_shaping: bool,
    ) -> Self {
        self.logical_index = logical_index;
        self.legacy_shaping = legacy_shaping;
        if legacy_shaping {
            self.normalize_legacy_storage();
        }
        self
    }

    #[doc(hidden)]
    pub fn uses_legacy_shaping(&self) -> bool {
        self.legacy_shaping
    }

    #[doc(hidden)]
    pub fn kerning_override(&self) -> Option<bool> {
        self.kerning
    }

    /// Adjust the vertical baseline offset (positive raises, negative lowers)
    /// without disturbing shaped glyph clusters or advances.
    #[doc(hidden)]
    pub fn shift_baseline_offset(&mut self, delta: f64) {
        if delta.is_finite() {
            self.base.baseline_offset += delta;
        }
    }

    #[doc(hidden)]
    pub fn ligatures_override(&self) -> Option<OpenTypeLigatures> {
        self.ligatures
    }

    /// Original unscaled font size before any 80 percent small-caps fallback
    /// scaling, so line-metric calculations keep full nominal line height.
    #[doc(hidden)]
    pub fn nominal_font_size(&self) -> f64 {
        match self.small_caps_mode {
            SmallCapsMode::FallbackUppercase { nominal_font_size } => nominal_font_size,
            SmallCapsMode::None | SmallCapsMode::OpenTypeSmcp => self.base.font_size,
        }
    }

    pub(crate) fn hyphenation_language(&self) -> Option<&str> {
        self.hyphenation_language.as_deref()
    }

    pub(crate) fn inherit_shaping_context(mut self, source: &Self) -> Self {
        self.kerning = source.kerning;
        self.ligatures = source.ligatures;
        self.legacy_shaping = source.legacy_shaping;
        self.hyphenation_language = source.hyphenation_language.clone();
        self.small_caps_mode = source.small_caps_mode;
        if self.legacy_shaping {
            self.normalize_legacy_storage();
        }
        self
    }

    fn normalize_legacy_storage(&mut self) {
        self.x_advances = std::mem::take(&mut self.x_advances)
            .into_boxed_slice()
            .into_vec();
        self.y_advances = std::mem::take(&mut self.y_advances)
            .into_boxed_slice()
            .into_vec();
        self.x_offsets = std::mem::take(&mut self.x_offsets)
            .into_boxed_slice()
            .into_vec();
        self.y_offsets = std::mem::take(&mut self.y_offsets)
            .into_boxed_slice()
            .into_vec();
        self.clusters = std::mem::take(&mut self.clusters)
            .into_boxed_slice()
            .into_vec();
        self.language = self
            .language
            .take()
            .map(|value| value.into_boxed_str().into_string());
        self.hyphenation_language = self
            .hyphenation_language
            .take()
            .map(|value| value.into_boxed_str().into_string());
    }

    pub fn text(&self) -> &str {
        &self.base.text
    }

    pub fn base(&self) -> &TextSegment {
        &self.base
    }

    pub fn font_id(&self) -> FontId {
        self.base.font_id
    }

    pub fn language(&self) -> Option<&str> {
        self.language.as_deref()
    }

    pub fn script(&self) -> TextScript {
        self.script
    }

    pub fn direction(&self) -> TextDirection {
        self.direction
    }

    pub fn bidi_level(&self) -> u8 {
        self.bidi_level
    }

    pub fn logical_index(&self) -> usize {
        self.logical_index
    }

    pub fn glyph_ids(&self) -> &[u16] {
        &self.base.glyph_ids
    }

    pub(crate) fn reduce_space_advance(&mut self, glyph: usize, ratio: f64) {
        let reduction = self.x_advances[glyph] * ratio;
        self.x_advances[glyph] -= reduction;
        self.base.advances[glyph] -= reduction;
        self.base.width -= reduction;
    }

    pub(crate) fn add_glyph_advance(&mut self, glyph: usize, extra: f64) {
        if glyph < self.x_advances.len() && glyph < self.base.advances.len() {
            self.x_advances[glyph] += extra;
            self.base.advances[glyph] += extra;
            self.base.width += extra;
        }
    }

    pub(crate) fn scale_visible_advances(&mut self, visible_glyphs: usize, scale: f64) -> f64 {
        let limit = visible_glyphs
            .min(self.x_advances.len())
            .min(self.base.advances.len());
        let mut delta = 0.0;
        for i in 0..limit {
            let old = self.x_advances[i];
            let new = old * scale;
            self.x_advances[i] = new;
            self.base.advances[i] = new;
            delta += new - old;
        }
        self.base.width += delta;
        delta
    }

    pub fn x_advances(&self) -> &[f64] {
        &self.x_advances
    }

    pub fn y_advances(&self) -> &[f64] {
        &self.y_advances
    }

    pub fn x_offsets(&self) -> &[f64] {
        &self.x_offsets
    }

    pub fn y_offsets(&self) -> &[f64] {
        &self.y_offsets
    }

    pub fn clusters(&self) -> &[GlyphCluster] {
        &self.clusters
    }

    pub fn width(&self) -> f64 {
        self.base.width
    }

    pub fn break_after(&self) -> bool {
        self.break_after
    }
}

pub(crate) fn position_values_are_finite(
    x_advances: &[f64],
    y_advances: &[f64],
    x_offsets: &[f64],
    y_offsets: &[f64],
    width: f64,
) -> bool {
    width.is_finite()
        && x_advances
            .iter()
            .chain(y_advances)
            .chain(x_offsets)
            .chain(y_offsets)
            .all(|value| value.is_finite())
}

pub(crate) fn cluster_ranges_are_valid(
    clusters: &[GlyphCluster],
    glyph_count: usize,
    char_count: usize,
    right_to_left: bool,
) -> bool {
    if glyph_count == 0 || char_count == 0 {
        return glyph_count == 0 && char_count == 0 && clusters.is_empty();
    }
    let mut previous_glyph_end = 0u32;
    let mut previous_char_range = None::<Range<u32>>;
    let mut covered_chars = 0usize;
    for cluster in clusters {
        if !cluster.is_valid()
            || cluster.glyph_start != previous_glyph_end
            || cluster.glyph_end as usize > glyph_count
            || cluster.char_end as usize > char_count
        {
            return false;
        }
        if let Some(previous) = previous_char_range {
            let contiguous = if right_to_left {
                cluster.char_end == previous.start
            } else {
                cluster.char_start == previous.end
            };
            if !contiguous {
                return false;
            }
        }
        previous_glyph_end = cluster.glyph_end;
        previous_char_range = Some(cluster.char_range());
        covered_chars += (cluster.char_end - cluster.char_start) as usize;
    }
    previous_glyph_end as usize == glyph_count
        && covered_chars == char_count
        && previous_char_range.is_some_and(|last| {
            if right_to_left {
                clusters
                    .first()
                    .is_some_and(|first| first.char_end as usize == char_count)
                    && last.start == 0
            } else {
                clusters.first().is_some_and(|first| first.char_start == 0)
                    && last.end as usize == char_count
            }
        })
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ShapingKey {
    font_id: FontId,
    text: String,
    size_bits: u64,
    kerning: Option<bool>,
    ligatures: Option<OpenTypeLigatures>,
}

struct ShapingMemo {
    // Complete sorted ordinals, or an empty declined index, for this queue only.
    lookup_index: Option<Vec<(u64, usize)>>,
    // Old-route scan visits since the last drop. They fund an index build.
    scan_visits_since_drop: usize,
    entries: VecDeque<(ShapingKey, ShapedText, usize, u64)>,
    bytes: usize,
    #[cfg(test)]
    hits: usize,
    #[cfg(test)]
    misses: usize,
}

impl ShapingMemo {
    fn new() -> Self {
        Self {
            entries: VecDeque::new(),
            lookup_index: None,
            scan_visits_since_drop: 0,
            bytes: 0,
            #[cfg(test)]
            hits: 0,
            #[cfg(test)]
            misses: 0,
        }
    }

    fn clear(&mut self) {
        self.discard_lookup_index();
        self.entries.clear();
        self.bytes = 0;
        #[cfg(test)]
        {
            self.hits = 0;
            self.misses = 0;
        }
    }

    fn discard_lookup_index(&mut self) {
        // Drop the actual allocation, including capacity, before a queue mutation.
        self.lookup_index = None;
        self.scan_visits_since_drop = 0;
    }

    fn prepare_lookup_index(&mut self) {
        if self.lookup_index.is_some() {
            return;
        }
        self.lookup_index = Some(Vec::new());
        let pair_bytes = std::mem::size_of::<(u64, usize)>();
        if !self
            .entries
            .len()
            .checked_mul(pair_bytes)
            .and_then(|bytes| self.bytes.checked_add(bytes))
            .is_some_and(|bytes| bytes <= SHAPING_CACHE_MAX_BYTES)
        {
            return;
        }
        let mut index = Vec::new();
        let request = self.entries.len();
        #[cfg(test)]
        let request = if tests::FX300_FAIL_INDEX_RESERVE.get() {
            usize::MAX
        } else {
            request
        };
        if index.try_reserve_exact(request).is_err() {
            #[cfg(test)]
            tests::FX300_INDEX_RESERVE_ERRORS.set(
                tests::FX300_INDEX_RESERVE_ERRORS
                    .get()
                    .checked_add(1)
                    .unwrap(),
            );
            return;
        }
        if !index
            .capacity()
            .checked_mul(pair_bytes)
            .and_then(|bytes| self.bytes.checked_add(bytes))
            .is_some_and(|bytes| bytes <= SHAPING_CACHE_MAX_BYTES)
        {
            return;
        }
        for (ordinal, (_, _, _, fingerprint)) in self.entries.iter().enumerate() {
            #[cfg(test)]
            tests::FX300_INDEX_BUILD_ROWS
                .set(tests::FX300_INDEX_BUILD_ROWS.get().checked_add(1).unwrap());
            index.push((*fingerprint, ordinal));
        }
        index.sort_unstable_by(|left, right| {
            #[cfg(test)]
            tests::FX300_INDEX_SORT_COMPARISONS.set(
                tests::FX300_INDEX_SORT_COMPARISONS
                    .get()
                    .checked_add(1)
                    .unwrap(),
            );
            left.cmp(right)
        });
        self.lookup_index = Some(index);
    }

    fn insert(&mut self, key: ShapingKey, shaped: ShapedText) {
        // Payload admission and FIFO always see the original available space.
        self.discard_lookup_index();
        let entry_bytes = std::mem::size_of::<(ShapingKey, ShapedText, usize, u64)>()
            + key.text.len()
            + shaped.glyph_ids.len() * std::mem::size_of::<u16>()
            + shaped.advances.len() * std::mem::size_of::<f64>();
        if entry_bytes > SHAPING_CACHE_MAX_BYTES {
            return;
        }
        while self.entries.len() >= SHAPING_CACHE_MAX_ENTRIES
            || self.bytes.saturating_add(entry_bytes) > SHAPING_CACHE_MAX_BYTES
        {
            let Some((_, _, evicted_bytes, _)) = self.entries.pop_front() else {
                break;
            };
            self.bytes = self.bytes.saturating_sub(evicted_bytes);
        }
        self.bytes += entry_bytes;
        let fingerprint = shaping_fingerprint(
            key.font_id,
            &key.text,
            key.size_bits,
            key.kerning,
            key.ligatures,
        );
        self.entries
            .push_back((key, shaped, entry_bytes, fingerprint));
    }
}

fn shaping_fingerprint(
    font_id: FontId,
    text: &str,
    size_bits: u64,
    kerning: Option<bool>,
    ligatures: Option<OpenTypeLigatures>,
) -> u64 {
    use std::hash::{Hash, Hasher};

    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    font_id.hash(&mut hasher);
    text.hash(&mut hasher);
    size_bits.hash(&mut hasher);
    kerning.hash(&mut hasher);
    ligatures.hash(&mut hasher);
    hasher.finish()
}

const SHAPING_CACHE_MAX_ENTRIES: usize = 2_048;
/// The newest entries visited in the old order before an indexed search. It
/// covers the two binary searches over the largest queue.
const SHAPING_INDEX_PROBE_LEN: usize = 24;
const _: () = assert!(
    SHAPING_INDEX_PROBE_LEN
        >= 2 * (SHAPING_CACHE_MAX_ENTRIES.next_power_of_two().ilog2() as usize + 1)
);

/// `6 * n * (floor(log2 n) + 1)`, a ceiling on one index build's rows plus
/// actual sort comparisons, proved for the pinned toolchain's standard
/// library sort and requalified when that toolchain changes.
fn index_build_budget(rows: usize) -> usize {
    rows.saturating_mul(6 * (rows.ilog2() as usize + 1))
}
const SHAPING_CACHE_MAX_BYTES: usize = 16 * 1024 * 1024;

#[cfg(feature = "system-fonts")]
struct FileFontCache {
    entries: VecDeque<(PathBuf, Arc<[u8]>, usize)>,
    bytes: usize,
}

#[cfg(feature = "system-fonts")]
impl FileFontCache {
    fn new() -> Self {
        Self {
            entries: VecDeque::new(),
            bytes: 0,
        }
    }

    fn clear(&mut self) {
        self.entries.clear();
        self.bytes = 0;
    }
}

#[cfg(feature = "system-fonts")]
const FILE_FONT_CACHE_MAX_ENTRIES: usize = 256;
#[cfg(feature = "system-fonts")]
const FILE_FONT_CACHE_MAX_BYTES: usize = 128 * 1024 * 1024;

#[cfg(feature = "system-fonts")]
static NORMAL_FONT_DATABASE: OnceLock<fontdb::Database> = OnceLock::new();
#[cfg(all(target_os = "macos", feature = "system-fonts"))]
static WORD_SYSTEM_FONT_DATABASE: OnceLock<fontdb::Database> = OnceLock::new();
#[cfg(feature = "system-fonts")]
static FILE_FONT_CACHE: OnceLock<Mutex<FileFontCache>> = OnceLock::new();
#[cfg(all(test, feature = "system-fonts"))]
static SYSTEM_FONT_DISCOVERY_RUNS: AtomicUsize = AtomicUsize::new(0);

/// Internal record for a loaded font face.
struct LoadedFont {
    db_id: fontdb::ID,
    own_face: bool,
    suffix_stripped: bool,
    calibrated_line_family: Option<&'static str>,
    id: FontId,
    family: String,
    bold: bool,
    italic: bool,
    data: Arc<[u8]>,
    face_index: u32,
    units_per_em: u16,
    /// Vertical metrics in design units, read once when the face is loaded.
    ascender: i16,
    descender: i16,
    line_gap: i16,
    /// The line metrics Word measures this face on, in design units, or
    /// `None` for a face without Windows metrics. See
    /// [`FontManager::word_line_metrics`].
    word_line: Option<WordLineUnits>,
    /// TrueType `post` table `(underlinePosition, underlineThickness)` in design units.
    underline_metrics: Option<(i16, i16)>,
    /// OpenType `OS/2` table `(yStrikeoutPosition, yStrikeoutSize)` in design units.
    strikeout_metrics: Option<(i16, i16)>,
    /// HarfRust's per-face shaping caches. Building these is the expensive
    /// part of shaping, so it happens once per face instead of once per run.
    shaper_data: harfrust::ShaperData,
    variations: Vec<([u8; 4], f32)>,
    shaper_instance: Option<harfrust::ShaperInstance>,
    /// Bitmask over ASCII codepoints (`0..128`) indicating `cmap` coverage so
    /// common Latin runs avoid reparsing the TrueType binary on every word.
    ascii_coverage: u128,
    synthetic_bold: bool,
    synthetic_italic: bool,
}

// Optional request admission. These borrowed table readers never alter font acceptance.
fn optional_pair_u16(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_be_bytes(
        data.get(at..at.checked_add(2)?)?.try_into().ok()?,
    ))
}

fn optional_pair_u32(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_be_bytes(
        data.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn optional_pair_child(data: &[u8], at: usize, minimum: usize) -> Option<&[u8]> {
    let offset = usize::from(optional_pair_u16(data, at)?);
    (offset >= minimum).then_some(())?;
    data.get(offset..)
}

fn optional_pair_coverage(data: &[u8], glyphs: u16) -> Option<usize> {
    let count = usize::from(optional_pair_u16(data, 2)?);
    let mut previous = None;
    match optional_pair_u16(data, 0)? {
        1 => {
            data.get(4..4usize.checked_add(count.checked_mul(2)?)?)?;
            for index in 0..count {
                let glyph = optional_pair_u16(data, 4 + index * 2)?;
                if glyph >= glyphs || previous.is_some_and(|value| glyph <= value) {
                    return None;
                }
                previous = Some(glyph);
            }
            Some(count)
        }
        2 => {
            data.get(4..4usize.checked_add(count.checked_mul(6)?)?)?;
            let mut covered = 0usize;
            for index in 0..count {
                let at = 4 + index * 6;
                let start = optional_pair_u16(data, at)?;
                let end = optional_pair_u16(data, at + 2)?;
                if start > end
                    || end >= glyphs
                    || previous.is_some_and(|value| start <= value)
                    || usize::from(optional_pair_u16(data, at + 4)?) != covered
                {
                    return None;
                }
                covered = covered.checked_add(usize::from(end - start) + 1)?;
                previous = Some(end);
            }
            Some(covered)
        }
        _ => None,
    }
}

fn optional_pair_classes(data: &[u8], glyphs: u16, classes: u16) -> Option<()> {
    match optional_pair_u16(data, 0)? {
        1 => {
            let start = optional_pair_u16(data, 2)?;
            let count = usize::from(optional_pair_u16(data, 4)?);
            if usize::from(start).checked_add(count)? > usize::from(glyphs) {
                return None;
            }
            data.get(6..6usize.checked_add(count.checked_mul(2)?)?)?;
            for index in 0..count {
                if optional_pair_u16(data, 6 + index * 2)? >= classes {
                    return None;
                }
            }
        }
        2 => {
            let count = usize::from(optional_pair_u16(data, 2)?);
            data.get(4..4usize.checked_add(count.checked_mul(6)?)?)?;
            let mut previous = None;
            for index in 0..count {
                let at = 4 + index * 6;
                let start = optional_pair_u16(data, at)?;
                let end = optional_pair_u16(data, at + 2)?;
                if start > end
                    || end >= glyphs
                    || previous.is_some_and(|value| start <= value)
                    || optional_pair_u16(data, at + 4)? >= classes
                {
                    return None;
                }
                previous = Some(end);
            }
        }
        _ => return None,
    }
    Some(())
}

fn optional_pair_gdef(data: &[u8], glyphs: u16) -> Option<()> {
    if optional_pair_u32(data, 0)? != 0x0001_0000 {
        return None;
    }
    data.get(..12)?;
    for (at, limit) in [(4, 5), (10, 256)] {
        if optional_pair_u16(data, at)? != 0 {
            optional_pair_classes(optional_pair_child(data, at, 12)?, glyphs, limit)?;
        }
    }
    for (at, caret) in [(6, false), (8, true)] {
        if optional_pair_u16(data, at)? == 0 {
            continue;
        }
        let list = optional_pair_child(data, at, 12)?;
        let count = usize::from(optional_pair_u16(list, 2)?);
        let header = 4usize.checked_add(count.checked_mul(2)?)?;
        list.get(..header)?;
        if optional_pair_coverage(optional_pair_child(list, 0, header)?, glyphs)? != count {
            return None;
        }
        for index in 0..count {
            let record = optional_pair_child(list, 4 + index * 2, header)?;
            let points = usize::from(optional_pair_u16(record, 0)?);
            let end = 2usize.checked_add(points.checked_mul(2)?)?;
            record.get(..end)?;
            let mut previous = None;
            for point in 0..points {
                if caret {
                    let value = optional_pair_child(record, 2 + point * 2, end)?;
                    match optional_pair_u16(value, 0)? {
                        1 | 2 => {
                            optional_pair_u16(value, 2)?;
                        }
                        _ => return None,
                    }
                } else {
                    let value = optional_pair_u16(record, 2 + point * 2)?;
                    if previous.is_some_and(|old| value <= old) {
                        return None;
                    }
                    previous = Some(value);
                }
            }
        }
    }
    Some(())
}

fn optional_pair_position(data: &[u8], pair: bool, glyphs: u16) -> Option<()> {
    if pair {
        if optional_pair_u16(data, 0)? != 2
            || optional_pair_u16(data, 4)? != 0x0004
            || optional_pair_u16(data, 6)? != 0
        {
            return None;
        }
        let first = optional_pair_u16(data, 12)?;
        let second = optional_pair_u16(data, 14)?;
        if first == 0 || second == 0 {
            return None;
        }
        let matrix_end = 16usize.checked_add(
            usize::from(first)
                .checked_mul(usize::from(second))?
                .checked_mul(2)?,
        )?;
        // Every matrix cell is exactly one signed xAdvance. Bounds prove every value readable.
        data.get(..matrix_end)?;
        if optional_pair_coverage(optional_pair_child(data, 2, matrix_end)?, glyphs)? == 0 {
            return None;
        }
        optional_pair_classes(optional_pair_child(data, 8, matrix_end)?, glyphs, first)?;
        optional_pair_classes(optional_pair_child(data, 10, matrix_end)?, glyphs, second)?;
    } else {
        let format = optional_pair_u16(data, 0)?;
        let values = optional_pair_u16(data, 4)?;
        if values & !0x000f != 0 {
            return None;
        }
        let width = usize::try_from(values.count_ones()).ok()?.checked_mul(2)?;
        let (count, header) = match format {
            1 => (1, 6usize),
            2 => (usize::from(optional_pair_u16(data, 6)?), 8usize),
            _ => return None,
        };
        let end = header.checked_add(count.checked_mul(width)?)?;
        data.get(..end)?;
        let coverage = optional_pair_coverage(optional_pair_child(data, 2, end)?, glyphs)?;
        if coverage == 0 || (format == 2 && coverage != count) {
            return None;
        }
    }
    Some(())
}

fn optional_pair_language(data: &[u8], features: &[bool]) -> Option<bool> {
    if optional_pair_u16(data, 0)? != 0 || optional_pair_u16(data, 2)? != u16::MAX {
        return None;
    }
    let count = usize::from(optional_pair_u16(data, 4)?);
    data.get(6..6usize.checked_add(count.checked_mul(2)?)?)?;
    let mut selected_kern = false;
    let mut previous = None;
    for index in 0..count {
        let feature = optional_pair_u16(data, 6 + index * 2)?;
        if previous.is_some_and(|old| feature <= old) {
            return None;
        }
        selected_kern |= *features.get(usize::from(feature))?;
        previous = Some(feature);
    }
    Some(selected_kern)
}

fn optional_pair_layout(data: &[u8], positioning: bool, glyphs: u16) -> Option<bool> {
    if optional_pair_u32(data, 0)? != 0x0001_0000 {
        return None;
    }
    let scripts = optional_pair_child(data, 4, 10)?;
    let features = optional_pair_child(data, 6, 10)?;
    let lookups = optional_pair_child(data, 8, 10)?;
    let lookup_count = usize::from(optional_pair_u16(lookups, 0)?);
    let lookup_header = 2usize.checked_add(lookup_count.checked_mul(2)?)?;
    lookups.get(..lookup_header)?;
    let feature_count = usize::from(optional_pair_u16(features, 0)?);
    let feature_header = 2usize.checked_add(feature_count.checked_mul(6)?)?;
    features.get(..feature_header)?;
    let mut references = vec![0u8; lookup_count];
    let mut kern_features = Vec::with_capacity(feature_count);
    let mut previous = None;
    for index in 0..feature_count {
        let at = 2 + index * 6;
        let tag = optional_pair_u32(features, at)?;
        if previous.is_some_and(|old| tag < old) {
            return None;
        }
        previous = Some(tag);
        let kern = tag == u32::from_be_bytes(*b"kern");
        if !positioning && (kern || tag == u32::from_be_bytes(*b"vkrn")) {
            return None;
        }
        let feature = optional_pair_child(features, at + 4, feature_header)?;
        if optional_pair_u16(feature, 0)? != 0 {
            return None;
        }
        let count = usize::from(optional_pair_u16(feature, 2)?);
        feature.get(4..4usize.checked_add(count.checked_mul(2)?)?)?;
        if kern && count == 0 {
            return None;
        }
        for entry in 0..count {
            let target = usize::from(optional_pair_u16(feature, 4 + entry * 2)?);
            *references.get_mut(target)? |= if kern { 1 } else { 2 };
        }
        kern_features.push(kern);
    }
    let script_count = usize::from(optional_pair_u16(scripts, 0)?);
    let script_header = 2usize.checked_add(script_count.checked_mul(6)?)?;
    scripts.get(..script_header)?;
    let mut latin_kern = false;
    let mut previous = None;
    for index in 0..script_count {
        let at = 2 + index * 6;
        let tag = optional_pair_u32(scripts, at)?;
        if previous.is_some_and(|old| tag <= old) {
            return None;
        }
        previous = Some(tag);
        let script = optional_pair_child(scripts, at + 4, script_header)?;
        let count = usize::from(optional_pair_u16(script, 2)?);
        let header = 4usize.checked_add(count.checked_mul(6)?)?;
        script.get(..header)?;
        if optional_pair_u16(script, 0)? != 0 {
            let selected =
                optional_pair_language(optional_pair_child(script, 0, header)?, &kern_features)?;
            if tag == u32::from_be_bytes(*b"latn") {
                latin_kern = selected;
            }
        }
        let mut previous_language = None;
        for language in 0..count {
            let at = 4 + language * 6;
            let tag = optional_pair_u32(script, at)?;
            if previous_language.is_some_and(|old| tag <= old) {
                return None;
            }
            previous_language = Some(tag);
            optional_pair_language(optional_pair_child(script, at + 4, header)?, &kern_features)?;
        }
    }
    for (index, reference) in references.into_iter().enumerate() {
        let lookup = optional_pair_child(lookups, 2 + index * 2, lookup_header)?;
        let kind = optional_pair_u16(lookup, 0)?;
        let flags = optional_pair_u16(lookup, 2)?;
        let count = usize::from(optional_pair_u16(lookup, 4)?);
        let header = 6usize.checked_add(count.checked_mul(2)?)?;
        lookup.get(..header)?;
        if count == 0 || flags & 0x00f0 != 0 || (positioning && flags != 0) || reference == 3 {
            return None;
        }
        for subtable in 0..count {
            let data = optional_pair_child(lookup, 6 + subtable * 2, header)?;
            if positioning {
                if reference == 1 {
                    let pair = match kind {
                        2 => data,
                        9 if optional_pair_u16(data, 0)? == 1
                            && optional_pair_u16(data, 2)? == 2 =>
                        {
                            let offset = usize::try_from(optional_pair_u32(data, 4)?).ok()?;
                            (offset >= 8).then_some(())?;
                            data.get(offset..)?
                        }
                        _ => return None,
                    };
                    optional_pair_position(pair, true, glyphs)?;
                } else {
                    if kind != 1 {
                        return None;
                    }
                    optional_pair_position(data, false, glyphs)?;
                }
            }
        }
    }
    Some(!positioning || latin_kern)
}

fn optional_gpos_pair_request_is_supported(
    font: &LoadedFont,
    text: &str,
    buffer: &harfrust::UnicodeBuffer,
) -> bool {
    if text.is_empty()
        || !text
            .bytes()
            .all(|byte| byte.is_ascii_alphabetic() || byte == b' ')
        || !text.bytes().any(|byte| byte.is_ascii_alphabetic())
        || buffer.direction() != harfrust::Direction::LeftToRight
        || buffer.script() != harfrust::script::LATIN
        || buffer.language().is_some()
        || !font.variations.is_empty()
        || font.synthetic_bold
        || font.synthetic_italic
    {
        return false;
    }
    let Some(face) = ttf_parser::Face::parse(&font.data, font.face_index).ok() else {
        return false;
    };
    let raw = face.raw_face();
    let mut previous = None;
    let mut ranges = Vec::with_capacity(usize::from(raw.table_records.len()));
    for index in 0..raw.table_records.len() {
        let Some(record) = raw.table_records.get(index) else {
            return false;
        };
        if previous.is_some_and(|tag| record.tag <= tag) {
            return false;
        }
        previous = Some(record.tag);
        if [
            b"kern", b"kerx", b"morx", b"mort", b"trak", b"fvar", b"gvar", b"avar", b"HVAR",
            b"VVAR", b"MVAR", b"STAT", b"CFF2",
        ]
        .iter()
        .any(|tag| record.tag == ttf_parser::Tag::from_bytes(tag))
        {
            return false;
        }
        let (Ok(start), Ok(length)) = (
            usize::try_from(record.offset),
            usize::try_from(record.length),
        ) else {
            return false;
        };
        let Some(end) = start.checked_add(length) else {
            return false;
        };
        if raw.data.get(start..end).is_none() {
            return false;
        }
        if length != 0 {
            ranges.push(start..end);
        }
    }
    ranges.sort_unstable_by_key(|range| range.start);
    if ranges.windows(2).any(|pair| pair[0].end > pair[1].start) {
        return false;
    }
    let glyphs = face.number_of_glyphs();
    if let Some(gdef) = raw.table(ttf_parser::Tag::from_bytes(b"GDEF"))
        && optional_pair_gdef(gdef, glyphs).is_none()
    {
        return false;
    }
    let Some(gpos) = raw.table(ttf_parser::Tag::from_bytes(b"GPOS")) else {
        return false;
    };
    if optional_pair_layout(gpos, true, glyphs) != Some(true) {
        return false;
    }
    if let Some(gsub) = raw.table(ttf_parser::Tag::from_bytes(b"GSUB")) {
        if optional_pair_layout(gsub, false, glyphs) != Some(true) {
            return false;
        }
        let Some(layout) = face.tables().gsub else {
            return false;
        };
        for index in 0..layout.lookups.len() {
            let Some(lookup) = layout.lookups.get(index) else {
                return false;
            };
            for subtable in 0..lookup.subtables.len() {
                if lookup
                    .subtables
                    .get::<ttf_parser::gsub::SubstitutionSubtable<'_>>(subtable)
                    .is_none()
                {
                    return false;
                }
            }
        }
    }
    true
}

/// Preserve defaults unless a style was explicitly requested. Keep restricted
/// instances distinct from synthesis rather than claiming an unavailable style.
fn face_style_adjustment(
    face: &ttf_parser::Face<'_>,
    bold: bool,
    italic: bool,
) -> (Vec<([u8; 4], f32)>, bool, bool) {
    let axis = |tag: &[u8; 4]| {
        face.variation_axes()
            .into_iter()
            .find(|axis| axis.tag == ttf_parser::Tag::from_bytes(tag))
    };
    let mut variations = Vec::new();
    let mut select = |tag, axis: ttf_parser::VariationAxis, value: f32| {
        let selected = value.clamp(axis.min_value, axis.max_value);
        if selected != axis.def_value {
            variations.push((tag, selected));
        }
        selected
    };
    let genuine_bold = if bold {
        match axis(b"wght") {
            Some(weight) => select(*b"wght", weight, 700.0) >= 700.0,
            None => face.is_bold() || face.weight().to_number() >= 700,
        }
    } else {
        false
    };
    let mut genuine_italic = face.style() != ttf_parser::Style::Normal;
    if italic && !genuine_italic {
        if let Some(axis) =
            axis(b"ital").filter(|axis| axis.min_value <= 1.0 && axis.max_value >= 1.0)
        {
            select(*b"ital", axis, 1.0);
            genuine_italic = true;
        } else if let Some(axis) = axis(b"slnt").filter(|axis| axis.min_value < 0.0) {
            genuine_italic = select(*b"slnt", axis, -12.0) < 0.0;
        }
    }
    (variations, bold && !genuine_bold, italic && !genuine_italic)
}

/// A face's line metrics as Windows reports them to Word, in design units.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct WordLineUnits {
    /// Above the baseline.
    ascent: i32,
    /// Below the baseline, positive.
    descent: i32,
    /// External leading, never negative.
    leading: i32,
    /// Alternative split for an own-face request with equal hhea and Windows totals.
    own_split: Option<(i32, i32, i32)>,
    /// Actual OS/2 CJK codepage coverage, not a font-name or script guess.
    cjk: bool,
}

impl WordLineUnits {
    /// Read the Word face policy, or `None` when the existing fallback
    /// must use shared metrics.
    #[cfg(test)]
    fn of(face: &ttf_parser::Face<'_>) -> Option<Self> {
        Self::of_with_mac_office_dfont(face, false)
    }

    fn of_with_mac_office_dfont(
        face: &ttf_parser::Face<'_>,
        prefer_office_hhea: bool,
    ) -> Option<Self> {
        let os2 = face.tables().os2?;
        let table = face
            .raw_face()
            .table(ttf_parser::Tag::from_bytes(b"OS/2"))?;
        let hhea = face.tables().hhea;
        // Version 1 added both codepage-range words. A truncated range is
        // not a positive face classification. CP932/936/949/950 occupy bits 17 through 20.
        let cjk = table.len() >= 86
            && u16::from_be_bytes([table[0], table[1]]) >= 1
            && u32::from_be_bytes(table[78..82].try_into().ok()?) & 0x001e0000 != 0;
        if cjk && hhea.ascender > 0 && hhea.descender <= 0 {
            return Some(Self {
                ascent: i32::from(hhea.ascender),
                descent: -i32::from(hhea.descender),
                leading: 0,
                own_split: None,
                cjk: true,
            });
        }
        // `ttf-parser`'s `use_typographic_metrics()` requires `OS/2` version >= 4,
        // but Microsoft's `Cambria Math` (`Cambria.ttc[1]`) ships with `OS/2`
        // version 3 and `fsSelection` bit 7 (`0x0080`, `USE_TYPO_METRICS`) set
        // alongside giant math-operator `usWinAscent`/`usWinDescent` (`5.58 em`).
        // Word honors bit 7 regardless of `OS/2` version whenever typographic
        // ascender/descender are valid.
        let raw_use_typo = table.len() >= 64
            && (u16::from_be_bytes([table[62], table[63]]) & 0x0080) != 0
            && os2.typographic_ascender() > 0
            && os2.typographic_descender() <= 0;
        if os2.use_typographic_metrics() || raw_use_typo {
            return Some(Self {
                ascent: i32::from(os2.typographic_ascender()),
                descent: -i32::from(os2.typographic_descender()),
                leading: i32::from(os2.typographic_line_gap()).max(0),
                own_split: None,
                cjk: false,
            });
        }
        // Apple AAT system fonts (which carry a `morx` or `mort` table and do
        // not set `OS/2 USE_TYPO_METRICS`) report `hhea` line metrics to Word
        // on macOS when `hhea` agrees with `OS/2` typographic ascender/descender
        // (e.g. Palatino, Baskerville, Times). Faces whose `hhea` diverges from
        // `OS/2` sTypo (such as Helvetica, where Word uses ~1.20 em matching
        // OS/2 Windows metrics) and all Windows/Office/bundled fonts continue
        // through the Windows OS/2 branch below.
        let is_apple_aat = face
            .raw_face()
            .table(ttf_parser::Tag::from_bytes(b"morx"))
            .is_some()
            || face
                .raw_face()
                .table(ttf_parser::Tag::from_bytes(b"mort"))
                .is_some();
        if is_apple_aat
            && hhea.ascender > 0
            && hhea.descender <= 0
            && hhea.ascender == os2.typographic_ascender()
            && hhea.descender == os2.typographic_descender()
        {
            return Some(Self {
                ascent: i32::from(hhea.ascender),
                descent: -i32::from(hhea.descender),
                leading: i32::from(hhea.line_gap).max(0),
                own_split: None,
                cjk: false,
            });
        }
        // `usWinAscent` and `usWinDescent` are unsigned. ttf-parser reads
        // them as signed and negates the descent, which overflows at 32768,
        // so the two fields are read here directly.
        let unsigned = |offset: usize| {
            table
                .get(offset..offset + 2)
                .map(|bytes| i32::from(u16::from_be_bytes([bytes[0], bytes[1]])))
        };
        let ascent = unsigned(74)?;
        let descent = unsigned(76)?;
        if ascent + descent == 0 {
            return None;
        }
        let hhea_ascent = i32::from(hhea.ascender);
        let hhea_descent = -i32::from(hhea.descender);
        let hhea_gap = i32::from(hhea.line_gap);
        let hhea_total = hhea_ascent + hhea_descent + hhea_gap;
        let hhea_nonneg_total = hhea_ascent + hhea_descent + hhea_gap.max(0);
        let windows_total = ascent + descent;
        let upm = i32::from(face.units_per_em());
        let is_placeholder_three_to_one_hhea =
            upm > 0 && hhea_ascent * 4 == upm * 3 && hhea_descent * 4 == upm && hhea_gap == 0;
        if prefer_office_hhea
            && hhea_ascent > 0
            && hhea_descent >= 0
            && hhea_nonneg_total < windows_total
            && !is_placeholder_three_to_one_hhea
        {
            return Some(Self {
                ascent: hhea_ascent,
                descent: hhea_descent,
                leading: hhea_gap.max(0),
                own_split: None,
                cjk: false,
            });
        }
        Some(Self {
            ascent,
            descent,
            leading: (hhea_total - windows_total).max(0),
            // Word lines take each run's greatest nonnegative extent.
            // A baseline outside the line would increase its pitch there.
            own_split: (hhea_total == windows_total
                && hhea_ascent + hhea_gap >= 0
                && hhea_descent >= 0)
                .then_some((hhea_ascent, hhea_descent, hhea_gap)),
            cjk: false,
        })
    }
}

/// One successfully shaped nonempty final text contribution.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FontContribution {
    pub font_id: FontId,
    pub requested_family: Option<String>,
}

/// A transactional local capture within the current bounded trace.
#[derive(Debug)]
pub struct FontContributionScope {
    generation: u64,
    event_start: usize,
    depth: usize,
    owns_trace: bool,
    diagnostic_start: usize,
    word_diagnostic_start: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum FontTraceEvent {
    Resolution(FontId),
    Contribution(FontContribution),
}

struct ParagraphFontTrace {
    events: Vec<FontTraceEvent>,
    generation: u64,
    scope_depth: usize,
    owned_family_bytes: usize,
    overflowed: bool,
}

/// Manages font discovery, loading, shaping, and metrics.
pub struct FontManager {
    db: fontdb::Database,
    /// Database before document-embedded or caller fonts are applied.
    base_db: fontdb::Database,
    /// Caller labels whose faces are retained in `base_db`.
    base_caller_aliases: HashMap<String, Vec<fontdb::ID>>,
    /// Caller embedded families whose faces are retained in `base_db`.
    base_caller_families: HashMap<String, Vec<fontdb::ID>>,
    /// Map from FontKey to loaded font info.
    cache: HashMap<FontKey, usize>,
    /// Manager-owned bytes for bundled, embedded, and caller-provided faces.
    memory_face_data: HashMap<fontdb::ID, Arc<[u8]>>,
    /// All loaded fonts.
    fonts: Vec<LoadedFont>,
    /// Next font ID counter.
    next_id: u32,
    /// Fonts already discovered as covering something the requested family
    /// could not, keyed by (bold, italic, has_cjk, prefer_sans).
    ///
    /// Finding a font that covers a character means loading and inspecting
    /// faces, which is far too slow to repeat per character. Once a CJK face
    /// has been found for one character it almost always covers the rest of
    /// the run, so it is tried first next time. Separating CJK from non-CJK
    /// and sans-serif from serif prevents an earlier fallback from hijacking
    /// later runs in a different script or style family.
    coverage_fallbacks: HashMap<(bool, bool, bool, bool), Vec<usize>>,
    /// Whether system fonts were loaded into the base database.
    system_fonts_loaded: bool,
    /// Characters already searched for and not found in any available font, so
    /// the scan is not repeated for every occurrence.
    coverage_misses: HashSet<char>,
    /// Exact additional font set currently loaded into `db`.
    additional_fonts: Vec<FontFile>,
    /// One decoded body per physical embedded part and every owned alias.
    embedded_fonts: Vec<(Vec<String>, Arc<[u8]>)>,
    /// Owned embedded typeface aliases, separate from caller provenance.
    embedded_aliases: HashMap<String, Vec<fontdb::ID>>,
    /// Lowercased caller labels mapped to the exact faces loaded from their
    /// bytes. Rebuilt together with `additional_fonts`.
    caller_aliases: HashMap<String, Vec<fontdb::ID>>,
    /// Exact embedded caller families mapped to their loaded faces, so caller
    /// bytes take priority over bundled faces with the same family.
    caller_families: HashMap<String, Vec<fontdb::ID>>,
    /// Exact caller-declared alias identity for cheap change detection.
    explicit_aliases: Vec<(String, String)>,
    /// Lowercased requested family mapped to the caller-declared target.
    explicit_alias_map: HashMap<String, String>,
    document_font_alternates: HashMap<String, String>,
    east_asia_theme_lang: Option<String>,
    /// Bounded exact-key shaping results.
    shaping_memo: Mutex<ShapingMemo>,
    /// Explicit request-local optional GPOS pair permission, fixed between memo clears.
    optional_gpos_pair_kerning_permission: Option<bool>,
    /// Exact resolution events for one cache-candidate paragraph.
    paragraph_font_trace: Option<ParagraphFontTrace>,
    /// Distinct current-layout fonts in first-resolution order.
    layout_fonts: Vec<FontId>,
    // At most one current-output message per Aptos request spelling.
    // Scope capture rolls provisional messages back with their contributions.
    layout_font_diagnostics: Vec<Diagnostic>,
    // Word-only substitution facts: a requested family absent from the
    // selected tier and a physical fallback face chosen instead. Kept apart
    // from `layout_font_diagnostics`, which PowerPoint already reads.
    word_substitution_diagnostics: Vec<Diagnostic>,
}

/// System-tier Latin/Arabic/symbol coverage faces tried before bundled
/// complex-script and CJK faces when system fonts are active and the missing
/// characters contain no CJK codepoints.
const SYSTEM_NON_CJK_COVERAGE_FAMILIES: &[&str] = &[
    "Times New Roman",
    "Arial",
    "Segoe UI Symbol",
    "Arial Unicode MS",
    "Apple Symbols",
    "Lucida Grande",
];

const SYSTEM_SANS_NON_CJK_COVERAGE_FAMILIES: &[&str] = &[
    "Arial",
    "Segoe UI Symbol",
    "Apple Symbols",
    "Arial Unicode MS",
    "Lucida Grande",
    "Times New Roman",
];

fn is_sans_serif_family_name(name: &str) -> bool {
    let lower = name.trim().to_ascii_lowercase();
    matches!(
        lower.as_str(),
        "arial"
            | "arial narrow"
            | "arial black"
            | "arial unicode ms"
            | "helvetica"
            | "helvetica neue"
            | "calibri"
            | "calibri light"
            | "carlito"
            | "aptos"
            | "aptos display"
            | "aptos narrow"
            | "aptos light"
            | "segoe ui"
            | "segoe ui light"
            | "segoe ui semilight"
            | "segoe ui semibold"
            | "segoe ui black"
            | "selawik"
            | "roboto"
            | "liberation sans"
            | "dejavu sans"
            | "verdana"
            | "tahoma"
            | "trebuchet ms"
            | "candara"
            | "corbel"
            | "poppins"
            | "lato"
            | "inter"
            | "open sans"
            | "source sans pro"
            | "source sans 3"
            | "avenir"
            | "avenir next"
            | "avenir next condensed"
            | "noto sans"
            | "dm sans"
    ) || lower.starts_with("segoe ui ")
        || lower.starts_with("aptos ")
        || lower.starts_with("source sans")
        || lower.starts_with("franklin gothic")
}

fn is_kana_char(ch: char) -> bool {
    matches!(ch as u32, 0x3040..=0x30FF | 0x31F0..=0x31FF | 0xFF65..=0xFF9F)
}

fn is_hangul_char(ch: char) -> bool {
    matches!(
        ch as u32,
        0x1100..=0x11FF | 0x3130..=0x318F | 0xA960..=0xA97F | 0xAC00..=0xD7AF | 0xD7B0..=0xD7FF
    )
}

fn is_cjk_char(ch: char) -> bool {
    matches!(
        ch as u32,
        0x1100..=0x11FF
            | 0x2E80..=0x2FFF
            | 0x3000..=0x33FF
            | 0x3400..=0x4DBF
            | 0x4E00..=0x9FFF
            | 0xA960..=0xA97F
            | 0xAC00..=0xD7AF
            | 0xD7B0..=0xD7FF
            | 0xF900..=0xFAFF
            | 0xFE30..=0xFE4F
            | 0xFF00..=0xFFEF
            | 0x20000..=0x2FA1F
            | 0x30000..=0x323AF
    )
}

/// Strip legacy Windows codepage and Office encoding suffixes from a requested
/// font family name (for example `"Times New Roman CYR"` -> `"Times New Roman"`).
fn strip_legacy_codepage_suffix(name: &str) -> Option<&str> {
    let trimmed = name.trim();
    for suffix in [" CYR", " CE", " Baltic", " Greek", " Tur", " (W1)"] {
        if trimmed.len() > suffix.len() {
            let split = trimmed.len() - suffix.len();
            if trimmed.is_char_boundary(split) && trimmed[split..].eq_ignore_ascii_case(suffix) {
                let base = trimmed[..split].trim_end();
                if !base.is_empty() {
                    return Some(base);
                }
            }
        }
    }
    None
}

/// Strip trailing weight and/or style tokens from a requested font family name
/// (for example `"Arial Bold"` -> `("Arial", Some(Weight::BOLD), None)` or
/// `"Times New Roman Bold Italic"` -> `("Times New Roman", Some(Weight::BOLD), Some(Style::Italic))`).
/// Peels an optional style suffix first and then an optional weight suffix so
/// arbitrary space- or hyphen-delimited combinations work without duplicating
/// a matrix. Consulted after exact family, alias, and codepage-suffix lookups
/// miss and before `fontTable.xml` `altName` fallback, so exact installed
/// families such as `"Calibri Light"` keep matching directly while suffixed
/// requests keep their promoted weight/style into any alternate match.
fn strip_weight_style_suffix(
    name: &str,
) -> Option<(&str, Option<fontdb::Weight>, Option<fontdb::Style>)> {
    fn strip_delimited_suffix<'a>(s: &'a str, token: &str) -> Option<&'a str> {
        if s.len() <= token.len() {
            return None;
        }
        let split = s.len() - token.len();
        if !s.is_char_boundary(split) || !s[split..].eq_ignore_ascii_case(token) {
            return None;
        }
        let prefix = &s[..split];
        if !prefix.ends_with([' ', '-']) {
            return None;
        }
        let base = prefix.trim_end_matches([' ', '-']);
        (!base.is_empty()).then_some(base)
    }

    let mut current = name.trim();
    let mut matched = false;
    let mut weight: Option<fontdb::Weight> = None;
    let mut style: Option<fontdb::Style> = None;

    // 1. Concatenated compound and PostScript MT tokens (e.g. "Arial-BoldItalic",
    //    "Arial BoldOblique", "TimesNewRomanPS-BoldMT", "TimesNewRomanPS-BoldItalicMT").
    for &(token, w, s) in &[
        (
            "BoldItalicMT",
            Some(fontdb::Weight::BOLD),
            Some(fontdb::Style::Italic),
        ),
        (
            "BoldObliqueMT",
            Some(fontdb::Weight::BOLD),
            Some(fontdb::Style::Italic),
        ),
        (
            "BoldItalic",
            Some(fontdb::Weight::BOLD),
            Some(fontdb::Style::Italic),
        ),
        (
            "BoldOblique",
            Some(fontdb::Weight::BOLD),
            Some(fontdb::Style::Italic),
        ),
        ("BoldMT", Some(fontdb::Weight::BOLD), None),
        ("ItalicMT", None, Some(fontdb::Style::Italic)),
        ("ObliqueMT", None, Some(fontdb::Style::Italic)),
    ] {
        if let Some(base) = strip_delimited_suffix(current, token) {
            return Some((base, w, s));
        }
    }

    // 2. Optional trailing style token ("Italic" / "Oblique").
    for token in ["Italic", "Oblique"] {
        if let Some(base) = strip_delimited_suffix(current, token) {
            current = base;
            style = Some(fontdb::Style::Italic);
            matched = true;
            break;
        }
    }

    // 3. Optional trailing weight or regular token (including space-separated
    //    compound forms such as "Semi Bold" or "Extra Bold").
    const WEIGHT_TOKENS: &[(&str, Option<fontdb::Weight>)] = &[
        ("Extra Bold", Some(fontdb::Weight::EXTRA_BOLD)),
        ("Ultra Bold", Some(fontdb::Weight::EXTRA_BOLD)),
        ("Semi Bold", Some(fontdb::Weight::SEMIBOLD)),
        ("Demi Bold", Some(fontdb::Weight::SEMIBOLD)),
        ("Extra Light", Some(fontdb::Weight::EXTRA_LIGHT)),
        ("Semi Light", Some(fontdb::Weight::LIGHT)),
        ("ExtraBold", Some(fontdb::Weight::EXTRA_BOLD)),
        ("UltraBold", Some(fontdb::Weight::EXTRA_BOLD)),
        ("SemiBold", Some(fontdb::Weight::SEMIBOLD)),
        ("DemiBold", Some(fontdb::Weight::SEMIBOLD)),
        ("ExtraLight", Some(fontdb::Weight::EXTRA_LIGHT)),
        ("Bold", Some(fontdb::Weight::BOLD)),
        ("Medium", Some(fontdb::Weight::MEDIUM)),
        ("SemiLight", Some(fontdb::Weight::LIGHT)),
        ("Light", Some(fontdb::Weight::LIGHT)),
        ("Black", Some(fontdb::Weight::BLACK)),
        ("Heavy", Some(fontdb::Weight::BLACK)),
        ("Regular", None),
        ("Book", None),
    ];
    for &(token, w) in WEIGHT_TOKENS {
        if let Some(base) = strip_delimited_suffix(current, token) {
            current = base;
            weight = w;
            matched = true;
            break;
        }
    }

    matched.then_some((current, weight, style))
}

/// Strip a single-comma PostScript/PDF weight or style suffix (such as
/// `"Arial,Bold"`, `"TimesNewRoman,Bold"`, or `"Calibri,BoldItalic"`) without
/// touching multi-item CSS fallback lists or quoted family lists.
fn strip_comma_weight_style_suffix(
    name: &str,
) -> Option<(&str, Option<fontdb::Weight>, Option<fontdb::Style>)> {
    let trimmed = name.trim();
    if trimmed.contains('"') || trimmed.contains('\'') {
        return None;
    }
    let (raw_base, raw_suffix) = trimmed.split_once(',')?;
    if raw_suffix.contains(',') {
        return None;
    }
    let base = raw_base.trim();
    let suffix = raw_suffix.trim();
    if base.is_empty() || suffix.is_empty() {
        return None;
    }
    // Reuse `strip_weight_style_suffix` by testing a synthetic space-delimited
    // token; only accept when the ENTIRE post-comma token is consumed so a
    // second family name like `"Calibri, Arial"` is never mistaken for a suffix.
    let probe = format!("_ {suffix}");
    let (left, weight, style) = strip_weight_style_suffix(&probe)?;
    (left == "_").then_some((base, weight, style))
}

fn strip_any_weight_style_suffix(
    name: &str,
) -> Option<(&str, Option<fontdb::Weight>, Option<fontdb::Style>)> {
    if name.contains(',') {
        strip_comma_weight_style_suffix(name)
    } else {
        strip_weight_style_suffix(name)
    }
}

/// Parse a CSS comma-separated font-family list (such as
/// `"Calibri", Arial, sans-serif`) into concrete family candidates and an
/// optional CSS generic family keyword (`sans-serif`, `serif`, `monospace`,
/// `system-ui`).
fn parse_css_font_family_list(raw: &str) -> (Vec<&str>, Option<&'static str>) {
    let mut candidates = Vec::new();
    let mut generic = None;
    let mut start = 0usize;
    let mut in_quote: Option<char> = None;
    let mut parts: Vec<&str> = Vec::new();
    for (idx, ch) in raw.char_indices() {
        match in_quote {
            Some(q) if ch == q => in_quote = None,
            None if ch == '"' || ch == '\'' => in_quote = Some(ch),
            None if ch == ',' => {
                parts.push(&raw[start..idx]);
                start = idx + 1;
            }
            _ => {}
        }
    }
    parts.push(&raw[start..]);

    for part in parts {
        let trimmed = part.trim();
        let unquoted = trimmed
            .strip_prefix('"')
            .and_then(|s| s.strip_suffix('"'))
            .or_else(|| {
                trimmed
                    .strip_prefix('\'')
                    .and_then(|s| s.strip_suffix('\''))
            })
            .unwrap_or(trimmed)
            .trim();
        if unquoted.is_empty() {
            continue;
        }
        let lower = unquoted.to_ascii_lowercase();
        match lower.as_str() {
            "sans-serif" => {
                generic.get_or_insert("sans-serif");
            }
            "system-ui" => {
                generic.get_or_insert("system-ui");
            }
            "serif" => {
                generic.get_or_insert("serif");
            }
            "monospace" => {
                generic.get_or_insert("monospace");
            }
            "cursive" | "fantasy" => {}
            _ => candidates.push(unquoted),
        }
    }
    (candidates, generic)
}

/// Choose class-aware generic fallback families for system-font mode based on
/// whole ASCII word tokens in the requested family name.
fn system_generic_fallbacks(family_name: &str) -> &'static [&'static str] {
    let lower = family_name.trim().to_ascii_lowercase();
    let tokens: Vec<&str> = lower
        .split(|c: char| !c.is_ascii_alphanumeric())
        .filter(|t| !t.is_empty())
        .collect();
    let has_any = |needles: &[&str]| tokens.iter().any(|t| needles.contains(t));
    if has_any(&["mono", "monospace", "courier", "consolas", "menlo", "code"]) {
        &[
            "Courier New",
            "Liberation Mono",
            "DejaVu Sans Mono",
            "Arial",
            "Carlito",
        ]
    } else if !has_any(&["sans", "gothic", "grotesk", "grotesque"])
        && has_any(&[
            "serif",
            "times",
            "garamond",
            "minion",
            "baskerville",
            "caslon",
            "didot",
            "bodoni",
            "century",
            "antiqua",
            "palatino",
            "cambria",
            "georgia",
            "sabon",
            "charter",
        ])
    {
        &[
            "Times New Roman",
            "Caladea",
            "Liberation Serif",
            "Georgia",
            "Arial",
            "Carlito",
        ]
    } else {
        &[
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
            "DejaVu Sans",
            "Noto Sans",
        ]
    }
}

/// Families with broad non-Latin coverage, tried before scanning everything.
///
/// Ordered roughly by how likely each is to be installed. This is only a fast
/// path: if none of them is present the full font database is still searched.
const BROAD_COVERAGE_FAMILIES: &[&str] = &[
    // Deterministic complex-script fallbacks bundled by this crate
    "Noto Sans Arabic",
    "Noto Sans Devanagari",
    "Noto Sans Thai",
    "Noto Sans SC",
    // Bundled with or shipped alongside many Linux distributions
    "Noto Sans CJK SC",
    "Noto Sans CJK JP",
    "Noto Sans CJK KR",
    "Noto Sans CJK TC",
    "Noto Serif CJK SC",
    "Source Han Sans SC",
    "WenQuanYi Zen Hei",
    "WenQuanYi Micro Hei",
    // macOS
    "PingFang SC",
    "PingFang TC",
    "Hiragino Sans",
    "Hiragino Kaku Gothic ProN",
    "Apple SD Gothic Neo",
    "Songti SC",
    "STHeiti",
    // Windows
    "Microsoft YaHei",
    "Microsoft JhengHei",
    "SimSun",
    "SimHei",
    "NSimSun",
    "Yu Gothic",
    "MS Gothic",
    "Yu Mincho",
    "MS Mincho",
    "Meiryo",
    "Malgun Gothic",
    // Wide-coverage generalists
    "Arial Unicode MS",
    "DejaVu Sans",
];

const RESOLUTION_CACHE_MAX_ENTRIES: usize = 256;
const COVERAGE_FALLBACK_MAX_ENTRIES: usize = 256;
const COVERAGE_MISS_MAX_ENTRIES: usize = 4_096;
const PARAGRAPH_FONT_TRACE_MAX_ENTRIES: usize = 4_096;
const PARAGRAPH_FONT_TRACE_MAX_BYTES: usize = SHAPING_CACHE_MAX_BYTES;
static NEXT_FONT_TRACE_GENERATION: AtomicUsize = AtomicUsize::new(1);

/// Maximum caller-declared aliases retained for resolution identity.
const CALLER_ALIAS_MAX_ENTRIES: usize = 256;

/// Maximum aggregate UTF-8 payload retained by the ordered caller-alias
/// identity and its lowercased lookup map.
const CALLER_ALIAS_MAX_RETAINED_BYTES: usize = 64 * 1024;

/// Return the deterministic prefix that fits both caller-alias ceilings.
///
/// The byte accounting includes requested and target strings in the ordered
/// identity plus the normalized requested key and target value in the lookup
/// map. The first entry that would exceed either ceiling and every later entry
/// are discarded.
fn bounded_caller_aliases(aliases: &[(String, String)]) -> Vec<(String, String)> {
    let mut bounded = Vec::with_capacity(aliases.len().min(CALLER_ALIAS_MAX_ENTRIES));
    let mut retained_bytes = 0usize;
    for (requested, target) in aliases {
        if bounded.len() == CALLER_ALIAS_MAX_ENTRIES {
            break;
        }
        let normalized_requested = requested.to_lowercase();
        let entry_bytes = requested
            .len()
            .saturating_add(target.len())
            .saturating_add(normalized_requested.len())
            .saturating_add(target.len());
        let next_retained_bytes = retained_bytes.saturating_add(entry_bytes);
        if next_retained_bytes > CALLER_ALIAS_MAX_RETAINED_BYTES {
            break;
        }
        bounded.push((requested.to_owned(), target.to_owned()));
        retained_bytes = next_retained_bytes;
    }
    bounded
}

impl Default for FontManager {
    fn default() -> Self {
        Self::new()
    }
}

impl FontManager {
    /// Configure optional GPOS pair kerning for explicit nominal kerning requests.
    /// Unconfigured and permitted requests retain the existing shaping policy.
    pub fn set_optional_gpos_pair_kerning_permission(&mut self, permission: Option<bool>) -> bool {
        if self.optional_gpos_pair_kerning_permission == permission {
            return false;
        }
        self.optional_gpos_pair_kerning_permission = permission;
        self.shaping_memo.clear_poison();
        self.shaping_memo
            .get_mut()
            .expect("shaping cache poison was cleared")
            .clear();
        true
    }

    /// Return the exact permission associated with this manager's shaping work.
    pub fn optional_gpos_pair_kerning_permission(&self) -> Option<bool> {
        self.optional_gpos_pair_kerning_permission
    }

    fn from_base_database(db: fontdb::Database) -> Self {
        Self::from_base_database_with_mode(db, false)
    }

    fn from_base_database_with_mode(db: fontdb::Database, system_fonts_loaded: bool) -> Self {
        Self {
            base_db: db.clone(),
            base_caller_aliases: HashMap::new(),
            base_caller_families: HashMap::new(),
            db,
            cache: HashMap::new(),
            memory_face_data: HashMap::new(),
            fonts: Vec::new(),
            next_id: 0,
            coverage_fallbacks: HashMap::new(),
            system_fonts_loaded,
            coverage_misses: HashSet::new(),
            additional_fonts: Vec::new(),
            embedded_fonts: Vec::new(),
            embedded_aliases: HashMap::new(),
            caller_aliases: HashMap::new(),
            caller_families: HashMap::new(),
            explicit_aliases: Vec::new(),
            explicit_alias_map: HashMap::new(),
            document_font_alternates: HashMap::new(),
            east_asia_theme_lang: None,
            shaping_memo: Mutex::new(ShapingMemo::new()),
            optional_gpos_pair_kerning_permission: None,
            paragraph_font_trace: None,
            layout_fonts: Vec::new(),
            layout_font_diagnostics: Vec::new(),
            word_substitution_diagnostics: Vec::new(),
        }
    }

    /// Create a new FontManager and load system fonts.
    ///
    /// Bundled fonts (Carlito, Caladea, Liberation) are loaded as fallbacks.
    /// System fonts are discovered when the `system-fonts` feature is enabled.
    pub fn new() -> Self {
        #[cfg(feature = "system-fonts")]
        {
            Self::from_base_database_with_mode(normal_font_database().clone(), true)
        }

        #[cfg(not(feature = "system-fonts"))]
        Self::from_base_database(bundled_font_database())
    }

    /// Use installed Office faces in the system tier of the Word layout engine.
    #[doc(hidden)]
    pub fn new_for_word() -> Self {
        #[cfg(all(target_os = "macos", feature = "system-fonts"))]
        {
            let database = WORD_SYSTEM_FONT_DATABASE.get_or_init(|| {
                let mut database = normal_font_database().clone();
                load_word_office_fonts(
                    &mut database,
                    Path::new("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
                );
                if let Some(home) = std::env::var_os("HOME") {
                    let directory = PathBuf::from(home)
                        .join("Applications/Microsoft Word.app/Contents/Resources/DFonts");
                    load_word_office_fonts(&mut database, &directory);
                }
                add_word_arial_family_aliases(&mut database);
                add_word_times_family_aliases(&mut database);
                add_word_office_subfamily_aliases(&mut database);
                database
            });
            Self::from_base_database_with_mode(database.clone(), true)
        }
        #[cfg(not(all(target_os = "macos", feature = "system-fonts")))]
        {
            Self::new()
        }
    }

    /// Create a font manager that loads bundled fonts without discovering
    /// system fonts.
    ///
    /// This mode makes font resolution reproducible across machines.
    pub fn new_deterministic() -> Result<Self> {
        Ok(Self::from_base_database(bundled_font_database()))
    }

    /// Load or replace additional font files (user-provided or extracted from
    /// an OOXML package).
    ///
    /// An unchanged set is a no-op so a reusable engine retains resolution and
    /// shaping state. A changed set rebuilds from the isolated base database,
    /// which prevents stale face ids and bounds repeated document edits.
    pub fn load_additional_fonts(&mut self, font_files: &[FontFile]) -> bool {
        if self.additional_fonts == font_files {
            return false;
        }
        let embedded = self.embedded_fonts.clone();
        // Previously admitted immutable embedded sources remain valid. Refuse
        // atomically if rebuilding ever fails instead of clearing active state.
        self.rebuild_font_sources(&embedded, font_files).is_ok()
    }

    /// Load bounded physical embedded font sources and all their owned aliases.
    /// Caller faces retain priority. An unchanged set preserves loaded IDs and caches.
    #[doc(hidden)]
    pub fn load_embedded_fonts(&mut self, sources: &[(Vec<String>, Arc<[u8]>)]) -> Result<bool> {
        if self.embedded_fonts == sources {
            return Ok(false);
        }
        let callers = self.additional_fonts.clone();
        self.rebuild_font_sources(sources, &callers)?;
        Ok(true)
    }

    fn rebuild_font_sources(
        &mut self,
        embedded_fonts: &[(Vec<String>, Arc<[u8]>)],
        font_files: &[FontFile],
    ) -> Result<()> {
        const FACE_LIMIT: usize = 64 * 1024 * 1024;
        const TOTAL_LIMIT: usize = 256 * 1024 * 1024;
        const ALIAS_LIMIT: usize = 16_384;
        const ALIAS_BYTES_LIMIT: usize = 4 * 1024 * 1024;
        let refused = || {
            LayoutError::FontParse(
                "embedded font sources exceed the data or alias limits".to_owned(),
            )
        };
        if embedded_fonts.len() > 4096 {
            return Err(refused());
        }
        let mut total = 0usize;
        let mut aliases = 0usize;
        let mut alias_bytes = 0usize;
        for (names, data) in embedded_fonts {
            total = total.checked_add(data.len()).ok_or_else(refused)?;
            aliases = aliases.checked_add(names.len()).ok_or_else(refused)?;
            if data.len() > FACE_LIMIT
                || total > TOTAL_LIMIT
                || aliases > ALIAS_LIMIT
                || names.is_empty()
            {
                return Err(refused());
            }
            for name in names {
                alias_bytes = alias_bytes
                    .checked_add(name.len().saturating_mul(4))
                    .ok_or_else(refused)?;
                if name.is_empty() || name.len() > 4096 || alias_bytes > ALIAS_BYTES_LIMIT {
                    return Err(refused());
                }
            }
        }
        let mut face_count = 0usize;
        let mut alias_references = 0usize;
        let mut font_name_bytes = 0usize;
        for (names, data) in embedded_fonts {
            let count = ttf_parser::fonts_in_collection(data).unwrap_or(1);
            if count == 0 || count > 256 {
                return Err(refused());
            }
            face_count = face_count.checked_add(count as usize).ok_or_else(refused)?;
            alias_references = alias_references
                .checked_add(
                    names
                        .len()
                        .checked_mul(count as usize)
                        .ok_or_else(refused)?,
                )
                .ok_or_else(refused)?;
            if face_count > 4096 || alias_references > 262_144 {
                return Err(refused());
            }
            for index in 0..count {
                let face = ttf_parser::Face::parse(data, index).map_err(|error| {
                    LayoutError::FontParse(format!("embedded font face: {error:?}"))
                })?;
                if face.names().len() > 1024 {
                    return Err(refused());
                }
                for name in face.names() {
                    font_name_bytes = font_name_bytes
                        .checked_add(name.name.len())
                        .ok_or_else(refused)?;
                    if font_name_bytes > ALIAS_BYTES_LIMIT {
                        return Err(refused());
                    }
                }
            }
        }
        let mut db = self.base_db.clone();
        let mut embedded_aliases: HashMap<String, Vec<fontdb::ID>> = HashMap::new();
        for (names, data) in embedded_fonts {
            let before = db.len();
            let mut body = Vec::new();
            body.try_reserve_exact(data.len()).map_err(|error| {
                LayoutError::FontParse(format!("embedded font allocation: {error}"))
            })?;
            body.extend_from_slice(data);
            db.load_font_data(body);
            let ids = db
                .faces()
                .skip(before)
                .map(|face| face.id)
                .collect::<Vec<_>>();
            if ids.is_empty() {
                return Err(LayoutError::FontParse(
                    "embedded font contains no supported faces".to_owned(),
                ));
            }
            for name in names {
                embedded_aliases
                    .entry(name.to_lowercase())
                    .or_default()
                    .extend(ids.iter().copied());
            }
        }
        let mut caller_aliases = self.base_caller_aliases.clone();
        let mut caller_families = self.base_caller_families.clone();
        // Constructor rows survive only while the new database still holds
        // the exact base Binary source and face index that produced them.
        let base_caller_ids = self
            .base_caller_aliases
            .values()
            .chain(self.base_caller_families.values())
            .flatten()
            .copied()
            .collect::<HashSet<_>>();
        let mut memory = HashMap::new();
        for (id, owner) in &self.memory_face_data {
            if !base_caller_ids.contains(id) {
                continue;
            }
            let (Some(current), Some(base)) = (self.db.face(*id), self.base_db.face(*id)) else {
                continue;
            };
            let same_source = match (&current.source, &base.source) {
                (fontdb::Source::Binary(current), fontdb::Source::Binary(base)) => {
                    Arc::ptr_eq(current, base)
                }
                #[allow(unreachable_patterns)]
                _ => false,
            };
            if same_source
                && current.index == base.index
                && binary_source_owns_bytes(&self.base_db, *id, owner)
            {
                memory.insert(*id, Arc::clone(owner));
            }
        }
        for font_file in font_files {
            Self::load_caller_font(
                &mut db,
                &mut caller_aliases,
                &mut caller_families,
                &mut memory,
                &font_file.family,
                Arc::clone(&font_file.data),
            );
        }
        // CSS ranking still compares every face. On an equal rank, retain
        // constructor provenance ahead of the additional tier. Reverse the
        // constructor block so its established first-loaded tie stays first
        // when best_caller_face visits the additional tier last-loaded first.
        for (active, base) in [
            (&mut caller_aliases, &self.base_caller_aliases),
            (&mut caller_families, &self.base_caller_families),
        ] {
            for (family, base_ids) in base {
                if let Some(ids) = active.get_mut(family) {
                    ids[..base_ids.len()].reverse();
                    ids.rotate_left(base_ids.len());
                }
            }
        }

        self.db = db;
        self.caller_aliases = caller_aliases;
        self.caller_families = caller_families;
        self.embedded_aliases = embedded_aliases;
        self.cache.clear();
        self.memory_face_data = memory;
        self.fonts.clear();
        self.next_id = 0;
        self.coverage_fallbacks.clear();
        self.coverage_misses.clear();
        self.additional_fonts = font_files.to_vec();
        self.embedded_fonts = embedded_fonts.to_vec();
        if self.shaping_memo.is_poisoned() {
            self.shaping_memo.clear_poison();
        }
        self.shaping_memo
            .get_mut()
            .expect("shaping cache poison was cleared")
            .clear();
        Ok(())
    }

    /// Create a FontManager with user-provided fonts (no system font loading).
    ///
    /// Each entry is `(family_name, font_bytes)`. This is useful in environments
    /// where system fonts are not available, such as WASM.
    pub fn new_with_fonts(fonts: Vec<(String, Vec<u8>)>) -> Self {
        let mut db = fontdb::Database::new();
        let mut caller_aliases = HashMap::new();
        let mut caller_families = HashMap::new();
        let mut memory = HashMap::new();
        for (family, data) in fonts {
            Self::load_caller_font(
                &mut db,
                &mut caller_aliases,
                &mut caller_families,
                &mut memory,
                &family,
                data.into(),
            );
        }
        let mut manager = Self::from_base_database(db);
        manager.memory_face_data = memory;
        manager.base_caller_aliases = caller_aliases.clone();
        manager.base_caller_families = caller_families.clone();
        manager.caller_aliases = caller_aliases;
        manager.caller_families = caller_families;
        // Constructor-only ties retain their original first-loaded selection.
        for active in [&mut manager.caller_aliases, &mut manager.caller_families] {
            for ids in active.values_mut() {
                ids.reverse();
            }
        }
        manager
    }

    /// Replace byte-free caller aliases from requested family to loaded family.
    ///
    /// An unchanged slice is a no-op. A changed slice invalidates only name
    /// resolution and coverage state. Loaded faces and shaping entries remain
    /// valid because their `FontId` values do not change.
    pub fn set_caller_aliases(&mut self, aliases: &[(String, String)]) -> bool {
        let aliases = bounded_caller_aliases(aliases);
        if self.explicit_aliases == aliases {
            return false;
        }

        self.explicit_alias_map = aliases
            .iter()
            .map(|(requested, target)| (requested.to_lowercase(), target.clone()))
            .collect();
        self.explicit_aliases = aliases;
        self.cache.clear();
        self.coverage_fallbacks.clear();
        self.coverage_misses.clear();
        true
    }

    /// Configure document-provided fallback names after primary font resolution.
    #[doc(hidden)]
    pub fn set_document_font_alternates(&mut self, alternates: &[(String, String)]) -> bool {
        let alternates = bounded_caller_aliases(alternates)
            .into_iter()
            .map(|(primary, alternate)| (primary.to_lowercase(), alternate))
            .collect();
        if self.document_font_alternates == alternates {
            return false;
        }
        self.document_font_alternates = alternates;
        self.cache.clear();
        self.coverage_fallbacks.clear();
        self.coverage_misses.clear();
        true
    }

    /// Configure the document's EastAsia theme-font language tag (from
    /// `w:themeFontLang w:eastAsia`).
    #[doc(hidden)]
    pub fn set_east_asia_theme_lang(&mut self, lang: Option<&str>) -> bool {
        let normalized = lang
            .map(str::trim)
            .filter(|tag| !tag.is_empty())
            .map(str::to_owned);
        if self.east_asia_theme_lang == normalized {
            return false;
        }
        self.east_asia_theme_lang = normalized;
        self.coverage_fallbacks.clear();
        true
    }

    /// Return the configured EastAsia theme-font language tag, if any.
    #[doc(hidden)]
    pub fn east_asia_theme_lang(&self) -> Option<&str> {
        self.east_asia_theme_lang.as_deref()
    }

    fn load_caller_font(
        db: &mut fontdb::Database,
        aliases: &mut HashMap<String, Vec<fontdb::ID>>,
        families: &mut HashMap<String, Vec<fontdb::ID>>,
        memory: &mut HashMap<fontdb::ID, Arc<[u8]>>,
        family: &str,
        data: Arc<[u8]>,
    ) {
        let before = db.len();
        // The erased source owns a clone of the caller's slice handle, so the
        // registered faces and the selected-face bytes share one payload.
        let registered = db.load_font_source(fontdb::Source::Binary(Arc::new(Arc::clone(&data))));
        for id in registered {
            if binary_source_owns_bytes(db, id, &data) {
                memory.insert(id, Arc::clone(&data));
            }
        }
        let loaded_faces = db
            .faces()
            .skip(before)
            .map(|face| {
                (
                    face.id,
                    face.families
                        .iter()
                        .map(|(name, _)| name.clone())
                        .collect::<Vec<_>>(),
                )
            })
            .collect::<Vec<_>>();
        for (id, loaded_families) in &loaded_faces {
            for loaded_family in loaded_families {
                families.entry(loaded_family.clone()).or_default().push(*id);
            }
        }
        if !loaded_faces.is_empty()
            && loaded_faces
                .iter()
                .all(|(_, families)| !families.iter().any(|loaded| loaded == family))
        {
            aliases
                .entry(family.to_lowercase())
                .or_default()
                .extend(loaded_faces.into_iter().map(|(id, _)| id));
        }
    }

    /// Begin one complete layout attempt's exact font-usage trace.
    #[doc(hidden)]
    pub fn begin_layout(&mut self) {
        self.paragraph_font_trace = None;
        self.layout_fonts = Vec::new();
        self.layout_font_diagnostics = Vec::new();
        self.word_substitution_diagnostics.clear();
    }

    /// Begin recording exact events for one bounded cache candidate.
    #[doc(hidden)]
    pub fn begin_paragraph_font_trace(&mut self) {
        let Ok(generation) = NEXT_FONT_TRACE_GENERATION.fetch_update(
            Ordering::Relaxed,
            Ordering::Relaxed,
            |generation| generation.checked_add(1),
        ) else {
            self.paragraph_font_trace = None;
            return;
        };
        let generation = generation as u64;
        self.paragraph_font_trace = Some(ParagraphFontTrace {
            events: Vec::new(),
            generation,
            scope_depth: 0,
            owned_family_bytes: 0,
            overflowed: false,
        });
    }

    /// Finish the legacy resolution-only projection without adding contribution IDs.
    #[doc(hidden)]
    pub fn finish_paragraph_font_trace(&mut self) -> Option<Vec<FontId>> {
        if self.paragraph_font_trace.as_ref()?.scope_depth != 0 {
            return None;
        }
        let trace = self.paragraph_font_trace.take()?;
        if trace.overflowed {
            return None;
        }
        let mut ids = trace
            .events
            .into_iter()
            .filter_map(|event| match event {
                FontTraceEvent::Resolution(id) => Some(id),
                FontTraceEvent::Contribution(_) => None,
            })
            .collect::<Vec<_>>();
        ids.shrink_to_fit();
        Some(ids)
    }

    /// Finish only final contributions. Resolution attempts never establish identity.
    #[doc(hidden)]
    pub fn finish_paragraph_font_contributions(&mut self) -> Option<Vec<FontContribution>> {
        if self.paragraph_font_trace.as_ref()?.scope_depth != 0 {
            return None;
        }
        let trace = self.paragraph_font_trace.take()?;
        if trace.overflowed {
            return None;
        }
        let mut contributions = trace
            .events
            .into_iter()
            .filter_map(|event| match event {
                FontTraceEvent::Contribution(contribution) => Some(contribution),
                FontTraceEvent::Resolution(_) => None,
            })
            .collect::<Vec<_>>();
        contributions.shrink_to_fit();
        Some(contributions)
    }

    /// Finish one ordered bounded cache carrier, preserving resolution inventory.
    #[doc(hidden)]
    pub fn finish_paragraph_font_events(&mut self) -> Option<Vec<FontTraceEvent>> {
        if self.paragraph_font_trace.as_ref()?.scope_depth != 0 {
            return None;
        }
        let mut trace = self.paragraph_font_trace.take()?;
        if trace.overflowed {
            return None;
        }
        trace.events.shrink_to_fit();
        Some(trace.events)
    }

    /// Capture a local shape without replacing a caller's active trace.
    #[doc(hidden)]
    pub fn begin_font_contribution_scope(&mut self) -> Option<FontContributionScope> {
        let owns_trace = self.paragraph_font_trace.is_none();
        if owns_trace {
            self.begin_paragraph_font_trace();
        }
        let trace = self.paragraph_font_trace.as_mut()?;
        if trace.overflowed {
            return None;
        }
        let depth = trace.scope_depth.checked_add(1)?;
        trace.scope_depth = depth;
        Some(FontContributionScope {
            generation: trace.generation,
            event_start: trace.events.len(),
            depth,
            owns_trace,
            diagnostic_start: self.layout_font_diagnostics.len(),
            word_diagnostic_start: self.word_substitution_diagnostics.len(),
        })
    }

    /// Return bounded staged contributions, preserving caller resolution events.
    #[doc(hidden)]
    pub fn finish_font_contribution_scope(
        &mut self,
        scope: FontContributionScope,
    ) -> Result<Option<Vec<FontTraceEvent>>> {
        let trace = self.paragraph_font_trace.as_ref().ok_or_else(|| {
            LayoutError::Layout("font contribution scope no longer active".into())
        })?;
        if trace.generation != scope.generation
            || trace.scope_depth != scope.depth
            || (!trace.overflowed && scope.event_start > trace.events.len())
        {
            return Err(LayoutError::Layout(
                "stale or nested font contribution scope".into(),
            ));
        }
        if trace.overflowed {
            self.layout_font_diagnostics
                .truncate(scope.diagnostic_start);
            self.word_substitution_diagnostics
                .truncate(scope.word_diagnostic_start);
            if scope.owns_trace {
                self.paragraph_font_trace = None;
            } else {
                self.paragraph_font_trace.as_mut().unwrap().scope_depth -= 1;
            }
            return Ok(None);
        }
        let staged = &trace.events[scope.event_start..];
        let bytes = staged.iter().fold(
            staged
                .len()
                .checked_mul(std::mem::size_of::<FontTraceEvent>()),
            |total, event| {
                total.and_then(|total| {
                    total.checked_add(match event {
                        FontTraceEvent::Resolution(_) => 0,
                        FontTraceEvent::Contribution(contribution) => contribution
                            .requested_family
                            .as_ref()
                            .map_or(0, String::capacity),
                    })
                })
            },
        );
        if bytes.is_none_or(|bytes| bytes > PARAGRAPH_FONT_TRACE_MAX_BYTES) {
            return Err(LayoutError::Layout(
                "font trace capture exceeds byte budget".into(),
            ));
        }
        let mut result = Vec::with_capacity(staged.len());
        if result
            .capacity()
            .saturating_mul(std::mem::size_of::<FontTraceEvent>())
            .saturating_add(bytes.unwrap().saturating_sub(std::mem::size_of_val(staged)))
            > PARAGRAPH_FONT_TRACE_MAX_BYTES
        {
            return Err(LayoutError::Layout(
                "font trace capture allocation exceeds budget".into(),
            ));
        }
        result.extend(staged.iter().cloned());
        self.layout_font_diagnostics
            .truncate(scope.diagnostic_start);
        self.word_substitution_diagnostics
            .truncate(scope.word_diagnostic_start);
        if scope.owns_trace {
            self.paragraph_font_trace = None;
        } else {
            let trace = self.paragraph_font_trace.as_mut().unwrap();
            let mut index = 0usize;
            trace.events.retain(|event| {
                let keep =
                    index < scope.event_start || matches!(event, FontTraceEvent::Resolution(_));
                index += 1;
                keep
            });
            trace.owned_family_bytes = trace
                .events
                .iter()
                .filter_map(|event| match event {
                    FontTraceEvent::Contribution(contribution) => {
                        contribution.requested_family.as_ref()
                    }
                    FontTraceEvent::Resolution(_) => None,
                })
                .map(String::capacity)
                .sum();
            trace.scope_depth -= 1;
        }
        Ok(Some(result))
    }

    /// Copy private native shaping context within one bounded admission budget.
    #[doc(hidden)]
    pub fn copy_font_request_context(
        &mut self,
        family: Option<&str>,
        owned_bytes: &mut usize,
        context_entries: &mut usize,
    ) -> Option<String> {
        let family = family?;
        let total = owned_bytes.checked_add(family.len());
        if total.is_none_or(|bytes| bytes > PARAGRAPH_FONT_TRACE_MAX_BYTES)
            || *context_entries >= PARAGRAPH_FONT_TRACE_MAX_ENTRIES
        {
            if let Some(trace) = self.paragraph_font_trace.as_mut() {
                trace.events = Vec::new();
                trace.owned_family_bytes = 0;
                trace.overflowed = true;
            }
            *owned_bytes = PARAGRAPH_FONT_TRACE_MAX_BYTES;
            return None;
        }
        let copied = family.to_owned();
        *context_entries += 1;
        *owned_bytes = owned_bytes.saturating_add(copied.capacity());
        Some(copied)
    }

    /// Admit a successfully shaped final segment, retaining its original request.
    #[doc(hidden)]
    pub fn record_font_contribution(
        &mut self,
        font_id: FontId,
        requested_family: Option<&str>,
        text: &str,
    ) -> Result<()> {
        if text.is_empty() {
            return Ok(());
        }
        self.get_font(font_id)?;
        let bytes = requested_family.map_or(0, str::len);
        if let Some(trace) = self.paragraph_font_trace.as_mut() {
            let total = trace
                .owned_family_bytes
                .checked_add(bytes)
                .and_then(|bytes| {
                    bytes.checked_add(
                        trace
                            .events
                            .capacity()
                            .max(trace.events.len().saturating_add(1))
                            .saturating_mul(std::mem::size_of::<FontTraceEvent>()),
                    )
                });
            if total.is_none_or(|bytes| bytes > PARAGRAPH_FONT_TRACE_MAX_BYTES)
                || trace.events.len() >= PARAGRAPH_FONT_TRACE_MAX_ENTRIES
            {
                trace.events = Vec::new();
                trace.owned_family_bytes = 0;
                trace.overflowed = true;
            } else if !trace.overflowed {
                let requested_family = requested_family.map(str::to_owned);
                trace.owned_family_bytes += requested_family.as_ref().map_or(0, String::capacity);
                trace
                    .events
                    .push(FontTraceEvent::Contribution(FontContribution {
                        font_id,
                        requested_family,
                    }));
                if trace
                    .events
                    .capacity()
                    .saturating_mul(std::mem::size_of::<FontTraceEvent>())
                    .saturating_add(trace.owned_family_bytes)
                    > PARAGRAPH_FONT_TRACE_MAX_BYTES
                {
                    trace.events = Vec::new();
                    trace.owned_family_bytes = 0;
                    trace.overflowed = true;
                }
            }
        }
        if !self.layout_fonts.contains(&font_id) {
            self.layout_fonts.push(font_id);
        }
        self.record_font_approximation(font_id, requested_family);
        Ok(())
    }

    /// Validate the entire cached contribution before any trace or inventory mutation.
    #[doc(hidden)]
    pub fn validate_font_trace_events(&self, contributions: &[FontTraceEvent]) -> Result<()> {
        let owned_bytes = contributions.iter().try_fold(0usize, |total, event| {
            let (id, bytes) = match event {
                FontTraceEvent::Resolution(id) => (*id, 0),
                FontTraceEvent::Contribution(contribution) => (
                    contribution.font_id,
                    contribution
                        .requested_family
                        .as_ref()
                        .map_or(0, String::capacity),
                ),
            };
            self.get_font(id)?;
            total
                .checked_add(bytes)
                .ok_or_else(|| LayoutError::Layout("font trace byte count overflow".into()))
        })?;
        let (count, existing_bytes, capacity, overflowed) = self
            .paragraph_font_trace
            .as_ref()
            .map_or((0, 0, 0, false), |trace| {
                (
                    trace.events.len(),
                    trace.owned_family_bytes,
                    trace.events.capacity(),
                    trace.overflowed,
                )
            });
        let total_count = count.checked_add(contributions.len());
        let total_bytes = total_count
            .and_then(|count| {
                capacity
                    .max(count)
                    .checked_mul(std::mem::size_of::<FontTraceEvent>())
            })
            .and_then(|bytes| bytes.checked_add(existing_bytes))
            .and_then(|bytes| bytes.checked_add(owned_bytes));
        if overflowed
            || total_count.is_none_or(|count| count > PARAGRAPH_FONT_TRACE_MAX_ENTRIES)
            || total_bytes.is_none_or(|bytes| bytes > PARAGRAPH_FONT_TRACE_MAX_BYTES)
        {
            return Err(LayoutError::Layout(
                "font contribution replay exceeds trace budget".into(),
            ));
        }
        Ok(())
    }

    /// Atomically replay an admitted final contribution vector.
    #[doc(hidden)]
    pub fn replay_font_trace_events(&mut self, contributions: &[FontTraceEvent]) -> Result<()> {
        self.validate_font_trace_events(contributions)?;
        if let Some(trace) = self.paragraph_font_trace.as_mut() {
            let mut prepared = Vec::with_capacity(trace.events.len() + contributions.len());
            let owned_bytes = trace.owned_family_bytes
                + contributions
                    .iter()
                    .map(|entry| match entry {
                        FontTraceEvent::Resolution(_) => 0,
                        FontTraceEvent::Contribution(entry) => {
                            entry.requested_family.as_ref().map_or(0, String::capacity)
                        }
                    })
                    .sum::<usize>();
            if prepared
                .capacity()
                .saturating_mul(std::mem::size_of::<FontTraceEvent>())
                .saturating_add(owned_bytes)
                > PARAGRAPH_FONT_TRACE_MAX_BYTES
            {
                return Err(LayoutError::Layout(
                    "font contribution replay allocation exceeds budget".into(),
                ));
            }
            prepared.extend(trace.events.iter().cloned());
            prepared.extend(contributions.iter().cloned());
            trace.owned_family_bytes = prepared
                .iter()
                .filter_map(|event| match event {
                    FontTraceEvent::Contribution(contribution) => {
                        contribution.requested_family.as_ref()
                    }
                    FontTraceEvent::Resolution(_) => None,
                })
                .map(String::capacity)
                .sum();
            trace.events = prepared;
        }
        for event in contributions {
            let id = match event {
                FontTraceEvent::Resolution(id) => *id,
                FontTraceEvent::Contribution(contribution) => contribution.font_id,
            };
            if !self.layout_fonts.contains(&id) {
                self.layout_fonts.push(id);
            }
            if let FontTraceEvent::Contribution(contribution) = event {
                self.record_font_approximation(id, contribution.requested_family.as_deref());
            }
        }
        Ok(())
    }

    /// Replay the exact legacy resolution events attached to a cached paragraph.
    #[doc(hidden)]
    pub fn replay_layout_font_trace(&mut self, trace: &[FontId]) {
        for &font_id in trace {
            self.record_layout_font(font_id);
        }
    }

    /// Distinct current-layout fonts in first-resolution order.
    #[doc(hidden)]
    pub fn current_layout_fonts(&self) -> &[FontId] {
        &self.layout_fonts
    }

    /// Whether no historical loaded face is absent from this layout.
    #[doc(hidden)]
    pub fn every_loaded_font_is_current(&self) -> bool {
        self.fonts
            .iter()
            .map(|font| font.id)
            .eq(self.layout_fonts.iter().copied())
            && self
                .layout_fonts
                .iter()
                .enumerate()
                .all(|(index, font_id)| *font_id == FontId(index as u32))
    }

    /// Drop faces that were loaded by an older successful layout but are no
    /// longer active. Every face used by the current document is retained,
    /// even when that working set contains more than the cache ceilings.
    #[doc(hidden)]
    pub fn retain_current_fonts(&mut self) {
        let current = self.layout_fonts.iter().copied().collect::<HashSet<_>>();
        let old_index_ids = self
            .fonts
            .iter()
            .enumerate()
            .map(|(index, font)| (index, font.id))
            .collect::<HashMap<_, _>>();
        self.fonts.retain(|font| current.contains(&font.id));
        let current_order = self
            .layout_fonts
            .iter()
            .enumerate()
            .map(|(index, font_id)| (*font_id, index))
            .collect::<HashMap<_, _>>();
        self.fonts
            .sort_by_key(|font| current_order.get(&font.id).copied().unwrap_or(usize::MAX));

        let indices = self
            .fonts
            .iter()
            .enumerate()
            .map(|(index, font)| (font.id, index))
            .collect::<HashMap<_, _>>();
        let old_cache = std::mem::take(&mut self.cache);
        self.cache = old_cache
            .into_iter()
            .filter_map(|(key, old_index)| {
                let font_id = old_index_ids.get(&old_index)?;
                Some((key, *indices.get(font_id)?))
            })
            .collect();
        self.coverage_fallbacks.clear();
        self.coverage_misses.clear();
        let active_db_ids = self
            .fonts
            .iter()
            .map(|font| font.db_id)
            .collect::<HashSet<_>>();
        // A registered caller face keeps its producer-seeded byte owner while
        // its exact Binary source is current, even when this layout left it unused.
        let caller_ids = self
            .caller_aliases
            .values()
            .chain(self.caller_families.values())
            .flatten()
            .copied()
            .collect::<HashSet<_>>();
        let db = &self.db;
        self.memory_face_data.retain(|db_id, owner| {
            active_db_ids.contains(db_id)
                || (caller_ids.contains(db_id) && binary_source_owns_bytes(db, *db_id, owner))
        });

        let memo = self
            .shaping_memo
            .get_mut()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        memo.discard_lookup_index();
        memo.entries
            .retain(|(key, _, _, _)| current.contains(&key.font_id));
        memo.bytes = memo.entries.iter().map(|(_, _, bytes, _)| bytes).sum();
    }

    /// Resolve a font for `text`, falling back on glyph coverage.
    ///
    /// `resolve_font` picks by family name alone. That is enough for Latin
    /// text, but a run asking for a Chinese family on a machine without it
    /// falls down the name chain and lands on a Latin font, which has no CJK
    /// glyphs, so every character renders as a missing-glyph box. Name
    /// matching cannot detect that, because the font it chose exists and is
    /// perfectly valid, it simply cannot draw this text.
    ///
    /// So the resolved font is checked against the text, and when a character
    /// is missing another font that can draw it is looked for.
    ///
    /// This is per run rather than per character: the font that covers the
    /// first missing character is used for the whole run. Text that mixes
    /// scripts inside one run is therefore still imperfect, but it is a large
    /// improvement on drawing boxes.
    pub fn resolve_font_for_text(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Result<FontId> {
        let primary = self.resolve_font(family, bold, italic)?;

        let Some(idx) = self.index_of(primary) else {
            return Ok(primary);
        };
        let missing = self.uncovered(idx, text);
        if missing.is_empty() {
            return Ok(primary);
        }

        // In system-fonts mode, styled faces (such as Times New Roman Italic or
        // Bold Italic on macOS, or weight/style-suffixed requests like
        // "Times New Roman Italic") may omit scripts that the same family's
        // upright Bold or Regular face covers natively. Use the effective
        // resolved bold/italic flags and stripped base family for upright retry
        // and glyph-coverage fallback.
        let eff_bold = self.fonts[idx].bold;
        let eff_italic = self.fonts[idx].italic;
        if self.system_fonts_loaded && (eff_bold || eff_italic) {
            let primary_face = (self.fonts[idx].db_id, self.fonts[idx].face_index);
            // Retry the stripped base family only when the primary face itself
            // was resolved via weight/style suffix stripping; exact installed
            // families like "Calibri Light" retry only their own family name.
            let stripped_base = if self.fonts[idx].suffix_stripped {
                family.and_then(|name| {
                    let codepage_base = strip_legacy_codepage_suffix(name).unwrap_or(name);
                    strip_any_weight_style_suffix(codepage_base).map(|(base, _, _)| base.to_owned())
                })
            } else {
                None
            };
            let retry_family = stripped_base.as_deref().or(family);
            let probes: &[(bool, bool)] = match (eff_bold, eff_italic) {
                (true, true) => &[(true, false), (false, false)],
                (false, true) | (true, false) => &[(false, false)],
                (false, false) => &[],
            };
            for &(try_bold, try_italic) in probes {
                if let Ok(cand_id) =
                    self.resolve_font_inner(retry_family, try_bold, try_italic, false, true)
                    && let Some(cand_idx) = self.index_of(cand_id)
                    && (self.fonts[cand_idx].db_id, self.fonts[cand_idx].face_index) != primary_face
                    && missing.iter().all(|&ch| self.covers(cand_idx, ch))
                {
                    self.record_layout_font(cand_id);
                    return Ok(cand_id);
                }
            }
        }

        let prefer_sans = family.is_some_and(is_sans_serif_family_name);
        match self.font_covering(&missing, eff_bold, eff_italic, prefer_sans) {
            // Nothing installed can draw it. Keep the original font so the
            // text still occupies the right space.
            None => Ok(primary),
            Some(id) => Ok(id),
        }
    }

    /// Resolve the base font for a run that will split mixed-coverage text
    /// per span: keep the primary face whenever it covers at least one
    /// non-ignorable character in `text`, falling back at the run level only
    /// when every non-ignorable character is uncovered.
    pub fn resolve_font_for_run_base(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Result<FontId> {
        let primary = self.resolve_font(family, bold, italic)?;
        let Some(idx) = self.index_of(primary) else {
            return Ok(primary);
        };
        if self.covers_any_non_ignorable(idx, text) || self.uncovered(idx, text).is_empty() {
            return Ok(primary);
        }
        self.resolve_font_for_text(family, bold, italic, text)
    }

    /// Partition `text` into maximal contiguous byte ranges where characters
    /// covered by the primary face keep the primary font and only uncovered
    /// runs of glyphs fall back to a covering face.
    pub fn split_run_by_font_coverage(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Result<Vec<(FontId, std::ops::Range<usize>)>> {
        self.split_run_by_font_coverage_with_east_asia(family, None, bold, italic, text)
    }

    /// Partition `text` like `split_run_by_font_coverage`, routing uncovered
    /// East Asian slices through `east_asia_family` (from `w:eastAsia` /
    /// `w:eastAsiaTheme`) before falling back to generic coverage faces.
    pub fn split_run_by_font_coverage_with_east_asia(
        &mut self,
        family: Option<&str>,
        east_asia_family: Option<&str>,
        bold: bool,
        italic: bool,
        text: &str,
    ) -> Result<Vec<(FontId, std::ops::Range<usize>)>> {
        let primary = self.resolve_font(family, bold, italic)?;
        if text.is_empty() {
            return Ok(vec![(primary, 0..0)]);
        }
        let Some(idx) = self.index_of(primary) else {
            return Ok(vec![(primary, 0..text.len())]);
        };
        if self.uncovered(idx, text).is_empty() {
            return Ok(vec![(primary, 0..text.len())]);
        }

        let ea_override = east_asia_family
            .map(str::trim)
            .filter(|ea| !ea.is_empty() && family.is_none_or(|f| !f.eq_ignore_ascii_case(ea)));

        let ascii_coverage = self.fonts[idx].ascii_coverage;
        let font_data = Arc::clone(&self.fonts[idx].data);
        let face_index = self.fonts[idx].face_index;
        let face = if text.is_ascii() {
            None
        } else {
            ttf_parser::Face::parse(&font_data, face_index).ok()
        };
        let char_covered = |ch: char| -> bool {
            char_covered_with_nbh_fallback(ascii_coverage, face.as_ref(), ch)
        };

        // Keep RTL runs unified when the primary face only covers neutral
        // punctuation, digits or whitespace (no alphabetic letters), provided
        // the covering fallback face actually covers the entire run. This keeps
        // Arabic and Persian runs from shattering around spaces or parentheses
        // without introducing .notdef glyphs for uncovered punctuation.
        let has_rtl = text.chars().any(is_rtl_script_char);
        if has_rtl
            && !text
                .chars()
                .any(|ch| ch.is_alphabetic() && char_covered(ch))
        {
            let fallback = self.resolve_font_for_text(family, bold, italic, text)?;
            if self
                .index_of(fallback)
                .is_some_and(|fb_idx| self.uncovered(fb_idx, text).is_empty())
            {
                return Ok(vec![(fallback, 0..text.len())]);
            }
        }

        let mut spans: Vec<(bool, std::ops::Range<usize>)> = Vec::new();
        let mut any_covered = false;
        let mut span_start = 0usize;
        let mut current_covered: Option<bool> = None;
        let mut pending_ignorable_start: Option<usize> = None;
        for (byte_idx, ch) in text.char_indices() {
            if is_ignorable_for_coverage(ch) {
                if pending_ignorable_start.is_none() {
                    pending_ignorable_start = Some(byte_idx);
                }
                continue;
            }
            let covered = char_covered(ch);
            any_covered |= covered;
            match current_covered {
                None => {
                    if !covered
                        && byte_idx > 0
                        && text[..byte_idx]
                            .chars()
                            .all(|c| c.is_whitespace() && char_covered(c))
                    {
                        // Leading covered whitespace before an uncovered glyph stays on primary.
                        spans.push((true, 0..byte_idx));
                        any_covered = true;
                        span_start = byte_idx;
                    }
                    current_covered = Some(covered);
                }
                Some(prev) if prev != covered => {
                    let cut = if !prev && covered {
                        // Whitespace between an uncovered glyph and following covered text
                        // attaches to the covered primary span when primary covers it.
                        match pending_ignorable_start {
                            Some(ign_start)
                                if text[ign_start..byte_idx]
                                    .chars()
                                    .all(|c| c.is_whitespace() && char_covered(c)) =>
                            {
                                ign_start
                            }
                            _ => byte_idx,
                        }
                    } else {
                        byte_idx
                    };
                    if cut > span_start {
                        spans.push((prev, span_start..cut));
                    }
                    span_start = cut;
                    current_covered = Some(covered);
                }
                Some(_) => {}
            }
            pending_ignorable_start = None;
        }
        let Some(last_covered) = current_covered else {
            return Ok(vec![(primary, 0..text.len())]);
        };
        spans.push((last_covered, span_start..text.len()));

        if !any_covered {
            let mut resolved = Vec::new();
            self.resolve_uncovered_span_with_east_asia(
                family,
                ea_override,
                bold,
                italic,
                text,
                0,
                &mut resolved,
            )?;
            return Ok(resolved);
        }

        let mut resolved: Vec<(FontId, std::ops::Range<usize>)> = Vec::with_capacity(spans.len());
        for (covered, range) in spans {
            if covered {
                if let Some((prev_fid, prev_range)) = resolved.last_mut()
                    && *prev_fid == primary
                {
                    prev_range.end = range.end;
                } else {
                    resolved.push((primary, range));
                }
            } else {
                let slice = &text[range.clone()];
                self.resolve_uncovered_span_with_east_asia(
                    family,
                    ea_override,
                    bold,
                    italic,
                    slice,
                    range.start,
                    &mut resolved,
                )?;
            }
        }
        Ok(resolved)
    }

    #[allow(clippy::too_many_arguments)]
    fn resolve_uncovered_span_with_east_asia(
        &mut self,
        family: Option<&str>,
        ea_override: Option<&str>,
        bold: bool,
        italic: bool,
        slice: &str,
        base_offset: usize,
        out: &mut Vec<(FontId, std::ops::Range<usize>)>,
    ) -> Result<()> {
        let push_span = |out: &mut Vec<(FontId, std::ops::Range<usize>)>,
                         fid: FontId,
                         range: std::ops::Range<usize>| {
            if let Some((prev_fid, prev_range)) = out.last_mut()
                && *prev_fid == fid
            {
                prev_range.end = range.end;
            } else {
                out.push((fid, range));
            }
        };

        if let Some(ea) = ea_override
            && slice.chars().any(is_cjk_char)
            && let Ok(ea_id) = self.resolve_font_inner(Some(ea), bold, italic, false, false)
            && let Some(ea_idx) = self.index_of(ea_id)
        {
            let covers_cjk = slice
                .chars()
                .any(|ch| is_cjk_char(ch) && self.covers(ea_idx, ch));
            if covers_cjk {
                if self.uncovered(ea_idx, slice).is_empty() {
                    self.record_layout_font(ea_id);
                    push_span(out, ea_id, base_offset..base_offset + slice.len());
                    return Ok(());
                }
                // `ea_id` covers some (including CJK) but not all characters in
                // `slice` (e.g. `"世界✓"`). Sub-partition by `ea_idx` coverage so
                // CJK glyphs stay on `ea_id` while uncovered symbols fall back
                // through `family` without clobbering the CJK glyphs.
                let mut sub_spans: Vec<(bool, std::ops::Range<usize>)> = Vec::new();
                let mut span_start = 0usize;
                let mut current_covered: Option<bool> = None;
                let mut pending_ignorable_start: Option<usize> = None;
                for (byte_idx, ch) in slice.char_indices() {
                    if is_ignorable_for_coverage(ch) {
                        if pending_ignorable_start.is_none() {
                            pending_ignorable_start = Some(byte_idx);
                        }
                        continue;
                    }
                    let covered = self.covers(ea_idx, ch);
                    match current_covered {
                        None => current_covered = Some(covered),
                        Some(prev) if prev != covered => {
                            let cut = if let Some(ign_start) = pending_ignorable_start {
                                match (prev, covered) {
                                    (false, true)
                                        if slice[ign_start..byte_idx]
                                            .chars()
                                            .all(|c| self.covers(ea_idx, c)) =>
                                    {
                                        ign_start
                                    }
                                    _ => byte_idx,
                                }
                            } else {
                                byte_idx
                            };
                            if cut > span_start {
                                sub_spans.push((prev, span_start..cut));
                            }
                            span_start = cut;
                            current_covered = Some(covered);
                        }
                        Some(_) => {}
                    }
                    pending_ignorable_start = None;
                }
                if let Some(last_covered) = current_covered {
                    sub_spans.push((last_covered, span_start..slice.len()));
                }
                for (ea_covered, sub_range) in sub_spans {
                    let abs_range = (base_offset + sub_range.start)..(base_offset + sub_range.end);
                    if ea_covered {
                        self.record_layout_font(ea_id);
                        push_span(out, ea_id, abs_range);
                    } else {
                        let fid =
                            self.resolve_font_for_text(family, bold, italic, &slice[sub_range])?;
                        push_span(out, fid, abs_range);
                    }
                }
                return Ok(());
            }
        }

        let fid = self.resolve_font_for_text(family, bold, italic, slice)?;
        push_span(out, fid, base_offset..base_offset + slice.len());
        Ok(())
    }

    fn covers_any_non_ignorable(&self, idx: usize, text: &str) -> bool {
        let font = &self.fonts[idx];
        if text.is_ascii() {
            return text.bytes().any(|b| {
                let ch = b as char;
                !is_ignorable_for_coverage(ch) && ((font.ascii_coverage >> b) & 1) != 0
            });
        }
        let face = ttf_parser::Face::parse(&font.data, font.face_index).ok();
        text.chars().any(|ch| {
            !is_ignorable_for_coverage(ch)
                && char_covered_with_nbh_fallback(font.ascii_coverage, face.as_ref(), ch)
        })
    }

    /// Current layout's owned approximation facts, never loaded-font history.
    #[doc(hidden)]
    pub fn current_font_diagnostics(&self) -> &[Diagnostic] {
        &self.layout_font_diagnostics
    }

    /// Word-only substitution facts for the current layout.
    ///
    /// Each fact names the requested family, the selected physical family and
    /// the tier that supplied it. They are kept out of
    /// [`Self::current_font_diagnostics`] because PowerPoint reads that list.
    #[doc(hidden)]
    pub fn word_substitution_diagnostics(&self) -> Vec<Diagnostic> {
        self.word_substitution_diagnostics.clone()
    }

    fn note_substitution(&mut self, requested: Option<&str>, selected: FontId) {
        let Some(requested) = requested else {
            return;
        };
        let Some(index) = self.index_of(selected) else {
            return;
        };
        let Some(db_id) = self.fonts.get(index).map(|font| font.db_id) else {
            return;
        };
        let requested_key = requested.to_lowercase();
        let selected_family = self
            .explicit_alias_map
            .get(&requested_key)
            .map_or(requested, String::as_str);
        let selected_key = selected_family.to_lowercase();
        if self
            .caller_aliases
            .get(&selected_key)
            .into_iter()
            .chain(self.embedded_aliases.get(&selected_key))
            .any(|ids| ids.contains(&db_id))
        {
            return;
        }
        let (physical, tier) = {
            let Some(face) = self.db.face(db_id) else {
                return;
            };
            let Some((physical, _)) = face.families.first() else {
                return;
            };
            let physical = physical.clone();
            if physical.eq_ignore_ascii_case(selected_family) {
                return;
            }
            #[cfg(all(target_os = "macos", feature = "system-fonts"))]
            if physical == "Arial"
                && WORD_ARIAL_FAMILY_ALIASES.contains(&selected_family)
                && face
                    .families
                    .iter()
                    .any(|(name, _)| name == selected_family)
            {
                return;
            }
            let tier = if self
                .caller_families
                .values()
                .any(|ids| ids.contains(&db_id))
                || self.caller_aliases.values().any(|ids| ids.contains(&db_id))
            {
                "caller"
            } else if self
                .embedded_aliases
                .values()
                .any(|ids| ids.contains(&db_id))
            {
                "embedded"
            } else {
                match &face.source {
                    fontdb::Source::Binary(_) => "bundled",
                    // Host font discovery only exists with the feature on, so
                    // every remaining source is a system face there.
                    #[cfg(feature = "system-fonts")]
                    _ => "system",
                }
            };
            (physical, tier)
        };
        let message =
            format!("Font '{requested}' substituted: selected '{physical}' from the {tier} tier");
        if self
            .word_substitution_diagnostics
            .iter()
            .any(|diagnostic| diagnostic.message == message)
        {
            return;
        }
        self.word_substitution_diagnostics
            .push(Diagnostic { message });
    }

    // Selection aliases name requests, not the physical family of a face.
    // Authenticate the selected collection face from its original source bytes.
    fn physical_requested_family_matches(&self, index: usize, requested: &str) -> bool {
        let Some(font) = self.fonts.get(index) else {
            return false;
        };
        let Ok(face) = ttf_parser::Face::parse(&font.data, font.face_index) else {
            return false;
        };
        Self::face_names_family(&face, requested)
    }

    fn face_names_family(face: &ttf_parser::Face<'_>, requested: &str) -> bool {
        face.names().into_iter().any(|name| {
            matches!(
                name.name_id,
                ttf_parser::name_id::FAMILY
                    | ttf_parser::name_id::TYPOGRAPHIC_FAMILY
                    | ttf_parser::name_id::WWS_FAMILY
            ) && name
                .to_string()
                .is_some_and(|family| family.eq_ignore_ascii_case(requested))
        })
    }

    fn record_font_approximation(&mut self, id: FontId, requested: Option<&str>) {
        self.note_substitution(requested, id);
        let Some(requested) = requested else {
            return;
        };
        let requested = if requested.eq_ignore_ascii_case("Aptos") {
            "Aptos"
        } else if requested.eq_ignore_ascii_case("Aptos Display") {
            "Aptos Display"
        } else {
            return;
        };
        let Some(index) = self.index_of(id) else {
            return;
        };
        if self.physical_requested_family_matches(index, requested) {
            return;
        }
        let prefix = format!("Font '{requested}' is approximate: ");
        if self
            .layout_font_diagnostics
            .iter()
            .any(|diagnostic| diagnostic.message.starts_with(&prefix))
        {
            return;
        }
        self.layout_font_diagnostics.push(Diagnostic {
            message: format!(
                "{prefix}selected '{}' for contributing text",
                self.fonts[index].family
            ),
        });
    }

    /// Select an explicit symbol or bullet without changing its source owner.
    /// Genuine original-code coverage wins over the bounded semantic substitute.
    pub fn resolve_symbol_text(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        original: &str,
        ppt_bullet_compatibility: bool,
    ) -> Result<(String, FontId)> {
        self.resolve_symbol_text_impl(
            family,
            bold,
            italic,
            original,
            ppt_bullet_compatibility,
            false,
        )
    }

    /// Word's symbol resolution. The Wingdings 2 table is Word-only because
    /// PowerPoint has its own F0B7 path and no Issue 433 acceptance.
    #[doc(hidden)]
    pub fn resolve_word_symbol_text(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        original: &str,
        ppt_bullet_compatibility: bool,
    ) -> Result<(String, FontId)> {
        self.resolve_symbol_text_impl(
            family,
            bold,
            italic,
            original,
            ppt_bullet_compatibility,
            true,
        )
    }

    fn resolve_symbol_text_impl(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        original: &str,
        ppt_bullet_compatibility: bool,
        word: bool,
    ) -> Result<(String, FontId)> {
        let primary = self.resolve_font(family, bold, italic)?;
        if self.has_original_symbol_coverage(primary, family, original) {
            return Ok((original.to_owned(), primary));
        }
        let displayed: String = original
            .chars()
            .map(|character| {
                let code = character as u32;
                let code = if (0xf000..=0xf0ff).contains(&code) {
                    code - 0xf000
                } else {
                    code
                };
                let mapped = if family.is_some_and(|name| name.eq_ignore_ascii_case("Wingdings")) {
                    match code {
                        0xa7 => Some('\u{25aa}'),
                        0xd8 => Some('\u{27a2}'),
                        0xfc => Some('\u{2713}'),
                        0x76 => Some('\u{2756}'),
                        0x71 => Some('\u{2751}'),
                        0x6e => Some('\u{25a0}'),
                        0xfe => Some('\u{2611}'),
                        0xb7 if ppt_bullet_compatibility && character == '\u{f0b7}' => {
                            Some('\u{2022}')
                        }
                        _ => None,
                    }
                } else if word
                    && family.is_some_and(|name| name.eq_ignore_ascii_case("Wingdings 2"))
                {
                    // Wingdings 2 bullets and check boxes. The Unicode 7.0
                    // mapping of each code, or the nearest shape the bundled
                    // fonts draw where they lack that mapping's character.
                    match code {
                        0x4f => Some('\u{2717}'),
                        0x50 => Some('\u{2713}'),
                        0x52 => Some('\u{2611}'),
                        0x54 => Some('\u{2612}'),
                        0x96 | 0x98 => Some('\u{25cf}'),
                        0x97 => Some('\u{2022}'),
                        0x99..=0x9c => Some('\u{25cb}'),
                        0x9f | 0xa0 => Some('\u{25aa}'),
                        0xa1 | 0xa2 => Some('\u{25a0}'),
                        0xa3 => Some('\u{25a1}'),
                        0xad => Some('\u{25c6}'),
                        0xae => Some('\u{2b25}'),
                        0xb7 => Some('\u{2b27}'),
                        _ => None,
                    }
                } else if family.is_some_and(|name| name.eq_ignore_ascii_case("Symbol"))
                    && code == 0xb7
                {
                    Some('\u{2022}')
                } else {
                    None
                };
                mapped.unwrap_or(character)
            })
            .collect();
        let selected = self.resolve_font_for_text(family, bold, italic, &displayed)?;
        Ok((displayed, selected))
    }

    /// Whether the selected physical requested face covers the original symbol codes.
    /// Caller labels alone cannot establish this coverage or symbol meaning.
    pub fn has_original_symbol_coverage(
        &self,
        selected: FontId,
        family: Option<&str>,
        original: &str,
    ) -> bool {
        self.index_of(selected).is_some_and(|index| {
            family.is_some_and(|name| self.physical_requested_family_matches(index, name))
                && self.uncovered(index, original).is_empty()
        })
    }

    /// Owned unknown semantic mappings for accepted original symbol text.
    /// This query neither records font history nor claims glyphs are missing.
    pub fn unknown_symbol_diagnostics(
        &self,
        selected: FontId,
        requested: Option<&str>,
        original: &str,
        displayed: &str,
    ) -> Vec<String> {
        self.unknown_symbol_diagnostics_impl(selected, requested, original, displayed, false)
    }

    /// Word's unknown-symbol facts. Includes the bounded Wingdings 2 family.
    #[doc(hidden)]
    pub fn unknown_word_symbol_diagnostics(
        &self,
        selected: FontId,
        requested: Option<&str>,
        original: &str,
        displayed: &str,
    ) -> Vec<String> {
        self.unknown_symbol_diagnostics_impl(selected, requested, original, displayed, true)
    }

    fn unknown_symbol_diagnostics_impl(
        &self,
        selected: FontId,
        requested: Option<&str>,
        original: &str,
        displayed: &str,
        word: bool,
    ) -> Vec<String> {
        if self.index_of(selected).is_none() {
            return Vec::new();
        }
        let family = match requested {
            Some(name) if name.eq_ignore_ascii_case("Wingdings") => "Wingdings",
            Some(name) if word && name.eq_ignore_ascii_case("Wingdings 2") => "Wingdings 2",
            Some(name) if name.eq_ignore_ascii_case("Symbol") => "Symbol",
            _ => return Vec::new(),
        };
        let mut result = Vec::new();
        for (source, displayed) in original.chars().zip(displayed.chars()) {
            let code = source as u32;
            if source != displayed
                || source.is_whitespace()
                || source.is_control()
                || !(code <= 0xff || (0xf000..=0xf0ff).contains(&code))
            {
                continue;
            }
            let mut utf8 = [0; 4];
            if self.has_original_symbol_coverage(
                selected,
                Some(family),
                source.encode_utf8(&mut utf8),
            ) {
                continue;
            }
            let message = format!("Unknown {family} symbol U+{code:04X}: original code retained");
            if !result.contains(&message) {
                result.push(message);
            }
        }
        // One canonical family and at most 512 original low-byte/PUA scalars.
        result
    }

    /// The characters in `text` that the font at `idx` cannot draw.
    ///
    /// Whitespace, control characters, and default-ignorable zero-width format
    /// characters (such as U+FEFF BOM or U+200B ZWSP) are skipped: a font
    /// without a glyph for an invisible format scalar must not switch a run to
    /// a symbol fallback face.
    fn uncovered(&self, idx: usize, text: &str) -> Vec<char> {
        let font = &self.fonts[idx];
        if text.is_ascii() {
            let mut missing = Vec::new();
            let mut seen_mask = 0u128;
            for &byte in text.as_bytes() {
                let ch = byte as char;
                if is_ignorable_for_coverage(ch) {
                    continue;
                }
                let bit = 1u128 << byte;
                if (font.ascii_coverage & bit) == 0 && (seen_mask & bit) == 0 {
                    seen_mask |= bit;
                    missing.push(ch);
                }
            }
            return missing;
        }
        let Ok(face) = ttf_parser::Face::parse(&font.data, font.face_index) else {
            return Vec::new();
        };
        let mut seen = HashSet::new();
        text.chars()
            .filter(|&ch| !is_ignorable_for_coverage(ch))
            .filter(|&ch| !char_covered_with_nbh_fallback(font.ascii_coverage, Some(&face), ch))
            .filter(|&ch| seen.insert(ch))
            .collect()
    }

    /// Whether the font at `idx` has a glyph for `ch`.
    fn covers(&self, idx: usize, ch: char) -> bool {
        let font = &self.fonts[idx];
        if ch.is_ascii() {
            return ((font.ascii_coverage >> (ch as u32)) & 1) != 0;
        }
        let face = ttf_parser::Face::parse(&font.data, font.face_index).ok();
        char_covered_with_nbh_fallback(font.ascii_coverage, face.as_ref(), ch)
    }

    /// Find a font that can draw `missing`.
    ///
    /// A font covering every missing character wins. Failing that the one
    /// covering the most is used, because a single run gets a single font and
    /// partial coverage still beats a row of boxes. Picking on the first
    /// missing character alone is not enough: a Japanese face may have the
    /// characters shared with Chinese and not the simplified-only ones, so it
    /// would look like a fix and still leave gaps.
    fn font_covering(
        &mut self,
        missing: &[char],
        bold: bool,
        italic: bool,
        prefer_sans: bool,
    ) -> Option<FontId> {
        if missing.iter().all(|ch| self.coverage_misses.contains(ch)) {
            return None;
        }

        let mut best: Option<(usize, usize)> = None; // (covered count, font index)
        let consider = |this: &Self, idx: usize, best: &mut Option<(usize, usize)>| -> bool {
            let covered = missing.iter().filter(|&&ch| this.covers(idx, ch)).count();
            if covered == 0 {
                return false;
            }
            if best.map(|(n, _)| covered > n).unwrap_or(true) {
                *best = Some((covered, idx));
            }
            covered == missing.len()
        };

        let has_cjk = missing.iter().any(|&ch| is_cjk_char(ch));

        // In system-fonts mode, try script- and family-appropriate installed
        // system/Office faces BEFORE consulting `coverage_fallbacks` or
        // `BROAD_COVERAGE_FAMILIES`, so an earlier rare-character fallback or
        // generic macOS CJK face does not hijack sans-serif or regional CJK runs.
        if self.system_fonts_loaded {
            let style_probes: &[(bool, bool)] = match (bold, italic) {
                (true, true) => &[(true, true), (true, false), (false, false)],
                (true, false) => &[(true, false), (false, false)],
                (false, true) => &[(false, true), (false, false)],
                (false, false) => &[(false, false)],
            };
            let priority_families: &[&str] = if !has_cjk {
                if prefer_sans {
                    SYSTEM_SANS_NON_CJK_COVERAGE_FAMILIES
                } else {
                    SYSTEM_NON_CJK_COVERAGE_FAMILIES
                }
            } else {
                let ea_lang = self
                    .east_asia_theme_lang
                    .as_deref()
                    .map(str::to_ascii_lowercase);
                let has_hangul = missing.iter().any(|&ch| is_hangul_char(ch));
                let has_kana = missing.iter().any(|&ch| is_kana_char(ch));
                if has_hangul {
                    &["Malgun Gothic", "Batang", "Gulim", "Apple SD Gothic Neo"]
                } else if has_kana {
                    &[
                        "MS Mincho",
                        "Yu Mincho",
                        "Yu Gothic",
                        "MS Gothic",
                        "Songti SC",
                        "Hiragino Sans",
                    ]
                } else if ea_lang.as_deref().is_some_and(|l| l.starts_with("ko")) {
                    &["Malgun Gothic", "Batang", "Gulim", "Apple SD Gothic Neo"]
                } else if ea_lang.as_deref().is_some_and(|l| l.starts_with("ja")) {
                    &[
                        "MS Mincho",
                        "Yu Mincho",
                        "Yu Gothic",
                        "MS Gothic",
                        "Songti SC",
                        "Hiragino Sans",
                    ]
                } else if ea_lang.as_deref().is_some_and(|l| {
                    l.starts_with("zh-tw")
                        || l.starts_with("zh-hk")
                        || l.starts_with("zh-mo")
                        || l.starts_with("zh-hant")
                }) {
                    &["Microsoft JhengHei", "PMingLiU", "Songti TC", "Heiti TC"]
                } else if ea_lang.as_deref().is_some_and(|l| l.starts_with("zh")) {
                    &["SimSun", "DengXian", "Microsoft YaHei", "Songti SC"]
                } else if prefer_sans {
                    &[
                        "Microsoft JhengHei",
                        "Yu Gothic",
                        "SimSun",
                        "MS Mincho",
                        "DengXian",
                        "Microsoft YaHei",
                    ]
                } else {
                    &["MS Mincho", "SimSun", "Microsoft JhengHei", "Yu Gothic"]
                }
            };
            for &name in priority_families {
                for &(try_bold, try_italic) in style_probes {
                    let query = fontdb::Query {
                        families: &[fontdb::Family::Name(name)],
                        weight: if try_bold {
                            fontdb::Weight::BOLD
                        } else {
                            fontdb::Weight::NORMAL
                        },
                        style: if try_italic {
                            fontdb::Style::Italic
                        } else {
                            fontdb::Style::Normal
                        },
                        stretch: fontdb::Stretch::Normal,
                    };
                    let has_family = self.caller_families.contains_key(name)
                        || self.caller_aliases.contains_key(&name.to_lowercase())
                        || self.db.query(&query).is_some();
                    if !has_family {
                        continue;
                    }
                    let Ok(id) =
                        self.resolve_font_inner(Some(name), try_bold, try_italic, false, false)
                    else {
                        continue;
                    };
                    let Some(idx) = self.index_of(id) else {
                        continue;
                    };
                    if consider(self, idx, &mut best) {
                        self.record_layout_font(id);
                        return Some(id);
                    }
                }
            }
        }

        // Fonts that already rescued an earlier run in the same script/style
        // bucket, which for a document in one script is almost always the
        // answer again.
        if let Some(known) = self
            .coverage_fallbacks
            .get(&(bold, italic, has_cjk, prefer_sans))
            .cloned()
        {
            for idx in known {
                if consider(self, idx, &mut best) {
                    let id = self.fonts[idx].id;
                    self.record_layout_font(id);
                    return Some(id);
                }
            }
        }

        // Families with broad coverage, then everything else the database
        // knows about. These are implementation candidates, so a document
        // alternate for one of their names does not participate.
        let candidates: Vec<String> = BROAD_COVERAGE_FAMILIES
            .iter()
            .map(|s| s.to_string())
            .chain(
                self.db
                    .faces()
                    .filter_map(|f| f.families.first().map(|(name, _)| name.clone())),
            )
            .collect();

        for name in candidates {
            let Ok(id) = self.resolve_font_inner(Some(&name), bold, italic, true, false) else {
                continue;
            };
            let Some(idx) = self.index_of(id) else {
                continue;
            };
            let complete = consider(self, idx, &mut best);
            if complete {
                self.remember_coverage_fallback(bold, italic, has_cjk, prefer_sans, idx);
                return Some(id);
            }
        }

        match best {
            Some((_, idx)) => {
                self.remember_coverage_fallback(bold, italic, has_cjk, prefer_sans, idx);
                let id = self.fonts[idx].id;
                self.record_layout_font(id);
                Some(id)
            }
            None => {
                self.remember_coverage_misses(missing);
                None
            }
        }
    }

    /// Index into `fonts` for a FontId.
    fn index_of(&self, id: FontId) -> Option<usize> {
        let direct = id.0 as usize;
        if self.fonts.get(direct).is_some_and(|f| f.id == id) {
            return Some(direct);
        }
        self.fonts.iter().position(|f| f.id == id)
    }

    /// Resolve a font by family name, bold, and italic flags.
    /// Returns a FontId. Uses fallback chain if the requested font is not found.
    pub fn resolve_font(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
    ) -> Result<FontId> {
        self.resolve_font_inner(family, bold, italic, true, true)
    }

    /// Resolve a font for metrics without claiming that it emitted glyphs.
    #[doc(hidden)]
    pub fn resolve_font_for_metrics(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
    ) -> Result<FontId> {
        self.resolve_font_inner(family, bold, italic, false, true)
    }

    fn resolve_font_inner(
        &mut self,
        family: Option<&str>,
        bold: bool,
        italic: bool,
        record_layout_use: bool,
        allow_document_alternates: bool,
    ) -> Result<FontId> {
        let family_name = family.unwrap_or("Arial");
        // Only a name that actually has a document alternate needs a
        // separate identity from an internal glyph coverage lookup.
        let alternate_key = (allow_document_alternates
            && family.is_some()
            && !self.document_font_alternates.is_empty())
        .then(|| family_name.trim().to_lowercase());
        let alternate = alternate_key
            .as_ref()
            .and_then(|key| self.document_font_alternates.get(key))
            .filter(|alt| {
                let req = family_name.trim();
                let is_protected_sans = |name: &str| {
                    name.eq_ignore_ascii_case("roboto")
                        || name.eq_ignore_ascii_case("fs jack")
                        || name.eq_ignore_ascii_case("segoe ui")
                        || name.eq_ignore_ascii_case("segoe ui black")
                        || name.eq_ignore_ascii_case("segoe ui light")
                        || name.eq_ignore_ascii_case("segoe ui semilight")
                        || name.eq_ignore_ascii_case("segoe ui semibold")
                        || name.eq_ignore_ascii_case("aptos")
                        || name.eq_ignore_ascii_case("aptos display")
                        || name.eq_ignore_ascii_case("aptos narrow")
                        || name.eq_ignore_ascii_case("open sans")
                        || name.eq_ignore_ascii_case("lato")
                        || name.eq_ignore_ascii_case("montserrat")
                        || name.eq_ignore_ascii_case("inter")
                        || name.eq_ignore_ascii_case("poppins")
                        || name.eq_ignore_ascii_case("ubuntu")
                        || name.eq_ignore_ascii_case("source sans pro")
                        || name.eq_ignore_ascii_case("source sans 3")
                        || name.eq_ignore_ascii_case("noto sans")
                        || name.eq_ignore_ascii_case("dm sans")
                };
                let stripped_req = strip_any_weight_style_suffix(req).map(|(base, _, _)| base);
                let skip_tnr =
                    is_protected_sans(req) || stripped_req.is_some_and(is_protected_sans);
                !(skip_tnr && alt.trim().eq_ignore_ascii_case("times new roman"))
            });
        let key = FontKey {
            family: family.map(str::to_owned),
            bold,
            italic,
            document_alternates: alternate.is_some(),
        };

        if let Some(idx) = self.cache.get(&key).copied() {
            let id = self.fonts[idx].id;
            if record_layout_use {
                self.record_layout_font(id);
            }
            return Ok(id);
        }

        let requested_key = alternate_key.unwrap_or_else(|| family_name.to_lowercase());
        let style = if italic {
            fontdb::Style::Italic
        } else {
            fontdb::Style::Normal
        };
        let weight = if bold {
            fontdb::Weight::BOLD
        } else {
            fontdb::Weight::NORMAL
        };

        let caller_candidate = |name: &str, key: &str, w: fontdb::Weight, s: fontdb::Style| {
            let exact = self.caller_families.get(name);
            let aliases = self.caller_aliases.get(key);
            match (exact, aliases) {
                (Some(exact), Some(aliases)) => {
                    // CSS compares both buckets together. Equal ranks retain
                    // constructor-first ties, then the latest additional face.
                    let (mut constructor, mut additional): (Vec<_>, Vec<_>) = self
                        .db
                        .faces()
                        .filter(|face| exact.contains(&face.id) || aliases.contains(&face.id))
                        .map(|face| face.id)
                        .partition(|id| self.base_db.face(*id).is_some());
                    constructor.reverse();
                    additional.extend(constructor);
                    best_caller_face(&self.db, &additional, w, s)
                }
                (Some(ids), None) | (None, Some(ids)) => best_caller_face(&self.db, ids, w, s),
                (None, None) => None,
            }
        };
        let query_family = |family: &str, w: fontdb::Weight, s: fontdb::Style| {
            if let Some(ids) = self.caller_families.get(family)
                && let Some(id) = best_caller_face(&self.db, ids, w, s)
            {
                return Some(id);
            }
            if let Some(ids) = self.embedded_aliases.get(&family.to_lowercase())
                && let Some(id) = best_caller_face(&self.db, ids, w, s)
            {
                return Some(id);
            }
            let query = fontdb::Query {
                families: &[fontdb::Family::Name(family)],
                weight: w,
                style: s,
                stretch: fontdb::Stretch::Normal,
            };
            self.db.query(&query)
        };

        let mut eff_weight = weight;
        let mut eff_style = style;

        let is_cff_only_system_mincho = |id: fontdb::ID, name: &str, name_key: &str| {
            let caller_or_embedded = self
                .caller_families
                .get(name)
                .is_some_and(|ids| ids.contains(&id))
                || self
                    .caller_aliases
                    .get(name_key)
                    .is_some_and(|ids| ids.contains(&id))
                || self
                    .embedded_aliases
                    .get(name_key)
                    .is_some_and(|ids| ids.contains(&id));
            self.system_fonts_loaded
                && !caller_or_embedded
                && matches!(
                    name_key,
                    "hiraminpron-w3"
                        | "hiraminpron-w6"
                        | "hiragino mincho pron"
                        | "hiragino mincho pron w3"
                        | "hiragino mincho pron w6"
                        | "ヒラギノ明朝 pron"
                        | "ヒラギノ明朝 pron w3"
                        | "ヒラギノ明朝 pron w6"
                        | "mincho"
                )
                && self
                    .db
                    .with_face_data(id, |data, index| {
                        ttf_parser::Face::parse(data, index).is_ok_and(|face| {
                            face.tables().glyf.is_none()
                                && (face.tables().cff.is_some() || face.tables().cff2.is_some())
                        })
                    })
                    .unwrap_or(false)
        };

        let mut found_id = if self.explicit_alias_map.contains_key(&requested_key) {
            query_family(family_name, eff_weight, eff_style)
        } else {
            caller_candidate(family_name, &requested_key, eff_weight, eff_style)
                .or_else(|| query_family(family_name, eff_weight, eff_style))
        };
        if let Some(id) = found_id
            && is_cff_only_system_mincho(id, family_name, &requested_key)
        {
            found_id = None;
        }
        let mut own_face = family.is_some() && found_id.is_some();
        if found_id.is_none()
            && let Some(alias) = self.explicit_alias_map.get(&requested_key)
        {
            found_id = query_family(alias, eff_weight, eff_style);
        }
        if found_id.is_none()
            && let Some(ids) = self.caller_aliases.get(&requested_key)
        {
            found_id = best_caller_face(&self.db, ids, eff_weight, eff_style);
            own_face = family.is_some() && found_id.is_some();
        }

        let lookup_base = |base: &str, w: fontdb::Weight, s: fontdb::Style| {
            let base_key = base.to_lowercase();
            let mut id = if self.explicit_alias_map.contains_key(&base_key) {
                query_family(base, w, s)
            } else {
                caller_candidate(base, &base_key, w, s).or_else(|| query_family(base, w, s))
            };
            if let Some(found) = id
                && is_cff_only_system_mincho(found, base, &base_key)
            {
                id = None;
            }
            if id.is_none()
                && let Some(alias) = self.explicit_alias_map.get(&base_key)
            {
                id = query_family(alias, w, s);
            }
            if id.is_none()
                && let Some(ids) = self.caller_aliases.get(&base_key)
            {
                id = best_caller_face(&self.db, ids, w, s);
            }
            id
        };

        // Strip legacy Windows codepage suffixes (such as "Times New Roman CYR"
        // or "Arial (W1)") before consulting fontTable alternates or generic
        // fallbacks, honoring explicit-alias and caller precedence.
        let stripped_base = strip_legacy_codepage_suffix(family_name);
        if found_id.is_none()
            && let Some(base) = stripped_base
        {
            found_id = lookup_base(base, eff_weight, eff_style);
        }

        // Strip trailing weight/style tokens (such as "Arial Bold",
        // "Times New Roman Bold Italic", or single-comma PostScript forms such
        // as "Arial,Bold" / "TimesNewRoman,Bold") BEFORE
        // `document_font_alternates` so an `<w:altName w:val="Arial"/>` cannot
        // intercept and strip bold weight. Multi-entry CSS lists stay untouched.
        let weight_stripped = if found_id.is_none() {
            strip_any_weight_style_suffix(stripped_base.unwrap_or(family_name))
        } else {
            None
        };
        if let Some((base, suffix_weight, suffix_style)) = weight_stripped {
            if eff_weight == fontdb::Weight::NORMAL
                && let Some(sw) = suffix_weight
            {
                eff_weight = sw;
            }
            if eff_style == fontdb::Style::Normal
                && let Some(ss) = suffix_style
            {
                eff_style = ss;
            }
            found_id = lookup_base(base, eff_weight, eff_style);
        }
        // Any face matched above came from the requested family itself (exact
        // or suffix-stripped), an embedded font part, a caller-supplied face,
        // or an explicit caller alias rather than implicit font substitution.
        let matched_direct_or_caller = found_id.is_some();

        // Consult fontTable.xml `<w:altName>` after exact and non-comma
        // suffix-stripped lookups (and BEFORE CSS comma-list parsing) so Word's
        // explicit `<w:altName>` on comma-listed names (e.g.
        // `"Times New Roman", Times, serif` -> `Cambria`) matches Word while
        // promoted weight/style from non-comma suffixes still carries into any
        // alternate match.
        if found_id.is_none()
            && let Some(alternate) = alternate
        {
            found_id = query_family(alternate, eff_weight, eff_style);
            if let Some(id) = found_id
                && is_cff_only_system_mincho(id, alternate, &alternate.to_lowercase())
            {
                found_id = map_font_name(alternate)
                    .iter()
                    .find_map(|&candidate| query_family(candidate, eff_weight, eff_style));
            }
        }

        let mut css_suffix_stripped = false;
        let is_quoted_css_stack = family_name.trim_start().starts_with(['"', '\'']);
        if found_id.is_none()
            && weight_stripped.is_none()
            && family_name.contains(',')
            && !(self.system_fonts_loaded && is_quoted_css_stack)
        {
            let (css_candidates, css_generic) = parse_css_font_family_list(family_name);
            for candidate in &css_candidates {
                let mut w = eff_weight;
                let mut s = eff_style;
                let mut cand_suffix_stripped = false;
                let mut id = lookup_base(candidate, w, s);
                let cand_stripped = strip_legacy_codepage_suffix(candidate);
                if id.is_none()
                    && let Some(base) = cand_stripped
                {
                    id = lookup_base(base, w, s);
                }
                let cand_codepage_base = cand_stripped.unwrap_or(candidate);
                let mut cand_lookup_base = cand_codepage_base;
                if id.is_none()
                    && let Some((base, sw, ss)) = strip_weight_style_suffix(cand_codepage_base)
                {
                    if w == fontdb::Weight::NORMAL
                        && let Some(sw) = sw
                    {
                        w = sw;
                    }
                    if s == fontdb::Style::Normal
                        && let Some(ss) = ss
                    {
                        s = ss;
                    }
                    cand_lookup_base = base;
                    cand_suffix_stripped = true;
                    id = lookup_base(base, w, s);
                }
                if id.is_none() {
                    for mapped in map_font_name(cand_lookup_base) {
                        if let Some(mapped_id) =
                            caller_candidate(mapped, &mapped.to_lowercase(), w, s)
                                .or_else(|| query_family(mapped, w, s))
                        {
                            id = Some(mapped_id);
                            break;
                        }
                    }
                }
                if let Some(matched) = id {
                    eff_weight = w;
                    eff_style = s;
                    css_suffix_stripped = cand_suffix_stripped;
                    found_id = Some(matched);
                    break;
                }
            }
            if found_id.is_none()
                && let Some(generic) = css_generic
            {
                let generic_list: &[&str] = match generic {
                    "sans-serif" | "system-ui" => {
                        &["Arial", "Helvetica", "Carlito", "Liberation Sans"]
                    }
                    "monospace" => &["Courier New", "Liberation Mono", "Courier"],
                    "serif" => &["Times New Roman", "Cambria", "Liberation Serif"],
                    _ => &[],
                };
                for fallback in generic_list {
                    if let Some(id) =
                        caller_candidate(fallback, &fallback.to_lowercase(), eff_weight, eff_style)
                            .or_else(|| query_family(fallback, eff_weight, eff_style))
                    {
                        found_id = Some(id);
                        break;
                    }
                }
            }
        }

        // Map common Word font names to metric-compatible alternatives, then
        // try generic fallbacks.
        let mut fallbacks: Vec<&str> = map_font_name(family_name).to_vec();
        if let Some(base) = stripped_base {
            for candidate in map_font_name(base) {
                if !fallbacks.contains(candidate) {
                    fallbacks.push(candidate);
                }
            }
        }
        if let Some((base, _, _)) = weight_stripped {
            for candidate in map_font_name(base) {
                if !fallbacks.contains(candidate) {
                    fallbacks.push(candidate);
                }
            }
        }
        let generics: &[&str] = if self.system_fonts_loaded {
            if is_quoted_css_stack {
                &["Cambria", "Caladea", "Times New Roman", "Liberation Serif"]
            } else {
                system_generic_fallbacks(
                    weight_stripped
                        .map(|(base, _, _)| base)
                        .or(stripped_base)
                        .unwrap_or(family_name),
                )
            }
        } else {
            &[
                "Carlito",
                "Arial",
                "Liberation Sans",
                "Helvetica",
                "DejaVu Sans",
                "Noto Sans",
            ]
        };
        for generic in generics {
            if !fallbacks.contains(generic) {
                fallbacks.push(generic);
            }
        }

        if found_id.is_none() {
            for fallback in &fallbacks {
                // A caller can inject a face under a fallback label such as
                // "Arial". Reuse the combined caller-tier CSS ranking across
                // exact caller families and caller label aliases before
                // consulting bundled faces.
                let id =
                    caller_candidate(fallback, &fallback.to_lowercase(), eff_weight, eff_style)
                        .or_else(|| query_family(fallback, eff_weight, eff_style));
                let Some(id) = id else {
                    continue;
                };
                found_id = Some(id);
                break;
            }
        }

        // Last resort: try generic families
        if found_id.is_none() {
            for generic_family in &[
                fontdb::Family::SansSerif,
                fontdb::Family::Serif,
                fontdb::Family::Monospace,
            ] {
                let query = fontdb::Query {
                    families: &[*generic_family],
                    weight: eff_weight,
                    style: eff_style,
                    stretch: fontdb::Stretch::Normal,
                };
                if let Some(id) = self.db.query(&query) {
                    found_id = Some(id);
                    break;
                }
            }
        }

        // Match `face_style_adjustment`'s >= 700 bold threshold so genuine
        // SemiBold (600) faces are never forced into synthetic bold or snapped
        // to wght=700 on variable fonts.
        let eff_bold = bold || eff_weight.0 >= fontdb::Weight::BOLD.0;
        let eff_italic = italic || eff_style == fontdb::Style::Italic;

        let db_id = found_id.ok_or_else(|| {
            LayoutError::FontNotFound(format!("No font found for family '{family_name}'"))
        })?;

        // Caller-supplied labels may name unrelated physical faces. Embedded
        // aliases, in contrast, belong to the document's actual font part.
        if own_face
            && self
                .caller_aliases
                .get(&requested_key)
                .into_iter()
                .chain(self.caller_families.get(family_name))
                .any(|ids| ids.contains(&db_id))
        {
            own_face = self
                .db
                .with_face_data(db_id, |data, index| {
                    ttf_parser::Face::parse(data, index)
                        .is_ok_and(|face| Self::face_names_family(&face, family_name))
                })
                .unwrap_or(false);
        }

        // Preserve the established one-loaded-font-per-request-key behavior
        // while the bounded alias cache has room. At the ceiling, reuse the
        // exact resolved face rather than growing without limit.
        let suffix_stripped = weight_stripped.is_some() || css_suffix_stripped;
        let calibrated_line_family = (self.system_fonts_loaded
            && family.is_some()
            && !own_face
            && !matched_direct_or_caller)
            .then(|| substituted_web_sans_key(family_name))
            .flatten()
            .filter(|&cal_key| {
                !self.db.face(db_id).is_some_and(|face_info| {
                    face_info
                        .families
                        .iter()
                        .any(|(name, _)| substituted_web_sans_key(name) == Some(cal_key))
                })
            });
        if self.cache.len() >= RESOLUTION_CACHE_MAX_ENTRIES
            && let Some(idx) = self.fonts.iter().position(|font| {
                font.db_id == db_id
                    && font.bold == eff_bold
                    && font.italic == eff_italic
                    && font.own_face == own_face
                    && font.suffix_stripped == suffix_stripped
                    && font.calibrated_line_family == calibrated_line_family
            })
        {
            let id = self.fonts[idx].id;
            if record_layout_use {
                self.record_layout_font(id);
            }
            return Ok(id);
        }

        let font_id = FontId(self.next_id);
        self.next_id += 1;

        // Load file-backed data through the process cache. All faces in a TTC
        // carry the same source path, so their collection indices share bytes.
        let (data, face_index) = font_data_for_face(&self.db, db_id, &mut self.memory_face_data)
            .ok_or_else(|| LayoutError::FontParse("Failed to load font data".into()))?;

        #[cfg(all(target_os = "macos", feature = "system-fonts"))]
        let is_mac_office_dfont = self.system_fonts_loaded
            && !self.memory_face_data.contains_key(&db_id)
            && self.db.face(db_id).is_some_and(|face_info| {
                matches!(
                    &face_info.source,
                    fontdb::Source::File(path)
                        if path
                            .components()
                            .any(|component| component.as_os_str() == std::ffi::OsStr::new("DFonts"))
                )
            });
        #[cfg(not(all(target_os = "macos", feature = "system-fonts")))]
        let is_mac_office_dfont = false;

        let (
            units_per_em,
            ascender,
            descender,
            line_gap,
            word_line,
            underline_metrics,
            strikeout_metrics,
            variations,
            synthetic_bold,
            synthetic_italic,
            ascii_coverage,
        ) = {
            let mut face = ttf_parser::Face::parse(&data, face_index)
                .map_err(|e| LayoutError::FontParse(format!("ttf-parser error: {e}")))?;
            let (variations, synthetic_bold, synthetic_italic) =
                face_style_adjustment(&face, eff_bold, eff_italic);
            for (tag, value) in &variations {
                face.set_variation(ttf_parser::Tag::from_bytes(tag), *value)
                    .ok_or_else(|| {
                        LayoutError::FontParse("selected font axis could not be applied".into())
                    })?;
            }
            let mut ascii_coverage = 0u128;
            for byte in 0u8..128 {
                if face.glyph_index(byte as char).is_some() {
                    ascii_coverage |= 1u128 << byte;
                }
            }
            (
                face.units_per_em(),
                face.ascender(),
                face.descender(),
                face.line_gap(),
                WordLineUnits::of_with_mac_office_dfont(&face, is_mac_office_dfont),
                face.underline_metrics()
                    .map(|metrics| (metrics.position, metrics.thickness)),
                face.tables().os2.map(|os2| {
                    let metrics = os2.strikeout_metrics();
                    (metrics.position, metrics.thickness)
                }),
                variations,
                synthetic_bold,
                synthetic_italic,
                ascii_coverage,
            )
        };

        // Every metric and advance is scaled by size/upem, so a zero here would
        // turn the whole layout into infinities.
        if units_per_em == 0 {
            return Err(LayoutError::FontParse(format!(
                "font '{family_name}' declares zero units per em"
            )));
        }

        let word_line = calibrated_line_family
            .map(|cal_key| substituted_web_sans_word_line_units(cal_key, units_per_em))
            .or(word_line);

        let (shaper_data, shaper_instance) = {
            let face = harfrust::FontRef::from_index(&data, face_index)
                .map_err(|e| LayoutError::FontParse(format!("failed to read font face: {e}")))?;
            let instance = (!variations.is_empty()).then(|| {
                harfrust::ShaperInstance::from_variations(
                    &face,
                    variations.iter().map(|(tag, value)| harfrust::Variation {
                        tag: harfrust::Tag::new(tag),
                        value: *value,
                    }),
                )
            });
            (harfrust::ShaperData::new(&face), instance)
        };

        let actual_family = self
            .db
            .face(db_id)
            .map(|f| {
                f.families
                    .first()
                    .map(|(name, _)| name.clone())
                    .unwrap_or_else(|| family_name.to_string())
            })
            .unwrap_or_else(|| family_name.to_string());
        // Word emits plain single-weight symbol faces without thickening them
        // into synthetic bold.
        let synthetic_bold = synthetic_bold
            && !actual_family.eq_ignore_ascii_case("Symbol")
            && !actual_family.eq_ignore_ascii_case("Segoe UI Symbol")
            && !actual_family.eq_ignore_ascii_case("Wingdings")
            && !actual_family.eq_ignore_ascii_case("Wingdings 2")
            && !actual_family.eq_ignore_ascii_case("Wingdings 3")
            && !actual_family.eq_ignore_ascii_case("Webdings");

        let idx = self.fonts.len();
        self.fonts.push(LoadedFont {
            db_id,
            own_face,
            suffix_stripped,
            calibrated_line_family,
            id: font_id,
            family: actual_family,
            bold: eff_bold,
            italic: eff_italic,
            data,
            face_index,
            units_per_em,
            ascender,
            descender,
            line_gap,
            word_line,
            underline_metrics,
            strikeout_metrics,
            shaper_data,
            variations,
            shaper_instance,
            ascii_coverage,
            synthetic_bold,
            synthetic_italic,
        });
        self.remember_font_key(key, idx);
        if record_layout_use {
            self.record_layout_font(font_id);
        }

        Ok(font_id)
    }

    /// Get font metrics at a given size in points.
    pub fn metrics(&self, font_id: FontId, size_pt: f64) -> Result<FontMetrics> {
        let font = self.get_font(font_id)?;
        let scale = size_pt / font.units_per_em as f64;

        Ok(FontMetrics {
            ascent: font.ascender as f64 * scale,
            descent: -(font.descender as f64) * scale, // make positive
            line_gap: font.line_gap as f64 * scale,
            units_per_em: font.units_per_em,
        })
    }

    /// The metrics Word measures one line of a font on, at a given size.
    ///
    /// On the Windows branch, an own-face request with equal hhea and Windows
    /// totals returns the hhea ascender, negated descender, and signed line gap
    /// when both final extents are nonnegative.
    /// Other requests use the OS/2 Windows ascent and descent plus external
    /// leading, the part of the hhea total beyond the Windows extent. Word
    /// puts the returned line gap above the baseline. A single line is the
    /// sum of the three, so Calibri and Carlito are 2500/2048 em and Arial and
    /// Liberation Sans 2355/2048 em. A face that sets the OS/2
    /// `USE_TYPO_METRICS` flag is measured on its typographic values instead,
    /// which is what Word does with Aptos. An Apple AAT face carrying a `morx`
    /// or `mort` table with `USE_TYPO_METRICS` clear, valid `hhea` metrics
    /// (`ascender > 0`, `descender <= 0`), and `hhea` ascender/descender
    /// matching `OS/2` typographic ascender/descender uses its `hhea` ascent,
    /// negated descent, and nonnegative line gap. Actual OS/2 CP932/936/949/950
    /// coverage instead selects gap-free hhea, with 15 percent of that extent
    /// added independently above and below the baseline. Missing/invalid CJK
    /// tables retain the established fallback. A face without Windows metrics
    /// uses the values [`FontManager::metrics`] reports.
    pub fn word_line_metrics(&self, font_id: FontId, size_pt: f64) -> Result<FontMetrics> {
        let font = self.get_font(font_id)?;
        let scale = size_pt / font.units_per_em as f64;
        let units = font.word_line.unwrap_or(WordLineUnits {
            ascent: i32::from(font.ascender),
            descent: -i32::from(font.descender),
            leading: i32::from(font.line_gap).max(0),
            own_split: None,
            cjk: false,
        });

        let (ascent, descent, leading) = units.own_split.filter(|_| font.own_face).unwrap_or((
            units.ascent,
            units.descent,
            units.leading,
        ));
        let extra = if units.cjk {
            f64::from(units.ascent + units.descent) * 0.15
        } else {
            0.0
        };
        Ok(FontMetrics {
            ascent: (f64::from(ascent) + extra) * scale,
            descent: (f64::from(descent) + extra) * scale,
            line_gap: f64::from(leading) * scale,
            units_per_em: font.units_per_em,
        })
    }

    /// TrueType `post` table underline center offset below the baseline and
    /// stroke thickness in points when the face declares negative
    /// `underlinePosition` and positive `underlineThickness`.
    pub fn word_underline_metrics(&self, font_id: FontId, size_pt: f64) -> Option<(f64, f64)> {
        if !size_pt.is_finite() || size_pt <= 0.0 {
            return None;
        }
        let font = self.get_font(font_id).ok()?;
        let (position, thickness) = font.underline_metrics?;
        if position >= 0 || thickness <= 0 || font.units_per_em == 0 {
            return None;
        }
        let scale = size_pt / f64::from(font.units_per_em);
        let top_below_baseline = -f64::from(position) * scale;
        let stroke = f64::from(thickness) * scale;
        let center = top_below_baseline + stroke * 0.5;
        if !center.is_finite() || !stroke.is_finite() {
            return None;
        }
        Some((center, stroke))
    }

    /// OpenType `OS/2` table strikeout center offset above the baseline and
    /// stroke thickness in points when the face declares positive
    /// `yStrikeoutPosition` and positive `yStrikeoutSize`.
    pub fn word_strikeout_metrics(&self, font_id: FontId, size_pt: f64) -> Option<(f64, f64)> {
        if !size_pt.is_finite() || size_pt <= 0.0 {
            return None;
        }
        let font = self.get_font(font_id).ok()?;
        let (position, thickness) = font.strikeout_metrics?;
        if position <= 0 || thickness <= 0 || font.units_per_em == 0 {
            return None;
        }
        let scale = size_pt / f64::from(font.units_per_em);
        let top_above_baseline = f64::from(position) * scale;
        let stroke = f64::from(thickness) * scale;
        let center = top_above_baseline - stroke * 0.5;
        if !center.is_finite() || !stroke.is_finite() {
            return None;
        }
        Some((center, stroke))
    }

    /// Shape a text string using HarfRust. Returns glyph IDs and advances.
    pub fn shape_text(&self, font_id: FontId, text: &str, size_pt: f64) -> Result<ShapedText> {
        self.shape_text_with_override(font_id, text, size_pt, None, None)
    }

    /// Shape with an explicit per-request kerning feature, without changing defaults.
    /// Word text defaults OpenType `liga`/`clig` ligatures off unless explicitly enabled.
    #[doc(hidden)]
    pub fn shape_text_with_kerning(
        &self,
        font_id: FontId,
        text: &str,
        size_pt: f64,
        enabled: bool,
    ) -> Result<ShapedText> {
        self.shape_text_with_override(
            font_id,
            text,
            size_pt,
            Some(enabled),
            Some(OpenTypeLigatures::NONE),
        )
    }

    /// Shape with explicit per-request kerning and OpenType ligature switches.
    #[doc(hidden)]
    pub fn shape_text_with_features(
        &self,
        font_id: FontId,
        text: &str,
        size_pt: f64,
        kerning: bool,
        ligatures: OpenTypeLigatures,
    ) -> Result<ShapedText> {
        self.shape_text_with_override(font_id, text, size_pt, Some(kerning), Some(ligatures))
    }

    fn shape_text_with_override(
        &self,
        font_id: FontId,
        text: &str,
        size_pt: f64,
        kerning: Option<bool>,
        ligatures: Option<OpenTypeLigatures>,
    ) -> Result<ShapedText> {
        // HarfRust cannot derive segment properties from an empty buffer, and
        // there is nothing to shape anyway.
        if text.is_empty() {
            return Ok(ShapedText {
                glyph_ids: Vec::new(),
                advances: Vec::new(),
                width: 0.0,
            });
        }

        let key = ShapingKey {
            font_id,
            text: text.to_owned(),
            size_bits: size_pt.to_bits(),
            kerning,
            ligatures,
        };
        let fingerprint = shaping_fingerprint(
            key.font_id,
            &key.text,
            key.size_bits,
            key.kerning,
            key.ligatures,
        );
        let mut memo = match self.shaping_memo.lock() {
            Ok(memo) => memo,
            Err(poisoned) => {
                let mut memo = poisoned.into_inner();
                memo.clear();
                self.shaping_memo.clear_poison();
                memo
            }
        };
        if memo.entries.len() > SHAPING_INDEX_PROBE_LEN
            && memo.scan_visits_since_drop >= index_build_budget(memo.entries.len())
        {
            memo.prepare_lookup_index();
        }
        let shaped = if let Some(index) =
            memo.lookup_index.as_ref().filter(|index| !index.is_empty())
        {
            // An old-order probe of the newest entries runs first, then
            // only same-fingerprint ordinals older than that window.
            let rows = memo.entries.len();
            let probe = SHAPING_INDEX_PROBE_LEN.min(rows);
            let probed = memo.entries.iter().enumerate().rev().take(probe).find_map(
                |(_ordinal, (candidate, shaped, _, candidate_fingerprint))| {
                    let same_fingerprint = *candidate_fingerprint == fingerprint;
                    #[cfg(test)]
                    if tests::FX300_TRACE_ENABLED.get() {
                        tests::FX300_SHAPING_TRACE
                            .with(|trace| trace.borrow_mut().push((_ordinal, same_fingerprint)));
                    }
                    (same_fingerprint && candidate == &key).then(|| shaped.clone())
                },
            );
            let window = rows - probe;
            probed.or_else(|| {
                let first = index.partition_point(|(candidate, _)| {
                    #[cfg(test)]
                    tests::FX300_INDEX_SEARCH_COMPARISONS.set(
                        tests::FX300_INDEX_SEARCH_COMPARISONS
                            .get()
                            .checked_add(1)
                            .unwrap(),
                    );
                    *candidate < fingerprint
                });
                let last = index.partition_point(|&(candidate, ordinal)| {
                    #[cfg(test)]
                    tests::FX300_INDEX_SEARCH_COMPARISONS.set(
                        tests::FX300_INDEX_SEARCH_COMPARISONS
                            .get()
                            .checked_add(1)
                            .unwrap(),
                    );
                    (candidate, ordinal) < (fingerprint, window)
                });
                index[first..last].iter().rev().find_map(|(_, ordinal)| {
                    let (candidate, shaped, _, candidate_fingerprint) = &memo.entries[*ordinal];
                    let same_fingerprint = *candidate_fingerprint == fingerprint;
                    #[cfg(test)]
                    if tests::FX300_TRACE_ENABLED.get() {
                        tests::FX300_SHAPING_TRACE
                            .with(|trace| trace.borrow_mut().push((*ordinal, same_fingerprint)));
                    }
                    (same_fingerprint && candidate == &key).then(|| shaped.clone())
                })
            })
        } else {
            #[cfg(test)]
            let mut fx300_reverse_ordinal = memo.entries.len();
            let mut visits = 0usize;
            let shaped = memo
                .entries
                .iter()
                .rev()
                .find(|(candidate, _, _, candidate_fingerprint)| {
                    visits += 1;
                    let same_fingerprint = *candidate_fingerprint == fingerprint;
                    #[cfg(test)]
                    {
                        fx300_reverse_ordinal -= 1;
                        if tests::FX300_TRACE_ENABLED.get() {
                            tests::FX300_SHAPING_TRACE.with(|trace| {
                                trace
                                    .borrow_mut()
                                    .push((fx300_reverse_ordinal, same_fingerprint));
                            });
                        }
                    }
                    same_fingerprint && candidate == &key
                })
                .map(|(_, shaped, _, _)| shaped.clone());
            // The old route's actual visits fund a later index build.
            memo.scan_visits_since_drop = memo.scan_visits_since_drop.saturating_add(visits);
            shaped
        };
        if let Some(shaped) = shaped {
            #[cfg(test)]
            {
                memo.hits += 1;
            }
            return Ok(shaped);
        }
        #[cfg(test)]
        {
            memo.misses += 1;
        }

        let positioned = self.shape_legacy(font_id, text, size_pt, kerning, ligatures, false)?;
        let width = positioned.x_advances.iter().sum();
        let shaped = ShapedText {
            glyph_ids: positioned.glyph_ids,
            advances: positioned.x_advances,
            width,
        };
        memo.insert(key, shaped.clone());
        Ok(shaped)
    }

    /// Shape one logical text segment into script, font, and bidi-level spans.
    ///
    /// The returned spans are in logical order. The rich line breaker applies
    /// UAX 9 visual order only after it knows the final line boundaries.
    pub fn shape_multilingual_text(
        &mut self,
        segment: TextSegment,
        language: Option<&str>,
        base_direction: TextDirection,
        no_wrap: bool,
    ) -> Result<Vec<MultilingualTextSegment>> {
        if segment.text.is_empty() {
            return Ok(Vec::new());
        }

        let paragraph_level = match base_direction {
            TextDirection::Auto => None,
            TextDirection::LeftToRight => Some(unicode_bidi::Level::ltr()),
            TextDirection::RightToLeft => Some(unicode_bidi::Level::rtl()),
        };
        let bidi = unicode_bidi::BidiInfo::new(&segment.text, paragraph_level);
        let levels = bidi.levels.clone();
        let break_offsets = if no_wrap {
            HashSet::new()
        } else {
            multilingual_break_opportunities(&segment.text)
        };
        self.shape_multilingual_with_levels(
            segment,
            language,
            (&break_offsets, &break_offsets),
            &levels,
            0,
            (false, false, None, None, false, &mut Vec::new()),
        )
    }

    /// Shape styled spans with one paragraph-wide bidi resolution.
    pub fn shape_multilingual_paragraph(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
    ) -> Result<Vec<MultilingualTextSegment>> {
        let requests = vec![(false, false); segments.len()];
        self.shape_multilingual_paragraph_with_caps(segments, base_direction, no_wrap, &requests)
            .map(|(spans, _)| spans)
    }

    /// Shape PowerPoint small-caps requests in the same paragraph-wide bidi pass.
    /// Requests correspond to input occurrences, including equal-text runs.
    /// Logical text and source clusters remain the original input. Unsupported
    /// selected faces use uppercase lowercase graphemes at 80 percent size.
    pub fn shape_multilingual_paragraph_with_caps(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
        requests: &[(bool, bool)],
    ) -> Result<(Vec<MultilingualTextSegment>, Vec<String>)> {
        self.shape_paragraph_with_features(
            segments,
            base_direction,
            no_wrap,
            requests,
            None,
            None,
            false,
        )
    }

    /// Shape explicit occurrence-aligned kerning without changing neutral callers.
    #[doc(hidden)]
    pub fn shape_paragraph_with_kerning(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
        enabled: &[bool],
        legacy_shaping: bool,
    ) -> Result<Vec<MultilingualTextSegment>> {
        let caps = vec![(false, false); segments.len()];
        self.shape_paragraph_with_kerning_and_caps(
            segments,
            base_direction,
            no_wrap,
            enabled,
            &caps,
            legacy_shaping,
        )
    }

    /// Shape occurrence-aligned kerning together with small-caps / all-caps
    /// requests in one paragraph-wide bidi pass, with Word's default-off ligatures.
    #[doc(hidden)]
    pub fn shape_paragraph_with_kerning_and_caps(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
        enabled: &[bool],
        caps: &[(bool, bool)],
        legacy_shaping: bool,
    ) -> Result<Vec<MultilingualTextSegment>> {
        let ligatures = vec![OpenTypeLigatures::NONE; segments.len()];
        self.shape_paragraph_with_word_features(
            segments,
            base_direction,
            no_wrap,
            enabled,
            caps,
            &ligatures,
            legacy_shaping,
        )
    }

    /// Shape occurrence-aligned Word kerning, small-caps/all-caps, and explicit
    /// OpenType ligature requests in one paragraph-wide bidi pass.
    #[doc(hidden)]
    #[allow(clippy::too_many_arguments)]
    pub fn shape_paragraph_with_word_features(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
        enabled: &[bool],
        caps: &[(bool, bool)],
        ligatures: &[OpenTypeLigatures],
        legacy_shaping: bool,
    ) -> Result<Vec<MultilingualTextSegment>> {
        if enabled.len() != segments.len() {
            return Err(LayoutError::Shaping(
                "kerning request count differs from styled runs".into(),
            ));
        }
        if ligatures.len() != segments.len() {
            return Err(LayoutError::Shaping(
                "ligature request count differs from styled runs".into(),
            ));
        }
        self.shape_paragraph_with_features(
            segments,
            base_direction,
            no_wrap,
            caps,
            Some(enabled),
            Some(ligatures),
            legacy_shaping,
        )
        .map(|(spans, _)| spans)
    }

    #[allow(clippy::too_many_arguments)]
    fn shape_paragraph_with_features(
        &mut self,
        segments: Vec<(TextSegment, Option<String>)>,
        base_direction: TextDirection,
        no_wrap: bool,
        requests: &[(bool, bool)],
        kerning: Option<&[bool]>,
        ligatures: Option<&[OpenTypeLigatures]>,
        legacy_shaping: bool,
    ) -> Result<(Vec<MultilingualTextSegment>, Vec<String>)> {
        if requests.iter().any(|(small, all)| *small && *all) {
            return Err(LayoutError::Shaping(
                "conflicting all-caps and small-caps request".to_owned(),
            ));
        }
        if requests.len() != segments.len() {
            return Err(LayoutError::Shaping(
                "small-caps request count differs from styled runs".to_owned(),
            ));
        }
        let mut diagnostics = Vec::new();
        let paragraph_text = segments
            .iter()
            .map(|(segment, _)| segment.text.as_str())
            .collect::<String>();
        let mut paragraph_offset = 0usize;
        let segment_starts = segments
            .iter()
            .map(|(segment, _)| {
                let start = paragraph_offset;
                paragraph_offset += segment.text.len();
                start
            })
            .collect::<Vec<_>>();
        if paragraph_text.is_empty() && kerning.is_none() {
            return Ok((Vec::new(), diagnostics));
        }
        let paragraph_level = match base_direction {
            TextDirection::Auto => None,
            TextDirection::LeftToRight => Some(unicode_bidi::Level::ltr()),
            TextDirection::RightToLeft => Some(unicode_bidi::Level::rtl()),
        };
        let bidi = unicode_bidi::BidiInfo::new(&paragraph_text, paragraph_level);
        let paragraph_level = bidi
            .paragraphs
            .first()
            .map(|paragraph| paragraph.level)
            .unwrap_or_else(unicode_bidi::Level::ltr);
        // Opportunities come from the whole paragraph, so a word that changes
        // formatting partway through does not break where its runs meet.
        let paragraph_breaks = if no_wrap {
            HashSet::new()
        } else {
            multilingual_break_opportunities(&paragraph_text)
        };
        let mut logical_index = 0usize;
        let mut shaped = Vec::new();
        for (occurrence, (((segment, language), byte_offset), (small_caps, all_caps))) in segments
            .into_iter()
            .zip(segment_starts)
            .zip(requests.iter().copied())
            .enumerate()
        {
            let byte_end = byte_offset + segment.text.len();
            if segment.text.is_empty()
                && let Some(kerning) = kerning
            {
                let base = segment;
                let mut span = MultilingualTextSegment::new_with_legacy_shaping(
                    base,
                    logical_index,
                    language,
                    TextScript::Common,
                    base_direction,
                    paragraph_level.number(),
                    Vec::new(),
                    Vec::new(),
                    Vec::new(),
                    Vec::new(),
                    Vec::new(),
                    false,
                    legacy_shaping,
                )?;
                span.kerning = Some(kerning[occurrence]);
                span.ligatures = ligatures.map(|values| values[occurrence]);
                logical_index += 1;
                shaped.push(span);
                continue;
            }
            if !segment.text.is_empty() {
                let forced_levels = (segment.direction != TextDirection::Auto)
                    .then(|| {
                        explicit_direction_levels(&segment.text, segment.direction, paragraph_level)
                    })
                    .transpose()?;
                let levels = forced_levels
                    .as_deref()
                    .unwrap_or(&bidi.levels[byte_offset..byte_end]);
                let shaping_offsets = if legacy_shaping {
                    unicode_linebreak::linebreaks(&segment.text)
                        .map(|(offset, _)| offset)
                        .collect()
                } else {
                    paragraph_breaks
                        .iter()
                        .filter(|offset| (byte_offset + 1..=byte_end).contains(*offset))
                        .map(|offset| offset - byte_offset)
                        .collect()
                };
                let published_offsets = if no_wrap {
                    &paragraph_breaks
                } else {
                    &shaping_offsets
                };
                let spans = self.shape_multilingual_with_levels(
                    segment,
                    language.as_deref(),
                    (&shaping_offsets, published_offsets),
                    levels,
                    logical_index,
                    (
                        small_caps,
                        all_caps,
                        kerning.map(|values| values[occurrence]),
                        ligatures.map(|values| values[occurrence]),
                        legacy_shaping,
                        &mut diagnostics,
                    ),
                )?;
                logical_index += spans.len();
                shaped.extend(spans);
            }
        }
        Ok((shaped, diagnostics))
    }

    /// Shaping cuts and published line opportunities use segment byte offsets.
    /// Legacy no-wrap retains old shaping chunks without permitting soft breaks.
    #[allow(clippy::type_complexity)]
    fn shape_multilingual_with_levels(
        &mut self,
        segment: TextSegment,
        language: Option<&str>,
        break_offsets: (&HashSet<usize>, &HashSet<usize>),
        levels: &[unicode_bidi::Level],
        logical_index_base: usize,
        caps: (
            bool,
            bool,
            Option<bool>,
            Option<OpenTypeLigatures>,
            bool,
            &mut Vec<String>,
        ),
    ) -> Result<Vec<MultilingualTextSegment>> {
        let (small_caps, all_caps, kerning, ligatures, legacy_shaping, diagnostics) = caps;
        let (shaping_offsets, published_offsets) = break_offsets;
        let grapheme_segmenter = icu_segmenter::GraphemeClusterSegmenter::new();
        let grapheme_boundaries = grapheme_segmenter
            .segment_str(&segment.text)
            .collect::<Vec<_>>();
        // Spaces before a break opportunity get a span of their own, so a
        // line can let them hang past its end.
        let hanging_starts = if legacy_shaping {
            HashSet::new()
        } else {
            shaping_offsets
                .iter()
                .map(|offset| segment.text[..*offset].trim_end_matches(' ').len())
                .collect::<HashSet<_>>()
        };

        let mut logical_ranges = Vec::<(usize, usize, TextScript, unicode_bidi::Level)>::new();
        let mut start = 0usize;
        let mut current_script = TextScript::Common;
        let mut current_level = levels[0];
        for window in grapheme_boundaries.windows(2) {
            let grapheme_start = window[0];
            let grapheme_end = window[1];
            let script = script_for_grapheme(&segment.text[grapheme_start..grapheme_end]);
            let script = if script == TextScript::Common {
                current_script
            } else {
                script
            };
            let level = levels[grapheme_start];
            if grapheme_start > start
                && ((!legacy_shaping && script != current_script) || level != current_level)
            {
                logical_ranges.push((start, grapheme_start, current_script, current_level));
                start = grapheme_start;
            }
            current_script = script;
            current_level = level;
            if (shaping_offsets.contains(&grapheme_end) || hanging_starts.contains(&grapheme_end))
                && grapheme_end < segment.text.len()
            {
                logical_ranges.push((start, grapheme_end, current_script, current_level));
                start = grapheme_end;
            }
        }
        if start < segment.text.len() {
            logical_ranges.push((start, segment.text.len(), current_script, current_level));
        }

        let mut font_ranges = Vec::with_capacity(logical_ranges.len());
        let (eff_bold, eff_italic) = self
            .index_of(segment.font_id)
            .and_then(|idx| self.fonts.get(idx))
            .map_or((segment.bold, segment.italic), |font| {
                (segment.bold || font.bold, segment.italic || font.italic)
            });
        if legacy_shaping {
            for (start, end, script, level) in logical_ranges {
                if start < end {
                    font_ranges.push((start, end, script, level, segment.font_id));
                }
            }
        } else {
            for (start, end, script, level) in logical_ranges {
                let boundaries = grapheme_segmenter
                    .segment_str(&segment.text[start..end])
                    .map(|offset| start + offset)
                    .collect::<Vec<_>>();
                let mut range_start = start;
                let mut range_font = None;
                for window in boundaries.windows(2) {
                    let grapheme_start = window[0];
                    let grapheme_end = window[1];
                    let font_id = self.font_for_multilingual_span(
                        segment.font_id,
                        &segment.text[grapheme_start..grapheme_end],
                        eff_bold,
                        eff_italic,
                    );
                    if let Some(current_font) = range_font
                        && current_font != font_id
                    {
                        font_ranges.push((
                            range_start,
                            grapheme_start,
                            script,
                            level,
                            current_font,
                        ));
                        range_start = grapheme_start;
                    }
                    range_font = Some(font_id);
                }
                if let Some(font_id) = range_font {
                    font_ranges.push((range_start, end, script, level, font_id));
                }
            }
        }

        let mut cap_ranges = Vec::with_capacity(font_ranges.len());
        for (start, end, script, level, font_id) in font_ranges {
            let direction = if level.is_rtl() {
                TextDirection::RightToLeft
            } else {
                TextDirection::LeftToRight
            };
            let text = &segment.text[start..end];
            // Test actual feature application on this face, script and language.
            // A global GSUB tag alone does not prove a reachable substitution.
            let has_lowercase = small_caps && text.chars().any(char::is_lowercase);
            let feature_applies = if !legacy_shaping && has_lowercase {
                let lowercase = text.to_lowercase();
                let plain = self.shape_explicit_with_small_caps(
                    font_id,
                    &lowercase,
                    segment.font_size,
                    (script, language, direction),
                    false,
                    kerning,
                    ligatures,
                )?;
                let caps = self.shape_explicit_with_small_caps(
                    font_id,
                    &lowercase,
                    segment.font_size,
                    (script, language, direction),
                    true,
                    kerning,
                    ligatures,
                )?;
                plain.glyph_ids != caps.glyph_ids
            } else {
                false
            };
            if all_caps {
                cap_ranges.push((
                    start,
                    end,
                    script,
                    level,
                    font_id,
                    segment.font_size,
                    false,
                    true,
                ));
            } else if !small_caps || !has_lowercase || feature_applies {
                cap_ranges.push((
                    start,
                    end,
                    script,
                    level,
                    font_id,
                    segment.font_size,
                    feature_applies,
                    false,
                ));
            } else {
                let font = self.get_font(font_id)?;
                let message = format!(
                    "small caps: selected face '{}' lacks an applicable smcp substitution for {:?}; using 80 percent uppercase fallback",
                    font.family, script
                );
                if !diagnostics.contains(&message) {
                    diagnostics.push(message);
                }
                // Keep every original grapheme together. An expanding uppercase
                // mapping belongs to that original grapheme's logical cluster.
                let boundaries = grapheme_segmenter.segment_str(text).collect::<Vec<_>>();
                for window in boundaries.windows(2) {
                    let lo = start + window[0];
                    let hi = start + window[1];
                    let lower = segment.text[lo..hi].chars().any(char::is_lowercase);
                    cap_ranges.push((
                        lo,
                        hi,
                        script,
                        level,
                        font_id,
                        segment.font_size * if lower { 0.8 } else { 1.0 },
                        false,
                        lower,
                    ));
                }
            }
        }
        let mut logical = Vec::with_capacity(cap_ranges.len());
        for (
            logical_index,
            (start, end, script, level, mut font_id, size_pt, feature_applies, fallback),
        ) in cap_ranges.into_iter().enumerate()
        {
            let text = &segment.text[start..end];
            let metrics = self.metrics(font_id, size_pt)?;
            let direction = if level.is_rtl() {
                TextDirection::RightToLeft
            } else {
                TextDirection::LeftToRight
            };
            let rendered = if fallback {
                text.to_uppercase()
            } else {
                text.to_owned()
            };
            let mut positioned = if legacy_shaping {
                self.shape_legacy(font_id, &rendered, size_pt, kerning, ligatures, true)?
            } else {
                self.shape_explicit_with_small_caps(
                    font_id,
                    &rendered,
                    size_pt,
                    (script, language, direction),
                    feature_applies,
                    kerning,
                    ligatures,
                )?
            };
            // Some faces have no space glyph, so shaping can drop an isolated
            // variation selector. Preserve its invisible source span with the
            // existing space-glyph fallback. Attached selectors still shape
            // with their original face.
            if kerning.is_some()
                && positioned.glyph_ids.is_empty()
                && text.chars().all(|character| matches!(character, '\u{fe00}'..='\u{fe0f}' | '\u{e0100}'..='\u{e01ef}'))
                && let Some(space_font) = self.font_covering(&[' '], eff_bold, eff_italic, false)
            {
                let recovered = if legacy_shaping {
                    self.shape_legacy(space_font, &rendered, size_pt, kerning, ligatures, true)?
                } else {
                    self.shape_explicit_with_small_caps(
                        space_font,
                        &rendered,
                        size_pt,
                        (script, language, direction),
                        false,
                        kerning,
                        ligatures,
                    )?
                };
                if !recovered.glyph_ids.is_empty() && recovered.x_advances.iter().all(|advance| *advance == 0.0) {
                    font_id = space_font;
                    positioned = recovered;
                }
            }
            if fallback {
                remap_uppercase_clusters(text, &mut positioned.clusters)?;
            }
            let sx = segment.horizontal_scale_factor();
            if (sx - 1.0).abs() > 1e-6 {
                for advance in &mut positioned.x_advances {
                    *advance *= sx;
                }
                for offset in &mut positioned.x_offsets {
                    *offset *= sx;
                }
            }
            let char_start = segment.text[..start].chars().count() as u32;
            let char_end = segment.text[..end].chars().count() as u32;
            let source = segment.source.map(|source| SourceSpan {
                node: source.node,
                char_start: source.char_start + char_start,
                char_end: source.char_start + char_end,
            });
            let mut base = segment.clone();
            base.text = text.to_owned();
            base.source = source;
            base.font_id = font_id;
            base.font_size = size_pt;
            base.glyph_ids = positioned.glyph_ids;
            base.advances = positioned.x_advances.clone();
            base.width = positioned.x_advances.iter().sum();
            if !legacy_shaping {
                base.ascent = metrics.ascent;
                base.descent = metrics.descent;
                base.line_gap = metrics.line_gap;
            }
            let mut span = MultilingualTextSegment::new_with_legacy_shaping(
                base,
                logical_index_base + logical_index,
                language.map(str::to_owned),
                script,
                direction,
                level.number(),
                positioned.x_advances,
                positioned.y_advances,
                positioned.x_offsets,
                positioned.y_offsets,
                positioned.clusters,
                published_offsets.contains(&end),
                legacy_shaping,
            )?;
            span.kerning = kerning;
            span.ligatures = ligatures;
            span.small_caps_mode = if feature_applies {
                SmallCapsMode::OpenTypeSmcp
            } else if fallback {
                SmallCapsMode::FallbackUppercase {
                    nominal_font_size: segment.font_size,
                }
            } else {
                SmallCapsMode::None
            };
            logical.push(span);
        }

        Ok(logical)
    }

    fn font_for_multilingual_span(
        &mut self,
        preferred: FontId,
        text: &str,
        bold: bool,
        italic: bool,
    ) -> FontId {
        let Some(index) = self.index_of(preferred) else {
            return preferred;
        };
        if self.uncovered(index, text).is_empty() {
            return preferred;
        }
        let required = text
            .chars()
            .filter(|character| !is_ignorable_for_coverage(*character))
            .collect::<Vec<_>>();
        let prefer_sans = is_sans_serif_family_name(&self.fonts[index].family);
        self.font_covering(&required, bold, italic, prefer_sans)
            .unwrap_or(preferred)
    }

    fn shape_in_context(
        &self,
        owner: &MultilingualTextSegment,
        text: &str,
    ) -> Result<PositionedShape> {
        let base = owner.base();
        let (rendered, use_smcp): (std::borrow::Cow<'_, str>, bool) = match owner.small_caps_mode {
            SmallCapsMode::OpenTypeSmcp => (std::borrow::Cow::Borrowed(text), true),
            SmallCapsMode::FallbackUppercase { .. } => {
                (std::borrow::Cow::Owned(text.to_uppercase()), false)
            }
            SmallCapsMode::None => (std::borrow::Cow::Borrowed(text), false),
        };
        if owner.legacy_shaping {
            self.shape_legacy(
                base.font_id,
                &rendered,
                base.font_size,
                owner.kerning,
                owner.ligatures,
                true,
            )
        } else {
            self.shape_explicit_with_small_caps(
                base.font_id,
                &rendered,
                base.font_size,
                (owner.script, owner.language.as_deref(), owner.direction),
                use_smcp,
                owner.kerning,
                owner.ligatures,
            )
        }
    }

    pub(crate) fn context_character_spacing(&self, owner: &MultilingualTextSegment) -> Result<f64> {
        let shape = self.shape_in_context(owner, owner.text())?;
        let sx = owner.base().horizontal_scale_factor();
        Ok(
            if shape.x_advances.len() == owner.x_advances.len() && !shape.x_advances.is_empty() {
                (owner.width() - shape.x_advances.iter().sum::<f64>() * sx)
                    / shape.x_advances.len() as f64
            } else {
                0.0
            },
        )
    }

    pub(crate) fn context_prefix_width(
        &self,
        owner: &MultilingualTextSegment,
        byte_end: usize,
    ) -> Result<f64> {
        let characters = owner.text()[..byte_end].chars().count() as u32;
        if owner
            .clusters
            .iter()
            .all(|cluster| cluster.char_end <= characters || cluster.char_start >= characters)
        {
            return Ok(owner
                .clusters
                .iter()
                .filter(|cluster| cluster.char_end <= characters)
                .flat_map(|cluster| {
                    &owner.x_advances[cluster.glyph_start as usize..cluster.glyph_end as usize]
                })
                .sum());
        }
        let shape = self.shape_in_context(owner, &owner.text()[..byte_end])?;
        Ok(shape.x_advances.iter().sum::<f64>()
            + self.context_character_spacing(owner)? * shape.x_advances.len() as f64)
    }

    pub(crate) fn reshape_context_segment(
        &self,
        owner: &MultilingualTextSegment,
        mut base: TextSegment,
        spacing: f64,
    ) -> Result<MultilingualTextSegment> {
        let (rendered, use_smcp, is_fallback_upper): (std::borrow::Cow<'_, str>, bool, bool) =
            match owner.small_caps_mode {
                SmallCapsMode::OpenTypeSmcp => {
                    (std::borrow::Cow::Borrowed(&base.text), true, false)
                }
                SmallCapsMode::FallbackUppercase { .. } => (
                    std::borrow::Cow::Owned(base.text.to_uppercase()),
                    false,
                    true,
                ),
                SmallCapsMode::None => (std::borrow::Cow::Borrowed(&base.text), false, false),
            };
        let mut positioned = if owner.legacy_shaping {
            self.shape_legacy(
                base.font_id,
                &rendered,
                base.font_size,
                owner.kerning,
                owner.ligatures,
                true,
            )?
        } else {
            self.shape_explicit_with_small_caps(
                base.font_id,
                &rendered,
                base.font_size,
                (owner.script, owner.language.as_deref(), owner.direction),
                use_smcp,
                owner.kerning,
                owner.ligatures,
            )?
        };
        if is_fallback_upper {
            remap_uppercase_clusters(&base.text, &mut positioned.clusters)?;
        }
        let sx = base.horizontal_scale_factor();
        let x_advances = positioned
            .x_advances
            .iter()
            .map(|advance| advance * sx + spacing)
            .collect::<Vec<_>>();
        let x_offsets = positioned
            .x_offsets
            .into_iter()
            .map(|offset| offset * sx)
            .collect::<Vec<_>>();
        base.glyph_ids = positioned.glyph_ids;
        base.advances = x_advances.clone();
        base.width = x_advances.iter().sum();
        MultilingualTextSegment::new_with_legacy_shaping(
            base,
            owner.logical_index,
            owner.language.clone(),
            owner.script,
            owner.direction,
            owner.bidi_level,
            x_advances,
            positioned.y_advances,
            x_offsets,
            positioned.y_offsets,
            positioned.clusters,
            owner.break_after,
            owner.legacy_shaping,
        )
        .map(|span| span.inherit_shaping_context(owner))
    }

    fn shape_legacy(
        &self,
        font_id: FontId,
        text: &str,
        size_pt: f64,
        kerning: Option<bool>,
        ligatures: Option<OpenTypeLigatures>,
        rich: bool,
    ) -> Result<PositionedShape> {
        let font = self.get_font(font_id)?;
        let face = harfrust::FontRef::from_index(&font.data, font.face_index)
            .map_err(|error| LayoutError::Shaping(format!("failed to read font face: {error}")))?;
        let shaper = font
            .shaper_data
            .shaper(&face)
            .instance(font.shaper_instance.as_ref())
            .build();
        let shaped_text = normalize_shaping_text(font, text);
        let mut buffer = harfrust::UnicodeBuffer::new();
        buffer.push_str(&shaped_text);
        buffer.guess_segment_properties();
        let kerning = match (kerning, self.optional_gpos_pair_kerning_permission) {
            (Some(true), Some(false))
                if optional_gpos_pair_request_is_supported(font, &shaped_text, &buffer) =>
            {
                Some(false)
            }
            _ => kerning,
        };
        let mut features = Vec::with_capacity(5);
        if let Some(enabled) = kerning {
            features.push(harfrust::Feature::new(
                harfrust::Tag::new(b"kern"),
                u32::from(enabled),
                ..,
            ));
        }
        push_ligature_features(&mut features, ligatures);
        let options = if features.is_empty() {
            harfrust::ShapeOptions::default()
        } else {
            harfrust::ShapeOptions::default().features(&features)
        };
        let output = shaper.shape(buffer, options);
        let infos = output.glyph_infos();
        let scale = size_pt / f64::from(font.units_per_em);
        Ok(PositionedShape {
            glyph_ids: infos.iter().map(|info| info.glyph_id as u16).collect(),
            x_advances: output
                .glyph_positions()
                .iter()
                .map(|position| f64::from(position.x_advance) * scale)
                .collect(),
            y_advances: if rich {
                vec![0.0; infos.len()]
            } else {
                Vec::new()
            },
            x_offsets: if rich {
                vec![0.0; infos.len()]
            } else {
                Vec::new()
            },
            y_offsets: if rich {
                vec![0.0; infos.len()]
            } else {
                Vec::new()
            },
            clusters: if rich {
                glyph_clusters(infos, &shaped_text)
            } else {
                Vec::new()
            },
        })
    }

    #[allow(clippy::too_many_arguments)]
    fn shape_explicit_with_small_caps(
        &self,
        font_id: FontId,
        text: &str,
        size_pt: f64,
        properties: (TextScript, Option<&str>, TextDirection),
        small_caps: bool,
        kerning: Option<bool>,
        ligatures: Option<OpenTypeLigatures>,
    ) -> Result<PositionedShape> {
        let (script, language, direction) = properties;
        let font = self.get_font(font_id)?;
        let face = harfrust::FontRef::from_index(&font.data, font.face_index)
            .map_err(|error| LayoutError::Shaping(format!("failed to read font face: {error}")))?;
        let shaper = font
            .shaper_data
            .shaper(&face)
            .instance(font.shaper_instance.as_ref())
            .build();
        let shaped_text = normalize_shaping_text(font, text);
        let mut buffer = harfrust::UnicodeBuffer::new();
        buffer.push_str(&shaped_text);
        buffer.set_script(harfrust_script(script));
        buffer.set_direction(match direction {
            TextDirection::RightToLeft => harfrust::Direction::RightToLeft,
            TextDirection::Auto | TextDirection::LeftToRight => harfrust::Direction::LeftToRight,
        });
        if let Some(language) = language.and_then(harfrust::Language::new) {
            buffer.set_language(language);
        }
        let kerning = match (kerning, self.optional_gpos_pair_kerning_permission) {
            (Some(true), Some(false))
                if optional_gpos_pair_request_is_supported(font, &shaped_text, &buffer) =>
            {
                Some(false)
            }
            _ => kerning,
        };
        let mut features = Vec::with_capacity(6);
        if small_caps {
            features.push(harfrust::Feature::new(harfrust::Tag::new(b"smcp"), 1, ..));
        }
        if let Some(enabled) = kerning {
            features.push(harfrust::Feature::new(
                harfrust::Tag::new(b"kern"),
                u32::from(enabled),
                ..,
            ));
        }
        push_ligature_features(&mut features, ligatures);
        let options = harfrust::ShapeOptions::default().features(&features);
        let output = shaper.shape(buffer, options);
        let infos = output.glyph_infos();
        let positions = output.glyph_positions();
        let scale = size_pt / f64::from(font.units_per_em);
        let glyph_ids = infos
            .iter()
            .map(|info| info.glyph_id as u16)
            .collect::<Vec<_>>();
        let x_advances = positions
            .iter()
            .map(|pos| f64::from(pos.x_advance) * scale)
            .collect();
        let y_advances = positions
            .iter()
            .map(|pos| f64::from(pos.y_advance) * scale)
            .collect();
        let x_offsets = positions
            .iter()
            .map(|pos| f64::from(pos.x_offset) * scale)
            .collect();
        let y_offsets = positions
            .iter()
            .map(|pos| f64::from(pos.y_offset) * scale)
            .collect();
        let clusters = glyph_clusters(infos, &shaped_text);
        Ok(PositionedShape {
            glyph_ids,
            x_advances,
            y_advances,
            x_offsets,
            y_offsets,
            clusters,
        })
    }

    /// Get font data for PDF embedding.
    pub fn font_data(&self, font_id: FontId) -> Result<crate::output::FontData> {
        let font = self.get_font(font_id)?;
        Ok(crate::output::FontData {
            id: font.id,
            family: font.family.clone(),
            data: Arc::clone(&font.data),
            face_index: font.face_index,
            bold: font.bold,
            italic: font.italic,
            variations: font.variations.clone(),
            synthetic_bold: font.synthetic_bold,
            synthetic_italic: font.synthetic_italic,
        })
    }

    /// Get all used font data.
    pub fn all_font_data(&self) -> Vec<crate::output::FontData> {
        self.fonts
            .iter()
            .map(|f| crate::output::FontData {
                id: f.id,
                family: f.family.clone(),
                data: Arc::clone(&f.data),
                face_index: f.face_index,
                bold: f.bold,
                italic: f.italic,
                variations: f.variations.clone(),
                synthetic_bold: f.synthetic_bold,
                synthetic_italic: f.synthetic_italic,
            })
            .collect()
    }

    fn get_font(&self, font_id: FontId) -> Result<&LoadedFont> {
        self.index_of(font_id)
            .map(|idx| &self.fonts[idx])
            .ok_or_else(|| LayoutError::FontNotFound(format!("FontId({}) not loaded", font_id.0)))
    }

    fn remember_font_key(&mut self, key: FontKey, index: usize) {
        if self.cache.len() < RESOLUTION_CACHE_MAX_ENTRIES {
            self.cache.insert(key, index);
        }
    }

    fn remember_coverage_fallback(
        &mut self,
        bold: bool,
        italic: bool,
        has_cjk: bool,
        prefer_sans: bool,
        index: usize,
    ) {
        let known = self
            .coverage_fallbacks
            .entry((bold, italic, has_cjk, prefer_sans))
            .or_default();
        if known.len() < COVERAGE_FALLBACK_MAX_ENTRIES && !known.contains(&index) {
            known.push(index);
        }
    }

    fn remember_coverage_misses(&mut self, missing: &[char]) {
        for &ch in missing {
            if self.coverage_misses.len() >= COVERAGE_MISS_MAX_ENTRIES {
                break;
            }
            self.coverage_misses.insert(ch);
        }
    }

    fn record_layout_font(&mut self, font_id: FontId) {
        if let Some(trace) = self.paragraph_font_trace.as_mut() {
            if !trace.overflowed && trace.events.len() < PARAGRAPH_FONT_TRACE_MAX_ENTRIES {
                trace.events.push(FontTraceEvent::Resolution(font_id));
                if trace
                    .events
                    .capacity()
                    .saturating_mul(std::mem::size_of::<FontTraceEvent>())
                    .saturating_add(trace.owned_family_bytes)
                    > PARAGRAPH_FONT_TRACE_MAX_BYTES
                {
                    trace.events = Vec::new();
                    trace.owned_family_bytes = 0;
                    trace.overflowed = true;
                }
            } else if !trace.overflowed {
                trace.events = Vec::new();
                trace.owned_family_bytes = 0;
                trace.overflowed = true;
            }
        }
        if !self.layout_fonts.contains(&font_id) {
            self.layout_fonts.push(font_id);
        }
    }

    #[cfg(test)]
    fn shaping_memo_counts(&self) -> (usize, usize, usize, usize) {
        let memo = self
            .shaping_memo
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        (memo.hits, memo.misses, memo.entries.len(), memo.bytes)
    }
}

fn push_ligature_features(
    features: &mut Vec<harfrust::Feature>,
    ligatures: Option<OpenTypeLigatures>,
) {
    if let Some(ligs) = ligatures {
        features.push(harfrust::Feature::new(
            harfrust::Tag::new(b"liga"),
            u32::from(ligs.standard),
            ..,
        ));
        features.push(harfrust::Feature::new(
            harfrust::Tag::new(b"clig"),
            u32::from(ligs.contextual),
            ..,
        ));
        if ligs.historical {
            features.push(harfrust::Feature::new(harfrust::Tag::new(b"hlig"), 1, ..));
        }
        if ligs.discretional {
            features.push(harfrust::Feature::new(harfrust::Tag::new(b"dlig"), 1, ..));
        }
    }
}

struct PositionedShape {
    glyph_ids: Vec<u16>,
    x_advances: Vec<f64>,
    y_advances: Vec<f64>,
    x_offsets: Vec<f64>,
    y_offsets: Vec<f64>,
    clusters: Vec<GlyphCluster>,
}

fn script_for_grapheme(grapheme: &str) -> TextScript {
    grapheme
        .chars()
        .map(script_for_char)
        .find(|script| *script != TextScript::Common)
        .unwrap_or(TextScript::Common)
}

fn script_for_char(character: char) -> TextScript {
    match character as u32 {
        0x0041..=0x024f | 0x1e00..=0x1eff => TextScript::Latin,
        0x0590..=0x05ff => TextScript::Hebrew,
        0x0600..=0x06ff | 0x0750..=0x077f | 0x08a0..=0x08ff => TextScript::Arabic,
        0x0900..=0x097f | 0xa8e0..=0xa8ff => TextScript::Devanagari,
        0x0e00..=0x0e7f => TextScript::Thai,
        // Hangul and Kana are deliberately not folded into Han. They need
        // different shaper feature sets, and folding them would silently
        // change how existing Han text shapes.
        //
        // Hangul is the jamo, the Extended-A and Extended-B jamo, the
        // compatibility jamo, the precomposed syllables, and the halfwidth
        // jamo. Kana is Hiragana, Katakana, the Katakana phonetic
        // extensions, and the halfwidth Katakana.
        0x1100..=0x11ff | 0x3130..=0x318f | 0xa960..=0xa97f | 0xac00..=0xd7ff | 0xffa0..=0xffdc => {
            TextScript::Hangul
        }
        0x3040..=0x30ff | 0x31f0..=0x31ff | 0xff66..=0xff9f => TextScript::Kana,
        0x3400..=0x4dbf | 0x4e00..=0x9fff | 0xf900..=0xfaff => TextScript::Han,
        _ => TextScript::Common,
    }
}

fn harfrust_script(script: TextScript) -> harfrust::Script {
    match script {
        TextScript::Latin => harfrust::script::LATIN,
        TextScript::Arabic => harfrust::script::ARABIC,
        TextScript::Hebrew => harfrust::script::HEBREW,
        TextScript::Devanagari => harfrust::script::DEVANAGARI,
        TextScript::Thai => harfrust::script::THAI,
        TextScript::Han => harfrust::script::HAN,
        TextScript::Hangul => harfrust::script::HANGUL,
        // HarfBuzz unifies Hiragana and Katakana under one shaping model, and
        // HIRAGANA is the tag it canonicalises the pair to.
        TextScript::Kana => harfrust::script::HIRAGANA,
        TextScript::Common => harfrust::script::COMMON,
    }
}

/// UAX 14 line break opportunities, plus dictionary word boundaries inside
/// Thai, Lao, Khmer and Myanmar text, which UAX 14 leaves to a dictionary.
///
/// A word boundary elsewhere is not a line break opportunity: it falls before
/// a comma, a space or the hyphen of a compound.
fn multilingual_break_opportunities(text: &str) -> HashSet<usize> {
    let complex_context = |character: Option<char>| {
        character.is_some_and(|character| {
            unicode_linebreak::break_property(character as u32)
                == unicode_linebreak::BreakClass::ComplexContext
        })
    };
    let mut opportunities = if text
        .chars()
        .any(|character| complex_context(Some(character)))
    {
        #[cfg(test)]
        tests::FX300_ICU_CALLS.set(tests::FX300_ICU_CALLS.get().checked_add(1).unwrap());
        // Only boundaries between two Thai, Lao, Khmer or Myanmar characters
        // survive the filter below, so the Chinese and Japanese dictionary of
        // `new_auto` never decides an opportunity. `fx308_segmenter_boundary_equivalence`
        // pins the exact old vectors.
        icu_segmenter::WordSegmenter::new_lstm(Default::default())
            .segment_str(text)
            .filter(|offset| {
                *offset > 0
                    && *offset < text.len()
                    && complex_context(text[..*offset].chars().next_back())
                    && complex_context(text[*offset..].chars().next())
            })
            .collect::<HashSet<_>>()
    } else {
        HashSet::new()
    };
    for (offset, _) in unicode_linebreak::linebreaks(text) {
        if offset > 0 {
            opportunities.insert(offset);
        }
    }
    // UAX #14 LB25 forbids breaking after ASCII hyphen before a digit
    // (`HY x NU`), but Word allows breaking hyphenated numeric identifiers
    // such as `0000-0002-8431-6613` after a medial hyphen. Keep leading
    // minus signs (`-5`) intact by requiring an alphanumeric before `-`.
    let bytes = text.as_bytes();
    for (idx, &byte) in bytes.iter().enumerate() {
        if byte == b'-'
            && idx > 0
            && idx + 1 < bytes.len()
            && bytes[idx - 1].is_ascii_alphanumeric()
            && bytes[idx + 1].is_ascii_digit()
        {
            opportunities.insert(idx + 1);
        }
    }
    opportunities.retain(|offset| {
        let mut before_chars = text[..*offset].chars().rev();
        let before = before_chars.next();
        let after = text[*offset..].chars().next();
        // Do not break after a solidus that joins alphanumeric characters,
        // matching Word and PowerPoint line breaking for tokens such as
        // SM2/SM3/SM4.
        if before == Some('/')
            && before_chars
                .next()
                .is_some_and(|c| c.is_ascii_alphanumeric())
            && after.is_some_and(|c| c.is_ascii_alphanumeric())
        {
            return false;
        }
        before
            .zip(after)
            .is_none_or(|(before, after)| crate::line::multilingual_break_allowed(before, after))
    });
    opportunities
}

fn char_covered_with_nbh_fallback(
    ascii_coverage: u128,
    face: Option<&ttf_parser::Face<'_>>,
    ch: char,
) -> bool {
    if ch.is_ascii() {
        ((ascii_coverage >> (ch as u32)) & 1) != 0
    } else if face.is_some_and(|f| f.glyph_index(ch).is_some()) {
        true
    } else {
        ch == '\u{2011}' && ((ascii_coverage >> (b'-' as u32)) & 1) != 0
    }
}

fn normalize_shaping_text<'a>(font: &LoadedFont, text: &'a str) -> std::borrow::Cow<'a, str> {
    if !text.contains('\u{2011}') {
        return std::borrow::Cow::Borrowed(text);
    }
    if ((font.ascii_coverage >> (b'-' as u32)) & 1) != 0
        && ttf_parser::Face::parse(&font.data, font.face_index)
            .ok()
            .is_some_and(|face| face.glyph_index('\u{2011}').is_none())
    {
        std::borrow::Cow::Owned(text.replace('\u{2011}', "-"))
    } else {
        std::borrow::Cow::Borrowed(text)
    }
}

fn glyph_clusters(infos: &[harfrust::GlyphInfo], text: &str) -> Vec<GlyphCluster> {
    let mut byte_starts = infos
        .iter()
        .map(|info| info.cluster as usize)
        .collect::<Vec<_>>();
    byte_starts.push(text.len());
    byte_starts.sort_unstable();
    byte_starts.dedup();

    let mut clusters = Vec::new();
    let mut glyph_start = 0usize;
    while glyph_start < infos.len() {
        let cluster_byte = infos[glyph_start].cluster as usize;
        let mut glyph_end = glyph_start + 1;
        while glyph_end < infos.len() && infos[glyph_end].cluster as usize == cluster_byte {
            glyph_end += 1;
        }
        let byte_end = byte_starts
            .iter()
            .copied()
            .find(|candidate| *candidate > cluster_byte)
            .unwrap_or(text.len());
        clusters.push(GlyphCluster {
            glyph_start: glyph_start as u32,
            glyph_end: glyph_end as u32,
            char_start: text[..cluster_byte].chars().count() as u32,
            char_end: text[..byte_end].chars().count() as u32,
        });
        glyph_start = glyph_end;
    }
    clusters
}

fn best_caller_face(
    db: &fontdb::Database,
    ids: &[fontdb::ID],
    weight: fontdb::Weight,
    style: fontdb::Style,
) -> Option<fontdb::ID> {
    const CANDIDATE_FAMILY: &str = "__rdocx_caller_candidate__";

    let mut candidates = fontdb::Database::new();
    let mut candidate_ids = Vec::with_capacity(ids.len());
    for id in ids.iter().rev() {
        let mut face = db.face(*id)?.clone();
        for (family, _) in &mut face.families {
            CANDIDATE_FAMILY.clone_into(family);
        }
        let candidate_id = candidates.push_face_info(face);
        candidate_ids.push((candidate_id, *id));
    }

    let selected = candidates.query(&fontdb::Query {
        families: &[fontdb::Family::Name(CANDIDATE_FAMILY)],
        weight,
        style,
        stretch: fontdb::Stretch::Normal,
    })?;
    candidate_ids
        .into_iter()
        .find_map(|(candidate, original)| (candidate == selected).then_some(original))
}

// The immutable process base registers built-in metadata only. Selected
// bytes come from the built-in source registry in `bundled_fonts`.
static BUNDLED_FONT_DATABASE: OnceLock<fontdb::Database> = OnceLock::new();

#[cfg(feature = "system-fonts")]
fn normal_font_database() -> &'static fontdb::Database {
    NORMAL_FONT_DATABASE.get_or_init(|| {
        let mut database = bundled_font_database();
        database.load_system_fonts();
        #[cfg(test)]
        SYSTEM_FONT_DISCOVERY_RUNS.fetch_add(1, Ordering::Relaxed);
        database
    })
}

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
const WORD_OFFICE_CORE_SYSTEM_DUPLICATES: [&str; 15] = [
    "arial.ttf",
    "arialbd.ttf",
    "arialbi.ttf",
    "ariali.ttf",
    "ariblk.ttf",
    "times.ttf",
    "timesbd.ttf",
    "timesbi.ttf",
    "timesi.ttf",
    "verdana.ttf",
    "verdana bold.ttf",
    "verdana italic.ttf",
    "verdana bold italic.ttf",
    "comicsansmsbold.ttf",
    "trebuchetmsbolditalic.ttf",
];

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
const WORD_OFFICE_PUA_SYMBOL_FILES: [&str; 5] = [
    "symbol.ttf",
    "wingdings.ttf",
    "wingdings 2.ttf",
    "wingdings 3.ttf",
    "webdings.ttf",
];

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
fn load_word_office_fonts(database: &mut fontdb::Database, directory: &Path) {
    let Ok(entries) = std::fs::read_dir(directory) else {
        return;
    };
    let mut font_files: Vec<(String, PathBuf)> = entries
        .filter_map(|entry| entry.ok())
        .filter_map(|entry| {
            let path = entry.path();
            if !path.is_file() {
                return None;
            }
            let ext = path.extension()?.to_str()?;
            if !ext.eq_ignore_ascii_case("ttf") && !ext.eq_ignore_ascii_case("ttc") {
                return None;
            }
            let name = entry.file_name().to_str()?.to_owned();
            Some((name, path))
        })
        .collect();
    font_files.sort_by(|(a_name, _), (b_name, _)| {
        a_name
            .to_ascii_lowercase()
            .cmp(&b_name.to_ascii_lowercase())
            .then_with(|| a_name.cmp(b_name))
    });

    let mut symbol_paths: Vec<PathBuf> = Vec::new();
    for (name, path) in font_files {
        let lower = name.to_ascii_lowercase();
        if WORD_OFFICE_CORE_SYSTEM_DUPLICATES.contains(&lower.as_str()) {
            continue;
        }
        if WORD_OFFICE_PUA_SYMBOL_FILES.contains(&lower.as_str()) {
            symbol_paths.push(path);
            continue;
        }
        // Keep the ordinary fallback database when an individual face is unreadable.
        let _ = database.load_font_file(&path);
    }

    // macOS system Symbol and Wingdings/Webdings faces omit the Unicode BMP PUA
    // `(0,3,4)` subtable that Word's Office DFonts carry. Rebuild the database
    // without removed faces so `fontdb`'s internal `SlotMap` stays append-only
    // and never leaves free slots ahead of later embedded or caller loads.
    let mut replacement_families: Vec<String> = Vec::new();
    let mut replacement_faces: Vec<fontdb::FaceInfo> = Vec::new();
    for path in symbol_paths {
        let mut staged = fontdb::Database::new();
        if staged.load_font_file(&path).is_err() || staged.is_empty() {
            continue;
        }
        replacement_families.extend(
            staged
                .faces()
                .flat_map(|face| face.families.iter().map(|(name, _)| name.clone())),
        );
        replacement_faces.extend(staged.faces().cloned());
    }
    if !replacement_faces.is_empty() {
        let mut compacted = fontdb::Database::new();
        for face in database.faces() {
            let replaced = face.families.iter().any(|(name, _)| {
                replacement_families
                    .iter()
                    .any(|replacement| name.eq_ignore_ascii_case(replacement))
            });
            if !replaced {
                compacted.push_face_info(face.clone());
            }
        }
        for face in replacement_faces {
            compacted.push_face_info(face);
        }
        *database = compacted;
    }
}

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
const WORD_ARIAL_FAMILY_ALIASES: [&str; 4] = [
    "ArialMT",
    "Arial-BoldMT",
    "Arial-ItalicMT",
    "Arial-BoldItalicMT",
];

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
fn add_word_arial_family_aliases(database: &mut fontdb::Database) {
    // Word treats these four face names as requests for the full Arial family.
    // The query still uses the run's weight and style.
    let faces: Vec<_> = database
        .faces()
        .filter(|face| face.families.iter().any(|(family, _)| family == "Arial"))
        .cloned()
        .collect();
    for mut face in faces {
        face.families.extend(
            WORD_ARIAL_FAMILY_ALIASES
                .map(|name| (name.to_owned(), ttf_parser::Language::English_UnitedStates)),
        );
        database.push_face_info(face);
    }
}

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
fn add_word_times_family_aliases(database: &mut fontdb::Database) {
    // On macOS, `/System/Library/Fonts/Times.ttc` has inflated OS/2 win metrics
    // (20.4 pt at 12 pt vs 13.3 pt for Times New Roman) and omits the bold
    // fsSelection bit on Times-Bold. Mac Word resolves OOXML `Times` to
    // `Times New Roman`, so rebuild the database without macOS `Times` faces
    // and append `"Times"` in place to each `Times New Roman` face. Rebuilding
    // into a fresh `Database` keeps `fontdb`'s internal `SlotMap` append-only
    // so later embedded or caller loads never reuse interior slots.
    let has_tnr = database.faces().any(|face| {
        face.families
            .iter()
            .any(|(family, _)| family == "Times New Roman")
    });
    if !has_tnr {
        return;
    }
    let mut compacted = fontdb::Database::new();
    for face in database.faces() {
        let is_tnr = face
            .families
            .iter()
            .any(|(family, _)| family == "Times New Roman");
        let is_times = face.families.iter().any(|(family, _)| family == "Times");
        if is_times && !is_tnr {
            continue;
        }
        let mut cloned = face.clone();
        if is_tnr && !is_times {
            cloned.families.push((
                "Times".to_owned(),
                ttf_parser::Language::English_UnitedStates,
            ));
        }
        compacted.push_face_info(cloned);
    }
    *database = compacted;
}

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
const WORD_OFFICE_SUBFAMILY_ALIASES: [(&str, u16, &str); 23] = [
    ("Calibri", 300, "Calibri Light"),
    ("Aptos", 300, "Aptos Light"),
    ("Aptos", 600, "Aptos SemiBold"),
    ("Aptos", 800, "Aptos ExtraBold"),
    ("Aptos", 900, "Aptos Black"),
    ("DengXian", 300, "DengXian Light"),
    ("DengXian", 300, "等线 Light"),
    ("Dubai", 300, "Dubai Light"),
    ("Dubai", 500, "Dubai Medium"),
    ("Malgun Gothic", 300, "Malgun Gothic Semilight"),
    ("Microsoft YaHei", 290, "Microsoft YaHei Light"),
    ("Microsoft YaHei UI", 290, "Microsoft YaHei UI Light"),
    ("Yu Gothic", 300, "Yu Gothic Light"),
    ("Yu Gothic", 300, "游ゴシック Light"),
    ("Yu Gothic", 500, "Yu Gothic Medium"),
    ("Yu Gothic", 500, "游ゴシック Medium"),
    ("Yu Gothic UI", 300, "Yu Gothic UI Light"),
    ("Yu Gothic UI", 350, "Yu Gothic UI Semilight"),
    ("Yu Gothic UI", 600, "Yu Gothic UI Semibold"),
    ("Yu Mincho", 300, "Yu Mincho Light"),
    ("Yu Mincho", 300, "游明朝 Light"),
    ("Yu Mincho", 600, "Yu Mincho Demibold"),
    ("Yu Mincho", 600, "游明朝 Demibold"),
];

#[cfg(all(target_os = "macos", feature = "system-fonts"))]
fn add_word_office_subfamily_aliases(database: &mut fontdb::Database) {
    // Office DFonts ship several weight subfamilies whose OpenType Name ID 16
    // (typographic family, indexed by `fontdb`) differs from legacy Name ID 1
    // (written into OOXML `w:rFonts`, e.g. `Calibri Light`, `Aptos Light`,
    // `Yu Gothic Light`). Register each loaded subfamily under its Name ID 1
    // family at normal weight without colliding with the base family.
    for &(base_family, weight, alias_family) in &WORD_OFFICE_SUBFAMILY_ALIASES {
        let faces: Vec<_> = database
            .faces()
            .filter(|face| {
                face.weight == fontdb::Weight(weight)
                    && face
                        .families
                        .iter()
                        .any(|(family, _)| family.eq_ignore_ascii_case(base_family))
            })
            .cloned()
            .collect();
        for mut face in faces {
            let already_registered = database.faces().any(|existing| {
                existing.style == face.style
                    && existing.weight == fontdb::Weight::NORMAL
                    && existing
                        .families
                        .iter()
                        .any(|(family, _)| family.eq_ignore_ascii_case(alias_family))
            });
            if already_registered {
                continue;
            }
            face.families = vec![(
                alias_family.to_owned(),
                ttf_parser::Language::English_UnitedStates,
            )];
            face.weight = fontdb::Weight::NORMAL;
            database.push_face_info(face);
        }
    }
}

fn bundled_font_database() -> fontdb::Database {
    BUNDLED_FONT_DATABASE
        .get_or_init(|| {
            let mut db = fontdb::Database::new();
            crate::bundled_fonts::register_bundled_faces(&mut db);
            #[cfg(test)]
            tests::FX300_BUNDLED_REGISTRATIONS.fetch_add(db.len(), Ordering::Relaxed);
            db
        })
        .clone()
}

/// Whether `owner` is the exact borrowed byte view of face `id`'s current
/// Binary source. Address and length together identify that one allocation.
fn binary_source_owns_bytes(db: &fontdb::Database, id: fontdb::ID, owner: &Arc<[u8]>) -> bool {
    if owner.is_empty() {
        return false;
    }
    let Some(face) = db.face(id) else {
        return false;
    };
    match &face.source {
        fontdb::Source::Binary(source) => {
            let bytes = source.as_ref().as_ref();
            std::ptr::eq(bytes.as_ptr(), owner.as_ptr()) && bytes.len() == owner.len()
        }
        #[allow(unreachable_patterns)]
        _ => false,
    }
}

fn font_data_for_face(
    db: &fontdb::Database,
    id: fontdb::ID,
    memory_face_data: &mut HashMap<fontdb::ID, Arc<[u8]>>,
) -> Option<(Arc<[u8]>, u32)> {
    let face = db.face(id)?;
    let face_index = face.index;
    match &face.source {
        fontdb::Source::Binary(data) => match memory_face_data.get(&id) {
            Some(data) => Some((Arc::clone(data), face_index)),
            None => {
                // Collection faces share one original source allocation. Match
                // source identity rather than copying identical bytes per face.
                let shared = db.faces().find_map(|other| match &other.source {
                    fontdb::Source::Binary(source) if Arc::ptr_eq(source, data) => {
                        memory_face_data.get(&other.id).cloned()
                    }
                    _ => None,
                });
                // A registered built-in source shares its one process owner.
                let bundled = || {
                    crate::bundled_fonts::registered_bundled_ordinal(data)
                        .and_then(crate::bundled_fonts::bundled_font_source)
                };
                let data: Arc<[u8]> = shared.or_else(bundled).unwrap_or_else(|| {
                    #[cfg(test)]
                    tests::FX300_SELECTED_COPY_BYTES
                        .fetch_add(data.as_ref().as_ref().len(), Ordering::Relaxed);
                    #[cfg(test)]
                    tests::FX301_SELECTED_COPY_BYTES
                        .with(|bytes| bytes.set(bytes.get() + data.as_ref().as_ref().len()));
                    Arc::from(data.as_ref().as_ref().to_vec())
                });
                memory_face_data.insert(id, Arc::clone(&data));
                Some((data, face_index))
            }
        },
        #[cfg(feature = "system-fonts")]
        fontdb::Source::File(path) => shared_file_font_bytes(path).map(|data| (data, face_index)),
        // A source that fontdb features enabled elsewhere in the build add,
        // such as `memmap`'s shared file, read through fontdb itself.
        #[allow(unreachable_patterns)]
        _ => db.with_face_data(id, |data, index| (Arc::from(data), index)),
    }
}

#[cfg(feature = "system-fonts")]
fn shared_file_font_bytes(path: &Path) -> Option<Arc<[u8]>> {
    let cache = FILE_FONT_CACHE.get_or_init(|| Mutex::new(FileFontCache::new()));
    shared_file_font_bytes_from_cache(cache, path)
}

#[cfg(feature = "system-fonts")]
fn shared_file_font_bytes_from_cache(
    cache_lock: &Mutex<FileFontCache>,
    path: &Path,
) -> Option<Arc<[u8]>> {
    let identity = std::fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    let mut cache = match cache_lock.lock() {
        Ok(cache) => cache,
        Err(poisoned) => {
            let mut cache = poisoned.into_inner();
            cache.clear();
            cache_lock.clear_poison();
            cache
        }
    };
    if let Some(index) = cache
        .entries
        .iter()
        .position(|(candidate, _, _)| candidate == &identity)
    {
        let entry = cache.entries.remove(index).expect("cache index exists");
        let bytes = Arc::clone(&entry.1);
        cache.entries.push_back(entry);
        return Some(bytes);
    }

    let bytes: Arc<[u8]> = Arc::from(std::fs::read(&identity).ok()?);
    cache_file_font_bytes(&mut cache, identity, bytes)
}

#[cfg(feature = "system-fonts")]
fn cache_file_font_bytes(
    cache: &mut FileFontCache,
    identity: PathBuf,
    bytes: Arc<[u8]>,
) -> Option<Arc<[u8]>> {
    let entry_bytes = std::mem::size_of::<(PathBuf, Arc<[u8]>, usize)>()
        .saturating_add(identity.as_os_str().len())
        .saturating_add(bytes.len());
    if entry_bytes <= FILE_FONT_CACHE_MAX_BYTES {
        while cache.entries.len() >= FILE_FONT_CACHE_MAX_ENTRIES
            || cache.bytes.saturating_add(entry_bytes) > FILE_FONT_CACHE_MAX_BYTES
        {
            let Some((_, _, evicted_bytes)) = cache.entries.pop_front() else {
                break;
            };
            cache.bytes = cache.bytes.saturating_sub(evicted_bytes);
        }
        cache.bytes += entry_bytes;
        cache
            .entries
            .push_back((identity, Arc::clone(&bytes), entry_bytes));
    }
    Some(bytes)
}

/// Normalize requested Google/web sans families whose missing system-mode
/// substitutes have materially different vertical line metrics from the true
/// face that Word uses on systems with the web font installed.
fn substituted_web_sans_key(requested_family: &str) -> Option<&'static str> {
    let trimmed = requested_family.trim();
    let base = strip_any_weight_style_suffix(trimmed)
        .map(|(base, _, _)| base.trim())
        .unwrap_or(trimmed);
    match base.to_ascii_lowercase().as_str() {
        "roboto" => Some("roboto"),
        "source sans pro" | "source sans 3" => Some("source sans pro"),
        "poppins" => Some("poppins"),
        "lato" => Some("lato"),
        "open sans" => Some("open sans"),
        "dm sans" => Some("dm sans"),
        _ => None,
    }
}

/// Published SFNT vertical metrics for substituted Google/web sans families,
/// scaled to the substitute face's `units_per_em` with half-up rounding.
fn substituted_web_sans_word_line_units(key: &'static str, units_per_em: u16) -> WordLineUnits {
    let (src_upem, src_ascent, src_descent, src_leading): (u64, u64, u64, u64) = match key {
        "roboto" => (2048, 1900, 500, 0),
        "source sans pro" => (1000, 984, 273, 0),
        "poppins" => (1000, 1050, 350, 100),
        "lato" => (2000, 1974, 426, 0),
        "open sans" => (2048, 2189, 600, 0),
        "dm sans" => (1000, 992, 310, 0),
        _ => unreachable!("substituted_web_sans_key only returns known calibrated keys"),
    };
    let dst_upem = u64::from(units_per_em);
    let scale = |v: u64| -> i32 { ((v * dst_upem + src_upem / 2) / src_upem) as i32 };
    WordLineUnits {
        ascent: scale(src_ascent),
        descent: scale(src_descent),
        leading: scale(src_leading),
        own_split: None,
        cjk: false,
    }
}

/// Map common Word font names to metric-compatible alternatives.
/// Returns a list of candidate names to try (including the original).
///
/// Priority: original font → metric-compatible open-source clone → generic fallback.
/// Carlito is metric-compatible with Calibri, Caladea with Cambria,
/// Liberation Sans/Serif/Mono with Arial/Times New Roman/Courier New.
fn map_font_name(name: &str) -> &[&str] {
    match name.trim().to_ascii_lowercase().as_str() {
        "calibri" => &["Calibri", "Carlito"],
        "calibri light" => &["Calibri Light", "Carlito"],
        "aptos" => &["Aptos", "Carlito", "Liberation Sans"],
        "aptos display" => &["Aptos Display", "Aptos", "Carlito", "Liberation Sans"],
        "aptos narrow" => &["Aptos Narrow", "Aptos", "Carlito", "Liberation Sans"],
        "cambria" => &["Cambria", "Caladea", "Liberation Serif"],
        "cambria math" => &["Cambria Math", "Cambria", "Caladea", "Liberation Serif"],
        "constantia" => &["Constantia", "Caladea", "Liberation Serif"],
        "corbel" => &["Corbel", "Carlito", "Liberation Sans"],
        "candara" => &["Candara", "Carlito", "Liberation Sans"],
        "arial" => &["Arial", "Liberation Sans", "Helvetica"],
        "arial unicode ms" | "arialunicodems" | "arial unicode" => {
            &["Arial Unicode MS", "Arial", "Carlito", "Liberation Sans"]
        }
        "arial narrow" => &["Arial Narrow", "Carlito", "Liberation Sans"],
        "helvetica" => &["Helvetica", "Liberation Sans", "Arial"],
        "helvetica neue" => &[
            "Helvetica Neue",
            "Helvetica",
            "Arial",
            "Carlito",
            "Liberation Sans",
        ],
        "times new roman" => &["Times New Roman", "Liberation Serif", "Times"],
        "timesnewroman" | "timesnewromanpsmt" | "timesnewromanps" | "times new roman ps" => {
            &["Times New Roman", "Liberation Serif", "Times"]
        }
        "times" => &["Times", "Liberation Serif", "Times New Roman"],
        "courier new" => &["Courier New", "Liberation Mono", "Courier"],
        "courier" => &["Courier", "Liberation Mono", "Courier New"],
        "consolas" => &["Consolas", "Liberation Mono", "DejaVu Sans Mono"],
        "segoe ui" => &["Segoe UI", "Selawik", "Carlito", "Liberation Sans"],
        "roboto" => &["Roboto", "Arial", "Helvetica", "Carlito", "Liberation Sans"],
        "fs jack" => &["FS Jack", "Calibri", "Carlito", "Arial", "Liberation Sans"],
        "poppins" => &[
            "Poppins",
            "Avenir Next",
            "Avenir",
            "Arial",
            "Carlito",
            "Liberation Sans",
        ],
        "ubuntu" => &["Ubuntu", "Arial", "Helvetica", "Carlito", "Liberation Sans"],
        "open sans" => &[
            "Open Sans",
            "Avenir",
            "Avenir Next",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "source sans pro" | "source sans 3" => &[
            "Source Sans Pro",
            "Source Sans 3",
            "Aptos",
            "Carlito",
            "Arial",
            "Liberation Sans",
        ],
        "lato" => &[
            "Lato",
            "Aptos",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "montserrat" => &[
            "Montserrat",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "inter" => &[
            "Inter",
            "Cambria",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "noto sans" => &["Noto Sans", "Carlito", "Arial", "Liberation Sans"],
        "dm sans" => &[
            "DM Sans",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "public sans" => &[
            "Public Sans",
            "Arial",
            "Helvetica",
            "Carlito",
            "Liberation Sans",
        ],
        "stencil std" => &[
            "Stencil Std",
            "Impact",
            "Stencil",
            "Arial",
            "Carlito",
            "Liberation Sans",
        ],
        "proxima nova" => &[
            "Proxima Nova",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "avenir" => &[
            "Avenir",
            "Avenir Next",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "avenir next" => &[
            "Avenir Next",
            "Avenir",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "myriad pro" => &[
            "Myriad Pro",
            "Segoe UI",
            "Selawik",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "frutiger" => &[
            "Frutiger",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "gill sans" => &[
            "Gill Sans",
            "Carlito",
            "Arial",
            "Helvetica",
            "Liberation Sans",
        ],
        "lucida grande" => &[
            "Lucida Grande",
            "Lucida Sans Unicode",
            "Arial",
            "Carlito",
            "Liberation Sans",
        ],
        "lucida sans" => &[
            "Lucida Sans",
            "Lucida Sans Unicode",
            "Lucida Grande",
            "Arial",
            "Carlito",
            "Liberation Sans",
        ],
        "minion pro" => &[
            "Minion Pro",
            "Times New Roman",
            "Caladea",
            "Liberation Serif",
        ],
        "baskerville" => &[
            "Baskerville",
            "Times New Roman",
            "Caladea",
            "Liberation Serif",
        ],
        "didot" => &["Didot", "Times New Roman", "Caladea", "Liberation Serif"],
        "garamond premr pro" => &[
            "Garamond Premr Pro",
            "Garamond",
            "Times New Roman",
            "Caladea",
            "Liberation Serif",
        ],
        "tahoma" => &["Tahoma", "Liberation Sans", "Helvetica"],
        "verdana" => &["Verdana", "Liberation Sans", "DejaVu Sans"],
        "georgia" => &["Georgia", "Gelasio", "Caladea", "Liberation Serif"],
        "palatino linotype" => &["Palatino Linotype", "Palatino", "Liberation Serif"],
        "palatino" => &["Palatino", "Liberation Serif", "Caladea"],
        "book antiqua" => &["Book Antiqua", "Palatino", "Liberation Serif"],
        "bookman old style" => &["Bookman Old Style", "Liberation Serif", "Caladea"],
        "garamond" => &["Garamond", "Caladea", "Liberation Serif"],
        "eb garamond" => &["EB Garamond", "Caladea", "Liberation Serif"],
        "trebuchet ms" => &["Trebuchet MS", "Liberation Sans", "DejaVu Sans"],
        "impact" => &["Impact", "Liberation Sans", "Arial"],
        "comic sans ms" => &["Comic Sans MS", "Liberation Sans", "DejaVu Sans"],
        "symbol" => &["Symbol", "DejaVu Sans"],
        "wingdings" => &["Wingdings", "Symbol"],
        "kaiti tc" | "楷體-繁" => &[
            "Kaiti TC",
            "Microsoft JhengHei",
            "BiauKai",
            "PingFang TC",
            "Heiti TC",
            "KaiTi",
        ],
        "dfkai-sb" | "標楷體" | "kaiti" | "kaiti sc" | "楷体" | "楷体_gb2312" => &[
            "Kaiti TC", "Kaiti SC", "KaiTi", "STKaiti", "BiauKai", "Heiti TC", "PMingLiU",
            "Heiti SC",
        ],
        "weibei sc" | "weibei tc" => &["Weibei SC", "Weibei TC", "Heiti SC", "Heiti TC", "KaiTi"],
        "microsoft jhenghei" | "microsoftjhenghei" | "微軟正黑體" | "microsoft jhenghei ui" => {
            &[
                "Microsoft JhengHei",
                "PingFang TC",
                "Heiti TC",
                "Hiragino Sans",
            ]
        }
        "游ゴシック" | "yu gothic" => &["Yu Gothic", "YuGothic", "Hiragino Sans"],
        "游ゴシック light" | "yu gothic light" => {
            &["Yu Gothic Light", "Yu Gothic", "YuGothic", "Hiragino Sans"]
        }
        "游明朝" | "yu mincho" => &["Yu Mincho", "YuMincho", "MS Mincho", "Songti SC", "STSong"],
        "游明朝 light" | "yu mincho light" => &[
            "Yu Mincho Light",
            "Yu Mincho",
            "YuMincho",
            "MS Mincho",
            "Songti SC",
            "STSong",
        ],
        "ＭＳ ゴシック" | "ｍｓ ゴシック" | "ms gothic" => {
            &["MS Gothic", "Hiragino Sans"]
        }
        "ＭＳ Ｐゴシック" | "ｍｓ ｐゴシック" | "ms pgothic" => {
            &["MS PGothic", "MS Gothic", "Hiragino Sans"]
        }
        "ＭＳ 明朝" | "ｍｓ 明朝" | "ms mincho" => {
            &["MS Mincho", "Yu Mincho", "Songti SC", "STSong"]
        }
        "ＭＳ Ｐ明朝" | "ｍｓ ｐ明朝" | "ms pmincho" => &[
            "MS PMincho",
            "MS Mincho",
            "Yu Mincho",
            "Songti SC",
            "STSong",
        ],
        "hiraminpron-w3"
        | "hiraminpron-w6"
        | "hiragino mincho pron"
        | "hiragino mincho pron w3"
        | "hiragino mincho pron w6"
        | "ヒラギノ明朝 pron"
        | "ヒラギノ明朝 pron w3"
        | "ヒラギノ明朝 pron w6"
        | "mincho" => &["Yu Mincho", "MS Mincho", "Songti SC", "STSong"],
        "メイリオ" | "meiryo" => &["Meiryo", "Hiragino Sans"],
        "等线" | "dengxian" => &["DengXian", "PingFang SC", "Heiti SC"],
        "等线 light" | "dengxian light" => &["DengXian Light", "DengXian", "PingFang SC"],
        "宋体" | "simsun" => &["SimSun", "Songti SC", "STSong"],
        "新宋体" | "nsimsun" => &["NSimSun", "SimSun", "Songti SC", "STSong"],
        "黑体" | "simhei" => &["SimHei", "Heiti SC", "STHeiti", "PingFang SC"],
        "微软雅黑" | "microsoft yahei" => &["Microsoft YaHei", "PingFang SC", "Heiti SC"],
        "仿宋" | "仿宋_gb2312" | "fangsong" | "fangsong_gb2312" => {
            &["FangSong", "STFangsong", "Songti SC"]
        }
        "新細明體" | "pmingliu" => &["PMingLiU", "MingLiU", "Songti TC"],
        "細明體" | "mingliu" => &["MingLiU", "PMingLiU", "Songti TC"],
        "맑은 고딕" | "malgun gothic" => &["Malgun Gothic", "Apple SD Gothic Neo"],
        "바탕" | "batang" => &["Batang", "AppleMyungjo"],
        "굴림" | "gulim" => &["Gulim", "Apple SD Gothic Neo"],
        _ => &[],
    }
}

fn is_rtl_script_char(ch: char) -> bool {
    matches!(
        ch as u32,
        0x0590..=0x08FF | 0xFB1D..=0xFDFF | 0xFE70..=0xFEFC
    )
}

/// Characters that must never trigger glyph-coverage font fallback: whitespace,
/// control characters, soft hyphen, zero-width/bidi format scalars (including
/// U+FEFF BOM), and variation selectors.
fn is_ignorable_for_coverage(ch: char) -> bool {
    ch.is_whitespace()
        || ch.is_control()
        || matches!(
            ch,
            '\u{00AD}' | '\u{200B}'..='\u{200F}' | '\u{2060}' | '\u{FE00}'..='\u{FE0F}' | '\u{FEFF}'
        )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::Color;
    use crate::bundled_fonts::bundled_font_data;

    pub(super) static FX300_BUNDLED_REGISTRATIONS: AtomicUsize = AtomicUsize::new(0);
    pub(super) static FX300_SELECTED_COPY_BYTES: AtomicUsize = AtomicUsize::new(0);
    thread_local! {
        /// Bytes of the unseeded fallback copy in `font_data_for_face`, seen by
        /// this test thread only. Built-in faces share their process owner and
        /// never reach it.
        pub(super) static FX301_SELECTED_COPY_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static FX300_TRACE_ENABLED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        pub(super) static FX300_SHAPING_TRACE: std::cell::RefCell<Vec<(usize, bool)>> = const { std::cell::RefCell::new(Vec::new()) };
        pub(super) static FX300_ICU_CALLS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static FX300_FAIL_INDEX_RESERVE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        pub(super) static FX300_INDEX_RESERVE_ERRORS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static FX300_INDEX_BUILD_ROWS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static FX300_INDEX_SORT_COMPARISONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
        pub(super) static FX300_INDEX_SEARCH_COMPARISONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    #[test]
    fn fx301_caller_font_registration_seeds_selected_face_owner() {
        let carlito: &[u8] = include_bytes!("../fonts/Carlito-Regular.ttf");
        let caladea: &[u8] = include_bytes!("../fonts/Caladea-Regular.ttf");
        let gelasio: &[u8] = include_bytes!("../fonts/Gelasio-Regular.ttf");
        FX301_SELECTED_COPY_BYTES.with(|bytes| bytes.set(0));
        // Constructor registration: exact bytes, face and priority first.
        let mut manager = FontManager::new_with_fonts(vec![("Caller".into(), carlito.to_vec())]);
        let constructor = manager.resolve_font(Some("Caller"), false, false).unwrap();
        let constructor_data = manager.font_data(constructor).unwrap();
        assert_eq!(constructor_data.data.as_ref(), carlito);
        assert_eq!(constructor_data.face_index, 0);
        // Old selection copied the registered caller payload again.
        assert_eq!(FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get), 0);

        // Additional registration shares the caller's own owner.
        let extra: Arc<[u8]> = Arc::from(caladea);
        let files = [FontFile {
            family: "Extra".into(),
            data: Arc::clone(&extra),
        }];
        assert!(manager.load_additional_fonts(&files));
        let added = manager.resolve_font(Some("Extra"), false, false).unwrap();
        let held = manager.font_data(added).unwrap();
        assert_eq!(held.data.as_ref(), caladea);
        assert_eq!(FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get), 0);
        assert!(Arc::ptr_eq(&held.data, &extra));
        // The constructor row survived that rebuild with its base source.
        let constructor = manager.resolve_font(Some("Caller"), false, false).unwrap();
        assert_eq!(
            manager.font_data(constructor).unwrap().data.as_ref(),
            carlito
        );
        assert_eq!(FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get), 0);

        // A registered caller left unused by one layout keeps its row.
        manager.begin_layout();
        manager.resolve_font(Some("Caller"), false, false).unwrap();
        manager.retain_current_fonts();
        let added = manager.resolve_font(Some("Extra"), false, false).unwrap();
        assert!(Arc::ptr_eq(&manager.font_data(added).unwrap().data, &extra));
        assert_eq!(FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get), 0);

        // An equal-value new allocation is the existing no-op.
        let equal = [FontFile {
            family: "Extra".into(),
            data: Arc::from(caladea),
        }];
        assert!(!manager.load_additional_fonts(&equal));
        // A replaced source never returns the old payload, and the held
        // result keeps its own owner.
        let replaced = [FontFile {
            family: "Extra".into(),
            data: Arc::from(gelasio),
        }];
        assert!(manager.load_additional_fonts(&replaced));
        let added = manager.resolve_font(Some("Extra"), false, false).unwrap();
        let current = manager.font_data(added).unwrap();
        assert_eq!(current.data.as_ref(), gelasio);
        assert!(Arc::ptr_eq(&current.data, &replaced[0].data));
        assert_eq!(held.data.as_ref(), caladea);
        drop(files);
        assert_eq!(Arc::strong_count(&extra), 2, "held result and local only");
        assert_eq!(FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get), 0);

        // An unrelated manager's colliding IDs grant nothing.
        let other = FontManager::new_with_fonts(vec![("Caller".into(), caladea.to_vec())]);
        let first = manager.db.faces().next().unwrap().id;
        assert!(!binary_source_owns_bytes(&other.db, first, &extra));
        assert!(!binary_source_owns_bytes(
            &manager.db,
            first,
            &Arc::from(&[][..])
        ));
    }

    fn fx300_assert_shape(actual: &ShapedText, expected: &ShapedText) {
        assert_eq!(actual.glyph_ids, expected.glyph_ids);
        assert_eq!(actual.advances, expected.advances);
        assert_eq!(actual.width.to_bits(), expected.width.to_bits());
    }

    #[test]
    fn fx300_bundled_base_and_selected_owners_preserve_isolated_sources() {
        const NAME: &str =
            "font::tests::fx300_bundled_base_and_selected_owners_preserve_isolated_sources";
        const GUARD: &str = "OXML_FX300_COLD_FONT_CHILD";
        if std::env::var_os(GUARD).as_deref() != Some(std::ffi::OsStr::new("1")) {
            let executable = std::env::current_exe().unwrap();
            let directory =
                std::env::temp_dir().join(format!("fx300-font-cold-{}", std::process::id()));
            std::fs::create_dir(&directory).expect("fresh cold-child output directory, no retry");
            let stdout_path = directory.join("child.stdout");
            let stderr_path = directory.join("child.stderr");
            let stdout = std::fs::OpenOptions::new()
                .write(true)
                .create_new(true)
                .open(&stdout_path)
                .unwrap();
            let stderr = std::fs::OpenOptions::new()
                .write(true)
                .create_new(true)
                .open(&stderr_path)
                .unwrap();
            let argv = ["--exact", NAME, "--nocapture", "--test-threads=1"];
            let mut child = std::process::Command::new(&executable)
                .args(argv)
                .env(GUARD, "1")
                .stdout(std::process::Stdio::from(stdout))
                .stderr(std::process::Stdio::from(stderr))
                .spawn()
                .unwrap();
            let pid = child.id();
            eprintln!(
                "FX300_COLD_CHILD pid={pid} executable={executable:?} argv={argv:?} stdout={stdout_path:?} stderr={stderr_path:?}"
            );
            let status = child.wait().unwrap();
            std::fs::write(
                directory.join("child-result.txt"),
                format!("pid={pid}\nexecutable={executable:?}\nargv={argv:?}\nstatus={status}\n"),
            )
            .unwrap();
            assert!(
                status.success(),
                "cold child {status}, retained at {directory:?}"
            );
            return;
        }
        assert_eq!(
            FX300_BUNDLED_REGISTRATIONS.load(Ordering::Relaxed),
            0,
            "actual cold product registration"
        );
        let sources = bundled_font_data();
        assert_eq!(sources.len(), 32);
        let bytes_total = sources.iter().map(|(_, data)| data.len()).sum::<usize>();
        let mut caller =
            FontManager::new_with_fonts(vec![("FX300 caller".into(), sources[0].1.to_vec())]);
        let caller_face = caller.db.faces().next().unwrap().id;
        let (caller_bytes, caller_index) =
            font_data_for_face(&caller.db, caller_face, &mut caller.memory_face_data).unwrap();
        assert_eq!(caller_bytes.as_ref(), sources[0].1);
        assert_eq!(caller_index, 0);
        assert_eq!(
            FX300_BUNDLED_REGISTRATIONS.load(Ordering::Relaxed),
            0,
            "caller-only lookup did not initialize bundled source"
        );
        FX300_SELECTED_COPY_BYTES.store(0, Ordering::Relaxed);
        let mut first = FontManager::new_deterministic().unwrap();
        let mut second = FontManager::new_deterministic().unwrap();
        // This independent primary-library reference is not a product base count.
        let mut reference = fontdb::Database::new();
        for (_, bytes) in &sources {
            reference.load_font_data(bytes.to_vec());
        }
        let first_faces = first.db.faces().cloned().collect::<Vec<_>>();
        let second_faces = second.db.faces().cloned().collect::<Vec<_>>();
        let reference_faces = reference.faces().cloned().collect::<Vec<_>>();
        assert_eq!(first_faces.len(), 32);
        assert_eq!(second_faces.len(), 32);
        assert_eq!(reference_faces.len(), 32);
        let mut ownership_misses = Vec::new();
        for (ordinal, (((a, b), expected), (_, raw))) in first_faces
            .iter()
            .zip(&second_faces)
            .zip(&reference_faces)
            .zip(&sources)
            .enumerate()
        {
            for actual in [a, b] {
                assert_eq!(
                    (
                        actual.id,
                        actual.index,
                        &actual.families,
                        &actual.post_script_name,
                        actual.style,
                        actual.weight,
                        actual.stretch,
                        actual.monospaced
                    ),
                    (
                        expected.id,
                        expected.index,
                        &expected.families,
                        &expected.post_script_name,
                        expected.style,
                        expected.weight,
                        expected.stretch,
                        expected.monospaced
                    )
                );
            }
            // Without system fonts, fontdb's Source has only the Binary variant.
            #[allow(irrefutable_let_patterns)]
            let (fontdb::Source::Binary(a_source), fontdb::Source::Binary(b_source)) =
                (&a.source, &b.source)
            else {
                panic!("bundled source must be Binary");
            };
            assert_eq!(a_source.as_ref().as_ref(), *raw);
            assert_eq!(b_source.as_ref().as_ref(), *raw);
            let (a_bytes, a_index) =
                font_data_for_face(&first.db, a.id, &mut first.memory_face_data).unwrap();
            let (b_bytes, b_index) =
                font_data_for_face(&second.db, b.id, &mut second.memory_face_data).unwrap();
            assert_eq!((a_bytes.as_ref(), a_index), (*raw, expected.index));
            assert_eq!((b_bytes.as_ref(), b_index), (*raw, expected.index));
            let again = font_data_for_face(&first.db, a.id, &mut first.memory_face_data)
                .unwrap()
                .0;
            assert!(Arc::ptr_eq(&a_bytes, &again));
            assert!(
                !Arc::ptr_eq(&a_bytes, &caller_bytes),
                "independent caller Binary is not a bundled owner"
            );
            if !Arc::ptr_eq(a_source, b_source) || !Arc::ptr_eq(&a_bytes, &b_bytes) {
                ownership_misses.push(ordinal);
            }
            eprintln!(
                "FX300_FONT_ROW ordinal={ordinal} id={:?} index={} families={:?} post_script_name={:?} style={:?} weight={:?} stretch={:?} monospaced={} bytes={}",
                a.id,
                a_index,
                a.families,
                a.post_script_name,
                a.style,
                a.weight,
                a.stretch,
                a.monospaced,
                raw.len()
            );
        }
        for family in [
            fontdb::Family::Serif,
            fontdb::Family::SansSerif,
            fontdb::Family::Cursive,
            fontdb::Family::Fantasy,
            fontdb::Family::Monospace,
        ] {
            assert_eq!(
                first.db.family_name(&family),
                reference.family_name(&family)
            );
            assert_eq!(
                second.db.family_name(&family),
                reference.family_name(&family)
            );
        }
        let registrations = FX300_BUNDLED_REGISTRATIONS.load(Ordering::Relaxed);
        let selected = FX300_SELECTED_COPY_BYTES.load(Ordering::Relaxed);
        let mut later_caller =
            FontManager::new_with_fonts(vec![("FX300 later caller".into(), sources[0].1.to_vec())]);
        let later_id = later_caller.db.faces().next().unwrap().id;
        assert_eq!(
            later_id, first_faces[0].id,
            "actual producer-returned ID collision premise"
        );
        let later_bytes = font_data_for_face(
            &later_caller.db,
            later_id,
            &mut later_caller.memory_face_data,
        )
        .unwrap()
        .0;
        assert_eq!(later_bytes.as_ref(), sources[0].1);
        assert!(
            !Arc::ptr_eq(
                &later_bytes,
                first.memory_face_data.get(&first_faces[0].id).unwrap()
            ),
            "equal bytes and reused face ID cannot grant built-in owner identity"
        );
        let overlay = FontFile {
            family: "FX300 overlay".into(),
            data: sources[1].1.to_vec().into(),
        };
        assert!(first.load_additional_fonts(std::slice::from_ref(&overlay)));
        assert_eq!(first.db.faces().count(), 33);
        assert_eq!(second.db.faces().count(), 32);
        let overlay_id = first
            .resolve_font(Some("FX300 overlay"), false, false)
            .unwrap();
        assert_eq!(
            first.font_data(overlay_id).unwrap().data.as_ref(),
            sources[1].1
        );
        assert!(
            first
                .load_embedded_fonts(&[(vec!["FX300 embedded".into()], Arc::from(sources[2].1))])
                .unwrap()
        );
        assert_eq!(first.db.faces().count(), 34);
        assert_eq!(second.db.faces().count(), 32);
        let embedded_id = first
            .resolve_font(Some("FX300 embedded"), false, false)
            .unwrap();
        assert_eq!(
            first.font_data(embedded_id).unwrap().data.as_ref(),
            sources[2].1
        );
        assert!(first.set_caller_aliases(&[("FX300 requested".into(), "FX300 overlay".into())]));
        let alias_id = first
            .resolve_font(Some("FX300 requested"), false, false)
            .unwrap();
        assert_eq!(
            first.font_data(alias_id).unwrap().data.as_ref(),
            sources[1].1
        );
        assert!(first.set_optional_gpos_pair_kerning_permission(Some(false)));
        assert_eq!(second.optional_gpos_pair_kerning_permission(), None);
        assert!(first.load_additional_fonts(&[]));
        assert!(first.load_embedded_fonts(&[]).unwrap());
        assert_eq!(first.db.faces().count(), 32);
        // Semantic and isolation assertions precede the intended owner/work RED.
        #[cfg(feature = "system-fonts")]
        {
            assert_eq!(SYSTEM_FONT_DISCOVERY_RUNS.load(Ordering::Relaxed), 0);
            let normal = FontManager::new();
            let normal_again = FontManager::new();
            assert_eq!(SYSTEM_FONT_DISCOVERY_RUNS.load(Ordering::Relaxed), 1);
            assert!(normal.db.faces().count() >= 32);
            assert_eq!(normal.db.faces().count(), normal_again.db.faces().count());
            assert_eq!(second.db.faces().count(), 32);
            assert_eq!(second.optional_gpos_pair_kerning_permission(), None);
        }
        eprintln!(
            "FX300_FONT_WORK registrations={registrations} selected_copy_bytes={selected} expected_selected={bytes_total} ownership_misses={ownership_misses:?}"
        );
        // F-X308 composition: selected built-in bytes are the decoded registry
        // owners shared with the public all-face API, so no selected copy runs.
        assert!(
            ownership_misses.is_empty() && registrations == 32 && selected == 0,
            "authentic process base/selected owners must be shared after semantic success"
        );
    }

    fn fx308_registry_initialized() -> bool {
        crate::bundled_fonts::tests::fx308_registry_initialized()
    }

    fn fx308_source(ordinal: usize) -> Option<Arc<[u8]>> {
        crate::bundled_fonts::bundled_font_source(ordinal)
    }

    /// Run `name` again in a fresh child process, so process roots start cold.
    /// Returns true inside the child.
    fn fx308_in_cold_child(name: &str, guard: &str) -> bool {
        if std::env::var_os(guard).as_deref() == Some(std::ffi::OsStr::new("1")) {
            return true;
        }
        let executable = std::env::current_exe().unwrap();
        let directory = std::env::temp_dir().join(format!(
            "fx308-cold-{}-{}",
            name.rsplit("::").next().unwrap(),
            std::process::id()
        ));
        std::fs::create_dir(&directory).expect("fresh cold-child output directory, no retry");
        let stdout_path = directory.join("child.stdout");
        let stderr_path = directory.join("child.stderr");
        let open = |path: &std::path::Path| {
            std::fs::OpenOptions::new()
                .write(true)
                .create_new(true)
                .open(path)
                .unwrap()
        };
        let argv = ["--exact", name, "--nocapture", "--test-threads=1"];
        let mut child = std::process::Command::new(&executable)
            .args(argv)
            .env(guard, "1")
            .stdout(std::process::Stdio::from(open(&stdout_path)))
            .stderr(std::process::Stdio::from(open(&stderr_path)))
            .spawn()
            .unwrap();
        let pid = child.id();
        let status = child.wait().unwrap();
        let stderr = std::fs::read_to_string(&stderr_path).unwrap_or_default();
        eprintln!(
            "FX308_COLD_CHILD pid={pid} argv={argv:?} status={status} stderr={stderr_path:?}\n{stderr}"
        );
        assert!(
            status.success(),
            "cold child {status}, retained at {directory:?}"
        );
        false
    }

    #[test]
    fn fx308_builtins_are_exact_and_lazily_owned() {
        use crate::bundled_fonts::tests::{FX308_DECODES, FX308_PAYLOAD_REQUESTS, fx308_originals};
        const NAME: &str = "font::tests::fx308_builtins_are_exact_and_lazily_owned";
        if !fx308_in_cold_child(NAME, "OXML_FX308_COLD_FONT_CHILD") {
            return;
        }
        let decodes = || {
            FX308_DECODES
                .iter()
                .map(|count| count.load(Ordering::Relaxed))
                .collect::<Vec<_>>()
        };
        let only = |ordinals: &[usize]| {
            (0..32)
                .map(|ordinal| usize::from(ordinals.contains(&ordinal)))
                .collect::<Vec<_>>()
        };
        let originals = fx308_originals();
        assert!(!fx308_registry_initialized());

        // Caller-only work and an invalid ordinal leave every built-in root cold.
        let mut caller =
            FontManager::new_with_fonts(vec![("FX308 caller".into(), originals[0].clone())]);
        let caller_face = caller.db.faces().next().unwrap().id;
        // F-X301 seeds each registered caller face's owner at construction,
        // which would answer this lookup before the registry decision. Drop
        // that row so an unseeded caller Binary source reaches
        // registered_bundled_ordinal and then the fallback copy.
        assert!(caller.memory_face_data.remove(&caller_face).is_some());
        FX301_SELECTED_COPY_BYTES.with(|bytes| bytes.set(0));
        let (caller_bytes, caller_index) =
            font_data_for_face(&caller.db, caller_face, &mut caller.memory_face_data).unwrap();
        assert_eq!(
            (caller_bytes.as_ref(), caller_index),
            (originals[0].as_slice(), 0)
        );
        assert_eq!(
            FX301_SELECTED_COPY_BYTES.with(std::cell::Cell::get),
            originals[0].len(),
            "the unseeded lookup passed the registry decision to the fallback"
        );
        assert!(fx308_source(32).is_none());
        assert!(
            !fx308_registry_initialized(),
            "caller-only lookup and an invalid ordinal must not create built-in roots"
        );

        // The actual original parser is the metadata reference.
        let mut reference = fontdb::Database::new();
        for original in &originals {
            reference.load_font_data(original.clone());
        }
        let reference_faces = reference.faces().cloned().collect::<Vec<_>>();
        let mut first = FontManager::new_deterministic().unwrap();
        let first_faces = first.db.faces().cloned().collect::<Vec<_>>();
        assert_eq!(reference_faces.len(), 32);
        assert_eq!(first_faces.len(), 32);
        for (ordinal, (actual, expected)) in first_faces.iter().zip(&reference_faces).enumerate() {
            assert_eq!(
                (
                    actual.id,
                    actual.index,
                    &actual.families,
                    &actual.post_script_name,
                    actual.style,
                    actual.weight,
                    actual.stretch,
                    actual.monospaced
                ),
                (
                    expected.id,
                    expected.index,
                    &expected.families,
                    &expected.post_script_name,
                    expected.style,
                    expected.weight,
                    expected.stretch,
                    expected.monospaced
                ),
                "face metadata {ordinal}"
            );
        }
        for family in [
            fontdb::Family::Serif,
            fontdb::Family::SansSerif,
            fontdb::Family::Cursive,
            fontdb::Family::Fantasy,
            fontdb::Family::Monospace,
        ] {
            assert_eq!(
                first.db.family_name(&family),
                reference.family_name(&family)
            );
        }

        // Work, after semantic success. Construction requests no payload bytes.
        let requests = FX308_PAYLOAD_REQUESTS.load(Ordering::Relaxed);
        eprintln!(
            "FX308_CONSTRUCTION payload_requests={requests} decodes={:?}",
            decodes()
        );
        assert_eq!(
            (requests, decodes()),
            (0, only(&[])),
            "manager construction must not request or decode built-in payloads"
        );

        // First face demand decodes exactly that face, once, for the process.
        let (selected, selected_index) =
            font_data_for_face(&first.db, first_faces[4].id, &mut first.memory_face_data).unwrap();
        assert_eq!(
            (selected.as_ref(), selected_index),
            (originals[4].as_slice(), 0)
        );
        assert_eq!(decodes(), only(&[4]));
        let again = font_data_for_face(&first.db, first_faces[4].id, &mut first.memory_face_data)
            .unwrap()
            .0;
        assert!(Arc::ptr_eq(&selected, &again));
        let mut second = FontManager::new_deterministic().unwrap();
        let second_face = second.db.faces().nth(4).unwrap().id;
        let shared = font_data_for_face(&second.db, second_face, &mut second.memory_face_data)
            .unwrap()
            .0;
        assert!(
            Arc::ptr_eq(&selected, &shared),
            "one process owner per face"
        );
        assert!(Arc::ptr_eq(&selected, &fx308_source(4).unwrap()));
        assert_eq!(decodes(), only(&[4]));
        assert_eq!(FX308_PAYLOAD_REQUESTS.load(Ordering::Relaxed), 0);
        assert!(!Arc::ptr_eq(&selected, &caller_bytes));

        // Public resolution and its output edge use the same owner.
        let carlito = first.resolve_font(Some("Carlito"), false, false).unwrap();
        let output = first.font_data(carlito).unwrap();
        assert_eq!(output.data.as_ref(), originals[0].as_slice());
        assert!(Arc::ptr_eq(&output.data, &fx308_source(0).unwrap()));
        assert_eq!(decodes(), only(&[0, 4]));

        // Debug is a genuine payload request.
        struct Counted(usize);
        impl std::fmt::Write for Counted {
            fn write_str(&mut self, text: &str) -> std::fmt::Result {
                self.0 += text.len();
                Ok(())
            }
        }
        let mut debug = Counted(0);
        std::fmt::Write::write_fmt(&mut debug, format_args!("{:?}", first_faces[8].source))
            .unwrap();
        assert!(debug.0 > originals[8].len());
        assert_eq!(decodes(), only(&[0, 4, 8]));
        assert!(FX308_PAYLOAD_REQUESTS.load(Ordering::Relaxed) >= 1);

        // The explicit public all-face API materializes every face once.
        let public = bundled_font_data();
        assert_eq!(public.len(), 32);
        for (ordinal, ((_, bytes), original)) in public.iter().zip(&originals).enumerate() {
            assert!(*bytes == original.as_slice(), "public bytes {ordinal}");
            assert_eq!(
                bytes.as_ptr(),
                fx308_source(ordinal).unwrap().as_ptr(),
                "public slice {ordinal} borrows its process owner"
            );
        }
        let _ = bundled_font_data();
        assert_eq!(decodes(), vec![1; 32]);

        // A caller overlay with built-in bytes stays an independent owner.
        let overlay = FontFile {
            family: "FX308 overlay".into(),
            data: originals[1].clone().into(),
        };
        assert!(first.load_additional_fonts(std::slice::from_ref(&overlay)));
        let overlay_id = first
            .resolve_font(Some("FX308 overlay"), false, false)
            .unwrap();
        let overlay_data = first.font_data(overlay_id).unwrap();
        assert_eq!(overlay_data.data.as_ref(), originals[1].as_slice());
        assert!(!Arc::ptr_eq(&overlay_data.data, &fx308_source(1).unwrap()));
        assert!(Arc::ptr_eq(&overlay_data.data, &overlay.data));
        assert_eq!(decodes(), vec![1; 32]);
    }

    #[test]
    fn fx308_segmenter_boundary_equivalence() {
        fn effective(text: &str, raw: &[usize]) -> Vec<usize> {
            let sa = |c: Option<char>| {
                c.is_some_and(|c| {
                    unicode_linebreak::break_property(c as u32)
                        == unicode_linebreak::BreakClass::ComplexContext
                })
            };
            let mut result = if text.chars().any(|c| sa(Some(c))) {
                raw.iter()
                    .copied()
                    .filter(|offset| {
                        *offset > 0
                            && *offset < text.len()
                            && sa(text[..*offset].chars().next_back())
                            && sa(text[*offset..].chars().next())
                    })
                    .collect::<HashSet<_>>()
            } else {
                HashSet::new()
            };
            for (offset, _) in unicode_linebreak::linebreaks(text) {
                if offset > 0 {
                    result.insert(offset);
                }
            }
            result.retain(|offset| {
                let before = text[..*offset].chars().next_back();
                let after = text[*offset..].chars().next();
                before
                    .zip(after)
                    .is_none_or(|(b, a)| crate::line::multilingual_break_allowed(b, a))
            });
            let mut result = result.into_iter().collect::<Vec<_>>();
            result.sort_unstable();
            result
        }
        let samples = [
            "ภาษาไทยเป็นภาษาที่ไม่มีการเว้นวรรคระหว่างคำ",
            "ພາສາລາວເປັນພາສາທີ່ສວຍງາມຫຼາຍ",
            "ភាសាខ្មែរគឺជាភាសាផ្លូវការរបស់ប្រទេសកម្ពុជា",
            "မြန်မာဘာသာစကားသည်မြန်မာနိုင်ငံ၏ရုံးသုံးဘာသာစကားဖြစ်သည်",
            "日本語の文章は単語の間に空白がありません。",
            "中文分词测试没有空格的句子",
            "한국어 문장은 띄어쓰기를 합니다",
            "The quick brown fox, jumped-over the lazy dog.",
            "Hello ไทย 日本語ภาษาไทย, test",
            "ไทย日本ไทย中文ລາວ",
            "ไทยABCไทย123ไทย",
            "ก็ไม่ได้ทำอะไรผิดนี่นา",
            "ไทย,ไทย.ไทย!ไทย?ไทย",
            "ไทย-ไทย ไทย\u{00a0}ไทย\u{200b}ไทย\u{2060}ไทย",
            "𝓐ไทย😀ไทย👍🏽ไทย",
            "ไทย\u{0e47}\u{0e48}ไทย\u{0301}ไทย",
            "(ไทย)「日本」[ລາວ]",
            "",
            "ไ",
        ];
        let mut mismatches = Vec::new();
        for text in samples {
            let auto = icu_segmenter::WordSegmenter::new_auto(Default::default())
                .segment_str(text)
                .collect::<Vec<_>>();
            let lstm = icu_segmenter::WordSegmenter::new_lstm(Default::default())
                .segment_str(text)
                .collect::<Vec<_>>();
            let old = effective(text, &auto);
            let candidate = effective(text, &lstm);
            let mut production = multilingual_break_opportunities(text)
                .into_iter()
                .collect::<Vec<_>>();
            production.sort_unstable();
            eprintln!(
                "FX308_SEGMENT text={text:?} raw_equal={} auto={auto:?} lstm={lstm:?} effective_old={old:?} effective_lstm={candidate:?} production={production:?}",
                auto == lstm
            );
            assert_eq!(production, old, "production keeps the exact old vector");
            if candidate != old {
                mismatches.push(text);
            }
        }
        eprintln!("FX308_SEGMENT_MISMATCHES {mismatches:?}");
        assert!(
            mismatches.is_empty(),
            "LSTM-only effective opportunities differ: {mismatches:?}"
        );
    }

    #[test]
    fn fx300_shaping_index_preserves_candidate_order_and_payload_bounds() {
        let mut failed = Vec::new();
        fx300_leg(&mut failed, "existing", fx300_shaping_existing_leg);
        fx300_leg(&mut failed, "S1", fx300_shaping_leg_s1);
        fx300_leg(&mut failed, "S2", fx300_shaping_leg_s2);
        fx300_leg(&mut failed, "S3", fx300_shaping_leg_s3);
        fx300_leg(&mut failed, "S4", fx300_shaping_leg_s4);
        assert!(failed.is_empty(), "failed legs {failed:?}");
    }

    fn fx300_shaping_existing_leg() {
        struct Restore(bool, bool);
        impl Drop for Restore {
            fn drop(&mut self) {
                FX300_TRACE_ENABLED.set(self.0);
                FX300_FAIL_INDEX_RESERVE.set(self.1);
            }
        }
        let _restore = Restore(
            FX300_TRACE_ENABLED.replace(false),
            FX300_FAIL_INDEX_RESERVE.replace(false),
        );
        let mut fm = FontManager::new_deterministic().unwrap();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let empty = fm.shape_text(id, "", 11.0).unwrap();
        assert!(empty.glyph_ids.is_empty());
        assert_eq!(fm.shaping_memo_counts(), (0, 0, 0, 0));
        let mut outputs = Vec::new();
        for ordinal in 0..64 {
            outputs.push(
                fm.shape_text(id, &format!("source key {ordinal}"), 11.0)
                    .unwrap(),
            );
        }
        let fingerprint = shaping_fingerprint(id, "source key 0", 11.0f64.to_bits(), None, None);
        let expected_eq_ordinals = {
            let mut memo = fm.shaping_memo.lock().unwrap();
            memo.discard_lookup_index();
            memo.entries[17].3 = fingerprint;
            memo.entries[39].3 = fingerprint;
            memo.entries
                .iter()
                .enumerate()
                .rev()
                .filter_map(|(ordinal, entry)| (entry.3 == fingerprint).then_some(ordinal))
                .collect::<Vec<_>>()
        };
        assert!(
            expected_eq_ordinals.len() < 64,
            "fingerprint-discriminating setup, not an assumed hash uniqueness"
        );
        // Semantic precondition, then the 64-miss prelude: no build.
        fx300_assert_shaping_semantics(
            &fm,
            (0, 0),
            (0, 64),
            &[
                ("source key 0".to_owned(), outputs[0].clone()),
                ("source key 63".to_owned(), outputs[63].clone()),
            ],
        );
        assert_eq!(
            (
                FX300_INDEX_BUILD_ROWS.get(),
                FX300_INDEX_SORT_COMPARISONS.get(),
                FX300_INDEX_SEARCH_COMPARISONS.get(),
                fm.shaping_memo.lock().unwrap().scan_visits_since_drop
            ),
            (0, 0, 0, 0)
        );
        FX300_TRACE_ENABLED.set(true);
        FX300_SHAPING_TRACE.with(|trace| trace.borrow_mut().clear());
        fx300_assert_shape(
            &fm.shape_text(id, "source key 0", 11.0).unwrap(),
            &outputs[0],
        );
        let trace = FX300_SHAPING_TRACE.with(|trace| trace.borrow().clone());
        assert_eq!(FX300_INDEX_BUILD_ROWS.get(), 0);
        assert_eq!(FX300_INDEX_SORT_COMPARISONS.get(), 0);
        assert_eq!(FX300_INDEX_SEARCH_COMPARISONS.get(), 0);
        let built_sort = FX300_INDEX_SORT_COMPARISONS.get();
        {
            let memo = fm.shaping_memo.lock().unwrap();
            assert!(memo.lookup_index.is_none());
            assert_eq!(memo.scan_visits_since_drop, 64);
        }
        assert_eq!(trace.len(), 64);
        assert_eq!(
            trace
                .iter()
                .filter_map(|(ordinal, equal)| equal.then_some(*ordinal))
                .collect::<Vec<_>>(),
            expected_eq_ordinals
        );
        // A second same-state query measures search after any first index build.
        FX300_SHAPING_TRACE.with(|trace| trace.borrow_mut().clear());
        fx300_assert_shape(
            &fm.shape_text(id, "source key 0", 11.0).unwrap(),
            &outputs[0],
        );
        let repeated_visits = FX300_SHAPING_TRACE.with(|trace| trace.borrow().len());
        assert_eq!(FX300_INDEX_BUILD_ROWS.get(), 0, "below the budget");
        assert_eq!(FX300_INDEX_SORT_COMPARISONS.get(), built_sort);
        assert_eq!(FX300_INDEX_SEARCH_COMPARISONS.get(), 0);
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 128);
        let old_payload = fm.shaping_memo.lock().unwrap().bytes;
        FX300_FAIL_INDEX_RESERVE.set(true);
        FX300_INDEX_RESERVE_ERRORS.set(0);
        fm.shaping_memo.lock().unwrap().discard_lookup_index();
        for _ in 0..2 {
            FX300_SHAPING_TRACE.with(|trace| trace.borrow_mut().clear());
            fx300_assert_shape(
                &fm.shape_text(id, "source key 0", 11.0).unwrap(),
                &outputs[0],
            );
            let fallback = FX300_SHAPING_TRACE.with(|trace| trace.borrow().clone());
            assert_eq!(
                fallback.len(),
                64,
                "actual old scan on optional reserve refusal"
            );
            assert_eq!(
                fallback
                    .iter()
                    .filter_map(|(ordinal, equal)| equal.then_some(*ordinal))
                    .collect::<Vec<_>>(),
                expected_eq_ordinals
            );
            let memo = fm.shaping_memo.lock().unwrap();
            assert_eq!(memo.bytes, old_payload);
            assert_eq!(memo.entries.len(), 64);
            assert!(memo.lookup_index.is_none());
        }
        assert_eq!(
            FX300_INDEX_RESERVE_ERRORS.get(),
            0,
            "below the budget no reservation is attempted"
        );
        FX300_FAIL_INDEX_RESERVE.set(false);
        fm.shaping_memo.lock().unwrap().discard_lookup_index();
        {
            let mut memo = fm.shaping_memo.lock().unwrap();
            let key = memo.entries[0].0.clone();
            memo.insert(key, outputs[0].clone());
            assert!(
                memo.lookup_index.is_none(),
                "mutation drops actual index capacity"
            );
        }
        FX300_SHAPING_TRACE.with(|trace| trace.borrow_mut().clear());
        fx300_assert_shape(
            &fm.shape_text(id, "source key 0", 11.0).unwrap(),
            &outputs[0],
        );
        assert_eq!(
            FX300_SHAPING_TRACE.with(|trace| trace.borrow().clone()),
            [(64, true)],
            "newest successful duplicate"
        );
        FX300_TRACE_ENABLED.set(false);
        let before_alias = fm.shaping_memo_counts();
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 1);
        assert!(fm.set_caller_aliases(&[("a".into(), "Carlito".into())]));
        assert_eq!(fm.shaping_memo_counts(), before_alias);
        {
            let memo = fm.shaping_memo.lock().unwrap();
            assert!(memo.lookup_index.is_none());
            assert_eq!(memo.scan_visits_since_drop, 1, "alias keeps the count");
        }
        assert!(fm.set_optional_gpos_pair_kerning_permission(Some(false)));
        assert_eq!(fm.shaping_memo_counts(), (0, 0, 0, 0));
        assert!(fm.shaping_memo.lock().unwrap().lookup_index.is_none());
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 0);
        let current = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fx300_assert_shape(
            &fm.shape_text(current, "after permission", 11.0).unwrap(),
            &fm.shape_text(current, "after permission", 11.0).unwrap(),
        );
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 1);
        assert!(fm.load_additional_fonts(&[FontFile {
            family: "isolated".into(),
            data: bundled_font_data()[0].1.to_vec().into()
        }]));
        assert_eq!(fm.shaping_memo_counts(), (0, 0, 0, 0));
        assert!(fm.shaping_memo.lock().unwrap().lookup_index.is_none());
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 0);
        let quota_font = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let mut memo = ShapingMemo::new();
        for ordinal in 0..=SHAPING_CACHE_MAX_ENTRIES {
            let text = format!("quota {ordinal}");
            let shaped = fm.shape_text(quota_font, &text, 11.0).unwrap();
            memo.insert(
                ShapingKey {
                    font_id: quota_font,
                    text,
                    size_bits: 11.0f64.to_bits(),
                    kerning: None,
                    ligatures: None,
                },
                shaped,
            );
        }
        assert_eq!(memo.entries.len(), SHAPING_CACHE_MAX_ENTRIES);
        assert_eq!(memo.entries.front().unwrap().0.text, "quota 1");
        assert!(memo.bytes <= SHAPING_CACHE_MAX_BYTES);
        memo.scan_visits_since_drop = 7;
        memo.clear();
        assert!(memo.entries.is_empty());
        assert_eq!(memo.bytes, 0);
        assert!(memo.lookup_index.is_none());
        assert_eq!(memo.scan_visits_since_drop, 0, "clear resets the count");
        memo.scan_visits_since_drop = 7;
        memo.discard_lookup_index();
        assert_eq!(memo.scan_visits_since_drop, 0, "the discard body resets");

        // Unit insertion/accounting operands, not fabricated glyph/source proof.
        // The actual insertion charge reaches the precise old byte cap.
        let tuple_bytes = std::mem::size_of::<(ShapingKey, ShapedText, usize, u64)>();
        let pair_bytes = std::mem::size_of::<(u64, usize)>();
        for slack in [0, pair_bytes] {
            let mut full = ShapingMemo::new();
            full.insert(
                ShapingKey {
                    font_id: quota_font,
                    text: "q".repeat(SHAPING_CACHE_MAX_BYTES - tuple_bytes - slack),
                    size_bits: 11.0f64.to_bits(),
                    kerning: None,
                    ligatures: None,
                },
                ShapedText {
                    glyph_ids: Vec::new(),
                    advances: Vec::new(),
                    width: 0.0,
                },
            );
            assert_eq!(full.bytes, SHAPING_CACHE_MAX_BYTES - slack);
            full.prepare_lookup_index();
            let index = full.lookup_index.as_ref().unwrap();
            if slack == 0 {
                assert!(index.is_empty());
            } else {
                assert_eq!(index.len(), 1);
                assert!(full.bytes + index.capacity() * pair_bytes <= SHAPING_CACHE_MAX_BYTES);
            }
            assert_eq!(full.entries.len(), 1, "no payload eviction for metadata");
            let next = "actual new payload";
            full.insert(
                ShapingKey {
                    font_id: quota_font,
                    text: next.into(),
                    size_bits: 11.0f64.to_bits(),
                    kerning: None,
                    ligatures: None,
                },
                fm.shape_text(quota_font, next, 11.0).unwrap(),
            );
            assert_eq!(full.entries.len(), 1, "old payload-first FIFO admission");
            assert_eq!(full.entries.front().unwrap().0.text, next);
            assert!(full.lookup_index.is_none());
        }
        // Reached production retention invalidates every ordinal before filtering.
        let bold = fm.resolve_font(Some("Carlito"), true, false).unwrap();
        let held = fm.shape_text(bold, "previous bold", 11.0).unwrap();
        fm.shape_text(bold, "previous bold", 11.0).unwrap();
        assert!(fm.shaping_memo.lock().unwrap().lookup_index.is_none());
        assert_eq!(fm.shaping_memo.lock().unwrap().scan_visits_since_drop, 1);
        fm.begin_layout();
        assert_eq!(
            fm.resolve_font(Some("Carlito"), false, false).unwrap(),
            quota_font
        );
        fm.retain_current_fonts();
        {
            let retained = fm.shaping_memo.lock().unwrap();
            assert!(retained.lookup_index.is_none());
            assert_eq!(retained.scan_visits_since_drop, 0);
            assert!(
                retained
                    .entries
                    .iter()
                    .all(|(key, _, _, _)| key.font_id == quota_font)
            );
        }
        assert!(!held.glyph_ids.is_empty());
        let fm = Arc::new(fm);
        let poison = Arc::clone(&fm);
        assert!(
            std::thread::spawn(move || {
                let _memo = poison.shaping_memo.lock().unwrap();
                panic!("F300 real shaping memo poison");
            })
            .join()
            .is_err()
        );
        let first = fm.shape_text(quota_font, "after poison", 11.0).unwrap();
        fx300_assert_shape(
            &fm.shape_text(quota_font, "after poison", 11.0).unwrap(),
            &first,
        );
        assert_eq!(fm.shaping_memo_counts().0, 1);
        assert_eq!(fm.shaping_memo_counts().1, 1);
        eprintln!(
            "FX300_INDEX_STORAGE owner={} optional_slot={} build_rows={} sort_comparisons={} search_comparisons={}",
            std::mem::size_of::<ShapingMemo>(),
            std::mem::size_of::<Option<Vec<(u64, usize)>>>(),
            FX300_INDEX_BUILD_ROWS.get(),
            FX300_INDEX_SORT_COMPARISONS.get(),
            FX300_INDEX_SEARCH_COMPARISONS.get()
        );
        eprintln!(
            "FX300_SHAPING_WORK same_fingerprint_candidates={} repeated_visits={repeated_visits}",
            expected_eq_ordinals.len()
        );
        assert_eq!(repeated_visits, 64, "the old scan below the budget");
    }

    /// Run one leg with zeroed counters and trace. A failed leg is recorded
    /// and the next leg still runs, so one run reports every leg.
    fn fx300_leg(failed: &mut Vec<&'static str>, name: &'static str, leg: impl FnOnce()) {
        FX300_INDEX_BUILD_ROWS.set(0);
        FX300_INDEX_SORT_COMPARISONS.set(0);
        FX300_INDEX_SEARCH_COMPARISONS.set(0);
        FX300_INDEX_RESERVE_ERRORS.set(0);
        FX300_FAIL_INDEX_RESERVE.set(false);
        FX300_TRACE_ENABLED.set(true);
        FX300_SHAPING_TRACE.with(|trace| trace.borrow_mut().clear());
        let ok = std::panic::catch_unwind(std::panic::AssertUnwindSafe(leg)).is_ok();
        FX300_FAIL_INDEX_RESERVE.set(false);
        FX300_TRACE_ENABLED.set(false);
        eprintln!("FX300_LEG {name} {}", if ok { "ok" } else { "FAILED" });
        if !ok {
            failed.push(name);
        }
    }

    fn fx300_take_shaping_trace() -> Vec<(usize, bool)> {
        FX300_SHAPING_TRACE.with(|trace| std::mem::take(&mut *trace.borrow_mut()))
    }

    /// (build rows, sort comparisons, search comparisons) so far in the leg.
    fn fx300_shaping_counters() -> (usize, usize, usize) {
        (
            FX300_INDEX_BUILD_ROWS.get(),
            FX300_INDEX_SORT_COMPARISONS.get(),
            FX300_INDEX_SEARCH_COMPARISONS.get(),
        )
    }

    fn fx300_scan_count(fm: &FontManager) -> usize {
        fm.shaping_memo.lock().unwrap().scan_visits_since_drop
    }

    fn fx300_budget_text(index: usize) -> String {
        format!("fx300 budget {index}")
    }

    /// The old newest-first route's visits for one lookup on the current
    /// queue, computed independently of the production lookup.
    fn fx300_old_shaping_visits(fm: &FontManager, id: FontId, text: &str) -> usize {
        let key = ShapingKey {
            font_id: id,
            text: text.to_owned(),
            size_bits: 11.0f64.to_bits(),
            kerning: None,
            ligatures: None,
        };
        let fingerprint = shaping_fingerprint(id, text, key.size_bits, None, None);
        let memo = fm.shaping_memo.lock().unwrap();
        memo.entries
            .iter()
            .rev()
            .position(|(candidate, _, _, candidate_fingerprint)| {
                *candidate_fingerprint == fingerprint && *candidate == key
            })
            .map_or(memo.entries.len(), |position| position + 1)
    }

    /// The Lemma 1 ceiling on one build's rows plus sort comparisons.
    fn fx300_build_ceiling(rows: usize) -> usize {
        let f = rows.ilog2() as usize;
        2 * rows - 1 + (43 * f * rows).div_ceil(8)
    }

    fn fx300_assert_sort(sort: usize, rows: usize) {
        assert!(
            rows - 1 <= sort && sort <= fx300_build_ceiling(rows) - rows,
            "sort {sort} for {rows} rows"
        );
    }

    /// Semantic precondition: the memo's hit and miss deltas, then each
    /// returned shape equals a fresh manager's shaping of the same text. The
    /// reference runs with tracing off, so it does not touch the trace.
    fn fx300_assert_shaping_semantics(
        fm: &FontManager,
        before: (usize, usize),
        hits_misses: (usize, usize),
        returned: &[(String, ShapedText)],
    ) {
        let after = fm.shaping_memo_counts();
        assert_eq!((after.0 - before.0, after.1 - before.1), hits_misses);
        // The reference's own index work, if any, is not the leg's work.
        let traced = FX300_TRACE_ENABLED.replace(false);
        let (rows, sort, search) = fx300_shaping_counters();
        let errors = FX300_INDEX_RESERVE_ERRORS.get();
        let mut reference = FontManager::new_deterministic().unwrap();
        let id = reference
            .resolve_font(Some("Carlito"), false, false)
            .unwrap();
        for (text, shaped) in returned {
            fx300_assert_shape(shaped, &reference.shape_text(id, text, 11.0).unwrap());
        }
        FX300_INDEX_BUILD_ROWS.set(rows);
        FX300_INDEX_SORT_COMPARISONS.set(sort);
        FX300_INDEX_SEARCH_COMPARISONS.set(search);
        FX300_INDEX_RESERVE_ERRORS.set(errors);
        FX300_TRACE_ENABLED.set(traced);
    }

    fn fx300_budget_manager(fill: usize) -> (FontManager, FontId, Vec<ShapedText>) {
        let mut fm = FontManager::new_deterministic().unwrap();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let outputs = (0..fill)
            .map(|index| fm.shape_text(id, &fx300_budget_text(index), 11.0).unwrap())
            .collect::<Vec<_>>();
        (fm, id, outputs)
    }

    /// The first and last filled shapes, for the semantic precondition.
    fn fx300_filled_ends(outputs: &[ShapedText]) -> Vec<(String, ShapedText)> {
        [0, outputs.len() - 1]
            .into_iter()
            .map(|index| (fx300_budget_text(index), outputs[index].clone()))
            .collect()
    }

    fn fx300_shaping_leg_s1() {
        let (mut fm, id, outputs) = fx300_budget_manager(64);
        let t = fx300_budget_text;
        // 1. 64 misses scan 0 to 63 entries, the gate never builds.
        fx300_assert_shaping_semantics(&fm, (0, 0), (0, 64), &fx300_filled_ends(&outputs));
        assert_eq!(fx300_take_shaping_trace().len(), 2_016);
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        assert_eq!(fx300_scan_count(&fm), 0);
        // 2. Distinct real fingerprints, then two forged collisions.
        let fingerprint =
            |index: usize| shaping_fingerprint(id, &t(index), 11.0f64.to_bits(), None, None);
        assert_eq!((0..64).map(fingerprint).collect::<HashSet<_>>().len(), 64);
        {
            let mut memo = fm.shaping_memo.lock().unwrap();
            memo.discard_lookup_index();
            memo.entries[50].3 = fingerprint(0);
            memo.entries[17].3 = fingerprint(0);
        }
        // 3. One visit below B(64).
        let (mut old, mut trace_total) = (0, 0);
        for _ in 0..41 {
            old += fx300_old_shaping_visits(&fm, id, &t(0));
            fx300_assert_shape(&fm.shape_text(id, &t(0), 11.0).unwrap(), &outputs[0]);
            let trace = fx300_take_shaping_trace();
            assert_eq!(trace.len(), 64);
            assert_eq!(
                trace
                    .iter()
                    .filter_map(|(ordinal, equal)| equal.then_some(*ordinal))
                    .collect::<Vec<_>>(),
                [50, 17, 0]
            );
            trace_total += trace.len();
        }
        for _ in 0..63 {
            old += fx300_old_shaping_visits(&fm, id, &t(63));
            fm.shape_text(id, &t(63), 11.0).unwrap();
            let trace = fx300_take_shaping_trace();
            assert_eq!(trace, [(63, true)]);
            trace_total += trace.len();
        }
        assert_eq!(fx300_scan_count(&fm), 2_687);
        assert_eq!(index_build_budget(64), 2_688);
        // 4. A miss at B - 1 does not build, and the insert resets.
        old += fx300_old_shaping_visits(&fm, id, &t(64));
        fm.shape_text(id, &t(64), 11.0).unwrap();
        let trace = fx300_take_shaping_trace();
        assert_eq!(trace.len(), 64);
        trace_total += trace.len();
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        {
            let memo = fm.shaping_memo.lock().unwrap();
            assert_eq!(memo.entries.len(), 65);
            assert_eq!(memo.scan_visits_since_drop, 0);
            assert!(memo.lookup_index.is_none());
        }
        // 5 and 6. Exactly B(65) visits, still no build.
        for expected in [65, 130] {
            old += fx300_old_shaping_visits(&fm, id, &t(0));
            fm.shape_text(id, &t(0), 11.0).unwrap();
            let trace = fx300_take_shaping_trace();
            assert_eq!(trace.len(), 65);
            trace_total += trace.len();
            assert_eq!(fx300_scan_count(&fm), expected);
        }
        for _ in 0..40 {
            old += fx300_old_shaping_visits(&fm, id, &t(0));
            fm.shape_text(id, &t(0), 11.0).unwrap();
            trace_total += fx300_take_shaping_trace().len();
        }
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        assert_eq!(fx300_scan_count(&fm), 2_730);
        assert_eq!(index_build_budget(65), 2_730);
        // 7. The funded lookup builds, probes 24 newest, then the bucket.
        old += fx300_old_shaping_visits(&fm, id, &t(0));
        fx300_assert_shape(&fm.shape_text(id, &t(0), 11.0).unwrap(), &outputs[0]);
        let trace = fx300_take_shaping_trace();
        trace_total += trace.len();
        let mut expected = (41..65)
            .rev()
            .map(|ordinal| (ordinal, ordinal == 50))
            .collect::<Vec<_>>();
        expected.extend([(17, true), (0, true)]);
        assert_eq!(trace, expected);
        let (rows, sort, search) = fx300_shaping_counters();
        assert_eq!((rows, search), (65, 16));
        fx300_assert_sort(sort, 65);
        // 7b. An alias change is resolution only.
        let before = {
            let memo = fm.shaping_memo.lock().unwrap();
            (
                memo.lookup_index.as_ref().unwrap().as_ptr(),
                memo.scan_visits_since_drop,
            )
        };
        let counts = fm.shaping_memo_counts();
        assert!(fm.set_caller_aliases(&[("fx300 alias".into(), "Carlito".into())]));
        assert_eq!(fm.shaping_memo_counts(), counts);
        {
            let memo = fm.shaping_memo.lock().unwrap();
            assert_eq!(
                (
                    memo.lookup_index.as_ref().unwrap().as_ptr(),
                    memo.scan_visits_since_drop
                ),
                before
            );
        }
        // 8. Probe hits at depth 1 and 24 search nothing, depth 25 searches.
        old += fx300_old_shaping_visits(&fm, id, &t(64));
        fm.shape_text(id, &t(64), 11.0).unwrap();
        let trace = fx300_take_shaping_trace();
        assert_eq!(trace, [(64, true)]);
        trace_total += trace.len();
        old += fx300_old_shaping_visits(&fm, id, &t(41));
        fm.shape_text(id, &t(41), 11.0).unwrap();
        let trace = fx300_take_shaping_trace();
        assert_eq!((trace.len(), trace.last().copied()), (24, Some((41, true))));
        trace_total += trace.len();
        assert_eq!(fx300_shaping_counters().2, 16);
        old += fx300_old_shaping_visits(&fm, id, &t(40));
        fm.shape_text(id, &t(40), 11.0).unwrap();
        let trace = fx300_take_shaping_trace();
        assert_eq!((trace.len(), trace.last().copied()), (25, Some((40, true))));
        trace_total += trace.len();
        assert_eq!(fx300_shaping_counters().2, 32);
        // Work control for steps 3 to 8.
        assert_eq!((old, trace_total), (5_596, 5_557));
        let (rows, sort, search) = fx300_shaping_counters();
        assert!(trace_total + rows + sort + search <= 2 * old);
        // 9. A lookup-heavy run strictly reduces work.
        let (mut old, mut new) = (0, 0);
        for _ in 0..100 {
            old += fx300_old_shaping_visits(&fm, id, &t(0));
            let before = fx300_shaping_counters();
            fx300_assert_shape(&fm.shape_text(id, &t(0), 11.0).unwrap(), &outputs[0]);
            let trace = fx300_take_shaping_trace().len();
            let after = fx300_shaping_counters();
            let (rows, sort, search) = (after.0 - before.0, after.1 - before.1, after.2 - before.2);
            assert_eq!((trace, rows, sort, search), (26, 0, 0, 16));
            new += trace + rows + sort + search;
        }
        assert_eq!((new, old), (4_200, 6_500));
        assert!(new < old);
        // 10. Caller decline is attempted once per phase.
        fm.shape_text(id, &t(65), 11.0).unwrap();
        fx300_take_shaping_trace();
        {
            let memo = fm.shaping_memo.lock().unwrap();
            assert_eq!((memo.entries.len(), memo.scan_visits_since_drop), (66, 0));
            assert!(memo.lookup_index.is_none());
        }
        for _ in 0..42 {
            fm.shape_text(id, &t(0), 11.0).unwrap();
        }
        fx300_take_shaping_trace();
        assert_eq!(fx300_scan_count(&fm), 2_772);
        assert_eq!(index_build_budget(66), 2_772);
        let rows_before = fx300_shaping_counters().0;
        FX300_FAIL_INDEX_RESERVE.set(true);
        FX300_INDEX_RESERVE_ERRORS.set(0);
        for _ in 0..3 {
            fx300_assert_shape(&fm.shape_text(id, &t(0), 11.0).unwrap(), &outputs[0]);
            assert_eq!(fx300_take_shaping_trace().len(), 66);
            assert_eq!(FX300_INDEX_RESERVE_ERRORS.get(), 1);
            assert_eq!(
                fm.shaping_memo.lock().unwrap().lookup_index.as_deref(),
                Some(&[][..])
            );
            assert_eq!(fx300_shaping_counters().0, rows_before);
        }
        FX300_FAIL_INDEX_RESERVE.set(false);
        let counts = fm.shaping_memo_counts();
        fm.shape_text(id, &t(66), 11.0).unwrap();
        assert_eq!(fm.shaping_memo_counts().1, counts.1 + 1, "t66 misses");
        assert_eq!(fx300_take_shaping_trace().len(), 66, "declined phase scans");
        assert_eq!(fx300_shaping_counters().0, rows_before);
        let memo = fm.shaping_memo.lock().unwrap();
        assert!(memo.lookup_index.is_none());
        assert_eq!(memo.scan_visits_since_drop, 0);
    }

    fn fx300_shaping_leg_s2() {
        let (fm, id, outputs) = fx300_budget_manager(100);
        let t = fx300_budget_text;
        fx300_assert_shaping_semantics(&fm, (0, 0), (0, 100), &fx300_filled_ends(&outputs));
        assert_eq!(fx300_take_shaping_trace().len(), 4_950);
        for _ in 0..41 {
            fm.shape_text(id, &t(0), 11.0).unwrap();
        }
        for _ in 0..99 {
            fm.shape_text(id, &t(99), 11.0).unwrap();
        }
        fx300_take_shaping_trace();
        assert_eq!(fx300_scan_count(&fm), 4_199);
        assert_eq!(index_build_budget(100), 4_200);
        let counts = fm.shaping_memo_counts();
        fm.shape_text(id, &t(100), 11.0).unwrap();
        assert_eq!(fm.shaping_memo_counts().1, counts.1 + 1, "t100 misses");
        assert_eq!(fx300_take_shaping_trace().len(), 100);
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        for _ in 0..42 {
            fm.shape_text(id, &t(0), 11.0).unwrap();
        }
        fx300_take_shaping_trace();
        assert_eq!(fx300_scan_count(&fm), 4_242);
        assert_eq!(index_build_budget(101), 4_242);
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        fm.shape_text(id, &t(0), 11.0).unwrap();
        assert_eq!(fx300_take_shaping_trace().len(), 25);
        let (rows, sort, search) = fx300_shaping_counters();
        assert_eq!((rows, search), (101, 16));
        fx300_assert_sort(sort, 101);
        fm.shape_text(id, &t(100), 11.0).unwrap();
        assert_eq!(fx300_take_shaping_trace().len(), 1);
        fm.shape_text(id, &t(77), 11.0).unwrap();
        assert_eq!(fx300_take_shaping_trace().len(), 24);
        assert_eq!(fx300_shaping_counters().2, 16);
        fm.shape_text(id, &t(76), 11.0).unwrap();
        assert_eq!(fx300_take_shaping_trace().len(), 25);
        let (tail_rows, tail_sort, tail_search) = fx300_shaping_counters();
        assert_eq!((tail_rows, tail_sort, tail_search), (101, sort, 32));
    }

    fn fx300_shaping_leg_s3() {
        let (fm, id, outputs) = fx300_budget_manager(24);
        let t = fx300_budget_text;
        fx300_assert_shaping_semantics(&fm, (0, 0), (0, 24), &fx300_filled_ends(&outputs));
        assert_eq!(fx300_take_shaping_trace().len(), 276);
        for _ in 0..31 {
            fm.shape_text(id, &t(0), 11.0).unwrap();
        }
        assert_eq!(fx300_scan_count(&fm), 744);
        assert!(744 >= index_build_budget(24));
        assert_eq!(fx300_shaping_counters(), (0, 0, 0), "no build at n = 24");
        let counts = fm.shaping_memo_counts();
        fm.shape_text(id, &t(24), 11.0).unwrap();
        assert_eq!(fm.shaping_memo_counts().1, counts.1 + 1, "t24 misses");
        for _ in 0..30 {
            fm.shape_text(id, &t(0), 11.0).unwrap();
        }
        fx300_take_shaping_trace();
        assert_eq!(fx300_scan_count(&fm), 750);
        assert_eq!(index_build_budget(25), 750);
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
        fm.shape_text(id, &t(0), 11.0).unwrap();
        assert_eq!(fx300_take_shaping_trace().len(), 25);
        let (rows, sort, search) = fx300_shaping_counters();
        assert_eq!((rows, search), (25, 12));
        fx300_assert_sort(sort, 25);
    }

    fn fx300_shaping_leg_s4() {
        let (fm, id, outputs) = fx300_budget_manager(SHAPING_CACHE_MAX_ENTRIES);
        let t = fx300_budget_text;
        fx300_assert_shaping_semantics(
            &fm,
            (0, 0),
            (0, SHAPING_CACHE_MAX_ENTRIES),
            &fx300_filled_ends(&outputs),
        );
        assert_eq!(fx300_take_shaping_trace().len(), 2_096_128);
        let mut trace = 0;
        for next in (SHAPING_CACHE_MAX_ENTRIES..).take(8) {
            for _ in 0..13 {
                fm.shape_text(id, &t(next - 1), 11.0).unwrap();
            }
            fm.shape_text(id, &t(next), 11.0).unwrap();
            trace += fx300_take_shaping_trace().len();
            assert_eq!(fx300_scan_count(&fm), 0);
        }
        assert_eq!(trace, 16_488);
        assert_eq!(fx300_shaping_counters(), (0, 0, 0));
    }

    #[test]
    fn fx300_sa_prefilter_preserves_breaks_and_counts_actual_segmenter_calls() {
        fn old_breaks(text: &str) -> HashSet<usize> {
            let sa = |c: Option<char>| {
                c.is_some_and(|c| {
                    unicode_linebreak::break_property(c as u32)
                        == unicode_linebreak::BreakClass::ComplexContext
                })
            };
            let mut result = icu_segmenter::WordSegmenter::new_auto(Default::default())
                .segment_str(text)
                .filter(|offset| {
                    *offset > 0
                        && *offset < text.len()
                        && sa(text[..*offset].chars().next_back())
                        && sa(text[*offset..].chars().next())
                })
                .collect::<HashSet<_>>();
            for (offset, _) in unicode_linebreak::linebreaks(text) {
                if offset > 0 {
                    result.insert(offset);
                }
            }
            result.retain(|offset| {
                text[..*offset]
                    .chars()
                    .next_back()
                    .zip(text[*offset..].chars().next())
                    .is_none_or(|(a, b)| crate::line::multilingual_break_allowed(a, b))
            });
            result
        }
        let mut work_failures = Vec::new();
        for text in [
            "",
            "Latin words here",
            "漢字かな",
            "a\u{301} b",
            "אבג العربية",
            "ภาษาไทยภาษา",
            "Aภาษาไทย!",
            "กA",
            "Aก",
            "ก",
        ] {
            let expected = old_breaks(text);
            let needs_icu = text.chars().any(|c| {
                unicode_linebreak::break_property(c as u32)
                    == unicode_linebreak::BreakClass::ComplexContext
            });
            FX300_ICU_CALLS.set(0);
            let actual = multilingual_break_opportunities(text);
            assert_eq!(actual, expected, "full old break set for {text:?}");
            let calls = FX300_ICU_CALLS.get();
            eprintln!("FX300_SA_ROW text={text:?} actual_icu_calls={calls} required={needs_icu}");
            if calls != usize::from(needs_icu) {
                work_failures.push((text, calls, needs_icu));
            }
        }
        assert!(
            work_failures.is_empty(),
            "actual ICU construction after semantic success: {work_failures:?}"
        );
    }

    // Independent hb-subset/hb-shape 14.4.0 static instances, 1000 upem.
    // The S91 oracle receipt pins original bytes, commands and rounding limits.
    #[test]
    fn fx195_strict_directories_preserve_lexical_order_and_refuse_bad_inputs() {
        let path =
            std::env::temp_dir().join(format!("fx195-font-directory-{}", std::process::id()));
        std::fs::create_dir(&path).unwrap();
        assert!(FontFile::from_dir(&path).unwrap().is_empty());
        let bytes = include_bytes!("../fonts/Carlito-Regular.ttf");
        std::fs::write(path.join("z.ttf"), bytes).unwrap();
        std::fs::write(path.join("a.TTF"), bytes).unwrap();
        let fonts = FontFile::from_dir(&path).unwrap();
        assert_eq!(
            fonts
                .iter()
                .map(|font| font.family.as_str())
                .collect::<Vec<_>>(),
            ["a", "z"]
        );
        assert!(fonts.iter().all(|font| &*font.data == bytes.as_slice()));
        assert!(FontFile::from_dir(&path.join("z.ttf")).is_err());
        std::fs::write(path.join("bad.otf"), b"invalid font").unwrap();
        assert!(FontFile::from_dir(&path).is_err());
        std::fs::remove_dir_all(&path).unwrap();
        assert!(FontFile::from_dir(&path).is_err());
    }

    #[test]
    fn fx195_variable_bold_matches_independent_harfbuzz_advances() {
        let mut mismatches = Vec::new();
        for (bytes, text, expected) in [
            (
                include_bytes!("../fonts/NotoSansThai.ttf").as_slice(),
                "ภาษาไทยยินดีต้อนรับ",
                8742.0,
            ),
            (
                include_bytes!("../fonts/NotoSansArabic.ttf").as_slice(),
                "العربية مرحبا بالعالم",
                8427.0,
            ),
            (
                include_bytes!("../fonts/NotoSansDevanagari.ttf").as_slice(),
                "देवनागरी नमस्ते दुनिया",
                8656.0,
            ),
        ] {
            let mut fonts =
                FontManager::new_with_fonts(vec![("FX195 caller".into(), bytes.to_vec())]);
            let bold = fonts
                .resolve_font(Some("FX195 caller"), true, false)
                .unwrap();
            let shaped = fonts.shape_text(bold, text, 1000.0).unwrap();
            if (shaped.width - expected).abs() > 1.0 {
                mismatches.push(format!(
                    "bold {text:?}: expected {expected} design units, got {}",
                    shaped.width
                ));
            }
        }
        assert!(mismatches.is_empty(), "{mismatches:?}");
    }

    #[test]
    fn fx195_regular_variable_preserves_independent_default_advances() {
        for (bytes, text, expected) in [
            (
                include_bytes!("../fonts/NotoSansThai.ttf").as_slice(),
                "ภาษาไทยยินดีต้อนรับ",
                8300.0,
            ),
            (
                include_bytes!("../fonts/NotoSansArabic.ttf").as_slice(),
                "العربية مرحبا بالعالم",
                7591.0,
            ),
            (
                include_bytes!("../fonts/NotoSansDevanagari.ttf").as_slice(),
                "देवनागरी नमस्ते दुनिया",
                7948.0,
            ),
        ] {
            let mut fonts =
                FontManager::new_with_fonts(vec![("FX195 caller".into(), bytes.to_vec())]);
            let regular = fonts
                .resolve_font(Some("FX195 caller"), false, false)
                .unwrap();
            let shaped = fonts.shape_text(regular, text, 1000.0).unwrap();
            assert!(
                (shaped.width - expected).abs() <= 1.0,
                "regular {text:?}: expected {expected} design units, got {}",
                shaped.width
            );
        }
    }

    #[test]
    fn fx195_bundled_variable_bold_is_not_exempt_from_weight_selection() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let bold = fonts
            .resolve_font(Some("Noto Sans Thai"), true, false)
            .unwrap();
        let shaped = fonts.shape_text(bold, "ภาษาไทยยินดีต้อนรับ", 1000.0).unwrap();
        assert!(
            (shaped.width - 8742.0).abs() <= 1.0,
            "bundled bold must use the independently measured 700 instance, got {}",
            shaped.width
        );
    }

    #[test]
    fn fx195_variable_ttc_keeps_face_index_and_shared_original_bytes() {
        let collection = test_ttc(&[
            include_bytes!("../fonts/NotoSansThai.ttf"),
            include_bytes!("../fonts/Carlito-Bold.ttf"),
        ]);
        let mut fonts =
            FontManager::new_with_fonts(vec![("FX195 collection".into(), collection.clone())]);
        let thai = fonts
            .resolve_font(Some("Noto Sans Thai"), true, false)
            .unwrap();
        let carlito = fonts.resolve_font(Some("Carlito"), true, false).unwrap();
        let thai_data = fonts.font_data(thai).unwrap();
        let carlito_data = fonts.font_data(carlito).unwrap();
        assert_eq!(thai_data.face_index, 0);
        assert_eq!(carlito_data.face_index, 1);
        assert_eq!(thai_data.data.as_ref(), collection);
        assert_eq!(carlito_data.data.as_ref(), collection);
        assert!(Arc::ptr_eq(&thai_data.data, &carlito_data.data));
        let static_face = ttf_parser::Face::parse(&carlito_data.data, 1).unwrap();
        assert!(!static_face.is_variable());
        assert!(static_face.is_bold());
        let shaped = fonts.shape_text(thai, "ภาษาไทยยินดีต้อนรับ", 1000.0).unwrap();
        assert!(
            (shaped.width - 8742.0).abs() <= 1.0,
            "TTC selected700 must match independent advance, got {}",
            shaped.width
        );
    }

    #[test]
    fn fx195_static_four_style_faces_keep_their_original_bytes() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        for (bold, italic, expected) in [
            (
                false,
                false,
                include_bytes!("../fonts/Carlito-Regular.ttf").as_slice(),
            ),
            (
                true,
                false,
                include_bytes!("../fonts/Carlito-Bold.ttf").as_slice(),
            ),
            (
                false,
                true,
                include_bytes!("../fonts/Carlito-Italic.ttf").as_slice(),
            ),
            (
                true,
                true,
                include_bytes!("../fonts/Carlito-BoldItalic.ttf").as_slice(),
            ),
        ] {
            let id = fonts.resolve_font(Some("Carlito"), bold, italic).unwrap();
            assert_eq!(fonts.font_data(id).unwrap().data.as_ref(), expected);
        }
    }

    #[test]
    fn fx206_caps_requests_keep_occurrence_identity_expansion_and_default_projection() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let source = SourceSpan {
            node: crate::SourceNodeId::new(7).unwrap(),
            char_start: 40,
            char_end: 43,
        };
        let first = multilingual_test_segment(&mut fonts, "aBß", 24.0, Some(source));
        let second = first.clone();
        let plain = fonts
            .shape_multilingual_paragraph(
                vec![(first.clone(), Some("en".to_owned()))],
                TextDirection::Auto,
                false,
            )
            .unwrap();
        let (defaults, diagnostics) = fonts
            .shape_multilingual_paragraph_with_caps(
                vec![(first.clone(), Some("en".to_owned()))],
                TextDirection::Auto,
                false,
                &[(false, false)],
            )
            .unwrap();
        assert_eq!(defaults.len(), plain.len());
        for (actual, expected) in defaults.iter().zip(&plain) {
            assert_eq!(actual.text(), expected.text());
            assert_eq!(actual.glyph_ids(), expected.glyph_ids());
            assert_eq!(actual.x_advances(), expected.x_advances());
            assert_eq!(actual.clusters(), expected.clusters());
        }
        assert!(diagnostics.is_empty());
        let (caps, diagnostics) = fonts
            .shape_multilingual_paragraph_with_caps(
                vec![
                    (first, Some("en".to_owned())),
                    (second, Some("en".to_owned())),
                ],
                TextDirection::Auto,
                false,
                &[(true, false), (false, false)],
            )
            .unwrap();
        assert!(!diagnostics.is_empty());
        assert_eq!(
            caps.iter()
                .map(MultilingualTextSegment::text)
                .collect::<String>(),
            "aBßaBß"
        );
        let sharp = caps.iter().find(|span| span.text() == "ß").unwrap();
        assert_eq!(sharp.glyph_ids().len(), 2);
        assert_eq!(sharp.clusters().len(), 1);
        assert_eq!(sharp.base().source.unwrap().char_start, 42);
        assert_eq!(sharp.base().source.unwrap().char_end, 43);
        assert!((sharp.base().font_size - 19.2).abs() < 1e-9);
        assert!(
            caps.iter()
                .any(|span| span.text() == "aBß" && span.base().font_size == 24.0),
            "equal text in a distinct occurrence retains its own request"
        );
        assert!(
            fonts
                .shape_multilingual_paragraph_with_caps(
                    Vec::new(),
                    TextDirection::Auto,
                    false,
                    &[(true, false)]
                )
                .is_err()
        );
    }

    #[test]
    #[ignore = "required F206 physical host smcp oracle stage, run explicitly with pinned HB_SHAPE and FONT_ORACLE_PYTHON"]
    fn fx206_selected_smcp_matches_independent_harfbuzz_and_original_clusters() {
        let path = std::path::Path::new(
            "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/calibri.ttf",
        );
        let data = std::fs::read(path).expect("authenticated private host oracle face must exist");
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.load_additional_fonts(&[FontFile {
            family: "F206 private smcp oracle".to_owned(),
            data: data.into(),
        }]);
        let text = "Small caps Straße";
        let mut seed = multilingual_test_segment(&mut fonts, text, 24.0, None);
        seed.font_id = fonts
            .resolve_font_for_text(Some("F206 private smcp oracle"), false, false, text)
            .unwrap();
        let font = fonts.get_font(seed.font_id).unwrap();
        assert_eq!(font.family, "Calibri");
        let upem = font.units_per_em;
        let script = r#"import json,subprocess,sys
h,p,t,u=sys.argv[1:]
for feature in ['smcp=0','smcp=1']:
 d=json.loads(subprocess.check_output([h,p,t,'--no-glyph-names','--output-format=json','--script=latn','--language=en','--direction=ltr','--font-size='+u,'--features='+feature],text=True))
 print(','.join(str(x['g']) for x in d))
 print(','.join(str(x['ax']) for x in d))
"#;
        let output = std::process::Command::new(
            std::env::var("FONT_ORACLE_PYTHON").expect("explicit pinned interpreter"),
        )
        .args([
            "-c",
            script,
            &std::env::var("HB_SHAPE").expect("explicit pinned HarfBuzz"),
            path.to_str().unwrap(),
            text,
            &upem.to_string(),
        ])
        .output()
        .unwrap();
        assert!(
            output.status.success(),
            "independent oracle precondition: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        let stdout = String::from_utf8(output.stdout).unwrap();
        let rows = stdout.lines().collect::<Vec<_>>();
        assert_eq!(rows.len(), 4);
        let gids = |row: &str| {
            row.split(',')
                .map(|item| item.parse::<u16>().unwrap())
                .collect::<Vec<_>>()
        };
        let advances = |row: &str| {
            row.split(',')
                .map(|item| item.parse::<f64>().unwrap() * 24.0 / f64::from(upem))
                .collect::<Vec<_>>()
        };
        assert_ne!(
            gids(rows[0]),
            gids(rows[2]),
            "real smcp application differs from features-off shape"
        );
        let (actual, diagnostics) = fonts
            .shape_multilingual_paragraph_with_caps(
                vec![(seed, Some("en".to_owned()))],
                TextDirection::LeftToRight,
                false,
                &[(true, false)],
            )
            .unwrap();
        assert!(diagnostics.is_empty());
        assert_eq!(
            actual
                .iter()
                .map(MultilingualTextSegment::text)
                .collect::<String>(),
            text
        );
        assert_eq!(
            actual
                .iter()
                .flat_map(|span| span.glyph_ids().iter().copied())
                .collect::<Vec<_>>(),
            gids(rows[2])
        );
        let actual_advances = actual
            .iter()
            .flat_map(|span| span.x_advances().iter().copied())
            .collect::<Vec<_>>();
        let expected = advances(rows[3]);
        assert_eq!(actual_advances.len(), expected.len());
        for (actual, expected) in actual_advances.iter().zip(expected) {
            assert!((actual - expected).abs() < 1e-9);
        }
    }

    fn multilingual_test_segment(
        manager: &mut FontManager,
        text: &str,
        size_pt: f64,
        source: Option<SourceSpan>,
    ) -> TextSegment {
        let font_id = manager
            .resolve_font_for_text(None, false, false, text)
            .expect("test font resolves");
        let metrics = manager
            .metrics(font_id, size_pt)
            .expect("test font metrics");
        let shaped = manager
            .shape_text(font_id, text, size_pt)
            .expect("test seed shapes");
        TextSegment {
            text: text.to_owned(),
            direction: TextDirection::Auto,
            source,
            font_id,
            font_size: size_pt,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            width: shaped.width,
            ascent: metrics.ascent,
            descent: metrics.descent,
            line_gap: metrics.line_gap,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            underline_color: None,
            strike: false,
            dstrike: false,
            highlight: None,
            char_border: None,
            horizontal_scale: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        }
    }

    /// Word's single line is the Windows extent of a face plus its external
    /// leading. Each row is a bundled face's OS/2 and `hhea` values, whose
    /// sum is the pitch Word gives the Microsoft face it stands in for:
    /// Calibri 2500/2048 em, Arial and Times New Roman 2355/2048, Cambria
    /// 1.172 and Courier New 2320/2048.
    #[test]
    fn word_line_metrics_are_the_windows_extent_and_its_external_leading() {
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        for (family, units_per_em, ascent, descent, leading) in [
            ("Calibri", 2048.0, 1950.0, 550.0, 0.0),
            ("Carlito", 2048.0, 1536.0, 512.0, 452.0),
            ("Liberation Sans", 2048.0, 1854.0, 434.0, 67.0),
            ("Liberation Serif", 2048.0, 1825.0, 443.0, 87.0),
            ("Caladea", 1000.0, 950.0, 222.0, 0.0),
            ("Liberation Mono", 2048.0, 1705.0, 615.0, 0.0),
            // Sets `USE_TYPO_METRICS`, so its typographic 896 and 408 win
            // over its Windows 1348 and 558.
            ("Noto Sans Devanagari", 1000.0, 896.0, 408.0, 0.0),
        ] {
            let font_id = manager
                .resolve_font(Some(family), false, false)
                .expect("bundled face resolves");
            let metrics = manager
                .word_line_metrics(font_id, 12.0)
                .expect("loaded face has metrics");
            let scale = 12.0 / units_per_em;
            assert_eq!(metrics.units_per_em as f64, units_per_em, "{family}");
            assert!((metrics.ascent - ascent * scale).abs() < 1e-9, "{family}");
            assert!((metrics.descent - descent * scale).abs() < 1e-9, "{family}");
            assert!(
                (metrics.line_gap - leading * scale).abs() < 1e-9,
                "{family}"
            );
        }
    }

    fn word_metric_table_record(data: &[u8], tag: &[u8; 4]) -> usize {
        let count = u16::from_be_bytes(data[4..6].try_into().unwrap()) as usize;
        (0..count)
            .map(|n| 12 + n * 16)
            .find(|p| &data[*p..*p + 4] == tag)
            .unwrap()
    }

    fn synthetic_word_metric_font(codepages: u32, typo: bool) -> Vec<u8> {
        synthetic_word_metric_tables(
            codepages,
            typo,
            [1300, -300, 700],
            [2300, 900],
            [1000, -200, 300],
        )
    }

    fn synthetic_word_metric_tables(
        codepages: u32,
        typo: bool,
        horizontal: [i16; 3],
        windows: [u16; 2],
        typographic: [i16; 3],
    ) -> Vec<u8> {
        let mut data = bundled_font_data()
            .into_iter()
            .find(|(name, _)| *name == "Liberation Sans")
            .unwrap()
            .1
            .to_vec();
        let offset = |data: &[u8], tag: &[u8; 4]| {
            let r = word_metric_table_record(data, tag);
            u32::from_be_bytes(data[r + 8..r + 12].try_into().unwrap()) as usize
        };
        let os2 = offset(&data, b"OS/2");
        let hhea = offset(&data, b"hhea");
        data[os2..os2 + 2].copy_from_slice(&4_u16.to_be_bytes());
        data[os2 + 62..os2 + 64].copy_from_slice(&(if typo { 128_u16 } else { 0 }).to_be_bytes());
        for (at, value) in [68, 70, 72].into_iter().zip(typographic) {
            data[os2 + at..os2 + at + 2].copy_from_slice(&value.to_be_bytes());
        }
        for (at, value) in [74, 76].into_iter().zip(windows) {
            data[os2 + at..os2 + at + 2].copy_from_slice(&value.to_be_bytes());
        }
        data[os2 + 78..os2 + 82].copy_from_slice(&codepages.to_be_bytes());
        data[os2 + 82..os2 + 86].copy_from_slice(&0_u32.to_be_bytes());
        for (at, value) in [4, 6, 8].into_iter().zip(horizontal) {
            data[hhea + at..hhea + at + 2].copy_from_slice(&value.to_be_bytes());
        }
        // ttf-parser does not use SFNT checksums. Only these synthetic test
        // bytes change, never a bundled asset or an oracle font.
        assert!(ttf_parser::Face::parse(&data, 0).is_ok());
        data
    }

    // Query actual resolved requests at one point per font design unit.
    fn resolved_word_split(manager: &mut FontManager, family: Option<&str>) -> (f64, f64, f64) {
        let id = manager
            .resolve_font_for_metrics(family, false, false)
            .unwrap();
        let em = manager.metrics(id, 1.0).unwrap().units_per_em;
        let word = manager.word_line_metrics(id, f64::from(em)).unwrap();
        (word.ascent, word.descent, word.line_gap)
    }

    #[test]
    fn word_line_metrics_selects_the_measured_split_for_an_own_face_request() {
        // Original OS/2 and hhea rows from the Word session's font inventory.
        for (name, horizontal, windows, typographic, expected) in [
            (
                "Carlito",
                [1536, -512, 452],
                [1950, 550],
                [1536, -512, 452],
                (1536., 512., 452.),
            ),
            (
                "Candara",
                [1484, -564, 452],
                [1950, 550],
                [1484, -564, 452],
                (1484., 564., 452.),
            ),
            (
                "Calisto MT Bold",
                [1538, -653, 228],
                [1884, 465],
                [1459, -430, 302],
                (1884., 465., 70.),
            ),
            (
                "Goudy Old Style Italic",
                [1832, -486, 140],
                [1777, 398],
                [1832, -486, 140],
                (1777., 398., 283.),
            ),
            (
                "Mistral",
                [1543, -505, 0],
                [1848, 647],
                [1344, -505, 199],
                (1848., 647., 0.),
            ),
            (
                "Zero final ascent",
                [-100, -600, 100],
                [400, 200],
                [400, -200, 0],
                (-100., 600., 100.),
            ),
            (
                "Zero final descent",
                [500, 0, 100],
                [400, 200],
                [400, -200, 0],
                (500., 0., 100.),
            ),
            // A signed negative gap can still give two positive line extents.
            (
                "Negative final descent",
                [500, 100, 800],
                [900, 300],
                [800, -300, 100],
                (900., 300., 0.),
            ),
            (
                "Negative final ascent",
                [500, -1500, -650],
                [950, 400],
                [800, -300, 100],
                (950., 400., 0.),
            ),
            (
                "Signed gap",
                [1000, -300, -100],
                [850, 350],
                [800, -300, 100],
                (1000., 300., -100.),
            ),
            (
                "Consolas",
                [1521, -527, 350],
                [1884, 514],
                [1521, -527, 350],
                (1521., 527., 350.),
            ),
        ] {
            let bytes = synthetic_word_metric_tables(0, false, horizontal, windows, typographic);
            let mut manager = FontManager::new_with_fonts(vec![("Liberation Sans".into(), bytes)]);
            assert_eq!(
                resolved_word_split(&mut manager, Some("Liberation Sans")),
                expected,
                "{name}"
            );
        }
    }

    #[test]
    fn a_substituted_face_keeps_the_windows_split() {
        let mut manager = FontManager::new_deterministic().unwrap();
        manager.set_caller_aliases(&[("Document alias".into(), "Carlito".into())]);
        for family in [
            Some("Calibri"),
            Some("Helvetica"),
            Some("Segoe UI"),
            Some("Document alias"),
            None,
        ] {
            let id = manager.resolve_font(family, false, false).unwrap();
            let bytes = manager.font_data(id).unwrap();
            let face = ttf_parser::Face::parse(&bytes.data, bytes.face_index).unwrap();
            let units = WordLineUnits::of(&face).unwrap();
            assert_eq!(
                resolved_word_split(&mut manager, family),
                (
                    f64::from(units.ascent),
                    f64::from(units.descent),
                    f64::from(units.leading)
                ),
                "{family:?}"
            );
        }
        let bytes = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Carlito")
            .unwrap()
            .1;
        let mut caller = FontManager::new_with_fonts(vec![("Calibri".into(), bytes.to_vec())]);
        assert_eq!(
            resolved_word_split(&mut caller, Some("Calibri")),
            (1950., 550., 0.)
        );
    }

    #[test]
    fn an_embedded_face_takes_its_own_word_split() {
        let bytes = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Carlito")
            .unwrap()
            .1;
        let mut manager = FontManager::new_deterministic().unwrap();
        manager
            .load_embedded_fonts(&[(vec!["Corpus Sans".into()], Arc::from(bytes))])
            .unwrap();
        // An omitted request still uses Arial for lookup. Only an explicit
        // Arial request names the document's physical source.
        for (first, second) in [(None, Some("Arial")), (Some("Arial"), None)] {
            let mut defaults = FontManager::new_deterministic().unwrap();
            defaults
                .load_embedded_fonts(&[(vec!["Arial".into()], Arc::from(bytes))])
                .unwrap();
            for requested in [first, second, first] {
                let expected = if requested.is_some() {
                    (1536., 512., 452.)
                } else {
                    (1950., 550., 0.)
                };
                assert_eq!(
                    resolved_word_split(&mut defaults, requested),
                    expected,
                    "{requested:?}"
                );
            }
        }
        let own = (1536., 512., 452.);
        assert_eq!(resolved_word_split(&mut manager, Some("Corpus Sans")), own);
        assert_eq!(resolved_word_split(&mut manager, Some("Carlito")), own);
        let mut caller = FontManager::new_with_fonts(vec![("Carlito".into(), bytes.to_vec())]);
        assert_eq!(resolved_word_split(&mut caller, Some("Carlito")), own);
    }

    #[test]
    fn the_resolution_ceiling_never_shares_an_own_face_split_with_a_substitute() {
        let bytes = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Carlito")
            .unwrap()
            .1;
        for (own_family, sub_family) in [(Some("Carlito"), Some("Calibri")), (Some("Arial"), None)]
        {
            let own = (own_family, (1536., 512., 452.));
            let sub = (sub_family, (1950., 550., 0.));
            for (first, last) in [(own, sub), (sub, own)] {
                let mut manager = FontManager::new_deterministic().unwrap();
                if sub_family.is_none() {
                    manager
                        .load_embedded_fonts(&[(vec!["Arial".into()], Arc::from(bytes))])
                        .unwrap();
                }
                // Fill the remaining keys with a different style on the same source.
                assert_eq!(resolved_word_split(&mut manager, first.0), first.1);
                for index in 1..RESOLUTION_CACHE_MAX_ENTRIES {
                    manager
                        .resolve_font(Some(&format!("unavailable {index}")), true, false)
                        .unwrap();
                }
                assert_eq!(manager.cache.len(), RESOLUTION_CACHE_MAX_ENTRIES);
                for _ in 0..2 {
                    assert_eq!(resolved_word_split(&mut manager, last.0), last.1);
                    assert_eq!(resolved_word_split(&mut manager, first.0), first.1);
                }
            }
        }
    }

    #[test]
    fn cjk_word_metrics_use_face_codepages_and_symmetric_gap_free_hhea() {
        for bits in [
            0,
            1 << 16,
            1 << 17,
            1 << 18,
            1 << 19,
            1 << 20,
            1 << 21,
            0x001e0000,
        ] {
            for typo in [false, true] {
                let data = synthetic_word_metric_font(bits, typo);
                let mut manager = FontManager::new_deterministic().unwrap();
                let label = if bits == 0 {
                    "MS Gothic"
                } else {
                    "Latin label"
                };
                manager.load_additional_fonts(&[FontFile {
                    family: label.into(),
                    data: data.clone().into(),
                }]);
                let id = manager.resolve_font(Some(label), false, false).unwrap();
                assert_eq!(
                    manager.font_data(id).unwrap().data.as_ref(),
                    data.as_slice(),
                    "actual supplied face resolves"
                );
                for size in [10.0, 12.0, 16.0] {
                    let word = manager.word_line_metrics(id, size).unwrap();
                    let scale = size / f64::from(word.units_per_em);
                    let expected = if bits & 0x001e0000 != 0 {
                        (1540.0, 540.0, 0.0)
                    } else if typo {
                        (1000.0, 200.0, 300.0)
                    } else {
                        (2300.0, 900.0, 0.0)
                    };
                    assert!(
                        (word.ascent - expected.0 * scale).abs() < 1e-9,
                        "bits={bits:x} typo={typo} size={size} ascent={}",
                        word.ascent
                    );
                    assert!(
                        (word.descent - expected.1 * scale).abs() < 1e-9,
                        "bits={bits:x} descent={}",
                        word.descent
                    );
                    assert!((word.line_gap - expected.2 * scale).abs() < 1e-9);
                }
                let reference = synthetic_word_metric_font(0, typo);
                let face = ttf_parser::Face::parse(&reference, 0).unwrap();
                let shared = manager.metrics(id, 12.0).unwrap();
                let scale = 12.0 / f64::from(face.units_per_em());
                assert_eq!(shared.ascent, f64::from(face.ascender()) * scale);
                assert_eq!(shared.descent, -f64::from(face.descender()) * scale);
                assert_eq!(shared.line_gap, f64::from(face.line_gap()) * scale);
                let latin = manager.shape_text(id, "A", 12.0).unwrap();
                let _han = manager.shape_text(id, "漢", 12.0).unwrap();
                let again = manager.shape_text(id, "A", 12.0).unwrap();
                assert_eq!(
                    (again.glyph_ids, again.advances, again.width),
                    (latin.glyph_ids, latin.advances, latin.width),
                    "script does not change face policy or shaping"
                );
            }
        }
    }

    #[test]
    fn cjk_word_metric_table_boundaries_keep_the_existing_fallback() {
        for (version, length) in [(0, 78), (0, 86), (1, 78), (1, 80), (1, 82), (1, 84)] {
            let mut data = synthetic_word_metric_font(1 << 17, false);
            let record = word_metric_table_record(&data, b"OS/2");
            let offset =
                u32::from_be_bytes(data[record + 8..record + 12].try_into().unwrap()) as usize;
            data[offset..offset + 2].copy_from_slice(&(version as u16).to_be_bytes());
            data[record + 12..record + 16].copy_from_slice(&(length as u32).to_be_bytes());
            let face = ttf_parser::Face::parse(&data, 0).unwrap();
            if let Some(units) = WordLineUnits::of(&face) {
                assert_eq!(
                    (units.ascent, units.descent, units.leading),
                    (2300, 900, 0),
                    "version={version} length={length}"
                );
            } else {
                assert!(face.tables().os2.is_none());
            }
        }
        let mut second_word = synthetic_word_metric_font(0, false);
        let record = word_metric_table_record(&second_word, b"OS/2");
        let offset =
            u32::from_be_bytes(second_word[record + 8..record + 12].try_into().unwrap()) as usize;
        second_word[offset + 82..offset + 86].copy_from_slice(&(1_u32 << 17).to_be_bytes());
        let face = ttf_parser::Face::parse(&second_word, 0).unwrap();
        let units = WordLineUnits::of(&face).unwrap();
        assert_eq!(
            (units.ascent, units.descent),
            (2300, 900),
            "coverage word2 is not CP932"
        );
        let mut missing = synthetic_word_metric_font(1 << 17, false);
        let record = word_metric_table_record(&missing, b"OS/2");
        missing[record..record + 4].copy_from_slice(b"XXXX");
        let mut manager = FontManager::new_deterministic().unwrap();
        manager.load_additional_fonts(&[FontFile {
            family: "Missing OS2".into(),
            data: missing.into(),
        }]);
        let id = manager
            .resolve_font(Some("Missing OS2"), false, false)
            .unwrap();
        let word = manager.word_line_metrics(id, 12.0).unwrap();
        let shared = manager.metrics(id, 12.0).unwrap();
        assert_eq!(
            (word.ascent, word.descent, word.line_gap, word.units_per_em),
            (
                shared.ascent,
                shared.descent,
                shared.line_gap,
                shared.units_per_em
            )
        );
        for (asc, desc) in [(0_i16, 0_i16), (-100, -200), (1300, 1)] {
            for typo in [false, true] {
                let mut data = synthetic_word_metric_font(1 << 17, typo);
                let record = word_metric_table_record(&data, b"hhea");
                let at =
                    u32::from_be_bytes(data[record + 8..record + 12].try_into().unwrap()) as usize;
                data[at + 4..at + 6].copy_from_slice(&asc.to_be_bytes());
                data[at + 6..at + 8].copy_from_slice(&desc.to_be_bytes());
                let face = ttf_parser::Face::parse(&data, 0).unwrap();
                let units = WordLineUnits::of(&face).unwrap();
                assert_eq!(
                    (units.ascent, units.descent),
                    if typo { (1000, 200) } else { (2300, 900) }
                );
            }
        }
    }

    #[test]
    fn cjk_word_metric_face_storage_and_bundled_coverage_are_explicit() {
        eprintln!(
            "WORD_FACE_STORAGE units={} optional={} loaded={}",
            std::mem::size_of::<WordLineUnits>(),
            std::mem::size_of::<Option<WordLineUnits>>(),
            std::mem::size_of::<LoadedFont>()
        );
        for (name, data) in bundled_font_data() {
            let face = ttf_parser::Face::parse(data, 0).unwrap();
            if let Some(table) = face.raw_face().table(ttf_parser::Tag::from_bytes(b"OS/2"))
                && table.len() >= 86
                && u16::from_be_bytes(table[..2].try_into().unwrap()) >= 1
            {
                let codepages = u32::from_be_bytes(table[78..82].try_into().unwrap());
                assert_eq!(
                    codepages & 0x001e0000,
                    0,
                    "bundled font unexpectedly activates CJK policy: {name}"
                );
            }
        }
    }

    #[test]
    fn caller_font_labels_override_bundled_families_and_keep_explicit_aliases() {
        let caladea = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.load_additional_fonts(&[
            FontFile {
                family: "Document Serif".to_owned(),
                data: caladea.to_vec().into(),
            },
            FontFile {
                family: "Carlito".to_owned(),
                data: caladea.to_vec().into(),
            },
        ]);

        let aliased = manager
            .resolve_font(Some("Document Serif"), false, false)
            .expect("caller label resolves");
        manager.record_font_approximation(aliased, Some("Document Serif"));
        assert!(manager.word_substitution_diagnostics().is_empty());
        assert_eq!(
            manager.fonts[manager.index_of(aliased).unwrap()].family,
            "Caladea"
        );

        let exact = manager
            .resolve_font(Some("Carlito"), false, false)
            .expect("caller label overrides the bundled family");
        assert_eq!(
            manager.fonts[manager.index_of(exact).unwrap()].family,
            "Caladea"
        );

        manager.set_caller_aliases(&[("Document Serif".to_owned(), "Carlito".to_owned())]);
        let explicit = manager
            .resolve_font(Some("Document Serif"), false, false)
            .expect("explicit alias precedes label-derived alias");
        assert_eq!(
            manager.fonts[manager.index_of(explicit).unwrap()].family,
            "Carlito"
        );

        manager.load_additional_fonts(&[FontFile {
            family: "Caladea".to_owned(),
            data: caladea.to_vec().into(),
        }]);
        assert!(manager.caller_aliases.is_empty());

        manager.set_caller_aliases(&[("Arial".to_owned(), "Caladea".to_owned())]);
        let caller_alias = manager
            .resolve_font(Some("Arial"), false, false)
            .expect("explicit alias resolves before mapped fallback");
        manager.record_font_approximation(caller_alias, Some("Arial"));
        assert!(manager.word_substitution_diagnostics().is_empty());
        assert_eq!(
            manager.fonts[manager.index_of(caller_alias).unwrap()].family,
            "Caladea"
        );
        let generic = manager
            .resolve_font(Some("Unmapped Document Family"), false, false)
            .expect("generic fallback remains available");
        assert_eq!(
            manager.fonts[manager.index_of(generic).unwrap()].family,
            "Carlito"
        );
        manager.record_font_approximation(generic, Some("Unmapped Document Family"));
        let diagnostics = manager.word_substitution_diagnostics();
        assert_eq!(diagnostics.len(), 1);
        assert!(diagnostics[0].message.contains("Unmapped Document Family"));
        assert!(manager.current_font_diagnostics().is_empty());
    }

    #[test]
    fn caller_alias_updates_preserve_bytes_and_invalidate_resolution_state() {
        let caladea = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.load_additional_fonts(&[FontFile {
            family: "Caladea".to_owned(),
            data: caladea.to_vec().into(),
        }]);
        let aliases = vec![
            ("Document Serif A".to_owned(), "Caladea".to_owned()),
            ("Document Serif B".to_owned(), "Caladea".to_owned()),
        ];
        assert!(manager.set_caller_aliases(&aliases));

        let first = manager
            .resolve_font(Some("Document Serif A"), false, false)
            .expect("first alias resolves");
        let second = manager
            .resolve_font(Some("Document Serif B"), false, false)
            .expect("second alias resolves");
        let first_data = &manager.fonts[manager.index_of(first).unwrap()].data;
        let second_data = &manager.fonts[manager.index_of(second).unwrap()].data;
        assert!(Arc::ptr_eq(first_data, second_data));
        assert!(!manager.set_caller_aliases(&aliases));

        assert!(
            manager.set_caller_aliases(&[("Document Serif A".to_owned(), "Carlito".to_owned(),)])
        );
        let changed = manager
            .resolve_font(Some("Document Serif A"), false, false)
            .expect("changed alias resolves");
        assert_eq!(
            manager.fonts[manager.index_of(changed).unwrap()].family,
            "Carlito"
        );
        assert!(
            manager.index_of(first).is_some(),
            "loaded faces are retained"
        );
    }

    #[test]
    fn explicit_alias_state_respects_entry_and_retained_byte_ceilings() {
        let aliases = (0..CALLER_ALIAS_MAX_ENTRIES + 32)
            .map(|index| (format!("Document Serif {index}"), "Caladea".to_owned()))
            .collect::<Vec<_>>();
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.set_caller_aliases(&aliases);
        assert_eq!(
            manager.explicit_aliases.as_slice(),
            &aliases[..CALLER_ALIAS_MAX_ENTRIES]
        );
        assert!(manager.explicit_aliases.len() <= CALLER_ALIAS_MAX_ENTRIES);
        assert!(manager.explicit_alias_map.len() <= CALLER_ALIAS_MAX_ENTRIES);

        let retained_large = ("x".repeat(32_760), String::new());
        let byte_limited = vec![
            retained_large.clone(),
            ("discarded bytes".to_owned(), "Caladea".to_owned()),
        ];
        manager.set_caller_aliases(&byte_limited);
        assert_eq!(manager.explicit_aliases, vec![retained_large]);

        let oversized = vec![("x".repeat(40_000), "Caladea".to_owned())];
        manager.set_caller_aliases(&oversized);
        let retained_bytes = manager
            .explicit_aliases
            .iter()
            .map(|(requested, target)| requested.len() + target.len())
            .sum::<usize>()
            + manager
                .explicit_alias_map
                .iter()
                .map(|(requested, target)| requested.len() + target.len())
                .sum::<usize>();
        assert!(retained_bytes <= CALLER_ALIAS_MAX_RETAINED_BYTES);
        assert!(manager.explicit_aliases.is_empty());
        assert!(manager.explicit_alias_map.is_empty());
    }

    #[test]
    fn missing_family_fallback_prefers_a_caller_label_alias() {
        let bundled = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut caller = bundled.to_vec();
        caller.push(0);
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.load_additional_fonts(&[FontFile {
            family: "Carlito".to_owned(),
            data: caller.clone().into(),
        }]);

        let resolved = manager
            .resolve_font(Some("Unlisted Document Family"), false, false)
            .expect("generic fallback resolves");
        let loaded = &manager.fonts[manager.index_of(resolved).unwrap()];
        assert_eq!(loaded.family, "Caladea");
        assert_eq!(loaded.data.as_ref(), caller.as_slice());

        // When both an exact caller family (Bold) and a caller label alias
        // (Regular) match a fallback name, CSS weight ranking must still select
        // the Bold exact caller face rather than letting the alias shadow it.
        let carlito_bold = bundled_font_data()
            .into_iter()
            .find(|(family, data)| {
                *family == "Carlito"
                    && ttf_parser::Face::parse(data, 0)
                        .map(|f| f.is_bold() && !f.is_italic())
                        .unwrap_or(false)
            })
            .expect("Carlito Bold is bundled")
            .1;
        let mut bold_caller = carlito_bold.to_vec();
        bold_caller.push(0);
        let mut ranked = FontManager::new_deterministic().expect("bundled fonts load");
        ranked.load_additional_fonts(&[
            FontFile {
                family: "Carlito".to_owned(),
                data: caller.into(),
            },
            FontFile {
                family: "Carlito".to_owned(),
                data: bold_caller.clone().into(),
            },
        ]);
        let resolved_bold = ranked
            .resolve_font(Some("Unlisted Document Family"), true, false)
            .expect("bold generic fallback resolves");
        let loaded_bold = &ranked.fonts[ranked.index_of(resolved_bold).unwrap()];
        assert_eq!(loaded_bold.family, "Carlito");
        assert_eq!(loaded_bold.data.as_ref(), bold_caller.as_slice());
    }

    #[test]
    fn label_alias_prefers_caller_bytes_over_bundled_same_family() {
        let bundled = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut caller = bundled.to_vec();
        caller.push(0);
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.load_additional_fonts(&[FontFile {
            family: "Document Serif".to_owned(),
            data: caller.clone().into(),
        }]);

        let resolved = manager
            .resolve_font(Some("Document Serif"), false, false)
            .expect("caller label resolves");
        let loaded = &manager.fonts[manager.index_of(resolved).unwrap()];
        assert_eq!(loaded.family, "Caladea");
        assert_eq!(loaded.data.as_ref(), caller.as_slice());
        assert_ne!(loaded.data.as_ref(), bundled);
    }

    #[test]
    fn case_only_caller_labels_resolve_to_the_supplied_face() {
        let bundled = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut caller = bundled.to_vec();
        caller.push(0);
        let mut manager = FontManager::new_deterministic().expect("bundled fonts load");
        manager.load_additional_fonts(&[FontFile {
            family: "caladea".to_owned(),
            data: caller.clone().into(),
        }]);

        let resolved = manager
            .resolve_font(Some("caladea"), false, false)
            .expect("case-only caller label resolves");
        let loaded = &manager.fonts[manager.index_of(resolved).unwrap()];
        assert_eq!(loaded.family, "Caladea");
        assert_eq!(loaded.data.as_ref(), caller.as_slice());
    }

    #[test]
    fn constructor_label_alias_survives_additional_font_replacement() {
        let caladea = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let carlito = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Carlito")
            .expect("Carlito is bundled")
            .1;
        let mut constructor = caladea.to_vec();
        constructor.push(0);
        let mut manager =
            FontManager::new_with_fonts(vec![("Document Serif".to_owned(), constructor.clone())]);

        manager.load_additional_fonts(&[FontFile {
            family: "Additional Sans".to_owned(),
            data: carlito.to_vec().into(),
        }]);

        let resolved = manager
            .resolve_font(Some("Document Serif"), false, false)
            .expect("constructor label still resolves");
        let loaded = &manager.fonts[manager.index_of(resolved).unwrap()];
        assert_eq!(loaded.family, "Caladea");
        assert_eq!(loaded.data.as_ref(), constructor.as_slice());
    }

    #[test]
    fn constructor_family_priority_survives_additional_font_replacement() {
        let caladea = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut constructor = caladea.to_vec();
        constructor.push(0);
        let mut replacement = caladea.to_vec();
        replacement.extend_from_slice(&[0, 0]);
        let mut manager =
            FontManager::new_with_fonts(vec![("Document Serif".to_owned(), constructor.clone())]);

        manager.load_additional_fonts(&[FontFile {
            family: "Caladea".to_owned(),
            data: replacement.into(),
        }]);

        let resolved = manager
            .resolve_font(Some("Caladea"), false, false)
            .expect("constructor family still resolves");
        let loaded = &manager.fonts[manager.index_of(resolved).unwrap()];
        assert_eq!(loaded.data.as_ref(), constructor.as_slice());
    }

    #[test]
    fn caller_face_selection_matches_fontdb_css_rules() {
        let caladea = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Caladea")
            .expect("Caladea is bundled")
            .1;
        let mut source = fontdb::Database::new();
        source.load_font_data(caladea.to_vec());
        let template = source.faces().next().expect("Caladea has a face").clone();
        let mut db = fontdb::Database::new();
        let mut add_face = |weight: u16, stretch: fontdb::Stretch, style: fontdb::Style| {
            let mut face = template.clone();
            face.weight = fontdb::Weight(weight);
            face.stretch = stretch;
            face.style = style;
            db.push_face_info(face)
        };

        let weight_300 = add_face(300, fontdb::Stretch::Normal, fontdb::Style::Normal);
        let weight_500 = add_face(500, fontdb::Stretch::Normal, fontdb::Style::Normal);
        let weight_600 = add_face(600, fontdb::Stretch::Normal, fontdb::Style::Normal);
        let weight_800 = add_face(800, fontdb::Stretch::Normal, fontdb::Style::Normal);
        let expanded = add_face(400, fontdb::Stretch::SemiExpanded, fontdb::Style::Normal);
        let condensed = add_face(400, fontdb::Stretch::SemiCondensed, fontdb::Style::Normal);
        let normal = add_face(400, fontdb::Stretch::Normal, fontdb::Style::Normal);
        let italic = add_face(400, fontdb::Stretch::Normal, fontdb::Style::Italic);

        assert_eq!(
            best_caller_face(
                &db,
                &[weight_300, weight_500],
                fontdb::Weight::NORMAL,
                fontdb::Style::Normal,
            ),
            Some(weight_500)
        );
        assert_eq!(
            best_caller_face(
                &db,
                &[weight_600, weight_800],
                fontdb::Weight::BOLD,
                fontdb::Style::Normal,
            ),
            Some(weight_800)
        );
        assert_eq!(
            best_caller_face(
                &db,
                &[expanded, condensed],
                fontdb::Weight::NORMAL,
                fontdb::Style::Normal,
            ),
            Some(condensed)
        );
        assert_eq!(
            best_caller_face(
                &db,
                &[normal, italic],
                fontdb::Weight::NORMAL,
                fontdb::Style::Oblique,
            ),
            Some(italic)
        );
    }

    #[test]
    fn fx220_embedded_physical_body_serves_two_thousand_aliases_atomically() {
        let body: Arc<[u8]> = Arc::from(include_bytes!("../fonts/Caladea-Regular.ttf").as_slice());
        let names = (0..2000)
            .map(|index| format!("FX220 Alias {index}"))
            .collect::<Vec<_>>();
        let sources = vec![(names, body.clone())];
        let mut manager = FontManager::new_deterministic().unwrap();
        let base = manager.db.len();
        assert!(manager.load_embedded_fonts(&sources).unwrap());
        assert_eq!(manager.db.len(), base + 1);
        let mut ids = Vec::new();
        let mut data = Vec::new();
        for index in [0, 999, 1999] {
            let id = manager
                .resolve_font(Some(&format!("FX220 Alias {index}")), false, false)
                .unwrap();
            data.push(manager.font_data(id).unwrap().data);
            ids.push(id);
        }
        assert!(Arc::ptr_eq(&data[0], &data[1]) && Arc::ptr_eq(&data[1], &data[2]));
        assert_eq!(data[0].as_ref(), body.as_ref());
        let cache = manager.cache.len();
        assert!(!manager.load_embedded_fonts(&sources).unwrap());
        assert_eq!(manager.cache.len(), cache);
        assert_eq!(
            manager
                .resolve_font(Some("FX220 Alias 0"), false, false)
                .unwrap(),
            ids[0]
        );
        let refused = vec![(vec!["too many".to_owned(); 16_385], body.clone())];
        assert!(manager.load_embedded_fonts(&refused).is_err());
        assert!(
            manager
                .load_embedded_fonts(&[(
                    vec!["malformed".to_owned()],
                    Arc::from([0_u8; 16].as_slice())
                )])
                .is_err()
        );
        let mut hostile_collection = b"ttcf\x00\x01\x00\x00".to_vec();
        hostile_collection.extend_from_slice(&u32::MAX.to_be_bytes());
        assert!(
            manager
                .load_embedded_fonts(&[(
                    vec!["hostile collection".to_owned()],
                    Arc::from(hostile_collection)
                )])
                .is_err()
        );
        assert_eq!(manager.cache.len(), cache);
        assert_eq!(manager.db.len(), base + 1);
        assert_eq!(
            manager
                .resolve_font(Some("FX220 Alias 0"), false, false)
                .unwrap(),
            ids[0]
        );
        let caller = include_bytes!("../fonts/Carlito-Regular.ttf").to_vec();
        manager.load_additional_fonts(&[FontFile {
            family: "FX220 Alias 1999".to_owned(),
            data: caller.clone().into(),
        }]);
        let id = manager
            .resolve_font(Some("FX220 Alias 1999"), false, false)
            .unwrap();
        assert_eq!(manager.font_data(id).unwrap().data.as_ref(), caller);
        let id = manager
            .resolve_font(Some("FX220 Alias 999"), false, false)
            .unwrap();
        assert_eq!(manager.font_data(id).unwrap().data.as_ref(), body.as_ref());
        assert!(manager.load_embedded_fonts(&[]).unwrap());
        assert!(manager.embedded_aliases.is_empty());
    }

    #[test]
    fn fx220_embedded_four_faces_preserve_css_and_caller_priority() {
        let face_data: [&[u8]; 4] = [
            include_bytes!("../fonts/Caladea-Regular.ttf"),
            include_bytes!("../fonts/Caladea-Bold.ttf"),
            include_bytes!("../fonts/Caladea-Italic.ttf"),
            include_bytes!("../fonts/Caladea-BoldItalic.ttf"),
        ];
        let sources = face_data
            .iter()
            .map(|data| (vec!["Embedded FX220".to_owned()], Arc::<[u8]>::from(*data)))
            .collect::<Vec<_>>();
        let mut manager = FontManager::new_deterministic().unwrap();
        manager.load_embedded_fonts(&sources).unwrap();
        for (index, (bold, italic)) in [(false, false), (true, false), (false, true), (true, true)]
            .into_iter()
            .enumerate()
        {
            let id = manager
                .resolve_font(Some("Embedded FX220"), bold, italic)
                .unwrap();
            assert_eq!(
                manager.font_data(id).unwrap().data.as_ref(),
                face_data[index]
            );
        }
        let caller = include_bytes!("../fonts/Carlito-Regular.ttf").to_vec();
        let mut constructor =
            FontManager::new_with_fonts(vec![("Embedded FX220".to_owned(), caller.clone())]);
        constructor.load_embedded_fonts(&sources).unwrap();
        let id = constructor
            .resolve_font(Some("Embedded FX220"), false, false)
            .unwrap();
        assert_eq!(constructor.font_data(id).unwrap().data.as_ref(), caller);
        manager.load_additional_fonts(&[FontFile {
            family: "Embedded FX220".to_owned(),
            data: caller.clone().into(),
        }]);
        let id = manager
            .resolve_font(Some("Embedded FX220"), false, false)
            .unwrap();
        assert_eq!(manager.font_data(id).unwrap().data.as_ref(), caller);
    }

    #[test]
    fn fx220_cross_bucket_ranking_retains_constructor_and_css_precedence() {
        let family = "FX220CX";
        let exact = font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), family);
        let alias = include_bytes!("../fonts/Carlito-Regular.ttf").to_vec();
        let bold = include_bytes!("../fonts/Carlito-Bold.ttf").to_vec();
        let italic = include_bytes!("../fonts/Carlito-Italic.ttf").to_vec();
        let bold_italic = include_bytes!("../fonts/Carlito-BoldItalic.ttf").to_vec();
        for (constructor, additional) in [
            (exact.clone(), alias.clone()),
            (alias.clone(), exact.clone()),
        ] {
            let mut manager =
                FontManager::new_with_fonts(vec![(family.to_owned(), constructor.clone())]);
            let files = vec![FontFile {
                family: family.to_owned(),
                data: additional.into(),
            }];
            assert!(manager.load_additional_fonts(&files));
            let id = manager.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(manager.font_data(id).unwrap().data.as_ref(), constructor);
            assert!(!manager.load_additional_fonts(&files));
            assert_eq!(
                manager.resolve_font(Some(family), false, false).unwrap(),
                id
            );
            assert!(manager.load_additional_fonts(&[
                FontFile {
                    family: family.to_owned(),
                    data: bold.clone().into()
                },
                FontFile {
                    family: family.to_owned(),
                    data: italic.clone().into()
                },
                FontFile {
                    family: family.to_owned(),
                    data: bold_italic.clone().into()
                },
            ]));
            for (is_bold, is_italic, expected) in [
                (true, false, &bold),
                (false, true, &italic),
                (true, true, &bold_italic),
            ] {
                let id = manager
                    .resolve_font(Some(family), is_bold, is_italic)
                    .unwrap();
                assert_eq!(manager.font_data(id).unwrap().data.as_ref(), expected);
            }
        }
        let mut manager = FontManager::new_deterministic().unwrap();
        for files in [
            vec![exact.clone(), alias.clone()],
            vec![alias.clone(), exact.clone()],
        ] {
            let expected = files.last().unwrap().clone();
            manager.load_additional_fonts(
                &files
                    .into_iter()
                    .map(|data| FontFile {
                        family: family.to_owned(),
                        data: data.into(),
                    })
                    .collect::<Vec<_>>(),
            );
            let id = manager.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(manager.font_data(id).unwrap().data.as_ref(), expected);
        }
        manager.set_caller_aliases(&[("Explicit FX220".to_owned(), family.to_owned())]);
        let direct = manager.resolve_font(Some(family), false, false).unwrap();
        let indirect = manager
            .resolve_font(Some("Explicit FX220"), false, false)
            .unwrap();
        assert_eq!(
            manager.font_data(direct).unwrap().data,
            manager.font_data(indirect).unwrap().data
        );
        assert!(
            manager
                .resolve_font(Some("Missing FX220"), false, false)
                .is_ok()
        );
    }

    #[test]
    fn fx195_equal_rank_caller_faces_select_last_loaded_original_bytes() {
        let family = "FX195CX";
        let first = font_with_family(include_bytes!("../fonts/Carlito-Regular.ttf"), family);
        let second = font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), family);
        assert_ne!(first, second);
        let mut constructor = FontManager::new_with_fonts(vec![
            ("Constructor Alias".to_owned(), first.clone()),
            ("Constructor Alias".to_owned(), second.clone()),
        ]);
        for requested in [family, "Constructor Alias"] {
            let selected = constructor
                .resolve_font(Some(requested), false, false)
                .unwrap();
            assert_eq!(
                constructor.font_data(selected).unwrap().data.as_ref(),
                first
            );
        }
        assert!(constructor.load_additional_fonts(&[FontFile {
            family: family.to_owned(),
            data: second.clone().into(),
        }]));
        for requested in [family, "Constructor Alias"] {
            let selected = constructor
                .resolve_font(Some(requested), false, false)
                .unwrap();
            assert_eq!(
                constructor.font_data(selected).unwrap().data.as_ref(),
                first
            );
        }
        let mut manager = FontManager::new_deterministic().unwrap();
        let mut files = vec![
            FontFile {
                family: family.to_owned(),
                data: first.clone().into(),
            },
            FontFile {
                family: family.to_owned(),
                data: second.clone().into(),
            },
        ];
        assert!(manager.load_additional_fonts(&files));
        let selected = manager.resolve_font(Some(family), false, false).unwrap();
        assert_eq!(manager.font_data(selected).unwrap().data.as_ref(), second);
        assert_eq!(manager.font_data(selected).unwrap().face_index, 0);
        assert!(!manager.load_additional_fonts(&files));
        assert_eq!(
            manager.resolve_font(Some(family), false, false).unwrap(),
            selected
        );

        files.reverse();
        assert!(manager.load_additional_fonts(&files));
        let selected = manager.resolve_font(Some(family), false, false).unwrap();
        assert_eq!(manager.font_data(selected).unwrap().data.as_ref(), first);
        assert_eq!(manager.font_data(selected).unwrap().face_index, 0);

        let bold = font_with_family(include_bytes!("../fonts/Carlito-Bold.ttf"), family);
        assert!(constructor.load_additional_fonts(&[FontFile {
            family: family.to_owned(),
            data: bold.clone().into(),
        }]));
        let selected = constructor.resolve_font(Some(family), true, false).unwrap();
        assert_eq!(constructor.font_data(selected).unwrap().data.as_ref(), bold);
        assert!(!constructor.font_data(selected).unwrap().synthetic_bold);
        assert!(manager.load_additional_fonts(&[
            FontFile {
                family: family.to_owned(),
                data: bold.clone().into(),
            },
            FontFile {
                family: family.to_owned(),
                data: second.clone().into(),
            },
        ]));
        let selected = manager.resolve_font(Some(family), true, false).unwrap();
        assert_eq!(manager.font_data(selected).unwrap().data.as_ref(), bold);
        assert!(!manager.font_data(selected).unwrap().synthetic_bold);
        let regular = manager.resolve_font(Some(family), false, false).unwrap();
        assert_eq!(manager.font_data(regular).unwrap().data.as_ref(), second);
    }

    fn font_with_family(source: &[u8], family: &str) -> Vec<u8> {
        assert!(family.is_ascii() && !family.is_empty());
        let mut font = source.to_vec();
        let table_count = u16::from_be_bytes([font[4], font[5]]) as usize;
        let record = (0..table_count)
            .map(|table| 12 + table * 16)
            .find(|record| &font[*record..*record + 4] == b"name")
            .expect("font has name table");
        let offset = u32::from_be_bytes(font[record + 8..record + 12].try_into().unwrap()) as usize;
        let length =
            u32::from_be_bytes(font[record + 12..record + 16].try_into().unwrap()) as usize;
        let mut names = font[offset..offset + length].to_vec();
        let count = u16::from_be_bytes([names[2], names[3]]) as usize;
        let strings = u16::from_be_bytes([names[4], names[5]]) as usize;
        for index in 0..count {
            let entry = 6 + index * 12;
            let platform = u16::from_be_bytes([names[entry], names[entry + 1]]);
            let name_id = u16::from_be_bytes([names[entry + 6], names[entry + 7]]);
            if !matches!(name_id, 1 | 16) {
                continue;
            }
            let encoded = match platform {
                0 | 3 => family
                    .encode_utf16()
                    .flat_map(u16::to_be_bytes)
                    .collect::<Vec<_>>(),
                1 => family.as_bytes().to_vec(),
                _ => continue,
            };
            let string_offset = u16::try_from(names.len() - strings).unwrap();
            let length = u16::try_from(encoded.len()).unwrap();
            names[entry + 8..entry + 10].copy_from_slice(&length.to_be_bytes());
            names[entry + 10..entry + 12].copy_from_slice(&string_offset.to_be_bytes());
            names.extend_from_slice(&encoded);
        }
        let checksum = |data: &[u8]| {
            data.chunks(4).fold(0u32, |sum, chunk| {
                let mut word = [0; 4];
                word[..chunk.len()].copy_from_slice(chunk);
                sum.wrapping_add(u32::from_be_bytes(word))
            })
        };
        while !font.len().is_multiple_of(4) {
            font.push(0);
        }
        let new_offset = u32::try_from(font.len()).unwrap();
        font[record + 4..record + 8].copy_from_slice(&checksum(&names).to_be_bytes());
        font[record + 8..record + 12].copy_from_slice(&new_offset.to_be_bytes());
        font[record + 12..record + 16]
            .copy_from_slice(&u32::try_from(names.len()).unwrap().to_be_bytes());
        font.extend_from_slice(&names);
        let head = (0..table_count)
            .map(|table| 12 + table * 16)
            .find(|record| &font[*record..*record + 4] == b"head")
            .unwrap();
        let head_offset =
            u32::from_be_bytes(font[head + 8..head + 12].try_into().unwrap()) as usize;
        let head_length =
            u32::from_be_bytes(font[head + 12..head + 16].try_into().unwrap()) as usize;
        font[head_offset + 8..head_offset + 12].fill(0);
        let head_checksum = checksum(&font[head_offset..head_offset + head_length]);
        font[head + 4..head + 8].copy_from_slice(&head_checksum.to_be_bytes());
        let adjustment = 0xb1b0afba_u32.wrapping_sub(checksum(&font));
        font[head_offset + 8..head_offset + 12].copy_from_slice(&adjustment.to_be_bytes());
        assert_eq!(checksum(&font), 0xb1b0afba);
        font
    }

    fn test_ttc(fonts: &[&[u8]]) -> Vec<u8> {
        let header_len = 12 + fonts.len() * 4;
        let mut collection = vec![0u8; header_len];
        collection[0..4].copy_from_slice(b"ttcf");
        collection[4..8].copy_from_slice(&0x0001_0000u32.to_be_bytes());
        collection[8..12].copy_from_slice(&(fonts.len() as u32).to_be_bytes());

        for (font_number, font) in fonts.iter().enumerate() {
            while !collection.len().is_multiple_of(4) {
                collection.push(0);
            }
            let collection_offset = collection.len();
            collection[12 + font_number * 4..16 + font_number * 4]
                .copy_from_slice(&(collection_offset as u32).to_be_bytes());

            let mut adjusted = font.to_vec();
            let table_count = u16::from_be_bytes([adjusted[4], adjusted[5]]) as usize;
            for table in 0..table_count {
                let offset_position = 12 + table * 16 + 8;
                let offset = u32::from_be_bytes(
                    adjusted[offset_position..offset_position + 4]
                        .try_into()
                        .expect("table offset"),
                );
                adjusted[offset_position..offset_position + 4]
                    .copy_from_slice(&(offset + collection_offset as u32).to_be_bytes());
            }
            collection.extend_from_slice(&adjusted);
        }
        collection
    }

    #[test]
    fn deterministic_font_manager_uses_only_bundled_fonts() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");

        assert_eq!(fm.db.faces().count(), bundled_font_data().len());
        assert!(fm.resolve_font(Some("Arial"), false, false).is_ok());
    }

    #[cfg(feature = "system-fonts")]
    #[test]
    fn normal_font_discovery_initializes_once_per_process() {
        let _first = FontManager::new();
        let _second = FontManager::new();
        assert_eq!(SYSTEM_FONT_DISCOVERY_RUNS.load(Ordering::Relaxed), 1);

        let _deterministic =
            FontManager::new_deterministic().expect("bundled font manager should load");
        let _caller = FontManager::new_with_fonts(Vec::new());
        assert_eq!(SYSTEM_FONT_DISCOVERY_RUNS.load(Ordering::Relaxed), 1);
    }

    #[cfg(feature = "system-fonts")]
    #[test]
    fn file_backed_collection_faces_share_one_byte_buffer() {
        let suffix = format!("{}-{:?}", std::process::id(), std::thread::current().id());
        let first_path = std::env::temp_dir().join(format!("rdocx-font-cache-{suffix}-a.ttf"));
        let second_path = std::env::temp_dir().join(format!("rdocx-font-cache-{suffix}-b.ttf"));
        let collection = test_ttc(&[bundled_font_data()[0].1, bundled_font_data()[4].1]);
        std::fs::write(&first_path, &collection).expect("write first temporary collection");
        std::fs::write(&second_path, &collection).expect("write second temporary collection");

        let mut db = fontdb::Database::new();
        db.load_font_file(&first_path).expect("load first TTC");
        db.load_font_file(&second_path).expect("load second TTC");
        let canonical_first = std::fs::canonicalize(&first_path).unwrap();
        let canonical_second = std::fs::canonicalize(&second_path).unwrap();
        let first_ids = db
            .faces()
            .filter_map(|face| match &face.source {
                fontdb::Source::File(path) if path == &first_path || path == &canonical_first => {
                    Some(face.id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        let second_id = db
            .faces()
            .find_map(|face| match &face.source {
                fontdb::Source::File(path) if path == &second_path || path == &canonical_second => {
                    Some(face.id)
                }
                _ => None,
            })
            .expect("second TTC face");
        assert_eq!(first_ids.len(), 2);

        let mut memory = HashMap::new();
        let (first_face, first_index) =
            font_data_for_face(&db, first_ids[0], &mut memory).expect("first TTC face bytes");
        let (second_face, second_index) =
            font_data_for_face(&db, first_ids[1], &mut memory).expect("second TTC face bytes");
        let (other_file, _) =
            font_data_for_face(&db, second_id, &mut memory).expect("other TTC bytes");
        assert_ne!(first_index, second_index);
        assert!(Arc::ptr_eq(&first_face, &second_face));
        assert!(!Arc::ptr_eq(&first_face, &other_file));

        std::fs::remove_file(first_path).expect("remove first temporary font");
        std::fs::remove_file(second_path).expect("remove second temporary font");
    }

    #[test]
    fn issue290_pair_permission_is_exact_and_invalidates_only_changed_work() {
        let mut manager = FontManager::new_deterministic().unwrap();
        assert_eq!(manager.optional_gpos_pair_kerning_permission(), None);
        let font = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let enabled = manager
            .shape_text_with_kerning(font, "AVATAR To", 11.0, true)
            .unwrap();
        let disabled = manager
            .shape_text_with_kerning(font, "AVATAR To", 11.0, false)
            .unwrap();
        assert_ne!(enabled.advances, disabled.advances);
        let before = manager.shaping_memo_counts();
        assert!(!manager.set_optional_gpos_pair_kerning_permission(None));
        assert_eq!(manager.shaping_memo_counts(), before);
        assert!(manager.set_optional_gpos_pair_kerning_permission(Some(false)));
        assert_eq!(manager.shaping_memo_counts(), (0, 0, 0, 0));
        assert_eq!(
            manager
                .shape_text_with_kerning(font, "AVATAR To", 11.0, true)
                .unwrap()
                .advances,
            disabled.advances
        );
        let count = manager.shaping_memo_counts();
        assert!(!manager.set_optional_gpos_pair_kerning_permission(Some(false)));
        assert_eq!(manager.shaping_memo_counts(), count);
        assert!(manager.set_optional_gpos_pair_kerning_permission(Some(true)));
        assert_eq!(
            manager
                .shape_text_with_kerning(font, "AVATAR To", 11.0, true)
                .unwrap()
                .advances,
            enabled.advances
        );
        assert!(manager.set_optional_gpos_pair_kerning_permission(Some(false)));
        manager.load_additional_fonts(&[FontFile {
            family: "Carlito".into(),
            data: include_bytes!("../fonts/Carlito-Regular.ttf")
                .to_vec()
                .into(),
        }]);
        assert_eq!(manager.optional_gpos_pair_kerning_permission(), Some(false));
        assert_eq!(manager.shaping_memo_counts(), (0, 0, 0, 0));
        let replacement = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        assert_eq!(
            manager
                .shape_text_with_kerning(replacement, "AVATAR To", 11.0, true)
                .unwrap()
                .advances,
            disabled.advances
        );
    }

    #[test]
    fn issue290_pair_gate_binds_actual_text_and_segment_properties() {
        let mut manager = FontManager::new_deterministic().unwrap();
        let id = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let font = manager.get_font(id).unwrap();
        for (text, expected) in [
            ("AVATAR To", true),
            ("A", true),
            (" A ", true),
            ("", false),
            ("   ", false),
            ("AVATAR\tTo", false),
            ("AVATAR Τo", false),
            ("AVATAR To!", false),
            ("ÁVATAR To", false),
        ] {
            let mut buffer = harfrust::UnicodeBuffer::new();
            buffer.push_str(text);
            buffer.guess_segment_properties();
            assert_eq!(
                optional_gpos_pair_request_is_supported(font, text, &buffer),
                expected,
                "{text:?}"
            );
        }
        let mut initialized = Vec::new();
        for text in ["AVATAR To", "AVATAR Τo"] {
            let mut buffer = harfrust::UnicodeBuffer::new();
            buffer.push_str(text);
            buffer.guess_segment_properties();
            assert_eq!(text.chars().count(), 9);
            assert_eq!(buffer.script(), harfrust::script::LATIN);
            assert_eq!(buffer.direction(), harfrust::Direction::LeftToRight);
            assert!(buffer.language().is_none());
            initialized.push(optional_gpos_pair_request_is_supported(font, text, &buffer));
        }
        assert_eq!(initialized, [true, false]);
        for override_kind in 0..3 {
            let mut buffer = harfrust::UnicodeBuffer::new();
            buffer.push_str("AVATAR To");
            buffer.guess_segment_properties();
            match override_kind {
                0 => buffer.set_direction(harfrust::Direction::RightToLeft),
                1 => buffer.set_script(harfrust::script::GREEK),
                _ => buffer.set_language("en".parse().unwrap()),
            }
            assert!(!optional_gpos_pair_request_is_supported(
                font,
                "AVATAR To",
                &buffer
            ));
        }
        let greek = manager
            .shape_text_with_kerning(id, "AVATAR Τo", 11.0, true)
            .unwrap();
        manager.set_optional_gpos_pair_kerning_permission(Some(false));
        assert_eq!(
            manager
                .shape_text_with_kerning(id, "AVATAR Τo", 11.0, true)
                .unwrap()
                .advances,
            greek.advances
        );
        assert_eq!(
            manager.shape_text(id, "AVATAR To", 11.0).unwrap().advances,
            {
                manager.set_optional_gpos_pair_kerning_permission(None);
                manager.shape_text(id, "AVATAR To", 11.0).unwrap().advances
            }
        );
    }

    // Real borrowed reader input with a complete Latin default kern feature,
    // one exclusive PairPos2, one class per side and a readable matrix cell.
    fn issue290_pair_layout(shared: bool) -> Vec<u8> {
        let mut scripts = vec![
            0, 1, b'l', b'a', b't', b'n', 0, 8, 0, 4, 0, 0, 0, 0, 255, 255, 0, 1, 0, 0,
        ];
        let mut features = if shared {
            vec![
                0, 2, b'k', b'e', b'r', b'n', 0, 14, b'x', b'x', b'x', b'x', 0, 20,
            ]
        } else {
            vec![0, 1, b'k', b'e', b'r', b'n', 0, 8]
        };
        features.extend([0, 0, 0, 1, 0, 0]);
        if shared {
            features.extend([0, 0, 0, 1, 0, 0]);
        }
        let lookups = [
            0, 1, 0, 4, 0, 2, 0, 0, 0, 1, 0, 8, 0, 2, 0, 18, 0, 4, 0, 0, 0, 24, 0, 24, 0, 1, 0, 1,
            255, 246, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 0,
        ];
        let feature_at = 10 + scripts.len();
        let lookup_at = feature_at + features.len();
        let mut data = vec![0, 1, 0, 0, 0, 10];
        data.extend((feature_at as u16).to_be_bytes());
        data.extend((lookup_at as u16).to_be_bytes());
        data.append(&mut scripts);
        data.extend(features);
        data.extend(lookups);
        data
    }

    #[test]
    fn issue290_pair_metadata_rejects_incomplete_or_nonexclusive_programs() {
        let valid = issue290_pair_layout(false);
        assert_eq!(optional_pair_layout(&valid, true, 3), Some(true));
        assert_eq!(
            optional_pair_layout(&issue290_pair_layout(true), true, 3),
            None
        );
        let lookup = usize::from(optional_pair_u16(&valid, 8).unwrap());
        let pair = lookup + 12;
        for (at, value) in [
            (0, 2),
            (22, 1),
            (24, 0),         // version, LookupOrder, required feature
            (lookup + 6, 1), // lookup flags
            (pair, 1),
            (pair + 4, 0x44),
            (pair + 6, 4), // format, device, value2
            (pair + 12, 0),
            (pair + 16, 255), // zero classes, still valid signed matrix differs
            (pair + 20, 99),
            (pair + 30, 1),
        ] {
            // glyph and class bounds
            let mut changed = valid.clone();
            changed[at..at + 2].copy_from_slice(&(value as u16).to_be_bytes());
            if at == pair + 16 {
                assert_eq!(optional_pair_layout(&changed, true, 3), Some(true));
            } else {
                assert_eq!(optional_pair_layout(&changed, true, 3), None, "offset {at}");
            }
        }
        let mut extension = valid.clone();
        extension[lookup + 4..lookup + 6].copy_from_slice(&9u16.to_be_bytes());
        extension.splice(pair..pair, [0, 1, 0, 2, 0, 0, 0, 8]);
        assert_eq!(optional_pair_layout(&extension, true, 3), Some(true));
        extension[pair + 2..pair + 4].copy_from_slice(&9u16.to_be_bytes());
        assert_eq!(
            optional_pair_layout(&extension, true, 3),
            None,
            "extensions cannot chain"
        );
        for end in [0, 9, lookup, pair + 17, valid.len() - 1] {
            assert_eq!(optional_pair_layout(&valid[..end], true, 3), None);
        }
        assert_eq!(
            optional_pair_layout(&valid, false, 3),
            None,
            "GSUB kern is never optional positioning authority"
        );
        for bytes in [vec![0, 1, 0, 0], vec![0, 1, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]] {
            assert_eq!(optional_pair_gdef(&bytes, 3), None);
        }
    }

    #[test]
    fn issue290_both_real_shapers_preserve_other_features_and_unknown_faces() {
        let mut manager = FontManager::new_deterministic().unwrap();
        let font = manager.resolve_font(Some("Carlito"), false, false).unwrap();
        let properties = (TextScript::Latin, None, TextDirection::LeftToRight);
        for small_caps in [false, true] {
            let enabled = manager
                .shape_explicit_with_small_caps(
                    font,
                    "Avatar To",
                    11.0,
                    properties,
                    small_caps,
                    Some(true),
                    None,
                )
                .unwrap();
            let disabled = manager
                .shape_explicit_with_small_caps(
                    font,
                    "Avatar To",
                    11.0,
                    properties,
                    small_caps,
                    Some(false),
                    None,
                )
                .unwrap();
            assert_ne!(enabled.x_advances, disabled.x_advances);
            manager.set_optional_gpos_pair_kerning_permission(Some(false));
            let actual = manager
                .shape_explicit_with_small_caps(
                    font,
                    "Avatar To",
                    11.0,
                    properties,
                    small_caps,
                    Some(true),
                    None,
                )
                .unwrap();
            assert_eq!(actual.glyph_ids, disabled.glyph_ids);
            assert_eq!(actual.x_advances, disabled.x_advances);
            assert_eq!(actual.y_advances, disabled.y_advances);
            assert_eq!(actual.x_offsets, disabled.x_offsets);
            assert_eq!(actual.y_offsets, disabled.y_offsets);
            assert_eq!(actual.clusters, disabled.clusters);
            manager.set_optional_gpos_pair_kerning_permission(None);
        }
        let old = manager
            .resolve_font(Some("Liberation Sans"), false, false)
            .unwrap();
        let face = ttf_parser::Face::parse(&manager.get_font(old).unwrap().data, 0).unwrap();
        assert!(
            face.raw_face()
                .table(ttf_parser::Tag::from_bytes(b"kern"))
                .is_some()
        );
        let on = manager
            .shape_text_with_kerning(old, "AVATAR To", 11.0, true)
            .unwrap();
        let off = manager
            .shape_text_with_kerning(old, "AVATAR To", 11.0, false)
            .unwrap();
        assert_ne!(on.advances, off.advances);
        manager.set_optional_gpos_pair_kerning_permission(Some(false));
        assert_eq!(
            manager
                .shape_text_with_kerning(old, "AVATAR To", 11.0, true)
                .unwrap()
                .advances,
            on.advances
        );
    }

    #[test]
    fn shaping_memo_uses_complete_text_size_and_font_identity() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let regular = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let bold = fm.resolve_font(Some("Carlito"), true, false).unwrap();

        let first = fm.shape_text(regular, "exact text", 11.0).unwrap();
        let repeat = fm.shape_text(regular, "exact text", 11.0).unwrap();
        assert_eq!(first.glyph_ids, repeat.glyph_ids);
        assert_eq!(fm.shaping_memo_counts().0, 1);

        fm.shape_text(regular, "different text", 11.0).unwrap();
        fm.shape_text(regular, "exact text", 12.0).unwrap();
        fm.shape_text(bold, "exact text", 11.0).unwrap();
        assert_eq!(fm.shaping_memo_counts().1, 4);

        let replacement = FontFile {
            family: "Carlito".to_owned(),
            data: bundled_font_data()[1].1.to_vec().into(),
        };
        fm.load_additional_fonts(&[replacement]);
        assert_eq!(fm.shaping_memo_counts(), (0, 0, 0, 0));
        let replacement_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fm.shape_text(replacement_id, "exact text", 11.0).unwrap();
        assert_eq!(fm.shaping_memo_counts().1, 1);
        let mut explicit = FontManager::new_deterministic().unwrap();
        let face = explicit
            .resolve_font(Some("Carlito"), false, false)
            .unwrap();
        let default = explicit.shape_text(face, "AVATAR To", 20.0).unwrap();
        let off = explicit
            .shape_text_with_kerning(face, "AVATAR To", 20.0, false)
            .unwrap();
        let on = explicit
            .shape_text_with_kerning(face, "AVATAR To", 20.0, true)
            .unwrap();
        assert_eq!(default.glyph_ids, on.glyph_ids);
        assert_eq!(default.advances, on.advances);
        assert!(off.width > on.width);
        for _ in 0..2 {
            assert_eq!(
                explicit
                    .shape_text(face, "AVATAR To", 20.0)
                    .unwrap()
                    .advances,
                default.advances
            );
            assert_eq!(
                explicit
                    .shape_text_with_kerning(face, "AVATAR To", 20.0, false)
                    .unwrap()
                    .advances,
                off.advances
            );
            assert_eq!(
                explicit
                    .shape_text_with_kerning(face, "AVATAR To", 20.0, true)
                    .unwrap()
                    .advances,
                on.advances
            );
        }
        assert_eq!(explicit.shaping_memo_counts().2, 3);
        let base = multilingual_test_segment(&mut explicit, "AVATAR", 20.0, None);
        assert!(
            explicit
                .shape_paragraph_with_kerning(
                    vec![(base.clone(), None)],
                    TextDirection::LeftToRight,
                    false,
                    &[],
                    true
                )
                .is_err()
        );
        let mut language = String::with_capacity(2048);
        language.push_str("en-US");
        let mut span = explicit
            .shape_paragraph_with_kerning(
                vec![(base, Some(language))],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap()
            .remove(0);
        assert_eq!(span.kerning_override(), Some(false));
        assert!(span.uses_legacy_shaping());
        assert_eq!(span.x_advances.capacity(), span.x_advances.len());
        assert_eq!(span.y_advances.capacity(), span.y_advances.len());
        assert_eq!(span.x_offsets.capacity(), span.x_offsets.len());
        assert_eq!(span.y_offsets.capacity(), span.y_offsets.len());
        assert_eq!(span.clusters.capacity(), span.clusters.len());
        assert_eq!(span.language.as_ref().unwrap().capacity(), 5);
        let mut language = String::with_capacity(4096);
        language.push_str("en-US");
        span = span.with_hyphenation_language(Some(language));
        assert_eq!(span.hyphenation_language.as_ref().unwrap().capacity(), 5);
        let mut advances = Vec::with_capacity(2048);
        advances.extend_from_slice(span.x_advances());
        let replacement = span.base().clone();
        let span = span.with_base_and_advances(replacement, advances).unwrap();
        assert_eq!(span.x_advances.capacity(), span.x_advances.len());
        assert_eq!(span.hyphenation_language(), Some("en-US"));
        let mut incompatible = span.base().clone();
        incompatible.text.push('x');
        assert!(
            span.clone()
                .with_base_and_advances(incompatible, span.x_advances().to_vec())
                .is_err()
        );
        let mut invalid = span.x_advances().to_vec();
        invalid[0] = f64::NAN;
        assert!(
            span.clone()
                .with_base_and_advances(span.base().clone(), invalid)
                .is_err()
        );
        for legacy in [false, true] {
            let base = multilingual_test_segment(&mut explicit, "ab cd", 20.0, None);
            let nowrap = explicit
                .shape_paragraph_with_kerning(
                    vec![(base.clone(), None)],
                    TextDirection::LeftToRight,
                    true,
                    &[false],
                    legacy,
                )
                .unwrap();
            assert!(
                nowrap.iter().all(|span| !span.break_after()),
                "no-wrap provider exposes a soft break in legacy={legacy}"
            );
            let wrapped = explicit
                .shape_paragraph_with_kerning(
                    vec![(base, None)],
                    TextDirection::LeftToRight,
                    false,
                    &[false],
                    legacy,
                )
                .unwrap();
            let mut bytes = 0;
            assert!(wrapped.iter().any(|span| {
                bytes += span.text().len();
                bytes == 3 && span.break_after()
            }));
        }
        // Empty styled occurrences retain context without inventing a break.
        for legacy in [false, true] {
            for no_wrap in [false, true] {
                for texts in [&[][..], &[""][..], &["ab", "", "cd"][..]] {
                    let segments = texts
                        .iter()
                        .map(|text| {
                            (
                                multilingual_test_segment(&mut explicit, text, 20.0, None),
                                None,
                            )
                        })
                        .collect();
                    let spans = explicit
                        .shape_paragraph_with_kerning(
                            segments,
                            TextDirection::LeftToRight,
                            no_wrap,
                            &vec![false; texts.len()],
                            legacy,
                        )
                        .unwrap();
                    assert_eq!(
                        spans.iter().map(|span| span.text()).collect::<String>(),
                        texts.concat()
                    );
                    assert_eq!(
                        spans.iter().filter(|span| span.text().is_empty()).count(),
                        texts.iter().filter(|text| text.is_empty()).count()
                    );
                    assert!(
                        spans
                            .iter()
                            .filter(|span| span.text().is_empty())
                            .all(|span| !span.break_after()),
                        "empty occurrence invents a break in legacy={legacy}, no_wrap={no_wrap}"
                    );
                    if no_wrap {
                        assert!(spans.iter().all(|span| !span.break_after()));
                    }
                }
            }
        }
        let generic = MultilingualTextSegment::new(
            span.base().clone(),
            span.logical_index(),
            Some({
                let mut value = String::with_capacity(2048);
                value.push_str("en");
                value
            }),
            span.script(),
            span.direction(),
            span.bidi_level(),
            span.x_advances().to_vec(),
            span.y_advances().to_vec(),
            span.x_offsets().to_vec(),
            span.y_offsets().to_vec(),
            span.clusters().to_vec(),
            span.break_after(),
        )
        .unwrap();
        assert!(!generic.uses_legacy_shaping());
        assert_eq!(generic.kerning_override(), None);
        assert_eq!(generic.language.as_ref().unwrap().capacity(), 2048);
        // Legacy shaping uses the old Unicode chunks, never an extra script buffer.
        let node = crate::SourceNodeId::new(77).unwrap();
        for (text, chunks) in [
            ("ΑVТoA\u{301}ΩЖfi", vec!["ΑVТoA\u{301}ΩЖfi"]),
            ("ΑVТoA\u{301}—ΩЖfi", vec!["ΑVТoA\u{301}", "—", "ΩЖfi"]),
        ] {
            for no_wrap in [false, true] {
                for enabled in [false, true] {
                    let mut base = multilingual_test_segment(
                        &mut explicit,
                        text,
                        11.0,
                        Some(SourceSpan {
                            node,
                            char_start: 10,
                            char_end: 10 + text.chars().count() as u32,
                        }),
                    );
                    base.font_id = face;
                    let shaped = explicit
                        .shape_text_with_kerning(face, text, 11.0, enabled)
                        .unwrap();
                    base.glyph_ids = shaped.glyph_ids;
                    base.advances = shaped.advances;
                    base.width = shaped.width;
                    let spans = explicit
                        .shape_paragraph_with_kerning(
                            vec![(base, None)],
                            TextDirection::Auto,
                            no_wrap,
                            &[enabled],
                            true,
                        )
                        .unwrap();
                    assert_eq!(
                        spans.iter().map(|span| span.text()).collect::<Vec<_>>(),
                        chunks
                    );
                    let mut offset = 10;
                    for span in spans {
                        let reference = explicit
                            .shape_text_with_kerning(face, span.text(), 11.0, enabled)
                            .unwrap();
                        assert_eq!(span.glyph_ids(), reference.glyph_ids);
                        assert_eq!(span.x_advances(), reference.advances);
                        assert_eq!(span.width().to_bits(), reference.width.to_bits());
                        assert_eq!(span.break_after(), !no_wrap);
                        assert_eq!(span.kerning_override(), Some(enabled));
                        assert!(span.uses_legacy_shaping());
                        let end = offset + span.text().chars().count() as u32;
                        assert_eq!(
                            span.base().source,
                            Some(SourceSpan {
                                node,
                                char_start: offset,
                                char_end: end
                            })
                        );
                        offset = end;
                        assert_eq!(span.x_advances.capacity(), span.x_advances.len());
                        assert_eq!(span.clusters.capacity(), span.clusters.len());
                    }
                }
            }
        }
        let equal = multilingual_test_segment(&mut explicit, "AVATAR", 20.0, None);
        let empty = multilingual_test_segment(&mut explicit, "", 20.0, None);
        let occurrences = explicit
            .shape_paragraph_with_kerning(
                vec![(equal.clone(), None), (empty, None), (equal, None)],
                TextDirection::Auto,
                true,
                &[false, true, true],
                true,
            )
            .unwrap();
        assert_eq!(
            occurrences
                .iter()
                .map(|span| span.kerning_override())
                .collect::<Vec<_>>(),
            vec![Some(false), Some(true), Some(true)]
        );
        assert_eq!(
            occurrences
                .iter()
                .map(|span| span.logical_index())
                .collect::<Vec<_>>(),
            vec![0, 1, 2]
        );
        assert!(occurrences.iter().all(|span| !span.break_after()));
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn isolated_emoji_selector_retains_zero_width_and_source_cluster() {
        let mut fm = FontManager::new();
        let emoji = fm
            .resolve_font(Some("Apple Color Emoji"), false, false)
            .unwrap();
        assert_eq!(fm.get_font(emoji).unwrap().family, "Apple Color Emoji");

        let mut selector = multilingual_test_segment(&mut fm, "\u{fe0f}", 18.0, None);
        selector.font_id = emoji;
        selector.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(433).unwrap(),
            char_start: 5,
            char_end: 6,
        });
        let expected_source = selector.source;
        for legacy_shaping in [false, true] {
            let spans = fm
                .shape_paragraph_with_kerning(
                    vec![(selector.clone(), None)],
                    TextDirection::LeftToRight,
                    false,
                    &[false],
                    legacy_shaping,
                )
                .expect("a detached variation selector is invisible");
            assert_eq!(spans.len(), 1);
            let span = &spans[0];
            assert_eq!(span.text(), "\u{fe0f}");
            assert_eq!(span.base().source, expected_source);
            assert_eq!(span.width(), 0.0);
            assert_eq!(span.clusters().len(), 1);
            assert_eq!(span.clusters()[0].char_range(), 0..1);
        }

        let mut attached = multilingual_test_segment(&mut fm, "\u{26f5}\u{fe0f}", 18.0, None);
        attached.font_id = emoji;
        let spans = fm
            .shape_paragraph_with_kerning(
                vec![(attached, None)],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap();
        assert_eq!(spans.len(), 1);
        assert_eq!(spans[0].font_id(), emoji);
        assert!(spans[0].width() > 0.0);
        assert_eq!(spans[0].clusters()[0].char_range(), 0..2);
    }

    #[test]
    fn arabic_joining_survives_script_and_line_break_boundaries() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let segment = multilingual_test_segment(&mut fm, "العربية", 18.0, None);
        let shaped = fm
            .shape_multilingual_text(segment, Some("ar"), TextDirection::RightToLeft, false)
            .unwrap();
        assert_eq!(shaped.len(), 1);
        assert_eq!(
            shaped[0].glyph_ids(),
            &[288, 85, 319, 18, 317, 19, 31, 48, 72, 8]
        );
        assert_eq!(
            shaped[0]
                .clusters()
                .iter()
                .map(|cluster| (cluster.glyph_start..cluster.glyph_end, cluster.char_range()))
                .collect::<Vec<_>>(),
            vec![
                (0..2, 6..7),
                (2..4, 5..6),
                (4..6, 4..5),
                (6..7, 3..4),
                (7..8, 2..3),
                (8..9, 1..2),
                (9..10, 0..1),
            ]
        );
    }

    #[test]
    fn indic_clusters_are_never_split_or_mapped_as_independent_scalars() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let segment = multilingual_test_segment(&mut fm, "कि", 18.0, None);
        let shaped = fm
            .shape_multilingual_text(segment, Some("hi"), TextDirection::LeftToRight, false)
            .unwrap();

        assert_eq!(shaped[0].clusters()[0].char_range(), 0..2);
        assert_eq!(shaped[0].x_offsets().len(), shaped[0].glyph_ids().len());
        assert_eq!(shaped[0].y_offsets().len(), shaped[0].glyph_ids().len());
    }

    #[test]
    fn same_script_coverage_changes_split_only_between_graphemes() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let font_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let metrics = fm.metrics(font_id, 18.0).unwrap();
        let seed = fm.shape_text(font_id, "A☀∙", 18.0).unwrap();
        let shaped = fm
            .shape_multilingual_text(
                TextSegment {
                    text: "A☀∙".to_owned(),
                    direction: TextDirection::Auto,
                    source: None,
                    font_id,
                    font_size: 18.0,
                    glyph_ids: seed.glyph_ids,
                    advances: seed.advances,
                    width: seed.width,
                    ascent: metrics.ascent,
                    descent: metrics.descent,
                    line_gap: metrics.line_gap,
                    color: Color::BLACK,
                    bold: false,
                    italic: false,
                    underline: None,
                    underline_color: None,
                    strike: false,
                    dstrike: false,
                    highlight: None,
                    char_border: None,
                    horizontal_scale: None,
                    baseline_offset: 0.0,
                    hyperlink_url: None,
                    field_kind: None,
                    field_source: None,
                    note: None,
                    note_reference_source: None,
                },
                None,
                TextDirection::LeftToRight,
                false,
            )
            .unwrap();

        assert_eq!(
            shaped.iter().map(|span| span.text()).collect::<Vec<_>>(),
            ["A", "☀", "∙"]
        );
        assert!(shaped.iter().all(|span| span.script() == TextScript::Latin));
        assert_ne!(shaped[1].font_id(), shaped[2].font_id());
        assert!(shaped.iter().all(|span| {
            let index = fm.index_of(span.font_id()).unwrap();
            fm.uncovered(index, span.text()).is_empty()
        }));
    }

    #[test]
    fn multilingual_constructor_rejects_invalid_levels_and_cluster_maps() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let segment = multilingual_test_segment(&mut fm, "ab", 18.0, None);
        let valid = fm
            .shape_multilingual_text(segment, None, TextDirection::LeftToRight, true)
            .unwrap()
            .remove(0);
        let rebuild = |bidi_level, clusters| {
            MultilingualTextSegment::new(
                valid.base().clone(),
                valid.logical_index(),
                valid.language().map(str::to_owned),
                valid.script(),
                valid.direction(),
                bidi_level,
                valid.x_advances().to_vec(),
                valid.y_advances().to_vec(),
                valid.x_offsets().to_vec(),
                valid.y_offsets().to_vec(),
                clusters,
                valid.break_after(),
            )
        };

        assert!(rebuild(255, valid.clusters().to_vec()).is_err());
        let mut out_of_bounds = valid.clusters().to_vec();
        out_of_bounds.last_mut().unwrap().char_end = 3;
        assert!(rebuild(valid.bidi_level(), out_of_bounds).is_err());
        let mut glyph_gap = valid.clusters().to_vec();
        glyph_gap[0].glyph_start = 1;
        assert!(rebuild(valid.bidi_level(), glyph_gap).is_err());

        let base = multilingual_test_segment(&mut fm, "AVATAR", 18.0, None);
        let mut owner = fm
            .shape_paragraph_with_kerning(
                vec![(base, Some("en-US".into()))],
                TextDirection::LeftToRight,
                false,
                &[false],
                false,
            )
            .unwrap()
            .remove(0)
            .with_hyphenation_language(Some("en-US".into()));
        owner.x_advances.reserve_exact(31);
        owner.y_advances.reserve_exact(31);
        owner.x_offsets.reserve_exact(31);
        owner.y_offsets.reserve_exact(31);
        owner.clusters.reserve_exact(31);
        owner.language.as_mut().unwrap().reserve_exact(31);
        owner
            .hyphenation_language
            .as_mut()
            .unwrap()
            .reserve_exact(31);
        owner.base.glyph_ids.reserve_exact(31);
        let base_capacity = owner.base.glyph_ids.capacity();
        let original = owner.clone();
        let rebased = owner.with_logical_index_and_legacy_shaping(123, true);
        assert_eq!(rebased.logical_index(), 123);
        assert!(rebased.uses_legacy_shaping());
        assert_eq!(
            format!("{:?}", rebased.base()),
            format!("{:?}", original.base())
        );
        assert_eq!(rebased.base.glyph_ids.capacity(), base_capacity);
        assert_eq!(rebased.kerning_override(), Some(false));
        assert_eq!(rebased.script(), original.script());
        assert_eq!(rebased.direction(), original.direction());
        assert_eq!(rebased.bidi_level(), original.bidi_level());
        assert_eq!(rebased.break_after(), original.break_after());
        for (actual, expected) in [
            (&rebased.x_advances, &original.x_advances),
            (&rebased.y_advances, &original.y_advances),
            (&rebased.x_offsets, &original.x_offsets),
            (&rebased.y_offsets, &original.y_offsets),
        ] {
            assert_eq!(actual, expected);
            assert_eq!(actual.capacity(), actual.len());
        }
        assert_eq!(rebased.clusters, original.clusters);
        assert_eq!(rebased.clusters.capacity(), rebased.clusters.len());
        for (actual, expected) in [
            (&rebased.language, &original.language),
            (
                &rebased.hyphenation_language,
                &original.hyphenation_language,
            ),
        ] {
            assert_eq!(actual, expected);
            assert_eq!(
                actual.as_ref().unwrap().capacity(),
                actual.as_ref().unwrap().len()
            );
        }
        let rich = rebased.with_logical_index_and_legacy_shaping(7, false);
        assert_eq!(rich.logical_index(), 7);
        assert!(!rich.uses_legacy_shaping());
        assert_eq!(rich.kerning_override(), Some(false));
        assert_eq!(rich.glyph_ids(), original.glyph_ids());

        // Layout bidi and guessed glyph order are independent only for a
        // positively selected legacy constructor. Public new stays strict.
        let opposite_level = valid.bidi_level() ^ 1;
        assert!(rebuild(opposite_level, valid.clusters().to_vec()).is_err());
        let legacy_rebuild = |level, clusters| {
            MultilingualTextSegment::new_with_legacy_shaping(
                valid.base().clone(),
                valid.logical_index(),
                valid.language().map(str::to_owned),
                valid.script(),
                valid.direction(),
                level,
                valid.x_advances().to_vec(),
                valid.y_advances().to_vec(),
                valid.x_offsets().to_vec(),
                valid.y_offsets().to_vec(),
                clusters,
                valid.break_after(),
                true,
            )
        };
        let legacy = legacy_rebuild(opposite_level, valid.clusters().to_vec()).unwrap();
        assert_eq!(legacy.bidi_level(), opposite_level);
        assert!(legacy.uses_legacy_shaping());
        assert_eq!(legacy.glyph_ids(), valid.glyph_ids());
        assert_eq!(legacy.clusters(), valid.clusters());
        let unchanged = legacy
            .clone()
            .with_base_and_advances(legacy.base().clone(), legacy.x_advances().to_vec())
            .unwrap();
        assert_eq!(unchanged.bidi_level(), opposite_level);
        assert_eq!(unchanged.clusters(), valid.clusters());
        assert!(legacy_rebuild(255, valid.clusters().to_vec()).is_err());
        let mut gap = valid.clusters().to_vec();
        gap[0].glyph_start = 1;
        assert!(legacy_rebuild(opposite_level, gap).is_err());
        let mut outside = valid.clusters().to_vec();
        outside.last_mut().unwrap().char_end = 3;
        assert!(legacy_rebuild(opposite_level, outside).is_err());
    }

    #[test]
    fn thai_words_offer_approved_breaks_without_losing_source_text() {
        let text = "ภาษาไทยยินดีต้อนรับ";
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let source = SourceSpan {
            node: crate::SourceNodeId::new(3).unwrap(),
            char_start: 10,
            char_end: 29,
        };
        let segment = multilingual_test_segment(&mut fm, text, 18.0, Some(source));
        let shaped = fm
            .shape_multilingual_text(segment, Some("th"), TextDirection::LeftToRight, false)
            .unwrap();
        assert_eq!(
            shaped
                .iter()
                .map(|span| {
                    let source = span.base().source.unwrap();
                    (
                        span.text(),
                        span.break_after(),
                        source.char_start..source.char_end,
                    )
                })
                .collect::<Vec<_>>(),
            vec![
                ("ภาษา", true, 10..14),
                ("ไทยยิน", true, 14..20),
                ("ดี", true, 20..22),
                ("ต้อน", true, 22..26),
                ("รับ", true, 26..29),
            ]
        );
        assert_eq!(
            shaped.iter().map(|span| span.text()).collect::<String>(),
            text
        );
    }

    #[test]
    fn latin_spans_end_at_line_break_opportunities_with_their_spaces_apart() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let segment = multilingual_test_segment(&mut fm, "in service, or re-coated", 18.0, None);
        let shaped = fm
            .shape_multilingual_text(segment, None, TextDirection::LeftToRight, false)
            .unwrap();

        // No opportunity before the comma, the space or the hyphen, and each
        // space before an opportunity is a span of its own.
        assert_eq!(
            shaped
                .iter()
                .map(|span| (span.text(), span.break_after()))
                .collect::<Vec<_>>(),
            vec![
                ("in", false),
                (" ", true),
                ("service,", false),
                (" ", true),
                ("or", false),
                (" ", true),
                ("re-", true),
                ("coated", true),
            ]
        );
    }

    #[test]
    fn a_word_split_across_styled_segments_has_no_break_where_they_meet() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let first = multilingual_test_segment(&mut fm, "Well-kno", 18.0, None);
        let second = multilingual_test_segment(&mut fm, "wn state", 18.0, None);
        let shaped = fm
            .shape_multilingual_paragraph(
                vec![(first, None), (second, None)],
                TextDirection::LeftToRight,
                false,
            )
            .unwrap();

        assert_eq!(
            shaped
                .iter()
                .map(|span| (span.text(), span.break_after()))
                .collect::<Vec<_>>(),
            vec![
                ("Well-", true),
                ("kno", false),
                ("wn", false),
                (" ", true),
                ("state", true),
            ]
        );
    }

    #[test]
    fn shaping_memo_hits_preserve_fifo_order() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let font = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fm.shape_text(font, "oldest exact shape", 11.0).unwrap();
        fm.shape_text(font, "newest exact shape", 11.0).unwrap();
        fm.shape_text(font, "oldest exact shape", 11.0).unwrap();

        let memo = fm.shaping_memo.lock().unwrap();
        assert_eq!(memo.hits, 1);
        assert_eq!(memo.entries.front().unwrap().0.text, "oldest exact shape");
        assert_eq!(memo.entries.back().unwrap().0.text, "newest exact shape");
    }

    #[test]
    fn shaping_memo_fingerprint_collision_requires_exact_key_equality() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let font = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fm.shape_text(font, "first collision candidate", 11.0)
            .unwrap();
        let forced = shaping_fingerprint(
            font,
            "second collision candidate",
            11.0f64.to_bits(),
            None,
            None,
        );
        {
            let mut memo = fm.shaping_memo.lock().unwrap();
            memo.discard_lookup_index();
            memo.entries[0].3 = forced;
        }

        fm.shape_text(font, "second collision candidate", 11.0)
            .unwrap();

        let (hits, misses, entries, _) = fm.shaping_memo_counts();
        assert_eq!((hits, misses, entries), (0, 2, 2));
    }

    #[test]
    fn shaping_memo_is_bounded_and_recovers_from_poison() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let font = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        for index in 0..(SHAPING_CACHE_MAX_ENTRIES + 20) {
            fm.shape_text(font, &format!("bounded shaping entry {index}"), 11.0)
                .unwrap();
        }
        let (_, _, entries, bytes) = fm.shaping_memo_counts();
        assert!(entries <= SHAPING_CACHE_MAX_ENTRIES);
        assert!(bytes <= SHAPING_CACHE_MAX_BYTES);

        let fm = Arc::new(fm);
        let poison = Arc::clone(&fm);
        assert!(
            std::thread::spawn(move || {
                let _guard = poison.shaping_memo.lock().unwrap();
                panic!("poison shaping cache for recovery coverage");
            })
            .join()
            .is_err()
        );
        let first = fm.shape_text(font, "after poison", 11.0).unwrap();
        let second = fm.shape_text(font, "after poison", 11.0).unwrap();
        assert_eq!(first.glyph_ids, second.glyph_ids);
        let (hits, misses, entries, bytes) = fm.shaping_memo_counts();
        assert_eq!((hits, misses, entries), (1, 1, 1));
        assert!(bytes > 0);
    }

    #[test]
    fn shaping_memo_enforces_its_byte_ceiling_in_production_insertion() {
        let mut memo = ShapingMemo::new();
        for suffix in ['a', 'b'] {
            memo.insert(
                ShapingKey {
                    font_id: FontId(0),
                    text: std::iter::repeat_n(suffix, 9 * 1024 * 1024).collect(),
                    size_bits: 11.0f64.to_bits(),
                    kerning: None,
                    ligatures: None,
                },
                ShapedText {
                    glyph_ids: Vec::new(),
                    advances: Vec::new(),
                    width: 0.0,
                },
            );
        }
        assert_eq!(memo.entries.len(), 1);
        assert!(memo.bytes <= SHAPING_CACHE_MAX_BYTES);
    }

    #[test]
    fn persistent_coverage_and_loaded_face_state_is_bounded_and_deduplicated() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts load");
        for _ in 0..(COVERAGE_FALLBACK_MAX_ENTRIES + 20) {
            fm.remember_coverage_fallback(false, false, false, false, 0);
        }
        assert_eq!(
            fm.coverage_fallbacks[&(false, false, false, false)],
            vec![0]
        );

        let misses = (0..(COVERAGE_MISS_MAX_ENTRIES + 20))
            .filter_map(|value| char::from_u32(0x10_000 + value as u32))
            .collect::<Vec<_>>();
        fm.remember_coverage_misses(&misses);
        assert_eq!(fm.coverage_misses.len(), COVERAGE_MISS_MAX_ENTRIES);

        for index in 0..(RESOLUTION_CACHE_MAX_ENTRIES + 20) {
            fm.resolve_font(Some(&format!("missing alias {index}")), false, false)
                .expect("bounded fallback resolves");
        }
        assert!(fm.cache.len() <= RESOLUTION_CACHE_MAX_ENTRIES);
        assert_eq!(fm.fonts.len(), RESOLUTION_CACHE_MAX_ENTRIES);
    }

    #[test]
    fn active_document_may_resolve_more_than_256_distinct_faces() {
        let source = bundled_font_data()[4].1;
        let mut db = fontdb::Database::new();
        for index in 0..257 {
            db.load_font_data(font_with_family(source, &format!("F{index:06}")));
        }
        let mut fm = FontManager::from_base_database(db);
        fm.begin_layout();
        let mut ids = HashSet::new();
        for index in 0..257 {
            let family = format!("F{index:06}");
            let id = fm
                .resolve_font(Some(&family), false, false)
                .expect("distinct active face resolves");
            assert_eq!(fm.font_data(id).unwrap().family, family);
            ids.insert(id);
        }
        assert_eq!(ids.len(), 257);
        fm.retain_current_fonts();
        assert_eq!(fm.fonts.len(), 257);
    }

    #[test]
    fn font_trace_is_bounded_to_one_candidate_and_releases_capacity() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts load");
        fm.begin_layout();
        for _ in 0..(PARAGRAPH_FONT_TRACE_MAX_ENTRIES + 20) {
            fm.resolve_font(Some("Carlito"), false, false).unwrap();
        }
        assert!(fm.paragraph_font_trace.is_none());

        fm.begin_paragraph_font_trace();
        for _ in 0..(PARAGRAPH_FONT_TRACE_MAX_ENTRIES + 20) {
            fm.resolve_font(Some("Carlito"), false, false).unwrap();
        }
        assert!(fm.finish_paragraph_font_trace().is_none());

        fm.begin_layout();
        assert_eq!(fm.layout_fonts.capacity(), 0);
        fm.begin_paragraph_font_trace();
        fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let trace = fm.finish_paragraph_font_trace().expect("bounded trace");
        assert_eq!(trace.len(), 1);
        assert_eq!(trace.capacity(), trace.len());
    }

    #[test]
    fn fx195_contribution_scope_preserves_legacy_and_original_requests() {
        let mut fm = FontManager::new_deterministic().unwrap();
        fm.begin_layout();
        fm.begin_paragraph_font_trace();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let scope = fm.begin_font_contribution_scope().unwrap();
        fm.record_font_contribution(id, Some("Aptos"), "A").unwrap();
        fm.record_font_contribution(id, Some("Calibri"), "A")
            .unwrap();
        let staged = fm.finish_font_contribution_scope(scope).unwrap().unwrap();
        assert_eq!(staged.len(), 2);
        let projected = staged
            .iter()
            .filter_map(|event| match event {
                FontTraceEvent::Contribution(contribution) => Some(contribution),
                FontTraceEvent::Resolution(_) => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(projected[0].font_id, projected[1].font_id);
        assert_ne!(projected[0].requested_family, projected[1].requested_family);
        assert!(fm.finish_paragraph_font_contributions().unwrap().is_empty());
        fm.begin_paragraph_font_trace();
        fm.replay_layout_font_trace(&[id]);
        fm.replay_font_trace_events(&staged).unwrap();
        assert_eq!(fm.finish_paragraph_font_trace().unwrap(), vec![id]);
        fm.begin_paragraph_font_trace();
        fm.replay_font_trace_events(&staged).unwrap();
        assert_eq!(
            fm.finish_paragraph_font_contributions().unwrap(),
            projected.into_iter().cloned().collect::<Vec<_>>()
        );
    }

    #[test]
    fn fx195_contribution_nested_stale_and_empty_scopes_are_atomic() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fm.begin_layout();
        fm.begin_paragraph_font_trace();
        fm.record_font_contribution(id, Some("outer"), "A").unwrap();
        let outer = fm.begin_font_contribution_scope().unwrap();
        let inner = fm.begin_font_contribution_scope().unwrap();
        fm.record_font_contribution(id, Some("inner"), "A").unwrap();
        let before = format!("{:?}", fm.paragraph_font_trace.as_ref().unwrap().events);
        assert!(fm.finish_font_contribution_scope(outer).is_err());
        assert_eq!(
            format!("{:?}", fm.paragraph_font_trace.as_ref().unwrap().events),
            before
        );
        let captured = fm.finish_font_contribution_scope(inner).unwrap().unwrap();
        assert_eq!(captured.len(), 1);
        let stale = fm.begin_font_contribution_scope().unwrap();
        fm.begin_paragraph_font_trace();
        fm.record_font_contribution(id, Some("replacement"), "A")
            .unwrap();
        let inventory = fm.current_layout_fonts().to_vec();
        assert!(fm.finish_font_contribution_scope(stale).is_err());
        assert_eq!(fm.current_layout_fonts(), inventory);
        let remaining = fm.finish_paragraph_font_contributions().unwrap();
        assert_eq!(remaining.len(), 1);
        assert_eq!(
            remaining[0].requested_family.as_deref(),
            Some("replacement")
        );
        fm.begin_paragraph_font_trace();
        fm.record_font_contribution(id, Some("empty"), "").unwrap();
        assert!(fm.finish_paragraph_font_contributions().unwrap().is_empty());
        fm.begin_paragraph_font_trace();
        fm.resolve_font(Some("Carlito"), false, false).unwrap();
        assert!(fm.finish_paragraph_font_contributions().unwrap().is_empty());
    }

    #[test]
    fn fx195_contribution_replay_refusal_and_capture_overflow_are_atomic() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        fm.begin_layout();
        fm.begin_paragraph_font_trace();
        fm.record_font_contribution(id, Some("kept"), "A").unwrap();
        let before = format!("{:?}", fm.paragraph_font_trace.as_ref().unwrap().events);
        let inventory = fm.current_layout_fonts().to_vec();
        let bad = vec![
            FontTraceEvent::Contribution(FontContribution {
                font_id: id,
                requested_family: Some("valid first".into()),
            }),
            FontTraceEvent::Contribution(FontContribution {
                font_id: FontId(u32::MAX),
                requested_family: None,
            }),
        ];
        assert!(fm.replay_font_trace_events(&bad).is_err());
        assert_eq!(fm.current_layout_fonts(), inventory);
        assert_eq!(
            format!("{:?}", fm.paragraph_font_trace.as_ref().unwrap().events),
            before
        );
        let huge = "x".repeat(PARAGRAPH_FONT_TRACE_MAX_BYTES + 1);
        assert!(
            fm.replay_font_trace_events(&[FontTraceEvent::Contribution(FontContribution {
                font_id: id,
                requested_family: Some(huge.clone()),
            })])
            .is_err()
        );
        assert_eq!(fm.current_layout_fonts(), inventory);
        assert_eq!(
            format!("{:?}", fm.paragraph_font_trace.as_ref().unwrap().events),
            before
        );
        let scope = fm.begin_font_contribution_scope().unwrap();
        fm.record_font_contribution(id, Some(&huge), "A").unwrap();
        assert!(fm.finish_font_contribution_scope(scope).unwrap().is_none());
        assert!(fm.finish_paragraph_font_contributions().is_none());
        assert!(fm.paragraph_font_trace.is_none());
        fm.begin_paragraph_font_trace();
        for _ in 0..=PARAGRAPH_FONT_TRACE_MAX_ENTRIES {
            fm.record_font_contribution(id, Some("bounded"), "A")
                .unwrap();
        }
        assert!(fm.finish_paragraph_font_contributions().is_none());
        assert!(fm.paragraph_font_trace.is_none());
    }

    #[test]
    fn fx195_contribution_scope_rejects_other_manager_and_bounds_private_context() {
        let mut first = FontManager::new_deterministic().unwrap();
        let mut second = FontManager::new_deterministic().unwrap();
        let id = second.resolve_font(Some("Carlito"), false, false).unwrap();
        let foreign_scope = first.begin_font_contribution_scope().unwrap();
        let own_scope = second.begin_font_contribution_scope().unwrap();
        second
            .record_font_contribution(id, Some("kept"), "A")
            .unwrap();
        let before = format!("{:?}", second.paragraph_font_trace.as_ref().unwrap().events);
        let inventory = second.current_layout_fonts().to_vec();
        assert!(
            second
                .finish_font_contribution_scope(foreign_scope)
                .is_err()
        );
        assert_eq!(
            format!("{:?}", second.paragraph_font_trace.as_ref().unwrap().events),
            before
        );
        assert_eq!(second.current_layout_fonts(), inventory);
        assert!(
            second
                .finish_font_contribution_scope(own_scope)
                .unwrap()
                .is_some()
        );
        second.begin_paragraph_font_trace();
        let mut bytes = PARAGRAPH_FONT_TRACE_MAX_BYTES;
        let mut entries = 0;
        assert!(
            second
                .copy_font_request_context(Some("no extra allocation"), &mut bytes, &mut entries)
                .is_none()
        );
        assert_eq!(entries, 0);
        assert!(second.finish_paragraph_font_events().is_none());
        second.begin_paragraph_font_trace();
        let mut bytes = 0;
        let mut entries = PARAGRAPH_FONT_TRACE_MAX_ENTRIES;
        assert!(
            second
                .copy_font_request_context(Some("entry overflow"), &mut bytes, &mut entries)
                .is_none()
        );
        assert_eq!(bytes, PARAGRAPH_FONT_TRACE_MAX_BYTES);
        assert!(second.finish_paragraph_font_events().is_none());
    }

    #[cfg(feature = "system-fonts")]
    #[test]
    fn file_byte_cache_is_bounded_and_recovers_from_poison() {
        let cache = Arc::new(Mutex::new(FileFontCache::new()));
        {
            let mut cache = cache
                .lock()
                .unwrap_or_else(std::sync::PoisonError::into_inner);
            cache.clear();
            let oversized: Arc<[u8]> = Arc::from(vec![0; FILE_FONT_CACHE_MAX_BYTES + 1]);
            let returned = cache_file_font_bytes(
                &mut cache,
                PathBuf::from("oversized-font.ttc"),
                Arc::clone(&oversized),
            )
            .expect("oversized bytes are returned uncached");
            assert!(Arc::ptr_eq(&oversized, &returned));
            assert!(cache.entries.is_empty());
            assert_eq!(cache.bytes, 0);
        }

        let poison = Arc::clone(&cache);
        assert!(
            std::thread::spawn(move || {
                let cache = poison;
                let _guard = cache.lock().unwrap();
                panic!("poison file byte cache for recovery coverage");
            })
            .join()
            .is_err()
        );

        let path = std::env::temp_dir().join(format!(
            "rdocx-font-cache-poison-{}-{:?}.ttf",
            std::process::id(),
            std::thread::current().id()
        ));
        std::fs::write(&path, bundled_font_data()[0].1).expect("write recovery font");
        let first = shared_file_font_bytes_from_cache(&cache, &path).expect("recover cache");
        let second = shared_file_font_bytes_from_cache(&cache, &path).expect("reuse cache");
        assert!(Arc::ptr_eq(&first, &second));
        std::fs::remove_file(path).expect("remove recovery font");
    }

    #[cfg(not(feature = "system-fonts"))]
    #[test]
    fn no_default_features_omits_system_font_discovery() {
        let fm = FontManager::new();
        assert_eq!(fm.db.faces().count(), bundled_font_data().len());
    }

    #[test]
    fn fx456_unrelated_alternate_keeps_the_same_direct_and_rescue_face() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.set_document_font_alternates(&[("Missing Latin".to_owned(), "Caladea".to_owned())]);
        let direct = fonts
            .resolve_font(Some("Noto Sans Thai"), false, false)
            .unwrap();
        let fallback = fonts
            .resolve_font_for_text(Some("Carlito"), false, false, "ก")
            .unwrap();
        assert_eq!(
            direct, fallback,
            "both Thai lookups should share one loaded face"
        );
    }

    #[test]
    fn fx456_document_alternate_does_not_leak_into_unrelated_glyph_coverage() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let missing = "Noto Sans CJK SC";
        fonts.set_document_font_alternates(&[(missing.to_owned(), "Noto Sans KR".to_owned())]);

        let direct = fonts.resolve_font(Some(missing), false, false).unwrap();
        assert!(!fonts.get_font(direct).unwrap().own_face);
        assert!(fonts.covers(fonts.index_of(direct).unwrap(), '하'));

        let unrelated = fonts
            .resolve_font_for_text(Some("Carlito"), false, false, "하")
            .unwrap();
        assert_ne!(
            unrelated, direct,
            "generic coverage reused the declared alternate"
        );
        assert!(fonts.covers(fonts.index_of(unrelated).unwrap(), '하'));
    }

    #[test]
    fn font_manager_with_no_fonts_returns_an_error() {
        let mut fm = FontManager::new_with_fonts(Vec::new());
        assert!(matches!(
            fm.resolve_font(None, false, false),
            Err(LayoutError::FontNotFound(_))
        ));
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn word_office_bundle_fonts_use_a_separate_system_database() {
        let system = fontdb::Database::new();
        let directory =
            std::env::temp_dir().join(format!("rdocx-fx432-office-fonts-{}", std::process::id()));
        let mut office = system.clone();
        load_word_office_fonts(&mut office, &directory.join("missing"));
        assert!(office.is_empty());
        std::fs::create_dir(&directory).unwrap();

        let office_file = directory.join("Calibri.ttf");
        let staged = (|| -> std::io::Result<_> {
            std::fs::write(&office_file, include_bytes!("../fonts/Carlito-Regular.ttf"))?;
            for (name, bytes) in [
                (
                    "Century Gothic.ttf",
                    include_bytes!("../fonts/Caladea-Regular.ttf").as_slice(),
                ),
                (
                    "Century Gothic Bold.ttf",
                    include_bytes!("../fonts/Caladea-Bold.ttf").as_slice(),
                ),
                (
                    "Century Gothic Italic.ttf",
                    include_bytes!("../fonts/Caladea-Italic.ttf").as_slice(),
                ),
                (
                    "Century Gothic Bold Italic.ttf",
                    include_bytes!("../fonts/Caladea-BoldItalic.ttf").as_slice(),
                ),
                (
                    "Book Antiqua.ttf",
                    include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice(),
                ),
                (
                    "Book Antiqua Bold.ttf",
                    include_bytes!("../fonts/LiberationSerif-Bold.ttf").as_slice(),
                ),
                (
                    "Book Antiqua Italic.ttf",
                    include_bytes!("../fonts/LiberationSerif-Italic.ttf").as_slice(),
                ),
                (
                    "Book Antiqua Bold Italic.ttf",
                    include_bytes!("../fonts/LiberationSerif-BoldItalic.ttf").as_slice(),
                ),
            ] {
                std::fs::write(directory.join(name), bytes)?;
            }
            // This test pins the admitted filename without depending on an
            // installed Office collection. Native replay covers its faces.
            std::fs::write(
                directory.join("msgothic.ttc"),
                include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf"),
            )?;
            std::fs::write(
                directory.join("batang.ttc"),
                include_bytes!("../fonts/LiberationMono-Regular.ttf"),
            )?;
            std::fs::write(
                directory.join("Lucida Sans Unicode.ttf"),
                include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            )?;
            std::fs::write(
                directory.join("Other.ttf"),
                include_bytes!("../fonts/Carlito-Regular.ttf"),
            )?;
            load_word_office_fonts(&mut office, &directory);
            Ok(())
        })();
        std::fs::remove_dir_all(&directory).unwrap();
        staged.unwrap();
        assert!(system.is_empty());
        assert!(
            office
                .faces()
                .any(|face| { face.families.iter().any(|(name, _)| name == "Noto Sans JP") })
        );
        assert!(office.faces().any(|face| {
            face.families
                .iter()
                .any(|(name, _)| name == "Liberation Sans")
        }));
        assert_eq!(office.len(), 13);
        assert!(office.faces().any(|face| {
            face.families
                .iter()
                .any(|(name, _)| name == "Liberation Mono")
        }));
        assert!(
            office
                .faces()
                .any(|face| face.families.iter().any(|(name, _)| name == "Carlito"))
        );
        for (weight, style) in [
            (fontdb::Weight::NORMAL, fontdb::Style::Normal),
            (fontdb::Weight::BOLD, fontdb::Style::Normal),
            (fontdb::Weight::NORMAL, fontdb::Style::Italic),
            (fontdb::Weight::BOLD, fontdb::Style::Italic),
        ] {
            for expected_family in ["Caladea", "Liberation Serif"] {
                assert!(office.faces().any(|face| {
                    face.weight == weight
                        && face.style == style
                        && face
                            .families
                            .iter()
                            .any(|(name, _)| name == expected_family)
                }));
            }
        }
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn fx445_word_arial_names_follow_run_style_and_font_precedence() {
        let faces = [
            include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice(),
            include_bytes!("../fonts/LiberationSans-Bold.ttf").as_slice(),
            include_bytes!("../fonts/LiberationSans-Italic.ttf").as_slice(),
            include_bytes!("../fonts/LiberationSans-BoldItalic.ttf").as_slice(),
        ];
        let aliases = [
            "ArialMT",
            "Arial-BoldMT",
            "Arial-ItalicMT",
            "Arial-BoldItalicMT",
        ];
        let mut database = bundled_font_database();
        for source in faces {
            database.load_font_data(font_with_family(source, "Arial"));
        }
        add_word_arial_family_aliases(&mut database);
        let mut fonts = FontManager::from_base_database(database);
        for name in aliases {
            for (bold, italic) in [(false, false), (true, false), (false, true), (true, true)] {
                let id = fonts.resolve_font(Some(name), bold, italic).unwrap();
                let selected = fonts.font_data(id).unwrap();
                let canonical_id = fonts.resolve_font(Some("Arial"), bold, italic).unwrap();
                let canonical = fonts.font_data(canonical_id).unwrap();
                assert_eq!(
                    selected.family, "Arial",
                    "{name} bold={bold} italic={italic}"
                );
                assert_eq!(selected.data, canonical.data);
                assert_eq!(selected.synthetic_bold, canonical.synthetic_bold);
                assert_eq!(selected.synthetic_italic, canonical.synthetic_italic);
                fonts
                    .record_font_contribution(id, Some(name), "Arial sample")
                    .unwrap();
                assert!(fonts.word_substitution_diagnostics().is_empty());
            }
        }

        let override_face = include_bytes!("../fonts/Caladea-Regular.ttf").as_slice();
        fonts
            .load_embedded_fonts(&[(vec!["ArialMT".into()], override_face.into())])
            .unwrap();
        let embedded = fonts.resolve_font(Some("ArialMT"), false, false).unwrap();
        assert_eq!(
            fonts.font_data(embedded).unwrap().data.as_ref(),
            override_face
        );

        let caller = include_bytes!("../fonts/Carlito-Regular.ttf").as_slice();
        assert!(fonts.load_additional_fonts(&[FontFile {
            family: "ArialMT".into(),
            data: caller.into()
        }]));
        let supplied = fonts.resolve_font(Some("ArialMT"), false, false).unwrap();
        assert_eq!(fonts.font_data(supplied).unwrap().data.as_ref(), caller);

        let mut missing_system = bundled_font_database();
        add_word_arial_family_aliases(&mut missing_system);
        let mut missing_system = FontManager::from_base_database(missing_system);
        let missing = missing_system
            .resolve_font(Some("ArialMT"), false, false)
            .unwrap();
        assert_eq!(missing_system.font_data(missing).unwrap().family, "Carlito");
        missing_system
            .record_font_contribution(missing, Some("ArialMT"), "Arial sample")
            .unwrap();
        let diagnostics = missing_system.word_substitution_diagnostics();
        assert_eq!(diagnostics.len(), 1);
        assert!(
            diagnostics[0]
                .message
                .contains("substituted: selected 'Carlito'")
        );
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    fn font_with_os2_weight(mut font: Vec<u8>, weight: u16) -> Vec<u8> {
        let num_tables = u16::from_be_bytes([font[4], font[5]]) as usize;
        let os2_rec = (0..num_tables)
            .map(|table| 12 + table * 16)
            .find(|record| &font[*record..*record + 4] == b"OS/2")
            .expect("font has OS/2 table");
        let offset =
            u32::from_be_bytes(font[os2_rec + 8..os2_rec + 12].try_into().unwrap()) as usize;
        let len = u32::from_be_bytes(font[os2_rec + 12..os2_rec + 16].try_into().unwrap()) as usize;
        font[offset + 4..offset + 6].copy_from_slice(&weight.to_be_bytes());
        let padded_len = (len + 3) & !3;
        let checksum = (0..padded_len).step_by(4).fold(0u32, |sum, idx| {
            let mut word = [0u8; 4];
            for (slot, b) in word.iter_mut().enumerate() {
                if idx + slot < len {
                    *b = font[offset + idx + slot];
                }
            }
            sum.wrapping_add(u32::from_be_bytes(word))
        });
        font[os2_rec + 4..os2_rec + 8].copy_from_slice(&checksum.to_be_bytes());
        font
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn fx483_word_office_discovers_consolas_and_replaces_symbol_faces() {
        struct TempDirGuard(PathBuf);
        impl Drop for TempDirGuard {
            fn drop(&mut self) {
                let _ = std::fs::remove_dir_all(&self.0);
            }
        }

        let with_os2_weight = font_with_os2_weight;

        let with_pua_cmap = |mut font: Vec<u8>| -> Vec<u8> {
            let table_count = u16::from_be_bytes([font[4], font[5]]) as usize;
            let cmap_rec = (0..table_count)
                .map(|table| 12 + table * 16)
                .find(|record| &font[*record..*record + 4] == b"cmap")
                .expect("font has cmap table");
            let mut cmap = Vec::with_capacity(44);
            cmap.extend_from_slice(&0u16.to_be_bytes());
            cmap.extend_from_slice(&1u16.to_be_bytes());
            cmap.extend_from_slice(&3u16.to_be_bytes());
            cmap.extend_from_slice(&1u16.to_be_bytes());
            cmap.extend_from_slice(&12u32.to_be_bytes());
            let delta = (1i32 - 0xF000i32) as i16 as u16;
            for word in [
                4u16, 32, 0, 4, 4, 1, 0, 0xF0FF, 0xFFFF, 0, 0xF000, 0xFFFF, delta, 1, 0, 0,
            ] {
                cmap.extend_from_slice(&word.to_be_bytes());
            }
            while !font.len().is_multiple_of(4) {
                font.push(0);
            }
            let new_offset = u32::try_from(font.len()).unwrap();
            let checksum = cmap.chunks(4).fold(0u32, |sum, chunk| {
                let mut word = [0u8; 4];
                word[..chunk.len()].copy_from_slice(chunk);
                sum.wrapping_add(u32::from_be_bytes(word))
            });
            font[cmap_rec + 4..cmap_rec + 8].copy_from_slice(&checksum.to_be_bytes());
            font[cmap_rec + 8..cmap_rec + 12].copy_from_slice(&new_offset.to_be_bytes());
            font[cmap_rec + 12..cmap_rec + 16]
                .copy_from_slice(&u32::try_from(cmap.len()).unwrap().to_be_bytes());
            font.extend_from_slice(&cmap);
            font
        };

        let directory = TempDirGuard(
            std::env::temp_dir().join(format!("rdocx-fx483-office-fonts-{}", std::process::id())),
        );
        let _ = std::fs::remove_dir_all(&directory.0);
        std::fs::create_dir(&directory.0).unwrap();

        let prior_symbol = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Symbol",
        );
        let prior_symbol_dup =
            font_with_family(include_bytes!("../fonts/LiberationSans-Bold.ttf"), "Symbol");
        let prior_wingdings = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Wingdings",
        );
        let prior_wingdings2 = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Wingdings 2",
        );
        let prior_wingdings3 = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Wingdings 3",
        );
        let prior_webdings = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Webdings",
        );
        let office_symbol = with_pua_cmap(font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "Symbol",
        ));
        let office_wingdings = with_pua_cmap(font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "Wingdings",
        ));
        let office_wingdings2 = with_pua_cmap(font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "Wingdings 2",
        ));
        let office_wingdings3 = with_pua_cmap(font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "Wingdings 3",
        ));
        let office_webdings = with_pua_cmap(font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "Webdings",
        ));
        let office_calibri_regular =
            font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), "Calibri");
        let office_calibri_light = with_os2_weight(
            font_with_family(include_bytes!("../fonts/Carlito-Regular.ttf"), "Calibri"),
            300,
        );
        let office_calibri_light_italic = with_os2_weight(
            font_with_family(include_bytes!("../fonts/Carlito-Italic.ttf"), "Calibri"),
            300,
        );
        let office_consolas = [
            (
                "Consola.ttf",
                font_with_family(
                    include_bytes!("../fonts/LiberationMono-Regular.ttf"),
                    "Consolas",
                ),
            ),
            (
                "Consolab.ttf",
                font_with_family(
                    include_bytes!("../fonts/LiberationMono-Bold.ttf"),
                    "Consolas",
                ),
            ),
            (
                "Consolai.ttf",
                font_with_family(
                    include_bytes!("../fonts/LiberationMono-Italic.ttf"),
                    "Consolas",
                ),
            ),
            (
                "Consolaz.ttf",
                font_with_family(
                    include_bytes!("../fonts/LiberationMono-BoldItalic.ttf"),
                    "Consolas",
                ),
            ),
        ];

        // Seed all five prior non-PUA symbol families (including two Symbol faces to
        // verify replacement compacts the database without leaving SlotMap holes).
        let mut database = bundled_font_database();
        database.load_font_data(prior_symbol.clone());
        database.load_font_data(prior_symbol_dup.clone());
        database.load_font_data(prior_wingdings.clone());
        database.load_font_data(prior_wingdings2.clone());
        database.load_font_data(prior_wingdings3.clone());
        database.load_font_data(prior_webdings.clone());

        // Before Office replacement, prior non-PUA faces lack PUA coverage and remap.
        {
            let mut before_fonts = FontManager::from_base_database(database.clone());
            let (mapped_wd, mapped_wd_id) = before_fonts
                .resolve_word_symbol_text(Some("Wingdings"), false, false, "\u{f06e}", false)
                .unwrap();
            assert_eq!(mapped_wd, "\u{25a0}");
            assert!(!before_fonts.has_original_symbol_coverage(
                mapped_wd_id,
                Some("Wingdings"),
                "\u{f06e}"
            ));
        }

        // Nonexistent Office directory preserves all five seeded prior symbol faces.
        let mut missing_dir_db = database.clone();
        load_word_office_fonts(&mut missing_dir_db, &directory.0.join("nonexistent"));
        let mut missing_dir_fonts = FontManager::from_base_database(missing_dir_db);
        for (family, expected) in [
            ("Symbol", prior_symbol.as_slice()),
            ("Wingdings", prior_wingdings.as_slice()),
            ("Wingdings 2", prior_wingdings2.as_slice()),
            ("Wingdings 3", prior_wingdings3.as_slice()),
            ("Webdings", prior_webdings.as_slice()),
        ] {
            let id = missing_dir_fonts
                .resolve_font(Some(family), false, false)
                .unwrap();
            assert_eq!(
                missing_dir_fonts.font_data(id).unwrap().data.as_ref(),
                expected,
                "missing directory must preserve prior {family}"
            );
        }

        std::fs::write(directory.0.join("Calibri.ttf"), &office_calibri_regular).unwrap();
        std::fs::write(directory.0.join("calibril.ttf"), &office_calibri_light).unwrap();
        std::fs::write(
            directory.0.join("calibrili.ttf"),
            &office_calibri_light_italic,
        )
        .unwrap();
        for (name, bytes) in &office_consolas {
            std::fs::write(directory.0.join(name), bytes).unwrap();
        }
        std::fs::write(directory.0.join("symbol.ttf"), &office_symbol).unwrap();
        std::fs::write(directory.0.join("Wingdings.ttf"), &office_wingdings).unwrap();
        std::fs::write(directory.0.join("Wingdings 2.ttf"), &office_wingdings2).unwrap();
        std::fs::write(directory.0.join("Wingdings 3.ttf"), &office_wingdings3).unwrap();
        std::fs::write(directory.0.join("webdings.ttf"), &office_webdings).unwrap();
        load_word_office_fonts(&mut database, &directory.0);
        add_word_office_subfamily_aliases(&mut database);
        let count_after_first = database.len();
        add_word_office_subfamily_aliases(&mut database);
        assert_eq!(database.len(), count_after_first);

        let mut fonts = FontManager::from_base_database(database);
        for (idx, (bold, italic)) in [(false, false), (true, false), (false, true), (true, true)]
            .into_iter()
            .enumerate()
        {
            let id = fonts.resolve_font(Some("Consolas"), bold, italic).unwrap();
            assert_eq!(
                fonts.font_data(id).unwrap().data.as_ref(),
                office_consolas[idx].1.as_slice(),
                "Consolas bold={bold} italic={italic}"
            );
        }
        for (family, expected, sample) in [
            ("Symbol", office_symbol.as_slice(), "\u{f0b7}"),
            ("Wingdings", office_wingdings.as_slice(), "\u{f06e}"),
            ("Wingdings 2", office_wingdings2.as_slice(), "\u{f050}"),
            ("Wingdings 3", office_wingdings3.as_slice(), "\u{f050}"),
            ("Webdings", office_webdings.as_slice(), "\u{f0fc}"),
        ] {
            let id = fonts.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(
                fonts.font_data(id).unwrap().data.as_ref(),
                expected,
                "{family} must resolve to Office face over prior system face"
            );
            let (sym_text, sym_id) = fonts
                .resolve_word_symbol_text(Some(family), false, false, sample, false)
                .unwrap();
            assert_eq!(sym_text, sample, "{family} PUA text must stay intact");
            assert_eq!(
                fonts.font_data(sym_id).unwrap().data.as_ref(),
                expected,
                "{family} PUA run must use Office face"
            );
            assert!(
                fonts.has_original_symbol_coverage(sym_id, Some(family), sample),
                "{family} must report direct PUA coverage"
            );
        }

        // Calibri Light resolves to Light faces without colliding with regular Calibri.
        let calibri_reg = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        assert_eq!(
            fonts.font_data(calibri_reg).unwrap().data.as_ref(),
            office_calibri_regular.as_slice()
        );
        for (bold, italic, expected_bytes, expect_syn_bold) in [
            (false, false, office_calibri_light.as_slice(), false),
            (true, false, office_calibri_light.as_slice(), true),
            (false, true, office_calibri_light_italic.as_slice(), false),
            (true, true, office_calibri_light_italic.as_slice(), true),
        ] {
            let id = fonts
                .resolve_font(Some("Calibri Light"), bold, italic)
                .unwrap();
            let selected = fonts.font_data(id).unwrap();
            assert_eq!(selected.data.as_ref(), expected_bytes);
            assert_eq!(selected.synthetic_bold, expect_syn_bold);
            assert!(!selected.synthetic_italic);
        }

        // Embedded and caller fonts keep precedence and exact byte binding even
        // after symbol replacement removed two prior faces for one Office face.
        let embedded_bytes = include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice();
        fonts
            .load_embedded_fonts(&[
                (vec!["Calibri Light".into()], embedded_bytes.into()),
                (vec!["FX483EmbeddedAlias".into()], embedded_bytes.into()),
            ])
            .unwrap();
        for family in ["Calibri Light", "FX483EmbeddedAlias"] {
            let embedded_id = fonts.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(
                fonts.font_data(embedded_id).unwrap().data.as_ref(),
                embedded_bytes,
                "embedded {family} must bind exact bytes after symbol compaction"
            );
        }
        let caller_bytes = include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice();
        assert!(fonts.load_additional_fonts(&[
            FontFile {
                family: "Calibri Light".into(),
                data: caller_bytes.into(),
            },
            FontFile {
                family: "FX483CallerAlias".into(),
                data: caller_bytes.into(),
            },
        ]));
        for family in ["Calibri Light", "FX483CallerAlias"] {
            let caller_id = fonts.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(
                fonts.font_data(caller_id).unwrap().data.as_ref(),
                caller_bytes,
                "caller {family} must bind exact bytes after symbol compaction"
            );
        }

        // Corrupt or missing Office symbol files preserve prior system faces.
        let corrupt_dir = TempDirGuard(
            std::env::temp_dir().join(format!("rdocx-fx483-corrupt-office-{}", std::process::id())),
        );
        let _ = std::fs::remove_dir_all(&corrupt_dir.0);
        std::fs::create_dir(&corrupt_dir.0).unwrap();
        std::fs::write(corrupt_dir.0.join("symbol.ttf"), b"not-a-valid-ttf").unwrap();
        let mut preserved = bundled_font_database();
        preserved.load_font_data(prior_symbol.clone());
        preserved.load_font_data(prior_wingdings.clone());
        load_word_office_fonts(&mut preserved, &corrupt_dir.0);
        add_word_office_subfamily_aliases(&mut preserved);
        let mut preserved_fonts = FontManager::from_base_database(preserved);
        let preserved_sym = preserved_fonts
            .resolve_font(Some("Symbol"), false, false)
            .unwrap();
        assert_eq!(
            preserved_fonts
                .font_data(preserved_sym)
                .unwrap()
                .data
                .as_ref(),
            prior_symbol.as_slice()
        );
        let preserved_wd = preserved_fonts
            .resolve_font(Some("Wingdings"), false, false)
            .unwrap();
        assert_eq!(
            preserved_fonts
                .font_data(preserved_wd)
                .unwrap()
                .data
                .as_ref(),
            prior_wingdings.as_slice()
        );
        let missing_cl = preserved_fonts
            .resolve_font(Some("Calibri Light"), false, false)
            .unwrap();
        assert_eq!(
            preserved_fonts.font_data(missing_cl).unwrap().family,
            "Carlito"
        );

        // Deterministic and non-Word FontManager::new remain isolated from
        // Word's Office DFonts database even after initializing new_for_word.
        let mut det = FontManager::new_deterministic().unwrap();
        let det_cl = det
            .resolve_font(Some("Calibri Light"), false, false)
            .unwrap();
        assert_eq!(det.font_data(det_cl).unwrap().family, "Carlito");
        let det_con = det.resolve_font(Some("Consolas"), false, false).unwrap();
        assert_eq!(det.font_data(det_con).unwrap().family, "Liberation Mono");

        let _word_manager = FontManager::new_for_word();
        let non_word = FontManager::new();
        let mut office_dirs = vec![PathBuf::from(
            "/Applications/Microsoft Word.app/Contents/Resources/DFonts",
        )];
        if let Some(home) = std::env::var_os("HOME") {
            office_dirs.push(
                PathBuf::from(home)
                    .join("Applications/Microsoft Word.app/Contents/Resources/DFonts"),
            );
        }
        assert!(!non_word.db.faces().any(|face| {
            matches!(
                &face.source,
                fontdb::Source::File(path) if office_dirs.iter().any(|dir| path.starts_with(dir))
            )
        }));
        assert!(!normal_font_database().faces().any(|face| {
            matches!(
                &face.source,
                fontdb::Source::File(path)
                    if path.starts_with(&directory.0)
                        || office_dirs.iter().any(|dir| path.starts_with(dir))
            )
        }));
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn fx487_word_office_scans_dfonts_skips_core_duplicates_and_aliases_subfamilies() {
        struct TempDirGuard(PathBuf);
        impl Drop for TempDirGuard {
            fn drop(&mut self) {
                let _ = std::fs::remove_dir_all(&self.0);
            }
        }

        let directory = TempDirGuard(
            std::env::temp_dir().join(format!("rdocx-fx487-office-dfonts-{}", std::process::id())),
        );
        let _ = std::fs::remove_dir_all(&directory.0);
        std::fs::create_dir(&directory.0).unwrap();

        // Synthetic Office DFonts: Aptos regular + Light (300) + SemiBold (600) +
        // ExtraBold (800) + Black (900), Microsoft YaHei Light (290), Yu Gothic Medium
        // (500), Yu Gothic UI Semilight (350), uppercase `.TTF` (COOPBL.TTF), a
        // competing same-family pair (`01-OrderProbe.ttf` vs `02-OrderProbe.ttf`) to
        // prove deterministic sorted filename order, plus a core macOS duplicate
        // (`arial.ttf`) that must be skipped, a non-font file and a subdirectory.
        let aptos_regular =
            font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), "Aptos");
        let aptos_light = font_with_os2_weight(
            font_with_family(include_bytes!("../fonts/Carlito-Regular.ttf"), "Aptos"),
            300,
        );
        let aptos_semibold = font_with_os2_weight(
            font_with_family(include_bytes!("../fonts/Carlito-Bold.ttf"), "Aptos"),
            600,
        );
        let aptos_extrabold = font_with_os2_weight(
            font_with_family(include_bytes!("../fonts/Caladea-Bold.ttf"), "Aptos"),
            800,
        );
        let aptos_black = font_with_os2_weight(
            font_with_family(include_bytes!("../fonts/LiberationSans-Bold.ttf"), "Aptos"),
            900,
        );
        let yahei_light = font_with_os2_weight(
            font_with_family(
                include_bytes!("../fonts/Carlito-Regular.ttf"),
                "Microsoft YaHei",
            ),
            290,
        );
        let yugoth_medium = font_with_os2_weight(
            font_with_family(
                include_bytes!("../fonts/LiberationMono-Regular.ttf"),
                "Yu Gothic",
            ),
            500,
        );
        let yugoth_ui_semilight = font_with_os2_weight(
            font_with_family(
                include_bytes!("../fonts/Carlito-Regular.ttf"),
                "Yu Gothic UI",
            ),
            350,
        );
        let cooper_upper_ext = font_with_family(
            include_bytes!("../fonts/LiberationSerif-Regular.ttf"),
            "Cooper Black",
        );
        let order_first =
            font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), "OrderProbe");
        let order_second = font_with_family(
            include_bytes!("../fonts/LiberationMono-Regular.ttf"),
            "OrderProbe",
        );
        let duplicate_arial = font_with_family(
            include_bytes!("../fonts/LiberationMono-Regular.ttf"),
            "Arial",
        );

        // Write `02` before `01` so directory-creation order disagrees with sorted order.
        std::fs::write(directory.0.join("02-OrderProbe.ttf"), &order_second).unwrap();
        std::fs::write(directory.0.join("01-OrderProbe.ttf"), &order_first).unwrap();
        std::fs::write(directory.0.join("Aptos.ttf"), &aptos_regular).unwrap();
        std::fs::write(directory.0.join("Aptos-Light.ttf"), &aptos_light).unwrap();
        std::fs::write(directory.0.join("Aptos-SemiBold.ttf"), &aptos_semibold).unwrap();
        std::fs::write(directory.0.join("Aptos-ExtraBold.ttf"), &aptos_extrabold).unwrap();
        std::fs::write(directory.0.join("Aptos-Black.ttf"), &aptos_black).unwrap();
        std::fs::write(directory.0.join("msyhl.ttf"), &yahei_light).unwrap();
        std::fs::write(directory.0.join("YuGothM.ttf"), &yugoth_medium).unwrap();
        std::fs::write(directory.0.join("YuGothR.ttf"), &yugoth_ui_semilight).unwrap();
        std::fs::write(directory.0.join("COOPBL.TTF"), &cooper_upper_ext).unwrap();
        std::fs::write(directory.0.join("arial.ttf"), &duplicate_arial).unwrap();
        std::fs::write(directory.0.join("README.txt"), b"not a font").unwrap();
        std::fs::create_dir(directory.0.join("nested")).unwrap();

        let mut database = bundled_font_database();
        let system_arial = font_with_family(
            include_bytes!("../fonts/LiberationSans-Regular.ttf"),
            "Arial",
        );
        database.load_font_data(system_arial.clone());

        load_word_office_fonts(&mut database, &directory.0);
        let order_probe_files: Vec<String> = database
            .faces()
            .filter(|face| face.families.iter().any(|(name, _)| name == "OrderProbe"))
            .filter_map(|face| match &face.source {
                fontdb::Source::File(path) => path
                    .file_name()
                    .map(|name| name.to_string_lossy().into_owned()),
                _ => None,
            })
            .collect();
        assert_eq!(
            order_probe_files,
            vec!["01-OrderProbe.ttf", "02-OrderProbe.ttf"],
            "DFonts directory scan must load faces in deterministic sorted filename order"
        );
        add_word_office_subfamily_aliases(&mut database);
        // Second call must be idempotent without duplicating alias faces.
        let count_after_first = database.len();
        add_word_office_subfamily_aliases(&mut database);
        assert_eq!(database.len(), count_after_first);

        let mut fm = FontManager::from_base_database(database);

        // Discovered Office faces (including uppercase .TTF extension and sorted tie-break).
        let aptos_id = fm.resolve_font(Some("Aptos"), false, false).unwrap();
        assert_eq!(
            fm.font_data(aptos_id).unwrap().data.as_ref(),
            aptos_regular.as_slice()
        );
        let cooper_id = fm.resolve_font(Some("Cooper Black"), false, false).unwrap();
        assert_eq!(
            fm.font_data(cooper_id).unwrap().data.as_ref(),
            cooper_upper_ext.as_slice()
        );
        let order_id = fm.resolve_font(Some("OrderProbe"), false, false).unwrap();
        assert_eq!(
            fm.font_data(order_id).unwrap().data.as_ref(),
            order_first.as_slice()
        );

        // Name ID 1 subfamily aliases across all covered OS/2 weights (290, 300, 350, 500, 600, 800, 900).
        for (family, expected) in [
            ("Aptos Light", aptos_light.as_slice()),
            ("Aptos SemiBold", aptos_semibold.as_slice()),
            ("Aptos ExtraBold", aptos_extrabold.as_slice()),
            ("Aptos Black", aptos_black.as_slice()),
            ("Microsoft YaHei Light", yahei_light.as_slice()),
            ("Yu Gothic Medium", yugoth_medium.as_slice()),
            ("Yu Gothic UI Semilight", yugoth_ui_semilight.as_slice()),
        ] {
            let id = fm.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(
                fm.font_data(id).unwrap().data.as_ref(),
                expected,
                "expected exact subfamily alias bytes for {family}"
            );
        }

        // Core macOS duplicate `arial.ttf` must be skipped so system Arial stays untouched.
        let arial_id = fm.resolve_font(Some("Arial"), false, false).unwrap();
        assert_eq!(
            fm.font_data(arial_id).unwrap().data.as_ref(),
            system_arial.as_slice()
        );
        assert!(
            !fm.db.faces().any(|face| {
                matches!(
                    &face.source,
                    fontdb::Source::File(path) if path.ends_with("arial.ttf")
                )
            }),
            "core macOS duplicate arial.ttf must not be loaded from DFonts"
        );
    }

    #[test]
    fn fx491_word_underline_metrics_reads_post_table() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts load");
        let regular = fm
            .resolve_font(Some("Calibri"), false, false)
            .expect("bundled Carlito regular");
        let bold = fm
            .resolve_font(Some("Calibri"), true, false)
            .expect("bundled Carlito bold");

        let (reg_center_11, reg_thick_11) = fm
            .word_underline_metrics(regular, 11.0)
            .expect("regular face exposes TrueType post underline metrics");
        let (reg_center_22, reg_thick_22) = fm
            .word_underline_metrics(regular, 22.0)
            .expect("metrics scale with font size");
        let (bold_center_11, bold_thick_11) = fm
            .word_underline_metrics(bold, 11.0)
            .expect("bold face exposes TrueType post underline metrics");

        assert!(
            reg_center_11 > 0.8 && reg_center_11 < 2.5,
            "regular 11 pt underline center must sit below baseline: {reg_center_11}"
        );
        assert!(
            reg_thick_11 > 0.4 && reg_thick_11 < 1.5,
            "regular 11 pt underline thickness must be positive: {reg_thick_11}"
        );
        assert!(
            (reg_center_22 - reg_center_11 * 2.0).abs() < 1e-6,
            "underline offset scales linearly with font size"
        );
        assert!(
            (reg_thick_22 - reg_thick_11 * 2.0).abs() < 1e-6,
            "underline thickness scales linearly with font size"
        );
        assert!(
            bold_center_11 > 0.8 && bold_thick_11 >= reg_thick_11,
            "bold post thickness ({bold_thick_11}) must be at least regular ({reg_thick_11})"
        );
        assert_eq!(fm.word_underline_metrics(FontId(u32::MAX), 11.0), None);
        assert_eq!(fm.word_underline_metrics(regular, 0.0), None);
        assert_eq!(fm.word_underline_metrics(regular, -5.0), None);
        assert_eq!(fm.word_underline_metrics(regular, f64::NAN), None);
        assert_eq!(fm.word_underline_metrics(regular, f64::INFINITY), None);
        assert!(
            fm.word_underline_metrics(regular, f64::MAX)
                .is_none_or(|(c, s)| c.is_finite() && s.is_finite())
        );
    }

    #[test]
    fn load_system_font() {
        let mut fm = FontManager::new();
        // Should be able to resolve at least one font via fallback
        let result = fm.resolve_font(None, false, false);
        // On CI or systems without fonts this might fail, so we just check it doesn't panic
        if let Ok(id) = result {
            assert_eq!(id.0, 0);
        }
    }

    #[test]
    fn font_metrics_positive() {
        let mut fm = FontManager::new();
        if let Ok(id) = fm.resolve_font(None, false, false) {
            let metrics = fm.metrics(id, 12.0).unwrap();
            assert!(metrics.ascent > 0.0);
            assert!(metrics.descent > 0.0);
            assert!(metrics.units_per_em > 0);
        }
    }

    #[test]
    fn shape_hello_world() {
        let mut fm = FontManager::new();
        if let Ok(id) = fm.resolve_font(None, false, false) {
            let shaped = fm.shape_text(id, "Hello World", 12.0).unwrap();
            assert!(!shaped.glyph_ids.is_empty());
            assert_eq!(shaped.glyph_ids.len(), shaped.advances.len());
            assert!(shaped.width > 0.0);
        }
    }

    #[test]
    fn font_caching() {
        let mut fm = FontManager::new();
        if let Ok(id1) = fm.resolve_font(Some("Arial"), false, false) {
            let id2 = fm.resolve_font(Some("Arial"), false, false).unwrap();
            assert_eq!(id1, id2);
        }
    }

    #[test]
    fn font_resolution_alias_cache_is_bounded() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        for index in 0..(RESOLUTION_CACHE_MAX_ENTRIES + 20) {
            fm.resolve_font(Some(&format!("Missing family {index}")), false, false)
                .expect("fallback font resolves");
        }
        assert!(fm.cache.len() <= RESOLUTION_CACHE_MAX_ENTRIES);
        assert!(fm.fonts.len() <= RESOLUTION_CACHE_MAX_ENTRIES);
    }

    #[test]
    fn bold_italic_variants() {
        let mut fm = FontManager::new();
        let regular = fm.resolve_font(None, false, false);
        let bold = fm.resolve_font(None, true, false);
        if let (Ok(r), Ok(b)) = (regular, bold) {
            // Bold should get a different font ID (different variant)
            assert_ne!(r, b);
        }
    }

    /// Latin text must resolve exactly as it did before, so the coverage check
    /// cannot disturb the overwhelmingly common case.
    #[test]
    fn latin_text_resolves_the_same_as_by_name() {
        let mut fm = FontManager::new();
        let Ok(by_name) = fm.resolve_font(Some("Arial"), false, false) else {
            return;
        };
        let for_text = fm
            .resolve_font_for_text(Some("Arial"), false, false, "Hello world")
            .unwrap();
        assert_eq!(by_name, for_text);
    }

    /// Text nothing can draw must keep the requested font rather than failing.
    ///
    /// The approved deterministic fallbacks intentionally do not cover emoji,
    /// so the search is guaranteed to come up empty. The text still needs a
    /// font so it occupies the right space.
    #[test]
    fn text_no_font_can_draw_keeps_the_requested_font() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let primary = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let resolved = fm
            .resolve_font_for_text(Some("Carlito"), false, false, "🀄")
            .unwrap();
        assert_eq!(
            primary, resolved,
            "with no covering font available the original must be kept"
        );
    }

    /// Whitespace absent from a font is not a reason to go hunting for another.
    #[test]
    fn whitespace_does_not_trigger_a_fallback() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        let by_name = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let idx = fm.index_of(by_name).unwrap();
        // A non-breaking space and a tab, neither of which every face carries.
        assert!(
            fm.uncovered(idx, "a\u{00a0}b\tc")
                .iter()
                .all(|c| *c != '\t'),
            "control and whitespace characters must be ignored"
        );
    }

    /// When the machine does have a CJK font, CJK text must not keep a Latin
    /// font that cannot draw it.
    ///
    /// Skipped where no such font is installed, which is why it asserts
    /// nothing about which font is chosen.
    #[test]
    fn cjk_text_moves_off_a_latin_font_when_possible() {
        let mut fm = FontManager::new();
        let Ok(latin) = fm.resolve_font(Some("Liberation Serif"), false, false) else {
            return;
        };
        let Some(idx) = fm.index_of(latin) else {
            return;
        };
        if fm.uncovered(idx, "这是中文").is_empty() {
            return; // that font somehow covers it, nothing to prove
        }
        let resolved = fm
            .resolve_font_for_text(Some("Liberation Serif"), false, false, "这是中文")
            .unwrap();
        if resolved == latin {
            return; // no covering font installed on this machine
        }
        let new_idx = fm.index_of(resolved).unwrap();
        assert!(
            fm.uncovered(new_idx, "这是中文").len() < fm.uncovered(idx, "这是中文").len(),
            "the replacement must cover more of the text than the original"
        );
    }

    #[test]
    fn hangul_and_kana_receive_their_own_script_and_shaper_tag() {
        for character in [
            '\u{1100}', '\u{1112}', '\u{3131}', '\u{318e}', '\u{a960}', '\u{a97c}', '한', '힣',
            '\u{d7b0}', '\u{d7ff}', '\u{ffa0}', '\u{ffdc}',
        ] {
            assert_eq!(
                script_for_char(character),
                TextScript::Hangul,
                "{character:?} is Hangul"
            );
        }
        for character in [
            '\u{3041}', 'こ', 'ン', '\u{30ff}', '\u{31f0}', '\u{31ff}', '\u{ff66}', '\u{ff9f}',
        ] {
            assert_eq!(
                script_for_char(character),
                TextScript::Kana,
                "{character:?} is Kana"
            );
        }
        assert_eq!(
            harfrust_script(TextScript::Hangul),
            harfrust::script::HANGUL
        );
        assert_eq!(
            harfrust_script(TextScript::Kana),
            harfrust::script::HIRAGANA
        );

        // The two new ranges must be additions, never a re-routing. Sweeping
        // the whole Basic Multilingual Plane proves no codepoint that already
        // had a script identity moved to a different one.
        let previously_mapped = |codepoint: u32| match codepoint {
            0x0041..=0x024f | 0x1e00..=0x1eff => Some(TextScript::Latin),
            0x0590..=0x05ff => Some(TextScript::Hebrew),
            0x0600..=0x06ff | 0x0750..=0x077f | 0x08a0..=0x08ff => Some(TextScript::Arabic),
            0x0900..=0x097f | 0xa8e0..=0xa8ff => Some(TextScript::Devanagari),
            0x0e00..=0x0e7f => Some(TextScript::Thai),
            0x3400..=0x4dbf | 0x4e00..=0x9fff | 0xf900..=0xfaff => Some(TextScript::Han),
            _ => None,
        };
        for codepoint in 0..=0xffff_u32 {
            let Some(character) = char::from_u32(codepoint) else {
                continue;
            };
            let Some(expected) = previously_mapped(codepoint) else {
                continue;
            };
            assert_eq!(
                script_for_char(character),
                expected,
                "U+{codepoint:04X} changed script"
            );
        }
    }

    #[test]
    fn a_mixed_script_string_shapes_every_script_with_a_covering_bundled_face() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts should load");
        for text in ["안녕하세요", "こんにちは", "カタカナ", "שלום"] {
            let font_id = fm
                .resolve_font_for_text(Some("Carlito"), false, false, text)
                .expect("a bundled face covers the fixture repertoire");
            let index = fm.index_of(font_id).expect("resolved font is indexed");
            assert!(
                fm.uncovered(index, text).is_empty(),
                "no bundled face covers {text}"
            );
        }
    }

    #[test]
    fn fx210_owned_diagnostics_roll_back_provisional_scopes_and_replay_final_events() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.begin_layout();
        let id = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        fonts
            .record_font_contribution(id, Some("Aptos"), "accepted")
            .unwrap();
        let accepted = fonts.current_font_diagnostics().to_vec();
        assert_eq!(accepted.len(), 1);
        let accepted_word = fonts.word_substitution_diagnostics();
        assert_eq!(accepted_word.len(), 1);
        let outer = fonts.begin_font_contribution_scope().unwrap();
        fonts
            .record_font_contribution(id, Some("Aptos Display"), "provisional")
            .unwrap();
        fonts
            .record_font_contribution(id, Some("RF278OuterMissing"), "outer")
            .unwrap();
        let outer_word = fonts.word_substitution_diagnostics();
        assert_eq!(outer_word.len(), 3);
        let inner = fonts.begin_font_contribution_scope().unwrap();
        fonts
            .record_font_contribution(id, Some("Aptos"), "nested")
            .unwrap();
        fonts
            .record_font_contribution(id, Some("RF278InnerMissing"), "nested")
            .unwrap();
        assert_eq!(fonts.word_substitution_diagnostics().len(), 4);
        let nested = fonts
            .finish_font_contribution_scope(inner)
            .unwrap()
            .unwrap();
        assert_eq!(fonts.current_font_diagnostics().len(), 2);
        assert_eq!(fonts.word_substitution_diagnostics(), outer_word);
        let staged = fonts
            .finish_font_contribution_scope(outer)
            .unwrap()
            .unwrap();
        assert_eq!(fonts.current_font_diagnostics(), accepted);
        assert_eq!(fonts.word_substitution_diagnostics(), accepted_word);
        fonts.replay_font_trace_events(&staged).unwrap();
        assert_eq!(fonts.word_substitution_diagnostics(), outer_word);
        assert_eq!(fonts.current_font_diagnostics().len(), 2);
        fonts.replay_font_trace_events(&nested).unwrap();
        assert_eq!(fonts.current_font_diagnostics().len(), 2);
        let final_word = fonts.word_substitution_diagnostics();
        assert_eq!(final_word.len(), 4);
        assert!(final_word.iter().any(|fact| {
            fact.message
                .starts_with("Font 'RF278InnerMissing' substituted:")
        }));
        fonts.replay_font_trace_events(&staged).unwrap();
        fonts.replay_font_trace_events(&nested).unwrap();
        assert_eq!(fonts.word_substitution_diagnostics(), final_word);
        assert_eq!(
            fonts.current_font_diagnostics().len(),
            2,
            "Word-only families never enter the PowerPoint channel"
        );
        let final_facts = fonts.current_font_diagnostics().to_vec();
        fonts.begin_layout();
        assert!(fonts.current_font_diagnostics().is_empty());
        assert!(fonts.word_substitution_diagnostics().is_empty());
        fonts
            .record_font_contribution(id, Some("Aptos"), "")
            .unwrap();
        fonts
            .record_font_contribution(id, Some("Calibri"), "accepted")
            .unwrap();
        assert!(fonts.current_font_diagnostics().is_empty());
        fonts.replay_font_trace_events(&staged).unwrap();
        assert_eq!(fonts.current_font_diagnostics(), &final_facts[1..]);
        let replayed_word = fonts.word_substitution_diagnostics();
        assert_eq!(replayed_word.len(), 3);
        assert!(
            replayed_word
                .iter()
                .any(|fact| fact.message.starts_with("Font 'Calibri' substituted:"))
        );
        assert!(
            !replayed_word
                .iter()
                .any(|fact| fact.message.contains("RF278InnerMissing"))
        );
    }

    #[test]
    fn fx210_overflow_cannot_lose_committed_warning_or_publish_provisional_warning() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.begin_layout();
        let id = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        fonts
            .record_font_contribution(id, Some("Aptos"), "accepted")
            .unwrap();
        let accepted = fonts.current_font_diagnostics().to_vec();
        let accepted_word = fonts.word_substitution_diagnostics();
        assert_eq!(accepted_word.len(), 1);
        let scope = fonts.begin_font_contribution_scope().unwrap();
        fonts
            .record_font_contribution(id, Some("RF278OuterMissing"), "outer")
            .unwrap();
        let outer_word = fonts.word_substitution_diagnostics();
        assert_eq!(outer_word.len(), 2);
        let inner = fonts.begin_font_contribution_scope().unwrap();
        fonts
            .record_font_contribution(id, Some("RF278InnerMissing"), "inner")
            .unwrap();
        for _ in 0..=PARAGRAPH_FONT_TRACE_MAX_ENTRIES {
            fonts
                .record_font_contribution(id, Some("Aptos Display"), "staged")
                .unwrap();
        }
        assert!(
            fonts
                .finish_font_contribution_scope(inner)
                .unwrap()
                .is_none()
        );
        assert_eq!(fonts.word_substitution_diagnostics(), outer_word);
        assert_eq!(fonts.current_font_diagnostics(), accepted);
        assert!(
            fonts
                .finish_font_contribution_scope(scope)
                .unwrap()
                .is_none()
        );
        assert_eq!(fonts.current_font_diagnostics(), accepted);
        assert_eq!(fonts.word_substitution_diagnostics(), accepted_word);
        fonts.begin_paragraph_font_trace();
        for _ in 0..=PARAGRAPH_FONT_TRACE_MAX_ENTRIES {
            fonts
                .record_font_contribution(id, Some("Calibri"), "accepted")
                .unwrap();
        }
        fonts
            .record_font_contribution(id, Some("Aptos Display"), "accepted")
            .unwrap();
        assert!(fonts.finish_paragraph_font_events().is_none());
        assert_eq!(fonts.current_font_diagnostics().len(), 2);
        let before = fonts.current_font_diagnostics().to_vec();
        let before_word = fonts.word_substitution_diagnostics();
        assert_eq!(
            before_word.len(),
            3,
            "a trace overflow outside a provisional scope keeps committed facts"
        );
        assert!(
            fonts
                .replay_font_trace_events(&[FontTraceEvent::Contribution(FontContribution {
                    font_id: FontId(u32::MAX),
                    requested_family: Some("Aptos".into()),
                })])
                .is_err()
        );
        assert_eq!(fonts.current_font_diagnostics(), before);
        assert_eq!(fonts.word_substitution_diagnostics(), before_word);
    }

    #[test]
    fn fx211c_original_symbol_coverage_authenticates_physical_family_and_glyphs() {
        let source = include_bytes!("../fonts/Carlito-Regular.ttf");
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.load_additional_fonts(&[FontFile {
            family: "Wingdings".to_owned(),
            data: source.to_vec().into(),
        }]);
        let alias = fonts.resolve_font(Some("Wingdings"), false, false).unwrap();
        assert!(!fonts.has_original_symbol_coverage(alias, Some("Wingdings"), "ÿ"));
        fonts.load_additional_fonts(&[FontFile {
            family: "Wingdings".to_owned(),
            data: font_with_family(source, "Wingdings").into(),
        }]);
        let actual = fonts.resolve_font(Some("Wingdings"), false, false).unwrap();
        assert!(fonts.has_original_symbol_coverage(actual, Some("Wingdings"), "ÿ"));
        assert!(
            fonts
                .unknown_symbol_diagnostics(actual, Some("Wingdings"), "ÿ", "ÿ")
                .is_empty()
        );
        assert!(
            fonts
                .unknown_symbol_diagnostics(
                    FontId(u32::MAX),
                    Some("Wingdings"),
                    "\u{f0ff}",
                    "\u{f0ff}"
                )
                .is_empty()
        );
        let genuine = fonts.font_data(actual).unwrap();
        let original = ttf_parser::Face::parse(source, 0).unwrap();
        let renamed = ttf_parser::Face::parse(genuine.data.as_ref(), 0).unwrap();
        assert_eq!(renamed.glyph_index('ÿ'), original.glyph_index('ÿ'));
        let count = u16::from_be_bytes([source[4], source[5]]) as usize;
        for table in 0..count {
            let tag = ttf_parser::Tag::from_bytes(
                source[12 + table * 16..16 + table * 16].try_into().unwrap(),
            );
            if tag != ttf_parser::Tag::from_bytes(b"name")
                && tag != ttf_parser::Tag::from_bytes(b"head")
            {
                assert_eq!(
                    renamed.raw_face().table(tag),
                    original.raw_face().table(tag)
                );
            }
        }

        assert!(!fonts.has_original_symbol_coverage(actual, Some("Wingdings"), "\u{f0ff}"));
        assert!(!fonts.has_original_symbol_coverage(actual, Some("Symbol"), "ÿ"));
        let resolved = fonts
            .resolve_symbol_text(Some("Wingdings"), false, false, "ÿ", true)
            .unwrap();
        assert_eq!(
            resolved,
            ("ÿ".to_owned(), actual),
            "genuine original glyph beats semantic fallback"
        );
    }

    #[test]
    fn fx210_explicit_symbol_table_is_bounded_and_covered() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        for (family, code, target) in [
            ("Wingdings", 0xa7, '\u{25aa}'),
            ("Wingdings", 0xd8, '\u{27a2}'),
            ("Wingdings", 0xfc, '\u{2713}'),
            ("Wingdings", 0x76, '\u{2756}'),
            ("Wingdings", 0x71, '\u{2751}'),
            ("Wingdings", 0x6e, '\u{25a0}'),
            ("Wingdings", 0xfe, '\u{2611}'),
            ("Symbol", 0xb7, '\u{2022}'),
        ] {
            for code in [code, code + 0xf000] {
                let original = char::from_u32(code).unwrap().to_string();
                let (display, id) = fonts
                    .resolve_symbol_text(Some(family), false, false, &original, false)
                    .unwrap();
                assert_eq!(display, target.to_string());
                let shaped = fonts.shape_text(id, &display, 12.0).unwrap();
                assert!(!shaped.glyph_ids.is_empty());
                assert!(shaped.glyph_ids.iter().all(|glyph| *glyph != 0));
            }
        }
        for (family, original) in [
            ("Wingdings 2", "\u{f0a7}"),
            ("Unrelated", "\u{f0a7}"),
            ("Wingdings", "\u{f001}"),
            ("Wingdings", "\u{f0b7}"),
        ] {
            assert_eq!(
                fonts
                    .resolve_symbol_text(Some(family), false, false, original, false)
                    .unwrap()
                    .0,
                original
            );
        }
        assert_eq!(
            fonts
                .resolve_symbol_text(Some("Wingdings"), false, false, "\u{f0b7}", true)
                .unwrap()
                .0,
            "\u{2022}"
        );
        let id = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        assert_eq!(
            fonts
                .resolve_symbol_text(Some("Carlito"), false, false, "v", false)
                .unwrap(),
            ("v".into(), id)
        );
    }
    #[test]
    fn issue433_word_substitutions_keep_every_distinct_request_and_reset() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.begin_layout();
        for index in 0..70 {
            let request = format!("Issue433Missing{index}");
            let (_, id) = fonts
                .resolve_word_symbol_text(Some(&request), false, false, "text", false)
                .unwrap();
            fonts
                .record_font_contribution(id, Some(&request), "text")
                .unwrap();
        }
        let facts = fonts.word_substitution_diagnostics();
        assert_eq!(
            facts.len(),
            70,
            "every distinct substitution must be reported"
        );
        for index in 0..70 {
            assert!(facts.iter().any(|fact| fact.message.starts_with(&format!(
                "Font 'Issue433Missing{index}' substituted: selected '"
            )) && fact.message.ends_with("from the bundled tier")));
        }
        let (_, id) = fonts
            .resolve_word_symbol_text(Some("Issue433Missing0"), false, false, "text", false)
            .unwrap();
        fonts
            .record_font_contribution(id, Some("Issue433Missing0"), "text")
            .unwrap();
        assert_eq!(
            fonts.word_substitution_diagnostics(),
            facts,
            "repeated requests are deduplicated"
        );
        assert!(
            fonts.current_font_diagnostics().is_empty(),
            "PowerPoint facts stay separate"
        );
        fonts.begin_layout();
        assert!(fonts.word_substitution_diagnostics().is_empty());
    }

    #[test]
    fn issue433_wingdings_2_maps_only_on_the_word_symbol_path() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        for (code, target) in [
            (0xa1, '\u{25a0}'),
            (0xa2, '\u{25a0}'),
            (0xa3, '\u{25a1}'),
            (0x9f, '\u{25aa}'),
            (0x99, '\u{25cb}'),
            (0x96, '\u{25cf}'),
            (0x97, '\u{2022}'),
            (0xb7, '\u{2b27}'),
        ] {
            for code in [code, code + 0xf000] {
                let original = char::from_u32(code).unwrap().to_string();
                let (display, id) = fonts
                    .resolve_word_symbol_text(Some("Wingdings 2"), false, false, &original, false)
                    .unwrap();
                assert_eq!(display, target.to_string(), "U+{code:04X}");
                let shaped = fonts.shape_text(id, &display, 12.0).unwrap();
                assert!(!shaped.glyph_ids.is_empty());
                assert!(shaped.glyph_ids.iter().all(|glyph| *glyph != 0));
            }
        }
        // The shared PowerPoint path keeps Wingdings 2 private-use codes.
        assert_eq!(
            fonts
                .resolve_symbol_text(Some("Wingdings 2"), false, false, "\u{f0a1}", false)
                .unwrap()
                .0,
            "\u{f0a1}"
        );
        let word = fonts
            .resolve_word_symbol_text(Some("Wingdings 2"), false, false, "\u{f0a1}", false)
            .unwrap();
        assert_eq!(word.0, "\u{25a0}");
        // An unmapped code keeps its scalar and reports the family and code.
        let unmapped = fonts
            .resolve_word_symbol_text(Some("Wingdings 2"), false, false, "\u{f0a7}", false)
            .unwrap();
        assert_eq!(unmapped.0, "\u{f0a7}");
        assert_eq!(
            fonts.unknown_word_symbol_diagnostics(
                unmapped.1,
                Some("Wingdings 2"),
                "\u{f0a7}",
                &unmapped.0,
            ),
            ["Unknown Wingdings 2 symbol U+F0A7: original code retained"]
        );
        assert!(
            fonts
                .unknown_symbol_diagnostics(
                    unmapped.1,
                    Some("Wingdings 2"),
                    "\u{f0a7}",
                    &unmapped.0,
                )
                .is_empty(),
            "the shared PowerPoint path must not report Wingdings 2"
        );
        // The bundled faces are not a physical Wingdings 2, so original-code
        // coverage cannot suppress the bounded semantic map.
        assert!(!fonts.has_original_symbol_coverage(unmapped.1, Some("Wingdings 2"), "\u{f0a7}"));
    }

    #[test]
    fn fx210_caller_labels_cannot_authenticate_aptos_or_original_symbol_faces() {
        let source = bundled_font_data()
            .into_iter()
            .find(|(family, _)| *family == "Carlito")
            .unwrap()
            .1;
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.load_additional_fonts(&[FontFile {
            family: "Aptos".to_owned(),
            data: source.to_vec().into(),
        }]);
        fonts.begin_layout();
        let selected = fonts.resolve_font(Some("Aptos"), false, false).unwrap();
        let index = fonts.index_of(selected).unwrap();
        assert_eq!(fonts.fonts[index].data.as_ref(), source);
        assert_eq!(fonts.fonts[index].face_index, 0);
        assert!(fonts.physical_requested_family_matches(index, "Carlito"));
        assert!(!fonts.physical_requested_family_matches(index, "Aptos"));
        fonts
            .record_font_contribution(selected, Some("Aptos"), "actual")
            .unwrap();
        assert_eq!(fonts.current_font_diagnostics().len(), 1);
        assert!(
            fonts.current_font_diagnostics()[0]
                .message
                .contains("Font 'Aptos' is approximate")
        );
        assert!(
            fonts.current_font_diagnostics()[0]
                .message
                .contains("Carlito")
        );
        // Accepted caller aliases still choose the same original bytes on replay.
        fonts.begin_paragraph_font_trace();
        fonts
            .record_font_contribution(selected, Some("Aptos"), "actual")
            .unwrap();
        let events = fonts.finish_paragraph_font_events().unwrap();
        fonts.begin_layout();
        fonts.replay_font_trace_events(&events).unwrap();
        assert_eq!(fonts.current_font_diagnostics().len(), 1);
        assert_eq!(fonts.font_data(selected).unwrap().data.as_ref(), source);

        fonts.load_additional_fonts(&[FontFile {
            family: "Wingdings".to_owned(),
            data: source.to_vec().into(),
        }]);
        let aliased = fonts.resolve_font(Some("Wingdings"), false, false).unwrap();
        let index = fonts.index_of(aliased).unwrap();
        assert_eq!(fonts.fonts[index].data.as_ref(), source);
        assert!(
            fonts.uncovered(index, "ü").is_empty(),
            "Carlito genuinely covers the low-byte operand"
        );
        assert!(!fonts.physical_requested_family_matches(index, "Wingdings"));
        let (display, id) = fonts
            .resolve_symbol_text(Some("Wingdings"), false, false, "ü", false)
            .unwrap();
        assert_eq!(
            display, "✓",
            "a caller label cannot give Carlito's Latin glyph original Wingdings precedence"
        );
        assert!(
            fonts
                .shape_text(id, &display, 12.0)
                .unwrap()
                .glyph_ids
                .iter()
                .all(|glyph| *glyph != 0)
        );
        let (original, genuine) = fonts
            .resolve_symbol_text(Some("Carlito"), false, false, "ü", false)
            .unwrap();
        assert_eq!(original, "ü");
        let index = fonts.index_of(genuine).unwrap();
        assert!(fonts.physical_requested_family_matches(index, "Carlito"));
        assert!(fonts.uncovered(index, &original).is_empty());
        assert_eq!(fonts.fonts[index].data.as_ref(), source);
    }

    #[test]
    fn fx210_physical_family_authentication_reads_the_selected_collection_face() {
        let bundled = bundled_font_data();
        let caladea = bundled
            .iter()
            .find(|(family, _)| *family == "Caladea")
            .unwrap()
            .1;
        let carlito = bundled
            .iter()
            .find(|(family, _)| *family == "Carlito")
            .unwrap()
            .1;
        let collection = test_ttc(&[caladea, carlito]);
        let mut fonts = FontManager::new_deterministic().unwrap();
        fonts.load_additional_fonts(&[FontFile {
            family: "Two physical families".to_owned(),
            data: collection.clone().into(),
        }]);
        let selected = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let index = fonts.index_of(selected).unwrap();
        assert_eq!(fonts.fonts[index].data.as_ref(), collection);
        assert_eq!(fonts.fonts[index].face_index, 1);
        assert!(fonts.physical_requested_family_matches(index, "Carlito"));
        assert!(!fonts.physical_requested_family_matches(index, "Caladea"));
        assert!(!fonts.physical_requested_family_matches(index, "Two physical families"));
        let first = fonts.resolve_font(Some("Caladea"), false, false).unwrap();
        let index = fonts.index_of(first).unwrap();
        assert_eq!(fonts.fonts[index].face_index, 0);
        assert!(fonts.physical_requested_family_matches(index, "Caladea"));
        assert!(!fonts.physical_requested_family_matches(index, "Carlito"));
        assert!(!fonts.physical_requested_family_matches(usize::MAX, "Carlito"));
    }

    #[test]
    fn fx413c_map_font_name_case_insensitive_and_cyrillic_serif_fallback() {
        assert_eq!(map_font_name("CALIBRI"), &["Calibri", "Carlito"]);
        assert_eq!(
            map_font_name("  Aptos Display "),
            &["Aptos Display", "Aptos", "Carlito", "Liberation Sans"]
        );
        assert!(map_font_name("Cambria").contains(&"Liberation Serif"));
        assert!(map_font_name("Bookman Old Style").contains(&"Liberation Serif"));
    }

    #[test]
    fn fx413c_medial_hyphen_breaks_before_digits_but_not_leading_minus() {
        let orcid = "0000-0002-8431-6613";
        let breaks = multilingual_break_opportunities(orcid);
        assert!(
            breaks.contains(&5) && breaks.contains(&10) && breaks.contains(&15),
            "expected break offsets after medial hyphens before digits, got {breaks:?}"
        );
        let negative = "value -5";
        let neg_breaks = multilingual_break_opportunities(negative);
        assert!(
            !neg_breaks.contains(&7),
            "leading minus before digit must not break: {neg_breaks:?}"
        );
    }

    #[test]
    fn solidus_joined_alphanumerics_do_not_break() {
        let text = "包括SM2/SM3/SM4国密算法";
        let breaks = multilingual_break_opportunities(text);
        assert!(breaks.contains(&6), "CJK to Latin may break: {breaks:?}");
        assert!(
            !breaks.contains(&10) && !breaks.contains(&14),
            "solidus inside an alphanumeric token must not break: {breaks:?}"
        );
        assert!(breaks.contains(&17), "Latin to CJK may break: {breaks:?}");
        // Positive control: a solidus not flanked by ASCII alphanumerics still allows a break.
        let cjk_slash = "中/A";
        let cjk_slash_breaks = multilingual_break_opportunities(cjk_slash);
        assert!(
            cjk_slash_breaks.contains(&4),
            "solidus after CJK should still allow a break: {cjk_slash_breaks:?}"
        );
    }

    #[test]
    fn fx498_strips_legacy_codepage_font_suffixes() {
        assert_eq!(
            strip_legacy_codepage_suffix("Times New Roman CYR"),
            Some("Times New Roman")
        );
        assert_eq!(
            strip_legacy_codepage_suffix("Times New Roman cyr"),
            Some("Times New Roman")
        );
        assert_eq!(strip_legacy_codepage_suffix("Arial CE"), Some("Arial"));
        assert_eq!(strip_legacy_codepage_suffix("Arial (W1)"), Some("Arial"));
        assert_eq!(strip_legacy_codepage_suffix("Arial (w1)"), Some("Arial"));
        assert_eq!(
            strip_legacy_codepage_suffix("Courier New Baltic"),
            Some("Courier New")
        );
        assert_eq!(
            strip_legacy_codepage_suffix("Courier New BALTIC"),
            Some("Courier New")
        );
        assert_eq!(
            strip_legacy_codepage_suffix("Times New Roman Greek"),
            Some("Times New Roman")
        );
        assert_eq!(strip_legacy_codepage_suffix("Arial Tur"), Some("Arial"));
        assert_eq!(strip_legacy_codepage_suffix("Минск CYR"), Some("Минск"));
        assert_eq!(strip_legacy_codepage_suffix("Übung CE"), Some("Übung"));
        assert_eq!(strip_legacy_codepage_suffix("日本語"), None);
        assert_eq!(strip_legacy_codepage_suffix("CYR"), None);
        assert_eq!(strip_legacy_codepage_suffix("Calibri"), None);

        // In deterministic mode, "Times New Roman CYR" maps via stripped base
        // "Times New Roman" -> "Liberation Serif" rather than generic sans "Carlito".
        let mut fm = FontManager::new_deterministic().unwrap();
        let tnr = fm
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        let tnr_cyr = fm
            .resolve_font(Some("Times New Roman CYR"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(tnr_cyr).unwrap()].family,
            fm.fonts[fm.index_of(tnr).unwrap()].family,
            "Times New Roman CYR must resolve to same serif fallback as Times New Roman"
        );

        // Explicit alias on the stripped base takes precedence over a caller label alias
        // (matching direct lookup precedence).
        let bundled = bundled_font_data();
        let caladea_bytes = bundled
            .iter()
            .find(|(name, _)| name.contains("Caladea"))
            .expect("bundled Caladea")
            .1
            .to_vec();
        fm.load_additional_fonts(&[FontFile {
            family: "LegacyCustom".into(),
            data: Arc::from(caladea_bytes),
        }]);
        let direct_cyr = fm
            .resolve_font(Some("LegacyCustom CYR"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(direct_cyr).unwrap()].family,
            "Caladea",
            "stripped base must resolve direct caller label when no explicit alias exists"
        );
        fm.set_caller_aliases(&[("LegacyCustom".into(), "Liberation Mono".into())]);
        let aliased_cyr = fm
            .resolve_font(Some("LegacyCustom CYR"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(aliased_cyr).unwrap()].family,
            "Liberation Mono",
            "explicit alias on stripped base must take precedence over caller label alias"
        );
    }

    #[test]
    fn fx498_system_mode_prefers_same_family_regular_for_missing_arabic_in_italic() {
        // 1. Deterministic mode keeps bundled Noto Sans Arabic first for Arabic.
        let mut det = FontManager::new_deterministic().unwrap();
        assert!(!det.system_fonts_loaded);
        let det_ar = det
            .resolve_font_for_text(Some("Times New Roman"), false, true, "العربية")
            .unwrap();
        assert_eq!(
            det.fonts[det.index_of(det_ar).unwrap()].family,
            "Noto Sans Arabic",
            "deterministic mode must keep bundled Noto Sans Arabic fallback"
        );

        // 2. Construct a synthetic system-mode database with a caller-supplied family
        //    whose Regular face carries Arabic glyphs and whose Italic face does not.
        //    Verify both named family and `family = None` (default "Arial") probe
        //    upright before falling back.
        let bundled = bundled_font_data();
        let arabic_regular = bundled
            .iter()
            .find(|(name, bytes)| {
                name.contains("Arabic")
                    && ttf_parser::Face::parse(bytes, 0).is_ok_and(|f| !f.is_bold())
            })
            .expect("bundled Noto Sans Arabic Regular")
            .1
            .to_vec();
        let carlito_italic = bundled
            .iter()
            .find(|(name, bytes)| {
                name.contains("Carlito")
                    && ttf_parser::Face::parse(bytes, 0)
                        .is_ok_and(|face| face.is_italic() && !face.is_bold())
            })
            .expect("bundled Carlito Italic")
            .1
            .to_vec();
        let mut sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        sys.load_additional_fonts(&[
            FontFile {
                family: "SynthRoman".into(),
                data: Arc::from(arabic_regular.clone()),
            },
            FontFile {
                family: "SynthRoman".into(),
                data: Arc::from(carlito_italic.clone()),
            },
            // Default family ("Arial") with Regular Arabic and Italic Latin-only:
            FontFile {
                family: "Arial".into(),
                data: Arc::from(arabic_regular),
            },
            FontFile {
                family: "Arial".into(),
                data: Arc::from(carlito_italic),
            },
        ]);
        let regular_id = sys.resolve_font(Some("SynthRoman"), false, false).unwrap();
        let resolved_ar = sys
            .resolve_font_for_text(Some("SynthRoman"), false, true, "العربية")
            .unwrap();
        assert_eq!(
            resolved_ar, regular_id,
            "system mode must prefer same-family Regular face when Italic lacks Arabic"
        );
        // `family = None` (default "Arial") with Italic Arabic must pick upright "Arial".
        let arial_reg = sys.resolve_font(None, false, false).unwrap();
        let none_ar = sys
            .resolve_font_for_text(None, false, true, "العربية")
            .unwrap();
        assert_eq!(
            none_ar, arial_reg,
            "family = None must probe upright default family before font_covering"
        );

        // 3. Cross-platform test for `font_covering` `(true, true)` -> `(true, false)`
        //    Bold upright probe: "Arial Unicode MS" has BoldItalic (Caladea-BoldItalic,
        //    lacks U+0180), Bold (LiberationSerif-Bold, covers U+0180) and Regular
        //    (LiberationSerif-Regular, covers U+0180). Asking Noto Sans Arabic (which
        //    lacks U+0180 in all faces) with BoldItalic MUST reach `font_covering` and
        //    select the Bold upright face rather than dropping weight to Regular.
        let mut bi_sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        bi_sys.load_additional_fonts(&[
            FontFile {
                family: "Arial Unicode MS".into(),
                data: Arc::from(include_bytes!("../fonts/Caladea-BoldItalic.ttf").as_slice()),
            },
            FontFile {
                family: "Arial Unicode MS".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Bold.ttf").as_slice()),
            },
            FontFile {
                family: "Arial Unicode MS".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice()),
            },
        ]);
        let aums_bold = bi_sys
            .resolve_font(Some("Arial Unicode MS"), true, false)
            .unwrap();
        let aums_bold_db_id = bi_sys.fonts[bi_sys.index_of(aums_bold).unwrap()].db_id;
        let resolved_bi = bi_sys
            .resolve_font_for_text(Some("Noto Sans Arabic"), true, true, "\u{0180}")
            .unwrap();
        let resolved_bi_font = &bi_sys.fonts[bi_sys.index_of(resolved_bi).unwrap()];
        assert_eq!(
            resolved_bi_font.db_id, aums_bold_db_id,
            "font_covering for BoldItalic must try (true, false) Bold upright before Regular"
        );
        assert!(resolved_bi_font.bold && !resolved_bi_font.italic);
    }

    #[test]
    fn fx498_system_mode_prefers_unicode_symbol_face_over_cjk_for_ballot_box() {
        let bundled = bundled_font_data();

        // 1. Verify non-poisoning: caching bundled Caladea in `coverage_fallbacks`
        //    for `(false, false, false)` does NOT hijack a subsequent non-CJK lookup
        //    that a distinct SYSTEM_NON_CJK_COVERAGE_FAMILIES face covers.
        let lib_serif = bundled
            .iter()
            .find(|(name, bytes)| {
                name.contains("Liberation Serif")
                    && ttf_parser::Face::parse(bytes, 0)
                        .is_ok_and(|f| !f.is_bold() && !f.is_italic())
            })
            .expect("bundled Liberation Serif Regular")
            .1
            .to_vec();
        let mut poison_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        poison_sys.load_additional_fonts(&[FontFile {
            family: "Arial Unicode MS".into(),
            data: Arc::from(lib_serif),
        }]);
        let caladea_id = poison_sys
            .resolve_font(Some("Caladea"), false, false)
            .unwrap();
        let caladea_idx = poison_sys.index_of(caladea_id).unwrap();
        let aums_id = poison_sys
            .resolve_font(Some("Arial Unicode MS"), false, false)
            .unwrap();
        let aums_db_id = poison_sys.fonts[poison_sys.index_of(aums_id).unwrap()].db_id;
        let caladea_db_id = poison_sys.fonts[caladea_idx].db_id;
        assert_ne!(aums_db_id, caladea_db_id);
        poison_sys.remember_coverage_fallback(false, false, false, false, caladea_idx);
        let non_poisoned = poison_sys
            .resolve_font_for_text(Some("Noto Sans Arabic"), false, false, "Ω")
            .unwrap();
        let non_poisoned_db_id = poison_sys.fonts[poison_sys.index_of(non_poisoned).unwrap()].db_id;
        assert_eq!(
            non_poisoned_db_id, aums_db_id,
            "cached BROAD_COVERAGE fallback must not hijack SYSTEM_NON_CJK_COVERAGE_FAMILIES"
        );

        // 2. Cross-platform discriminating `!has_cjk` guard test: load a CJK-covering
        //    face under `"Arial Unicode MS"`. For CJK ideograph `'世'` (`U+4E16`),
        //    `font_covering` must bypass SYSTEM_NON_CJK_COVERAGE_FAMILIES and pick
        //    bundled CJK `"Noto Sans SC"` instead of `"Arial Unicode MS"`.
        let mut cjk_sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        cjk_sys.load_additional_fonts(&[FontFile {
            family: "Arial Unicode MS".into(),
            data: Arc::from(include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf").as_slice()),
        }]);
        let cjk_aums_id = cjk_sys
            .resolve_font(Some("Arial Unicode MS"), false, false)
            .unwrap();
        let cjk_aums_db_id = cjk_sys.fonts[cjk_sys.index_of(cjk_aums_id).unwrap()].db_id;
        let cjk_resolved = cjk_sys
            .resolve_font_for_text(Some("Carlito"), false, false, "世")
            .unwrap();
        let cjk_resolved_font = &cjk_sys.fonts[cjk_sys.index_of(cjk_resolved).unwrap()];
        assert_ne!(
            cjk_resolved_font.db_id, cjk_aums_db_id,
            "CJK ideograph must bypass SYSTEM_NON_CJK_COVERAGE_FAMILIES"
        );
        assert_eq!(
            cjk_resolved_font.family, "Noto Sans SC",
            "CJK ideograph must resolve to bundled CJK face"
        );

        // 3. On macOS with system-fonts enabled, verify live system mode keeps
        //    U+2610 (ballot box) off Apple SD Gothic Neo, keeps TNR Italic & BoldItalic
        //    Arabic off Noto Sans Arabic (preserving Bold weight on BoldItalic!), and
        //    keeps CJK ideographs off SYSTEM_NON_CJK_COVERAGE_FAMILIES.
        #[cfg(all(target_os = "macos", feature = "system-fonts"))]
        {
            let mut word_fm = FontManager::new_for_word();
            assert!(word_fm.system_fonts_loaded);
            let cjk_id = word_fm
                .resolve_font_for_text(Some("Calibri"), false, false, "中")
                .unwrap();
            let cjk_fam = word_fm.fonts[word_fm.index_of(cjk_id).unwrap()]
                .family
                .clone();
            assert_ne!(cjk_fam, "Calibri");
            assert!(
                !SYSTEM_NON_CJK_COVERAGE_FAMILIES.contains(&cjk_fam.as_str()),
                "CJK ideograph must not resolve into SYSTEM_NON_CJK_COVERAGE_FAMILIES, got {cjk_fam}"
            );
            let box_id = word_fm
                .resolve_font_for_text(Some("Calibri"), false, false, "\u{2610}")
                .unwrap();
            let box_fam = word_fm.fonts[word_fm.index_of(box_id).unwrap()]
                .family
                .clone();
            assert_ne!(
                box_fam, "Apple SD Gothic Neo",
                "U+2610 in Calibri must not pick Korean Apple SD Gothic Neo, got {box_fam}"
            );
            let ar_id = word_fm
                .resolve_font_for_text(Some("Times New Roman"), false, true, "العربية")
                .unwrap();
            let ar_fam = word_fm.fonts[word_fm.index_of(ar_id).unwrap()]
                .family
                .clone();
            assert_ne!(
                ar_fam, "Noto Sans Arabic",
                "Times New Roman Italic Arabic must use native system face, not Noto Sans Arabic, got {ar_fam}"
            );
            let ar_bi = word_fm
                .resolve_font_for_text(Some("Times New Roman"), true, true, "العربية")
                .unwrap();
            let ar_bi_font = &word_fm.fonts[word_fm.index_of(ar_bi).unwrap()];
            assert_ne!(ar_bi_font.family, "Noto Sans Arabic");
            assert!(
                ar_bi_font.bold,
                "Times New Roman BoldItalic Arabic must preserve bold weight"
            );
        }

        // 4. CJK classifier covers all CJK blocks while keeping symbols/Arabic non-CJK.
        assert!(!is_cjk_char('\u{2610}'));
        assert!(!is_cjk_char('ع'));
        assert!(is_cjk_char('中'));
        assert!(is_cjk_char('한'));
        assert!(is_cjk_char('あ'));
        assert!(is_cjk_char('\u{33A1}'));
        assert!(is_cjk_char('\u{FE30}'));
        assert!(is_cjk_char('\u{30000}'));

        // 5. Times New Roman precedes Arial, and Arial precedes Segoe UI Symbol,
        //    for glyphs they cover so standard Latin/symbol fallbacks do not jump
        //    into tall symbol metrics.
        let mut order_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        order_sys.load_additional_fonts(&[
            FontFile {
                family: "Times New Roman".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Arial".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Segoe UI Symbol".into(),
                data: Arc::from(include_bytes!("../fonts/Carlito-Regular.ttf").as_slice()),
            },
        ]);
        let tnr_id = order_sys
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        let tnr_db_id = order_sys.fonts[order_sys.index_of(tnr_id).unwrap()].db_id;
        let resolved_tnr = order_sys
            .resolve_font_for_text(Some("Noto Sans Arabic"), false, false, "Ω")
            .unwrap();
        let resolved_tnr_db_id = order_sys.fonts[order_sys.index_of(resolved_tnr).unwrap()].db_id;
        assert_eq!(
            resolved_tnr_db_id, tnr_db_id,
            "Times New Roman must precede Arial and Segoe UI Symbol for glyphs it covers"
        );
        let mut arial_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        arial_sys.load_additional_fonts(&[
            FontFile {
                family: "Arial".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Segoe UI Symbol".into(),
                data: Arc::from(include_bytes!("../fonts/Carlito-Regular.ttf").as_slice()),
            },
        ]);
        let arial_id = arial_sys.resolve_font(Some("Arial"), false, false).unwrap();
        let arial_db_id = arial_sys.fonts[arial_sys.index_of(arial_id).unwrap()].db_id;
        let resolved = arial_sys
            .resolve_font_for_text(Some("Noto Sans Arabic"), false, false, "Ω")
            .unwrap();
        let resolved_db_id = arial_sys.fonts[arial_sys.index_of(resolved).unwrap()].db_id;
        assert_eq!(
            resolved_db_id, arial_db_id,
            "Arial must precede Segoe UI Symbol for glyphs Arial covers"
        );
    }

    #[test]
    fn fx514_weight_style_suffix_postscript_maps_and_class_aware_system_fallback() {
        // 1. strip_weight_style_suffix parses compound, hyphenated and single suffixes,
        //    and safely declines empty bases and non-ASCII boundaries.
        assert_eq!(
            strip_weight_style_suffix("Arial Bold"),
            Some(("Arial", Some(fontdb::Weight::BOLD), None))
        );
        assert_eq!(
            strip_weight_style_suffix("Times New Roman Bold Italic"),
            Some((
                "Times New Roman",
                Some(fontdb::Weight::BOLD),
                Some(fontdb::Style::Italic)
            ))
        );
        assert_eq!(
            strip_weight_style_suffix("Helvetica-Bold"),
            Some(("Helvetica", Some(fontdb::Weight::BOLD), None))
        );
        assert_eq!(
            strip_weight_style_suffix("Calibri Semibold"),
            Some(("Calibri", Some(fontdb::Weight::SEMIBOLD), None))
        );
        assert_eq!(
            strip_weight_style_suffix("Helvetica Light"),
            Some(("Helvetica", Some(fontdb::Weight::LIGHT), None))
        );
        assert_eq!(
            strip_weight_style_suffix("Arial-Bold Italic"),
            Some((
                "Arial",
                Some(fontdb::Weight::BOLD),
                Some(fontdb::Style::Italic)
            ))
        );
        assert_eq!(
            strip_weight_style_suffix("Calibri ExtraBold Italic"),
            Some((
                "Calibri",
                Some(fontdb::Weight::EXTRA_BOLD),
                Some(fontdb::Style::Italic)
            ))
        );
        assert_eq!(
            strip_weight_style_suffix("Roboto-SemiBold"),
            Some(("Roboto", Some(fontdb::Weight::SEMIBOLD), None))
        );
        assert_eq!(strip_weight_style_suffix("Bold"), None);
        assert_eq!(strip_weight_style_suffix("ééééé"), None);

        // 2. Resolving "Arial Bold" / "Arial Bold CYR" with bold=false selects the bold face
        //    of Arial and marks LoadedFont.bold=true without downgrading explicit run flags,
        //    SemiBold does not trigger synthetic_bold, and exact "Calibri Light" wins directly.
        let mut fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let reg_bytes = Arc::from(include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice());
        let bold_bytes = Arc::from(include_bytes!("../fonts/LiberationSans-Bold.ttf").as_slice());
        let bold_italic_bytes =
            Arc::from(include_bytes!("../fonts/LiberationSans-BoldItalic.ttf").as_slice());
        let cal_bytes = Arc::from(include_bytes!("../fonts/Carlito-Regular.ttf").as_slice());
        fm.load_additional_fonts(&[
            FontFile {
                family: "Arial".into(),
                data: Arc::clone(&reg_bytes),
            },
            FontFile {
                family: "Arial".into(),
                data: Arc::clone(&bold_bytes),
            },
            FontFile {
                family: "Arial".into(),
                data: Arc::clone(&bold_italic_bytes),
            },
            FontFile {
                family: "Calibri Light".into(),
                data: Arc::clone(&cal_bytes),
            },
        ]);
        let arial_bold_direct = fm.resolve_font(Some("Arial"), true, false).unwrap();
        let arial_bold_suffix = fm.resolve_font(Some("Arial Bold"), false, false).unwrap();
        let arial_bold_cyr = fm
            .resolve_font(Some("Arial Bold CYR"), false, false)
            .unwrap();
        let direct_db_id = fm.fonts[fm.index_of(arial_bold_direct).unwrap()].db_id;
        let suffix_font = &fm.fonts[fm.index_of(arial_bold_suffix).unwrap()];
        let cyr_font = &fm.fonts[fm.index_of(arial_bold_cyr).unwrap()];
        assert_eq!(suffix_font.db_id, direct_db_id);
        assert_eq!(cyr_font.db_id, direct_db_id);
        assert!(
            suffix_font.bold,
            "Arial Bold must record effective bold=true on LoadedFont"
        );
        // Non-downgrading run flags: bold=true with "Arial Light" keeps Weight::BOLD
        // (exercising the eff_weight == Weight::NORMAL guard), and italic=true with
        // "Arial Bold" selects BoldItalic.
        let light_with_bold = fm.resolve_font(Some("Arial Light"), true, false).unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(light_with_bold).unwrap()].db_id,
            direct_db_id
        );
        let bold_with_italic = fm.resolve_font(Some("Arial Bold"), false, true).unwrap();
        let bi_direct = fm.resolve_font(Some("Arial"), true, true).unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(bold_with_italic).unwrap()].db_id,
            fm.fonts[fm.index_of(bi_direct).unwrap()].db_id
        );
        // SemiBold (600) on a non-bold face must not force synthetic_bold (only >= 700 does).
        let mut semi_fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        semi_fm.load_additional_fonts(&[FontFile {
            family: "CustomSemi".into(),
            data: Arc::clone(&cal_bytes),
        }]);
        let semibold_id = semi_fm
            .resolve_font(Some("CustomSemi SemiBold"), false, false)
            .unwrap();
        let semibold_font = &semi_fm.fonts[semi_fm.index_of(semibold_id).unwrap()];
        assert!(
            !semibold_font.synthetic_bold,
            "SemiBold (600) must not force synthetic_bold on a weight<700 face"
        );
        // resolve_font_for_text on an uncovered glyph propagates effective bold from
        // "Arial Bold" into font_covering, exact "Calibri Light" italic retries its own
        // upright face without stripping "Light", and suffixed "SampleFace Italic" retries
        // upright "SampleFace".
        let arabic_bytes = Arc::from(include_bytes!("../fonts/NotoSansArabic.ttf").as_slice());
        let mut cov_fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        cov_fm.load_additional_fonts(&[
            FontFile {
                family: "Arial".into(),
                data: Arc::clone(&arabic_bytes),
            },
            FontFile {
                family: "Times New Roman".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Times New Roman".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Bold.ttf").as_slice()),
            },
            FontFile {
                family: "Calibri Light".into(),
                data: Arc::clone(&arabic_bytes),
            },
            FontFile {
                family: "Calibri Light".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSans-Italic.ttf").as_slice()),
            },
            FontFile {
                family: "SampleFace".into(),
                data: Arc::clone(&arabic_bytes),
            },
            FontFile {
                family: "SampleFace".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSans-Italic.ttf").as_slice()),
            },
        ]);
        let tnr_bold = cov_fm
            .resolve_font(Some("Times New Roman"), true, false)
            .unwrap();
        let tnr_bold_db = cov_fm.fonts[cov_fm.index_of(tnr_bold).unwrap()].db_id;
        let bold_cov = cov_fm
            .resolve_font_for_text(Some("Arial Bold"), false, false, "Ω")
            .unwrap();
        assert_eq!(
            cov_fm.fonts[cov_fm.index_of(bold_cov).unwrap()].db_id,
            tnr_bold_db,
            "font_covering must preserve effective bold promoted from Arial Bold"
        );
        // Exact installed "Calibri Light" with italic=true retries its own upright face
        // (covering Arabic 'ع') rather than stripping "Light" and jumping to "Calibri".
        let cal_light_upright = cov_fm
            .resolve_font(Some("Calibri Light"), false, false)
            .unwrap();
        let cal_light_upright_db = cov_fm.fonts[cov_fm.index_of(cal_light_upright).unwrap()].db_id;
        let cal_light_cov = cov_fm
            .resolve_font_for_text(Some("Calibri Light"), false, true, "ع")
            .unwrap();
        assert_eq!(
            cov_fm.fonts[cov_fm.index_of(cal_light_cov).unwrap()].db_id,
            cal_light_upright_db,
            "exact Calibri Light italic must retry Calibri Light upright, not strip Light"
        );
        // When an exact installed weight-named family ("Calibri Light") lacks a glyph
        // ("Ω") on all of its own faces, it must NOT strip "Light" to "Calibri" (Carlito)
        // and drop bold=true; it must fall through to font_covering ("Times New Roman" Bold).
        let cal_light_omega = cov_fm
            .resolve_font_for_text(Some("Calibri Light"), true, false, "Ω")
            .unwrap();
        assert_eq!(
            cov_fm.fonts[cov_fm.index_of(cal_light_omega).unwrap()].db_id,
            tnr_bold_db,
            "exact Calibri Light missing Ω on bold run must fall through to Times New Roman Bold"
        );
        // Suffixed "SampleFace Italic" retries upright "SampleFace" for 'ع' both
        // when italic=false and when matching run italic=true is also set.
        let sample_upright = cov_fm
            .resolve_font(Some("SampleFace"), false, false)
            .unwrap();
        let sample_upright_db = cov_fm.fonts[cov_fm.index_of(sample_upright).unwrap()].db_id;
        for run_italic in [false, true] {
            let sample_cov = cov_fm
                .resolve_font_for_text(Some("SampleFace Italic"), false, run_italic, "ع")
                .unwrap();
            assert_eq!(
                cov_fm.fonts[cov_fm.index_of(sample_cov).unwrap()].db_id,
                sample_upright_db,
                "suffixed SampleFace Italic (run_italic={run_italic}) must retry upright SampleFace"
            );
        }

        let cal_light = fm
            .resolve_font(Some("Calibri Light"), false, false)
            .unwrap();
        let cal_light_font = &fm.fonts[fm.index_of(cal_light).unwrap()];
        assert_eq!(
            cal_light_font.data.as_ref(),
            cal_bytes.as_ref(),
            "exact installed Calibri Light must win directly before suffix stripping"
        );

        // 3. PostScript and modern sans/serif family mappings preserve existing entries.
        assert_eq!(
            map_font_name("ArialUnicodeMS"),
            &["Arial Unicode MS", "Arial", "Carlito", "Liberation Sans"]
        );
        assert_eq!(
            map_font_name("Arial Unicode MS"),
            &["Arial Unicode MS", "Arial", "Carlito", "Liberation Sans"]
        );
        assert_eq!(
            map_font_name("TimesNewRomanPSMT"),
            &["Times New Roman", "Liberation Serif", "Times"]
        );
        assert_eq!(
            map_font_name("Segoe UI"),
            &["Segoe UI", "Selawik", "Carlito", "Liberation Sans"]
        );
        assert_eq!(map_font_name("Roboto")[1], "Arial");
        assert_eq!(
            &map_font_name("Stencil Std")[..3],
            &["Stencil Std", "Impact", "Stencil"]
        );
        assert_eq!(map_font_name("Public Sans")[1], "Arial");
        assert_eq!(map_font_name("Ubuntu")[1], "Arial");
        assert_eq!(map_font_name("Lato")[1], "Aptos");
        assert!(map_font_name("Acme Unmapped Sans").is_empty());
        assert_eq!(map_font_name("FS Jack")[1], "Calibri");
        assert!(map_font_name("Minion Pro").contains(&"Times New Roman"));
        assert_eq!(map_font_name("Garamond Premr Pro")[0], "Garamond Premr Pro");
        assert_eq!(
            map_font_name("  Aptos Display "),
            &["Aptos Display", "Aptos", "Carlito", "Liberation Sans"]
        );

        // 4. Class-aware generic fallback avoids substring misclassification traps
        //    ("Unicode", "Monotype", "Century Gothic") and keeps Carlito-first sans metrics
        //    matching Mac Word's Calibri default while picking mono/serif for mono/serif names.
        assert_eq!(system_generic_fallbacks("Arial Unicode MS")[0], "Carlito");
        assert_eq!(
            system_generic_fallbacks("Lucida Sans Unicode")[0],
            "Carlito"
        );
        assert_eq!(system_generic_fallbacks("Monotype Corsiva")[0], "Carlito");
        assert_eq!(system_generic_fallbacks("Century Gothic")[0], "Carlito");
        assert_eq!(system_generic_fallbacks("FS Jack")[0], "Carlito");
        assert_eq!(
            system_generic_fallbacks("Custom Unknown Mono")[0],
            "Courier New"
        );
        assert_eq!(
            system_generic_fallbacks("Custom Unknown Serif")[0],
            "Times New Roman"
        );
        let mut sys_fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        sys_fm.load_additional_fonts(&[
            FontFile {
                family: "Arial".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Times New Roman".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationSerif-Regular.ttf").as_slice()),
            },
            FontFile {
                family: "Courier New".into(),
                data: Arc::from(include_bytes!("../fonts/LiberationMono-Regular.ttf").as_slice()),
            },
        ]);
        let mono_id = sys_fm
            .resolve_font(Some("Custom Unknown Mono"), false, false)
            .unwrap();
        assert_eq!(
            sys_fm.fonts[sys_fm.index_of(mono_id).unwrap()].family,
            "Liberation Mono"
        );
        let serif_id = sys_fm
            .resolve_font(Some("Custom Unknown Serif"), false, false)
            .unwrap();
        assert_eq!(
            sys_fm.fonts[sys_fm.index_of(serif_id).unwrap()].family,
            "Liberation Serif"
        );
        let sans_id = sys_fm
            .resolve_font(Some("Custom Unknown Sans"), false, false)
            .unwrap();
        assert_eq!(
            sys_fm.fonts[sys_fm.index_of(sans_id).unwrap()].family,
            "Carlito"
        );
        let fs_jack_id = sys_fm.resolve_font(Some("FS Jack"), false, false).unwrap();
        assert_eq!(
            sys_fm.fonts[sys_fm.index_of(fs_jack_id).unwrap()].family,
            "Carlito"
        );

        let mut det_fm = FontManager::new_deterministic().unwrap();
        det_fm.load_additional_fonts(&[FontFile {
            family: "Arial".into(),
            data: Arc::from(include_bytes!("../fonts/LiberationSans-Regular.ttf").as_slice()),
        }]);
        let det_sans = det_fm
            .resolve_font(Some("Custom Unknown Sans"), false, false)
            .unwrap();
        assert_eq!(
            det_fm.fonts[det_fm.index_of(det_sans).unwrap()].family,
            "Carlito"
        );
    }

    #[test]
    fn fx506_ascii_coverage_and_direct_font_index_match_face_cmap() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let idx = fm.index_of(id).unwrap();
        assert_eq!(fm.get_font(id).unwrap().id, id);
        let font = &fm.fonts[idx];
        let face = ttf_parser::Face::parse(&font.data, font.face_index).unwrap();
        for byte in 0u8..128 {
            let ch = byte as char;
            assert_eq!(
                fm.covers(idx, ch),
                face.glyph_index(ch).is_some(),
                "ASCII coverage mismatch for byte {byte}"
            );
        }
        assert!(fm.uncovered(idx, "Hello, World! 12345").is_empty());
    }

    #[test]
    fn fx519_ignorable_coverage_per_glyph_split_and_cjk_kai_jhenghei_mapping() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let primary = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let idx = fm.index_of(primary).unwrap();

        // Leading U+FEFF BOM and zero-width format scalars must not trigger fallback.
        let with_bom = "\u{FEFF}Hello\u{200B}World\u{2060}";
        assert!(fm.uncovered(idx, with_bom).is_empty());
        assert_eq!(
            fm.resolve_font_for_text(Some("Carlito"), false, false, with_bom)
                .unwrap(),
            primary
        );

        // Mixed Latin + CJK text keeps Latin on primary and switches only the
        // uncovered CJK span to the covering fallback face.
        let mixed = "Hello 中 World";
        let base_id = fm
            .resolve_font_for_run_base(Some("Carlito"), false, false, mixed)
            .unwrap();
        assert_eq!(base_id, primary);
        let spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, mixed)
            .unwrap();
        assert_eq!(spans.len(), 3, "expected 3 split spans, got {spans:?}");
        assert_eq!(spans[0].0, primary);
        assert_eq!(&mixed[spans[0].1.clone()], "Hello ");
        assert_ne!(spans[1].0, primary);
        assert_eq!(&mixed[spans[1].1.clone()], "中");
        assert_eq!(spans[2].0, primary);
        assert_eq!(&mixed[spans[2].1.clone()], " World");

        // Leading covered space before an uncovered glyph stays on primary.
        let leading_space = " 中";
        let lead_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, leading_space)
            .unwrap();
        assert_eq!(lead_spans.len(), 2, "expected 2 spans, got {lead_spans:?}");
        assert_eq!(lead_spans[0].0, primary);
        assert_eq!(&leading_space[lead_spans[0].1.clone()], " ");
        assert_ne!(lead_spans[1].0, primary);
        assert_eq!(&leading_space[lead_spans[1].1.clone()], "中");

        // Leading format scalar (U+FEFF) before uncovered CJK stays on the
        // single fallback span rather than splitting onto primary.
        let bom_cjk = "\u{FEFF}中文";
        let bom_cjk_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, bom_cjk)
            .unwrap();
        assert_eq!(
            bom_cjk_spans.len(),
            1,
            "BOM + uncovered CJK must stay one fallback span, got {bom_cjk_spans:?}"
        );
        assert_ne!(bom_cjk_spans[0].0, primary);

        // ZWJ after an uncovered Arabic letter stays attached to the uncovered
        // Arabic span rather than detaching into the following Latin span.
        let arabic_zwj = "ب\u{200D}A";
        let zwj_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, arabic_zwj)
            .unwrap();
        assert_eq!(zwj_spans.len(), 2, "expected 2 spans, got {zwj_spans:?}");
        assert_ne!(zwj_spans[0].0, primary);
        assert_eq!(&arabic_zwj[zwj_spans[0].1.clone()], "ب\u{200D}");
        assert_eq!(zwj_spans[1].0, primary);
        assert_eq!(&arabic_zwj[zwj_spans[1].1.clone()], "A");

        // font_for_multilingual_span ignores U+FEFF/U+200F when selecting a
        // covering fallback face for an uncovered span.
        let ml_fid = fm.font_for_multilingual_span(primary, "\u{FEFF}中", false, false);
        assert_ne!(ml_fid, primary);
        assert_eq!(
            ml_fid,
            fm.font_for_multilingual_span(primary, "中", false, false)
        );

        // Purely uncovered CJK text stays one span and resolves via fallback.
        let pure_cjk = "中文";
        let cjk_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, pure_cjk)
            .unwrap();
        assert_eq!(cjk_spans.len(), 1);
        assert_ne!(cjk_spans[0].0, primary);
        assert_eq!(
            fm.resolve_font_for_run_base(Some("Carlito"), false, false, pure_cjk)
                .unwrap(),
            cjk_spans[0].0
        );

        // Kai and JhengHei mappings resolve to CJK candidates rather than empty.
        assert!(map_font_name("Kaiti TC").contains(&"KaiTi"));
        assert!(!map_font_name("Kaiti TC").contains(&"Songti TC"));
        assert!(map_font_name("楷體-繁").contains(&"Kaiti TC"));
        assert!(map_font_name("Weibei SC").contains(&"KaiTi"));
        assert!(map_font_name("Microsoft JhengHei").contains(&"PingFang TC"));
    }

    #[test]
    fn fx520_split_run_by_font_coverage_keeps_substituted_and_pure_rtl_runs_intact() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let carlito = fm.resolve_font(Some("Carlito"), false, false).unwrap();

        // Missing family ("B Titr") and explicit Latin face ("Carlito") both
        // keep a pure Persian run with ASCII spaces/parentheses unified when
        // the covering fallback covers the whole run.
        let persian = "امامت (عید قربان تا عید غدیر) در کلام";
        let missing_spans = fm
            .split_run_by_font_coverage(Some("B Titr"), false, false, persian)
            .unwrap();
        assert_eq!(
            missing_spans.len(),
            1,
            "missing-family RTL run must stay unified, got {missing_spans:?}"
        );
        assert_ne!(missing_spans[0].0, carlito);

        let explicit_rtl_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, persian)
            .unwrap();
        assert_eq!(
            explicit_rtl_spans.len(),
            1,
            "pure RTL run with neutral punctuation on Latin primary must stay unified, got {explicit_rtl_spans:?}"
        );
        assert_ne!(explicit_rtl_spans[0].0, carlito);

        // Mapped/substituted family ("Calibri" -> Carlito, `own_face == false`)
        // must still split mixed Latin + uncovered CJK runs so Latin stays on
        // the mapped primary rather than falling into CJK fallback.
        let calibri = fm.resolve_font(Some("Calibri"), false, false).unwrap();
        let mixed_calibri = "Hello 中 World";
        let calibri_spans = fm
            .split_run_by_font_coverage(Some("Calibri"), false, false, mixed_calibri)
            .unwrap();
        assert_eq!(
            calibri_spans.len(),
            3,
            "mapped family must still split mixed Latin + CJK, got {calibri_spans:?}"
        );
        assert_eq!(calibri_spans[0].0, calibri);
        assert_ne!(calibri_spans[1].0, calibri);
        assert_eq!(calibri_spans[2].0, calibri);

        // U+FEFF (BOM) must not be treated as RTL script.
        assert!(!is_rtl_script_char('\u{FEFF}'));
        let bom_digits = "\u{FEFF}123 中";
        let bom_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, bom_digits)
            .unwrap();
        assert_eq!(
            bom_spans.len(),
            2,
            "BOM-prefixed digits + CJK must still split, got {bom_spans:?}"
        );
        assert_eq!(bom_spans[0].0, carlito);
        assert_ne!(bom_spans[1].0, carlito);

        // Mixed Latin + RTL text with a genuine covered Latin letter still
        // keeps the Latin letter on primary and the Arabic span on fallback.
        let mixed_rtl = "A ب\u{200D}ت";
        let mixed_spans = fm
            .split_run_by_font_coverage(Some("Carlito"), false, false, mixed_rtl)
            .unwrap();
        assert_eq!(
            mixed_spans.len(),
            2,
            "expected 2 spans, got {mixed_spans:?}"
        );
        assert_eq!(mixed_spans[0].0, carlito);
        assert_ne!(mixed_spans[1].0, carlito);
    }

    #[cfg(all(target_os = "macos", feature = "system-fonts"))]
    #[test]
    fn fx520_word_times_aliases_resolve_to_times_new_roman() {
        let mut db = fontdb::Database::new();
        // Seed 4 synthetic Times faces (more removed than added) and 2
        // synthetic Times New Roman faces (Regular + Bold) so compaction and
        // weight/style preservation are both verified without host fonts.
        let bundled = bundled_font_database();
        let sample = bundled
            .faces()
            .next()
            .expect("bundled database has at least one face")
            .clone();
        for (weight, style, ps) in [
            (
                fontdb::Weight::NORMAL,
                fontdb::Style::Normal,
                "MacTimes-Roman",
            ),
            (fontdb::Weight::BOLD, fontdb::Style::Normal, "MacTimes-Bold"),
            (
                fontdb::Weight::NORMAL,
                fontdb::Style::Italic,
                "MacTimes-Italic",
            ),
            (
                fontdb::Weight::BOLD,
                fontdb::Style::Italic,
                "MacTimes-BoldItalic",
            ),
        ] {
            let mut face = sample.clone();
            face.families = vec![(
                "Times".to_owned(),
                ttf_parser::Language::English_UnitedStates,
            )];
            face.weight = weight;
            face.style = style;
            face.post_script_name = ps.to_owned();
            db.push_face_info(face);
        }
        for (weight, style, ps) in [
            (
                fontdb::Weight::NORMAL,
                fontdb::Style::Normal,
                "WordTimesNewRoman-Regular",
            ),
            (
                fontdb::Weight::BOLD,
                fontdb::Style::Normal,
                "WordTimesNewRoman-Bold",
            ),
        ] {
            let mut face = sample.clone();
            face.families = vec![(
                "Times New Roman".to_owned(),
                ttf_parser::Language::English_UnitedStates,
            )];
            face.weight = weight;
            face.style = style;
            face.post_script_name = ps.to_owned();
            db.push_face_info(face);
        }

        add_word_times_family_aliases(&mut db);
        let count_after_first = db.faces().count();
        add_word_times_family_aliases(&mut db);
        assert_eq!(
            db.faces().count(),
            count_after_first,
            "add_word_times_family_aliases must be idempotent"
        );
        // Appending after compaction must land strictly at the tail (`skip(before)`).
        let before_tail = db.faces().count();
        let mut tail_face = sample;
        tail_face.families = vec![(
            "TailCheck".to_owned(),
            ttf_parser::Language::English_UnitedStates,
        )];
        tail_face.post_script_name = "TailCheck-Regular".to_owned();
        db.push_face_info(tail_face);
        let tail: Vec<_> = db.faces().skip(before_tail).collect();
        assert_eq!(tail.len(), 1);
        assert_eq!(tail[0].post_script_name, "TailCheck-Regular");

        for (weight, expected_ps) in [
            (fontdb::Weight::NORMAL, "WordTimesNewRoman-Regular"),
            (fontdb::Weight::BOLD, "WordTimesNewRoman-Bold"),
        ] {
            let query = fontdb::Query {
                families: &[fontdb::Family::Name("Times")],
                weight,
                style: fontdb::Style::Normal,
                stretch: fontdb::Stretch::Normal,
            };
            let resolved_id = db.query(&query).expect("Times query must resolve");
            let resolved = db.face(resolved_id).expect("resolved face exists");
            assert_eq!(resolved.post_script_name, expected_ps);
        }
    }

    #[test]
    fn fx523_roboto_skips_times_new_roman_alt_name_for_arial() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let lib_serif = fm
            .resolve_font(Some("Liberation Serif"), false, false)
            .unwrap();
        let serif_bytes: Arc<[u8]> = Arc::from(fm.font_data(lib_serif).unwrap().data.to_vec());
        fm.load_embedded_fonts(&[(vec!["Times New Roman".to_owned()], serif_bytes)])
            .unwrap();

        let roboto_plain = fm.resolve_font(Some("Roboto"), false, false).unwrap();
        let tnr = fm
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        assert_ne!(
            fm.fonts[roboto_plain.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );

        fm.set_document_font_alternates(&[
            ("Roboto".to_owned(), "Times New Roman".to_owned()),
            ("FX523ControlFont".to_owned(), "Times New Roman".to_owned()),
        ]);

        let roboto_with_tnr_alt = fm.resolve_font(Some("Roboto"), false, false).unwrap();
        assert_eq!(
            fm.fonts[roboto_with_tnr_alt.0 as usize].db_id, fm.fonts[roboto_plain.0 as usize].db_id,
            "Roboto with Times New Roman altName must fall back to sans-serif mapping, not serif"
        );
        assert_ne!(
            fm.fonts[roboto_with_tnr_alt.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );

        // Unrelated missing family with Times New Roman altName must still honor the altName.
        let control_with_alt = fm
            .resolve_font(Some("FX523ControlFont"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[control_with_alt.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );
    }

    #[test]
    fn fx524_poppins_and_segoe_ui_alt_name_fallback() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let lib_serif = fm
            .resolve_font(Some("Liberation Serif"), false, false)
            .unwrap();
        let lib_sans = fm
            .resolve_font(Some("Liberation Sans"), false, false)
            .unwrap();
        let serif_bytes: Arc<[u8]> = Arc::from(fm.font_data(lib_serif).unwrap().data.to_vec());
        let sans_bytes: Arc<[u8]> = Arc::from(fm.font_data(lib_sans).unwrap().data.to_vec());
        fm.load_embedded_fonts(&[
            (vec!["Times New Roman".to_owned()], serif_bytes),
            (vec!["Avenir Next".to_owned()], sans_bytes),
        ])
        .unwrap();

        let avenir_next = fm.resolve_font(Some("Avenir Next"), false, false).unwrap();
        let poppins = fm.resolve_font(Some("Poppins"), false, false).unwrap();
        assert_eq!(
            fm.fonts[poppins.0 as usize].db_id, fm.fonts[avenir_next.0 as usize].db_id,
            "Poppins must map to Avenir Next ahead of Carlito when available"
        );

        let selawik_regular = fm.resolve_font(Some("Selawik"), false, false).unwrap();
        let selawik_bold = fm.resolve_font(Some("Selawik"), true, false).unwrap();
        let tnr = fm
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        assert_ne!(
            fm.fonts[selawik_regular.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );
        fm.set_document_font_alternates(&[
            ("Segoe UI".to_owned(), "Times New Roman".to_owned()),
            ("Segoe UI Light".to_owned(), "Times New Roman".to_owned()),
            (
                "Segoe UI Semilight".to_owned(),
                "Times New Roman".to_owned(),
            ),
            ("Segoe UI Semibold".to_owned(), "Times New Roman".to_owned()),
            ("Segoe UI Black".to_owned(), "Times New Roman".to_owned()),
            ("FX524ControlFont".to_owned(), "Times New Roman".to_owned()),
        ]);
        for variant in [
            "Segoe UI",
            " Segoe UI ",
            "Segoe UI Light",
            "Segoe UI Semilight",
        ] {
            let resolved = fm.resolve_font(Some(variant), false, false).unwrap();
            assert_eq!(
                fm.fonts[resolved.0 as usize].db_id, fm.fonts[selawik_regular.0 as usize].db_id,
                "{variant} must skip Times New Roman altName and resolve to Selawik Regular"
            );
        }
        for bold_variant in ["Segoe UI Semibold", "Segoe UI Black"] {
            let resolved = fm.resolve_font(Some(bold_variant), false, false).unwrap();
            assert_eq!(
                fm.fonts[resolved.0 as usize].db_id, fm.fonts[selawik_bold.0 as usize].db_id,
                "{bold_variant} must skip Times New Roman altName and resolve to Selawik Bold"
            );
        }
        let control = fm
            .resolve_font(Some("FX524ControlFont"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[control.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );
    }

    #[test]
    fn fx527_css_font_family_list_and_fs_jack_skip_serif_fallback() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let carlito = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let caladea = fm.resolve_font(Some("Caladea"), false, false).unwrap();
        let tnr = fm
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        assert_ne!(
            fm.fonts[carlito.0 as usize].db_id,
            fm.fonts[caladea.0 as usize].db_id
        );

        // 1. CSS comma-separated list resolves first concrete mapped/installed family
        // ("Calibri" -> Carlito in deterministic mode) rather than falling back to serif.
        let css_calibri = fm
            .resolve_font(Some("\"Calibri\", Arial, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[css_calibri.0 as usize].db_id, fm.fonts[carlito.0 as usize].db_id,
            "CSS Calibri list must resolve to Carlito"
        );

        // 2. CSS list where first concrete family is unknown resolves second concrete family.
        let css_second = fm
            .resolve_font(Some("'UnknownCssFace', 'Cambria', serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[css_second.0 as usize].db_id, fm.fonts[caladea.0 as usize].db_id,
            "CSS list must advance past unknown first family to Cambria -> Caladea"
        );

        // 3. CSS list with only unknown concrete family + generic sans-serif or
        //    monospace uses the matching generic fallback.
        let css_generic_sans = fm
            .resolve_font(Some("\"NoSuchFont\", sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[css_generic_sans.0 as usize].db_id, fm.fonts[carlito.0 as usize].db_id,
            "CSS sans-serif generic must resolve to sans fallback"
        );
        let mono = fm
            .resolve_font(Some("Liberation Mono"), false, false)
            .unwrap();
        let css_generic_mono = fm
            .resolve_font(Some("\"NoSuchCodeFont\", monospace"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[css_generic_mono.0 as usize].db_id, fm.fonts[mono.0 as usize].db_id,
            "CSS monospace generic must resolve to monospace fallback"
        );

        // 4. Quote-aware comma splitting, no weight leak from trailing fallback,
        //    and weight-stripped mapped CSS candidates.
        let (parsed_candidates, parsed_generic) =
            parse_css_font_family_list("\"Foo, Bar\", 'Calibri', sans-serif");
        assert_eq!(parsed_candidates, vec!["Foo, Bar", "Calibri"]);
        assert_eq!(parsed_generic, Some("sans-serif"));

        let no_weight_leak = fm
            .resolve_font(Some("\"Calibri\", Arial Bold"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[no_weight_leak.0 as usize].db_id, fm.fonts[carlito.0 as usize].db_id,
            "trailing fallback Bold suffix must not leak onto primary Calibri"
        );
        assert!(
            !fm.fonts[no_weight_leak.0 as usize].bold,
            "primary Calibri must remain regular weight when only trailing fallback has Bold"
        );

        let carlito_bold = fm.resolve_font(Some("Carlito"), true, false).unwrap();
        let css_mapped_bold = fm
            .resolve_font(Some("\"Calibri Bold\", Arial, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[css_mapped_bold.0 as usize].db_id, fm.fonts[carlito_bold.0 as usize].db_id,
            "weight-stripped CSS Calibri Bold must map to Carlito Bold"
        );
        assert!(
            fm.fonts[css_mapped_bold.0 as usize].bold
                && fm.fonts[css_mapped_bold.0 as usize].suffix_stripped,
            "CSS weight-stripped candidate must record bold and suffix_stripped"
        );

        // 5. FS Jack skips placeholder Times New Roman altName and resolves to Calibri/Carlito.
        fm.set_document_font_alternates(&[("FS Jack".to_owned(), "Times New Roman".to_owned())]);
        let fs_jack = fm.resolve_font(Some("FS Jack"), false, false).unwrap();
        assert_eq!(
            fm.fonts[fs_jack.0 as usize].db_id, fm.fonts[carlito.0 as usize].db_id,
            "FS Jack must skip placeholder Times New Roman altName and resolve to Calibri/Carlito"
        );
        assert_ne!(
            fm.fonts[fs_jack.0 as usize].db_id,
            fm.fonts[tnr.0 as usize].db_id
        );
    }

    #[test]
    fn fx537_apple_aat_morx_and_mort_faces_use_hhea_line_metrics() {
        // Insert a minimal table record into a valid SFNT buffer while keeping
        // table tags sorted so ttf_parser::Face::raw_face().table() finds it.
        fn with_extra_sfnt_table(base: &[u8], tag: [u8; 4], payload: &[u8]) -> Vec<u8> {
            let num_tables = u16::from_be_bytes([base[4], base[5]]) as usize;
            let mut records: Vec<([u8; 4], Vec<u8>)> = (0..num_tables)
                .map(|i| {
                    let rec = 12 + i * 16;
                    let t = [base[rec], base[rec + 1], base[rec + 2], base[rec + 3]];
                    let off =
                        u32::from_be_bytes(base[rec + 8..rec + 12].try_into().unwrap()) as usize;
                    let len =
                        u32::from_be_bytes(base[rec + 12..rec + 16].try_into().unwrap()) as usize;
                    (t, base[off..off + len].to_vec())
                })
                .collect();
            records.push((tag, payload.to_vec()));
            records.sort_by_key(|(t, _)| *t);

            let new_count = records.len() as u16;
            let mut out = Vec::new();
            out.extend_from_slice(&base[0..4]);
            out.extend_from_slice(&new_count.to_be_bytes());
            out.extend_from_slice(&[0u8; 6]);
            let dir_end = 12 + records.len() * 16;
            out.resize(dir_end, 0);

            for (i, (t, data)) in records.iter().enumerate() {
                while out.len() % 4 != 0 {
                    out.push(0);
                }
                let off = out.len() as u32;
                let len = data.len() as u32;
                out.extend_from_slice(data);
                let rec = 12 + i * 16;
                out[rec..rec + 4].copy_from_slice(t);
                out[rec + 8..rec + 12].copy_from_slice(&off.to_be_bytes());
                out[rec + 12..rec + 16].copy_from_slice(&len.to_be_bytes());
            }
            out
        }

        // Control: non-AAT face without USE_TYPO_METRICS keeps OS/2 Windows metrics.
        let base = synthetic_word_metric_font(0, false);
        let base_face = ttf_parser::Face::parse(&base, 0).unwrap();
        let hhea = base_face.tables().hhea;
        assert!(hhea.ascender > 0 && hhea.descender <= 0);
        let base_units = WordLineUnits::of(&base_face).unwrap();
        assert_eq!((base_units.ascent, base_units.descent), (2300, 900));

        // Negative control (Helvetica.ttc pattern): AAT face whose hhea diverges
        // from OS/2 sTypo keeps OS/2 Windows metrics.
        let divergent_aat = with_extra_sfnt_table(&base, *b"morx", &[0u8; 8]);
        let divergent_face = ttf_parser::Face::parse(&divergent_aat, 0).unwrap();
        let divergent_units = WordLineUnits::of(&divergent_face).unwrap();
        assert_eq!(
            (divergent_units.ascent, divergent_units.descent),
            (2300, 900),
            "AAT face with hhea != OS/2 sTypo must stay on OS/2 Windows metrics"
        );

        // Build matching base where OS/2 sTypo ascender/descender match hhea
        // (Palatino.ttc / Baskerville.ttc / Times.ttc pattern).
        let mut aligned_base = base.clone();
        let os2_rec = word_metric_table_record(&aligned_base, b"OS/2");
        let os2_off =
            u32::from_be_bytes(aligned_base[os2_rec + 8..os2_rec + 12].try_into().unwrap())
                as usize;
        aligned_base[os2_off + 68..os2_off + 70].copy_from_slice(&hhea.ascender.to_be_bytes());
        aligned_base[os2_off + 70..os2_off + 72].copy_from_slice(&hhea.descender.to_be_bytes());

        // AAT faces carrying `morx` or `mort` with hhea == sTypo switch to `hhea` metrics.
        for tag in [*b"morx", *b"mort"] {
            let aat = with_extra_sfnt_table(&aligned_base, tag, &[0u8; 8]);
            let aat_face = ttf_parser::Face::parse(&aat, 0).unwrap();
            let aat_units = WordLineUnits::of(&aat_face).unwrap();
            assert_eq!(
                (aat_units.ascent, aat_units.descent, aat_units.leading),
                (
                    i32::from(hhea.ascender),
                    -i32::from(hhea.descender),
                    i32::from(hhea.line_gap).max(0)
                ),
                "AAT face with {:?} and hhea == sTypo must use hhea vertical metrics",
                std::str::from_utf8(&tag)
            );
            assert!(!aat_units.cjk);
            assert!(aat_units.own_split.is_none());
        }

        // Invalid hhea metrics (ascender <= 0 or descender > 0) fall back to OS/2 Windows.
        for (asc, desc) in [(0_i16, -200_i16), (1200_i16, 10_i16)] {
            let mut bad = with_extra_sfnt_table(&aligned_base, *b"morx", &[0u8; 8]);
            let rec = word_metric_table_record(&bad, b"hhea");
            let off = u32::from_be_bytes(bad[rec + 8..rec + 12].try_into().unwrap()) as usize;
            bad[off + 4..off + 6].copy_from_slice(&asc.to_be_bytes());
            bad[off + 6..off + 8].copy_from_slice(&desc.to_be_bytes());
            let orec = word_metric_table_record(&bad, b"OS/2");
            let ooff = u32::from_be_bytes(bad[orec + 8..orec + 12].try_into().unwrap()) as usize;
            bad[ooff + 68..ooff + 70].copy_from_slice(&asc.to_be_bytes());
            bad[ooff + 70..ooff + 72].copy_from_slice(&desc.to_be_bytes());
            let bad_face = ttf_parser::Face::parse(&bad, 0).unwrap();
            let bad_units = WordLineUnits::of(&bad_face).unwrap();
            assert_eq!(
                (bad_units.ascent, bad_units.descent),
                (2300, 900),
                "invalid hhea ({asc}, {desc}) on AAT face must fall back to OS/2 Windows"
            );
        }

        // USE_TYPO_METRICS still takes precedence over AAT hhea.
        let typo_base = synthetic_word_metric_font(0, true);
        let typo_aat = with_extra_sfnt_table(&typo_base, *b"morx", &[0u8; 8]);
        let typo_face = ttf_parser::Face::parse(&typo_aat, 0).unwrap();
        let typo_units = WordLineUnits::of(&typo_face).unwrap();
        assert_eq!(
            (typo_units.ascent, typo_units.descent, typo_units.leading),
            (1000, 200, 300)
        );

        // CJK codepage (CP932, bit 17) takes precedence over Apple AAT (keeps cjk=true, leading=0).
        let cjk_base = synthetic_word_metric_font(1 << 17, false);
        let cjk_aat = with_extra_sfnt_table(&cjk_base, *b"morx", &[0u8; 8]);
        let cjk_face = ttf_parser::Face::parse(&cjk_aat, 0).unwrap();
        let cjk_units = WordLineUnits::of(&cjk_face).unwrap();
        assert!(
            cjk_units.cjk,
            "CJK codepage must take precedence over Apple AAT"
        );
        assert_eq!(cjk_units.leading, 0);

        // Negative hhea.line_gap on an aligned AAT face clamps to 0.
        let mut neg_gap = with_extra_sfnt_table(&aligned_base, *b"morx", &[0u8; 8]);
        let rec = word_metric_table_record(&neg_gap, b"hhea");
        let off = u32::from_be_bytes(neg_gap[rec + 8..rec + 12].try_into().unwrap()) as usize;
        neg_gap[off + 8..off + 10].copy_from_slice(&(-120_i16).to_be_bytes());
        let neg_face = ttf_parser::Face::parse(&neg_gap, 0).unwrap();
        let neg_units = WordLineUnits::of(&neg_face).unwrap();
        assert_eq!(
            (neg_units.ascent, neg_units.descent, neg_units.leading),
            (i32::from(hhea.ascender), -i32::from(hhea.descender), 0)
        );
    }

    #[test]
    fn fx573_os2_v3_use_typo_metrics_uses_typographic_metrics() {
        // Model Cambria Math (Cambria.ttc[1]): OS/2 version 3 with fsSelection
        // bit 7 (0x0080, USE_TYPO_METRICS) set alongside oversized math-operator
        // usWinAscent/usWinDescent.
        let mut v3_typo = synthetic_word_metric_font(0, true);
        let orec = word_metric_table_record(&v3_typo, b"OS/2");
        let ooff = u32::from_be_bytes(v3_typo[orec + 8..orec + 12].try_into().unwrap()) as usize;
        // Downgrade OS/2 version from 4 to 3 while keeping fsSelection bit 7 set.
        v3_typo[ooff..ooff + 2].copy_from_slice(&3_u16.to_be_bytes());
        let v3_face = ttf_parser::Face::parse(&v3_typo, 0).unwrap();
        assert!(
            !v3_face.tables().os2.unwrap().use_typographic_metrics(),
            "ttf-parser rejects USE_TYPO_METRICS on OS/2 version 3"
        );
        let units = WordLineUnits::of(&v3_face).unwrap();
        assert_eq!(
            (units.ascent, units.descent, units.leading),
            (1000, 200, 300),
            "OS/2 v3 with fsSelection bit 7 set must use typographic metrics"
        );

        // Negative control: OS/2 version 3 with bit 7 clear still uses usWinAscent/usWinDescent.
        let mut v3_win = synthetic_word_metric_font(0, false);
        let wrec = word_metric_table_record(&v3_win, b"OS/2");
        let woff = u32::from_be_bytes(v3_win[wrec + 8..wrec + 12].try_into().unwrap()) as usize;
        v3_win[woff..woff + 2].copy_from_slice(&3_u16.to_be_bytes());
        let wface = ttf_parser::Face::parse(&v3_win, 0).unwrap();
        let wunits = WordLineUnits::of(&wface).unwrap();
        assert_eq!(
            (wunits.ascent, wunits.descent),
            (2300, 900),
            "OS/2 v3 with bit 7 clear must keep Windows metrics"
        );

        // Negative controls for validity guard: OS/2 v3 with bit 7 set but invalid
        // typographic ascender (<= 0) or descender (> 0) must fall back to Windows metrics.
        for (asc, desc) in [(0_i16, -200_i16), (-50_i16, -200_i16), (1000_i16, 50_i16)] {
            let mut bad = v3_typo.clone();
            let brec = word_metric_table_record(&bad, b"OS/2");
            let boff = u32::from_be_bytes(bad[brec + 8..brec + 12].try_into().unwrap()) as usize;
            bad[boff + 68..boff + 70].copy_from_slice(&asc.to_be_bytes());
            bad[boff + 70..boff + 72].copy_from_slice(&desc.to_be_bytes());
            let bface = ttf_parser::Face::parse(&bad, 0).unwrap();
            let bunits = WordLineUnits::of(&bface).unwrap();
            assert_eq!(
                (bunits.ascent, bunits.descent),
                (2300, 900),
                "invalid OS/2 v3 typographic metrics ({asc}, {desc}) must fall back to Windows"
            );
        }
    }

    #[test]
    fn fx576_mac_office_dfont_hhea_lt_win_respects_placeholder_and_mode_guards() {
        let build_font = |upm: u16, hhea: [i16; 3], win: [u16; 2], use_typo: bool| -> Vec<u8> {
            let mut bytes = synthetic_word_metric_font(0, use_typo);
            let head_rec = word_metric_table_record(&bytes, b"head");
            let head_off =
                u32::from_be_bytes(bytes[head_rec + 8..head_rec + 12].try_into().unwrap()) as usize;
            bytes[head_off + 18..head_off + 20].copy_from_slice(&upm.to_be_bytes());

            let hhea_rec = word_metric_table_record(&bytes, b"hhea");
            let hhea_off =
                u32::from_be_bytes(bytes[hhea_rec + 8..hhea_rec + 12].try_into().unwrap()) as usize;
            bytes[hhea_off + 4..hhea_off + 6].copy_from_slice(&hhea[0].to_be_bytes());
            bytes[hhea_off + 6..hhea_off + 8].copy_from_slice(&hhea[1].to_be_bytes());
            bytes[hhea_off + 8..hhea_off + 10].copy_from_slice(&hhea[2].to_be_bytes());

            let os2_rec = word_metric_table_record(&bytes, b"OS/2");
            let os2_off =
                u32::from_be_bytes(bytes[os2_rec + 8..os2_rec + 12].try_into().unwrap()) as usize;
            bytes[os2_off + 74..os2_off + 76].copy_from_slice(&win[0].to_be_bytes());
            bytes[os2_off + 76..os2_off + 78].copy_from_slice(&win[1].to_be_bytes());
            bytes
        };

        // Positive macOS Office DFont cases verified against Word 16.115:
        // Book Antiqua, Corbel, Wide Latin, Mistral, and Bell MT Bold.
        for (name, hhea, win, expected) in [
            ("Book Antiqua", [1891, -578, 0], [1967, 578], (1891, 578, 0)),
            ("Corbel", [1523, -525, 425], [1950, 550], (1523, 525, 425)),
            ("Wide Latin", [1616, -432, 0], [1975, 546], (1616, 432, 0)),
            ("Mistral", [1543, -505, 0], [1848, 647], (1543, 505, 0)),
            ("Bell MT Bold", [1723, -554, 0], [1772, 547], (1723, 554, 0)),
        ] {
            let bytes = build_font(2048, hhea, win, false);
            let face = ttf_parser::Face::parse(&bytes, 0).unwrap();
            let mac_units = WordLineUnits::of_with_mac_office_dfont(&face, true).unwrap();
            assert_eq!(
                (mac_units.ascent, mac_units.descent, mac_units.leading),
                expected,
                "{name} must use hhea metrics when prefer_office_hhea=true"
            );
            let det_units = WordLineUnits::of(&face).unwrap();
            assert_eq!(
                (det_units.ascent, det_units.descent, det_units.leading),
                (i32::from(win[0]), i32::from(win[1]), 0),
                "{name} must keep Windows OS/2 metrics in non-DFont/deterministic mode"
            );
        }

        // Negative control: synthetic 3:1 placeholder hhea (BaskervilleOldFace 1536, -512, 0)
        // must remain on Windows OS/2 metrics as verified on Word 16.115.
        let bask_bytes = build_font(2048, [1536, -512, 0], [1805, 531], false);
        let bask_face = ttf_parser::Face::parse(&bask_bytes, 0).unwrap();
        let bask_units = WordLineUnits::of_with_mac_office_dfont(&bask_face, true).unwrap();
        assert_eq!(
            (bask_units.ascent, bask_units.descent, bask_units.leading),
            (1805, 531, 0),
            "synthetic 3:1 placeholder hhea (BaskervilleOldFace) must stay on Windows metrics"
        );

        // Negative control: hhea >= win stays on Windows metrics plus excess hhea leading.
        let tall_hhea_bytes = build_font(2048, [1891, -578, 0], [1891, 543], false);
        let tall_face = ttf_parser::Face::parse(&tall_hhea_bytes, 0).unwrap();
        let tall_units = WordLineUnits::of_with_mac_office_dfont(&tall_face, true).unwrap();
        assert_eq!(
            (tall_units.ascent, tall_units.descent, tall_units.leading),
            (1891, 543, 35),
            "hhea >= win must stay on Windows + excess leading branch"
        );

        // Negative control: USE_TYPO_METRICS takes precedence over macOS Office DFont hhea.
        let typo_bytes = build_font(2048, [1600, -400, 0], [1950, 550], true);
        let typo_face = ttf_parser::Face::parse(&typo_bytes, 0).unwrap();
        let typo_units = WordLineUnits::of_with_mac_office_dfont(&typo_face, true).unwrap();
        assert_eq!(
            (typo_units.ascent, typo_units.descent, typo_units.leading),
            (1000, 200, 300),
            "USE_TYPO_METRICS must take precedence even when prefer_office_hhea=true"
        );

        // Negative control (S1): negative hhea.line_gap must not satisfy `< windows_total`
        // when clamped nonnegative total (`hhea_ascent + hhea_descent`) is >= windows_total.
        let neg_gap_bytes = build_font(2048, [1950, -560, -100], [1950, 550], false);
        let neg_gap_face = ttf_parser::Face::parse(&neg_gap_bytes, 0).unwrap();
        let neg_gap_units = WordLineUnits::of_with_mac_office_dfont(&neg_gap_face, true).unwrap();
        assert_eq!(
            (
                neg_gap_units.ascent,
                neg_gap_units.descent,
                neg_gap_units.leading
            ),
            (1950, 550, 0),
            "negative hhea.line_gap must compare clamped nonnegative total against windows_total"
        );

        // Path and mode guard check: only file-backed faces inside a `DFonts` directory
        // when `system_fonts_loaded=true` on macOS activate `prefer_office_hhea`.
        #[cfg(all(target_os = "macos", feature = "system-fonts"))]
        {
            let mut book_bytes = font_with_family(
                include_bytes!("../fonts/Carlito-Regular.ttf"),
                "FX576DFontGuardTest",
            );
            let head_rec = word_metric_table_record(&book_bytes, b"head");
            let head_off =
                u32::from_be_bytes(book_bytes[head_rec + 8..head_rec + 12].try_into().unwrap())
                    as usize;
            book_bytes[head_off + 18..head_off + 20].copy_from_slice(&2048_u16.to_be_bytes());
            let hhea_rec = word_metric_table_record(&book_bytes, b"hhea");
            let hhea_off =
                u32::from_be_bytes(book_bytes[hhea_rec + 8..hhea_rec + 12].try_into().unwrap())
                    as usize;
            book_bytes[hhea_off + 4..hhea_off + 6].copy_from_slice(&1891_i16.to_be_bytes());
            book_bytes[hhea_off + 6..hhea_off + 8].copy_from_slice(&(-578_i16).to_be_bytes());
            book_bytes[hhea_off + 8..hhea_off + 10].copy_from_slice(&0_i16.to_be_bytes());
            let os2_rec = word_metric_table_record(&book_bytes, b"OS/2");
            let os2_off =
                u32::from_be_bytes(book_bytes[os2_rec + 8..os2_rec + 12].try_into().unwrap())
                    as usize;
            let fs_sel =
                u16::from_be_bytes(book_bytes[os2_off + 62..os2_off + 64].try_into().unwrap())
                    & !0x0080;
            book_bytes[os2_off + 62..os2_off + 64].copy_from_slice(&fs_sel.to_be_bytes());
            book_bytes[os2_off + 74..os2_off + 76].copy_from_slice(&1967_u16.to_be_bytes());
            book_bytes[os2_off + 76..os2_off + 78].copy_from_slice(&578_u16.to_be_bytes());

            let pitch = |m: FontMetrics| m.ascent + m.descent + m.line_gap;
            struct TempDirGuard(PathBuf);
            impl Drop for TempDirGuard {
                fn drop(&mut self) {
                    let _ = std::fs::remove_dir_all(&self.0);
                }
            }
            let root = std::env::temp_dir()
                .join(format!("rdocx-fx576-dfont-guard-{}", std::process::id()));
            let _ = std::fs::remove_dir_all(&root);
            let _cleanup = TempDirGuard(root.clone());
            let dfonts_dir = root.join("DFonts");
            let other_dir = root.join("Other");
            std::fs::create_dir_all(&dfonts_dir).unwrap();
            std::fs::create_dir_all(&other_dir).unwrap();
            let dfont_file = dfonts_dir.join("BookGuard.ttf");
            let other_file = other_dir.join("BookGuard.ttf");
            std::fs::write(&dfont_file, &book_bytes).unwrap();
            std::fs::write(&other_file, &book_bytes).unwrap();

            let mut db_dfont = fontdb::Database::new();
            db_dfont.load_font_file(&dfont_file).unwrap();
            let mut fm_sys = FontManager::from_base_database_with_mode(db_dfont.clone(), true);
            let id_sys = fm_sys
                .resolve_font(Some("FX576DFontGuardTest"), false, false)
                .unwrap();
            let m_sys = fm_sys.word_line_metrics(id_sys, 12.0).unwrap();
            assert!(
                (pitch(m_sys) - (2469.0 / 2048.0 * 12.0)).abs() < 0.02,
                "DFonts file in system-fonts mode must use hhea pitch (~14.467pt), got {}",
                pitch(m_sys)
            );

            let mut fm_det = FontManager::from_base_database_with_mode(db_dfont, false);
            let id_det = fm_det
                .resolve_font(Some("FX576DFontGuardTest"), false, false)
                .unwrap();
            let m_det = fm_det.word_line_metrics(id_det, 12.0).unwrap();
            assert!(
                (pitch(m_det) - (2545.0 / 2048.0 * 12.0)).abs() < 0.02,
                "DFonts file with system_fonts_loaded=false must keep Windows pitch (~14.912pt), got {}",
                pitch(m_det)
            );

            let mut db_other = fontdb::Database::new();
            db_other.load_font_file(&other_file).unwrap();
            let mut fm_other = FontManager::from_base_database_with_mode(db_other, true);
            let id_other = fm_other
                .resolve_font(Some("FX576DFontGuardTest"), false, false)
                .unwrap();
            let m_other = fm_other.word_line_metrics(id_other, 12.0).unwrap();
            assert!(
                (pitch(m_other) - (2545.0 / 2048.0 * 12.0)).abs() < 0.02,
                "non-DFonts system file must keep Windows pitch (~14.912pt), got {}",
                pitch(m_other)
            );

            let mut db_mem = fontdb::Database::new();
            db_mem.load_font_data(book_bytes);
            let mut fm_mem = FontManager::from_base_database_with_mode(db_mem, true);
            let id_mem = fm_mem
                .resolve_font(Some("FX576DFontGuardTest"), false, false)
                .unwrap();
            let m_mem = fm_mem.word_line_metrics(id_mem, 12.0).unwrap();
            assert!(
                (pitch(m_mem) - (2545.0 / 2048.0 * 12.0)).abs() < 0.02,
                "memory-backed face must keep Windows pitch (~14.912pt) even when system_fonts_loaded=true, got {}",
                pitch(m_mem)
            );
        }
    }

    #[test]
    fn fx538_weight_suffix_precedes_alt_name_and_handles_postscript_and_compound_weights() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let carlito_bold = fm.resolve_font(Some("Carlito"), true, false).unwrap();
        let serif_bold = fm
            .resolve_font(Some("Liberation Serif"), true, false)
            .unwrap();
        let sans_bold = fm
            .resolve_font(Some("Liberation Sans"), true, false)
            .unwrap();

        // 1. fontTable.xml `<w:altName>` on `"Liberation Sans Bold"` -> `"Liberation Sans"`
        //    must NOT intercept before `strip_weight_style_suffix` and strip bold weight.
        fm.set_document_font_alternates(&[
            (
                "Liberation Sans Bold".to_owned(),
                "Liberation Sans".to_owned(),
            ),
            ("Unknown Custom Bold".to_owned(), "Carlito".to_owned()),
        ]);
        let resolved_sans = fm
            .resolve_font(Some("Liberation Sans Bold"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[resolved_sans.0 as usize].db_id, fm.fonts[sans_bold.0 as usize].db_id,
            "altName on suffixed family must not strip Bold weight"
        );
        assert!(fm.fonts[resolved_sans.0 as usize].bold);

        // 2. When base after stripping is unknown, promoted Bold survives into `altName`.
        let resolved_alt = fm
            .resolve_font(Some("Unknown Custom Bold"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[resolved_alt.0 as usize].db_id, fm.fonts[carlito_bold.0 as usize].db_id,
            "promoted Bold weight must carry into fontTable altName fallback"
        );
        assert!(fm.fonts[resolved_alt.0 as usize].bold);

        // 3. PostScript MT suffix (`TimesNewRomanPS-BoldMT`) resolves to bold serif.
        let ps_bold = fm
            .resolve_font(Some("TimesNewRomanPS-BoldMT"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[ps_bold.0 as usize].db_id, fm.fonts[serif_bold.0 as usize].db_id,
            "TimesNewRomanPS-BoldMT must map to bold serif"
        );
        assert!(fm.fonts[ps_bold.0 as usize].bold);

        // 4. Space-separated compound weight tokens strip cleanly.
        assert_eq!(
            strip_weight_style_suffix("Open Sans Semi Bold"),
            Some(("Open Sans", Some(fontdb::Weight::SEMIBOLD), None))
        );
        assert_eq!(
            strip_weight_style_suffix("Arial Extra Bold Italic"),
            Some((
                "Arial",
                Some(fontdb::Weight::EXTRA_BOLD),
                Some(fontdb::Style::Italic)
            ))
        );
        assert_eq!(
            strip_weight_style_suffix("TimesNewRomanPS-BoldItalicMT"),
            Some((
                "TimesNewRomanPS",
                Some(fontdb::Weight::BOLD),
                Some(fontdb::Style::Italic)
            ))
        );

        // 5. Explicit `fontTable.xml` `altName` on a comma-separated CSS font
        //    list wins over CSS candidate parsing (matching Word on entries such
        //    as `"Times New Roman", Times, serif` -> `Cambria`), while lists
        //    without an `altName` still parse CSS candidates.
        fm.set_document_font_alternates(&[
            (
                "\"Liberation Sans\", Arial, sans-serif".to_owned(),
                "Liberation Serif".to_owned(),
            ),
            (
                "Missing Font A, Missing Font B".to_owned(),
                "Carlito".to_owned(),
            ),
        ]);
        let carlito_reg = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let serif_reg = fm
            .resolve_font(Some("Liberation Serif"), false, false)
            .unwrap();
        let css_alt_over_candidate = fm
            .resolve_font(Some("\"Liberation Sans\", Arial, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(css_alt_over_candidate).unwrap()].db_id,
            fm.fonts[fm.index_of(serif_reg).unwrap()].db_id,
            "fontTable altName on a comma-separated font name must win over CSS candidate parsing"
        );
        let css_alt = fm
            .resolve_font(Some("Missing Font A, Missing Font B"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(css_alt).unwrap()].db_id,
            fm.fonts[fm.index_of(carlito_reg).unwrap()].db_id,
            "CSS comma-list without generic must still consult fontTable altName"
        );
        let css_without_alt = fm
            .resolve_font(Some("Missing Font C, Carlito, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(css_without_alt).unwrap()].db_id,
            fm.fonts[fm.index_of(carlito_reg).unwrap()].db_id,
            "CSS comma-list without an altName entry must still resolve its CSS candidate"
        );
    }

    #[test]
    fn fx538_multilingual_fallback_propagates_suffix_bold_after_retain_current_fonts() {
        let mut fm = FontManager::new_deterministic().unwrap();
        // Register an Arabic-only face under family `"ArabicOnly"` (no Cyrillic glyphs,
        // so shaping Cyrillic text triggers `font_for_multilingual_span`).
        let arabic_only =
            font_with_family(include_bytes!("../fonts/NotoSansArabic.ttf"), "ArabicOnly");
        fm.db.load_font_data(arabic_only);

        // Allocate an earlier FontId(0), then clear `layout_fonts` and resolve our target
        // bold face at a higher FontId, then prune via `retain_current_fonts()` so
        // `target_id.0 as usize` != `fm.index_of(target_id)`!
        let _evicted = fm
            .resolve_font(Some("Liberation Serif"), false, false)
            .unwrap();
        fm.layout_fonts.clear();
        let target_id = fm
            .resolve_font(Some("ArabicOnly Bold"), false, false)
            .unwrap();
        assert!(
            target_id.0 > 0,
            "target FontId must be > 0 before retain_current_fonts"
        );
        fm.retain_current_fonts();
        assert_eq!(
            fm.index_of(target_id),
            Some(0),
            "retain_current_fonts must shift target_id into index 0 while preserving its FontId"
        );
        assert!(
            fm.fonts[0].bold,
            "suffix-stripped ArabicOnly Bold face must record bold = true"
        );

        let mut seg = multilingual_test_segment(&mut fm, "Ж", 12.0, None);
        seg.font_id = target_id;
        seg.bold = false; // bold comes solely from the suffix-stripped FontId
        seg.italic = false;
        let spans = fm
            .shape_multilingual_paragraph(
                vec![(seg, Some("ru-RU".to_owned()))],
                TextDirection::Auto,
                false,
            )
            .unwrap();
        assert!(!spans.is_empty());
        let fallback_id = spans[0].base().font_id;
        assert_ne!(
            fallback_id, target_id,
            "Cyrillic text must fall back out of ArabicOnly face"
        );
        let fallback_idx = fm
            .index_of(fallback_id)
            .expect("fallback font must be registered");
        assert!(
            fm.fonts[fallback_idx].bold,
            "multilingual fallback for suffix-stripped Bold primary font must resolve a Bold face even after retain_current_fonts"
        );
    }

    #[test]
    fn fx540_kerning_and_caps_preserves_nominal_size_and_context_reshaping() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let seg = multilingual_test_segment(&mut fm, "aß", 12.0, None);
        let spans = fm
            .shape_paragraph_with_kerning_and_caps(
                vec![(seg, Some("de-DE".to_owned()))],
                TextDirection::Auto,
                false,
                &[true],
                &[(true, false)],
                false,
            )
            .unwrap();
        assert_eq!(spans.len(), 2, "lowercase graphemes split for 80% fallback");
        for span in &spans {
            assert!(
                (span.nominal_font_size() - 12.0).abs() < 0.01,
                "nominal_font_size must stay 12.0pt, got {}",
                span.nominal_font_size()
            );
            assert!(
                (span.base().font_size - 9.6).abs() < 0.01,
                "fallback lowercase grapheme must shape at 80% (9.6pt), got {}",
                span.base().font_size
            );
        }
        // Context reshaping of expanding uppercase `ß` -> `SS` must preserve
        // both the uppercase glyph count (2 glyphs), logical text (`"ß"`),
        // and uppercase glyph IDs matching explicit uppercase shaping.
        let eszett = &spans[1];
        let upper_ss = fm.shape_text(eszett.font_id(), "SS", 9.6).unwrap();
        assert_eq!(eszett.text(), "ß");
        assert_eq!(eszett.base().glyph_ids, upper_ss.glyph_ids);
        let prefix_full = fm
            .context_prefix_width(eszett, eszett.text().len())
            .unwrap();
        assert!(
            (prefix_full - eszett.width()).abs() < 0.01,
            "context_prefix_width on fallback small-caps must match span width"
        );
        let reshaped = fm
            .reshape_context_segment(eszett, eszett.base().clone(), 0.5)
            .unwrap();
        assert_eq!(reshaped.text(), "ß");
        assert_eq!(reshaped.base().glyph_ids, upper_ss.glyph_ids);
        assert!((reshaped.nominal_font_size() - 12.0).abs() < 0.01);
        assert!(reshaped.width() > eszett.width());

        // Legacy shaping path must never tag `SmallCapsMode::OpenTypeSmcp`
        // (because `shape_legacy` does not apply OpenType `smcp`), and still
        // applies 80% uppercase fallback cleanly.
        let legacy_seg = multilingual_test_segment(&mut fm, "a", 12.0, None);
        let legacy_spans = fm
            .shape_paragraph_with_kerning_and_caps(
                vec![(legacy_seg, None)],
                TextDirection::Auto,
                false,
                &[false],
                &[(true, false)],
                true,
            )
            .unwrap();
        assert_eq!(legacy_spans.len(), 1);
        assert!(matches!(
            legacy_spans[0].small_caps_mode,
            SmallCapsMode::FallbackUppercase { .. }
        ));
        let upper_a = fm.shape_text(legacy_spans[0].font_id(), "A", 9.6).unwrap();
        assert_eq!(legacy_spans[0].base().glyph_ids, upper_a.glyph_ids);
    }

    #[test]
    fn fx541_no_break_hyphen_uses_ascii_hyphen_glyph_without_fallback_or_notdef() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let fid = fm.resolve_font(Some("Calibri"), false, false).unwrap();
        let ascii = fm.shape_text(fid, "34-19-10.", 11.0).unwrap();
        let nbh = fm.shape_text(fid, "34\u{2011}19\u{2011}10.", 11.0).unwrap();
        assert_eq!(
            nbh.glyph_ids, ascii.glyph_ids,
            "U+2011 must map to ASCII hyphen glyph rather than .notdef gid=0"
        );
        assert!(
            !nbh.glyph_ids.contains(&0),
            "U+2011 must never produce .notdef tofu box: {:?}",
            nbh.glyph_ids
        );
        assert!(
            (nbh.width - ascii.width).abs() < 0.01,
            "U+2011 width ({:.3}) must match ASCII hyphen width ({:.3})",
            nbh.width,
            ascii.width
        );
        // Coverage split must keep the entire run on the primary face with no fallback switch.
        let runs = fm
            .split_run_by_font_coverage(Some("Calibri"), false, false, "34\u{2011}19")
            .unwrap();
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].0, fid);
        // Rich multilingual shaping must preserve U+2011 logical text and 1:1 char clusters.
        let seg = multilingual_test_segment(&mut fm, "a\u{2011}b", 11.0, None);
        let spans = fm
            .shape_multilingual_text(seg, None, TextDirection::LeftToRight, false)
            .unwrap();
        assert_eq!(spans.len(), 1);
        assert_eq!(spans[0].text(), "a\u{2011}b");
        assert!(!spans[0].glyph_ids().contains(&0));
        assert_eq!(spans[0].clusters().len(), 3);
        assert_eq!(spans[0].clusters()[1].char_start, 1);
        assert_eq!(spans[0].clusters()[1].char_end, 2);

        // Native U+2011 coverage control: bundled Gelasio defines its own
        // U+2011 glyph distinct from ASCII '-', so normalization must NOT
        // overwrite it.
        let gelasio = fm.resolve_font(Some("Gelasio"), false, false).unwrap();
        let g_ascii = fm.shape_text(gelasio, "a-b", 11.0).unwrap();
        let g_nbh = fm.shape_text(gelasio, "a\u{2011}b", 11.0).unwrap();
        assert!(!g_nbh.glyph_ids.contains(&0));
        assert_ne!(
            g_nbh.glyph_ids, g_ascii.glyph_ids,
            "a face with a native U+2011 glyph must keep its own glyph rather than mapping to ASCII '-'"
        );
    }

    #[test]
    fn fx542_word_ligatures_default_off_honors_explicit_and_keeps_arabic_rlig() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let fid = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let sample = "office waffle";

        // Neutral shape_text keeps HarfBuzz defaults (Carlito ligates fi/ff/fl).
        let neutral = fm.shape_text(fid, sample, 11.0).unwrap();
        assert!(
            neutral.glyph_ids.len() < sample.chars().count(),
            "Carlito neutral shaping must form standard ligatures for {:?}: {} glyphs",
            sample,
            neutral.glyph_ids.len()
        );

        // Word default (shape_text_with_kerning) disables optional liga/clig -> 1:1 glyphs.
        let word_default = fm
            .shape_text_with_kerning(fid, sample, 11.0, false)
            .unwrap();
        assert_eq!(
            word_default.glyph_ids.len(),
            sample.chars().count(),
            "Word default shaping must disable fi/ff/fl ligatures: {:?}",
            word_default.glyph_ids
        );
        assert_ne!(word_default.glyph_ids, neutral.glyph_ids);

        // Explicit standard ligatures re-enable Carlito's liga lookups and memo distinguishes them.
        let standard_ligs = OpenTypeLigatures {
            standard: true,
            ..OpenTypeLigatures::NONE
        };
        let word_standard = fm
            .shape_text_with_features(fid, sample, 11.0, false, standard_ligs)
            .unwrap();
        assert_eq!(word_standard.glyph_ids, neutral.glyph_ids);
        // Re-querying NONE after standard must still return unligated glyphs from memo.
        let word_default_again = fm
            .shape_text_with_features(fid, sample, 11.0, false, OpenTypeLigatures::NONE)
            .unwrap();
        assert_eq!(word_default_again.glyph_ids, word_default.glyph_ids);

        // Rich paragraph shaping also respects per-run ligatures and preserves them on reshape.
        let mut seg_off = multilingual_test_segment(&mut fm, sample, 11.0, None);
        seg_off.font_id = fid;
        let mut seg_on = multilingual_test_segment(&mut fm, sample, 11.0, None);
        seg_on.font_id = fid;
        let spans = fm
            .shape_paragraph_with_word_features(
                vec![(seg_off, None), (seg_on, None)],
                TextDirection::LeftToRight,
                true,
                &[false, false],
                &[(false, false), (false, false)],
                &[OpenTypeLigatures::NONE, standard_ligs],
                false,
            )
            .unwrap();
        let off_glyphs: usize = spans
            .iter()
            .filter(|s| s.ligatures_override() == Some(OpenTypeLigatures::NONE))
            .map(|s| s.glyph_ids().len())
            .sum();
        let on_glyphs: usize = spans
            .iter()
            .filter(|s| s.ligatures_override() == Some(standard_ligs))
            .map(|s| s.glyph_ids().len())
            .sum();
        assert_eq!(off_glyphs, sample.chars().count());
        assert_eq!(on_glyphs, neutral.glyph_ids.len());
        let first_on = spans
            .iter()
            .find(|s| s.ligatures_override() == Some(standard_ligs))
            .unwrap();
        let reshaped_on = fm
            .reshape_context_segment(first_on, first_on.base().clone(), 0.25)
            .unwrap();
        assert_eq!(reshaped_on.ligatures_override(), Some(standard_ligs));
        assert_eq!(reshaped_on.glyph_ids(), first_on.glyph_ids());

        // Arabic required Lam-Alef ligature (rlig) must remain intact with OpenTypeLigatures::NONE.
        let arabic = "لا العربية";
        let ar_fid = fm
            .resolve_font_for_text(Some("Carlito"), false, false, arabic)
            .unwrap();
        let ar_neutral = fm.shape_text(ar_fid, arabic, 11.0).unwrap();
        let ar_word_none = fm
            .shape_text_with_features(ar_fid, arabic, 11.0, false, OpenTypeLigatures::NONE)
            .unwrap();
        assert_eq!(
            ar_word_none.glyph_ids, ar_neutral.glyph_ids,
            "Arabic required ligatures (rlig, e.g. Lam-Alef) must remain active under OpenTypeLigatures::NONE"
        );
        let lam_alef_neutral = fm.shape_text(ar_fid, "لا", 11.0).unwrap();
        let lam_alef = fm
            .shape_text_with_features(ar_fid, "لا", 11.0, false, OpenTypeLigatures::NONE)
            .unwrap();
        let iso_lam = fm.shape_text(ar_fid, "ل", 11.0).unwrap();
        let iso_alef = fm.shape_text(ar_fid, "ا", 11.0).unwrap();
        assert_eq!(
            lam_alef.glyph_ids, lam_alef_neutral.glyph_ids,
            "Arabic Lam-Alef shaping must be identical to neutral HarfBuzz under OpenTypeLigatures::NONE"
        );
        assert_ne!(
            lam_alef.glyph_ids,
            vec![iso_alef.glyph_ids[0], iso_lam.glyph_ids[0]],
            "Arabic Lam-Alef must still perform required Arabic joining/rlig substitution"
        );
    }

    #[test]
    fn fx547_localized_cjk_font_aliases_and_theme_lang_setter() {
        assert_eq!(map_font_name("游ゴシック")[0], "Yu Gothic");
        assert_eq!(map_font_name("游明朝")[0], "Yu Mincho");
        assert_eq!(map_font_name("ＭＳ 明朝")[0], "MS Mincho");
        assert_eq!(map_font_name("ＭＳ ゴシック")[0], "MS Gothic");
        assert_eq!(map_font_name("等线")[0], "DengXian");
        assert_eq!(map_font_name("宋体")[0], "SimSun");
        assert_eq!(map_font_name("黑体")[0], "SimHei");
        assert_eq!(map_font_name("仿宋_GB2312")[0], "FangSong");
        assert_eq!(map_font_name("新細明體")[0], "PMingLiU");
        assert_eq!(map_font_name("맑은 고딕")[0], "Malgun Gothic");

        let mut fm = FontManager::new_deterministic().unwrap();
        assert_eq!(fm.east_asia_theme_lang(), None);
        assert!(fm.set_east_asia_theme_lang(Some(" ja-JP ")));
        assert_eq!(fm.east_asia_theme_lang(), Some("ja-JP"));
        assert!(!fm.set_east_asia_theme_lang(Some("ja-JP")));
        assert!(fm.set_east_asia_theme_lang(Some("")));
        assert_eq!(fm.east_asia_theme_lang(), None);
    }

    #[test]
    fn fx549_symbol_no_synthetic_bold_comma_weight_and_sans_alt_name_guard() {
        // 1. Comma-delimited PostScript weight/style suffixes strip cleanly,
        //    while multi-family CSS lists remain untouched.
        assert_eq!(
            strip_comma_weight_style_suffix("Arial,Bold"),
            Some(("Arial", Some(fontdb::Weight::BOLD), None))
        );
        assert_eq!(
            strip_comma_weight_style_suffix("TimesNewRoman,BoldItalic"),
            Some((
                "TimesNewRoman",
                Some(fontdb::Weight::BOLD),
                Some(fontdb::Style::Italic)
            ))
        );
        assert_eq!(strip_comma_weight_style_suffix("Calibri, Arial"), None);
        assert_eq!(
            strip_comma_weight_style_suffix("\"Arial\", sans-serif"),
            None
        );
        assert_eq!(map_font_name("TimesNewRoman")[0], "Times New Roman");

        // 2. Resolving "TimesNewRoman,Bold" and "Arial,Bold" promotes bold weight.
        let mut fm = FontManager::new_deterministic().unwrap();
        let tnr_bold = fm
            .resolve_font(Some("TimesNewRoman,Bold"), false, false)
            .unwrap();
        assert!(
            fm.get_font(tnr_bold).unwrap().bold,
            "TimesNewRoman,Bold must promote bold weight"
        );
        let arial_bold = fm.resolve_font(Some("Arial,Bold"), false, false).unwrap();
        assert!(
            fm.get_font(arial_bold).unwrap().bold,
            "Arial,Bold must promote bold weight"
        );

        // 3. Aptos Display and mapped sans-serifs (including suffixed forms)
        //    must ignore altName="Times New Roman".
        fm.set_document_font_alternates(&[
            ("aptos display".to_owned(), "Times New Roman".to_owned()),
            ("open sans".to_owned(), "Times New Roman".to_owned()),
            (
                "open sans semibold".to_owned(),
                "Times New Roman".to_owned(),
            ),
            (
                "open sans,bold italic".to_owned(),
                "Times New Roman".to_owned(),
            ),
            ("lato".to_owned(), "Times New Roman".to_owned()),
        ]);
        for family in [
            "Aptos Display",
            "Open Sans",
            "Open Sans SemiBold",
            "Open Sans,Bold Italic",
            "Lato",
        ] {
            let fid = fm.resolve_font(Some(family), false, false).unwrap();
            let actual = &fm.get_font(fid).unwrap().family;
            assert!(
                !actual.to_ascii_lowercase().contains("serif")
                    && !actual.eq_ignore_ascii_case("Times New Roman")
                    && !actual.eq_ignore_ascii_case("Caladea"),
                "{family} must not be hijacked by altName='Times New Roman', resolved to {actual}"
            );
        }

        // 4. S3: A single-comma PostScript suffix on an unknown family (e.g.
        //    "UnknownBrand,Book") must not fall into CSS comma splitting and
        //    match a family named "Book".
        let book_bytes = font_with_family(include_bytes!("../fonts/Caladea-Regular.ttf"), "Book");
        let mut s3_fm = FontManager::new_deterministic().unwrap();
        s3_fm.load_additional_fonts(&[FontFile {
            family: "Book".to_owned(),
            data: book_bytes.into(),
        }]);
        let unk_book = s3_fm
            .resolve_font(Some("UnknownBrand,Book"), false, false)
            .unwrap();
        assert_ne!(
            s3_fm.get_font(unk_book).unwrap().family,
            "Book",
            "PostScript weight suffix 'Book' must not be queried as a standalone CSS fallback family"
        );

        // 5. D3: Upright retry on a comma-suffixed italic font strips `,Italic`
        //    so uncovered glyphs fall back to the same family's upright face.
        let base_upright = font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "CustomRetry",
        );
        let italic_face = font_with_family(
            include_bytes!("../fonts/LiberationSerif-Italic.ttf"),
            "CustomRetry",
        );
        let mut d3_fm = FontManager::new_with_fonts(vec![
            ("CustomRetry".to_owned(), base_upright),
            ("CustomRetry".to_owned(), italic_face),
        ]);
        d3_fm.system_fonts_loaded = true;
        // '€' or another glyph covered by Carlito-Regular; verify suffix_stripped
        // and stripped base extraction works for comma-delimited italic.
        let comma_it = d3_fm
            .resolve_font(Some("CustomRetry,Italic"), false, false)
            .unwrap();
        assert!(d3_fm.get_font(comma_it).unwrap().suffix_stripped);
        assert!(d3_fm.get_font(comma_it).unwrap().italic);
        // U+0100..=U+2600 glyph present in Carlito-Regular and absent in LiberationSerif-Italic.
        let ch = ('\u{0100}'..='\u{2600}')
            .find(|&ch| {
                let it_idx = d3_fm.index_of(comma_it).unwrap();
                let reg_id = d3_fm
                    .resolve_font(Some("CustomRetry"), false, false)
                    .unwrap();
                let reg_idx = d3_fm.index_of(reg_id).unwrap();
                !d3_fm.covers(it_idx, ch) && d3_fm.covers(reg_idx, ch)
            })
            .expect(
                "Carlito-Regular must cover at least one glyph absent from LiberationSerif-Italic",
            );
        let text = ch.to_string();
        for request in ["CustomRetry,Italic", "CustomRetry,Bold Italic"] {
            let retried = d3_fm
                .resolve_font_for_text(Some(request), false, false, &text)
                .unwrap();
            let loaded = d3_fm.get_font(retried).unwrap();
            assert_eq!(loaded.family, "CustomRetry");
            assert!(
                !loaded.italic,
                "D3 upright retry for '{request}' must resolve upright CustomRetry face"
            );
        }

        // 6. Single-weight Symbol / Segoe UI Symbol faces suppress synthetic_bold.
        let symbol_bytes =
            font_with_family(include_bytes!("../fonts/Carlito-Regular.ttf"), "Symbol");
        let mut sym_fm = FontManager::new_with_fonts(vec![("Symbol".to_owned(), symbol_bytes)]);
        let sym_bold = sym_fm.resolve_font(Some("Symbol"), true, false).unwrap();
        let loaded_sym = sym_fm.get_font(sym_bold).unwrap();
        assert_eq!(loaded_sym.family, "Symbol");
        assert!(
            !loaded_sym.synthetic_bold,
            "single-weight Symbol face must suppress synthetic_bold"
        );
    }

    #[test]
    fn fx555_per_span_east_asia_kaiti_tc_and_sans_coverage_fallback() {
        // 1. Traditional Chinese "Kaiti TC" / "楷體-繁" maps to Microsoft JhengHei ahead of KaiTi,
        //    while Simplified "KaiTi" does not map to Traditional Microsoft JhengHei.
        let tc = map_font_name("Kaiti TC");
        let jh_pos = tc
            .iter()
            .position(|&f| f == "Microsoft JhengHei")
            .expect("Kaiti TC must include Microsoft JhengHei");
        let kaiti_pos = tc
            .iter()
            .position(|&f| f == "KaiTi")
            .expect("Kaiti TC must retain KaiTi fallback");
        assert!(
            jh_pos < kaiti_pos,
            "Kaiti TC must prefer Microsoft JhengHei ahead of KaiTi: {tc:?}"
        );
        let tc_han = map_font_name("楷體-繁");
        assert_eq!(tc_han, tc);
        let sc = map_font_name("KaiTi");
        assert!(
            !sc.contains(&"Microsoft JhengHei"),
            "Simplified KaiTi must not prefer Traditional JhengHei: {sc:?}"
        );

        // 2. Per-span EastAsia coverage splitting routes uncovered CJK slices inside a
        //    mixed Latin+CJK run to the caller-supplied EastAsia face, AND preserves CJK
        //    on CustomMincho even when the uncovered slice also mixes a non-CJK glyph
        //    missing from CustomMincho (e.g. "世界✓"), while missing EA faces emit no
        //    spurious substitution diagnostic.
        let ea_bytes = font_with_family(
            include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf"),
            "CustomMincho",
        );
        let latin_bytes = font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "CustomLatin",
        );
        let mut fm = FontManager::new_with_fonts(vec![
            ("CustomLatin".to_owned(), latin_bytes),
            ("CustomMincho".to_owned(), ea_bytes),
        ]);
        let spans = fm
            .split_run_by_font_coverage_with_east_asia(
                Some("CustomLatin"),
                Some("CustomMincho"),
                false,
                false,
                "ABC世界DEF",
            )
            .unwrap();
        assert_eq!(
            spans.len(),
            3,
            "mixed Latin+CJK+Latin run must split into 3 spans: {spans:?}"
        );
        assert_eq!(fm.get_font(spans[0].0).unwrap().family, "CustomLatin");
        assert_eq!(fm.get_font(spans[1].0).unwrap().family, "CustomMincho");
        assert_eq!(fm.get_font(spans[2].0).unwrap().family, "CustomLatin");

        let mixed_uncovered = fm
            .split_run_by_font_coverage_with_east_asia(
                Some("CustomLatin"),
                Some("CustomMincho"),
                false,
                false,
                "ABC世界✓DEF",
            )
            .unwrap();
        let cjk_span = mixed_uncovered
            .iter()
            .find(|(_, r)| &"ABC世界✓DEF"[r.clone()] == "世界")
            .expect("CJK slice in mixed uncovered span must be sub-partitioned cleanly");
        assert_eq!(
            fm.get_font(cjk_span.0).unwrap().family,
            "CustomMincho",
            "mixed CJK+symbol uncovered span must keep CJK on CustomMincho instead of .notdef"
        );

        // Uninstalled EA override must not poison substitution diagnostics with the missing EA name.
        fm.word_substitution_diagnostics.clear();
        let _ = fm
            .split_run_by_font_coverage_with_east_asia(
                Some("CustomLatin"),
                Some("NoSuchEastAsiaFace"),
                false,
                false,
                "ABC世界DEF",
            )
            .unwrap();
        assert!(
            !fm.word_substitution_diagnostics()
                .iter()
                .any(|d| d.message.contains("NoSuchEastAsiaFace")),
            "uninstalled EA override must fall through silently without recording an EA substitution"
        );

        // 3. Direct `font_covering` checks in system-fonts mode:
        //    (a) prefer_sans picks Arial ahead of Times New Roman; serif picks Times New Roman first.
        //    (b) Explicit Kana script wins over ko-KR east_asia_theme_lang.
        //    (c) zh-Hant-TW picks Microsoft JhengHei, and switching to zh-CN clears coverage_fallbacks
        //        and picks SimSun.
        let mut sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let jp_raw = include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf");
        let latin_raw = include_bytes!("../fonts/LiberationSerif-Regular.ttf");
        sys.load_additional_fonts(&[
            FontFile {
                family: "Arial".into(),
                data: Arc::from(font_with_family(latin_raw, "Arial")),
            },
            FontFile {
                family: "Times New Roman".into(),
                data: Arc::from(font_with_family(latin_raw, "Times New Roman")),
            },
            FontFile {
                family: "Malgun Gothic".into(),
                data: Arc::from(font_with_family(jp_raw, "Malgun Gothic")),
            },
            FontFile {
                family: "MS Mincho".into(),
                data: Arc::from(font_with_family(jp_raw, "MS Mincho")),
            },
            FontFile {
                family: "Microsoft JhengHei".into(),
                data: Arc::from(font_with_family(jp_raw, "Microsoft JhengHei")),
            },
            FontFile {
                family: "SimSun".into(),
                data: Arc::from(font_with_family(jp_raw, "SimSun")),
            },
        ]);
        let sans_pick = sys
            .font_covering(&['Ω'], false, false, true)
            .expect("sans coverage pick");
        assert_eq!(sys.get_font(sans_pick).unwrap().family, "Arial");
        let serif_pick = sys
            .font_covering(&['Ω'], false, false, false)
            .expect("serif coverage pick");
        assert_eq!(sys.get_font(serif_pick).unwrap().family, "Times New Roman");

        sys.set_east_asia_theme_lang(Some("ko-KR"));
        let kana_pick = sys
            .font_covering(&['こ'], false, false, false)
            .expect("kana coverage pick");
        assert_eq!(
            sys.get_font(kana_pick).unwrap().family,
            "MS Mincho",
            "explicit Kana script must choose Japanese MS Mincho even under ko-KR theme lang"
        );

        sys.set_east_asia_theme_lang(Some("zh-Hant-TW"));
        let tc_pick = sys
            .font_covering(&['世'], false, false, false)
            .expect("zh-Hant coverage pick");
        assert_eq!(
            sys.get_font(tc_pick).unwrap().family,
            "Microsoft JhengHei",
            "zh-Hant-TW must choose Traditional Microsoft JhengHei"
        );
        // Switching east_asia_theme_lang must clear coverage_fallbacks so SimSun wins for zh-CN.
        sys.remember_coverage_fallback(false, false, true, false, sys.index_of(tc_pick).unwrap());
        assert!(sys.set_east_asia_theme_lang(Some("zh-CN")));
        assert!(sys.coverage_fallbacks.is_empty());
        let sc_pick = sys
            .font_covering(&['世'], false, false, false)
            .expect("zh-CN coverage pick");
        assert_eq!(
            sys.get_font(sc_pick).unwrap().family,
            "SimSun",
            "zh-CN must choose Simplified SimSun"
        );

        assert!(is_sans_serif_family_name("Segoe UI"));
        assert!(is_sans_serif_family_name("Selawik"));
        assert!(is_sans_serif_family_name("Aptos Display"));
        assert!(!is_sans_serif_family_name("Times New Roman"));
        assert!(!is_sans_serif_family_name("Cambria"));
    }

    #[test]
    fn fx560_system_sans_fallbacks_and_wingdings_synthetic_bold() {
        // Metric-matched system-only faces sit ahead of bundled Carlito / Arial for
        // Open Sans, Source Sans Pro, and Lato, while Roboto keeps Arial ahead of Carlito.
        assert_eq!(
            map_font_name("Roboto"),
            &["Roboto", "Arial", "Helvetica", "Carlito", "Liberation Sans"]
        );
        assert_eq!(
            map_font_name("Open Sans"),
            &[
                "Open Sans",
                "Avenir",
                "Avenir Next",
                "Carlito",
                "Arial",
                "Helvetica",
                "Liberation Sans",
            ]
        );
        assert_eq!(
            map_font_name("Source Sans Pro"),
            &[
                "Source Sans Pro",
                "Source Sans 3",
                "Aptos",
                "Carlito",
                "Arial",
                "Liberation Sans",
            ]
        );
        assert_eq!(
            map_font_name("Lato"),
            &[
                "Lato",
                "Aptos",
                "Carlito",
                "Arial",
                "Helvetica",
                "Liberation Sans",
            ]
        );
        // Deterministic mode keeps bundled Carlito resolution unchanged for all four families.
        let mut det = FontManager::new_deterministic().unwrap();
        for family in ["Roboto", "Open Sans", "Source Sans Pro", "Lato"] {
            let fid = det.resolve_font(Some(family), false, false).unwrap();
            assert_eq!(
                det.get_font(fid).unwrap().family,
                "Carlito",
                "deterministic fallback for {family} must remain Carlito"
            );
        }
        // Single-weight Wingdings / Webdings faces suppress synthetic_bold while ordinary
        // single-weight non-symbol faces keep synthetic_bold enabled.
        for sym_family in ["Wingdings", "Wingdings 2", "Wingdings 3", "Webdings"] {
            let bytes =
                font_with_family(include_bytes!("../fonts/Carlito-Regular.ttf"), sym_family);
            let mut fm = FontManager::new_with_fonts(vec![(sym_family.to_owned(), bytes)]);
            let fid = fm.resolve_font(Some(sym_family), true, false).unwrap();
            let loaded = fm.get_font(fid).unwrap();
            assert!(
                !loaded.synthetic_bold,
                "{sym_family} must suppress synthetic_bold"
            );
        }
        let non_sym_bytes = font_with_family(
            include_bytes!("../fonts/Carlito-Regular.ttf"),
            "CustomSingleWeight",
        );
        let mut non_sym_fm =
            FontManager::new_with_fonts(vec![("CustomSingleWeight".to_owned(), non_sym_bytes)]);
        let non_sym_fid = non_sym_fm
            .resolve_font(Some("CustomSingleWeight"), true, false)
            .unwrap();
        assert!(
            non_sym_fm.get_font(non_sym_fid).unwrap().synthetic_bold,
            "non-symbol single-weight face must retain synthetic_bold"
        );
    }

    #[test]
    fn fx563_inter_fallback_prefers_cambria_without_changing_deterministic_carlito() {
        let fallbacks = map_font_name("Inter");
        let cambria_pos = fallbacks
            .iter()
            .position(|&name| name == "Cambria")
            .expect("Inter fallback must include Cambria for macOS Word parity");
        let carlito_pos = fallbacks
            .iter()
            .position(|&name| name == "Carlito")
            .expect("Inter fallback must retain Carlito");
        assert!(
            cambria_pos < carlito_pos,
            "Cambria must precede Carlito in Inter fallback chain: {fallbacks:?}"
        );
        let mut det = FontManager::new_deterministic().unwrap();
        let fid = det.resolve_font(Some("Inter"), false, false).unwrap();
        assert_eq!(
            det.get_font(fid).unwrap().family,
            "Carlito",
            "deterministic mode must still resolve Inter to bundled Carlito"
        );
    }

    #[test]
    fn fx564_word_strikeout_metrics_reads_os2_table() {
        let mut det = FontManager::new_deterministic().unwrap();
        let fid = det.resolve_font(Some("Calibri"), false, false).unwrap();
        let (center_above, thickness) = det
            .word_strikeout_metrics(fid, 12.0)
            .expect("bundled Carlito must expose OpenType OS/2 strikeout metrics");
        assert!(
            (2.0..5.0).contains(&center_above) && (0.3..1.2).contains(&thickness),
            "12pt Carlito OS/2 strikeout metrics out of expected range: center={center_above:.3}, thickness={thickness:.3}"
        );
        assert!(det.word_strikeout_metrics(fid, 0.0).is_none());
        assert!(det.word_strikeout_metrics(fid, -12.0).is_none());
        assert!(det.word_strikeout_metrics(fid, f64::NAN).is_none());
    }

    #[test]
    fn fx566_quoted_css_font_list_and_avenir_next_lt_pro() {
        let fallbacks = map_font_name("Avenir Next LT Pro");
        assert!(
            fallbacks.is_empty(),
            "Avenir Next LT Pro must not force macOS Avenir Next fallback: {fallbacks:?}"
        );
        // In deterministic mode (system_fonts_loaded=false), quoted CSS lists still parse.
        let mut det = FontManager::new_deterministic().unwrap();
        let det_calibri = det.resolve_font(Some("Calibri"), false, false).unwrap();
        let det_quoted = det
            .resolve_font(Some("\"Calibri\", Arial, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            det.get_font(det_quoted).unwrap().family,
            det.get_font(det_calibri).unwrap().family
        );
        // In system-fonts Word mode (system_fonts_loaded=true), quoted CSS lists
        // bypass CSS parsing and route to Word's Cambria/Caladea fallback, while
        // unquoted leading-family lists still resolve.
        let mut word_fm = FontManager::new_deterministic().unwrap();
        word_fm.system_fonts_loaded = true;
        let word_quoted = word_fm
            .resolve_font(Some("\"Calibri\", Arial, sans-serif"), false, false)
            .unwrap();
        assert_eq!(
            word_fm.get_font(word_quoted).unwrap().family,
            "Caladea",
            "quoted CSS stack must resolve to Word's Cambria/Caladea fallback when system_fonts_loaded=true, not Calibri/Carlito"
        );
        let word_unquoted = word_fm
            .resolve_font(Some("Caladea, Carlito"), false, false)
            .unwrap();
        let word_caladea = word_fm.resolve_font(Some("Caladea"), false, false).unwrap();
        assert_eq!(
            word_fm.get_font(word_unquoted).unwrap().family,
            word_fm.get_font(word_caladea).unwrap().family,
            "unquoted leading-family lists must still resolve"
        );
    }

    #[test]
    fn fx570_myriad_pro_fallback_chain() {
        let myriad = map_font_name("Myriad Pro");
        let segoe_pos = myriad
            .iter()
            .position(|&name| name == "Segoe UI")
            .expect("Myriad Pro fallback must include Segoe UI");
        let selawik_pos = myriad
            .iter()
            .position(|&name| name == "Selawik")
            .expect("Myriad Pro fallback must include Selawik");
        let carlito_pos = myriad
            .iter()
            .position(|&name| name == "Carlito")
            .expect("Myriad Pro fallback must retain Carlito");
        assert!(
            segoe_pos < selawik_pos && selawik_pos < carlito_pos,
            "Myriad Pro must prefer Segoe UI then Selawik before Carlito: {myriad:?}"
        );

        let mut det = FontManager::new_deterministic().unwrap();
        let myriad_id = det.resolve_font(Some("Myriad Pro"), false, false).unwrap();
        assert_eq!(
            det.get_font(myriad_id).unwrap().family,
            "Selawik",
            "deterministic mode must resolve Myriad Pro to bundled Selawik"
        );
    }

    #[test]
    fn fx580_amatic_sc_and_untagged_han_fallback() {
        // Avoid the oversized line metrics of the condensed system fallback.
        assert!(
            map_font_name("Amatic SC").is_empty(),
            "Amatic SC must not carry an explicit condensed override"
        );
        assert!(
            !is_sans_serif_family_name("Amatic SC"),
            "Amatic SC must not be classified as a sans-serif family"
        );

        let mut det = FontManager::new_deterministic().unwrap();
        let mut tnr_db = bundled_font_database();
        tnr_db.load_font_data(synthetic_named_word_metric_font("Times New Roman"));
        let mut tnr_fm = FontManager::from_base_database_with_mode(tnr_db, false);
        tnr_fm.set_document_font_alternates(&[
            ("Amatic SC".to_owned(), "Times New Roman".to_owned()),
            ("Roboto".to_owned(), "Times New Roman".to_owned()),
        ]);
        let amatic_id = tnr_fm
            .resolve_font(Some("Amatic SC"), false, false)
            .unwrap();
        assert_eq!(
            tnr_fm.get_font(amatic_id).unwrap().family,
            "Times New Roman",
            "Amatic SC must honor Times New Roman altName once removed from protected sans"
        );
        let roboto_id = tnr_fm.resolve_font(Some("Roboto"), false, false).unwrap();
        assert_ne!(
            tnr_fm.get_font(roboto_id).unwrap().family,
            "Times New Roman",
            "Roboto must stay protected from Times New Roman altName"
        );

        // Deterministic mode still selects bundled Noto Sans SC for untagged Han under Calibri.
        let han_det = det
            .resolve_font_for_text(Some("Calibri"), false, false, "世")
            .unwrap();
        assert_eq!(
            det.get_font(han_det).unwrap().family,
            "Noto Sans SC",
            "deterministic untagged Han must stay on bundled Noto Sans SC"
        );

        // When Office CJK families and macOS CJK families are both registered in system mode
        // without east_asia_theme_lang, sans Latin prefers Microsoft JhengHei and serif prefers MS Mincho.
        let cjk_bytes: Arc<[u8]> =
            Arc::from(include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf").as_slice());
        let mut fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        fm.load_additional_fonts(&[
            FontFile {
                family: "Hiragino Sans".into(),
                data: Arc::clone(&cjk_bytes),
            },
            FontFile {
                family: "Songti SC".into(),
                data: Arc::clone(&cjk_bytes),
            },
            FontFile {
                family: "Microsoft JhengHei".into(),
                data: Arc::clone(&cjk_bytes),
            },
            FontFile {
                family: "MS Mincho".into(),
                data: Arc::clone(&cjk_bytes),
            },
        ]);
        let jhenghei_id = fm
            .resolve_font(Some("Microsoft JhengHei"), false, false)
            .unwrap();
        let jhenghei_db_id = fm.fonts[fm.index_of(jhenghei_id).unwrap()].db_id;
        let mincho_id = fm.resolve_font(Some("MS Mincho"), false, false).unwrap();
        let mincho_db_id = fm.fonts[fm.index_of(mincho_id).unwrap()].db_id;

        let sans_han = fm
            .resolve_font_for_text(Some("Calibri"), false, false, "世")
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(sans_han).unwrap()].db_id,
            jhenghei_db_id,
            "untagged Han under sans Latin must prefer Microsoft JhengHei over macOS Songti/Hiragino"
        );
        let serif_han = fm
            .resolve_font_for_text(Some("Times New Roman"), false, false, "世")
            .unwrap();
        assert_eq!(
            fm.fonts[fm.index_of(serif_han).unwrap()].db_id,
            mincho_db_id,
            "untagged Han under serif Latin must prefer MS Mincho over macOS Hiragino/Songti"
        );
    }

    /// Clone `synthetic_word_metric_font(0, false)` and rename its SFNT `name`
    /// records (family/full/PostScript/typographic) in place to `new_family`
    /// (must be ASCII and no longer than `"Liberation Sans"` = 15 bytes).
    fn synthetic_named_word_metric_font(new_family: &str) -> Vec<u8> {
        let mut data = synthetic_word_metric_font(0, false);
        let name_rec = word_metric_table_record(&data, b"name");
        let table_off =
            u32::from_be_bytes(data[name_rec + 8..name_rec + 12].try_into().unwrap()) as usize;
        let count =
            u16::from_be_bytes(data[table_off + 2..table_off + 4].try_into().unwrap()) as usize;
        let storage_off =
            u16::from_be_bytes(data[table_off + 4..table_off + 6].try_into().unwrap()) as usize;
        for i in 0..count {
            let rec = table_off + 6 + i * 12;
            let platform_id = u16::from_be_bytes(data[rec..rec + 2].try_into().unwrap());
            let name_id = u16::from_be_bytes(data[rec + 6..rec + 8].try_into().unwrap());
            let len = u16::from_be_bytes(data[rec + 8..rec + 10].try_into().unwrap()) as usize;
            let str_off = u16::from_be_bytes(data[rec + 10..rec + 12].try_into().unwrap()) as usize;
            if matches!(name_id, 1 | 4 | 6 | 16) {
                let target = table_off + storage_off + str_off;
                let value = if name_id == 6 {
                    new_family.replace(' ', "")
                } else {
                    new_family.to_owned()
                };
                if platform_id == 1 {
                    let bytes = value.as_bytes();
                    assert!(bytes.len() <= len);
                    data[target..target + bytes.len()].copy_from_slice(bytes);
                    data[rec + 8..rec + 10].copy_from_slice(&(bytes.len() as u16).to_be_bytes());
                } else {
                    let utf16: Vec<u8> = value.encode_utf16().flat_map(u16::to_be_bytes).collect();
                    assert!(utf16.len() <= len);
                    data[target..target + utf16.len()].copy_from_slice(&utf16);
                    data[rec + 8..rec + 10].copy_from_slice(&(utf16.len() as u16).to_be_bytes());
                }
            }
        }
        assert!(ttf_parser::Face::parse(&data, 0).is_ok());
        data
    }

    #[test]
    fn fx581_substituted_web_sans_word_line_metrics_and_ceiling_isolation() {
        let line_h = |m: FontMetrics| m.ascent + m.descent + m.line_gap;

        // Deterministic mode must stay unchanged so the 49 hash harness baselines never drift.
        let mut det = FontManager::new_deterministic().unwrap();
        let det_roboto = det.resolve_font(Some("Roboto"), false, false).unwrap();
        let det_ubuntu = det.resolve_font(Some("Ubuntu"), false, false).unwrap();
        let det_roboto_m = det.word_line_metrics(det_roboto, 10.0).unwrap();
        let det_ubuntu_m = det.word_line_metrics(det_ubuntu, 10.0).unwrap();
        assert!(
            (line_h(det_roboto_m) - line_h(det_ubuntu_m)).abs() < 1e-6,
            "deterministic mode must not apply system-mode web sans line calibration"
        );

        // System-font mode calibrates substituted Roboto / Roboto Medium /
        // Source Sans Pro / Source Sans 3 / Poppins / Lato without touching
        // uncalibrated substitutes like Ubuntu.
        let mut sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let roboto_id = sys.resolve_font(Some("Roboto"), false, false).unwrap();
        let roboto_med_id = sys
            .resolve_font(Some("Roboto Medium"), false, false)
            .unwrap();
        let ssp_id = sys
            .resolve_font(Some("Source Sans Pro"), false, false)
            .unwrap();
        let ss3_id = sys
            .resolve_font(Some("Source Sans 3"), false, false)
            .unwrap();
        let poppins_id = sys.resolve_font(Some("Poppins"), false, false).unwrap();
        let lato_id = sys.resolve_font(Some("Lato"), false, false).unwrap();
        let ubuntu_id = sys.resolve_font(Some("Ubuntu"), false, false).unwrap();

        let roboto_m = sys.word_line_metrics(roboto_id, 10.0).unwrap();
        let roboto_med_m = sys.word_line_metrics(roboto_med_id, 10.0).unwrap();
        let ssp_m = sys.word_line_metrics(ssp_id, 10.0).unwrap();
        let ss3_m = sys.word_line_metrics(ss3_id, 10.0).unwrap();
        let poppins_m = sys.word_line_metrics(poppins_id, 10.0).unwrap();
        let lato_m = sys.word_line_metrics(lato_id, 10.0).unwrap();
        let ubuntu_m = sys.word_line_metrics(ubuntu_id, 10.0).unwrap();

        assert!(
            (roboto_m.ascent - 9.277_343_75).abs() < 0.01
                && (roboto_m.descent - 2.441_406_25).abs() < 0.01
                && roboto_m.line_gap.abs() < 1e-6,
            "Roboto calibrated components: {roboto_m:?}"
        );
        assert!(
            (roboto_med_m.ascent - roboto_m.ascent).abs() < 1e-6
                && (roboto_med_m.descent - roboto_m.descent).abs() < 1e-6
                && (roboto_med_m.line_gap - roboto_m.line_gap).abs() < 1e-6,
            "Roboto Medium must match Roboto calibrated components"
        );
        assert!(
            (ssp_m.ascent - 9.84).abs() < 0.01
                && (ssp_m.descent - 2.73).abs() < 0.01
                && ssp_m.line_gap.abs() < 1e-6,
            "Source Sans Pro calibrated components: {ssp_m:?}"
        );
        assert!(
            (line_h(ss3_m) - line_h(ssp_m)).abs() < 1e-6,
            "Source Sans 3 must match Source Sans Pro calibrated line height"
        );
        assert!(
            (poppins_m.ascent - 10.5).abs() < 0.01
                && (poppins_m.descent - 3.5).abs() < 0.01
                && (poppins_m.line_gap - 1.0).abs() < 0.01,
            "Poppins calibrated components (including 1.0 pt leading): {poppins_m:?}"
        );
        assert!(
            (lato_m.ascent - 9.87).abs() < 0.01
                && (lato_m.descent - 2.13).abs() < 0.01
                && lato_m.line_gap.abs() < 1e-6,
            "Lato calibrated components: {lato_m:?}"
        );
        assert!(
            (line_h(ubuntu_m) - line_h(det_ubuntu_m)).abs() < 1e-6,
            "Ubuntu must remain uncalibrated: {ubuntu_m:?}"
        );

        // Installed own-face Roboto (exact and weight-stripped) and installed
        // Source Sans 3 (matched through map_font_name for Source Sans Pro) must
        // keep their own SFNT metrics (win 2300+900 / 2048 = 15.625 pt at 10 pt).
        let mut installed_db = bundled_font_database();
        installed_db.load_font_data(synthetic_named_word_metric_font("Roboto"));
        installed_db.load_font_data(synthetic_named_word_metric_font("Source Sans 3"));
        let mut installed_sys = FontManager::from_base_database_with_mode(installed_db, true);
        for req in ["Roboto", "Roboto Medium", "Source Sans Pro"] {
            let id = installed_sys.resolve_font(Some(req), false, false).unwrap();
            let h = line_h(installed_sys.word_line_metrics(id, 10.0).unwrap());
            assert!(
                (h - 15.625).abs() < 0.01,
                "installed web sans face for '{req}' must keep its own 15.625 pt metrics, got {h}"
            );
        }

        // Explicit caller aliases, caller-supplied FontFiles, and embedded fonts
        // must never be overwritten by web-sans fallback calibration.
        let mut alias_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let caladea_id = alias_sys
            .resolve_font(Some("Caladea"), false, false)
            .unwrap();
        let caladea_h = line_h(alias_sys.word_line_metrics(caladea_id, 10.0).unwrap());
        assert!(alias_sys.set_caller_aliases(&[("Poppins".into(), "Caladea".into())]));
        for req in ["Poppins", "Poppins Medium"] {
            let id = alias_sys.resolve_font(Some(req), false, false).unwrap();
            let h = line_h(alias_sys.word_line_metrics(id, 10.0).unwrap());
            assert!(
                (h - caladea_h).abs() < 1e-6,
                "explicit caller alias for '{req}' must keep Caladea metrics ({caladea_h}), got {h}"
            );
        }

        let synth_bytes: Arc<[u8]> = Arc::from(synthetic_word_metric_font(0, false));
        let mut caller_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        assert!(caller_sys.load_additional_fonts(&[FontFile {
            family: "Poppins".into(),
            data: Arc::clone(&synth_bytes),
        }]));
        for req in ["Poppins", "Poppins Medium"] {
            let id = caller_sys.resolve_font(Some(req), false, false).unwrap();
            let h = line_h(caller_sys.word_line_metrics(id, 10.0).unwrap());
            assert!(
                (h - 15.625).abs() < 0.01,
                "caller-supplied FontFile for '{req}' must keep its own 15.625 pt metrics, got {h}"
            );
        }

        let mut embedded_sys =
            FontManager::from_base_database_with_mode(bundled_font_database(), true);
        assert!(
            embedded_sys
                .load_embedded_fonts(&[(vec!["Roboto".to_owned()], Arc::clone(&synth_bytes))])
                .unwrap()
        );
        for req in ["Roboto", "Roboto Medium"] {
            let id = embedded_sys.resolve_font(Some(req), false, false).unwrap();
            let h = line_h(embedded_sys.word_line_metrics(id, 10.0).unwrap());
            assert!(
                (h - 15.625).abs() < 0.01,
                "embedded font for '{req}' must keep its own 15.625 pt metrics, got {h}"
            );
        }

        // At the 256-entry alias-cache ceiling, families sharing the same
        // physical substitute db_id must stay isolated by calibrated_line_family.
        let mut ceil_sys = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let first_ubuntu = ceil_sys.resolve_font(Some("Ubuntu"), false, false).unwrap();
        let first_ssp = ceil_sys
            .resolve_font(Some("Source Sans Pro"), false, false)
            .unwrap();
        for i in 0..RESOLUTION_CACHE_MAX_ENTRIES {
            let synthetic = format!("MissingWebSansFill{i}");
            let _ = ceil_sys
                .resolve_font(Some(&synthetic), false, false)
                .unwrap();
        }
        assert!(ceil_sys.cache.len() >= RESOLUTION_CACHE_MAX_ENTRIES);

        let ceil_roboto = ceil_sys.resolve_font(Some("Roboto"), false, false).unwrap();
        let ceil_lato = ceil_sys.resolve_font(Some("Lato"), false, false).unwrap();
        assert_ne!(
            ceil_roboto, first_ubuntu,
            "Roboto must not reuse Ubuntu's uncalibrated LoadedFont at the cache ceiling"
        );
        assert_ne!(
            ceil_lato, first_ssp,
            "Lato must not reuse Source Sans Pro's calibrated LoadedFont at the cache ceiling"
        );
        let ceil_roboto_h = line_h(ceil_sys.word_line_metrics(ceil_roboto, 10.0).unwrap());
        let ceil_lato_h = line_h(ceil_sys.word_line_metrics(ceil_lato, 10.0).unwrap());
        assert!(
            (ceil_roboto_h - 11.718_75).abs() < 0.01,
            "ceiling Roboto line height: {ceil_roboto_h}"
        );
        assert!(
            (ceil_lato_h - 12.0).abs() < 0.01,
            "ceiling Lato line height: {ceil_lato_h}"
        );
    }

    #[test]
    fn fx583_hiragino_mincho_truetype_cjk_serif_fallback() {
        for family in [
            "HiraMinProN-W3",
            "HiraMinProN-W6",
            "Hiragino Mincho ProN",
            "Hiragino Mincho ProN W3",
            "Hiragino Mincho ProN W6",
            "ヒラギノ明朝 ProN",
            "ヒラギノ明朝 ProN W3",
            "ヒラギノ明朝 ProN W6",
            "Mincho",
        ] {
            let mapped = map_font_name(family);
            assert_eq!(
                mapped,
                &["Yu Mincho", "MS Mincho", "Songti SC", "STSong"],
                "Hiragino Mincho / Mincho '{family}' must map to TrueType CJK serif faces"
            );
        }
        assert!(BROAD_COVERAGE_FAMILIES.contains(&"MS Mincho"));
        assert!(BROAD_COVERAGE_FAMILIES.contains(&"Yu Mincho"));

        // Verify FontManager resolves HiraMinProN-W3 / Mincho to a registered
        // TrueType Yu Mincho / MS Mincho face in system-font mode.
        let mut tt_db = bundled_font_database();
        tt_db.load_font_data(synthetic_named_word_metric_font("Yu Mincho"));
        let mut tt_fm = FontManager::from_base_database_with_mode(tt_db, true);
        for req in ["HiraMinProN-W3", "Hiragino Mincho ProN", "Mincho"] {
            let fid = tt_fm.resolve_font(Some(req), false, false).unwrap();
            assert_eq!(
                tt_fm.get_font(fid).unwrap().family,
                "Yu Mincho",
                "'{req}' must resolve to TrueType Yu Mincho"
            );
        }

        // On macOS system-font mode where `/System/Library/Fonts/ヒラギノ明朝 ProN.ttc`
        // is CFF (OTTO, no glyf table), direct requests for `"Hiragino Mincho ProN"`
        // and `"ヒラギノ明朝 ProN"` must bypass CFF and resolve to a TrueType face.
        #[cfg(all(target_os = "macos", feature = "system-fonts"))]
        {
            let mut word_fm = FontManager::new_for_word();
            word_fm.set_document_font_alternates(&[(
                "MissingMinchoAlias".to_owned(),
                "Hiragino Mincho ProN".to_owned(),
            )]);
            for req in [
                "Hiragino Mincho ProN",
                "ヒラギノ明朝 ProN",
                "HiraMinProN-W3",
                "Mincho",
                "MissingMinchoAlias",
            ] {
                let fid = word_fm.resolve_font(Some(req), false, false).unwrap();
                let loaded = word_fm.get_font(fid).unwrap();
                let face = ttf_parser::Face::parse(&loaded.data, loaded.face_index).unwrap();
                assert!(
                    face.tables().glyf.is_some(),
                    "'{req}' resolved to '{}' which lacks a TrueType glyf table (CFF incompatible with /FontFile2)",
                    loaded.family
                );
                assert!(
                    matches!(
                        loaded.family.as_str(),
                        "Yu Mincho" | "MS Mincho" | "Songti SC" | "STSong"
                    ),
                    "'{req}' must resolve to a TrueType CJK serif family, got '{}'",
                    loaded.family
                );
            }
        }
    }

    #[test]
    fn fx585_open_sans_noto_sans_and_dm_sans_web_sans_calibration() {
        let mut sys_fm = FontManager::from_base_database_with_mode(bundled_font_database(), true);
        let mut det_fm = FontManager::new_deterministic().unwrap();

        for (req, expected_ratio) in [
            ("Open Sans", 2789.0 / 2048.0),
            ("DM Sans", 1302.0 / 1000.0),
            ("DM Sans Medium", 1302.0 / 1000.0),
        ] {
            let fid = sys_fm.resolve_font(Some(req), false, false).unwrap();
            let wm = sys_fm.word_line_metrics(fid, 10.0).unwrap();
            let ratio = (wm.ascent + wm.descent + wm.line_gap) / 10.0;
            assert!(
                (ratio - expected_ratio).abs() < 0.015,
                "system-mode '{req}' must use calibrated WordLineUnits ratio {expected_ratio:.4}, got {ratio:.4}"
            );

            // Deterministic mode keeps uncalibrated bundled metrics.
            let det_fid = det_fm.resolve_font(Some(req), false, false).unwrap();
            let det_wm = det_fm.word_line_metrics(det_fid, 10.0).unwrap();
            let det_ratio = (det_wm.ascent + det_wm.descent + det_wm.line_gap) / 10.0;
            assert!(
                det_ratio < 1.26,
                "deterministic mode '{req}' must retain uncalibrated bundled metrics, got {det_ratio:.4}"
            );
        }

        // Negative controls: Noto Sans (Word uses 1.153 em matching Arial), Noto Sans Symbols,
        // Inter, and Ubuntu must NOT trigger web-sans pitch override.
        assert_eq!(substituted_web_sans_key("Noto Sans"), None);
        assert_eq!(substituted_web_sans_key("Noto Sans Symbols"), None);
        assert_eq!(substituted_web_sans_key("Inter"), None);
        assert_eq!(substituted_web_sans_key("Ubuntu"), None);

        // D3: DM Sans is protected from Times New Roman altName hijacking and classified as sans.
        assert!(is_sans_serif_family_name("DM Sans"));
        sys_fm
            .set_document_font_alternates(&[("DM Sans".to_owned(), "Times New Roman".to_owned())]);
        let dm_fid = sys_fm.resolve_font(Some("DM Sans"), false, false).unwrap();
        let dm_fam = sys_fm.get_font(dm_fid).unwrap().family.as_str();
        assert!(
            !dm_fam.contains("Serif") && !dm_fam.contains("Times"),
            "DM Sans must reject Times New Roman altName override, got '{dm_fam}'"
        );
    }
}
