//! Font subsetting and ToUnicode CMap generation for PDF embedding.

use std::cell::OnceCell;
use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet, HashMap};

use oxml_layout::{FontData, FontId, LayoutResult, PositionedElement, walk};
use pdf_writer::types::{SystemInfo, UnicodeCmap};
use pdf_writer::{Name, Str};
use subsetter::GlyphRemapper;
use ttf_parser::gsub::SubstitutionSubtable;
use ttf_parser::opentype_layout::Coverage;

/// Per-font glyph usage collected across all pages.
pub(crate) struct FontUsage {
    /// Mapping from original glyph ID to the Unicode text it draws.
    ///
    /// A ligature draws several characters with one glyph, so the text is a
    /// string. The CMap holds one entry per glyph for the whole font, so when
    /// runs pair one glyph with different text, the strongest pairing wins,
    /// and the first one seen among equals.
    ///
    /// Ordered by glyph ID, because this map is iterated to emit the ToUnicode
    /// CMap. A hashed order put the same pairs in a different order on every
    /// run, which made the written PDF differ from itself byte for byte.
    pub glyph_to_unicode: BTreeMap<u16, (Pairing, String)>,
    /// Every glyph a run draws. Each declares its width, including a glyph
    /// that carries no text of its own.
    pub drawn_glyphs: BTreeSet<u16>,
    /// The GlyphRemapper for subsetting.
    pub remapper: GlyphRemapper,
}

/// Collected font info ready for PDF embedding.
pub(crate) struct PreparedFont {
    pub font_data: FontData,
    pub subset_bytes: Vec<u8>,
    pub remapper: GlyphRemapper,
    pub cmap_bytes: Vec<u8>,
    pub widths: Vec<(u16, f64)>, // (new_gid, width_in_font_units)
    /// Dense table indexed by `new_gid`, precomputed once per font so text-run
    /// emission does not rebuild a `HashMap<u16, f64>` on every run.
    pub width_by_new_gid: Vec<f64>,
}

impl FontUsage {
    /// Subset a drawn glyph, declare its width, and map it to its text unless
    /// another run paired it more strongly.
    fn draw(&mut self, glyph: u16, text: Option<(Pairing, String)>) {
        self.remapper.remap(glyph);
        self.drawn_glyphs.insert(glyph);
        let Some((pairing, text)) = text else {
            return;
        };
        match self.glyph_to_unicode.entry(glyph) {
            Entry::Vacant(entry) => {
                entry.insert((pairing, text));
            }
            Entry::Occupied(mut entry) if entry.get().0 < pairing => {
                entry.insert((pairing, text));
            }
            Entry::Occupied(_) => {}
        }
    }
}

/// How strongly a glyph was paired with the text it draws, weakest first.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Pairing {
    /// A glyph of a rich run that draws none of its cluster's characters by
    /// itself, such as the dots an Arabic font draws apart from their letter.
    /// It repeats the cluster's text, which the run's `ActualText` covers, so
    /// that every glyph of a rich run maps to Unicode.
    Shared,
    /// The first of several glyphs that draw some characters between them
    /// in no order the font explains. It carries all of those characters.
    Group,
    /// Paired by position among as many unexplained glyphs as characters.
    Position,
    /// The one glyph left to draw the characters of its group that no other
    /// glyph explains.
    Whole,
    /// The glyph the font's cmap gives the character.
    Nominal,
    /// The glyph a GSUB ligature joins the glyphs of several characters into.
    /// It outranks the cmap because one glyph can be both. Carlito draws "fi"
    /// and U+FB01 with one glyph, and one literal U+FB01 must not turn every
    /// "fi" of the document into U+FB01.
    Ligature,
}

/// What a font says about the glyphs a run draws.
struct FontGlyphs<'a> {
    face: Option<ttf_parser::Face<'a>>,
    /// Each ligature glyph, with the glyph sequences GSUB joins into it.
    /// Computed lazily on the first non-nominal glyph so fonts without
    /// ligature runs skip scanning GSUB subtables.
    ligatures: OnceCell<HashMap<u16, Vec<Vec<u16>>>>,
}

impl<'a> FontGlyphs<'a> {
    fn new(font: Option<&'a FontData>) -> Self {
        let face = font.and_then(|font| ttf_parser::Face::parse(&font.data, font.face_index).ok());
        Self {
            face,
            ligatures: OnceCell::new(),
        }
    }

    fn ligature_map(&self) -> &HashMap<u16, Vec<Vec<u16>>> {
        self.ligatures.get_or_init(|| {
            self.face
                .as_ref()
                .map(ligature_components)
                .unwrap_or_default()
        })
    }

    /// The glyph the cmap gives each character, `.notdef` for a character
    /// the font lacks, which is also what the shaper draws for it.
    fn nominal_glyphs(&self, characters: &[char]) -> Vec<Option<u16>> {
        characters
            .iter()
            .map(|&character| {
                let face = self.face.as_ref()?;
                Some(face.glyph_index(character).map_or(0, |glyph| glyph.0))
            })
            .collect()
    }

    /// How many characters, from the start of `nominal`, the glyph draws when
    /// it is the cmap glyph of the first or a GSUB ligature of the first few.
    fn explain(&self, glyph: u16, nominal: &[Option<u16>]) -> Option<(usize, Pairing)> {
        if nominal.first() == Some(&Some(glyph)) {
            return Some((1, Pairing::Nominal));
        }
        let length = self.ligature_length(glyph, nominal, 2)?;
        Some((length, Pairing::Ligature))
    }

    fn ligature_length(&self, glyph: u16, nominal: &[Option<u16>], depth: u8) -> Option<usize> {
        let sequences = self.ligature_map().get(&glyph)?;
        sequences
            .iter()
            .filter_map(|components| {
                let mut length = 0;
                for &component in components {
                    let rest = &nominal[length..];
                    if rest.first() == Some(&Some(component)) {
                        length += 1;
                    } else if depth > 0 {
                        length += self.ligature_length(component, rest, depth - 1)?;
                    } else {
                        return None;
                    }
                }
                Some(length)
            })
            .max()
    }
}

/// Every ligature glyph of the font's GSUB table, with the glyph sequences
/// it replaces.
fn ligature_components(face: &ttf_parser::Face<'_>) -> HashMap<u16, Vec<Vec<u16>>> {
    let mut ligatures: HashMap<u16, Vec<Vec<u16>>> = HashMap::new();
    let Some(gsub) = face.tables().gsub else {
        return ligatures;
    };
    for lookup in gsub.lookups {
        for subtable in lookup.subtables.into_iter::<SubstitutionSubtable>() {
            let SubstitutionSubtable::Ligature(table) = subtable else {
                continue;
            };
            let first_glyphs: Vec<ttf_parser::GlyphId> = match table.coverage {
                Coverage::Format1 { glyphs } => glyphs.into_iter().collect(),
                Coverage::Format2 { records } => records
                    .into_iter()
                    .flat_map(|record| record.start.0..=record.end.0)
                    .map(ttf_parser::GlyphId)
                    .collect(),
            };
            for first in first_glyphs {
                let Some(set) = table
                    .coverage
                    .get(first)
                    .and_then(|index| table.ligature_sets.get(index))
                else {
                    continue;
                };
                for ligature in set {
                    let mut components = vec![first.0];
                    components.extend(ligature.components.into_iter().map(|glyph| glyph.0));
                    ligatures
                        .entry(ligature.glyph.0)
                        .or_default()
                        .push(components);
                }
            }
        }
    }
    ligatures
}

/// How far past an unexplained glyph the pairing looks for the next glyph the
/// font explains. A ligature or a cluster spans a few characters, and the
/// bound keeps a run the font explains nowhere linear.
const RESYNC_WINDOW: usize = 16;

/// Pair each glyph of a plain run with the characters it draws.
///
/// A plain run carries its glyphs and its text but not the shaper's clusters,
/// and a ligature draws several characters with one glyph, so pairing them by
/// index shifts every later glyph. The pairing is rebuilt from the font
/// instead. A glyph draws the next character when the cmap gives it that
/// character, and the next few when GSUB joins their glyphs into it. Glyphs
/// the font explains neither way share the characters up to the next glyph
/// it does explain. When there is none within `RESYNC_WINDOW`, an unexplained
/// glyph takes one character by position. A plain run has no `ActualText`, so
/// a glyph that draws none of its group's characters by itself gets no text
/// rather than repeat a character another glyph carries, and so does a glyph
/// left after the last character.
fn pair_plain_run(
    characters: &[char],
    glyphs: &[u16],
    font: &FontGlyphs<'_>,
) -> Vec<Option<(Pairing, String)>> {
    let nominal = font.nominal_glyphs(characters);
    let mut texts = vec![None; glyphs.len()];
    let (mut char_at, mut glyph_at) = (0, 0);
    while char_at < characters.len() && glyph_at < glyphs.len() {
        if let Some((length, pairing)) = font.explain(glyphs[glyph_at], &nominal[char_at..]) {
            let text = characters[char_at..char_at + length].iter().collect();
            texts[glyph_at] = Some((pairing, text));
            char_at += length;
            glyph_at += 1;
            continue;
        }

        let char_limit = characters.len().min(char_at + 1 + RESYNC_WINDOW);
        let glyph_limit = glyphs.len().min(glyph_at + 1 + RESYNC_WINDOW);
        let next_explained = (glyph_at + 1..glyph_limit).find_map(|glyph_end| {
            (char_at + 1..char_limit)
                .find(|&char_end| {
                    font.explain(glyphs[glyph_end], &nominal[char_end..])
                        .is_some()
                })
                .map(|char_end| (char_end, glyph_end))
        });
        let (char_end, glyph_end) = match next_explained {
            Some(end) => end,
            None if characters.len() - char_at <= RESYNC_WINDOW
                && glyphs.len() - glyph_at <= RESYNC_WINDOW =>
            {
                (characters.len(), glyphs.len())
            }
            None => {
                texts[glyph_at] = Some((Pairing::Position, characters[char_at].to_string()));
                char_at += 1;
                glyph_at += 1;
                continue;
            }
        };
        let group = pair_group(
            &characters[char_at..char_end],
            &glyphs[glyph_at..glyph_end],
            &nominal[char_at..char_end],
            font,
        );
        texts.splice(glyph_at..glyph_end, group);
        char_at = char_end;
        glyph_at = glyph_end;
    }
    texts
}

/// Pair the glyphs of a group with the characters they draw between them,
/// such as one shaping cluster, in which glyph order need not follow text
/// order.
///
/// A glyph the font explains draws the characters it explains, when no other
/// glyph of the group has taken them. The characters left over go to the one
/// glyph left over, or pair with the glyphs left over by position when they
/// are as many. Otherwise the first glyph left over carries them all, so that
/// none is lost. A glyph still without text draws none of the characters by
/// itself and gets no text, so that no character is paired twice.
fn pair_group(
    characters: &[char],
    glyphs: &[u16],
    nominal: &[Option<u16>],
    font: &FontGlyphs<'_>,
) -> Vec<Option<(Pairing, String)>> {
    let mut texts = vec![None; glyphs.len()];
    let mut claimed = vec![false; characters.len()];
    for (text, &glyph) in texts.iter_mut().zip(glyphs) {
        let explained = (0..characters.len()).find_map(|start| {
            let (length, pairing) = font.explain(glyph, &nominal[start..])?;
            let range = start..start + length;
            claimed[range.clone()]
                .iter()
                .all(|taken| !taken)
                .then_some((range, pairing))
        });
        if let Some((range, pairing)) = explained {
            claimed[range.clone()].fill(true);
            *text = Some((pairing, characters[range].iter().collect()));
        }
    }
    let rest_characters = characters
        .iter()
        .zip(&claimed)
        .filter(|(_, claimed)| !**claimed)
        .map(|(character, _)| *character)
        .collect::<Vec<_>>();
    let rest_glyphs = (0..glyphs.len())
        .filter(|&index| texts[index].is_none())
        .collect::<Vec<_>>();
    match rest_glyphs.as_slice() {
        _ if rest_characters.is_empty() => {}
        [] => {}
        [only] => texts[*only] = Some((Pairing::Whole, rest_characters.into_iter().collect())),
        rest if rest.len() == rest_characters.len() => {
            for (&index, character) in rest.iter().zip(rest_characters) {
                texts[index] = Some((Pairing::Position, character.to_string()));
            }
        }
        [first, ..] => {
            texts[*first] = Some((Pairing::Group, rest_characters.into_iter().collect()));
        }
    }
    texts
}

fn font_glyphs<'f, 'a>(
    fonts: &'f mut HashMap<FontId, FontGlyphs<'a>>,
    layout: &'a LayoutResult,
    font_id: FontId,
) -> &'f FontGlyphs<'a> {
    fonts
        .entry(font_id)
        .or_insert_with(|| FontGlyphs::new(layout.fonts.iter().find(|font| font.id == font_id)))
}

/// Collect glyph usage across all pages for each font.
pub(crate) fn collect_glyph_usage(layout: &LayoutResult) -> HashMap<FontId, FontUsage> {
    let mut usage: HashMap<FontId, FontUsage> = HashMap::new();
    let mut fonts: HashMap<FontId, FontGlyphs<'_>> = HashMap::new();

    for page in &layout.pages {
        walk(&page.elements, &mut |element, _| {
            if let PositionedElement::Text(run) = element
                && !(run.text.is_empty() && run.glyph_ids.is_empty())
            {
                let entry = usage.entry(run.font_id).or_insert_with(|| FontUsage {
                    glyph_to_unicode: BTreeMap::new(),
                    drawn_glyphs: BTreeSet::new(),
                    remapper: GlyphRemapper::new(),
                });

                // Map glyph IDs to the characters each one draws
                let chars: Vec<char> = run.text.chars().collect();
                let font = font_glyphs(&mut fonts, layout, run.font_id);
                let texts = pair_plain_run(&chars, &run.glyph_ids, font);
                for (&gid, text) in run.glyph_ids.iter().zip(texts) {
                    entry.draw(gid, text);
                }
            }
            if let PositionedElement::MultilingualText(run) = element
                && !(run.logical_text.is_empty() && run.glyph_ids.is_empty())
                && run.is_valid()
            {
                let entry = usage.entry(run.font_id).or_insert_with(|| FontUsage {
                    glyph_to_unicode: BTreeMap::new(),
                    drawn_glyphs: BTreeSet::new(),
                    remapper: GlyphRemapper::new(),
                });
                let chars = run.logical_text.chars().collect::<Vec<_>>();
                let font = font_glyphs(&mut fonts, layout, run.font_id);
                for cluster in &run.clusters {
                    let characters =
                        chars.get(cluster.char_start as usize..cluster.char_end as usize);
                    let glyphs = run
                        .glyph_ids
                        .get(cluster.glyph_start as usize..cluster.glyph_end as usize);
                    let (Some(characters), Some(glyphs)) = (characters, glyphs) else {
                        continue;
                    };
                    let nominal = font.nominal_glyphs(characters);
                    let texts = pair_group(characters, glyphs, &nominal, font);
                    // The run's ActualText carries its text, so a glyph that
                    // draws none of the cluster's characters by itself repeats
                    // them all, and every glyph of the run maps to Unicode.
                    let cluster_text = characters.iter().collect::<String>();
                    for (&gid, text) in glyphs.iter().zip(texts) {
                        let text = text.unwrap_or_else(|| (Pairing::Shared, cluster_text.clone()));
                        entry.draw(gid, Some(text));
                    }
                }
            }
        });
    }

    usage
}

/// Apply the exact selected face coordinates, refusing malformed metadata.
pub(crate) fn instanced_face(font: &FontData) -> Option<ttf_parser::Face<'_>> {
    let mut face = ttf_parser::Face::parse(&font.data, font.face_index).ok()?;
    for (tag, value) in &font.variations {
        if !value.is_finite() {
            return None;
        }
        face.set_variation(ttf_parser::Tag::from_bytes(tag), *value)?;
    }
    Some(face)
}

/// Prepare every contributing font before any PDF output is allocated.
/// Loaded but unused faces are deliberately excluded from this operation.
pub(crate) fn prepare_fonts(
    layout: &LayoutResult,
) -> Result<BTreeMap<FontId, PreparedFont>, crate::PdfError> {
    let mut usage = collect_glyph_usage(layout)
        .into_iter()
        .collect::<BTreeMap<_, _>>();
    let fonts = layout
        .fonts
        .iter()
        .map(|font| (font.id, font))
        .collect::<HashMap<_, _>>();
    let window = crate::two_job_window();
    let mut prepared = BTreeMap::new();
    let mut jobs = usage.iter_mut();
    while let Some((&id, usage)) = jobs.next() {
        // A pair takes the next distinct value loan in BTree order. The
        // iterator advances again only after both outcomes are consumed.
        let later = if window { jobs.next() } else { None };
        let Some((&later_id, later_usage)) = later else {
            prepared.insert(id, prepare_job(&fonts, id, usage)?);
            #[cfg(test)]
            crate::fx305_consumed("font", id.0 as usize);
            continue;
        };
        match prepare_pair(&fonts, (id, &mut *usage), (later_id, &mut *later_usage)) {
            Some((earlier, later)) => {
                prepared.insert(id, earlier?);
                #[cfg(test)]
                crate::fx305_consumed("font", id.0 as usize);
                let later = later.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
                prepared.insert(later_id, later?);
            }
            None => {
                // Worker creation failed before either job started.
                prepared.insert(id, prepare_job(&fonts, id, usage)?);
                #[cfg(test)]
                crate::fx305_consumed("font", id.0 as usize);
                prepared.insert(later_id, prepare_job(&fonts, later_id, later_usage)?);
            }
        }
        #[cfg(test)]
        crate::fx305_consumed("font", later_id.0 as usize);
    }
    Ok(prepared)
}

/// One font's actual source lookup and complete preparation.
fn prepare_job(
    fonts: &HashMap<FontId, &FontData>,
    id: FontId,
    usage: &mut FontUsage,
) -> Result<PreparedFont, crate::PdfError> {
    #[cfg(test)]
    let job = crate::fx305_job("font", id.0 as usize);
    let source = fonts
        .get(&id)
        .ok_or(crate::PdfError::MissingEmbeddedFont { font_id: id.0 })?;
    let font = prepare_font(source, usage)
        .ok_or(crate::PdfError::MissingEmbeddedFont { font_id: id.0 })?;
    #[cfg(test)]
    job.done(
        font.subset_bytes.capacity()
            + font.cmap_bytes.capacity()
            + font.widths.capacity() * std::mem::size_of::<(u16, f64)>()
            + font.width_by_new_gid.capacity() * std::mem::size_of::<f64>(),
    );
    Ok(font)
}

/// Prepare two fonts, the later on the one worker and the earlier on the
/// caller, each with its own exclusive usage loan.
///
/// `None` means the worker was not created and neither job started. An
/// earlier panic resumes only after the join. The later outcome stays captured
/// until the caller has consumed the earlier one.
#[cfg(all(feature = "parallel", not(target_arch = "wasm32")))]
#[allow(clippy::type_complexity)]
fn prepare_pair(
    fonts: &HashMap<FontId, &FontData>,
    earlier: (FontId, &mut FontUsage),
    later: (FontId, &mut FontUsage),
) -> Option<(
    Result<PreparedFont, crate::PdfError>,
    std::thread::Result<Result<PreparedFont, crate::PdfError>>,
)> {
    #[cfg(test)]
    let probe = crate::fx305_pair_probe();
    let (earlier, later) = std::thread::scope(|scope| {
        let (later_id, later_usage) = later;
        let worker = crate::worker_builder()?
            .spawn_scoped(scope, move || {
                #[cfg(test)]
                let _probe = crate::fx305_install_worker(probe);
                prepare_job(fonts, later_id, later_usage)
            })
            .ok()?;
        let (earlier_id, earlier_usage) = earlier;
        let earlier = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            prepare_job(fonts, earlier_id, earlier_usage)
        }));
        Some((earlier, worker.join()))
    })?;
    let earlier = earlier.unwrap_or_else(|payload| std::panic::resume_unwind(payload));
    Some((earlier, later))
}

#[cfg(not(all(feature = "parallel", not(target_arch = "wasm32"))))]
#[allow(clippy::type_complexity)]
fn prepare_pair(
    _: &HashMap<FontId, &FontData>,
    _: (FontId, &mut FontUsage),
    _: (FontId, &mut FontUsage),
) -> Option<(
    Result<PreparedFont, crate::PdfError>,
    std::thread::Result<Result<PreparedFont, crate::PdfError>>,
)> {
    None
}

/// A complete static TrueType face with its independently addressable field glyphs.
pub(crate) struct FieldFont {
    pub data: FontData,
    pub postscript_name: String,
    pub codes: BTreeMap<char, u16>,
    pub widths: Vec<f32>,
    pub cid_to_gid: Vec<u8>,
    alternates: BTreeMap<(u16, String), u16>,
}

impl FieldFont {
    pub fn new(data: &FontData) -> Option<Self> {
        if data.face_index != 0
            || !data.variations.is_empty()
            || data.synthetic_bold
            || data.synthetic_italic
            || data.data.get(..4)? != [0, 1, 0, 0]
        {
            return None;
        }
        let face = ttf_parser::Face::parse(&data.data, 0).ok()?;
        let postscript_name = face
            .names()
            .into_iter()
            .filter(|name| name.name_id == ttf_parser::name_id::POST_SCRIPT_NAME)
            .find_map(|name| {
                name.to_string()
                    .or_else(|| {
                        name.name
                            .is_ascii()
                            .then(|| String::from_utf8_lossy(name.name).into_owned())
                    })
                    .filter(|name| !name.trim().is_empty())
            })?;

        if face.is_variable()
            || !face.is_outline_embedding_allowed()
            || !matches!(
                face.permissions(),
                Some(ttf_parser::Permissions::Installable | ttf_parser::Permissions::Editable)
            )
        {
            return None;
        }
        let mut coverage = BTreeSet::new();
        let mut oversized = false;
        for table in face
            .tables()
            .cmap?
            .subtables
            .into_iter()
            .filter(|table| table.is_unicode())
        {
            table.codepoints(|code| {
                if let Some(ch) = char::from_u32(code).filter(|ch| !ch.is_control()) {
                    if coverage.len() < u16::MAX as usize {
                        coverage.insert(ch);
                    } else if !coverage.contains(&ch) {
                        oversized = true;
                    }
                }
            });
        }
        if oversized {
            return None;
        }
        let scale = 1000.0 / f32::from(face.units_per_em());
        let mut codes = BTreeMap::new();
        let mut widths = Vec::new();
        let mut cid_to_gid = vec![0, 0];
        for ch in coverage {
            let Some(glyph) = face.glyph_index(ch) else {
                continue;
            };
            let width = face.glyph_hor_advance(glyph)?;
            let cid = u16::try_from(widths.len() + 1).ok()?;
            codes.insert(ch, cid);
            widths.push(f32::from(width) * scale);
            cid_to_gid.extend_from_slice(&glyph.0.to_be_bytes());
        }
        if codes.is_empty() {
            return None;
        }
        Some(Self {
            data: data.clone(),
            postscript_name,
            codes,
            widths,
            cid_to_gid,
            alternates: BTreeMap::new(),
        })
    }

    /// Resolve one glyph from the actual shaped appearance without changing
    /// the existing full-font codes used for field input.
    pub fn appearance_code(&mut self, glyph: u16, logical: &str) -> Option<u16> {
        if glyph == 0 || logical.is_empty() {
            return None;
        }
        let mut chars = logical.chars();
        if let (Some(ch), None) = (chars.next(), chars.next())
            && let Some(&cid) = self.codes.get(&ch)
        {
            let offset = usize::from(cid) * 2;
            if self.cid_to_gid.get(offset..offset + 2) == Some(&glyph.to_be_bytes()) {
                return Some(cid);
            }
        }
        let pair = (glyph, logical.to_owned());
        if let Some(&cid) = self.alternates.get(&pair) {
            return Some(cid);
        }
        let face = ttf_parser::Face::parse(&self.data.data, 0).ok()?;
        let width = face.glyph_hor_advance(ttf_parser::GlyphId(glyph))?;
        let cid = u16::try_from(self.widths.len() + 1).ok()?;
        self.widths
            .push(f32::from(width) * (1000.0 / f32::from(face.units_per_em())));
        self.cid_to_gid.extend_from_slice(&glyph.to_be_bytes());
        self.alternates.insert(pair, cid);
        Some(cid)
    }

    pub fn unicode_cmap(&self) -> Vec<u8> {
        let mut cmap = UnicodeCmap::new(
            Name(b"Adobe"),
            SystemInfo {
                registry: Str(b"Adobe"),
                ordering: Str(b"Identity"),
                supplement: 0,
            },
        );
        for (&ch, &cid) in &self.codes {
            cmap.pair(cid, ch);
        }
        for ((_, logical), &cid) in &self.alternates {
            cmap.pair_with_multiple(cid, logical.chars());
        }
        cmap.finish().to_vec()
    }
}

/// Subset a font and prepare it for PDF embedding.
pub(crate) fn prepare_font(font_data: &FontData, usage: &mut FontUsage) -> Option<PreparedFont> {
    // Subset the font
    instanced_face(font_data)?;
    let coordinates = font_data
        .variations
        .iter()
        .map(|(tag, value)| (subsetter::Tag::new(tag), *value))
        .collect::<Vec<_>>();
    let subset_bytes = if coordinates.is_empty() {
        subsetter::subset(&font_data.data, font_data.face_index, &usage.remapper).ok()?
    } else {
        subsetter::subset_with_variations(
            &font_data.data,
            font_data.face_index,
            &coordinates,
            &usage.remapper,
        )
        .ok()?
    };

    // Build ToUnicode CMap
    let mut cmap = UnicodeCmap::new(
        Name(b"Adobe"),
        SystemInfo {
            registry: Str(b"Adobe"),
            ordering: Str(b"Identity"),
            supplement: 0,
        },
    );
    for (&old_gid, (_, text)) in &usage.glyph_to_unicode {
        if let Some(new_gid) = usage.remapper.get(old_gid) {
            cmap.pair_with_multiple(new_gid, text.chars());
        }
    }
    let cmap_bytes = cmap.finish().to_vec();

    // Compute glyph widths from the original font for the CID widths array.
    // We need to parse the font to get per-glyph advance widths.
    let widths = compute_glyph_widths(font_data, usage);
    let width_by_new_gid = build_width_by_new_gid(&widths);

    Some(PreparedFont {
        font_data: font_data.clone(),
        subset_bytes,
        remapper: usage.remapper.clone(),
        cmap_bytes,
        widths,
        width_by_new_gid,
    })
}

pub(crate) fn build_width_by_new_gid(widths: &[(u16, f64)]) -> Vec<f64> {
    let Some(max_gid) = widths.iter().map(|&(gid, _)| gid).max() else {
        return Vec::new();
    };
    let mut table = vec![0.0; usize::from(max_gid) + 1];
    for &(gid, width) in widths {
        table[usize::from(gid)] = width;
    }
    table
}

/// Compute per-glyph widths in font design units (1000 units = 1 em).
fn compute_glyph_widths(font_data: &FontData, usage: &FontUsage) -> Vec<(u16, f64)> {
    let mut widths = Vec::new();

    let Some(face) = instanced_face(font_data) else {
        return widths;
    };

    let units_per_em = face.units_per_em() as f64;
    let scale = 1000.0 / units_per_em;

    for &old_gid in &usage.drawn_glyphs {
        if let Some(new_gid) = usage.remapper.get(old_gid) {
            let advance = face
                .glyph_hor_advance(ttf_parser::GlyphId(old_gid))
                .unwrap_or(0) as f64;
            widths.push((new_gid, advance * scale));
        }
    }

    // Also include glyphs that may not have unicode mapping but were remapped
    // (e.g. .notdef glyph 0 is always included by subsetter)

    widths.sort_by_key(|&(gid, _)| gid);
    widths
}

/// Get font metrics from raw font data for the font descriptor.
pub(crate) struct FontMetricsInfo {
    pub ascent: f64,
    pub descent: f64,
    pub cap_height: f64,
    pub bbox: [f64; 4],
    pub italic_angle: f64,
    pub stem_v: f64,
}

pub(crate) fn get_font_metrics(font_data: &FontData) -> Option<FontMetricsInfo> {
    let face = instanced_face(font_data)?;
    let units_per_em = face.units_per_em() as f64;
    let scale = 1000.0 / units_per_em;

    let ascent = face.ascender() as f64 * scale;
    let descent = face.descender() as f64 * scale;
    let cap_height = match face.capital_height() {
        Some(h) => h as f64 * scale,
        None => ascent,
    };
    let italic_angle = face.italic_angle() as f64;

    let bbox = face.global_bounding_box();
    let bbox = [
        bbox.x_min as f64 * scale,
        bbox.y_min as f64 * scale,
        bbox.x_max as f64 * scale,
        bbox.y_max as f64 * scale,
    ];

    // Approximate stem_v from weight class
    let stem_v = if font_data.bold { 120.0 } else { 80.0 };

    Some(FontMetricsInfo {
        ascent,
        descent,
        cap_height,
        bbox,
        italic_angle,
        stem_v,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use oxml_layout::{
        Color, FontManager, GlyphRun, MultilingualGlyphRun, PageFrame, Point, TextDirection,
        TextSegment,
    };

    #[test]
    fn fx195_variable_bold_subset_embeds_independent_static_outline_and_width() {
        let mut fonts = FontManager::new_with_fonts(vec![(
            "FX195 Thai".into(),
            include_bytes!("../../oxml-layout/fonts/NotoSansThai.ttf").to_vec(),
        )]);
        let id = fonts.resolve_font(Some("FX195 Thai"), true, false).unwrap();
        let data = fonts.font_data(id).unwrap();
        let mut usage = FontUsage {
            glyph_to_unicode: BTreeMap::new(),
            drawn_glyphs: BTreeSet::new(),
            remapper: GlyphRemapper::new(),
        };
        // The independent static700 oracle has advance637 and bounds
        // [22,-10,567,561]. Its subset glyph IDs differ from the source.
        let source_face = ttf_parser::Face::parse(&data.data, data.face_index).unwrap();
        let source_gid = source_face.glyph_index('ภ').unwrap().0;
        usage.draw(source_gid, Some((Pairing::Nominal, "ภ".into())));
        let prepared = prepare_font(&data, &mut usage).unwrap();
        let subset = ttf_parser::Face::parse(&prepared.subset_bytes, 0).unwrap();
        let gid = ttf_parser::GlyphId(prepared.remapper.get(source_gid).unwrap());
        assert!(
            !subset.is_variable(),
            "PDF must embed a static selected instance"
        );
        assert!(subset.glyph_hor_advance(gid).unwrap().abs_diff(637) <= 1);
        let bounds = subset.glyph_bounding_box(gid).unwrap();
        // Static instancing rounds coordinates. One design unit covers the
        // independently observed sub-unit variation/static outline delta.
        for (actual, expected) in [bounds.x_min, bounds.y_min, bounds.x_max, bounds.y_max]
            .into_iter()
            .zip([22, -10, 567, 561])
        {
            assert!(
                actual.abs_diff(expected) <= 1,
                "outline bound {actual}, expected {expected}"
            );
        }
        let width = prepared
            .widths
            .iter()
            .find(|(glyph, _)| *glyph == gid.0)
            .unwrap()
            .1;
        assert!((width - 637.0).abs() <= 1.0, "declared PDF width {width}");
        assert_eq!(
            to_unicode_entries(&prepared.cmap_bytes)
                .get(&gid.0)
                .map(String::as_str),
            Some("ภ")
        );
    }

    // Immutable agent-owned axis fixtures and independent HB14.4 static
    // controls. The external preparation receipt binds every embedded byte.
    fn fx195_assert_causal_axis_subset(
        variable: &[u8],
        independent: &[u8],
        tag: [u8; 4],
        value: f32,
    ) {
        #[derive(Default)]
        struct Points(Vec<(f32, f32)>);
        impl ttf_parser::OutlineBuilder for Points {
            fn move_to(&mut self, x: f32, y: f32) {
                self.0.push((x, y));
            }
            fn line_to(&mut self, x: f32, y: f32) {
                self.0.push((x, y));
            }
            fn quad_to(&mut self, _: f32, _: f32, _: f32, _: f32) {
                panic!("fixture has no quadratic curves");
            }
            fn curve_to(&mut self, _: f32, _: f32, _: f32, _: f32, _: f32, _: f32) {
                panic!("fixture has no cubic curves");
            }
            fn close(&mut self) {
                if self.0.len() > 1 && self.0.first() == self.0.last() {
                    self.0.pop();
                }
            }
        }
        fn points(face: &ttf_parser::Face<'_>, id: ttf_parser::GlyphId) -> Vec<(f32, f32)> {
            let mut result = Points::default();
            face.outline_glyph(id, &mut result)
                .expect("actual fixture outline");
            result.0
        }
        let mut fonts =
            FontManager::new_with_fonts(vec![("FX195 causal axis".into(), variable.to_vec())]);
        let default_id = fonts
            .resolve_font(Some("FX195 causal axis"), false, false)
            .unwrap();
        let default_data = fonts.font_data(default_id).unwrap();
        assert!(
            default_data.variations.is_empty(),
            "default instance must retain omitted coordinates"
        );
        let default_face = instanced_face(&default_data).unwrap();
        let default_gid = default_face.glyph_index('A').unwrap();
        assert_eq!(
            points(&default_face, default_gid),
            vec![(50., 0.), (450., 0.), (450., 700.), (50., 700.)]
        );
        let selected_id = fonts
            .resolve_font(Some("FX195 causal axis"), false, true)
            .unwrap();
        let data = fonts.font_data(selected_id).unwrap();
        assert_eq!(
            data.variations,
            vec![(tag, value)],
            "actual FontManager selected coordinates"
        );
        assert!(
            !data.synthetic_italic,
            "authentic selected axis must not become synthetic italic"
        );
        let expected = ttf_parser::Face::parse(independent, 0).unwrap();
        assert!(!expected.is_variable(), "independent HB control is static");
        let expected_gid = expected.glyph_index('A').unwrap();
        let expected_points = points(&expected, expected_gid);
        assert_eq!(
            expected_points,
            vec![(50., 0.), (450., 0.), (590., 700.), (190., 700.)],
            "independent physical control precondition"
        );
        let selected = instanced_face(&data).unwrap();
        let source_gid = selected.glyph_index('A').unwrap();
        assert_eq!(
            points(&selected, source_gid),
            expected_points,
            "selected source outline must already match independent axis"
        );
        assert_eq!(
            selected.glyph_hor_advance(source_gid),
            expected.glyph_hor_advance(expected_gid)
        );
        let mut usage = FontUsage {
            glyph_to_unicode: BTreeMap::new(),
            drawn_glyphs: BTreeSet::new(),
            remapper: GlyphRemapper::new(),
        };
        usage.draw(source_gid.0, Some((Pairing::Nominal, "A".into())));
        let prepared =
            prepare_font(&data, &mut usage).expect("checked selected instance preparation");
        let embedded = ttf_parser::Face::parse(&prepared.subset_bytes, 0).unwrap();
        assert!(!embedded.is_variable(), "embedded face must be static");
        let gid = ttf_parser::GlyphId(prepared.remapper.get(source_gid.0).unwrap());
        assert_eq!(
            points(&embedded, gid),
            expected_points,
            "embedded subset must retain selected outline"
        );
        assert_eq!(
            embedded.glyph_hor_advance(gid),
            expected.glyph_hor_advance(expected_gid)
        );
        let width = prepared
            .widths
            .iter()
            .find(|(glyph, _)| *glyph == gid.0)
            .unwrap()
            .1;
        assert_eq!(width, 600., "declared selected instance PDF width");
        assert_eq!(
            to_unicode_entries(&prepared.cmap_bytes)
                .get(&gid.0)
                .map(String::as_str),
            Some("A")
        );
    }

    #[test]
    fn fx195_ital_axis_causal_selected_source_and_embedded_outline() {
        fx195_assert_causal_axis_subset(
            &[
                0, 1, 0, 0, 0, 12, 0, 128, 0, 3, 0, 64, 79, 83, 47, 50, 5, 186, 5, 54, 0, 0, 0,
                204, 0, 0, 0, 78, 99, 109, 97, 112, 0, 12, 0, 116, 0, 0, 1, 28, 0, 0, 0, 44, 102,
                118, 97, 114, 105, 135, 98, 138, 0, 0, 1, 72, 0, 0, 0, 36, 103, 108, 121, 102, 3,
                190, 5, 230, 0, 0, 1, 108, 0, 0, 0, 36, 103, 118, 97, 114, 199, 164, 161, 59, 0, 0,
                1, 144, 0, 0, 0, 61, 104, 101, 97, 100, 97, 149, 67, 154, 0, 0, 1, 208, 0, 0, 0,
                54, 104, 104, 101, 97, 5, 22, 2, 41, 0, 0, 2, 8, 0, 0, 0, 36, 104, 109, 116, 120,
                4, 176, 0, 50, 0, 0, 2, 44, 0, 0, 0, 8, 108, 111, 99, 97, 0, 0, 0, 36, 0, 0, 2, 52,
                0, 0, 0, 12, 109, 97, 120, 112, 0, 4, 0, 5, 0, 0, 2, 64, 0, 0, 0, 32, 110, 97, 109,
                101, 11, 173, 29, 250, 0, 0, 2, 96, 0, 0, 0, 174, 112, 111, 115, 116, 0, 3, 0, 0,
                0, 0, 3, 16, 0, 0, 0, 32, 0, 0, 2, 88, 1, 144, 0, 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 64, 0, 65, 0, 65, 3, 32, 255,
                56, 0, 0, 3, 32, 0, 200, 0, 0, 0, 0, 0, 1, 0, 3, 0, 1, 0, 0, 0, 12, 0, 4, 0, 32, 0,
                0, 0, 4, 0, 4, 0, 1, 0, 0, 0, 65, 255, 255, 0, 0, 0, 65, 255, 255, 255, 192, 0, 1,
                0, 0, 0, 0, 0, 1, 0, 0, 0, 16, 0, 2, 0, 1, 0, 20, 0, 0, 0, 8, 105, 116, 97, 108, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 1, 0, 50, 0, 0, 1, 194, 2, 188, 0,
                3, 0, 0, 1, 1, 1, 1, 0, 50, 1, 144, 0, 0, 254, 112, 0, 0, 0, 0, 2, 188, 0, 0, 0, 0,
                0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 32, 0, 2, 0, 1, 0, 0, 0, 32, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 29, 0, 1, 0, 10, 0, 19, 160, 0, 64, 0, 0, 71, 0, 0, 0, 0, 0, 140, 0,
                140, 0, 0, 0, 0, 0, 0, 0, 0, 135, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 116, 42, 234,
                222, 95, 15, 60, 245, 0, 2, 3, 232, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 50, 0, 0, 2, 78, 2, 188, 0, 0, 0, 0, 0, 2, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 3, 32,
                255, 56, 0, 0, 2, 88, 0, 50, 0, 150, 1, 194, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 2, 2, 88, 0, 0, 2, 88, 0, 50, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 36, 0,
                1, 0, 0, 0, 2, 0, 4, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 5, 0, 66, 0, 3, 0, 1, 4, 9, 0, 1, 0, 18, 0, 0, 0, 3, 0, 1, 4, 9,
                0, 2, 0, 14, 0, 18, 0, 3, 0, 1, 4, 9, 0, 4, 0, 34, 0, 32, 0, 3, 0, 1, 4, 9, 0, 6,
                0, 34, 0, 66, 0, 3, 0, 1, 4, 9, 1, 0, 0, 8, 0, 100, 0, 70, 0, 88, 0, 49, 0, 57, 0,
                53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0,
                114, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 32, 0,
                82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0, 114, 0, 70, 0, 88, 0, 49, 0, 57, 0,
                53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 45, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0,
                97, 0, 114, 0, 65, 0, 120, 0, 105, 0, 115, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            ],
            &[
                0, 1, 0, 0, 0, 10, 0, 128, 0, 3, 0, 32, 79, 83, 47, 50, 5, 186, 5, 54, 0, 0, 1,
                160, 0, 0, 0, 78, 99, 109, 97, 112, 0, 12, 0, 116, 0, 0, 1, 60, 0, 0, 0, 44, 103,
                108, 121, 102, 169, 39, 102, 21, 0, 0, 0, 188, 0, 0, 0, 26, 104, 101, 97, 100, 97,
                149, 67, 153, 0, 0, 1, 104, 0, 0, 0, 54, 104, 104, 101, 97, 5, 162, 1, 156, 0, 0,
                1, 24, 0, 0, 0, 36, 104, 109, 116, 120, 2, 138, 0, 0, 0, 0, 0, 172, 0, 0, 0, 6,
                108, 111, 99, 97, 0, 13, 0, 0, 0, 0, 0, 180, 0, 0, 0, 6, 109, 97, 120, 112, 0, 4,
                0, 5, 0, 0, 0, 216, 0, 0, 0, 32, 110, 97, 109, 101, 11, 186, 29, 237, 0, 0, 1, 240,
                0, 0, 0, 174, 112, 111, 115, 116, 0, 3, 0, 0, 0, 0, 0, 248, 0, 0, 0, 32, 2, 88, 0,
                0, 0, 50, 0, 0, 0, 0, 0, 0, 0, 13, 0, 0, 0, 1, 0, 50, 0, 0, 2, 78, 2, 188, 0, 3, 0,
                0, 51, 33, 19, 33, 50, 1, 144, 140, 254, 112, 2, 188, 0, 0, 0, 1, 0, 0, 0, 2, 0, 4,
                0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 3, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 1, 0, 0, 3, 32, 255, 56, 0, 0, 2, 88, 0, 50, 0, 10, 2, 78, 0, 1, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 3, 0, 1, 0, 0, 0, 12, 0, 4, 0, 32,
                0, 0, 0, 4, 0, 4, 0, 1, 0, 0, 0, 65, 255, 255, 0, 0, 0, 65, 255, 255, 255, 192, 0,
                1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 92, 159, 2, 63, 95, 15, 60, 245, 0, 2, 3,
                232, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 50, 0, 0, 2, 78, 2, 188, 0,
                0, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 2, 88, 1, 144, 0, 5, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 64, 0, 65, 0, 65, 3, 32,
                255, 56, 0, 0, 3, 32, 0, 200, 0, 0, 0, 0, 0, 5, 0, 66, 0, 3, 0, 1, 4, 9, 0, 1, 0,
                18, 0, 90, 0, 3, 0, 1, 4, 9, 0, 2, 0, 14, 0, 76, 0, 3, 0, 1, 4, 9, 0, 4, 0, 34, 0,
                42, 0, 3, 0, 1, 4, 9, 0, 6, 0, 34, 0, 8, 0, 3, 0, 1, 4, 9, 1, 0, 0, 8, 0, 0, 0, 65,
                0, 120, 0, 105, 0, 115, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105,
                0, 115, 0, 45, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0, 114, 0, 70, 0, 88,
                0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 32, 0, 82, 0, 101, 0, 103,
                0, 117, 0, 108, 0, 97, 0, 114, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0,
                114, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 0,
            ],
            *b"ital",
            1.0,
        );
    }

    #[test]
    fn fx195_slnt_axis_causal_selected_source_and_embedded_outline() {
        fx195_assert_causal_axis_subset(
            &[
                0, 1, 0, 0, 0, 12, 0, 128, 0, 3, 0, 64, 79, 83, 47, 50, 5, 186, 5, 54, 0, 0, 0,
                204, 0, 0, 0, 78, 99, 109, 97, 112, 0, 12, 0, 116, 0, 0, 1, 28, 0, 0, 0, 44, 102,
                118, 97, 114, 115, 114, 111, 146, 0, 0, 1, 72, 0, 0, 0, 36, 103, 108, 121, 102, 3,
                190, 5, 230, 0, 0, 1, 108, 0, 0, 0, 36, 103, 118, 97, 114, 71, 164, 161, 59, 0, 0,
                1, 144, 0, 0, 0, 61, 104, 101, 97, 100, 97, 149, 67, 154, 0, 0, 1, 208, 0, 0, 0,
                54, 104, 104, 101, 97, 5, 22, 2, 41, 0, 0, 2, 8, 0, 0, 0, 36, 104, 109, 116, 120,
                4, 176, 0, 50, 0, 0, 2, 44, 0, 0, 0, 8, 108, 111, 99, 97, 0, 0, 0, 36, 0, 0, 2, 52,
                0, 0, 0, 12, 109, 97, 120, 112, 0, 4, 0, 5, 0, 0, 2, 64, 0, 0, 0, 32, 110, 97, 109,
                101, 11, 173, 29, 250, 0, 0, 2, 96, 0, 0, 0, 174, 112, 111, 115, 116, 0, 3, 0, 0,
                0, 0, 3, 16, 0, 0, 0, 32, 0, 0, 2, 88, 1, 144, 0, 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 64, 0, 65, 0, 65, 3, 32, 255,
                56, 0, 0, 3, 32, 0, 200, 0, 0, 0, 0, 0, 1, 0, 3, 0, 1, 0, 0, 0, 12, 0, 4, 0, 32, 0,
                0, 0, 4, 0, 4, 0, 1, 0, 0, 0, 65, 255, 255, 0, 0, 0, 65, 255, 255, 255, 192, 0, 1,
                0, 0, 0, 0, 0, 1, 0, 0, 0, 16, 0, 2, 0, 1, 0, 20, 0, 0, 0, 8, 115, 108, 110, 116,
                255, 244, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 1, 0, 50, 0, 0, 1, 194, 2,
                188, 0, 3, 0, 0, 1, 1, 1, 1, 0, 50, 1, 144, 0, 0, 254, 112, 0, 0, 0, 0, 2, 188, 0,
                0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 32, 0, 2, 0, 1, 0, 0, 0, 32, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 29, 0, 1, 0, 10, 0, 19, 160, 0, 192, 0, 0, 71, 0, 0, 0, 0, 0,
                140, 0, 140, 0, 0, 0, 0, 0, 0, 0, 0, 135, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 96, 84,
                208, 206, 95, 15, 60, 245, 0, 2, 3, 232, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 50, 0, 0, 2, 78, 2, 188, 0, 0, 0, 0, 0, 2, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
                3, 32, 255, 56, 0, 0, 2, 88, 0, 50, 0, 150, 1, 194, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 2, 2, 88, 0, 0, 2, 88, 0, 50, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                36, 0, 1, 0, 0, 0, 2, 0, 4, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 5, 0, 66, 0, 3, 0, 1, 4, 9, 0, 1, 0, 18, 0, 0, 0, 3, 0,
                1, 4, 9, 0, 2, 0, 14, 0, 18, 0, 3, 0, 1, 4, 9, 0, 4, 0, 34, 0, 32, 0, 3, 0, 1, 4,
                9, 0, 6, 0, 34, 0, 66, 0, 3, 0, 1, 4, 9, 1, 0, 0, 8, 0, 100, 0, 70, 0, 88, 0, 49,
                0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108,
                0, 97, 0, 114, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0,
                32, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0, 114, 0, 70, 0, 88, 0, 49, 0,
                57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 45, 0, 82, 0, 101, 0, 103, 0, 117, 0,
                108, 0, 97, 0, 114, 0, 65, 0, 120, 0, 105, 0, 115, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            ],
            &[
                0, 1, 0, 0, 0, 10, 0, 128, 0, 3, 0, 32, 79, 83, 47, 50, 5, 186, 5, 54, 0, 0, 1,
                160, 0, 0, 0, 78, 99, 109, 97, 112, 0, 12, 0, 116, 0, 0, 1, 60, 0, 0, 0, 44, 103,
                108, 121, 102, 169, 39, 102, 21, 0, 0, 0, 188, 0, 0, 0, 26, 104, 101, 97, 100, 97,
                149, 67, 153, 0, 0, 1, 104, 0, 0, 0, 54, 104, 104, 101, 97, 5, 162, 1, 156, 0, 0,
                1, 24, 0, 0, 0, 36, 104, 109, 116, 120, 2, 138, 0, 0, 0, 0, 0, 172, 0, 0, 0, 6,
                108, 111, 99, 97, 0, 13, 0, 0, 0, 0, 0, 180, 0, 0, 0, 6, 109, 97, 120, 112, 0, 4,
                0, 5, 0, 0, 0, 216, 0, 0, 0, 32, 110, 97, 109, 101, 11, 186, 29, 237, 0, 0, 1, 240,
                0, 0, 0, 174, 112, 111, 115, 116, 255, 247, 0, 0, 0, 0, 0, 248, 0, 0, 0, 32, 2, 88,
                0, 0, 0, 50, 0, 0, 0, 0, 0, 0, 0, 13, 0, 0, 0, 1, 0, 50, 0, 0, 2, 78, 2, 188, 0, 3,
                0, 0, 51, 33, 19, 33, 50, 1, 144, 140, 254, 112, 2, 188, 0, 0, 0, 1, 0, 0, 0, 2, 0,
                4, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 3, 0,
                0, 255, 244, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 1, 0, 0, 3, 32, 255, 56, 0, 0, 2, 88, 0, 50, 0, 10, 2, 78, 0, 1, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 3, 0, 1, 0, 0, 0, 12, 0,
                4, 0, 32, 0, 0, 0, 4, 0, 4, 0, 1, 0, 0, 0, 65, 255, 255, 0, 0, 0, 65, 255, 255,
                255, 192, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 92, 183, 2, 63, 95, 15, 60,
                245, 0, 2, 3, 232, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 50, 0, 0, 2,
                78, 2, 188, 0, 0, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 2, 88, 1, 144, 0, 5, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 64, 0, 65,
                0, 65, 3, 32, 255, 56, 0, 0, 3, 32, 0, 200, 0, 0, 0, 0, 0, 5, 0, 66, 0, 3, 0, 1, 4,
                9, 0, 1, 0, 18, 0, 90, 0, 3, 0, 1, 4, 9, 0, 2, 0, 14, 0, 76, 0, 3, 0, 1, 4, 9, 0,
                4, 0, 34, 0, 42, 0, 3, 0, 1, 4, 9, 0, 6, 0, 34, 0, 8, 0, 3, 0, 1, 4, 9, 1, 0, 0, 8,
                0, 0, 0, 65, 0, 120, 0, 105, 0, 115, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0,
                120, 0, 105, 0, 115, 0, 45, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108, 0, 97, 0, 114,
                0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0, 32, 0, 82, 0,
                101, 0, 103, 0, 117, 0, 108, 0, 97, 0, 114, 0, 82, 0, 101, 0, 103, 0, 117, 0, 108,
                0, 97, 0, 114, 0, 70, 0, 88, 0, 49, 0, 57, 0, 53, 0, 65, 0, 120, 0, 105, 0, 115, 0,
                0,
            ],
            *b"slnt",
            -12.0,
        );
    }

    /// The bfchar entries of a ToUnicode CMap, by subset glyph id.
    fn to_unicode_entries(cmap: &[u8]) -> HashMap<u16, String> {
        let cmap = std::str::from_utf8(cmap).expect("the CMap is ASCII");
        let mut entries = HashMap::new();
        let mut in_bfchar = false;
        for line in cmap.lines() {
            if line.ends_with("beginbfchar") {
                in_bfchar = true;
            } else if line == "endbfchar" {
                in_bfchar = false;
            } else if in_bfchar {
                let (glyph, text) = line.split_once(' ').expect("one bfchar pair per line");
                let glyph = u16::from_str_radix(glyph.trim_matches(['<', '>']), 16).unwrap();
                let units = text.trim_matches(['<', '>']).as_bytes().chunks(4);
                let units = units
                    .map(|unit| {
                        u16::from_str_radix(std::str::from_utf8(unit).unwrap(), 16).unwrap()
                    })
                    .collect::<Vec<_>>();
                entries.insert(glyph, String::from_utf16(&units).unwrap());
            }
        }
        entries
    }

    fn plain_run(fonts: &FontManager, font_id: FontId, text: &str) -> PositionedElement {
        let shaped = fonts.shape_text(font_id, text, 11.0).unwrap();
        PositionedElement::Text(GlyphRun {
            origin: Point { x: 0.0, y: 0.0 },
            font_id,
            font_size: 11.0,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            text: text.to_owned(),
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

    fn multilingual_runs(fonts: &mut FontManager, text: &str) -> Vec<PositionedElement> {
        let font_id = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        let segment = TextSegment {
            text: text.to_owned(),
            direction: TextDirection::Auto,
            source: None,
            font_id,
            font_size: 11.0,
            glyph_ids: Vec::new(),
            advances: Vec::new(),
            width: 0.0,
            ascent: 0.0,
            descent: 0.0,
            line_gap: 0.0,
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
        };
        fonts
            .shape_multilingual_text(segment, None, TextDirection::Auto, false)
            .unwrap()
            .into_iter()
            .map(|span| {
                PositionedElement::MultilingualText(MultilingualGlyphRun {
                    origin: Point { x: 0.0, y: 0.0 },
                    font_id: span.font_id(),
                    font_size: 11.0,
                    glyph_ids: span.glyph_ids().to_vec(),
                    x_advances: span.x_advances().to_vec(),
                    y_advances: span.y_advances().to_vec(),
                    x_offsets: span.x_offsets().to_vec(),
                    y_offsets: span.y_offsets().to_vec(),
                    clusters: span.clusters().to_vec(),
                    logical_text: span.text().to_owned(),
                    logical_index: span.logical_index(),
                    source: None,
                    script: span.script(),
                    language: None,
                    direction: span.direction(),
                    bidi_level: span.bidi_level(),
                    color: Color::BLACK,
                    bold: false,
                    italic: false,
                    field_kind: None,
                    field_source: None,
                    note: None,
                    note_reference_source: None,
                    horizontal_scale: None,
                })
            })
            .collect()
    }

    fn layout_of(fonts: &FontManager, elements: Vec<PositionedElement>) -> LayoutResult {
        LayoutResult::new(
            vec![PageFrame::new(1, 612.0, 792.0, elements).into()],
            fonts.all_font_data(),
            None,
            vec![],
        )
    }

    /// Each font's subset remapper and ToUnicode entries, as a reader sees them.
    fn embedded_text_maps(
        layout: &LayoutResult,
    ) -> HashMap<FontId, (GlyphRemapper, HashMap<u16, String>)> {
        let mut usage = collect_glyph_usage(layout);
        layout
            .fonts
            .iter()
            .filter_map(|font| {
                let prepared = prepare_font(font, usage.get_mut(&font.id)?)?;
                let entries = to_unicode_entries(&prepared.cmap_bytes);
                Some((font.id, (prepared.remapper, entries)))
            })
            .collect()
    }

    /// The text a reader extracts from each glyph through the ToUnicode CMap.
    fn glyph_texts(
        maps: &HashMap<FontId, (GlyphRemapper, HashMap<u16, String>)>,
        font_id: FontId,
        glyph_ids: &[u16],
    ) -> Vec<String> {
        let (remapper, entries) = &maps[&font_id];
        glyph_ids
            .iter()
            .map(|glyph| {
                let subset_glyph = remapper.get(*glyph).expect("every drawn glyph is subset");
                entries.get(&subset_glyph).cloned().unwrap_or_default()
            })
            .collect()
    }

    #[test]
    fn a_ligature_glyph_maps_to_every_character_it_draws() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        for bold in [false, true] {
            let font_id = fonts.resolve_font(Some("Calibri"), bold, false).unwrap();
            // Ligature runs come first. Pairing glyphs and characters by index
            // shifted every later glyph of such a run, and the font-wide map
            // then kept that wrong character in the runs without a ligature.
            let words = [
                "Location ",
                "fifteen ",
                "office ",
                "attitude ",
                "affluent ",
                "fjord ",
                "staff ",
                "shifting ",
                "Rating ",
                "Action ",
                "Observation ",
                "no ligature here",
            ];
            let layout = layout_of(
                &fonts,
                words
                    .iter()
                    .map(|word| plain_run(&fonts, font_id, word))
                    .collect(),
            );
            let maps = embedded_text_maps(&layout);
            for element in &layout.pages[0].elements {
                let PositionedElement::Text(run) = element else {
                    unreachable!("the page holds plain runs only");
                };
                assert_eq!(
                    glyph_texts(&maps, font_id, &run.glyph_ids).concat(),
                    run.text,
                    "bold: {bold}"
                );
            }
            for ligature in ["ti", "fi", "ft", "ffi", "ffl", "tti", "fj", "ff"] {
                let shaped = fonts.shape_text(font_id, ligature, 11.0).unwrap();
                assert_eq!(shaped.glyph_ids.len(), 1, "Carlito joins {ligature}");
                assert_eq!(
                    glyph_texts(&maps, font_id, &shaped.glyph_ids),
                    [ligature],
                    "bold: {bold}"
                );
            }
        }
    }

    #[test]
    fn a_ligature_outranks_the_presentation_form_sharing_its_glyph() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let font_id = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        // Carlito draws its fi ligature with the cmap glyph of U+FB01, and the
        // CMap keeps one text per glyph. A literal U+FB01 seen first used to
        // claim that glyph and turn every "fi" of the document into U+FB01.
        let fi = fonts.shape_text(font_id, "fi", 11.0).unwrap().glyph_ids;
        let form = fonts.shape_text(font_id, "\u{fb01}", 11.0).unwrap();
        assert_eq!(form.glyph_ids, fi, "Carlito shares the glyph");
        let extracted = |texts: &[&str]| {
            let runs = texts.iter().map(|text| plain_run(&fonts, font_id, text));
            let layout = layout_of(&fonts, runs.collect());
            let maps = embedded_text_maps(&layout);
            let runs = layout.pages[0].elements.iter().map(|element| {
                let PositionedElement::Text(run) = element else {
                    unreachable!("the page holds plain runs only");
                };
                glyph_texts(&maps, font_id, &run.glyph_ids).concat()
            });
            runs.collect::<Vec<_>>()
        };
        assert_eq!(extracted(&["office fifteen"]), ["office fifteen"]);
        assert_eq!(
            extracted(&["\u{fb01}", "office fifteen"]),
            ["fi", "office fifteen"]
        );
        // Without a ligature to decompose, the glyph keeps the literal.
        assert_eq!(extracted(&["\u{fb01}"]), ["\u{fb01}"]);
    }

    #[test]
    fn a_plain_run_extracts_each_character_once() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        // Liberation Sans has no "≮" or "≯" and Carlito no "Ѷ", so the shaper
        // draws each as a base glyph and a combining mark, neither of them the
        // cmap glyph of the character. A plain run has no ActualText, so the
        // mark must not repeat the character its base glyph carries.
        let mut elements = Vec::new();
        for (family, text) in [("Arial", "a ≮ b ≯ c"), ("Calibri", "Ѷ")] {
            let font_id = fonts.resolve_font(Some(family), false, false).unwrap();
            elements.push(plain_run(&fonts, font_id, text));
        }
        let layout = layout_of(&fonts, elements);
        let maps = embedded_text_maps(&layout);
        for element in &layout.pages[0].elements {
            let PositionedElement::Text(run) = element else {
                unreachable!("the page holds plain runs only");
            };
            let characters = run.text.chars().count();
            assert!(
                run.glyph_ids.len() > characters,
                "{:?} draws a mark",
                run.text
            );
            let texts = glyph_texts(&maps, run.font_id, &run.glyph_ids);
            assert_eq!(texts.concat(), run.text);
        }
    }

    #[test]
    fn a_cmap_pairing_outranks_one_inferred_earlier() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let font_id = fonts.resolve_font(Some("Calibri"), false, false).unwrap();
        // Carlito has no no-break space, so the shaper draws the space glyph
        // for it. Seen first, that pairing used to claim the glyph for the
        // whole font.
        let layout = layout_of(
            &fonts,
            vec![
                plain_run(&fonts, font_id, "a\u{a0}b"),
                plain_run(&fonts, font_id, "a b"),
            ],
        );
        let space = fonts.shape_text(font_id, " ", 11.0).unwrap().glyph_ids;
        let texts = glyph_texts(&embedded_text_maps(&layout), font_id, &space);
        assert_eq!(texts, [" "]);
    }

    #[test]
    fn a_multilingual_cluster_keeps_every_character() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        // The conjunct of "क्ष" draws three characters with one glyph. The
        // cluster "त्रि" draws four with two, its vowel sign first and in a
        // width variant the cmap does not give, and "कि" then pairs that
        // variant with the vowel sign alone. The Arabic font draws the dot of
        // "ب" apart from the letter, and draws contextual forms.
        let mut elements = multilingual_runs(&mut fonts, "क्षत्रिय कि");
        elements.extend(multilingual_runs(&mut fonts, "سلام ب"));
        let layout = layout_of(&fonts, elements);
        let maps = embedded_text_maps(&layout);
        let mut clusters = Vec::new();
        for element in &layout.pages[0].elements {
            let PositionedElement::MultilingualText(run) = element else {
                unreachable!("the page holds multilingual runs only");
            };
            let texts = glyph_texts(&maps, run.font_id, &run.glyph_ids);
            let characters = run.logical_text.chars().collect::<Vec<_>>();
            for cluster in &run.clusters {
                let glyphs = cluster.glyph_start as usize..cluster.glyph_end as usize;
                let source = &characters[cluster.char_start as usize..cluster.char_end as usize];
                let texts = texts[glyphs].to_vec();
                assert!(texts.iter().all(|text| !text.is_empty()), "{texts:?}");
                let mut extracted = texts.concat();
                for character in source {
                    let at = extracted.find(*character).unwrap_or_else(|| {
                        panic!("{character:?} of {source:?} is missing from {texts:?}")
                    });
                    extracted.remove(at);
                }
                clusters.push((source.iter().collect::<String>(), texts));
            }
        }
        let texts_of = |source: &str| {
            clusters
                .iter()
                .find(|(cluster, _)| cluster == source)
                .map(|(_, texts)| texts.clone())
                .unwrap_or_else(|| panic!("no cluster {source:?} in {clusters:?}"))
        };
        assert_eq!(texts_of("क्ष"), ["क्ष"]);
        assert_eq!(texts_of("त्रि"), ["ि", "त्र"]);
        assert_eq!(texts_of("कि"), ["ि", "क"]);
        assert_eq!(texts_of("ب"), ["ب", "ب"]);
    }

    #[test]
    fn a_run_without_ligatures_keeps_one_character_per_glyph() {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let font_id = fonts.resolve_font(Some("Arial"), false, false).unwrap();
        let text = "Location Rating Action fifteen office";
        let layout = layout_of(&fonts, vec![plain_run(&fonts, font_id, text)]);
        let PositionedElement::Text(run) = &layout.pages[0].elements[0] else {
            unreachable!("the page holds one plain run");
        };
        assert_eq!(run.glyph_ids.len(), text.chars().count());
        let maps = embedded_text_maps(&layout);
        let texts = glyph_texts(&maps, font_id, &run.glyph_ids);
        let characters = text.chars().map(String::from).collect::<Vec<_>>();
        assert_eq!(texts, characters);

        let mut usage = collect_glyph_usage(&layout);
        let font = layout.fonts.iter().find(|font| font.id == font_id).unwrap();
        let prepared = prepare_font(font, usage.get_mut(&font_id).unwrap()).unwrap();
        let mut drawn = run.glyph_ids.clone();
        drawn.sort_unstable();
        drawn.dedup();
        assert_eq!(prepared.widths.len(), drawn.len());
    }

    fn fx305_two_font_layout() -> (LayoutResult, FontId, FontId) {
        let mut fonts = FontManager::new_deterministic().unwrap();
        let regular = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let bold = fonts.resolve_font(Some("Carlito"), true, false).unwrap();
        assert!(regular.0 < bold.0, "BTree preparation order");
        let layout = layout_of(
            &fonts,
            vec![
                crate::tests::fx305_text(&fonts, regular, "Earlier font", 10.0),
                crate::tests::fx305_text(&fonts, bold, "Later font", 30.0),
            ],
        );
        (layout, regular, bold)
    }

    #[test]
    fn fx305_font_failure_and_frontier() {
        use crate::tests::{fx305_expect_parallel, fx305_panic, fx305_run};
        use crate::{Fx305Probe, PdfError, render_to_pdf, render_to_pdf_checked};
        let (valid, regular, bold) = fx305_two_font_layout();
        let sequential = Fx305Probe {
            force_sequential: true,
            ..Fx305Probe::default()
        };
        let (expected, _) = fx305_run(sequential, || prepare_fonts(&valid).unwrap());
        let (prepared, probe) = fx305_run(Fx305Probe::default(), || prepare_fonts(&valid).unwrap());
        // Exact subset, CMap, widths and order before any activation predicate.
        assert_eq!(
            prepared.keys().collect::<Vec<_>>(),
            expected.keys().collect::<Vec<_>>()
        );
        for (font, expected) in prepared.values().zip(expected.values()) {
            assert_eq!(font.subset_bytes, expected.subset_bytes);
            assert_eq!(font.cmap_bytes, expected.cmap_bytes);
            assert_eq!(font.widths, expected.widths);
        }
        assert_eq!(
            render_to_pdf_checked(&valid).unwrap(),
            fx305_run(
                Fx305Probe {
                    force_sequential: true,
                    ..Fx305Probe::default()
                },
                || render_to_pdf_checked(&valid).unwrap()
            )
            .0
        );
        {
            let state = probe.state.lock().unwrap();
            let completed = state
                .completed
                .iter()
                .filter(|(stage, _, _)| *stage == "font")
                .collect::<Vec<_>>();
            assert_eq!(completed.len(), 2, "two real completed preparations");
            let on_worker = completed.iter().filter(|(_, _, worker)| *worker).count();
            assert_eq!(on_worker, usize::from(fx305_expect_parallel()));
            // The bound holds. Overlap in time depends on scheduling.
            if fx305_expect_parallel() {
                assert!((1..=2).contains(&state.max_active));
            } else {
                assert_eq!(state.max_active, 1);
            }
            assert_eq!(
                state.consumed,
                vec![("font", regular.0 as usize), ("font", bold.0 as usize)]
            );
        }

        // Earlier missing font versus a later unembeddable font, and versus
        // a later valid font whose real preparation completes and then panics.
        let mut missing = valid.clone();
        missing.fonts.retain(|font| font.id != regular);
        let mut unembeddable = missing.clone();
        for font in &mut unembeddable.fonts {
            font.data = std::sync::Arc::from(&b"not a font"[..]);
        }
        let earlier = PdfError::MissingEmbeddedFont { font_id: regular.0 };
        let later_panic = vec![("font", bold.0 as usize)];
        for force_sequential in [true, false] {
            let probe = Fx305Probe {
                force_sequential,
                ..Fx305Probe::default()
            };
            let (result, _) = fx305_run(probe, || render_to_pdf_checked(&unembeddable));
            assert_eq!(result, Err(earlier.clone()));
            let probe = Fx305Probe {
                force_sequential,
                panic_job: later_panic.clone(),
                ..Fx305Probe::default()
            };
            let (result, probe) = fx305_run(probe, || render_to_pdf_checked(&missing));
            assert_eq!(result, Err(earlier.clone()));
            // The injected panic fires after the later job's real completion,
            // which the probe records first. It is dropped unpublished.
            let fired =
                probe
                    .state
                    .lock()
                    .unwrap()
                    .completed
                    .contains(&("font", bold.0 as usize, true));
            assert_eq!(fired, !force_sequential && fx305_expect_parallel());
            let probe = Fx305Probe {
                force_sequential,
                panic_job: later_panic.clone(),
                ..Fx305Probe::default()
            };
            let (legacy, probe) = fx305_run(probe, || render_to_pdf(&missing));
            assert!(legacy.is_empty(), "legacy empty-Vec channel");
            let fired =
                probe
                    .state
                    .lock()
                    .unwrap()
                    .completed
                    .contains(&("font", bold.0 as usize, true));
            assert_eq!(fired, !force_sequential && fx305_expect_parallel());
        }

        // An earlier consumer panic precedes a later job panic, and a later
        // panic is raised only after the earlier font was consumed.
        for force_sequential in [true, false] {
            let probe = Fx305Probe {
                force_sequential,
                panic_job: vec![("font", bold.0 as usize)],
                panic_consumer: vec![("font", regular.0 as usize)],
                ..Fx305Probe::default()
            };
            let (message, _) = fx305_panic(probe, || prepare_fonts(&valid));
            assert_eq!(
                message.as_deref(),
                Some(format!("fx305 injected consumer panic font {}", regular.0).as_str())
            );
            let probe = Fx305Probe {
                force_sequential,
                panic_job: vec![("font", bold.0 as usize)],
                ..Fx305Probe::default()
            };
            let (message, probe) = fx305_panic(probe, || prepare_fonts(&valid));
            assert_eq!(
                message.as_deref(),
                Some(format!("fx305 injected job panic font {}", bold.0).as_str())
            );
            assert_eq!(
                probe.state.lock().unwrap().consumed,
                vec![("font", regular.0 as usize)]
            );
        }
    }

    #[test]
    fn fx305_variable_instance_and_regular_face_pair_with_composite_or_variable_neighbours() {
        use crate::tests::{fx305_expect_parallel, fx305_run};
        use crate::{Fx305Probe, render_to_pdf_checked};
        let mut fonts = FontManager::new_deterministic().unwrap();
        let carlito = fonts.resolve_font(Some("Carlito"), false, false).unwrap();
        let thai_bold = fonts
            .resolve_font(Some("Noto Sans Thai"), true, false)
            .unwrap();
        let thai_regular = fonts
            .resolve_font(Some("Noto Sans Thai"), false, false)
            .unwrap();
        assert!(carlito.0 < thai_bold.0 && thai_bold.0 < thai_regular.0);
        // The accented Carlito neighbour draws composite glyf outlines.
        let data = fonts.font_data(carlito).unwrap();
        let face = ttf_parser::Face::parse(&data.data, data.face_index).unwrap();
        let table = |tag: &[u8; 4]| {
            face.raw_face()
                .table(ttf_parser::Tag::from_bytes(tag))
                .unwrap()
        };
        let long_offsets = table(b"head")[50..52] == [0, 1];
        let (loca, glyf) = (table(b"loca"), table(b"glyf"));
        let composite = |gid: u16| {
            let index = gid as usize;
            let offset = if long_offsets {
                u32::from_be_bytes(loca[index * 4..index * 4 + 4].try_into().unwrap()) as usize
            } else {
                u16::from_be_bytes(loca[index * 2..index * 2 + 2].try_into().unwrap()) as usize * 2
            };
            i16::from_be_bytes(glyf[offset..offset + 2].try_into().unwrap()) < 0
        };
        for text in ["é", "ï", "Å", "å"] {
            let shaped = fonts.shape_text(carlito, text, 10.0).unwrap();
            assert!(
                shaped.glyph_ids.iter().any(|gid| composite(*gid)),
                "{text} is drawn by a composite glyph"
            );
        }
        // Case 1: composite-bearing Carlito on the caller, the variable bold
        // Thai instance on the worker. Case 2: the variable bold instance on
        // the caller, the regular Thai face on the worker.
        let cases = [
            (
                carlito,
                thai_bold,
                layout_of(
                    &fonts,
                    vec![
                        crate::tests::fx305_text(&fonts, carlito, "Café naïve façade Åå", 10.0),
                        crate::tests::fx305_text(&fonts, thai_bold, "ภาษาไทยยินดี", 30.0),
                    ],
                ),
            ),
            (
                thai_bold,
                thai_regular,
                layout_of(
                    &fonts,
                    vec![
                        crate::tests::fx305_text(&fonts, thai_bold, "ภาษาไทย", 10.0),
                        crate::tests::fx305_text(&fonts, thai_regular, "ยินดีต้อนรับ", 30.0),
                    ],
                ),
            ),
        ];
        for (earlier, later, layout) in cases {
            let sequential = Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            };
            let (expected, _) = fx305_run(sequential, || prepare_fonts(&layout).unwrap());
            let (prepared, probe) =
                fx305_run(Fx305Probe::default(), || prepare_fonts(&layout).unwrap());
            assert_eq!(prepared.keys().collect::<Vec<_>>(), vec![&earlier, &later]);
            for (font, expected) in prepared.values().zip(expected.values()) {
                assert_eq!(font.subset_bytes, expected.subset_bytes);
                assert_eq!(font.cmap_bytes, expected.cmap_bytes);
                assert_eq!(font.widths, expected.widths);
                assert_eq!(font.font_data.variations, expected.font_data.variations);
            }
            assert!(
                !prepared[&thai_bold].font_data.variations.is_empty(),
                "the bold Thai face is a variable instance"
            );
            let sequential = Fx305Probe {
                force_sequential: true,
                ..Fx305Probe::default()
            };
            let (expected_pdf, _) =
                fx305_run(sequential, || render_to_pdf_checked(&layout).unwrap());
            assert!(render_to_pdf_checked(&layout).unwrap() == expected_pdf);
            let completed = probe.state.lock().unwrap().completed.clone();
            assert_eq!(
                completed.contains(&("font", later.0 as usize, true)),
                fx305_expect_parallel(),
                "{completed:?}"
            );
            assert!(completed.contains(&("font", earlier.0 as usize, false)));
        }
    }

    #[test]
    fn fx506_width_by_new_gid_matches_sparse_widths_and_defaults_missing_to_zero() {
        assert!(build_width_by_new_gid(&[]).is_empty());
        let table = build_width_by_new_gid(&[(1, 500.0), (4, 725.5), (0, 333.0)]);
        assert_eq!(table.len(), 5);
        assert_eq!(table[0], 333.0);
        assert_eq!(table[1], 500.0);
        assert_eq!(table[2], 0.0);
        assert_eq!(table[3], 0.0);
        assert_eq!(table[4], 725.5);
    }
}
