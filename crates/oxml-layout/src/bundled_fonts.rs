//! Bundled fallback fonts for standalone operation.
//!
//! The following fonts are embedded in the binary:
//!
//! - **Carlito** — metric-compatible with Calibri (Word's default font),
//!   licensed under the SIL Open Font License 1.1
//! - **Caladea** — metric-compatible with Cambria, licensed under the Apache
//!   License 2.0
//! - **Gelasio** upright and italic variable faces, approximate substitutes for
//!   Georgia, licensed under the SIL Open Font License 1.1
//! - **Selawik** Regular and Bold, bounded Segoe UI substitutes without genuine
//!   italic faces, licensed under the SIL Open Font License 1.1
//! - **Noto Sans Symbols 2** approved monochrome bullet and checkbox subset,
//!   licensed under the SIL Open Font License 1.1
//! - **Liberation Sans** — metric-compatible with Arial, licensed under the
//!   SIL Open Font License 1.1
//! - **Liberation Serif** — metric-compatible with Times New Roman, licensed
//!   under the SIL Open Font License 1.1
//! - **Liberation Mono** — metric-compatible with Courier New, licensed under
//!   the SIL Open Font License 1.1
//! - **Noto Sans Arabic**, **Noto Sans Devanagari**, **Noto Sans Thai**,
//!   **Noto Sans SC**, **Noto Sans Hebrew**, **Noto Sans KR**, and **Noto Sans
//!   JP** — deterministic complex-script fallbacks licensed under the SIL Open
//!   Font License 1.1
//!
//! The Noto Sans SC, Hebrew, KR and JP faces are deterministic subsets, not
//! the full families. Each ships only its approved fixture repertoire, which
//! its `fonts/SUBSET-*.md` record names and reproduces.
//!
//! The faces ship as losslessly deflated zlib streams beside their original
//! TTF files. Each face is inflated once per process, on its first actual
//! byte request, into a permanent owner that every manager and the public
//! [`bundled_font_data`] share.

use std::sync::{Arc, OnceLock};

use miniz_oxide::inflate::TINFLStatus;
use miniz_oxide::inflate::core::{DecompressorOxide, decompress, inflate_flags};

/// One built-in face: its deflated original file and the exact face metadata
/// that the locked fontdb parser reports for that original.
struct BundledAsset {
    /// The public `bundled_font_data` label.
    family: &'static str,
    encoded: &'static [u8],
    decoded_len: usize,
    index: u32,
    family_name: &'static str,
    language: fontdb::Language,
    post_script_name: &'static str,
    style: fontdb::Style,
    weight: u16,
    stretch: fontdb::Stretch,
    monospaced: bool,
}

/// Public order, labels, decoded lengths and parsed metadata of every face.
/// The `fx308` tests compare each row with the original TTF and its parse.
static BUNDLED_ASSETS: [BundledAsset; 32] = [
    BundledAsset {
        family: "Carlito",
        encoded: include_bytes!("../fonts/Carlito-Regular.ttf.zlib"),
        decoded_len: 635_996,
        index: 0,
        family_name: "Carlito",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Carlito",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Carlito",
        encoded: include_bytes!("../fonts/Carlito-Bold.ttf.zlib"),
        decoded_len: 690_516,
        index: 0,
        family_name: "Carlito",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Carlito-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Carlito",
        encoded: include_bytes!("../fonts/Carlito-Italic.ttf.zlib"),
        decoded_len: 623_416,
        index: 0,
        family_name: "Carlito",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Carlito-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Carlito",
        encoded: include_bytes!("../fonts/Carlito-BoldItalic.ttf.zlib"),
        decoded_len: 816_716,
        index: 0,
        family_name: "Carlito",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Carlito-BoldItalic",
        style: fontdb::Style::Italic,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Caladea",
        encoded: include_bytes!("../fonts/Caladea-Regular.ttf.zlib"),
        decoded_len: 58_964,
        index: 0,
        family_name: "Caladea",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Caladea-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Caladea",
        encoded: include_bytes!("../fonts/Caladea-Bold.ttf.zlib"),
        decoded_len: 58_892,
        index: 0,
        family_name: "Caladea",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Caladea-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Caladea",
        encoded: include_bytes!("../fonts/Caladea-Italic.ttf.zlib"),
        decoded_len: 61_860,
        index: 0,
        family_name: "Caladea",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Caladea-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Caladea",
        encoded: include_bytes!("../fonts/Caladea-BoldItalic.ttf.zlib"),
        decoded_len: 61_828,
        index: 0,
        family_name: "Caladea",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Caladea-BoldItalic",
        style: fontdb::Style::Italic,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Gelasio",
        encoded: include_bytes!("../fonts/Gelasio-Regular.ttf.zlib"),
        decoded_len: 168_556,
        index: 0,
        family_name: "Gelasio",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Gelasio-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Gelasio",
        encoded: include_bytes!("../fonts/Gelasio-Italic.ttf.zlib"),
        decoded_len: 174_212,
        index: 0,
        family_name: "Gelasio",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Gelasio-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Selawik",
        encoded: include_bytes!("../fonts/Selawik-Regular.ttf.zlib"),
        decoded_len: 44_224,
        index: 0,
        family_name: "Selawik",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Selawik-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Selawik",
        encoded: include_bytes!("../fonts/Selawik-Bold.ttf.zlib"),
        decoded_len: 44_068,
        index: 0,
        family_name: "Selawik",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "Selawik-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans Symbols 2",
        encoded: include_bytes!("../fonts/NotoSansSymbols2-bullets-subset.ttf.zlib"),
        decoded_len: 3_968,
        index: 0,
        family_name: "Noto Sans Symbols 2",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansSymbols2-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Sans",
        encoded: include_bytes!("../fonts/LiberationSans-Regular.ttf.zlib"),
        decoded_len: 350_200,
        index: 0,
        family_name: "Liberation Sans",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSans",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Sans",
        encoded: include_bytes!("../fonts/LiberationSans-Bold.ttf.zlib"),
        decoded_len: 353_936,
        index: 0,
        family_name: "Liberation Sans",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSans-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Sans",
        encoded: include_bytes!("../fonts/LiberationSans-Italic.ttf.zlib"),
        decoded_len: 355_608,
        index: 0,
        family_name: "Liberation Sans",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSans-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Sans",
        encoded: include_bytes!("../fonts/LiberationSans-BoldItalic.ttf.zlib"),
        decoded_len: 349_724,
        index: 0,
        family_name: "Liberation Sans",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSans-BoldItalic",
        style: fontdb::Style::Italic,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Serif",
        encoded: include_bytes!("../fonts/LiberationSerif-Regular.ttf.zlib"),
        decoded_len: 388_352,
        index: 0,
        family_name: "Liberation Serif",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSerif",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Serif",
        encoded: include_bytes!("../fonts/LiberationSerif-Bold.ttf.zlib"),
        decoded_len: 365_112,
        index: 0,
        family_name: "Liberation Serif",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSerif-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Serif",
        encoded: include_bytes!("../fonts/LiberationSerif-Italic.ttf.zlib"),
        decoded_len: 370_968,
        index: 0,
        family_name: "Liberation Serif",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSerif-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Serif",
        encoded: include_bytes!("../fonts/LiberationSerif-BoldItalic.ttf.zlib"),
        decoded_len: 371_060,
        index: 0,
        family_name: "Liberation Serif",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationSerif-BoldItalic",
        style: fontdb::Style::Italic,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Liberation Mono",
        encoded: include_bytes!("../fonts/LiberationMono-Regular.ttf.zlib"),
        decoded_len: 313_408,
        index: 0,
        family_name: "Liberation Mono",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationMono",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: true,
    },
    BundledAsset {
        family: "Liberation Mono",
        encoded: include_bytes!("../fonts/LiberationMono-Bold.ttf.zlib"),
        decoded_len: 301_684,
        index: 0,
        family_name: "Liberation Mono",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationMono-Bold",
        style: fontdb::Style::Normal,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: true,
    },
    BundledAsset {
        family: "Liberation Mono",
        encoded: include_bytes!("../fonts/LiberationMono-Italic.ttf.zlib"),
        decoded_len: 274_984,
        index: 0,
        family_name: "Liberation Mono",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationMono-Italic",
        style: fontdb::Style::Italic,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: true,
    },
    BundledAsset {
        family: "Liberation Mono",
        encoded: include_bytes!("../fonts/LiberationMono-BoldItalic.ttf.zlib"),
        decoded_len: 277_912,
        index: 0,
        family_name: "Liberation Mono",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "LiberationMono-BoldItalic",
        style: fontdb::Style::Italic,
        weight: 700,
        stretch: fontdb::Stretch::Normal,
        monospaced: true,
    },
    BundledAsset {
        family: "Noto Sans Arabic",
        encoded: include_bytes!("../fonts/NotoSansArabic.ttf.zlib"),
        decoded_len: 844_676,
        index: 0,
        family_name: "Noto Sans Arabic",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansArabic-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans Devanagari",
        encoded: include_bytes!("../fonts/NotoSansDevanagari.ttf.zlib"),
        decoded_len: 647_144,
        index: 0,
        family_name: "Noto Sans Devanagari",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansDevanagari-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans Thai",
        encoded: include_bytes!("../fonts/NotoSansThai.ttf.zlib"),
        decoded_len: 218_652,
        index: 0,
        family_name: "Noto Sans Thai",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansThai-Regular",
        style: fontdb::Style::Normal,
        weight: 400,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans SC",
        encoded: include_bytes!("../fonts/NotoSansSC-FX058-subset.ttf.zlib"),
        decoded_len: 87_480,
        index: 0,
        family_name: "Noto Sans SC",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansSC-Thin",
        style: fontdb::Style::Normal,
        weight: 100,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans Hebrew",
        encoded: include_bytes!("../fonts/NotoSansHebrew-F266a-subset.ttf.zlib"),
        decoded_len: 6_176,
        index: 0,
        family_name: "Noto Sans Hebrew",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansHebrew-Thin",
        style: fontdb::Style::Normal,
        weight: 100,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans KR",
        encoded: include_bytes!("../fonts/NotoSansKR-F266a-subset.ttf.zlib"),
        decoded_len: 9_608,
        index: 0,
        family_name: "Noto Sans KR",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansKR-Thin",
        style: fontdb::Style::Normal,
        weight: 100,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
    BundledAsset {
        family: "Noto Sans JP",
        encoded: include_bytes!("../fonts/NotoSansJP-F266a-subset.ttf.zlib"),
        decoded_len: 14_152,
        index: 0,
        family_name: "Noto Sans JP",
        language: fontdb::Language::English_UnitedStates,
        post_script_name: "NotoSansJP-Thin",
        style: fontdb::Style::Normal,
        weight: 100,
        stretch: fontdb::Stretch::Normal,
        monospaced: false,
    },
];

/// Inflate one fixed asset. Succeeds only when the complete zlib stream,
/// checksum included, yields exactly `decoded_len` bytes and consumes every
/// input byte.
fn decode_fixed(encoded: &[u8], decoded_len: usize) -> Option<Arc<[u8]>> {
    let mut decoded = std::iter::repeat_n(0, decoded_len).collect::<Arc<[u8]>>();
    let output = Arc::get_mut(&mut decoded)?;
    let mut state = DecompressorOxide::new();
    let flags = inflate_flags::TINFL_FLAG_PARSE_ZLIB_HEADER
        | inflate_flags::TINFL_FLAG_USING_NON_WRAPPING_OUTPUT_BUF;
    let (status, consumed, produced) = decompress(&mut state, encoded, output, 0, flags);
    (status == TINFLStatus::Done && consumed == encoded.len() && produced == decoded_len)
        .then_some(decoded)
}

/// A built-in fontdb source that inflates its face on the first byte request.
struct LazyBuiltinSource {
    #[cfg(test)]
    ordinal: usize,
    encoded: &'static [u8],
    decoded_len: usize,
    decoded: OnceLock<Arc<[u8]>>,
}

impl LazyBuiltinSource {
    fn decoded(&self) -> &Arc<[u8]> {
        self.decoded.get_or_init(|| {
            // The assets are fixed inputs. `fx308_fixed_decoder_admits_exact_assets_only`
            // decodes all 32 through this function on each host that runs the
            // tests, and a reviewed wasm32 probe decoded the same assets with
            // the same flags and decoder version. A shipping wasm32 decode
            // remains a final gate.
            let decoded = decode_fixed(self.encoded, self.decoded_len)
                .expect("fixed built-in font asset failed its admitted decode");
            #[cfg(test)]
            tests::FX308_DECODES[self.ordinal].fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            decoded
        })
    }
}

impl AsRef<[u8]> for LazyBuiltinSource {
    fn as_ref(&self) -> &[u8] {
        #[cfg(test)]
        tests::FX308_PAYLOAD_REQUESTS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
        self.decoded()
    }
}

/// Each row holds one source allocation twice: typed, to reach its decoded
/// slot, and erased, as the exact Arc every registered fontdb face carries.
type RegisteredSource = (Arc<LazyBuiltinSource>, Arc<dyn AsRef<[u8]> + Send + Sync>);

static REGISTRY: OnceLock<[RegisteredSource; 32]> = OnceLock::new();

fn registry() -> &'static [RegisteredSource; 32] {
    REGISTRY.get_or_init(|| {
        std::array::from_fn(|ordinal| {
            let asset = &BUNDLED_ASSETS[ordinal];
            let typed = Arc::new(LazyBuiltinSource {
                #[cfg(test)]
                ordinal,
                encoded: asset.encoded,
                decoded_len: asset.decoded_len,
                decoded: OnceLock::new(),
            });
            let erased: Arc<dyn AsRef<[u8]> + Send + Sync> = typed.clone();
            (typed, erased)
        })
    })
}

/// Register every built-in face in public order from its admitted metadata,
/// without parsing or inflating any face.
pub(crate) fn register_bundled_faces(db: &mut fontdb::Database) {
    for (asset, (_, source)) in BUNDLED_ASSETS.iter().zip(registry()) {
        db.push_face_info(fontdb::FaceInfo {
            id: fontdb::ID::dummy(),
            source: fontdb::Source::Binary(Arc::clone(source)),
            index: asset.index,
            families: vec![(asset.family_name.to_string(), asset.language)],
            post_script_name: asset.post_script_name.to_string(),
            style: asset.style,
            weight: fontdb::Weight(asset.weight),
            stretch: asset.stretch,
            monospaced: asset.monospaced,
        });
    }
}

/// The ordinal of a registered built-in source, by Arc identity. Never
/// creates the registry, so caller-only managers leave it cold.
pub(crate) fn registered_bundled_ordinal(
    source: &Arc<dyn AsRef<[u8]> + Send + Sync>,
) -> Option<usize> {
    REGISTRY
        .get()?
        .iter()
        .position(|(_, registered)| Arc::ptr_eq(registered, source))
}

/// The process owner of one built-in face's original bytes, inflated on the
/// first request. `None` only for an ordinal outside the built-in set.
pub(crate) fn bundled_font_source(ordinal: usize) -> Option<Arc<[u8]>> {
    if ordinal >= BUNDLED_ASSETS.len() {
        return None;
    }
    Some(Arc::clone(registry()[ordinal].0.decoded()))
}

/// Returns bundled font data: `(family_name, font_bytes)` pairs.
///
/// Returns Carlito, Caladea, Liberation Sans, Liberation Serif, and Liberation
/// Mono, each with Regular, Bold, Italic, and BoldItalic variants. Gelasio keeps
/// its original upright and italic variable faces. Selawik supplies Regular and
/// Bold. Noto Sans Symbols 2 supplies only the approved subset repertoire.
///
/// Each call requests every face, so the first call inflates all 32.
pub fn bundled_font_data() -> Vec<(&'static str, &'static [u8])> {
    BUNDLED_ASSETS
        .iter()
        .zip(registry())
        .map(|(asset, (source, _))| (asset.family, source.decoded().as_ref()))
        .collect()
}

#[cfg(test)]
pub(crate) mod tests {
    use super::bundled_font_data;
    use std::collections::BTreeSet;
    use std::path::Path;
    use std::sync::atomic::AtomicUsize;

    #[test]
    fn every_bundled_font_family_has_a_licence_file() {
        let family_licences = [
            ("Caladea", "LICENSE-Caladea"),
            ("Carlito", "LICENSE-Carlito"),
            ("Gelasio", "LICENSE-Gelasio"),
            ("Selawik", "LICENSE-Selawik"),
            ("Liberation Mono", "LICENSE-Liberation"),
            ("Liberation Sans", "LICENSE-Liberation"),
            ("Liberation Serif", "LICENSE-Liberation"),
            ("Noto Sans Arabic", "LICENSE-Noto"),
            ("Noto Sans Devanagari", "LICENSE-Noto"),
            ("Noto Sans Hebrew", "LICENSE-Noto"),
            ("Noto Sans JP", "LICENSE-Noto"),
            ("Noto Sans KR", "LICENSE-Noto"),
            ("Noto Sans SC", "LICENSE-Noto"),
            ("Noto Sans Symbols 2", "LICENSE-Noto"),
            ("Noto Sans Thai", "LICENSE-Noto"),
        ];
        let bundled_families = bundled_font_data()
            .into_iter()
            .map(|(family, _)| family)
            .collect::<BTreeSet<_>>();
        let licensed_families = family_licences
            .iter()
            .map(|(family, _)| *family)
            .collect::<BTreeSet<_>>();

        assert_eq!(bundled_families, licensed_families);

        let fonts_dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("fonts");
        for (family, licence_file) in family_licences {
            assert!(
                fonts_dir.join(licence_file).is_file(),
                "{family} is missing {licence_file}"
            );
        }

        assert!(fonts_dir.join("NOTICE-Caladea").is_file());
        assert!(fonts_dir.join("NOTICE-Gelasio").is_file());
        assert!(fonts_dir.join("NOTICE-Selawik").is_file());
        assert!(fonts_dir.join("NOTICE-Noto").is_file());
        for subset_record in [
            "SUBSET-NotoSansSC.md",
            "SUBSET-NotoSansHebrew.md",
            "SUBSET-NotoSansKR.md",
            "SUBSET-NotoSansJP.md",
        ] {
            assert!(
                fonts_dir.join(subset_record).is_file(),
                "{subset_record} is missing"
            );
        }
    }

    #[test]
    fn deterministic_complex_script_fonts_cover_the_approved_fixture_repertoire() {
        let fixtures = [
            ("Noto Sans Arabic", "العربية"),
            ("Noto Sans Devanagari", "कि"),
            ("Noto Sans Thai", "ภาษาไทยยินดีต้อนรับ"),
            ("Noto Sans SC", "〈中〉、你好世界"),
            ("Noto Sans Hebrew", "שלום עולם"),
            ("Noto Sans KR", "안녕하세요 세계"),
            ("Noto Sans JP", "こんにちは、カタカナ世界"),
        ];
        for (family, text) in fixtures {
            let bytes = bundled_font_data()
                .into_iter()
                .find_map(|(candidate, bytes)| (candidate == family).then_some(bytes))
                .expect("approved family is bundled");
            let face = ttf_parser::Face::parse(bytes, 0).expect("bundled font parses");
            assert!(
                text.chars()
                    .filter(|character| !character.is_whitespace())
                    .all(|character| face.glyph_index(character).is_some()),
                "{family} misses its approved fixture repertoire"
            );
        }
    }

    // Base runs supply the authenticated retained inputs. After asset adoption,
    // ordinary tests read the same original bytes from the package's fonts directory.
    fn fx210_approved_face(tracked_name: &str, retained_name: &str) -> Vec<u8> {
        let path = match std::env::var_os("F_X210_APPROVED_FONT_INPUTS") {
            Some(directory) => std::path::PathBuf::from(directory).join(retained_name),
            None => Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("fonts")
                .join(tracked_name),
        };
        std::fs::read(&path).unwrap_or_else(|error| {
            panic!(
                "F-X210 font input precondition failed at {}: {error}",
                path.display()
            )
        })
    }

    #[test]
    fn fx210_georgia_uses_pinned_gelasio_faces_and_selected_styles() {
        let upright = fx210_approved_face("Gelasio-Regular.ttf", "Gelasio[wght].ttf");
        let italic = fx210_approved_face("Gelasio-Italic.ttf", "Gelasio-Italic[wght].ttf");
        for (bytes, is_italic) in [(&upright, false), (&italic, true)] {
            let face = ttf_parser::Face::parse(bytes, 0).expect("approved Gelasio input parses");
            assert_eq!(face.units_per_em(), 2048, "Gelasio input precondition");
            assert_eq!(face.is_italic(), is_italic, "Gelasio input precondition");
            let axes: Vec<_> = face.variation_axes().into_iter().collect();
            assert_eq!(axes.len(), 1, "Gelasio input precondition");
            assert_eq!(axes[0].tag, ttf_parser::Tag::from_bytes(b"wght"));
            assert_eq!(
                (axes[0].min_value, axes[0].def_value, axes[0].max_value),
                (400.0, 400.0, 700.0)
            );
            assert!(
                (32_u8..=126).all(|code| face.glyph_index(char::from(code)).is_some()),
                "Gelasio input ASCII coverage precondition"
            );
        }
        let mut manager = crate::FontManager::new_deterministic().expect("bundled manager loads");
        for (bold, is_italic) in [(false, false), (true, false), (false, true), (true, true)] {
            let expected = if is_italic { &italic } else { &upright };
            let id = manager
                .resolve_font(Some("Georgia"), bold, is_italic)
                .expect("Georgia resolves");
            let selected = manager.font_data(id).expect("selected Georgia data exists");
            assert_eq!(
                selected.family, "Gelasio",
                "F-X210 Georgia must select its approved bundled substitute"
            );
            assert_eq!(
                selected.data.as_ref(),
                expected.as_slice(),
                "Georgia must retain the pinned original face bytes"
            );
            assert_eq!(selected.face_index, 0);
            assert_eq!((selected.bold, selected.italic), (bold, is_italic));
            assert!(!selected.synthetic_bold && !selected.synthetic_italic);
            let coordinates = if bold {
                vec![(*b"wght", 700.0)]
            } else {
                Vec::new()
            };
            assert_eq!(selected.variations, coordinates);
            let mut reference =
                ttf_parser::Face::parse(expected, 0).expect("original reference parses");
            if bold {
                reference
                    .set_variation(ttf_parser::Tag::from_bytes(b"wght"), 700.0)
                    .expect("original weight axis exists");
            }
            let glyph = reference.glyph_index('A').expect("original face covers A");
            let advance = f64::from(
                reference
                    .glyph_hor_advance(glyph)
                    .expect("original advance exists"),
            ) * 12.0
                / f64::from(reference.units_per_em());
            let shaped = manager
                .shape_text(id, "A", 12.0)
                .expect("selected face shapes A");
            assert_eq!(shaped.glyph_ids, vec![glyph.0]);
            assert_eq!(shaped.advances.len(), 1);
            assert!(
                (shaped.width - advance).abs() < 1e-6,
                "selected style advance must match original selected-instance hmtx"
            );
            assert!((shaped.advances[0] - advance).abs() < 1e-6);
        }
    }

    #[test]
    fn fx210_segoe_ui_uses_pinned_selawik_faces_without_inventing_italic() {
        let regular = fx210_approved_face("Selawik-Regular.ttf", "selawk.ttf");
        let bold_face = fx210_approved_face("Selawik-Bold.ttf", "selawkb.ttf");
        for (bytes, weight) in [(&regular, 400), (&bold_face, 700)] {
            let face = ttf_parser::Face::parse(bytes, 0).expect("approved Selawik input parses");
            assert_eq!(face.units_per_em(), 2048, "Selawik input precondition");
            assert_eq!(
                face.weight().to_number(),
                weight,
                "Selawik input precondition"
            );
            assert!(
                !face.is_italic() && !face.is_variable(),
                "Selawik has no genuine italic or variable face"
            );
            assert!(
                (32_u8..=126).all(|code| face.glyph_index(char::from(code)).is_some()),
                "Selawik input ASCII coverage precondition"
            );
        }
        let mut manager = crate::FontManager::new_deterministic().expect("bundled manager loads");
        for (bold, italic) in [(false, false), (true, false), (false, true), (true, true)] {
            let expected = if bold { &bold_face } else { &regular };
            let id = manager
                .resolve_font(Some("Segoe UI"), bold, italic)
                .expect("Segoe UI resolves");
            let selected = manager
                .font_data(id)
                .expect("selected Segoe UI data exists");
            assert_eq!(
                selected.family, "Selawik",
                "F-X210 Segoe UI must select its approved bundled substitute"
            );
            assert_eq!(
                selected.data.as_ref(),
                expected.as_slice(),
                "Segoe UI must retain the pinned original face bytes"
            );
            assert_eq!(selected.face_index, 0);
            assert_eq!((selected.bold, selected.italic), (bold, italic));
            assert!(!selected.synthetic_bold);
            assert_eq!(selected.synthetic_italic, italic);
            assert!(selected.variations.is_empty());
            let reference =
                ttf_parser::Face::parse(expected, 0).expect("original reference parses");
            let glyph = reference.glyph_index('A').expect("original face covers A");
            let advance = f64::from(
                reference
                    .glyph_hor_advance(glyph)
                    .expect("original advance exists"),
            ) * 12.0
                / f64::from(reference.units_per_em());
            let shaped = manager
                .shape_text(id, "A", 12.0)
                .expect("selected face shapes A");
            assert_eq!(shaped.glyph_ids, vec![glyph.0]);
            assert_eq!(shaped.advances.len(), 1);
            assert!(
                (shaped.width - advance).abs() < 1e-6,
                "Selawik synthesis must preserve original source advance"
            );
            assert!((shaped.advances[0] - advance).abs() < 1e-6);
        }
    }

    #[test]
    fn fx210_new_bundled_substitutes_do_not_override_caller_labelled_styles() {
        // Existing Caladea faces deliberately carry caller labels. This checks
        // byte ownership and CSS style ranking, not authentic Georgia metrics.
        let caller_faces: Vec<_> = bundled_font_data()
            .into_iter()
            .filter(|(family, _)| *family == "Caladea")
            .map(|(_, bytes)| bytes)
            .collect();
        assert_eq!(caller_faces.len(), 4);
        let mut inputs = Vec::new();
        for family in ["Georgia", "Segoe UI"] {
            for bytes in &caller_faces {
                inputs.push(crate::FontFile {
                    family: family.to_owned(),
                    data: bytes.to_vec().into(),
                });
            }
        }
        let mut manager = crate::FontManager::new_deterministic().unwrap();
        assert!(manager.load_additional_fonts(&inputs));
        for family in ["Georgia", "Segoe UI"] {
            for (bold, italic) in [(false, false), (true, false), (false, true), (true, true)] {
                let expected = caller_faces
                    .iter()
                    .find(|bytes| {
                        let face = ttf_parser::Face::parse(bytes, 0).unwrap();
                        face.is_bold() == bold && face.is_italic() == italic
                    })
                    .expect("four genuine caller styles exist");
                let id = manager.resolve_font(Some(family), bold, italic).unwrap();
                let selected = manager.font_data(id).unwrap();
                assert_eq!(selected.family, "Caladea");
                assert_eq!(selected.data.as_ref(), *expected);
                assert_eq!(selected.face_index, 0);
                assert_eq!((selected.bold, selected.italic), (bold, italic));
                assert!(!selected.synthetic_bold && !selected.synthetic_italic);
                assert!(selected.variations.is_empty());
                let repeat = manager.resolve_font(Some(family), bold, italic).unwrap();
                assert_eq!(repeat, id, "warm selection retains exact caller identity");
                let repeated = manager.font_data(repeat).unwrap();
                assert_eq!(repeated.data.as_ref(), selected.data.as_ref());
                assert_eq!(repeated.family, selected.family);
                assert_eq!(repeated.face_index, selected.face_index);
                assert_eq!(
                    (repeated.bold, repeated.italic),
                    (selected.bold, selected.italic)
                );
                assert_eq!(repeated.variations, selected.variations);
                assert_eq!(
                    (repeated.synthetic_bold, repeated.synthetic_italic),
                    (selected.synthetic_bold, selected.synthetic_italic)
                );
            }
        }
    }

    #[test]
    fn fx210_selawik_regular_retains_bounded_ascii_and_word_metric_contract() {
        let bytes = include_bytes!("../fonts/Selawik-Regular.ttf");
        let reference = ttf_parser::Face::parse(bytes, 0).unwrap();
        let mut manager = crate::FontManager::new_deterministic().unwrap();
        let id = manager
            .resolve_font(Some("Segoe UI"), false, false)
            .unwrap();
        assert_eq!(
            manager.font_data(id).unwrap().data.as_ref(),
            bytes.as_slice()
        );
        for code in 32_u8..=126 {
            let character = char::from(code);
            let glyph = reference
                .glyph_index(character)
                .expect("approved ASCII is covered");
            let expected = f64::from(reference.glyph_hor_advance(glyph).unwrap());
            let shaped = manager
                .shape_text(id, &character.to_string(), 2048.0)
                .unwrap();
            assert_eq!(shaped.glyph_ids, vec![glyph.0]);
            assert_eq!(shaped.advances, vec![expected]);
            assert_eq!(shaped.width, expected);
        }
        // Authenticated Selawik1.01 and private SegoeUI5.31 share these Windows
        // units. This does not assert kerning, generic hhea or Bold parity.
        let word = manager.word_line_metrics(id, 2048.0).unwrap();
        assert_eq!(word.units_per_em, 2048);
        assert_eq!(
            (word.ascent, word.descent, word.line_gap),
            (2210.0, 514.0, 0.0)
        );
        let generic = manager.metrics(id, 2048.0).unwrap();
        assert_eq!(generic.ascent, f64::from(reference.ascender()));
        assert_eq!(generic.descent, -f64::from(reference.descender()));
        assert_eq!(generic.line_gap, f64::from(reference.line_gap()));
    }

    #[test]
    fn fx210_approved_symbol_subset_covers_only_its_seventeen_semantic_inputs() {
        let bytes = include_bytes!("../fonts/NotoSansSymbols2-bullets-subset.ttf");
        let face = ttf_parser::Face::parse(bytes, 0).unwrap();
        let characters = [
            '\u{21e8}', '\u{25c6}', '\u{25fb}', '\u{2610}', '\u{2611}', '\u{2612}', '\u{2713}',
            '\u{2717}', '\u{274d}', '\u{2751}', '\u{2752}', '\u{2756}', '\u{2794}', '\u{27a2}',
            '\u{29eb}', '\u{2b25}', '\u{2b27}',
        ];
        assert_eq!(face.units_per_em(), 1000);
        for tag in [b"COLR", b"CBDT", b"SVG "] {
            assert!(
                face.raw_face()
                    .table(ttf_parser::Tag::from_bytes(tag))
                    .is_none(),
                "approved semantic fallback stays monochrome"
            );
        }
        assert!(face.glyph_index('A').is_none());
        assert!(
            face.glyph_index('\u{f0a7}').is_none(),
            "the subset is Unicode coverage, not a rewritten symbol cmap"
        );
        let mut manager = crate::FontManager::new_deterministic().unwrap();
        let id = manager
            .resolve_font(Some("Noto Sans Symbols 2"), false, false)
            .unwrap();
        let selected = manager.font_data(id).unwrap();
        assert_eq!(selected.family, "Noto Sans Symbols 2");
        assert_eq!(selected.data.as_ref(), bytes.as_slice());
        assert!(!selected.synthetic_bold && !selected.synthetic_italic);
        assert!(selected.variations.is_empty());
        for character in characters {
            let glyph = face
                .glyph_index(character)
                .expect("all seventeen semantic inputs are covered");
            assert_ne!(glyph.0, 0);
            let shaped = manager
                .shape_text(id, &character.to_string(), 1000.0)
                .unwrap();
            assert_eq!(shaped.glyph_ids, vec![glyph.0]);
            assert_eq!(
                shaped.advances,
                vec![f64::from(face.glyph_hor_advance(glyph).unwrap())]
            );
        }
    }

    pub(crate) static FX308_PAYLOAD_REQUESTS: AtomicUsize = AtomicUsize::new(0);
    pub(crate) static FX308_DECODES: [AtomicUsize; 32] = [const { AtomicUsize::new(0) }; 32];

    pub(crate) fn fx308_registry_initialized() -> bool {
        super::REGISTRY.get().is_some()
    }

    fn fx308_embedded_inventory() -> Vec<(usize, usize)> {
        super::BUNDLED_ASSETS
            .iter()
            .map(|asset| (asset.encoded.len(), asset.decoded_len))
            .collect()
    }

    /// Original font files in public `bundled_font_data` order, read from the
    /// package so the comparison never borrows the production table.
    pub(crate) const FX308_ORIGINAL_FILES: [&str; 32] = [
        "Carlito-Regular.ttf",
        "Carlito-Bold.ttf",
        "Carlito-Italic.ttf",
        "Carlito-BoldItalic.ttf",
        "Caladea-Regular.ttf",
        "Caladea-Bold.ttf",
        "Caladea-Italic.ttf",
        "Caladea-BoldItalic.ttf",
        "Gelasio-Regular.ttf",
        "Gelasio-Italic.ttf",
        "Selawik-Regular.ttf",
        "Selawik-Bold.ttf",
        "NotoSansSymbols2-bullets-subset.ttf",
        "LiberationSans-Regular.ttf",
        "LiberationSans-Bold.ttf",
        "LiberationSans-Italic.ttf",
        "LiberationSans-BoldItalic.ttf",
        "LiberationSerif-Regular.ttf",
        "LiberationSerif-Bold.ttf",
        "LiberationSerif-Italic.ttf",
        "LiberationSerif-BoldItalic.ttf",
        "LiberationMono-Regular.ttf",
        "LiberationMono-Bold.ttf",
        "LiberationMono-Italic.ttf",
        "LiberationMono-BoldItalic.ttf",
        "NotoSansArabic.ttf",
        "NotoSansDevanagari.ttf",
        "NotoSansThai.ttf",
        "NotoSansSC-FX058-subset.ttf",
        "NotoSansHebrew-F266a-subset.ttf",
        "NotoSansKR-F266a-subset.ttf",
        "NotoSansJP-F266a-subset.ttf",
    ];

    pub(crate) fn fx308_originals() -> Vec<Vec<u8>> {
        let fonts = Path::new(env!("CARGO_MANIFEST_DIR")).join("fonts");
        FX308_ORIGINAL_FILES
            .iter()
            .map(|name| std::fs::read(fonts.join(name)).expect("original TTF custody"))
            .collect()
    }

    #[test]
    fn fx308_artifact_size_inventory() {
        let originals = fx308_originals();
        let public = bundled_font_data();
        assert_eq!(public.len(), 32);
        for (ordinal, ((_, bytes), original)) in public.iter().zip(&originals).enumerate() {
            assert!(*bytes == original.as_slice(), "public bytes {ordinal}");
        }
        let decoded = originals.iter().map(Vec::len).sum::<usize>();
        assert_eq!(decoded, 9_344_052);
        let inventory = fx308_embedded_inventory();
        assert_eq!(inventory.len(), 32);
        for (ordinal, ((_, declared), original)) in inventory.iter().zip(&originals).enumerate() {
            assert_eq!(*declared, original.len(), "declared length {ordinal}");
        }
        let embedded = inventory
            .iter()
            .map(|(embedded, _)| embedded)
            .sum::<usize>();
        eprintln!("FX308_SIZE_INVENTORY embedded={embedded} decoded={decoded}");
        assert_eq!(
            embedded, 4_784_354,
            "built-in payloads are stored compressed"
        );
        let manifest =
            std::fs::read_to_string(Path::new(env!("CARGO_MANIFEST_DIR")).join("Cargo.toml"))
                .unwrap();
        for pattern in [
            "\"fonts/*.ttf\"",
            "\"fonts/*.ttf.zlib\"",
            "\"fonts/LICENSE-*\"",
            "\"fonts/NOTICE-*\"",
            "\"fonts/SUBSET-*.md\"",
        ] {
            assert!(manifest.contains(pattern), "package include {pattern}");
        }
        let fonts = Path::new(env!("CARGO_MANIFEST_DIR")).join("fonts");
        for (name, (embedded, _)) in FX308_ORIGINAL_FILES.iter().zip(&inventory) {
            let encoded = std::fs::metadata(fonts.join(format!("{name}.zlib")))
                .expect("encoded asset beside its original");
            assert_eq!(encoded.len() as usize, *embedded, "{name}");
        }
    }

    #[test]
    fn fx308_fixed_decoder_admits_exact_assets_only() {
        let originals = fx308_originals();
        for (ordinal, (asset, original)) in super::BUNDLED_ASSETS.iter().zip(&originals).enumerate()
        {
            let decoded = super::decode_fixed(asset.encoded, asset.decoded_len)
                .unwrap_or_else(|| panic!("asset {ordinal} is admitted"));
            assert!(
                decoded.as_ref() == original.as_slice(),
                "exact bytes {ordinal}"
            );
            let mut checksum = asset.encoded.to_vec();
            *checksum.last_mut().unwrap() ^= 1;
            let truncated = &asset.encoded[..asset.encoded.len() - 1];
            let mut trailing = asset.encoded.to_vec();
            trailing.push(0);
            for (control, encoded, length) in [
                ("checksum", checksum.as_slice(), asset.decoded_len),
                ("truncated", truncated, asset.decoded_len),
                ("trailing", trailing.as_slice(), asset.decoded_len),
                ("short output", asset.encoded, asset.decoded_len - 1),
                ("long output", asset.encoded, asset.decoded_len + 1),
            ] {
                assert!(
                    super::decode_fixed(encoded, length).is_none(),
                    "{control} control {ordinal} must be refused"
                );
            }
        }
    }
}
