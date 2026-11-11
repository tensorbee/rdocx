# F-X308 derived FaceInfo metadata audit, pass1

Independent reviewer: cell_picture_review. Derivation author: Root. This is a new audit of the post-manifest FACE_METADATA.json, not retrospective credit from the earlier original-probe observation review. No canonical/source/derived file changed. No probe, compiler, font parser, font load, decoder, product import or target execution ran.

## Verdict and custody

Zero defects, zero smells, zero nits in the exact derived-data-to-retained-output join. Every32 metadata row matches the actual retained stdout field for field. This is not qualification of future generated source constants, lazy Source owners, alternate features/targets, font selection/layout, output, memory or F308 completion.

Audited canonical archive `.claude/scratch/S96.1-design-inputs/f-x308/original-face-metadata-1`:

- FACE_METADATA.json SHA256 `7533d33d5a5526a5b8ac792378a67e6266372b76f68837cc6bf096c49b7e7a08`,12162bytes.
- run.stdout SHA256 `1db683435c00509906af7e9a5cb01f644e06922b28f173f388802cd8fad3c5c5`,3617bytes,32 actual rows.
- Original MANIFEST.json SHA256 `a650e8b361eb6b86abb0436106d7c69c1eabdc1744ce981a6757767f1fef5b7f` has SEVEN members and does NOT contain FACE_METADATA.json. All seven archived members still match their manifest hashes/sizes. The original pending-review label stays historical.
- probe.rs SHA256 `0e1d362a30ed82cb2df502e1f3842cadc74bd73abfacf50576ba4b8c698714e1`, EXECUTION.json `806e6ab8537f4b5dab117c93e7749bb2a40f441b9c778668d332c81f228f8d11`.
- The actual executed input TSV at `/private/tmp/s961-fixed-font-miniz-probe-1/INPUTS.tsv` remains `4d46761764f95bc5713e15e752bff02584224b7302e494c71e05b598587667e6`, matching both recorded guards and actual run argv. Original execution/cached dependency limits remain those in `.claude/reviews/F-X308-original-face-metadata-observation-pass-1.md:18` and its final provenance section. They are consumed, not expanded into a new full producer proof.

## Exact textual audit

Read the complete derived JSON, raw stdout/stderr, helper, execution receipt and actual locked fontdb0.23 FaceInfo/load/parser definitions. Stdlib textual comparison required ten raw columns per row and exact ordered equality for ordinal, observed local ID, index, PostScript string, COMPLETE ordered family/language pairs, style, numeric weight, stretch and monospaced boolean. Rust Debug string values were treated as text/quoted strings, not parsed as font tables. No row was inferred from a filename or expected family label. The JSON input_stdout_sha256 exactly names the raw file just compared.

Ordinals are exactly0..31 in order, local observed IDs are32 distinct strings, and every last raw source-equality column is true. The helper actually reads TSV field1 at probe.rs:9, loads that original at:11, then checks selected source bytes and face index through with_face_data at:15-17 before printing metadata at:18-21. That source join is an OBSERVED prior probe result, not a new font operation in this audit. Encoded TSV field2 was not loaded/decoded by this metadata probe.

The32 TSV source basenames/order match the PRODUCTION include_bytes roster in `crates/oxml-layout/src/bundled_fonts.rs:36` through its function end. Each original source path has matching before/after recorded SHA in EXECUTION.json. No repeated full font-asset parsing or payload verification was needed. One review utility first scanned include_bytes across the whole file and its assertion failed on two cfg(test) includes. Restricting the text scan to the source before cfg(test) established the actual32 production entries. This is a retained audit utility premise failure, not a metadata mismatch, source tampering or a product result. The prior observation audit already discloses the same production/test distinction.

| Ordinal | Exact original source basename in executed TSV | Raw row | Derived row start | Audit |
|---|---|---|---|---|
| 0 | Carlito-Regular.ttf | run.stdout:1 | FACE_METADATA.json:6 | All fields exact |
| 1 | Carlito-Bold.ttf | run.stdout:2 | FACE_METADATA.json:22 | All fields exact |
| 2 | Carlito-Italic.ttf | run.stdout:3 | FACE_METADATA.json:38 | All fields exact |
| 3 | Carlito-BoldItalic.ttf | run.stdout:4 | FACE_METADATA.json:54 | All fields exact |
| 4 | Caladea-Regular.ttf | run.stdout:5 | FACE_METADATA.json:70 | All fields exact |
| 5 | Caladea-Bold.ttf | run.stdout:6 | FACE_METADATA.json:86 | All fields exact |
| 6 | Caladea-Italic.ttf | run.stdout:7 | FACE_METADATA.json:102 | All fields exact |
| 7 | Caladea-BoldItalic.ttf | run.stdout:8 | FACE_METADATA.json:118 | All fields exact |
| 8 | Gelasio-Regular.ttf | run.stdout:9 | FACE_METADATA.json:134 | All fields exact |
| 9 | Gelasio-Italic.ttf | run.stdout:10 | FACE_METADATA.json:150 | All fields exact |
| 10 | Selawik-Regular.ttf | run.stdout:11 | FACE_METADATA.json:166 | All fields exact |
| 11 | Selawik-Bold.ttf | run.stdout:12 | FACE_METADATA.json:182 | All fields exact |
| 12 | NotoSansSymbols2-bullets-subset.ttf | run.stdout:13 | FACE_METADATA.json:198 | All fields exact |
| 13 | LiberationSans-Regular.ttf | run.stdout:14 | FACE_METADATA.json:214 | All fields exact |
| 14 | LiberationSans-Bold.ttf | run.stdout:15 | FACE_METADATA.json:230 | All fields exact |
| 15 | LiberationSans-Italic.ttf | run.stdout:16 | FACE_METADATA.json:246 | All fields exact |
| 16 | LiberationSans-BoldItalic.ttf | run.stdout:17 | FACE_METADATA.json:262 | All fields exact |
| 17 | LiberationSerif-Regular.ttf | run.stdout:18 | FACE_METADATA.json:278 | All fields exact |
| 18 | LiberationSerif-Bold.ttf | run.stdout:19 | FACE_METADATA.json:294 | All fields exact |
| 19 | LiberationSerif-Italic.ttf | run.stdout:20 | FACE_METADATA.json:310 | All fields exact |
| 20 | LiberationSerif-BoldItalic.ttf | run.stdout:21 | FACE_METADATA.json:326 | All fields exact |
| 21 | LiberationMono-Regular.ttf | run.stdout:22 | FACE_METADATA.json:342 | All fields exact |
| 22 | LiberationMono-Bold.ttf | run.stdout:23 | FACE_METADATA.json:358 | All fields exact |
| 23 | LiberationMono-Italic.ttf | run.stdout:24 | FACE_METADATA.json:374 | All fields exact |
| 24 | LiberationMono-BoldItalic.ttf | run.stdout:25 | FACE_METADATA.json:390 | All fields exact |
| 25 | NotoSansArabic.ttf | run.stdout:26 | FACE_METADATA.json:406 | All fields exact |
| 26 | NotoSansDevanagari.ttf | run.stdout:27 | FACE_METADATA.json:422 | All fields exact |
| 27 | NotoSansThai.ttf | run.stdout:28 | FACE_METADATA.json:438 | All fields exact |
| 28 | NotoSansSC-FX058-subset.ttf | run.stdout:29 | FACE_METADATA.json:454 | All fields exact |
| 29 | NotoSansHebrew-F266a-subset.ttf | run.stdout:30 | FACE_METADATA.json:470 | All fields exact |
| 30 | NotoSansKR-F266a-subset.ttf | run.stdout:31 | FACE_METADATA.json:486 | All fields exact |
| 31 | NotoSansJP-F266a-subset.ttf | run.stdout:32 | FACE_METADATA.json:502 | All fields exact |

All32 actual face indices are0. They were compared to the raw index, not guessed from .ttf extensions. All stretches are Normal. Every actual family list contains its printed name and English_UnitedStates language in the same order. Ordinals21..24 alone are monospaced. Ordinals28..31 are the actual Noto SC/Hebrew/KR/JP subset Thin PostScript names and weight100, not Regular/400. Every other numeric weight/style/PostScript/family field also matches independently, including700 bold and Italic rows. Sources: archive run.stdout:1 through:32 and the derived row citations above.

## FaceInfo and actual Source boundary

Locked primary source `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/fontdb-0.23.0/src/lib.rs:811` defines id, source, index, families, post_script_name, style, weight, stretch and monospaced. All display/selection fields are represented exactly in JSON. Source is not a serialized Binary Arc in this private metadata file. Its ordinal joins to the exact executed TSV original and the helper's actual selected-byte/index equality. `load_font_data:195` wraps those actual loaded bytes in Source::Binary, `load_font_source:203` assigns local database IDs per accepted face, and parse_face_info:1034 retains that source/index and derives the printed fields. Thus the existing observed Source association is supported separately, rather than invented as an omitted JSON string field.

The IDs are observed handles of this fresh host database, not durable source identities or constants to transplant into another manager. Database defaults/query policy are not FaceInfo fields and were not generated by this JSON. Future push_face_info/lazy initialization must bind authentic actual Source owners, current ordinal/insertion order and its actual ID assignment under the full F308/F300 contract. JSON metadata agreement alone does not prove those future producers or the compressed AsRef/error contract. It also does not authorize changing weight100 to a name-based400 or treating index0 as a universal font rule.

## Categories and limits

- Derived-field correctness: zero findings. Exact32-row/whole-field equality to retained actual output.
- Source/index/ordinal custody: zero findings within the executed original-host observation and current production text roster.
- Format/API/lifetime: zero new findings. This is a private data record, with no runtime Source object, public API or owner retention implemented.
- Tests/evidence: zero findings in this derivation audit. Prior actual execution/provenance limits and all future implementation/final gates remain explicit.
- Smells: zero.
- Nits: zero.

Only private review output was written. No historical manifest/review was modified or given later-derived credit. This pass ends at this report. Root owns any generated table contract, canonical adoption, implementation and future verification.
