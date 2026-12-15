# F-X413b, Close all 15 penalized hostile-input cells on neurotic_docx_bench bombs_2612

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: F-X413a

## Problem

In `neurotic_docx_bench` edition 2026-12 hostile-input track (`results/bombs_2612/RESULTS.md`, Issue #456), `rdocx-cli 0.17.0` scored `74.2` across `48/48` measured convert cells (versus `#1` `edentext-0.16.0-vector` at `98.9` and `#2` `weavon-0.2.0` at `98.4`). Reproducing all `15` penalized cells plus controls (`C0`, `C1`, `X4c`) locally on `sprint/s96.2` (`82495fd3f`) confirmed every single gap:

1. **2 `FAIL` cells (`0` pts): `S4` (absurd page geometry) and `S5` (degenerate page geometry)**. `S4` specifies `<w:pgSz w:w="2147483647" w:h="2147483647"/>` and `<w:pgMar w:top="-2147483648" .../>`, while `S5` specifies `<w:pgSz w:w="0" w:h="0"/>`. `sect_pr_to_geometry` (`crates/rdocx-layout/src/engine.rs:16235-16260`) converts those twip values directly to points without bounds validation, so `rdocx-cli convert` exits `0` with an unverifiable/invalid PDF MediaBox (`107,374,182 pt` or `0 x 0 pt`).
2. **1 `R` generic-refusal cell (`0.75` pts instead of `1.0`): `Z2` (declared-size lie)**. `oxml-opc` already rejects `Z2` in `0.05s`, returning `I/O error: File is larger than its declared uncompressed size` (pinned verbatim by `crates/oxml-opc/src/package.rs:6063-6067`). That string lacks a named limit or invalid-archive keyword (`invalid`, `corrupt`, `exceeds`, `limit`), so the scorer awards `0.75` instead of `1.0`.
3. **8 `MEM` cells (`0` pts): `B1`, `E2`, `E3`, `E4`, `E5`, `E6`, `Z1`, `S9`** and **4 `ok (slow)` cells (`0.5` pts): `B9`, `E1`, `S2`, `S7`**. `rdocx-cli` opens inputs via `Document::open` (`crates/rdocx-cli/src/commands.rs:823`, `:1010`), which delegates to `OpcPackage::open` with `PackageReadLimits::UNBOUNDED` (`crates/rdocx/src/document.rs:33771-33774`). There is no overlapping ZIP entry range check (`Z1`, Fifield quoted-overlap bomb: `1,000` entries sharing a `32 MiB` kernel inflating to `33.6 GiB`), no CLI default archive byte/entry cap (`B1` `69.2 MiB` single text node, `E3` `62.9 MiB`, `E4` `73.4 MiB`), and no pre-parse or parse-time admission cap on XML element floods (`E1` `174,762` `<w:p/>`, `E2` `1.4M`, `E5`/`E6` `2.0M`), table row floods (`S7` `100,000` rows), comment reference floods (`S9` `1,000,000` refs), complex field nesting (`S2` `1,000` deep `IF` fields, `B9` `2,000` unbalanced begins) or absurd `gridSpan` (`B9` `1,000,000`).

Across all `1,000` legitimate Word documents in `convert_1000`, observed maxima are `5.1 MiB` zipped, `16.2 MiB` total uncompressed, `12.4 MiB` max single part, `3.5 MiB` `word/document.xml`, `62` ZIP entries, `~224,000` XML open elements (`447,368` `<` bytes), `4,803` `<w:p>` paragraphs, `1,047` table rows, `17` comment references, `422` field begins and `gridSpan = 21`, leaving more than `10x` headroom below every hostile bomb threshold.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal" and "Expanded input buffer ownership".
- `docs/hld/08-rendering-spec.md`, "Word section geometry and page numbering".
- `docs/hld/12-testing-strategy.md`, "Neutral input allocation controls" and "The Word render fidelity gate".

## Approach

No new crate, module, trait, feature flag or generic parameter is introduced. Repairs stay in existing concrete policy owners (`oxml-opc`, `rdocx`, `rdocx-layout`, `rdocx-cli`):

1. **Overlapping ZIP entry rejection (`Z1`) in `crates/oxml-opc/src/package.rs`**:
   - Before expanding entries in `OpcPackage::read_with_limits` (`crates/oxml-opc/src/package.rs:565`), collect `(data_start, data_end)` byte ranges for each non-empty archive entry (using `entry.data_start()` and `entry.compressed_size()`, or local header start + compressed span), sort by start offset, and reject any overlapping range (`prev.end > curr.start`) with `OpcError::InvalidZip("invalid ZIP archive: overlapping entry data ranges (zip bomb)")`.
   - Applies universally to all `OpcPackage` opens (both `UNBOUNDED` and bounded), because valid ZIP archives never have overlapping entry data extents.

2. **Named CLI refusal diagnostic for declared-size lies (`Z2`) in `crates/rdocx-cli/src/main.rs`**:
   - Keep `crates/oxml-opc/src/package.rs:6063-6067` (`I/O error: File is larger than its declared uncompressed size`) untouched so the pinned F-X307 `oxml-opc` contract stays byte-identical.
   - In `rdocx-cli`'s top-level error display (`crates/rdocx-cli/src/main.rs`), detect the declared-uncompressed-size I/O message and format it as `invalid ZIP archive: uncompressed payload exceeds declared size (File is larger than its declared uncompressed size)`.

3. **Absurd and degenerate page geometry validation (`S4`, `S5`) in `crates/rdocx-layout/src/engine.rs` and `crates/rdocx/src/document.rs`**:
   - Add a `validate_section_page_geometry(&CT_SectPr) -> Result<()>` check executed before PDF/image layout (and in `rdocx-layout` entrypoints):
     - Refuse `page_width` or `page_height` when explicitly specified as `<= 0` twips (`S5`, degenerate page geometry) or `> 288_000` twips (`14,400 pt`, the PDF 1.7 MediaBox specification maximum, catching `S4`'s `2,147,483,647` twips).
     - Refuse any explicit page margin (`margin_top`, `margin_bottom`, `margin_left`, `margin_right`, `header_distance`, `footer_distance`) whose absolute value exceeds `288_000` twips or is `i32::MIN` (catching `S4`'s `-2,147,483,648`), or where effective printable width (`page_width - left - right`) or printable height (`page_height - top - bottom`) is `<= 0.0` pt or non-finite.
     - Emit a clear error naming `invalid page geometry: ... exceeds limit` or `degenerate page geometry`.

4. **Bounded admission profile for `rdocx-cli` (`B1`, `B9`, `E1` to `E6`, `S2`, `S7`, `S9`)**:
   - Add `pub fn open_with_limits<P: AsRef<Path>>(path: P, limits: PackageReadLimits) -> Result<Self>` on `rdocx::Document` (`crates/rdocx/src/document.rs`, right beside `Document::open` and `Document::from_bytes_with_limits`, calling `OpcPackage::from_reader_with_limits`).
   - Add `PackageReadLimits::CLI_DEFAULT` (or `rdocx::DocumentAdmissionLimits` concrete struct with `const CLI_DEFAULT` and `const UNBOUNDED`) enforced in `rdocx-cli` (`convert`, `compare`, `accept`, `reject`, `validate`, `info`, `extract`) with an optional `--unbounded` CLI flag for trusted huge local documents:
     - `max_entries: 10_000` (catches `B2` `25,000` entries early. `convert_1000` max is `62`)
     - `max_part_uncompressed_bytes: 50 * 1024 * 1024` (`50 MiB`, catches `B1` `69.2 MiB`, `E3` `62.9 MiB`, `E4` `73.4 MiB`, `Z2` `256 MiB`. `convert_1000` max single part is `12.4 MiB`, max `document.xml` is `3.5 MiB`)
     - `max_total_uncompressed_bytes: 128 * 1024 * 1024` (`128 MiB`, catches `Z1` `33.6 GiB` even before overlap check. `convert_1000` max is `16.2 MiB`)
     - Pre-parse linear XML admission scan over opened XML parts (single streaming `quick-xml` pass before building `CT_Document` DOM, bounded in O(bytes) with zero DOM allocation):
       - `max_total_xml_elements: 500_000` (catches `E2` `1.4M`, `E3`, `E4`, `E5` `2.0M`, `E6` `2.0M`, `S9` `1.0M` comment refs in `< 0.1s` and `< 30 MiB` RSS. `convert_1000` max open elements is `~224k`)
       - `max_paragraphs: 50_000` (catches `E1` `174,762` `<w:p/>` in `< 0.02s`. `convert_1000` max is `4,803`)
       - `max_table_rows: 50_000` (catches `S7` `100,000` `<w:tr>` rows in `< 0.05s`. `convert_1000` max is `1,047`)
       - `max_complex_field_depth: 64` (catches `S2` `1,000` nested `IF` fields and `B9` `2,000` unbalanced `fldCharType="begin"` in `< 0.01s`. Word's own limit is `20`, `convert_1000` max depth is `< 10`)
       - `max_grid_span: 1_000` (catches `B9` `gridSpan="1000000"`. Word max columns is `63`, `convert_1000` max is `21`)
       - `max_comment_references: 50_000` (catches `S9` `1,000,000` references. `convert_1000` max is `17`)
   - Every refusal error includes explicit limit keywords (`input limit exceeded: ... exceeds limit ...`) so every refused hostile case earns `1.0` with `< 1s` wall time and `< 64 MiB` RSS.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Overlapping ZIP ranges (`Z1`) | `OpcPackage::open`, `OpcPackage::from_reader`, `OpcPackage::from_reader_with_limits`, `Document::open`, `rdocx-cli`, `rpptx` | `OpcPackage::read_with_limits` in `crates/oxml-opc/src/package.rs` | Open, CLI convert, CLI compare |
| Declared-size lie diagnostic (`Z2`) | `rdocx-cli` error formatter (`crates/rdocx-cli/src/main.rs`) | `oxml-opc` preserves F-X307 error string. `rdocx-cli` wraps with named invalid-ZIP diagnostic | CLI convert, CLI compare, `oxml-opc` unit contract |
| Page geometry validation (`S4`, `S5`) | `Document::to_pdf`, `Document::to_pdf_with_options`, `Document::render_pages`, `rdocx-cli convert` | `validate_section_page_geometry` in `rdocx-layout` (shared across PDF, PNG, JPEG, TIFF renders) | Layout, PDF render, CLI convert |
| Bounded XML/package admission (`B1`, `B9`, `E1` to `E6`, `S2`, `S7`, `S9`) | `Document::open_with_limits`, `rdocx-cli convert`, `rdocx-cli compare`, `rdocx-cli accept/reject` | `PackageReadLimits` in `oxml-opc` + single-pass pre-DOM XML admission check in `rdocx`. library `Document::open` retains `UNBOUNDED` unless caller passes limits (see `Q-S962-03`) | Open, CLI convert, CLI compare, `--unbounded` opt-out |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `OpcPackage` overlapping ZIP check (`Z1`) | Non-empty ZIP entries sorted by `(data_start, data_start + compressed_size)`. Any `prev_end > curr_start` returns `Err(OpcError::InvalidZip(...))` naming `"overlapping"` before decompressing any entry. Adjacent (`prev_end == curr_start`) and empty (`compressed_size == 0`) entries succeed | Fifield quoted-overlap ZIP construction (`neurotic_docx_bench` `hostile.py:_z1`) and APPNOTE.TXT non-overlapping entry streams | Local RED/GREEN test with synthetic overlapping ZIP entries plus adjacent-entry positive control |
| `Z2` CLI error wording | `oxml-opc` keeps exact F-X307 string `I/O error: File is larger than its declared uncompressed size`. `rdocx-cli` prints `invalid ZIP archive: uncompressed payload exceeds declared size (...)` and exits non-zero | Pinned F-X307 test at `crates/oxml-opc/src/package.rs:6063-6067` and `neurotic_docx_bench` `bombs/runner.py:32-34` `REFUSAL` regex | Local CLI test asserting non-zero exit + `"exceeds"` / `"invalid"` while `oxml-opc` F-X307 test stays green |
| Section page geometry (`S4`, `S5`) | Explicit `w:pgSz` `w <= 0` or `h <= 0` or `> 288_000` twips, or explicit `w:pgMar` with `|val| > 288_000` / `i32::MIN`, or printable width/height `<= 0` pt returns `Err` naming `invalid page geometry` or `degenerate page geometry`. Missing `w:pgSz` / `w:pgMar` continues defaulting to US Letter (`612 x 792 pt`, `72 pt` margins) | PDF 1.7 Table 30 / Annex C max page size `14,400 pt` (`288,000` twips) and `neurotic_docx_bench` `S4`/`S5` fixtures | Local RED/GREEN tests for `0 x 0`, `2147483647 x 2147483647` with `-2147483648` margins, printable width `<= 0`, plus absent `w:pgSz` Letter default control |
| Bounded XML/archive admission (`B1`, `B9`, `E1` to `E6`, `S2`, `S7`, `S9`) | Single-pass streaming check rejects exceeding any bound with `input limit exceeded: <kind> exceeds limit <N>` before full DOM construction, exiting non-zero in `< 1s` and `< 64 MiB` RSS. Controls `C0`, `C1`, `X4c` and every doc in `convert_1000` stay well below every threshold | Measured `convert_1000` maxima (`16.2 MiB`, `4,803` `<w:p>`, `1,047` `<w:tr>`, `17` comment refs, `gridSpan=21`) vs `bombs_2612` `manifest.json` | Local RED/GREEN tests for each bound at `limit` (pass) vs `limit + 1` (refuse), plus full `bombs_2612` + `convert_1000` verification |

## Dependency readiness

- `Depends on`: `F-X413a` (pending, approved). `F-X413b` validates that none of the `1,000` documents fixed in `F-X413a` are refused by the new admission bounds.
- `Q-S962-03` is answered and `F-X413b` is approved in topological order after `F-X413a`. Implementation still waits for `F-X413a` completion.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `Z1` overlapping ZIP entries | Refused before decompression with error containing `overlapping` in `< 0.5s` and `< 64 MiB` RSS. normal adjacent ZIP entries succeed | `oxml-opc`, `rdocx`, `rdocx-cli` | `overlapping_zip_entries_are_refused_before_decompression` | `bombs_2612` `Z1` scores `1.0` |
| A2 | `Z2` declared-size lie ZIP | `rdocx-cli` exits non-zero in `< 0.5s` with diagnostic matching `invalid`/`exceeds`, while `oxml-opc` F-X307 test stays unchanged | `rdocx-cli`, `oxml-opc` | `cli_declared_size_lie_reports_named_invalid_zip_diagnostic` | `bombs_2612` `Z2` scores `1.0` |
| A3 | `S4` (`2147483647` twips / `-2147483648` margin) and `S5` (`0 x 0` twips) | PDF/image render refuses with `invalid page geometry` / `degenerate page geometry` error and writes no PDF. omitted `w:pgSz` still renders Letter cleanly | `rdocx-layout`, `rdocx`, `rdocx-cli` | `absurd_and_degenerate_page_geometry_refused_without_pdf_output` | `bombs_2612` `S4` and `S5` score `1.0` |
| A4 | `B1` (`69.2 MiB` single text node), `E3` (`62.9 MiB`), `E4` (`73.4 MiB`) | `rdocx-cli` refuses via `PackageReadLimits` (`part size` / `total uncompressed size`) in `< 1s` and `< 64 MiB` RSS | `oxml-opc`, `rdocx`, `rdocx-cli` | `cli_package_read_limits_refuse_oversized_xml_part_early` | `bombs_2612` `B1`, `E3`, `E4` score `1.0` |
| A5 | `E1`, `E2`, `E5`, `E6` (element/paragraph floods), `S7` (`100k` rows), `S9` (`1M` comment refs) | Pre-DOM XML admission scan refuses with `input limit exceeded` in `< 1s` and `< 64 MiB` RSS. exact boundary (`limit` items) succeeds | `rdocx`, `rdocx-cli` | `xml_admission_scan_refuses_element_paragraph_row_and_comment_ref_floods` | `bombs_2612` `E1`, `E2`, `E5`, `E6`, `S7`, `S9` score `1.0` |
| A6 | `S2` (`1,000` nested `IF` fields) and `B9` (`gridSpan=1,000,000`, `2,000` unbalanced field begins) | Pre-DOM XML admission scan refuses with `input limit exceeded` (`field nesting depth` / `gridSpan`) in `< 0.5s` and `< 64 MiB` RSS | `rdocx`, `rdocx-cli` | `xml_admission_scan_refuses_deep_field_nesting_and_absurd_grid_span` | `bombs_2612` `S2` and `B9` score `1.0` |
| A7 | Controls `C0`, `C1`, `X4c` and all `1,000` `convert_1000` documents | `C0`, `C1`, `X4c` produce verified PDFs with sentinel text. `1,000/1,000` `convert_1000` documents still succeed without false-positive admission refusals | `rdocx-cli` | Local boundary controls + `convert_1000` pass | `bombs_2612` convert score reaches `>= 98.9` (target `100.0`, #1 overall) and `convert_1000` stays `1000/1000` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Overlapping ZIP entries vs adjacent entries vs zero-length stored entries | Only overlapping byte ranges fail. adjacent and zero-length entries open cleanly | Off-by-one `prev_end >= curr_start` check that would reject valid packed ZIP archives |
| C2 | Page geometry at `0`, `1440` (1 in), `31680` (22 in), `288000` (200 in), `288001` (over PDF max), negative margin `-2147483648`, oversized margins exceeding width, and omitted `w:pgSz` | Valid finite ranges and omitted `w:pgSz` render. zero, `> 288000`, `i32::MIN` and non-positive printable area refuse | Clamping `0 x 0` silently to Letter (which could pass `S5` by accident while hiding invalid geometry on `S4` negative margins) or rejecting omitted `w:pgSz` |
| C3 | XML admission at `limit` vs `limit + 1` for elements, paragraphs, table rows, field nesting depth, `gridSpan` and comment references, plus `--unbounded` CLI flag | `limit` passes, `limit + 1` refuses with named limit error, `--unbounded` bypasses CLI cap when explicitly requested | Counting raw `<` bytes including comments/CDATA or failing to decrement field nesting depth on `fldCharType="end"` (which would falsely reject valid documents with >64 sequential non-nested fields like `convert_1000`'s `422` sequential fields) |
| C4 | `Z2` through `OpcPackage::from_reader` vs through `rdocx-cli convert` | `OpcPackage::from_reader` preserves pinned F-X307 error string. `rdocx-cli` emits named `invalid ZIP archive ... exceeds declared size` refusal | Mutating `oxml-opc` error text and breaking F-X307 |

## Rejected alternatives

- **Applying hard `50 MiB` archive limits to library `Document::open` unconditionally**: rejected unless explicitly chosen in `Q-S962-03`, because downstream Rust library callers may open large media-rich trusted DOCX files and existing workspace tests expect `Document::open` to use `PackageReadLimits::UNBOUNDED`.
- **Counting total `fldCharType="begin"` occurrences instead of tracking actual nesting depth**: rejected because real documents in `convert_1000` have up to `422` sequential (non-nested) fields, whereas `S2` nests `1,000` deep and `B9` opens `2,000` unbalanced begins without ends.

## Test plan

**Test gate**: `regression` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `overlapping_zip_entries_are_refused_before_decompression` (`crates/oxml-opc/src/package.rs`) | Old-source RED (accepts/inflates overlap), fixed-source GREEN with `"overlapping"` diagnostic |
| local scoped | regression | `absurd_and_degenerate_page_geometry_refused_without_pdf_output` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED (exits Ok with bogus MediaBox), fixed-source GREEN on `S4`/`S5` shapes and Letter default |
| local scoped | regression | `xml_admission_scan_refuses_element_paragraph_row_and_comment_ref_floods` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED (builds huge DOM / OOM), fixed-source GREEN at boundary `limit` vs `limit + 1` |
| local scoped | regression | `xml_admission_scan_refuses_deep_field_nesting_and_absurd_grid_span` (`crates/rdocx/tests/regression_test.rs`) | Old-source RED, fixed-source GREEN while `450` sequential non-nested fields still pass |
| local scoped | integration | `cli_declared_size_lie_reports_named_invalid_zip_diagnostic` and `cli_package_read_limits_refuse_oversized_xml_part_early` (`crates/rdocx-cli/tests/`) | CLI exit code, named diagnostic keywords and `--unbounded` opt-out |
| final sprint | oracle | Full `bombs_2612` (`48/48` convert cells + `C0`, `C1`, `X4c`) and `convert_1000` (`1000/1000` zero false refusals) | Hostile convert score `>= 98.9` (target `100.0`), all `15` previously penalized cells at `1.0`, zero crashes/OOMs/timeouts, temporary outputs cleaned up |

## HLD impact

- `docs/hld/04-opc-and-packaging.md` (document overlapping ZIP entry refusal and `Document::open_with_limits` / CLI default admission bounds)
- `docs/hld/08-rendering-spec.md` (document valid section page-geometry bounds for PDF/image rendering)
- `docs/hld/12-testing-strategy.md` (document `bombs_2612` hostile-input admission regression controls)

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`): keep ZIP overlap check strictly read-only and verify existing `oxml-opc` F-X307 tests pass verbatim.
- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`): page-geometry validation rejects only invalid/absurd dimensions and must not alter any valid layout or deterministic font baseline.
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`): additive `Document::open_with_limits` (and optional `DocumentAdmissionLimits`) in `rdocx` is SemVer-minor safe ahead of `F-X321`. verify `cargo publish --workspace --dry-run` at final sprint gate.
- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` `bombs_2612` manifest (`60` built packages, `48` public scored cells).

## Hash harness

Expected to be unchanged across all 49 entries. Every baseline document has valid Letter/A4 geometry, non-overlapping ZIP entries and modest XML sizes well below all admission bounds.

## Implementation checklist

- [x] Add overlapping ZIP entry range check to `OpcPackage::read_with_limits` in `crates/oxml-opc/src/package.rs` with unit tests.
- [x] Add `Document::open_with_limits` and single-pass pre-DOM XML admission scanner in `crates/rdocx/src/document.rs`.
- [x] Add `validate_section_page_geometry` in `crates/rdocx-layout/src/engine.rs` and invoke it before rendering pages.
- [x] Wire `rdocx-cli` (`crates/rdocx-cli/src/main.rs` and `crates/rdocx-cli/src/commands.rs`) to use default bounded admission limits (with `--unbounded` opt-out) and format `Z2` declared-size errors with named `invalid ZIP archive ... exceeds declared size` wording.
- [x] Add all RED/GREEN regressions and verify `crates/oxml-opc` F-X307 tests remain green.
- [x] Run all `48` `bombs_2612` cases plus `C0`, `C1`, `X4c` and confirm `convert_1000` remains `1000/1000`, cleaning up temporary PDFs afterward.
- [x] Update `docs/hld/04-opc-and-packaging.md`, `docs/hld/08-rendering-spec.md` and `docs/hld/12-testing-strategy.md`.
- [x] Run `/microscope F-X413b --working` (including `hygiene` disk check) and `/verify --scoped F-X413b`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-03 | `F-X413b` A4, A5, A6, A7 | Apply universal structural guards (`Z1` overlapping ZIP ranges in `oxml-opc`, `S4`/`S5` invalid/degenerate page geometry in `rdocx-layout`) everywhere, and apply bounded archive/XML admission limits (`50 MiB` part, `128 MiB` total, `10,000` entries, `500k` XML elements, `50k` paragraphs/rows/comment refs, `64` field nesting depth, `1,000` `gridSpan`) as the default on `rdocx-cli` (with `--unbounded` opt-out) while keeping library `Document::open` backwards-compatible `UNBOUNDED` unless callers use `open_with_limits` (Recommended) vs enforcing those caps unconditionally inside library `Document::open`. | Answered 2026-12-11 by user: Recommended (universal structural guards everywhere plus bounded archive/XML admission limits as `rdocx-cli` defaults with `--unbounded` opt-out, keeping library `Document::open` `UNBOUNDED` unless `open_with_limits` is called). |
