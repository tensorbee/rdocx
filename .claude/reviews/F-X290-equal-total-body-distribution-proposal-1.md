# F-X290 equal-total body-line distribution, source-only proposal 1

Technical readiness: a finite intended source-field rule is implementable without changing existing public metrics APIs or choosing a Word internals law. The candidate below narrows actual paragraph eligibility to close body ownership, mixed-font envelope and reflow obligations. It is not adopted, an implementation lease, a numerical pass or full F290 completion. Root must route actual independent contract review and explicit adoption before source work.

No source/plan/registry changed and no product import, build, test, render, extraction, benchmark, new fixture or native action ran. Existing arithmetic is referenced as retained evidence, not repeated as a new observation. One initial source-read shell command failed from quoting and was corrected. It executed no product command and changed nothing.

## Intended rule and finite scope

For an eligible ordinary main-body paragraph only, use raw physical hhea ascent, positive descent magnitude and nonnegative hhea leading as the alternative distribution, but only when their integer-unit natural total exactly equals the existing Word tuple's integer-unit natural total. Existing above-baseline leading distribution remains: the new above-baseline contribution is hhea ascent plus leading. There is no fitted constant, grid, font/case name, label offset, nominal-size substitution or whole-Word metric replacement.

This is an intended compatibility policy to falsify against the original unchanged metrics and negative controls. It does not claim Word uniquely selects hhea, that native increments42/41.76 are explained, or that a matching counterfactual is a product pass. The candidate uses existing source fields and preserves total pitch in its admitted paragraph domain. The superscript and explicit-position producers remain unchanged and outside this stage.

## Existing owners and why a global change is unsafe

`WordLineUnits::of` at `crates/oxml-layout/src/font.rs:778` first handles actual OS/2 codepage CJK at `:786`, then USE_TYPO_METRICS at `:797`, then unsigned Windows fields and external leading at `:813`. Existing `word_line_metrics` at `:2619` adds the current CJK extras, scales that tuple and preserves missing-table fallback. Its explicit current Carlito1950/550/0 test is at `:4311`. Keep this function, its callers and its tests unchanged.

`FontManager::metrics` at `:2593` is a separate shared API. LoadedFont ascender/descender/gap at `:2518` come from ttf-parser Face accessors, not necessarily raw hhea for every face. Substituting these fields or changing word_line_metrics globally would not prove the proposed raw-hhea source rule and could reach exact, rotated, table, note, frame and shared consumers.

The shared `restore_word_line_heights` at `crates/rdocx-layout/src/convert.rs:169` serves initial paragraph layout at `engine.rs:13101` and paginator reflow at `paginator.rs:5107`. Its line measurement at `convert.rs:249` takes independent maximum ascent/descent over contributions. Equal natural totals per face do not imply an equal mixed-font/mixed-size line envelope. Its mark, empty-line, object and grid branches are separate authorities. Therefore this proposal changes neither that function's default contract nor every call to word_line_metrics.

## Exact private data route, no new public API

Existing `FontManager::font_data(font_id) -> Result<FontData>` at `font.rs:3521` supplies the actual resolved Arc bytes, face index, selected variations and synthesis flags. FontData fields are public at `crates/oxml-layout/src/output.rs:552`. The rdocx-layout crate already depends on ttf-parser in Cargo.toml. A private existing-file helper can parse this exact immutable physical face and inspect raw hhea/OS2 without a new dependency, public method or retained capability cache.

Proposed private signatures in existing convert.rs:

```rust
fn equal_total_hhea_body_units(
    fm: &FontManager,
    font_id: FontId,
) -> Option<(i32, i32, i32)>

pub(crate) fn redistribute_equal_total_body_lines(
    lines: &mut [LayoutLine],
    spacing: LineSpacing,
    grid_line_pitch_pt: Option<f64>,
    fm: &FontManager,
) -> bool
```

The tuple is raw hhea ascent, positive descent magnitude and leading. The bool means the entire current paragraph qualified and the alternative was applied, even when its tuple equals the old one. Positive Carlito activation must additionally show the actual changed ascent/descent. No fabricated counter at helper entry is evidence of activation.

The helper takes a temporary FontData snapshot, borrows its actual data/index, performs bounded checked source reads and drops it before return. It returns only integer values. No raw font, parsed Face, AST, font hash map, policy epoch or historical record is retained. The existing accessor clones an Arc, family string and variation vector, so its transient work is real and unmeasured. Do not describe it as zero-allocation or introduce a retained cache to hide that cost without separate design.

## Physical-face predicate and exact arithmetic

1. Resolve only the actual current FontId from the already shaped paragraph. Do not choose a family or fallback face again. If existing font_data/get_font or optional Face parsing cannot establish the fact, return None and keep the old restored lines. Do not introduce a new product error.
2. Require the actual face's OS/2 typed table and raw bytes needed by the existing Windows/codepage policy. Missing, truncated, unsupported or unresolved required fields decline the alternative. Require a complete supported codepage-range representation rather than treating its absence as proof of non-CJK. Any actual CP932/936/949/950 bit, USE_TYPO_METRICS, or uncertainty retains the old route. An invalid CJK hhea case stays exactly on its old fallback rather than becoming eligible through a false CJK classification.
3. Exclude selected variations, synthetic bold/italic and raw variable/variation-bearing domains whose metrics are not closed here. At minimum fvar/gvar/avar/HVAR/VVAR/MVAR/CFF2/STAT presence or unsupported variation metadata declines the candidate. No new interpretation or error is imposed on those fonts. Use the actual face index within a collection. No physical face is inferred from its name.
4. Read raw hhea ascender, descender and line_gap from the actual parsed face tables. Require ascender>0, descender<=0 and line_gap>=0. Form positive descent with checked i32 arithmetic. Require nonzero unitsPerEm and a positive checked natural total. Missing/malformed/unknown values stay old route. Negative hhea leading is not silently clamped into a new qualification.
5. Obtain the CURRENT old tuple by calling existing word_line_metrics at size_pt equal to that face's integer unitsPerEm. For this proved non-CJK/non-Typo static domain, scale is exactly1 and its three reported values are integer-unit quantities. Require finite, exact integral i32-representable values and matching unitsPerEm. Read the existing policy result, do not duplicate the Windows/external-leading formula.
6. Compare checked integer sums exactly: hhea_ascent + positive_hhea_descent + hhea_line_gap equals old_ascent + old_descent + old_leading. No epsilon, float-roundtrip equality, font-specific exception or metric tolerance is allowed in this gate. Mismatch returns None.

The retained actual Carlito raw tuple1536/512/452 and current Word1950/550/0 both total2500units, and its CJK/Typo/variation facts are available. The resulting above-baseline1988 versus1950 is the previously recorded arithmetic. It is not new measured evidence. Existing Liberation Sans has the same alternative/current distribution, providing an unchanged-effect source case. Existing CJK/Typo and synthetic Windows/hhea disagreement carriers supply different domains, not names hardcoded in production.

## Paragraph domain and pitch preservation

The caller must first prove an actual ordinary main-body flow paragraph, horizontal section/paragraph context, absent frame/drop-cap policy, nonexact spacing and no active line grid. This is explicit private producer context from the real body traversal, never a SourceNodeId hint, label or detached measurement guess. Exact, rotated/body-vertical, frame, furniture, table-cell, note, text-box and unclassified low-level callers remain old behavior.

For the smallest closed shape domain, require a nonempty paragraph whose current lines all contain visible ordinary Text or MultilingualText contributions with one identical actual FontId and one identical finite positive font size across the ENTIRE paragraph. Every line has nonempty text. Empty/zero-extent structural targets, Marker/Tab/Image/Group/Figure/future items, field/note/reference/hyperlink payload, anchored content and actual private field/annotation occurrences decline the entire paragraph. Require no border or nonzero content_offset_top. No per-line or per-run partial selection is permitted.

The actual fully resolved ordinary text and paragraph-mark RPr must have vert_align and position absent, not merely zero combined paint offset. This excludes superscript/subscript even when an authored position could cancel its visual offset. Explicit normal/baseline/zero-position can conservatively remain old route. Preserve all original script producers, nominal kerning and explicit position semantics. Unknown source grammar is neither reclassified nor skipped.

After existing line restore and normal anchor/source preparation, validate that each candidate line's old ascent/descent still equal the existing current Word tuple at the actual size, with finite positive usable old natural extent. Any other authority or old minimum-height fallback declines. Integer total preservation plus uniform actual face/size avoids the mixed-font maximum-envelope problem. Compute the new scaled above-baseline and descent from the admitted raw tuple, require finite valid values, then change only line.ascent and line.descent.

Keep every existing line.height, line_gap, width, item/glyph/advance/source payload and spacing value bit-for-bit. In particular do not recompute height from a differently associated floating sum. Current Single/Multiple/AtLeast pitch and all paragraph advance/after-spacing remain the real old values. This also separates baseline redistribution from a hidden line-height repair. Any future relaxation of the uniform/no-object/no-script domain requires its own envelope proof.

## Concrete producer, cache and reflow adoption

The real full-body traversal at `engine.rs:4757` has the actual section and source paragraph, before it calls layout_body_paragraph at `:4774`. It must pass one explicit private source-role permission based on that actual horizontal section context. Add that permission to the private body helper and actual retained paragraph-key comparison/build, not public LayoutInput. Neither source-node presence nor a cached parser/model equality creates permission.

The two body cache paths at `engine.rs:6407` and `:6470` must feed the same explicit permission into the existing substantive paragraph producer. All non-body callers of that shared producer, including header/footer at `:15471`, notes.rs221, table.rs1739/1876, text boxes at engine.rs14402/14464, public low-level layout_paragraph and detached wrappers, pass the old-policy value. Keep public signatures unchanged. Use existing private argument plumbing rather than a new forwarding wrapper family or module.

The shared producer knows the actual resolved PPr/RPr, line-spacing/grid and complete shaped items. Capture its body source-domain permission before properties move, and confirm actual anchor/field/annotation exclusions after collection at engine.rs13127. Apply the new private redistribution after the old restore and before block/cache publication, only with those facts. Do not run an optional restoration early and then overwrite it with the generic restore. The existing ParagraphReflow input/items/params remain unchanged.

Add one explicit private source-policy bool to WordParagraphPaint, e.g. allow_equal_total_body_distribution. It means this producer was an admitted ordinary body source, not that every later output is automatically eligible. Existing struct/default/retained-byte ownership at `block.rs:216` accounts for it. Cache entries carry the same value with their actual blocks. Add the actual private role permission to ParagraphCacheKey matching/construction where needed so a context change cannot reuse the opposite route. Keep exact section/style/font/grid/source equality guards. No new cache family or public ParagraphReflow member is proposed.

During actual reflow at `paginator.rs:5107`, first perform today's restore. If actual WordParagraphPaint carries the body permission, rerun the complete current paragraph/face domain and then the redistribution, before final line-band/reservation checks. Furniture uses its actual old permission and remains unchanged. Mixed/empty/object/shifted/new-face results cannot inherit a stale positive solely from initial layout. Full actual reflow/band/refusal guards remain. Source and held result owners remain immutable, staged publication remains atomic, and a refused operation keeps the immediate prior Document/cache/output state.

No runtime configuration/epoch is needed for this fixed source-field policy. Same-owner text/style/font/section edits follow existing invalidation and actual cache context. The new private scalar/key inline sizes and all retained-byte accounting need actual implementation verification, including final composed F286 memory evidence. No assumed storage overhead, RSS result or Source credit is asserted.

## Other callers and public compatibility

Existing FontManager::metrics, word_line_metrics, direct shared/PPT shaping, exact-line/rotated/frame math, object/paragraph-mark/empty/grid paths and their assertions remain unchanged. In particular retain the Carlito1950/550/0 public Word metrics test at font.rs4311. New private restoration tests assert the new conditional line distribution rather than relabelling the old API's contract.

Full Native normal/deterministic/caller/alias/original/tracked layout routes all reach the same actual Engine body traversal. Installed Python and CLI inherit that full layout behavior without new parameters. Layout-backed fields and numbering use the same body baselines and real staged updates. Generated line-number labels continue to use the actual recorded body baseline, with their existing resolved nominal face/size/bold/italic/kern tuple. No label-specific coordinate, descriptor or size is changed.

Detached ContentMeasurement returns height and diagnostics, not a baseline. It can retain its existing old low-level route because this admitted redistribution preserves the actual line-height and paragraph-height values and selects no new font. That equality must be proved in actual public measurement versus full-body tests. Do not claim detached baseline parity that its API does not expose. Public standalone low-level paragraph helpers retain their existing default behavior because they lack a demonstrated body/section role. This intentional complete-body contextual behavior must be documented, not described as a global WordLineUnits change.

FontData/Face reads are optional additional metric checks after the existing source/font preparation. Missing or malformed optional facts retain old restored values and errors. No new XML parser admission, required reader skip, resource increase, model equality over Field, allowance or source normalization is introduced. Temporary font_data cloning and Face parsing cost is execution debt, not zero-cost proof. If actual cost is unacceptable, stop for a separate reviewed ownership/API optimization instead of adding an unapproved retained cache.

## Minimum decisive controls, unexecuted

- Real saved-line public successful layout then exact body/label metrics, all three labels2/3/4 and complete text/page inventories, with the original0.5pt criterion. Actual new line.height bits and paragraph pitch must equal the applicable pre-rule result. A one-label offset or ascent-only change that adds38units to total must fail these assertions.
- Carlito actual face positive, with new complete line distribution and old public FontManager tuple unchanged. Original11pt K1 off/enabled controls preserve nominal glyph/threshold and remain separately qualified. Superscript source is explicitly old distribution under this stage and its original failure stays open.
- Actual equal-total versus Windows-total-dominant font-field discriminator using existing synthetic_word_metric_font and bundled carriers. Mismatched total, CJK, USE_TYPO, missing/truncated OS2/codepages/hhea, unsupported variable/synthetic and invalid-size/domain cases take actual old output, not just helper false.
- Mixed actual FontIds/sizes, empty/structural/shifted/cancelled-script-position, inline object/field/note/link, exact/grid/rotated/frame/table/furniture/notes and low-level/detached controls retain the stated old/default route. No new external font or native campaign is proposed.
- Same body source through fresh/reused engines, checked same-owner style/font/spacing/section edits, refusal, held immutable results, real drawing-triggered body reflow and save/reopen. Changing only a private metadata flag is not lifecycle proof. Compare actual full-band geometry and derived label baseline to the same body line.

Existing convert.rs tests around464, actual word_line_metrics tests4311 and synthetic_word_metric_font4348, engine body/cache and line-number tests31719/33375/34226/34430, paginator reflow tests and existing Native/Python/CLI carriers are the insertion points. No new test binary/file is needed. Old-source tests must perform successful real operations before semantic assertion failures. New helper/scope compilation or a failed setup is not semantic RED. No test or predictor has executed in this investigation.

## Retained facts, unresolved mechanism and feature debt

The earlier line-source-terms packet already contains the fixed-total counterfactual and its11pt/24pt observations. It shows close but unequal native baseline residuals and does not explain alternating native advances or exported label16.08 versus nominal16. Those remain facts. This proposal deliberately offers a falsifiable intended distribution, not a proof those internal mechanisms were recovered. Do not report arithmetic as a new external observation or a repaired0.511225 result.

The independent superscript size/rise law remains unclosed. Root's separate proposed downward-half-point idea remains unproved: exact1331*11/2048 is7.14892578125pt and976*11/2048 is5.2421875pt, with hypothetical7/5pt results. Neither that storage-unit idea nor a0.24grid is selected here. Both duplicate script producers and inherited nominal kerning remain intact.

Root may independently review/adopt this finite body stage if its intended policy and controls are acceptable. It is not full F290 approval/completion and does not reduce original five K1, saved-line, current F288/F289 or other final obligations. If full original metrics fail, preserve failure and diagnose the source owner. Do not fit residuals or widen0.5pt. No further native case or automatic retry follows.

## Proposed HLD impact and gate routing

For this body stage, the exact additional HLD worklist is03 architecture/private body/reflow/cache authority,08 finite source-field distribution and old/default boundaries, and12 original metric/evidence/debt. The already adopted permission stage's04/10 work remains in the full F290 worklist and is not removed. No new public API/parser/dependency/font asset is selected by this additional stage. No HLD is edited now.

Risk routing remains layout/line metrics, compatibility imported fields, cached read facts, multiple consumers and actual external-oracle applicability. Local actual functional RED/GREEN, affected checks/strict Clippy, ordinary artifact-bound installed public observations and independent microscope are required after adoption/claim. Final actual source/font/native metrics, deterministic hash/pixels, typing/packages/WASM/resource/memory/performance composition and sprint union remain once over the integrated result. No baseline update or execution permission comes from this report.

## Source identity

Canonical HEAD at report write: `988e51e4bb83f4cada658eaed2979edd37199145`. End-of-read pins only, not a product build/source-stability receipt.

- `.claude/plans/F-X290-design.md`: `d4fb7bed4d5261a7741777069bee05c4f3250289db7c219052ff1f914c927694`
- `crates/oxml-layout/src/font.rs`: `ec37e321714d850852c278af262ab0ff2bfe74dca1bd8df30a140690d29a4469`
- `crates/oxml-layout/src/output.rs`: `bb64b71d0ee04daa040bf78a9afb2caeb2a8dbf78d6af85088ab533d95850c3e`
- `crates/rdocx-layout/Cargo.toml`: `ef71e13977d0a07693acae3b764abfc7927fdb504a75a46b5e7ae68b4a68137a`
- `crates/rdocx-layout/src/convert.rs`: `802897fe95f82ed84c8de89e3a92a50c89bbc880e01588afaaa761a561847f07`
- `crates/rdocx-layout/src/engine.rs`: `0b5a2acb45209989a877a056e69d218c396b57e76fa1233f1daf0ec587c5353c`
- `crates/rdocx-layout/src/block.rs`: `de2d9df3265c252557241972e65c7f0caac97e849c8fcc3aceaf2162190e32cc`
- `crates/rdocx-layout/src/paginator.rs`: `6730b92008d9c7599c6dc8d4526c376b604f49d77d6f357684e971f7817a5597`
- `crates/rdocx-layout/src/notes.rs`: `4407e5af83360b04c43d420664a4a6777d8e34b4a74438ea9280cd750c63920c`
- `crates/rdocx-layout/src/table.rs`: `1443a0d1a9e13481d10d6a0fbec83b375379ee8addf5a51148885d982129f94e`
- `Cargo.lock`: `918faaaf6a2068b6233436eadc23dac2aa68a6d8670f1798b822baf88fda3d5a`
- `rendering/saved-line-static-closure-1/STATIC_FONT_TABLES.json`: `f980204fd7221669b85dc104a1ac20f03b79d37b6e4f5ae598e0651e95ba34d0`
- `rendering/saved-line-static-closure-1/REPORT.md`: `26a6c6bb1d6056ac9768e4f4ddd78225004c4318e87dc59c7cbe873e9d5fa17e`
- `rendering/line-source-terms-1/REPORT.md`: `5c206d05b58ecc30fc4ec9219ff2ce0fcf64b3b358edead6c3bacbd681eff9b8`
- `rendering/line-source-terms-1/FACTS.json`: `68f41c5e7fa982d758994d2bf9b2080be2667de23aa32b6d87b329ccda7fc64f`
