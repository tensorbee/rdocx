# F-X290 production, microscope pass 1

**Reviewed**: Immutable first production freeze in `/private/tmp/rdocx-s961-f290-production-preparation-1`. Eleven existing paths, six Rust owners and HLD03/04/08/10/12, with2644 insertions and18 deletions against actual Base9743a4d71452b755525e313d4eda9adcf5f7c5d1. Scope covers all three adopted stages, their consumers and the selected21 controls. Root separately owns controller/transport admission.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. No candidate compilation or product outcome is inferred from static review.

## Defects

### D1, the selected singleton cohort omits required source and retained-role discriminators

`/private/tmp/rdocx-s961-f290-production-preparation-1/CASES.json:1`

The complete21-case roster does not exercise two explicit adopted S6 minimum obligations: stale/malformed-reader/resource failure before the Native owner bridge, and warm/cold/held output after genuinely adding/removing another owner or obstacle. These are required at `/private/tmp/rdocx-s961-f290-production-preparation-1/OPERATIVE_PLAN.md:665` and668.

The new exclusion case at `/private/tmp/rdocx-s961-f290-production-preparation-1/final-source/crates/rdocx-layout/src/engine.rs:18112` mutates cloned inputs and calls the private predicate. It does not build a positively resized cached script paragraph and then change the real input under that same Engine. The actual-owner case at `/private/tmp/rdocx-s961-f290-production-preparation-1/final-source/crates/rdocx/src/document.rs:55508` exercises actual versus cloned measurement, a neighboring block, grid and zero width. Measurement bypasses the retained paragraph cache, and zero-width rejection occurs before source/fragment reading. The held-layout test changes pair permission on ordinary nonscript text. It cannot establish singleton source-role cache invalidation or the old script reflow route after an obstacle edit.

A wrong implementation that reuses a positively resized block after whole-input eligibility changes, or skips the independent fragment reader, is therefore not rejected by these selected witnesses. This is a coverage/contract defect, not an observed stale result or skipped reader. Include bounded existing or new existing-module controls that observe the promised real changed-owner cache/held/fresh behavior and actual stale/malformed/source refusal before the bridge, with immediate prior bytes/results retained. Reuse already applicable observations if they prove these exact discriminators. No Cartesian native campaign, relaxed source budget or extra test binary is required.

### D2, HLD promises a paragraph-mark extent fallback that the adopted body rule does not implement

`/private/tmp/rdocx-s961-f290-production-preparation-1/final-source/docs/hld/08-rendering-spec.md:1000`

The new paragraph-domain prose says marks of a different effective extent decline redistribution. The producer only checks the resolved mark's vert_align and position at `/private/tmp/rdocx-s961-f290-production-preparation-1/final-source/crates/rdocx-layout/src/engine.rs:13162`. The restoration at `/private/tmp/rdocx-s961-f290-production-preparation-1/final-source/crates/rdocx-layout/src/convert.rs:391` receives lines and FontManager, not the mark tuple, and compares restored line extents with the actual text face/size.

For a uniform eligible Carlito text paragraph, a different unscripted nominal paragraph-mark size does not by itself make body_metric_source false. The generic text-line restoration takes text extents, so the new body helper can still qualify. The adopted body contract requires an unscripted/unpositioned mark but does not add an equal-mark-extent test. Consequently HLD describes a stronger fallback than either the approved rule or implementation. Make HLD reflect the actual adopted finite rule. Do not silently narrow production eligibility or introduce an unreviewed mark policy merely to satisfy the prose. The singleton stage's separate equal nominal mark/run requirement remains intact.

## Other aspects assessed

Correctness: 0 additional findings. Contract: D1/D2 above, 0 additional findings. Panics: 0 findings. OOXML/source preservation: 0 additional findings. Tests: D1 above, 0 additional findings. Structure: 0 findings. Smells: 0. Nitpicks: 0.

The exact settings resolver in Native document.rs admits the declared canonical12/14/15 modes, checks uncertainty before the explicit switch and preserves foreign/duplicate/unknown imported XML. All nine actual layout/measurement producer routes and three transfer paths configure or compare the receiver decision. FontManager stores one Option, clears existing shaped memo on actual changes and preserves it across font-source rebuild. Engine invalidation covers retained/pending paragraph, table, furniture, restart/context and result-local scratch without changing held result Arcs. Transfer checks donor policy before taking it. Public additions/promotions match the six adopted signatures, with LayoutInput unchanged.

Both real shaping owners in font.rs pass the same borrowed text used for their fresh buffer's sole push after actual request properties are initialized. None/true permission and nontrue nominal requests bypass the new capability reader. The physical gate checks directory/ranges, excluded legacy/AAT/variable tables, supported GPOS/GSUB/GDEF metadata, scripts/languages/features/lookup references, required-feature sentinels, exclusive Pair2/Extension9 xAdvance-only kern and disjoint supported SinglePos programs. Missing/unknown optional evidence retains old routing. The checked matrix extent avoids walking each signed value. This is no CPU/RSS proof and no general font/schema validation claim.

Body permission comes from real horizontal body traversal, enters both cache-key paths and is false in nonbody wrappers. The all-line validator checks uniform actual face/size, complete line eligibility, optional static face metadata and exact integer total equality before any write. It preserves line-height bits, items, glyphs and widths, and reflow repeats the proof after generic restoration. Public Word metrics stay unchanged.

The singleton predicate checks whole-input structure, geometry-only section, resolved property prototypes, actual text/run domain and independent nominal mark. The Native bridge retains the existing width, checked source owner/span, closure, independent wrapped reader, type checks, related scope and input construction, then establishes the final owner's known constructor chain and actual span. Engine uses pointer membership in that same input, not value equality. Optional size/rise proof uses actual selected static recommendations and checked halfpoint products. All late guards precede mutation, real new-size metrics precede mandatory final shaping, and all-line mark restoration precedes publication. The no-positive-wrap boundary introduces no speculative script recipe field. D1 concerns the missing consumer proofs for these contracts, not a new asserted production fault.

The14 new controls include real Carlito activation versus equal-length Latin-selected Greek text, both shaping owners, metadata refusal, lifecycle transfer, whole mixed-paragraph fallback, actual body reflow, recommendation boundaries and current-input versus clone/multiline measurement. They remain unexecuted. The four existing-API predecessor bodies retain their actual source3 identities and intended assertions rather than using new API failure as RED. Original E0277 and all failed preparation/producer observations remain separate. Exact output and actual typed activation still need successful execution.

## Authentication and evidence limits

Manifest SHA256 `6294ff5dca4038d960fda9e83673c5afdc5584a890054d148637dd7d79aaa5c1` authenticates all4554 members. All4484 candidate source entries and declared tool/contract pins match actual bytes. Comparing with the authenticated Base export confirms exactly11 changed paths and4473 unchanged inputs. Complete patch SHA is `626408349adbc8b806ef306aef5066c2218fc50f67a3c2d0f44253a4a08bd731`. Input manifest SHA is `cbcbf7cc29e8d17959016007fb401dcb2f874e0c3027a87b3d3d88f04641aeb2`. Handoff SHA is `cc97a065e903853c9a49bf408392d64b6cd250a3d0ab053cfd2d0e0edf6c5ce2`.

The operative plan remains `2eda40eb90af9ff71bbfb4d66960414f86192327f70ea69133872bf860acc8fb`. Six Rust and five HLD files match the worklist. The claimed Base is unchanged. Existing original four semantic REDs are bound to retained predecessor artifact `f0f38b385a8f9159500641711821c7b7b60577b3fbf84c4fb5f2ef6d790d36c4`. This review consumes their preserved setup/RED lineage and does not rerun or relabel them.

Only formatting0 and source preparation exist for this candidate. No candidate check/build/test/import/render/font tool/native/SDK/oracle/benchmark ran in this review. No type/runtime pass, original0.5pt repair, exact hash/pixel delta, memory effect, final numerical benefit or public compatibility result follows from source inspection. All original A1-A7, K1/modern/saved-line labels2/3/4, public Native/Python/CLI, Source/resource/held/refusal, native/schema, typing/packages/WASM/hash/pixels/memory/performance and sprint union gates remain. Root's distinct transport review is not supplied or repeated here.

The review-file write lease was granted before this sole canonical write. No source, plan, fixture, scratch, tracker, formatting or runtime was changed. Return control for separate remediation.
