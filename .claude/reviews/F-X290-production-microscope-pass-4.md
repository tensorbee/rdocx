# F-X290 production microscope pass 4

## Verdict and scope

Zero defects, zero smells and zero nitpicks in the affected Source4 case07 repair and its source applicability. The three Text-only assumptions are corrected together without changing production or weakening the intended positive and negative assertions. This is source review, not a passing successor result.

Implementation author: scope_successor_design_review. Independent reviewer: cell_picture_review. This reviewer did not implement the repair. Root granted the sole canonical write lease for this report. No code, test, plan, fixture, scratch, controller, formatting, compiler, product import, runtime, Word or font-tool action was performed by this reviewer. Root's separate controller/admission review is not repeated.

## Authentication and applicability

Immutable packet root is `/private/tmp/rdocx-s961-f290-production-preparation-4`.

| Input | SHA-256 |
|---|---|
| `MANIFEST.json` | `94e1bc29470eb64925698bef02439c04bd6968598370c7409aa4eed7fb2265ef` |
| `REVIEW_HANDOFF.md` | `06b9eff0d117eeb5186efbcf0f71d262a5293db65e06caffdae5ab9fa70c05b4` |
| `SOURCE_INPUTS.json` | `61fb89ce6d072b705f12e1a636ace0b019d89f1591ff2935c9993d8c8869b66b` |
| Final Engine source | `c40b4a37c280979c8bdeb9736341f7b5ba9300efcdae5ac0f96903d95dd266a0` |

All 4,624 declared members and all 4,484 candidate source entries independently match their hashes. Comparing the complete Source3 and Source4 source maps finds exactly one changed path, `crates/rdocx-layout/src/engine.rs`. Replacing the one exact `CASE07_SOURCE4.rs` occurrence with `CASE07_SOURCE3.rs` independently recovers the entire Source3 Engine file byte for byte. The other 4,483 inputs are unchanged. Production, HLD, Native source/tests, original four predecessor semantic bodies and all other case bodies are therefore unchanged by this repair.

The affected function is inside Engine's existing cfgtest module. That module is not compiled into the layout dependency library used by Native's libtest. Source4 may therefore declare reuse of the actual Source3 Native artifact by compiled-input applicability. It may not label that artifact a fresh Source4 build or use an old layout libtest after a failed new layout build.

The retained original Native producer source manifest, artifact receipt, raw build and result hashes in `SOURCE3_NATIVE_COMPILED_CLOSURE.json` were independently checked against the actual files. The retained Native binary hashes to `4c669b39c4e61d5f9ba55a234950dd1273928156a3744be173e5d11ee3db9a58`. Its actual producer and listing succeeded before the outer Source3 failure. The 11 selected Native cases were not executed in that earlier attempt. This is source-level applicability of that authentic earlier producer, not new runtime evidence or a fallback admission.

## Positive observer

Citations below are under the packet's `final-source/crates/rdocx-layout/src/engine.rs` unless another path is named.

At `:18175`, `text_base` borrows either an actual Text item or the immutable base of an actual MultilingualText item. At `:18182`, the comparison requires the same carrier variant. It does not coerce rich output into plain Text or expose a private base mutator.

The rich comparison at `:18185` covers logical occurrence, language, script, direction, bidi level, both advance and offset arrays, clusters, break state, legacy shaping and kerning override. The base comparison at `:18202` covers every public TextSegment field: original text, glyphs, advances, actual font/size, direction/source, width and physical metrics, style, baseline, hyperlink, field and note attribution. The internal hyphenation field has only a crate-private getter in `candidate/crates/oxml-layout/src/font.rs:414`, so it is not falsely claimed as directly observed across the crate boundary.

The real paragraph producer and positive `redistribute_body_lines` assertion remain at `:18252` and `:18265`. The observer retains unchanged line height/gap, items, width, indent and available width, and still requires changed ascent. It accepts the actual representation produced by the existing shaper while requiring the same complete accessible representation before and after redistribution. The source of the original observer panic is not avoided by changing the producer.

## Both negative observers

The size-negative source at `:18283` clones the real paragraph, authors a line break through `RunContent::Break(Line)`, then adds a 12pt run using the existing constructor. The unchanged low-level paragraph producer runs at `:18293`. Before refusal, the test requires multiple lines, a nonempty 11pt first line and a real 12pt item on a later line at `:18305`. Thus a first-line-only or first-size-only eligibility check is meaningfully challenged. No opaque rich base is mutated and no fabricated plain item replaces it.

The baseline-negative source at `:18345` authors `position = Some(2)` on the real run and calls the same producer. The actual producer converts halfpoints to points at `:12363`. The test requires nonempty painted items and actual 1pt baseline offsets at `:18363` before expecting complete refusal. It does not directly assign a positioned segment or count a failed source prelude as the negative result.

Both refusal paths retain line ascent, descent, height, gap, width, indent, available width, last/forced-break flags, item count and every accessible carrier field at `:18325` and `:18375`. The existing empty-line counterexample remains at `:18393`, with the same expanded no-write checks. Neither mixed-size nor positioned source is silently routed through a new permissive producer. A contrary actual setup outcome remains a failed premise.

## Actual frontier and remaining debt

The authentic Source3 `runs/candidate-controls-3/RESULT.json` records seven unique passing cases, then case07 exit 101 with incomplete functional qualification and a true final source guard. Its raw failure was the observer's `plain text` panic after the positive redistribution assertion, not an observed product refusal or a 25-case pass. The original failed receipt remains unchanged. Source4 selects exactly 18 distinct cases: affected case07 and the 17 unreached cases. The seven prior passes are omitted with unchanged body/production applicability, not rerun or relabeled as fresh Source4 observations.

Correctness: zero affected findings. Contract: zero findings. Panics: zero findings in the repaired observer, with explicit wrong-kind and failed-premise assertions retained. OOXML/source preservation: zero findings, with authored negative inputs and no production or input-authority substitution. Tests: zero further static findings. Structure: zero findings, confined to the existing test function. Smells: zero. Nitpicks: zero.

Source4 formatter success is not a type or semantic pass. The fresh layout producer, exact 18-case results and earned lint remain unexecuted at this cutoff. No original 0.5pt, public/native, SDK, hash/pixel, memory, performance, final-union or feature-completion result follows. Immutable Base `9743a4d71452b755525e313d4eda9adcf5f7c5d1`, operative plan `2eda40eb90af9ff71bbfb4d66960414f86192327f70ea69133872bf860acc8fb`, original four predecessor REDs and all original A1-A7 and final debts remain. This review does not repeat unchanged production confirmation or grant a runtime lease.

The affected review ends with this file. Canonical write lease and control return to Root.
