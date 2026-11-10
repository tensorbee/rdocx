# F-X290 production microscope pass 7

## Verdict and scope

Zero defects, zero smells and zero nitpicks in the two Source7 style transformations and the applicability of retained local semantic evidence. Both condition collapses preserve evaluation, helper invocation, refusal and mutation order. No new Source7 test artifact or execution is claimed.

Implementation author: scope_successor_design_review. Independent reviewer: cell_picture_review. Reviewed only the two affected production expressions, their owning types, complete-file inverses, unchanged test bodies and actual 25-case evidence join. Root separately reviews the check/lint-only controller. No code, plan, fixture, formatting, compiler, product import, test, timing or native action was performed. Only this report was written after Root granted its canonical write lease.

## Exact transformations

Immutable packet root is `/private/tmp/rdocx-s961-f290-production-preparation-7`.

At `final-source/crates/oxml-layout/src/font.rs:1107`, the GDEF lookup still executes once. None skips validation. Some borrows the same table slice and invokes `optional_pair_gdef` once with the same glyph count. A None result returns false at the same position before GPOS reading. The nested form and if-let chain therefore have identical guard behavior. The bound value is a borrowed byte slice, with no destructor or retained ownership change.

At `final-source/crates/rdocx-layout/src/engine.rs:13499`, a missing singleton script recipe still skips mark restoration and the mark expect. A present recipe evaluates the same mutable lines, line spacing, actual mark expect and recipe, invokes the same restore helper once, and returns the same LayoutError on false. A successful restore continues to the same block construction with the same line mutations. The recipe is the same copyable FontId/size/rise tuple accepted by `final-source/crates/rdocx-layout/src/convert.rs:529`. The collapse adds no observable destructor boundary or additional evaluation.

These are the only two Source6-to-Source7 source changes. Independent literal inverses recover each entire Source6 owning file byte for byte. Both complete cfgtest module suffixes are identical, including all original semantic bodies and the repaired observer/reader cases. The other 4,482 tracked source entries are unchanged. No source predicate, field or namespace policy, cache key, metric formula, public surface, error text, HLD or plan changes.

## Authentication and actual evidence applicability

All 4,566 declared packet members and all 4,484 candidate source entries independently match their SHA-256 values. Manifest SHA-256 is `1d1a8186e037c05e6010a740e7be5aa9417461999e915606558d9c8a4ec9de37`. Source manifest is `847a371d9368c1f7f5202865530d25e992c14fb9714c620e74ac82072913e1d7`. Handoff is `00809fa495c715f7613a38eb2829557a4a4a78a633c0f57ffa6f7eb37626f3bf`. Source6-to-Source7 diff is `5bf5798a331b17f8b4dce9047bb9e9129a2728e6f8d9a7421df727e01b005ba7`. Complete Base patch is `a8d43b67a47bfe0960beca7104ab353f3cb3cfdad9c347fad1469f6eb5d41d54`.

The exact 25 unique case names in REUSED_LOCAL25 were independently joined to actual zero-exit child records and raw stdout/stderr hashes from the retained candidate-controls-3, -4, -5 and -6 results. Their membership is seven Source3 passes, six Source4 passes, ten Source5 passes and two Source6 passes. Every joined stdout and stderr hash matches the declared retained observation. These are cumulative actual outcomes with their original producer/source identities, not one invented 25-case execution or a Source7 artifact.

The two mechanical equivalences and complete test-body identity justify semantic applicability of those observations to this affected source change. They do not rewrite old build hashes. Actual Source6 check/fmt success, successful fresh Native producer and two cases remain distinct from its failed Clippy result. The preserved collapsible_if failure and earlier failed/setup attempts remain failures at their original cutoffs.

## Required aspects and pending limits

Correctness: zero findings. Contract: zero findings. Panics: zero findings, with the mark expect guarded by the same recipe condition and evaluated at the same point. OOXML/Source: zero findings, with no changed parser, source read or namespace policy. Tests: zero findings in unchanged-body applicability and the actual cumulative membership. Structure: zero findings. Smells: zero. Nitpicks: zero.

Source7 itself has only pinned rustfmt success, with no byte changes. Fresh affected all-target checks for oxml-layout and rdocx-layout, followed by formatting and strict all-target/all-feature Clippy for oxml-layout, rdocx-layout and rdocx, remain unexecuted at this cutoff. Their controller has no test build or runtime phase. Root retains separate transport review and execution authority. This review requests no unchanged semantic rerun or old-artifact relabeling.

Immutable Base `9743a4d71452b755525e313d4eda9adcf5f7c5d1`, approved plan `2eda40eb90af9ff71bbfb4d66960414f86192327f70ea69133872bf860acc8fb`, the 11-path HLD/source worklist and all final original A1-A7/public/native/schema/typing/package/WASM/hash/pixel/numerical/memory/performance obligations remain. No original 0.5pt result, font law, elapsed benefit, final source artifact, provider completion or full qualification follows from this affected review.

The review ends with this report. Canonical write lease and control return to Root.
