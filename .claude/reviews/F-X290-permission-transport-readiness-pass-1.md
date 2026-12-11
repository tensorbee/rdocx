# F-X290 permission-transport decision readiness

Read-only source investigation at canonical HEAD `4a9bfb0c812685ac2010a0a725a7458f8547929c`. The approved plan remains an initial fact-only contract. This report recommends a technical transport option for Root's later amendment review. No method, field, algorithm, public API, production repair or implementation lease is selected here. No product import, test, build, benchmark, render, Word action, input generation, network request or source edit ran.

## Conclusion

No existing transparent private route was found that carries actual Native document permission across the current crate boundaries to physical shaping. Existing substantive APIs provide most of the execution path, but not the missing permission. Recommend the additive Engine configuration route over adding a public LayoutInput field. This preserves existing complete struct literals and direct unconfigured callers, at the cost of explicit additive cross-crate APIs and lifecycle obligations. The retained earlier transport proposal remains a candidate, not an approved API.

This is bounded to the current source interfaces. It is not a universal impossibility claim about every conceivable refactor. Source compatibility, defaults and exact invalidation/transfer behavior must appear in the eventual independently reviewed amendment. No user is being asked to determine an unknown Word mechanism.

## Existing source path

Native owns the actual compatibility settings. `Document::compatibility_settings` exposes package order at `crates/rdocx/src/document.rs:46374`, while checked set/remove are staged at `:46382` and `:46397`. `build_layout_input` reads the actual Microsoft-URI compatibilityMode at `:52051`, currently producing tab/table/note behavior rather than shaping permission. Its current any-modern-mode predicate does not decide duplicate/invalid OpenType-setting precedence.

The nominal run decision is separately defined by `word_kerning_enabled` at `crates/rdocx-layout/src/style_resolver.rs:723`: absent threshold is off, the threshold is inclusive against nominal half-point size, and omitted size is22. Ordinary Word shaping passes that boolean at `crates/rdocx-layout/src/engine.rs:12116`, field replacement does so at `:9735`, rich occurrence-aligned shaping at `:17278`, generated line-number properties at `:14889` and annotation shaping at `:16801`. These are threshold consumers, not existing document-permission consumers.

The physical owner is FontManager. `shape_text_with_kerning(&self, font_id: FontId, text: &str, size_pt: f64, enabled: bool) -> Result<ShapedText>` at `crates/oxml-layout/src/font.rs:2649` supplies one explicit kern override. `shape_paragraph_with_kerning` at `:2788` takes occurrence-aligned booleans, rejects count mismatch, and retains neutral callers separately. Physical feature creation is in `shape_legacy` at `:3365` and `shape_explicit_with_small_caps` at `:3445`. The former constructs an ordinary HarfRust shaper, not a legacy-kern-table-only backend. Request-context reshape paths at `:3258` and `:3315`, reached by `crates/oxml-layout/src/line.rs:1832` and `:1852`, reuse that owner context.

## Why the present private interfaces are insufficient

`LayoutInput` is public, with public fields and no settings object or feature-permission member at `crates/rdocx-layout/src/input.rs:209`. Its existing tab/table/note flags at `:223` through `:232` have distinct substantive meanings. Source maps, sequence snapshots, aliases, font bytes, metadata or rewritten nominal RPr are not legitimate hidden carriers for this separate decision.

Engine's FontManager is private at `crates/rdocx-layout/src/engine.rs:3078`. Its private constructor owner at `:4134` is not callable from Native. Current public constructors at `:4208` and `:4213`, alias setter at `:4224`, transfer hooks at `:4234` and `:4241`, and layout method at `:4263` accept no document feature permission. Caller-only construction at `:4219` and detached measurement at `:4267` are pub(crate), so Native cannot configure an engine through those private seams today. A new doc-hidden public hook would still be an additive public Rust API.

The existing reusable facade is substantive and suitable: `layout_document_with_reusable_engine(&mut Engine, &LayoutInput) -> Result<WordLayoutResult>` at `crates/rdocx-layout/src/lib.rs:652` retains source registry, field/navigation, numbering, fragments and font results. Fresh normal, caller-only and deterministic facades instead construct engines internally at `:615`, `:688` and `:747`. Detached measurement constructs one at `:732`. Neither passing the current source input unchanged nor choosing among these constructors transmits the missing fact. Duplicating WordLayoutResult assembly or silently repurposing another field would not close the contract.

## Two concrete unselected options

| Option | Concrete change and compatibility | Required defaults and consumers |
|---|---|---|
| Additive Engine route, recommended | Candidate Engine setter `set_word_open_type_pair_permission(&mut self, Option<bool>)`, substantive cache transition plus a corresponding cross-crate FontManager configuration seam. Promote existing caller-only constructor and measure method without changing their current signatures. Add a policy-aware conditional take that preserves refusal atomicity. This is additive public Rust surface, possibly doc-hidden. | Existing unconfigured Engine/facade/PPT/neutral calls retain today's behavior. Native configures every actual engine before dependent work. No new Native/Python/CLI argument. Fresh routes use the existing complete reusable assembler. |
| LayoutInput member | Candidate `pub word_open_type_pair_permission: Option<bool>`, with capture/equality in ReusableEngineContext and shaping propagation. It still needs a legitimate cross-crate shaping seam. Existing fresh facade signatures and private caller-only/measurement construction can remain. | None preserves current direct behavior, Native supplies its actual current decision. Adding an optional member is still a source break for complete public struct literals. All literal constructors, context captures/matches and direct public consumers need migration. |

For either candidate, None means unconfigured/uncertain and keeps today's route. It is not a claim that the raw XML switch is absent. Some(true) permits the current nominal threshold decision. Some(false) may suppress only the separately proved ordinary GPOS pair domain when nominal kerning is true. It must not globally disable legacy/AAT/required/GSUB/unknown work. This is a proposed permission interpretation, not an adopted Word formula.

Recommend the Engine route because no source-compatibility break is needed for existing LayoutInput callers. Its proposed setter is infallible configuration, with identical-value no-op and changed-value invalidation before reuse. Preserve existing constructor, font-loading, source, measurement and actual get_font error order. Unknown face/request capability takes the exact old route without a new error. A settings-only read may not preempt earlier required source/resource errors. These obligations remain to be designed and implemented, not verified by the recommendation.

The additive route has real surface cost: Engine configuration, FontManager configuration, two existing-method visibility promotions and a policy-aware transfer hook. Do not describe it as a private-only or zero-API change. Root can review that explicit additive surface as a routine technical amendment. If Root instead requires a LayoutInput field, its intentional public source break and migration are a concrete compatibility decision to record or park. The choice does not resolve unknown native shaping/metric behavior and does not require asking the user to supply an algorithm.

## Current callable and lifecycle worklist

All references below are current canonical source, replacing historical Native line numbers in the earlier preparation.

| Current Native path | Existing owner and required adoption |
|---|---|
| `document.rs:27819`, cached normal | Retained normal Engine and completed Arc. Configure before retained work can be read. |
| `document.rs:27844`, cached deterministic | Fresh deterministic engine hidden by the existing facade. Keep that fresh ownership while configuring it. |
| `document.rs:27893`, revision options | Accepted dispatches caches. Original/tracked projection uses fresh deterministic or retained normal. Preserve invalid revision-style refusal at `:27898` first. |
| `document.rs:27868`, font policy | Preserve empty-font omission identity and system-feature refusal. Route nonempty calls to the correct configured owners. |
| `document.rs:51332`, caller-only | Use actual caller-only construction, preserving its font universe and errors. Requires the visibility promotion for the setter option. |
| `document.rs:51362` and `:51401`, bundled and alias-aware | Configure the separate retained bundled engine independently of font bytes and ordered aliases. |
| `document.rs:51512`, additional/system fonts | Fresh normal constructor plus configuration, not caller-only or deterministic substitution. |
| `document.rs:51247`, detached measurement | Keep positive-width, actual story/source, namespace closure, exact parsed block and related-story scope at `:51253` through `:51306`, then configure the deterministic measurement owner. No Document cache mutation. |
| `document.rs:51109`, `:51136`, `:51167`, transfers | Check the actual stored donor policy against receiver decision before taking/mutating either engine. Keep exact font/alias/context guards. A source document's edited settings are not proof of its retained engine policy. |
| `field.rs:3156`, `:3426`, `:13020`, `:16374` | Layout-backed field and numbering work already calls actual deterministic Document layout. Preserve candidate publication and real field/numbering results through the configured route. |

Installed Python to_pdf/diagnostic/PNG/SVG/layout paths use these Native routes at `crates/rdocx-py/src/document.rs:14480`, `:14519`, `:14577`, `:14671` and `:16851`. CLI layout/convert/render call them at `crates/rdocx-cli/src/commands.rs:429`, `:805` and `:2307`. No additional binding/CLI policy parameter is needed. This is a caller map, not newly executed public evidence.

Engine retains paragraph/table/furniture/restart and pending work at `crates/rdocx-layout/src/engine.rs:3077`. Current reuse matching at `:3342` has no permission. Document invalidation at `crates/rdocx/src/document.rs:27771` drops completed results but deliberately retains engines. Therefore clearing only the Document Arc or memo is insufficient. The proposed invariant is one fixed effective permission per readable retained shaped-work context, with changed policy making all dependent retained/pending owners unavailable and clearing the FontManager memo before further reads. Held completed results remain immutable. No new cache family or hidden epoch is selected.

The ordinary shaping memo key and lookup at `crates/oxml-layout/src/font.rs:2676` include nominal kerning but not the proposed permission. A complete transition clear can preserve that exact existing key within one fixed-policy manager. Rich/context paths do not all hit this memo, so reflow and retained blocks remain separate obligations. Current transfer promise explicitly preserves both engines on refusal at `crates/rdocx/src/document.rs:51104`, requiring an exact check before take rather than take-then-clear.

## Existing physical admission candidate and cost limit

The retained GPOS packet pins actual Carlito Extension9 to PairPos2, no raw legacy/AAT/variation tables, no required LangSys features or GSUB kern, and exclusive ordinary kern lookup use. It is stronger than GPOS presence. Its locked HarfRust0.12.0/ttf-parser0.25.1 primary-source reasoning remains applicable because Cargo.lock and the physical FontManager owner are unchanged. No production predicate or shaped output has executed.

The retained transport-cost report shows checked extents can validate Carlito's xAdvance-only format2 matrices without decoding all36,463 values. Remaining feature/script/lookup/class metadata checks still require complete admission on uncached requests. Ordinary memo hits can avoid re-admission only under exact policy/font lifetime invariants. No claim of cheap whole-face admission or acceptable per-request cost has been measured. A once-derived LoadedFont capability would be new retained state needing explicit design, not an existing cache permission. This report selects no capability method or storage.

## Original failures and factual blockers retained

All five original K1 cases remain the cohort. In the actual retained summary, K1-0 and K1-2 have max0.336370pt, K1-1 and K1-3 each3.715936pt, and superscript K1-4 has4.946208pt. Do not replace legacy cases with the modern15 positive. The exact same-saved-source line result remains label3 bottom0.511225pt against0.5pt. The two old minimal-line mismatches remain separately contextualized, not promoted to this saved-source failure. Historical50 measurement-instance equivalence remains missing and carried under F289.

Existing native facts support explicit valid OpenType switch versus observed profile defaults in the actual Carlito context. Exact URI/value handling, opened duplicates/invalid values, complete backend admission and cache/error semantics still need a closed production amendment. Feature transport cannot establish the superscript size/rise law or saved-line body baseline law. The natural font-tuple arithmetic remains a counterfactual, not Word policy or repaired qualification. No numeric fit, source/font substitution, label nudge or carry waiver is proposed.

Minimum discriminators after adoption are real checked setting set/remove across identical text/FontId/size/nominal threshold with warm/fresh/reopen/held results, stale-policy donor transfer with refusal preserving both engines, caller-only and detached related-story measurement, tracked view and actual layout-backed fields/reflow, plus unchanged unconfigured Engine/PPT/neutral controls. Backend controls must prove the admitted pair change while preserving glyph/cluster/substitution and unrelated features, with mixed/required/malformed/unknown domains on the old route. These are bounded mechanisms to qualify after a reviewed amendment, not authorization for a new native Cartesian campaign or execution now.

The approved initial plan's HLD impact remains None. Any later production amendment must replace that with a definitive worklist and exact behavior/API/test contract before code. Earlier candidate HLD03/04/08/10/12 is not automatic adoption. Original public/source/error/held/resource contracts and final native/SDK/installed/typing/package/WASM/hash/sprint debts remain.

## Source and evidence identity

These are end-of-read hashes, not build or runtime source-stability receipts. All retained transport-map source files except Native document.rs match their prior packet hashes exactly, including Engine, FontManager, input, facade, style resolver, field, line, block and paginator. Native has later integrated changes and was read at current callable locations above. No moving F287/F288 worker was used.

- `.claude/plans/F-X290-design.md`: `a02698522238392f968299d7d2c688c28d21ac5003ab5dd30c212b340664a364`
- `crates/rdocx/src/document.rs`: `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8`
- `crates/rdocx/src/field.rs`: `3561a61716d261d6bcd6e03f1e63dd8f7b769ecd63a25175a097df254c68f3c4`
- `crates/rdocx-layout/src/engine.rs`: `0b5a2acb45209989a877a056e69d218c396b57e76fa1233f1daf0ec587c5353c`
- `crates/rdocx-layout/src/lib.rs`: `40584a64fdbb9a44dddb932e02b465e0d4a6aeec5c92300fbc5e12da137ee692`
- `crates/rdocx-layout/src/input.rs`: `ea59c571f7693b9ddba1c2c22519cbb1f12698557e5881aa692904bb5bce63ee`
- `crates/rdocx-layout/src/style_resolver.rs`: `db27eadf7f0f037250c35970a7016e693fecd1b5c378a267e916eebff837a7f5`
- `crates/oxml-layout/src/font.rs`: `ec37e321714d850852c278af262ab0ff2bfe74dca1bd8df30a140690d29a4469`
- `crates/oxml-layout/src/line.rs`: `ee4795ba197620e4fac18033f3e84ae9749c940b06bfeb82eb969232e33289ea`
- `crates/rdocx-py/src/document.rs`: `c2979bd93d7e8deeaa0c48a2da0b8ccf6e4883f69f997d060f088aeeb618e5d9`
- `crates/rdocx-cli/src/commands.rs`: `5de001e8fb18a6c2e3c6263bd463bb6ff7738496041fad8ad04de9be47a70bd2`
- `Cargo.lock`: `918faaaf6a2068b6233436eadc23dac2aa68a6d8670f1798b822baf88fda3d5a`

Consumed retained reports and raw measured summaries:

- `.claude/scratch/S96.1-design-inputs/rendering/transport-contract-preparation-1/REPORT.md`: `b31cf6fb9516c23804a94819ac27e766885cc11d39a62732e1003f229fd34fde`
- `.claude/scratch/S96.1-design-inputs/rendering/saved-line-static-closure-1/TRANSPORT-CANDIDATE.md`: `4836da0e8fe37e7a437c9218208d76ae491ab70fe2b35b892992717d4ebb2551`
- `.claude/scratch/S96.1-design-inputs/rendering/saved-line-static-closure-1/REPORT.md`: `26a6c6bb1d6056ac9768e4f4ddd78225004c4318e87dc59c7cbe873e9d5fa17e`
- `.claude/scratch/S96.1-design-inputs/rendering/source-closure-1/F290-CANDIDATE.md`: `413ee9c81048fe62e9a0e5f0172f90e9e7e7a4a72cda975bcc0aa43c45efc439`
- `.claude/scratch/S96.1-design-inputs/rendering/gpos-capability-1/REPORT.md`: `aa9c9cb4cce68c439f952f09524e9fe441aa115cd1713a71370a0bb3956529bf`
- `.claude/scratch/S96.1-design-inputs/rendering/backend-source-successor-1/REPORT.md`: `2eaee856d9bd6ba7aa88c16709f016e9fce901198f79abac4ef66478d4f1a293`
- `.claude/scratch/S96.1-design-inputs/rendering/native-fact-successor-1/REPORT.md`: `d4a67564171d604efab45d6dc5bf15ea06fb63416f36d9da57d6f2449e69619e`
- `.claude/scratch/S96.1-design-inputs/rendering/line-source-terms-1/REPORT.md`: `5c206d05b58ecc30fc4ec9219ff2ce0fcf64b3b358edead6c3bacbd681eff9b8`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/native-carlito-k1-line-seven-comparison-1/SUMMARY.json`: `7b4b54ad09ddb15ef17f5fe0a15d85e7a81674a5a053672fbb35895e5cad5591`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/k1-modern15-savedline-native-two-comparison-1/SUMMARY.json`: `062b1124baea8b818604af122bf2598fb70ed875ace752ab862430ec8e65a533`
