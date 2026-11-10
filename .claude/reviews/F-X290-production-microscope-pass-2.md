# F-X290 production microscope pass 2

## Verdict and affected scope

Zero defects, zero smells and zero nitpicks in the Source2 remediation. Pass1 D1 is addressed by four concrete cfgtest controls. Pass1 D2 is addressed by the HLD sentence correction. This is a static affected assessment, not evidence that the new controls compile, admit their fixtures or pass.

The author is scope_successor_design_review. This reviewer did not implement the changes. Root granted the sole review-file write lease before this report. No source, test, plan, fixture, controller, tracker or scratch file was changed. No compiler, product import, test, renderer, native application or measurement was executed. Root's separate controller/admission audit is not repeated.

## Authentication and applicability

Immutable packet root is `/private/tmp/rdocx-s961-f290-production-preparation-2`.

| Input | SHA-256 |
|---|---|
| `MANIFEST.json` | `1babd3f5f92e8a90d81b43a62f721cb4840b603285830af1cca4874e89730173` |
| `REVIEW_HANDOFF.md` | `7b8228ccb17e9321e4611bbe2039c2487a2ed30932706b3fb93749e59ac56d77` |
| `SOURCE_INPUTS.json` | `a68dfb2a954f7d517d2dd78fd5d7b1738c8918b72949b9a40d4e994c720d164f` |
| `SOURCE1_TO_SOURCE2.diff` | `7d82d62a788a6f28f0b209190640cbaea32c2d62b1129207d2fc6e0b7b390850` |
| `SOURCE2_APPLICABILITY_PROOFS.json` | `af5b2ca7cde7dc456ba20e45842355e27dd5420a5f91bf38d409ae175fc288de` |
| Complete Base-relative `INCREMENT.patch` | `1f8db5c5b8fa12a5bfdd6dcbcb4ca5b862cc08d19060f79a14e7b059de37d9fe` |

All 4,565 declared packet members and all 4,484 candidate source entries independently match their hashes. Source1 manifest identity remains `6294ff5dca4038d960fda9e83673c5afdc5584a890054d148637dd7d79aaa5c1`. Its previous actual review remains `.claude/reviews/F-X290-production-microscope-pass-1.md`, SHA-256 `2c8cd5e35561bb06515dc540ef2ff3df77e8a137940afb47ce1c083a6dcf9606`.

Independent comparison finds exactly three Source1-to-Source2 changed paths: Native document.rs, layout engine.rs and HLD08. Removing each single declared insertion from the final Rust file recovers the entire corresponding Source1 file byte for byte. The HLD wording inverse also recovers its Source1 file exactly. The other 4,481 inputs are unchanged. Thus production functions and all previous 21 selected test bodies retain their prior source assessment. This is an explicit applicability proof, not a fresh audit of unchanged production.

The roster retains every previous name and adds exactly four unique names, giving 25 distinct cases. No original four predecessor body was replaced. The controller bytes remain exactly Source1 `bebdfd1d65df6c54fed446254f251e1154caa32448a9169ee7aa6504051a1df5`. That identity supports reuse of Root's prior mechanism review only. Fresh source, artifact and phase admission remains Root's separate responsibility.

## D1, affected control assessment

All source citations in this section are under the packet's `final-source/` directory.

The new Engine case at `crates/rdocx-layout/src/engine.rs:17927` exercises the actual layout producer. It starts with one real plain superscript owner, requires nonempty source-complete positioned text at 7pt, finds an actually qualified cached block and observes a subsequent cache hit. It then adds a second body paragraph under the same Engine, compares warm and cold layouts, requires the old script size, and rejects both positive-role cache entries and reuse of the held positive block. Removing the owner restores the original XML and output. The held result is checked independently throughout.

The same case takes a real drawing run from the existing producer at `crates/rdocx-layout/src/engine.rs:30751`, adds its actual image source and lays out again. The expected old size is accompanied by observable narrowed-band text and increased distinct painted baselines, not merely a policy boolean. Warm/cold equality, actual source preservation and restoration after removal are required. A fixture that never produces the asserted obstacle or reflow will fail rather than receive fallback credit. No synthetic script reflow recipe, cache clear or permission toggle supplies the proof.

The stale-owner case at `crates/rdocx/src/document.rs:55649` first requires a positive held script layout. A genuine public paragraph addition then changes the input. The old location must actually produce `StoryError::Stale` through the source reader before positive-width measurement is checked for the same typed cause and full message. It preserves immediate model/package state, current cached layout identity and old held output. Fresh current-owner measurement must agree with the independently detached old Engine route. This is not the prior zero-width shortcut. The underlying location captures the actual owner fingerprint at `crates/rdocx/src/document.rs:33127`, and the reader checks it at `:31045`.

The malformed-reader case at `crates/rdocx/src/document.rs:55693` uses an explicitly internal malformed preservation state. It requires successful actual source lookup, paragraph selection, current namespace scope and fragment closure before an independent wrapped `CT_Document` reader must reject the retained invalid text byte. Positive-width facade measurement must return that same typed InvalidValue wrapper and complete error text. Model/package bytes, the prior completed cache Arc and held output must remain unchanged. Earlier lookup, closure or parser premises are strict assertions. They cannot count as the intended negative result. This does not promote invalid text to accepted public input.

The resource case at `crates/rdocx/src/document.rs:55746` begins with the same positive layout, then constructs a real over-depth typed table. Both the actual current-source reader and positive-width measurement must preserve the model validator's exact resource error before the old location can supply a different cause. It retains the immediate invalid model/package and prior cached/held layout. No budget is increased and no substitute cached model is the expected source. The production facade still obtains checked current source before fragment parsing at `crates/rdocx/src/document.rs:51303`, then performs the independent reader at `:51321`.

These controls now reject the plausible wrong behaviors identified in D1: retained positive script work after whole-input role changes, loss of held output, skipped independent fragment reading, stale-first inversion over a current resource error, and a nonpositive-width failure masquerading as source coverage. Their successful setup, actual error variants, geometry and outcomes remain execution obligations.

## D2, HLD assessment

`final-source/docs/hld/08-rendering-spec.md:1000` now names script/position on text runs or the resolved paragraph mark as a body-distribution exclusion. It removes the unsupported different-effective-mark-extent promise. The sole sentence inverse recovers Source1 exactly. No production eligibility, nominal mark requirement, singleton rule or font metric policy changed. The prose now matches the adopted finite body rule, while preserving the singleton stage's separate nominal mark condition.

## Required aspects and remaining debt

Correctness: zero additional findings in the affected controls. Contract: D1/D2 statically addressed, zero remaining affected findings. Panics: zero findings, with fixture assertions intentionally stopping on unproved premises. OOXML/source preservation: zero findings, with malformed internal states explicitly distinguished from public admission and no production XML change. Tests: zero further static findings. Structure: zero findings, with additions confined to existing cfgtest modules and one HLD sentence. Smells: zero. Nitpicks: zero.

The approved plan remains `2eda40eb90af9ff71bbfb4d66960414f86192327f70ea69133872bf860acc8fb`, Base remains `9743a4d71452b755525e313d4eda9adcf5f7c5d1`, and the existing six Rust plus five HLD worklist remains intact. Only formatter success is retained for Source2. No candidate type, check, strict lint, artifact, runtime, public/native, original 0.5pt, hash/pixel, memory or numerical benefit is inferred. All 25 candidate cases remain unexecuted at this cutoff. All original A1-A7, K1/modern/saved-line labels2/3/4, Source/resource/held/refusal, public consumers, SDK, typing, packaging, WASM, hash/pixels, memory/performance and final sprint union obligations remain. All earlier failures and pass1 findings retain their historical scope.

This affected review ends with this file. No confirmatory review of unchanged production is requested by this result. Return the canonical write lease and control to Root for separately admitted execution.
