# F-X290 predecessor controls and controller, pass 1

**Reviewed**: The frozen predecessor packet at `/private/tmp/rdocx-s961-f290-predecessor-preparation-1`, its complete183-line cfg(test) insertion, four existing-API cases, controller, source inventories and adopted pair/body/singleton contracts. No production repair was reviewed or executed.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Both defects concern execution admission and custody. No semantic RED or callable success has been observed.

## Defects

### D1, an inherited alternate Cargo home bypasses configuration admission

`/private/tmp/rdocx-s961-f290-predecessor-preparation-1/controller.py:94`

The prohibited override set omits CARGO_HOME. The controller then copies the whole inherited environment at104 into the Cargo child. SOURCE_INPUTS.host_config_pins and guard at62 authenticate the ordinary home/ancestor config paths, but not a config under an inherited alternate Cargo home. Therefore a nonempty CARGO_HOME can supply an unadmitted Cargo configuration, including build flags, while the override admission and every listed config pin pass. Absolute cargo/rustc paths and offline/locked dependency resolution do not remove this configuration route.

Reject that alternate-home override for this fixed ordinary context, or explicitly admit the actual selected home and its applicable configuration before any child. Keep its values out of logs if they might contain private paths or settings. This is a source-level admission gap. CARGO_HOME was absent in the review environment, and no actual contaminated child is alleged.

### D2, the executed binary is not authenticated after a child

`/private/tmp/rdocx-s961-f290-predecessor-preparation-1/controller.py:139`

The emitted and copied binary are compared once at128-129, and the retained executable is hashed before each semantic child at139. The common post-child guard at84 checks source, tools, packet and config only. No binary hash is checked after collection or after a semantic child. In particular the last child's exit101, marker and intended assertion can be classified at142-147, and final cohort success recorded at149-151, without authenticating the binary after that child. A change during the final child would never be rejected by a later pre-case check.

Include the pinned executed binary identity in the common before/after guard after artifact selection, preserving completed child receipts before a failed postguard as the controller already does. Authenticate the retained copy and actual emitted source of that copy to the extent claimed by artifact custody. No actual binary change or bad result is asserted. The defect is the missing enforcement of the declared fixed-artifact execution context.

## Controls and source assessment

No additional finding in the four semantic controls. `CASES_INSERTION.rs:1` uses existing Document creation, checked compatibility settings and Run setters. The selected dependency/API paths exist in Base: ttf-parser is a direct dependency at `base/crates/rdocx/Cargo.toml:42`, Transform and walk are exported at `base/crates/oxml-layout/src/lib.rs:34`, and public deterministic layout and content measurement are at `base/crates/rdocx/src/document.rs:51227` and51247. No predecessor assertion relies on the proposed additive APIs.

The pair case at `CASES_INSERTION.rs:68` performs three real layouts, verifies selected Carlito bytes/index and nonsynthetic/nonvariable output, and requires a genuine modern on/off advance difference before its readiness marker. The intended legacy equality is distinct from setup or physical-feature qualification. GPOS presence and absent kern are checked, but are correctly not claimed as the future complete physical eligibility gate.

The body case at `CASES_INSERTION.rs:99` derives its target from the selected physical hhea table and proves equal natural total against the unchanged public Word metric API at actual unitsPerEm. It preserves nominal11 and source XML. Only the baseline assertion follows its readiness marker. The default paragraph has no authored pPr, and the actual ordinary default section supplies its top margin. No native baseline law or exact original-case result follows from this synthetic control.

The two script cases share successful source construction, physical font and recommendation checks, actual deterministic layout, public checked-location measurement, source stability and save/reopen observation at `CASES_INSERTION.rs:124`. The intended checked integer halfpoint values and mark metrics are independent of the observed script size. The mark resolves from actual default Calibri and is checked against the actual Carlito bytes, rather than copying the superscript display tuple. Public height includes the actual default proportional spacing and before/after spacing. The separate readiness markers/assertions at170 and177 keep display failure from masking height failure. Exact source/body/mark admission and current/future execution outcomes still require the actual children.

The controller stops on build failure before artifact use at `controller.py:114`, requires a unique emitted Native test executable, checks all four exact selected names at133-137, and classifies only the prescribed101 plus successful setup marker, intended assertion and one failed test. Unexpected passes and setup failures stop the sequence. It writes completed child exits, raw logs and log hashes before the fallible postguard at75-89. It has an exclusive attempt directory and isolated target, with no retry or stale-binary fallback. Those controls do not close D1/D2.

Correctness: 0 additional findings. Contract: D1/D2, 0 additional findings. Panics: 0 additional findings. OOXML: 0 findings in this test-only scope. Tests: 0 additional findings. Structure: 0 findings. Smells: 0. Nitpicks: 0.

## Authentication and remaining debt

Manifest SHA256 is `f9b21a745ac12f65e147cc65ddab5d4d013b008d1b2d308085601ae124adc750`. All11 members authenticate. SOURCE_INPUTS hashes to `e9e60e1f82b735e47689f272808bc44a609561df2ef6fe529a15d909d5fa8b9e`, and controller to `bf3ecaafb4ed688b8e707918f3972f9b1cfb0a9b1921517b3d078a90762ae1ea`. All4484 Base, predecessor and worker-at-freeze hashes match actual bytes. The archive hash matches, with git archive's commit header9743a4d71452b755525e313d4eda9adcf5f7c5d1. Exactly one tracked file differs from Base, and removing the literal183-line insertion once recovers its complete Base bytes. All4483 other inputs are unchanged. All packet, contract and tool pins authenticate.

The operative plan remains `2eda40eb90af9ff71bbfb4d66960414f86192327f70ea69133872bf860acc8fb`. Its adopted stages and actual independent contract reviews were consumed as intent. This review grants no production change or runtime lease. No compiler, product import, layout, font parser, renderer, extractor, native app, oracle or test ran in this audit. All four cases remain unexecuted. Mechanical errors, failed readiness or unexpected outcomes must remain distinct from semantic RED. Original A1-A7, five kerning/script cases, saved-line0.511225 failure and0.5pt bounds, missing historical50, public/lifecycle/resource/hash/pixel/typing/packages/WASM and integrated qualification remain unchanged.
