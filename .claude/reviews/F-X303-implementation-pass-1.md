# F-X303, implementation, pass1

**Reviewed**: /microscope F-X303 --working. Independent reviewer Codex scope_successor_design_review, actual implementer Root/Codex. Worker work/f-x303-codex, immutable Base51ce60cebb9b52e08fab2e7ee5ef9e76a0b4e245. Actual11 paths,687 insertions/30 deletions: four lower implementation/test files, four existing Native/PPT/Python/CLI public carriers and exactly three HLD files. F303 is in-progress in CURRENT_SPRINT and BACKLOG. Full working diff SHA256 13718701507e7bf40b5ca918bcf7662e9bd2d55596e41168d4254587ad57f7b3.

**Verdict**: 2 defects,0 smells,0 nitpicks. Both are test-compilation/configuration defects. No production logic or semantic defect found in this bounded audit. Public/final checks remain explicitly pending, not failed executions invented by this review.

## Defects

### D303-T1, new Native public test cannot call mutable serialization through an immutable binding

`crates/rdocx/tests/integration_test.rs:42058`
`crates/rdocx/tests/integration_test.rs:42065`
`crates/rdocx/src/document.rs:28189`

The new public control binds `let document = Document::from_bytes(...)` and then calls document.to_bytes(). The actual public to_bytes receiver is &mut self. This uncompiled new integration test therefore requires a mutable binding and cannot compile as written. The local lower-crate checks and five passes happened before this public carrier was added and do not contradict this source finding. Correct only the test's receiver mutability while preserving its real opaque/main/payload/reopen assertions. No public product API change or reduced assertion is required. No compiler was run by the reviewer.

### D303-T2, cfg(test) reserve controls depend on a debug-only Cell import

`crates/oxml-opc/src/package.rs:4`
`crates/oxml-opc/src/package.rs:185`
`crates/oxml-opc/src/package.rs:1535`

The existing Cell import is gated only by debug_assertions. The new reserve fault expression and its test static use Cell under cfg(test), without that additional debug restriction or another import. In test && !debug_assertions, including release-profile unit tests, both references lack Cell in scope. Debug local producers do not exercise that configuration. Align the new test references/import with their actual cfg availability. This is a test-build defect, not a request to add a new full runtime campaign, change the reserve policy or widen shipping code. Existing release library code with test=false is unaffected by these particular references.

## Smells

Zero.

## Nitpicks

Zero.

## Correctness, contract, panics, OOXML and structure checked with no additional findings

Read the full approved F303 plan, selected attribute/ownership closure, progress, complete diff and cited HLD worklist. The implementation stays within the four approved lower owners. No new API, lifetime surface, crate/module/file/trait/dependency, retained cache or Source authority appears. Existing public get_attr and all Native serialization_proof paths are untouched.

Package opening retains entry/name/declared size/aggregate checks before capacity hint. The hint is checked min(declared, remaining admitted expansion,64KiB), optional/fallible, and cannot replace the actual bounded read, CRC or post-read limits. It does not allocate an advertised huge value. Retained content-type source reconstruction still invokes the actual second parser after all relationship reads, before the raw map is consumed. Ordinary Vec buffers then move into their Arc owners. Metadata remains owned and no borrow escapes the consumed map. Existing normalized duplicate identities, UTF16/XML-character checks and relationship error order stay.

Raw capture reborrows each quick-xml event into the same synchronous Writer before reader buffer.clear. Start-tag-only checked capacity does not scan the fragment. Tag-name/depth tracking, source-range recording, all existing event variants, partial EOF and actual reader errors stay. The Writer's result owns its output bytes, not the event borrow. No XML normalization, namespace repair, schema ordering or opaque loss is introduced.

The two selected numeric helpers match the owned getter's exact attributes().flatten().find(local-name) sequence, retain the selected Attribute, validate its raw UTF8 only after first-match selection and parse immediately. Optional invalid UTF8 stays None, required stays MissingAttribute. Parse errors own the same selected value. Entity escapes are not decoded and later matches are not substituted. Existing i64/i32 callers and d-before-sp order remain. All other owned/model attribute readers stay their old path.

No new unchecked production indexing, unwrap/expect or resource channel is introduced. The raw output reserve may decline to the old growth policy. No portable allocator bound, aggregate-copy saving or2x RSS claim is made. Generic helper signatures were existing multi-client code, not new speculative abstraction. HLD03/04/12 describe current implemented policy without calling pending full qualification complete.

## Tests and evidence challenge

Read the actual source assertions and retained old/green/affected raw outcomes in /private/tmp/rdocx-s961-f303-implementation-1. The actual OLD four children exited101 only after their semantic marker and the intended copied-byte predicate, with observed values400606,240,53,53. These are respectively ordinary publication payload bytes, event payload bytes and two numeric temporary-value units, not complete allocator/peak/RSS measurements.

The first repaired batch built/listed successfully and recorded five passing cases plus check0. Its later strict Clippy101 was the test-only double-ended iterator last call. The preserved affected successor reran the capacity case successfully, fmt0 and strict three-lower-crate all-target/all-feature Clippy0. Current four lower file hashes match that latest affected source input. Other four GREEN observations retain their applicable unchanged test/production bodies. No new runtime was performed by this review.

Pointer observations are activated locally and measure actual read/emitted/selected storage while the original source is still live. Package controls check payload0/1/many, held clone independence and reopen before the work gate. Capture controls check actual bytes/source ranges/BOM/reader modes/EOF/error before event-copy gate. Numeric controls compare complete variant/payload Debug results to the unchanged owned getter on missing/alias/duplicate/malformed/UTF8/entity/overflow inputs, before their scoped copy gate. Actual usize::MAX reserve transport produces a TryReserveError branch rather than a fabricated counter. Huge declared payload refuses before its hint. These discriminators would reject restoration of the old production copies, as the retained OLD receipts demonstrate.

The four new public controls were added AFTER those lower runs and are explicitly unexecuted. D303-T1 must be fixed before their compile. The existing CLI inspect JSON is a flat schema-one envelope and its paragraphs/tables assertions match actual API/imports. PPT and Word tests exercise real package/open/reopen paths with opaque source and large payload. Installed Python borrows a real held paragraph through its no-op save/reopen scenario. None is an installed or CLI qualification until an actual admitted producer/run exists.

Root's suspected Python double-escape mismatch is REFUTED. Static AST literal inspection, without importing/executing the test module, shows payload unit [127], hence100000 bytes, and CDATA bytes [206,188], actual UTF8 μ. No literal ASCII backslash escape remains in that CDATA. It matches the intended byte domains of the Rust fixtures. This does not assert entire cross-language ZIP archives are byte-identical or call the unexecuted Python test passing.

## Acceptance and remaining gate disposition

- A303-1: local move/held/reopen observations actual within their source-bound subset. Full public/archives/physical memory union remains.
- A303-2: actual bounded hint/real reserve-overflow/lying declaration subset passes locally. Existing malformed/CRC/alias/UTF16/resource/full archive regressions remain required final coverage.
- A303-3: actual local capture byte/range/reader subset passes. Full shared Word/PPT/raw/event/error corpus remains. No new parity claim.
- A303-4: actual two numeric helper controls pass and public getter is unchanged. New public carriers/installed typing/semver/package union remain unexecuted and no Python literal defect is inferred.
- A303-5: no full Source proof is removed or replaced. Existing source/Field/fallback and F286 ordinary/private final obligations remain, including all actual historical failures. Local pointer equality is not a Source receipt.

All49 hash keys/seven pixels are expected unchanged, with full relevant inflated bytes and capture transcript checks retained. HLD worklist is implemented, but final schema/archive/native/public/typing/WASM/package/Source/memory/history/calibration and consolidated numerical qualification is pending. This first implementation microscope is not a /verify pass, provider completion, handoff approval or Done record.

## Provenance and end

Only this private review was written. No worker/canonical/source/progress/packet/fixture/baseline or prior receipt changed. Read-only git/source/hash/receipt and Python AST literal inspection supplied evidence. No compiler, formatter, product import, parser/decoder, test/controller/prototype, native/render or qualifying timing/RSS action ran. Diff and lower source identities stayed frozen through the audit. Return to Root for a separate narrow test-remediation phase, followed by actual affected review/checks. No fixes in this pass.
