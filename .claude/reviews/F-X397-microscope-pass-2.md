# F-X397 implementation microscope pass 2

**Reviewed**: full feature against claim Base `dc84871f856fc21ef6b128b74e41875d9b4e45c2`, three files, 3133 added and137 removed lines. The full working diff was captured before any later mutation campaign. Governing immutable document is `7b76825271701b055411305c819f59f749750291f11d61bef99534390f28a5d8`.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. END.

## Defects

0. Pass1 D1, registered Q971, is addressed by the narrow qualified-required-attribute guard and its actual RED/GREEN discriminator.

## Smells

0.

## Nitpicks

0.

## Identity, full scope and unchanged assessment

This is a full implementation microscope successor. All six aspects, correctness, contract, panics, OOXML, tests and structure, are included. The complete pass1 assessment on d9 remains applicable where exact bytes are unchanged. The new material is one existing-module test body and one nine-line production guard. No source was patched or executed by this reviewer.

Authenticated all eight members of guard-source1 manifest `0cc4acf4c05ce8fcfb6498c3438035602b9a6e4e5979ffab945b1981d6921c23`, all seven members of tests-first source manifest `a5fd0b5c5136b377166fc0b200ade29590ce7aed2d252c413a4dd2952570ff87`, all22 actual RED runtime members under `fad942e6d98e650c405896d3ce89397446b2f28dec3e35d3f09f5b17603c0850`, and all50 GREEN runtime members under `30d2bdcc9731ebd186dd7e311310a8b01610963dc7e80868523875cf84a166ec`.

The actual tests-first source b225 contains the entire previously reviewed d9 file as an exact prefix. The guard forward/inverse and full images identify only the required-presence change, and the complete Q971 test and all subsequent bytes are identical between actual RED and GREEN. The original eight peer pins remain unchanged. HLD04 is `cb9a06e45c8b7940e84e27ca736f6bd737676ec4e8a70a990fb64cc3df1bb53d`, HLD10 is `4ec03d48252213ffe1ec8b22f8ef7ec703fceae6930c90d97139fc2fef211105`, both exact to pass1. Subsequent readings used the immutable fixed document rather than a temporary live variant.

## Q971 closure

The guard runs only after existing duplicate lexical/expanded attributes, actual namespace resolution and value checks. For a qualified child ins/del it requires an actual Word id tuple and an actual Word author tuple before either Start or Empty is admitted. The existing id parser still enforces i32. Author remains the existing decoded string policy, with no new nonempty restriction. Date stays optional. Missing required attributes return Ok(None), retaining original strict replay success or refusal rather than changing general document admission. See `crates/rdocx/src/document.rs:4344` and `:4374`, and `.claude/plans/F-X397-design.md:64` and its Q971 amendment.

The new body constructs complete actually namespace-qualified XML, with w and q bound to Word and x bound foreign on the real root. It calls the finite correspondence parser with an empty inherited frame. No fake model, Source, permission, receipt or parser stub is supplied. Valid cases cover both revision kinds, Empty, paired-empty and paired-nonempty forms, and canonical, alias and cross-alias attribute prefixes. Optional date is present in paired-empty cases and absent elsewhere. Foreign same-local and independently missing id/author cases are distinct. See `crates/rdocx/src/document.rs:117870`.

The actual tests-first body passes24 valid and36 foreign cases, then fails on the first missing-both Empty w:ins because the old finite parser returns Some. Only that first missing case is an observed old-source failure. The later35 missing rows are unvisited in RED. The unchanged fixed body subsequently prints and rejects all36 distinct missing rows and reaches its final count assertion. Thus actual GREEN covers all96 cases without rewriting an expectation or silently truncating the denominator.

## Full implementation aspects retained

The strict owner matcher remains first. The fallback retains the approved finite child grammar and complete source-peer/current-candidate ambiguity checks. Source shells come from exact original physical ranges, while current child events remain actual current bytes. Unknown root lexical names, decoded values and resolved bindings remain significant. Current versus restored root and every finite child meaning are checked under their separate actual frames. Finite marker exclusion uses bounded same-owner ranges rather than equal raw-string subtraction. None of those mechanisms changed in Q971. See `crates/rdocx/src/document.rs:4092`, `:4502`, `:4862`, `:5254`, `:5564`, and `:5680`.

Private mask-query facts remain tied to actual typed model assignments, complete literal paired writer streams, fresh values and unique unmasked retained-source/current associations. Only actual witnessed qualified ID values are rewritten in temporary query source openings, and full facts are rebuilt before checking actual new IDs. Opaque same-ID references stay old. No sentinel spelling, equality-only selector, lower/public API, Source factory or publication permission is introduced. The existing optional-block/full-writer and authoritative-error branches remain unchanged from pass1. See `crates/rdocx/src/document.rs:27659`, `:27882`, `:28141`, and `:30183`.

Q970's generated-piece shell metadata transport remains intact. Complete event reach/count and current input/source equality precede final whole-stream admission and copy. Current child Source ranges are not replaced with an old subtree. Failure still installs no replacement source and does not promise restoration of the consumed call-local slot. Existing identity, sticky refusal, complete XML admission, repeat and final transport boundaries remain. Both ordinary and scoped outputs retain their separately tested paths. See `crates/rdocx/src/document.rs:5394`, `:5927`, `:6053`, and lower `crates/rdocx-oxml/src/document.rs:7358`, `:7628`, `:8410`, `:8476`.

The checked consumer map remains preflight, identifier preparation, ordinary/scoped main serialization, comparison preparation and existing comment movement/projection. Unsupported opaque and namespace cases retain the strict policy and staged model/package boundary. The guard adds no indexing, unchecked arithmetic, persistent state, trait, generic, new file, module or visibility change. No additional panic, structure, namespace-order or compatibility defect was found in the unchanged full implementation or new material.

## Actual affected GREEN

The sealed50-member packet records ten launches: scoped CHECK, fresh Native LIB, four exact positive catalogues and four independent bodies, all exit0. Independently checked each launch/result source9 pair and all eight cleared compiler overrides plus both diagnostic variables recorded absent. These join to source7b and the unchanged HLD/config/backend pins. Compiler descriptors were consumed as ordinary data only. No executable or saved target was accessed by this review.

The four actual bodies establish:

- Q971's24 valid,36 foreign and36 missing-required finite cases.
- The unchanged Q970 scoped query body through exact ordinary/scoped bytes, qualified new-ID versus opaque old-ID inventory, installed current output Source and actual repeat equality.
- The existing deletion-only typed-wrapper publication control.
- The real public removal/collapse lifecycle retaining its deletion, actual zero-width descriptor and source envelope.

Raw stdout and individual result files support these observations, rather than an aggregate pass count. Earlier source/runtime failures, Q970 RED/GREEN, public body/cell/control no-op/edit save/reopen/repeat, source-qualified root/query/marker controls, compatible shadow, real allocator/opaque sentinel and comment observations keep their exact applicability and limits from pass1. This affected batch is not a fabricated fresh execution of those earlier cases.

## Acceptance and remaining debt

Q971 closes pass1's only recorded defect. A1/A3/A4 retain the qualified original alias and real public edit lifecycles. A5 additionally has the corrected finite revision boundary and the existing distinct zero/collapsed/raw-only/shadow/atomic controls. A6 retains actual ordinary/scoped query and shared-comment coverage, and A7 retains its actual staged atomicity/ownership observations. No universal native, binding or imported-XML claim follows.

A2's unchanged original18 comparison composition is still pending at this review's evidence boundary. The applied-but-unemitted typed-record rider remains explicitly unwitnessed, not supplied by deletion-only or raw-only controls. The separately authorized five mutation variants and strict scoped gates are not credited in this review. Any later outcomes need their own immutable source/applicability receipts, without moving this reviewed7b epoch. A8 reconciliation, prepare/integration/LOCAL and full feature acceptance remain pending.

Final integrated hash49/seven samples, complete suites, native Word/schema, public/installed bindings and CLI, hosted CI, SemVer/version, verify/sprint-review/close obligations remain unchanged. Zero findings establishes the reviewed source verdict, not completion of those gates. Only this canonical review file was written. Return to INT.
