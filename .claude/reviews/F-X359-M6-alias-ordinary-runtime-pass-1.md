# F-X359 M6 alias ordinary runtime review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

Independent review of the completed Unknown-alias property-edge cycle. Only retained source, input inventories, compiler/artifact records, discovery and runtime logs were inspected. No source mutation, compiler, test executable or Git operation was performed.

## Source and artifact authentication

All33 manifest members match recorded sizes and SHA-256 values. Manifest hash is `8d49533a76800a9604f94c11edd7897ed0423ff566940108e3cc8221da577af9`. Independent complete-source reconstruction confirms only `(Root, TocPropertyNamespace::Unknown, b"alias") => Some(Leaf)` is inserted into the property grammar. The reviewed literal produces Field5d300112 from Field1c9f5ee0, and its inverse reproduces the full before image. Both patches equal their reviewed preparation copies. No test/expectation, owner/source/marker guard or other production changes. Evidence: `.claude/scratch/F-X359-ordinary-M6-alias-20261120/M6-unknown-alias.patch:3`, `M6-unknown-alias.inverse.patch:3`, `before-field.rs:13546` and `variant-field.rs:13547`.

Each raw compiler stream has238 records, ends in successful build completion and contains no compiler diagnostic records. Both selected test-profile opt1 artifacts match their retained raw Cargo records and are nonfresh. Saved executable hashes authenticate: variant `77b7eefa7714d12a62feb6659cb0e89dbff913e647c09aceb4be776e54f210a3`, restored `a43764a20db2dffe59edc7f651c29d79ee3048ef4796035b1cd7620712881420`. Current producer executable bytes equal the saved restored artifact, without comparing that overwritten path to the historical variant hash. Evidence: `.claude/scratch/F-X359-ordinary-M6-alias-20261120/variant/compile-result.json:2`, `:40`, `:43`, `restored/compile-result.json:2` and each phase's raw `compile.jsonl:1`. Command records retain canonical cwd, pinned toolchain, locked/offline/jobs2, stack8388608 and opt1 at each phase's `compile-command.json:2`.

## Baseline and actual semantic boundary

The applicable desired baseline discovery/body/RESULTS/source-inventory members still match their original runtime manifest. That body actually passed the Word, foreign, rebound and Word-alias rows on unchanged production. Its disclosed Q374 list-completion limitation is retained, not converted to new cycle execution. Evidence: `.claude/scratch/F-X359-ordinary-variation-run-20261120/discovery-3.stdout:3`, `body-3.stdout:4` through line13 and `RESULTS.json:58`.

Variant exact discovery selects one primary test. The actual body exits101 at the intended foreign-property assertion, after the qualified Word positive and actual foreign Empty alias expanded QName, captured literal, current typed control/properties, accepted run, named-marker positions and same-owner premises. Raw observation identifies the failing property as urn:opaque, not merely the local name alias. The actual result is Some((7, "Chosen")) against unchanged required None. This is the intended property-purity semantic failure, not parser/capture/setup feedback. Evidence: `.claude/scratch/F-X359-ordinary-M6-alias-20261120/variant/discovery.stdout:3`, `variant/body.stdout:3` through line6, `variant/body.stderr:106` through line109 and `variant/body.stdout:14`. The unchanged premises and assertion are at `before-field.rs:26822` through line26854, with the added grammar line moving the variant assertion to26855. Rebound and Word-alias rows receive no variant runtime credit.

## Exact restoration and actual restored proof

Both before/restored inventories authenticate all5567 current source bytes and sizes. The entire current Field matches its before image. Its own restored compiler precedes positive exact discovery and actual primary/geometry passes. Primary reaches all four original rows and reports one passed test. Geometry reports one passed test. Both retain1340 filtered tests. Evidence: `.claude/scratch/F-X359-ordinary-M6-alias-20261120/BEFORE-INPUTS.json:1`, `RESTORED-SOURCE-INPUTS.json:1`, `restored/discovery-1.stdout:3`, `restored/discovery-2.stdout:3`, `restored/body-1.stdout:3` through line13 and `restored/body-2.stdout:45`.

I independently decoded the39 restored geometry frames. All27 paragraph/history/TOC rows satisfy original P*H pair visits, P+3*T accepted projections and2*T endpoint-related visits. All12 depth/namespace rows retain zero endpoint-related visits. The original Some7 functional assertion remains in the byte-identical body. Evidence: `.claude/scratch/F-X359-ordinary-M6-alias-20261120/restored/body-2.stdout:3` and `before-field.rs:27197` through line27215. This is restoration evidence, never variant-neutral or global performance credit.

The pre-outcome pending-restoration field remains historical at `.claude/scratch/F-X359-ordinary-M6-alias-20261120/restored/phase-input.json:10`. Actual later terminal receipts and passes are separate in `RESULTS.json:14` through its restored receipts. Existing FX211 body stderr traces are preserved and do not become compiler diagnostics or undisclosed failures.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The packet supports this intended M6-alias semantic kill and separately rebuilt exact-restoration runtime recovery. Source/artifact ambiguity, premature stages and overbroad neutrality claims were assessed without findings. No M9 or other variation result, complete Source/resource/performance/scoped/final qualification or full F359 completion follows.
