# F-X359 M6 empty-envelope ordinary runtime review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

Independent review of the completed inline-gating omission cycle. Only retained source, inventories, compiler/artifact records, discovery and runtime logs were inspected. No source mutation, compiler, test executable or Git operation was performed. My F355 author work is outside this review.

## Source and artifacts

All 34 manifest members authenticate by size and SHA-256. Manifest hash is `436d31bf629afc999ae8d3d3a07d1416f2940a47bb8c6d2ed32b2c62f5d65508`. Independent full-file reconstruction confirms the sole change removes `inline &&` from the local-name envelope predicate, reproducing Field92706055 from Field1c9f5ee0. Exact inverse reproduces the entire before image. Both patch files equal the reviewed preparation copies. No test, expectation, current-owner, marker or other eligibility code changes. Evidence: `.claude/scratch/F-X359-ordinary-M6-empty-20261120/M6-empty-envelope.patch:3`, `M6-empty-envelope.inverse.patch:3`, `before-field.rs:14124` and `variant-field.rs:14124`.

Each actual compiler stream has 238 JSON records, ends with successful build completion and contains no compiler diagnostic records. Selected artifacts match their raw records and are nonfresh. Saved executable bytes authenticate as variant `79ef7574d0d098376a5cebc0d07ecc8ff37943bb82c3df3e1e60a7dfe7cc615a` and restored `6eb97e9b93e3c8b9682526b051c5605e028212e8ec4fbdddf3a005cd6087f0b9`. The current restored producer executable equals its saved copy. The overwritten historical variant producer path is not treated as a still-current variant executable. Evidence: `.claude/scratch/F-X359-ordinary-M6-empty-20261120/variant/compile-result.json:2`, `restored/compile-result.json:2` and each phase's raw `compile.jsonl:1`. Both command records retain the pinned toolchain, canonical cwd, locked/offline/jobs2, stack8388608 and opt1 context at `compile-command.json:2`.

## Baseline and actual first failure

The applicable unchanged-production baseline members remain authenticated against their runtime manifest. The exact primary desired body passed both foreign-before and foreign-after rows, following their actual premises. Its baseline Q374 discovery-completion limitation remains separate and is not relabeled as new runtime evidence. Evidence: `.claude/scratch/F-X359-ordinary-variation-run-20261120/discovery-2.stdout:3`, `body-2.stdout:3` through line 7 and `RESULTS.json:58`.

The variant positively discovers exactly one primary test. Its actual body exits101 at the intended foreign-before assertion, with `Some((7, "Chosen"))` against unchanged required None. The no-extra positive row and foreign-before capture, qualified Empty QName, raw range398..412 outside the pair, actual current retained raw owner, accepted run and named-marker correspondence precede this assertion. This is the intended substantive-payload discrimination failure, not setup or compiler feedback. The single-line omission shifts the assertion from before line26817 to variant line26816. Evidence: `.claude/scratch/F-X359-ordinary-M6-empty-20261120/variant/discovery.stdout:3`, `variant/body.stdout:3`, `variant/body.stderr:106` through line109, and `variant-field.rs:26764` through line26816. The body summary at `variant/body.stdout:11` agrees with RESULTS exit101. Foreign-after and subsequent assertions get no variant credit.

## Exact restoration and actual passes

Both retained before/restored inventories authenticate all5567 current input bytes and sizes. Current private Field equals the complete before image, not merely a matching hunk. The restored compiler creates its own artifact before positive exact discoveries of primary and geometry. Each restored body passes one test with1340 filtered out. Primary reaches both foreign raw ranges and later assertions. Evidence: `.claude/scratch/F-X359-ordinary-M6-empty-20261120/BEFORE-INPUTS.json:1`, `RESTORED-SOURCE-INPUTS.json:1`, `restored/discovery-1.stdout:3`, `restored/discovery-2.stdout:3`, `restored/body-1.stdout:3` through line7 and `restored/body-2.stdout:45`. Actual terminal exits are retained in `RESULTS.json:14` through its restored receipts.

I decoded all39 geometry frames and independently checked the unchanged predicates:27 paragraph/history/TOC rows have pair visits P*H, accepted projections P+3*T and endpoint-related visits2*T, while12 depth/namespace rows retain zero endpoint-related visits. The original functional Some7 assertion remains in the byte-identical body. Evidence: `.claude/scratch/F-X359-ordinary-M6-empty-20261120/restored/body-2.stdout:3` and `before-field.rs:27197` through line27215. Geometry is restoration-only, with no variant-neutral or global performance credit.

The initial inventory-shape and output-directory preparation errors are disclosed before source/Cargo execution at `.claude/scratch/F-X359-ordinary-M6-empty-20261120/PREPARATION-FEEDBACK.json:2`. The closed-session redundant poll is separately noted in `variant/compile-result.json:47`. These do not count as semantic RED, a compiler retry or an additional body result. Existing FX211 stderr traces remain preserved.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The packet supports the intended M6-empty semantic kill and separately rebuilt exact-restoration runtime recovery. Artifact/provenance ambiguity, premature failure stages and neutrality overclaims were assessed without findings. No M6 property/M9 operand or other variation kill, complete Source/resource/performance/scoped qualification, final gate or whole-feature completion follows.
