# F-X359 bookmark M2 ordinary runtime review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

This independent review authenticates the completed M2 mutation and restoration cycle. It excludes my F355 work and earlier source authorship. Only retained bytes, compiler records and test output were inspected. No compiler, test executable, source mutation or Git operation was performed.

## Source and artifact authentication

All 34 manifest members match their recorded sizes and SHA-256 values. Manifest SHA-256 is `6f8bd1497f8b39a343ba6dae2835ccd43b810a2efcdb558d65671ee07ecb2257`. Comparing full before and variant sources independently confirms exactly one operator change: `.all(|position| *position > start && *position < end)` becomes the OR predicate. This reproduces Field `961214609b61281bae6a82f20ed0a4ca4d39db884c8ee31d7aa910c891ba29c2` from `1c9f5ee0cc0401c2daf2c8fe4e5ee76ee9a18a76cfcc9c1af54f0010c432a7d0`, and the inverse reproduces the entire before image. Tests, expected assertions and surrounding production remain byte-identical. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/before-field.rs:12489` and `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant-field.rs:12489`.

Both raw compiler streams contain 238 JSON records, end in successful build completion, contain no compiler diagnostic records and include the exact selected artifact in their compile-result metadata. The selected variant and restored artifacts are both nonfresh, test-profile opt1 builds. Saved executable bytes match their respective full hashes. The current restored target executable matches its saved copy. Variant LIB is `c08dad855be55279e57d2e8ccd570daa9b7c0597f639375ec444d1ac328df833`, restored LIB is `4805cbe59329c0dcc48795d0ff13de644cc98cfc754837333307532298885781`. Thus restoration runtime uses a separately rebuilt artifact, not merely restored text or the variant executable. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant/compile-result.json:2` and `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/compile-result.json:2`, with raw producer records in each phase's `compile.jsonl:1`. Both command records retain the pinned toolchain, canonical cwd, locked/offline/jobs2, dedicated target, stack8388608 and opt1 environment at their respective `compile-command.json:2`.

## Desired baseline and reached M2 failure

The actual strictness baseline passed on M1 restored source before M2 selection. I authenticated its discovery, body logs and RESULTS against the M1 manifest. The body reaches its whole90/nonwhole7 and later physical-selection assertions and passes. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/pre-M2-discovery.stdout:3`, `.claude/scratch/F-X359-ordinary-bookmark-M1-20261120/restored/pre-M2-body.stdout:3` and `:6`. This is a desired baseline, not M2 runtime credit.

M2's positive exact discovery reports one primary test. Actual execution exits 101 at the unchanged `preceding real field-end Content remains authoritative` assertion. The captured operation, one actual TOC span, physical first pair90 and whole90 assertion precede the failing nonwhole7 assertion. The OR predicate incorrectly admits pair7 despite the earlier real field-end Content. This is the intended semantic failure, not setup/compiler/capture feedback. The subsequent fragment-selection and ordinary physical-order assertions receive no variant execution credit. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant/discovery.stdout:3`, `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant/body.stderr:54`, `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant/body.stdout:10` and `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/variant-field.rs:27385` through the reached assertion at line 27388. Recorded exit and terminal agree at `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/RESULTS.json:8`.

## Actual restoration

All 5567 inventory members match current private source bytes and sizes, including full restored Field1c9f. The exact inverse therefore restores the full inventoried input set, with no stacked mutation or fixture change. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/RESTORED-SOURCE-INPUTS.json:1` and `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/phase-input.json:2`.

After restoration compilation, three exact discoveries each select one test. Strictness passes and reaches all its later observations, geometry/functional control passes, and the current-link physical-order fixture passes after its actual capture/current-link/two-eligible-pairs/same-owner premises. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/discovery-1.stdout:3`, `discovery-2.stdout:3`, `discovery-3.stdout:3`, `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/body-1.stdout:3` and `:6`, `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/body-2.stdout:45`, and `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/body-3.stdout:3` and `:6`. Actual exit0 and distinct terminals agree at `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/RESULTS.json:17` through line 42.

Geometry is credited only on restored source. Its pass does not establish neutrality under M2. The current-link pass is a desired baseline for a possible later M3 cycle, not an M3 kill.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The evidence supports the intended M2 semantic kill and actual exact-restoration runtime recovery. Source/artifact ambiguity, weak semantic-stage discrimination and overbroad geometry claims were assessed without findings. This does not qualify M3 or other variants, source/resource/performance gates, final verification or full F359 completion.
