# F-X359 bookmark M3 ordinary runtime review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

Independent review of the finite numeric-ID-order M3 cycle. I inspected retained bytes, source correspondence, compiler/artifact records, discovery and runtime output. No compiler, test executable, source mutation or Git operation was performed. Prior source authorship and F355 work are outside this attestation.

## Authentication

All 34 manifest members match their recorded hashes and sizes. Manifest SHA-256 is `83057da53fdddf3d865d7a2935fea5b0715243412437b9782d0d3d5a7f6f3192`, and HANDOVER SHA-256 is `90a793ee1111e28203a70ee75e5348f708302ac00f106625c7598177a0ce39af`. Comparing complete sources confirms only the reviewed local borrowed-vector numeric sort replaces physical range iteration. The actual stored physical range order, existing eligibility code, tests and expectations remain unchanged. Exact literal application reproduces Fieldd5842f41 from Field1c9f5ee0 and the inverse reproduces the full before image. Both retained patches are byte-identical to the reviewed preparation copies. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/M3.patch:3`, `M3-inverse.patch:3`, `before-field.rs:14418` and `variant-field.rs:14418`.

Both raw compiler JSON streams contain 238 records, end in successful build completion and contain no compiler diagnostic records. Their selected artifact objects exactly match their compile-result records and are nonfresh. Actual saved executable hashes match those pins: variant `f6c13cf61046172bdd269323ed3a2d902c2fcbf774a7c205c149bc4299853505`, restored `5513a59a47897c6097ed593a7e20b266a99908fa2a9811e5fe3af92421d3a8e8`. The current restored producer executable matches the saved restored bytes. Its later contents are not compared against the historical variant hash. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/variant/compile-result.json:2`, `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/restored/compile-result.json:2` and raw phase `compile.jsonl:1`. Recorded commands preserve canonical cwd, pinned toolchain, locked/offline/jobs2, stack8388608 and opt1 at each phase's `compile-command.json:2`.

## Actual desired baseline and failure stage

All 34 prior M2 manifest members remain unchanged. This authenticates the applicable M2 restored current-link desired baseline: exact discovery and an actual passing body after the captured/current-link/two-eligible-pair/same-owner premises. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M2-20261120/restored/discovery-3.stdout:3`, `restored/body-3.stdout:3` and `:6`.

M3 exact discovery selects one primary test. Actual execution reaches the printed premises and fails at the intended physical-first selection assertion, reporting `Some((7, "CurrentChoice"))` against unchanged required `Some((91, "FirstPhysical"))`. The two extra production lines move this assertion to variant field.rs:26746. It is not a discovery, capture or owner-setup failure. Later rebuild/output assertions receive no variant execution credit. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/variant/discovery.stdout:3`, `variant/body.stdout:3`, `variant/body.stderr:54` through line 57 and `variant/body.stdout:11`. The source premises and assertion are preserved in `variant-field.rs:26704` through line 26746. Exit101 and actual terminal d2bf7d agree at `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/RESULTS.json:10`.

## Exact restoration and actual passes

Current private Field bytes equal the complete before image. All 5567 current source inputs match the retained restored inventory, which is byte-identical to the prior M2 restored inventory. Restoration is complete, not a partial hunk claim. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/RESTORED-SOURCE-INPUTS.json:1` and `AUTHENTICATION.json:2`.

After its own successful compilation, restored primary and geometry selectors each positively discover one test and each body passes one test with 1340 filtered out. The primary again reaches the actual premises and proceeds through later assertions. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/restored/discovery-1.stdout:3`, `restored/discovery-2.stdout:3`, `restored/body-1.stdout:3` and `:6`, and `restored/body-2.stdout:45`. Recorded exits and terminals agree at `RESULTS.json:23` through line 38.

I independently decoded all 39 retained geometry observation frames and checked their original predicates against current source. The 27 paragraph/history/TOC rows retain pair visits P*H, accepted projections P+3*T and endpoint-related visits 2*T. The 12 depth/namespace rows retain zero endpoint-related visits. The existing Some7 functional assertion remains in the unchanged test. Missing zero-history counter keys correctly mean zero under the existing metric helper. Evidence: `.claude/scratch/F-X359-ordinary-bookmark-M3-20261120/restored/body-2.stdout:3`, `before-field.rs:27197` through line 27215 and `METADATA-FEEDBACK.json:2`. The disclosed metadata KeyError correction changes no raw result or execution credit. The earlier pending-restoration phase record remains historical at `restored/phase-input.json:10`, while completed outcomes are recorded separately in RESULTS.

Geometry is restoration-only evidence, never neutral under the variant. Existing FX211 stderr traces are retained, rather than misreported as absent diagnostics or new failures.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The packet supports this intended numeric-order semantic kill and actual exact-restoration runtime recovery. Provenance ambiguity, premature failure stages and overbroad neutrality/geometry claims were assessed without findings. It does not qualify current-link, shortest-range or generated-prefix variations, global resource/performance bounds, full source/scoped/final gates or full F359 completion.
