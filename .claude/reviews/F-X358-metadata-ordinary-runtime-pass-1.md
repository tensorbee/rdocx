# F-X358 metadata ordinary runtime review, pass 1

## Disposition and counts

Defects: 2, corresponding to registered Q379 and Q380. Smells: 0. Nitpicks: 0. No additional finding is created merely for unperformed acceptance or assertions after the failures.

The actual bounded result is compiler exit0, 19 positive exact discoveries, 19 bodies, 17 passes and 2 failures. Preserve both failures and return for separate diagnosis/remediation. This is not metadata acceptance, a predecessor semantic RED, Q370 closure or B1-B4 approval. The prior source-only review is not treated as runtime evidence.

## Authentication and execution evidence

Independently authenticated all 87 members of `.claude/scratch/F-X358-ordinary-metadata-q377-run-20261120/MANIFEST.json`, SHA256 `fbd7bae3e6aa0e283e1b206c45608a9a0815c46260c0c2747d2af1440acc09b7`. All 5,567 frozen input hashes and lengths match current source. The saved executable and actual selected target executable both hash to `77d5da0af8412825879a0dcfffcb6c9f2a3491c46d6b4a7344980a077d19df06`.

The selected artifact matches the actual compiler JSON artifact, is nonfresh, and has test profile opt1. The compiler stream has zero compiler-message diagnostics and ends with build-finished success=true. Recorded compiler session90070 terminal98d0cc is exit0. The command records Rust1.97.1 PATH, stack8388608, exclusive target, DEV/TESTopt1, locked/offline/jobs2 and ordinary lower LIB no-run selection. See the packet's `compile-command.json:1`, `compile-result.json:1` and `compile.jsonl:1`.

All 19 discovery logs contain their exact selector and one test. All 19 raw body summaries agree with RESULTS and terminal receipts, including the two exit101 receipts. EXECUTION-RECEIPTS retains completed discovery/body results in the selected order. This review authenticates those retained receipts and logs, without rerunning commands. See `.claude/scratch/F-X358-ordinary-metadata-q377-run-20261120/EXECUTION-RECEIPTS.json:1` and `RESULTS.json:1`.

## D1, Q379: new sticky-refusal assertion uses an inapplicable observer

The new header test genuinely reaches its zero-funded Field failure, checks result.is_err and the recorded refused flag, then fails its assertion that a new zero-byte reservation must error. The actual emission scope is inside the immediately invoked closure and has ended before that assertion. The later observed/unobserved outcome comparison and remaining loop combinations are not reached. See `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-oxml/src/text.rs:32221`, `:32238` and `.claude/scratch/F-X358-ordinary-metadata-q377-run-20261120/body-2.stderr:2`.

This assertion does not establish a production sticky-refusal regression. The newly requested FieldXmlEmission takes enabled from field_output_metric, which the empty work does not activate. reserve_inner_xml returns Ok(false) when disabled. Moreover, its enabled branch checks cumulative demand, not an unconditional refused-flag preflight, so a zero-byte request is not by itself a general sticky-state observer. The NewFieldEmission guard restores its previous state on drop. See the same frozen `text.rs:3797`, `:4939`, `:5008`, `:6256`. Correct the test's contract/observer in a separate authored phase rather than changing ledger behavior to force this assertion. Retain the original failure.

## D2, Q380: real complex projection cannot hand back its returned raw facts

The actual composition control successfully imports the real source, reaches typed complex Field projection, checks paragraph text left1right, and serializes the paragraph. On the text-observing iteration it then fails returned_run_inputs with InvalidValue("returned run raw kind or length changed"). This is an actual selected returned-fact composition failure, not missing execution or a compiler/setup failure. See `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-oxml/src/document.rs:32947`, `:32960`, `:32969` and `.claude/scratch/F-X358-ordinary-metadata-q377-run-20261120/body-6.stderr:2`.

The reached validator requires raw-slot kind, length and actual original/recorded clone allocation correspondence. Its diagnostic groups several failed predicates. These logs do not identify which slot, kind, length or allocation predicate failed, or the exact producer that lost correspondence. Do not infer equal-byte origin, blame the validator or bypass it. Diagnose actual rematerialization/clone/slot lineage separately. See the same frozen `document.rs:5629` and `:5641`.

The first no-text/no-property iteration precedes this reached text-only validation. The later exact returned Text vector, retained-map assertion, raw-count comparison, property-enabled iteration, cross-mode output equality and duplicate-attribute first-error comparisons receive no credit. Reaching projection is not a pass for registry/returned ownership or all three mode combinations. This finding records the actual failed composition contract with its cause still unresolved, rather than inventing another production defect from the unvisited assertions.

## Bounded positive evidence and remaining scope

The other seven new metadata controls pass. They include actual returned_texts=3, metadata=2, retained=2 and one empty rt slot in case4, plus three actual metadata producer records totaling315 bytes in case7. The four protected display controls, four selected earlier controls and both existing comments controls also pass. Cases18/19 are bounded actual comments success/refusal evidence after Q377. See `.claude/scratch/F-X358-ordinary-metadata-q377-run-20261120/body-4.stdout:3`, `body-7.stdout:3`, `body-18.stdout:3`, `body-19.stdout:3` and `RESULTS.json:1`.

These 17 bodies qualify only their reached original assertions on this exact producer. They do not erase cases2/6, prove all metadata/header combinations, establish every imported or clone domain, or qualify general source/copy/resource/error policy. CT_RPr correspondence, semantic Field/Ruby projector/writer work, Q370, physical/mutation axes, prepared certificates, Native/export, scoped/final campaigns and B1-B4 remain pending. No whole suite, Word/oracle or baseline result is inferred.

Only this fresh report was written. No source/test change, compiler, discovery or runtime execution occurred during review. Review ended without remediation.
