# F-X404 six-sensitivity protocol review, pass 1

**Verdict: 1 defect, 1 smell, 0 nitpicks.** The operators and source-bound discriminators are coherent. D1 must close child ownership across receipt-write failure before execution. S1 should batch the restored GOOD checks without weakening any mutation or restoration predicate.

## Identity, scope and independence

Read F-X404-source8-six-sensitivities-prep1-20261129/HANDOVER.md first, then the full protocol, request, grant template, controller, preservation/guard/baseline records and all six operator/full-image/forward/inverse pairs. Authenticated all40 members under manifest2e316354df9588c05e63057c3171db1a4e13627292d518423d4ea7c32e6b91f4. Current worker Source8 revision.rs is the exact453225-byte GOOD, SHAcefdda328fa76b6f7f57eaa55bc984ae640fcb0e58a5c2e080451008dd8c5f32. Runner SHA isab04ac35c140fc1c5dbc993f7bcebcd7983275a630d3c455a1b8adc9d9882f54.

All7123 tracked guards and exact membership, mixed24 Native rows,30 configurations and ambient presence/byte guards match. Reconstructed every mutant from its unique production replacement, applied each frozen forward/inverse in memory and verified complete GOOD recovery. All six retain the exact211269-byte root-test tail, SHAdf7c033b42be4fa8f5850556369a480632016785ce8495394482e6d0de275ff2. No controller/import, patch process, Cargo, target query, source mutation or runtime was performed.

I authored some F404 controls, but did not author this protocol, its runner, operators or Source8 corrections. This is an independent bounded protocol/operator/cause review, not an independent re-review of my own original test authorship or a full implementation microscope. Only this report was written.

## Defects

### D1, a started child can escape waiting before source restoration

Citations: `.claude/scratch/F-X404-source8-six-sensitivities-prep1-20261129/one_variant_proposed.py:38`, `:39`, `:40`, `:170`, `:204`, `:207` and `:210`.

child starts the owned process with Popen, then writes its started receipt before entering the try block protecting owned.wait. A receipt-write failure or interruption at that point propagates to main while the compiler/test may still be running. Main catches BaseException and its finally immediately restores exact mutant bytes. Thus the stated invariant that every owned child reaches END before restoration is not true on this ordinary setup/logging failure path. It can also return control without owning the still-running compiler through its completion. Exact source-byte checks do not prove that the child stopped reading it.

Cover the entire post-spawn lifetime, including started-receipt writing and interruption handling, with guaranteed owned-child completion before propagating any failure to source restoration. Preserve failure status, dependent CAT/BODY UNVISITED and zero semantic credit. Do not infer child exit from a missing receipt, launch a replacement or overwrite unknown source. This is a static controller defect, not an actual process failure observed by this review.

## Smells

### S1, restored GOOD mode recompiles the same source separately for each sole test

Citations: `.claude/scratch/F-X404-source8-six-sensitivities-prep1-20261129/PROTOCOL.md:42`, `:44`, `:52`, `one_variant_proposed.py:119` and `:170`. Governing rule: `.claude/WORKFLOW.md:31-35`.

The protocol specifies six separate variant/restored-GOOD observations, with each GOOD invocation freshly building the identical guarded Source8 and running only its linked variant's sole selector. There are only four unique affected bodies. No product/configuration difference justifies repeatedly compiling that same restored binary solely to execute another already named test. Separate grants and manual causal dispositions are valuable, but need not multiply identical GOOD builds.

Root's proposed batching is valid: retain one manually granted mutant build/catalogue/body per axis, exact complete source/config restoration after each and six independent raw semantic dispositions. After the last exact restoration, use one separately granted fresh GOOD lib build and its copied artifact for four unique exact catalogues and four bodies. Bind all six prior restoration/PRE/disposition hashes, preserve actual per-selector results and stop dependent work on an abnormal build/catalogue/setup frontier. Keep manual first-frontier classification for every mutant. This changes scheduling, not required semantic coverage or restoration evidence. No automatic campaign or retry is recommended.

## Operator and discriminator assessment

No further finding. All tests remain unchanged, including their actual root placement. The six frozen replacements affect production only and are independently reversible:

| Axis | Actual discriminator and honest frontier |
|---|---|
| K1 | Disables only qualified child interception. A2 legal complete-pair public success distinguishes the generic adjacency route. An actual reached adjacency refusal may count, not a compiler failure |
| K2 | Advances over every nonparagraph generic boundary. A4 first missing-source-start Accept still declines new proof and requires exact old adjacency refusal. Actual changed Result/cause must be inspected |
| K3 | Reverses removed/retained pairs in both directions. A2 may encounter generic adjacency before a shell assertion. Protocol explicitly leaves later shell/style assertions unvisited in that case |
| K4 | Replaces only both initializer scope operands with All. A3 partial selections distinguish unauthorized pair/range retirement while actual state.scope and classifier fixtures remain unchanged |
| K5 | Adds four retired physical ranges to the public selected-revision count. A2's literal real-revision count4 is the deciding assertion. Count8 is prospective arithmetic until actually observed |
| K6 | Omits only private observed-renderer initialization. A7 first calls plain private resolve_story_xml, so an adjacency refusal proves that entry-route omission only. It does not prove mapped leaves or publication tails executed |

These are meaningful proposed one-axis faults, without widened fixture admission or a presumed kill. Each actual body exit, including0/101/signals, still needs Root's raw cause/footer disposition. K1 and K3 sharing a possible adjacency frontier is disclosed and does not merge their different operator identities.

## Baseline, artifact and restoration checks

Authenticated the bound actual Source8 baseline operands and the four zero receipts for A2/A3/A4/A7. Their same905ac6ee artifact and actual passing footers remain existing baseline evidence, not mutant or restored-GOOD results. The synthetic selected bodies require no private Word file/environment. Neither donor inspection nor widened A8 support is necessary or authorized.

The runner otherwise requires an explicit one-variant grant, exclusive source/Rust lease, actual adopted baseline and pinned request/operator/review/guard hashes. It selects the actual unique rdocx manifest/lib/test artifact, successful build-finished, fixed source path, exact all-features list and fresh=false. It verifies target ownership, copies/hashes the executable before use and requires the sole positive exact catalogue before the one body. There is no guessed package-ID suffix, stale binary fallback or automatic101 credit. Environment construction excludes private Word inputs.

Exact known-mutant restoration and unknown-byte no-overwrite refusal are correct once D1 guarantees child completion. Final whole guards remain mandatory. The runner has no next-variant loop, retry, repair or automatic GOOD. Its same-variant restore/PRE/manual-disposition linkage is explicit, while S1 requires extending the final GOOD binding to all six restored axes and four unique bodies. The grant template is deliberately execute=false and cannot authorize itself.

## Disposition and remaining limits

Defects:1, D1. Smells:1, S1. Nitpicks:0. No additional operator, test-byte, artifact-selection, guard, unknown-source-overwrite or cause-classification finding was established. Return for separate normal protocol remediation and different affected review before runtime grant. Preserve this40-member packet and all Source6/7/8 failed and passing epochs. All six actual mutation outcomes, final restored GOOD, full working microscope/scoped/renderer LOCAL/integration and Native/installed/Word/schema/hash49/resource/SemVer/full gates remain unearned where pending. END.
