# F-X375, premise-run5 evidence assessment, pass 1

**Verdict**: 1 evidence/classification defect, 0 smells, 0 nitpicks.

This is an actual independent assessment of retained execution evidence, not a product microscope or a new execution. The reviewer authored neither Source5 nor premise-controller5. Read the approved plan, Source5 and controller5 HANDOVERs, the complete saved-control helper and its callers, actual before/after XML, raw-buffer ledger, failure log, stage/outer receipts, leases and executable/source records. Only this report was written. No Source/product/controller/fixture/status edit, import, test, Cargo, process/target probe, runtime rerun or cleanup occurred.

Paths use these prefixes:

- `W` is `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex/`.
- `T` is `W/crates/rdocx/tests/integration_test.rs`.
- `P` is `W/.claude/scratch/F-X375-premise-controller5/`.
- `R` is `W/.claude/scratch/F-X375-premise-run5/`.

## Defects

### D1, replace the one-row and before-setter attribution with the actual reached schedule

`P/controller.py:614` requires exactly one observation, then its proposed outcome at `:618` asserts `setter_reached:false` and describes an initial-only assertion. Neither assumption follows from the actual Source5 observer. `T:53598` loops over six raw payload ids, and `T:53600` prints the same saved buffer immediately before each assertion. One callsite is not one execution or one helper invocation. The selected public test invokes the controlled roundtrip first at `T:53398`, before its separate marker-only loop.

The current raw log contains twelve marker lines at `R/inner/case-integration.log:3` through `:14`. Ledger observations0 through5 bind the identical1435-byte original buffer with SHA256 `b0afb7ced1e54d81fbfed5c4ca8607162bb9f2c079070f39157fb960d88f2978`. Observations6 through11 bind the identical1631-byte changed buffer with SHA256 `723e1f9f8be8a2b037a91d7f35d4f1c09779702f536dfa412c10126ff041bc95`. Independent hashes of all twelve retained XML buffers match those two groups. The original and retained complete raw logs both hash `2486af94064e0016c7de53cf80915644bf6253b50ae307aac8f8d4cc6d3dfe8d`.

Source control flow proves the reached schedule without guessing from row count. The first loop mode is span at `T:53636`. Its initial helper call is at `:53664`. After that helper returns, the test checks seven admitted controls, their original coordinates, tags C0 through C6 and complete initial qualified child order at `:53665` through `:53683`. It then calls the actual public Native `set_cell_grid_span_checked(0,0,Some(2))` at `:53688`, serializes at `:53693`, reopens at `:53694` and invokes the same helper again at `:53695`. The changed buffer itself contains gridSpan2 and width1800, independently agreeing with that span operation.

The helper snapshots main XML once at `T:53519`, then prints that unchanged buffer once per id before checking it. Thus the six original emissions and subsequent changed group prove that the initial helper returned and its six raw assertions plus the later grammar assertions passed. The six changed emissions prove the second helper reached ids0 through5, with ids0 through4 passing before the last print. The actual panic at `R/inner/case-integration.log:16` is `T:53604`, followed by the literal unknown-subtree assertion message at `:17`. It is the second helper's id5 raw-preservation assertion. It is not before every setter.

`R/inner/case-integration-buffer-0.xml:1` retains markers0 through5 and controls C0 through C6. `R/inner/case-integration-buffer-6.xml:1` retains markers0 through4 and C0 through C5, but lacks terminal marker5, its exact child bytes and C6. The surviving A cell has span2 and B remains. This is actual lost payload after the reached public span/save/reopen path, within the approved A1/A5 preservation contract. The first failing assertion proves missing raw id5. The missing C6 is an additional direct XML observation, not a claim that its later coordinate assertion executed.

The classifier's one-row requirement fails after raw retention, as the traceback in `R/inner/SUMMARY.json` records. That separate controller AssertionError explains outer failure and empty classified outcomes. It does not erase the child's actual101 or the previously persisted buffers. Earlier before-setter wording in Source5/controller HANDOVERs and `.claude/reviews/F-X375-premise-controller-pass-2.md:31` must remain historical claims, with an explicit corrective adjudication appended rather than edited away. A reused helper's source line alone cannot identify the phase of an assertion.

Recommend INT adopt the current evidence as bounded semantic RED for saved controlled-span payload preservation after full source/artifact authentication. Retain the failed controller result separately. Correct future classification to the actual per-helper/per-id observation schedule, without altering fixtures, expected payloads or assertions. No rerun is needed merely to make these already retained raw rows fit the old classifier. Product repair authority and further execution remain separate decisions.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Process, source and artifact provenance

The actual retained stage records show check0, build0, positive-list0 and selected-case101, with four inner primaries. Each recorded lease has actual waited completion, owned PID/PPID/UID/PGID/start identity, no timeout, no signals and clean primary cleanup flags. The outer lease records the fifth waited primary with exit1. The outer-finalization receipt retains that returned exit and primary lease qualification. These are persisted process observations, not a new live process/resource proof or proof that a receipt persisted itself. Root's external completed-tool observation and full authentication remain separate.

`R/inner/integration_test-EXECUTABLE.json` binds the actual `integration_test` artifact to retained executable SHA256 `c16341b554fe7a55f99df4427cbcca443f9258b6ab07f7c81f450f59cc04bbc5`, fresh:false, opt1/debug2/assertions/overflow and the Source5 catalog `6779d10ae8390f307fdcd04db3fa62c9de8ef2aace15c95e871e0c2bf276b17b`. The actual case request uses that retained executable and the exact selector with nocapture and one test thread. Current integration source independently hashes `f0e72f06a0822c4d98a6d449612d15edfea418d3d80adb29559f14e96be6b8d7`, matching Source5. The final Source guard records5131tracked files/224compiler inputs and source writes false. The summary records no final guard errors. Root still must authenticate all source, current/archive outputs, executable identity and lease records completely. This review did not access the target or independently rehash the entire artifact union.

The buffer ledger retains exact physical lines, byte lengths, hashes and marker/JSON offsets. Its first marker follows the exact libtest preamble. The two-group hashes were checked against the actual retained binary XML, and the complete raw log remains unchanged. Framing success and raw-byte custody are distinct from the classifier's rejected cardinality premise.

## Bounded semantic conclusion

The actual observed public failure is payload loss after the first span growth/save/reopen path on the tests-only Source5 Base, conditional on Root's complete source/artifact authentication. It is not compiler/setup failure and not just a private helper disagreement. It does not qualify intended coordinate assertion `T:53716`, full qualified order assertion `:53724`, payload-equality loop `:53729` or inverse span at `:53738`, all downstream of the failing helper. Leading/trailing modes and their restoration paths are unreached in this selected function. The later marker-only test body is likewise unreached. Prior separately accepted Native negatives retain only their original limited scopes.

No exact internal causal fix is proved by these buffers, and no repaired source, GREEN, mutant kill, installed Python, schema, Word or full Base completion follows. Full feature remains incomplete with genuine LOCAL/provider, all six directions, controls/order/raw preservation, actual installed bindings, mutations, scoped/HLD/microscope, integration and final gates pending. Preserve every old report/seal and this actual failed attempt. Review ends and ownership returns to INT.
