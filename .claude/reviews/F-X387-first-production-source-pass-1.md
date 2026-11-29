# F-X387 first production source preflight, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

Independent focused production-source preflight. Author is f399. I did not author this patch. This is not a full working microscope, a compiler result or FIXED runtime qualification. No source, plan, progress, evidence, target or status was changed.

## Identity and scope

Read worker F-X387-fixed1-source-20261129/HANDOVER first, SHAca39459ce430c199718c40fbbce51a960c429f43d6ed908dc13026839f460e9b. Read the complete488-line PRODUCTION.diff SHA12f64816d537dda4f66f7ed45225cc076a12764a6b337a6693ce9e842a0fd668 and affected caller/provider code against approved plan b758cef1.

Independently authenticated all seven manifest payloads and seven actual source/configuration pins against manifest2006b424f5bb75fdc3b0af3df6630078cb4803fab0ac27be448c2c35ea721ac6. Actual comparison source is85547b1cdb4828226ba97ef504d6cbc4b13af7558feb75a5258c17021801b980 against before70f976ec. The complete existing cfg(test) tests-module declaration through EOF is byte-identical, SHAaffca8ac1413aff4968ee2e8ac405305cdd4e28193069ab7f10ea0449cc1ed60. Test placement, predicates, literals and Q1305 oracle remain unchanged.

Worker means /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex. Product citations below refer to its actual frozen crates/rdocx/src/comparison.rs.

## Defects

### D1, Default and Run mixed-Field paragraphs retain the unpartitioned outer-control census

`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:21590`

The regular compare_complex_paragraph publisher still scans every direct physical sdt in its emitted paragraph, compares that total to original.content_controls.len(), and finally replaces all direct sdt elements. It receives no qualified emitted Field intervals. The new partition at :20730 is reached only by the two granular producers. This leaves a real publisher of the same Field-owned-control invariant unrepaired.

The existing frozen MX-plus-Z positive makes the failure concrete. Its result-control is inside the actual complex Field's separate/end boundaries, and outside-control Z is an ordinary paragraph control. Both are physically direct sdt children of the paragraph, but only Z belongs to paragraph.content_controls. The test requires Default and explicit Run alongside Word/Character and expects3/3/5/9 unignored property revisions, not a new refusal. Sources: worker comparison.rs:63628-63655 and approved .claude/plans/F-X387-design.md:395-396.

For Default or explicit Run with both ignore flags false, uses_attributed_run_path returns false at comparison.rs:18326. The ordinary outside control sends compare_paragraph to compare_complex_paragraph at :18134. Its equal-content shortcut excludes this paragraph because it contains a real Field, at :21319. The regular path then emits that Field through compared_run_xml at :21514. That existing Field dispatch returns the complete comparison-produced Field XML, including its already compared result-control, at :26174.

Even if the new inner supported-property publication succeeds, the unchanged census at :21590 therefore sees two physical controls against one actual outer control and returns comparison could not correlate paragraph content controls. If the count check were merely bypassed, its final replace_direct_word_elements at :21615 would still target the Field-owned control as well. The selected outer ranges and leaf custody need the same owner-aware treatment in this actual publisher, not a count adjustment or a granularity reroute.

This is a source-supported contract/coverage defect for an already required positive. No FIXED Default/Run body has executed, and this review does not invent its runtime result. OLD runtime2 reached only the first MX-plus-Z Word cell, so it supplied no Default/Run qualification that could discharge this path. Close this producer's actual emitted-owner/census/splice correspondence under the same invariant and reconcile any affected approved caller list before building. Preserve current sources, old outside-control errors, real Field ownership and the existing expected values.

## Smells

None.

## Nitpicks

None.

## Other focused observations and limits

The two shortcut changes use the existing eight-operand F386 provider and retain attributed/Field dispatch before the control Run branch. The complex shortcut stages child results/diagnostics and leaf records before parent run publication, derives actual run/control spans, validates disjointness and uses the combined splice. Unqualified differences keep the diagnostic/source fallback. No independent provider implementation was substituted.

The two changed granular producers record actual post-publication intervals. The whole-run forward offset pass retains reverse replacement and excludes empty/zero-width placeholders. Both use the nearest current frame containing the real paragraph paths, actual borrowed Field occurrences, roles0/1, story/path and once-computed ordinal checks. SourceSnapshots::paragraph at :12223 uses the same physical run/content Field order. Unproved associations remain false. The new direct-SDT partition checks same-buffer UTF-8 bounds and ordered disjoint intervals, preserves false/overlap refusal and selects only outer spans for replacement and leaf splicing. The unchanged-control early return remains.

These are static observations, not semantic acceptance. Extra ordinal/interval/output vectors and existing splice costs are real allocations/work, with no allowance or performance credit inferred. No obvious separate type mismatch is established by this read. Actual compile, borrow checks, OLD-to-FIXED results, complete ownership/error/source controls, nonempty surrounding textbox leaves, sensitivities, HLD/scoped gates and full microscope remain due. Missing future test debt is not promoted to an additional finding here.

Actual OLD six reached failures and thirty-eight unvisited cells, plus all resolution/Q195 tails, retain their recorded scope. Root owns normal disposition and source remediation. Only this report was written. END.
