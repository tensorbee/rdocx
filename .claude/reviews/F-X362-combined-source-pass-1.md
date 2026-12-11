# F-X362, combined diagnostic Source, pass 1

**Reviewed**: frozen Source3 preparation, the complete2500-line two-file `SOURCE.patch`, eight expression records, adopted scope and expression clarification, readiness6 catalog/RULES, actual source placements, preservation/inverse records and verification-script source. This is a bounded diagnostic Source assessment, not full-feature approval.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

The reviewer authored neither this Source nor its preparation scripts. Only this report was written. No Source, plan, scratch, evidence, status or other review was changed. No script, import, AST execution, compiler, formatter, runtime, target access, process probe, policy or cleanup was performed.

## Defects

### D1, Native tail marker precedes completion of its required production interval

`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart3/AFTER-document.rs:54495`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart3/AFTER-document.rs:54504`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-readiness6/RULES.md:32`

After the existing compose/repeat/finish statements succeed, Source emits `native.publish.tail` and only then `native.produce.after`. The adopted rule requires the flush/source/owner/produce pairs to be complete before `native.publish.tail`. The production interval is therefore still active when this tail event is encountered. The tail marker also no longer immediately precedes the unchanged installation tail call as required at RULES.md:19, because the production closing hook intervenes.

Any enabled execution reaching this successful production seam emits a sequence incompatible with the approved diagnostic protocol. A conforming classifier must retain UNKNOWN rather than accepting the Native publication/install attribution. This is established by source order, not by an executed trace or a claim that the one-case diagnostic will reach it. Close the production interval before entering the Native tail, preserving the existing compose/repeat/finish and installation expressions and their order. Do not weaken the offline precondition to admit the invalid sequence.

### D2, Final publication opens before its sibling replay interval closes

`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart3/AFTER-template.rs:4133`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart3/AFTER-template.rs:4142`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-readiness6/RULES.md:28`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-readiness6/RULES.md:31`

The actual sequence after successful final `replay_program(...)?` is `expanded.publish.before`, followed by `replay.final.after`, followed by the original publication work. The adopted stack protocol requires each pair's after event to match the active top interval. At `replay.final.after`, `expanded.publish` has already been pushed above `replay.final`, so these sibling intervals cross. If replay selected a tail-return path, its pending tail also cannot be correctly closed by its caller while that unrelated publication interval is on top.

Every enabled execution that reaches this successful final replay seam produces an impossible transition under the adopted rules, even if the following publication succeeds. It must be classified UNKNOWN. Close final replay, including its own pending selected-tail record, before opening expanded publication. Preserve the original replay call, outer question-mark and publication statements. This finding does not assert that the unexecuted PAGE case reaches this seam or that product behavior has changed.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source assessment outside the findings

The HANDOVER was read first. Independent byte hashes match the supplied frozen identities: HANDOVER `53bd0540b629ac75ab4a48912e2a4ef815430d988f1324f8ff4ef07f6ef20312`, MANIFEST `e0c5f2ffae6dba22c4bc59c9e35bd3bb9e28f4ef84f2b00ac1197add1251d35d`, combined patch `a4bd5116c6b0515dce775b74dffb53f877092c3e47d42d057d1095d69664da9e`, document `c6aaf4f0647372b85a5a45a20d37a8b477930e4247583ec05b2fa5b432e31ad8` and template `f67209dd217bf6b42bb49c1cac0085d5e2a0e90230f812b3260ae6bd1b9cef6d`. Whole-file comparisons confirm both AFTER files equal their corresponding files in the separate `F362-canonical-work-restart3` export. These bounded checks are not a claim that this reviewer independently reauthenticated all5140 snapshot entries.

All eight Result seams were inspected individually against the retained original statements. They replace only the actual inventory call expression, retain its arguments, once-only evaluation and original outer `?`, and move the same Result out after an enabled borrowed `is_ok` observation. The return type at `AFTER-document.rs:53977` is an owned `Result<Vec<TemplateProgram>>`. `TemplateProgram` at `AFTER-template.rs:40` has owned fields and retained Arcs, not a borrow of the temporary call arguments. The blocks introduce no extra owner whose destructor must precede the returned Result. Calls use existing references, without a new temporary producer or lock guard. The ordinary original/normalized/raw-refresh/expanded assignments, allocation iterator, canonical find/error chain, short-circuit copied-membership condition and conditional copied-stories branch keep their original consumers and temporary-expression boundaries. Optional calls were not hoisted. No additional Result rewrite or old-statement scope wrapper was found. Actual compiler typing and borrow acceptance remain unexecuted.

The new markers use the existing cfg(test) gate before extra observation/allocation. Apart from the eight actual Result booleans and the existing inventory return length, new payloads are null. The two existing observer helper signatures gain only cfg(test) `pub(crate)` visibility. Their one tape and bodies remain the prior mechanism. No new observer registry, context, guard, TLS storage, model/source payload retention, producer, reader, writer, public API, role, allowance, credit or eligibility repair is introduced.

The14 refusal markers remain within the original explicit refusal arms or lazy error constructors, retaining their original predicates and error expressions. The canonical owner-disappearance marker remains in `ok_or_else`, not in the find predicate. The six replay caller pairs include both recursive call sites. Selected-source and consumed-self tail expressions remain unchanged. Inventory scoped preparation closes after its original putback, and take some/none markers occur in the selected original arm. Per-item publication after markers remain after the complete existing if/else, including original invalidation. Final drop completion is marked after the original `drop(evaluation)`, and commit success after the original commit. No additional issue was found in these placements beyond D1 and D2.

The full diff shows no edits to the existing C0/C1 test body or old test bodies. The reviewed `VERIFY-FREEZE.py` source directly inverts the124 new owned spans to the complete intermediate files, then the16 Source2 spans to canonical. Its old-test check locates each authenticated body by length/hash and retains exact occurrence counts. `OLD-TESTS-EXACT.json` reports755 unchanged document bodies, unchanged C0/C1 hash `f6c89ba17d32dd874116fbae70a540eab789dcb3d2f9f0390c4b28fdd7c39a2f`, and the exact75562-byte template suffix containing31 test attributes. The packet records32 new document edits,92 template edits,85 sites and147 literals, with other5138 tracked files and356 compiler inputs unchanged. Those catalog/inverse execution results are attributed author evidence reviewed for method and consistency, not newly rerun scripts or a substitute for Root's full authentication.

## Limits and remaining debt

D1 and D2 block a clean Source assessment. No controller or compiler authority follows from this review. The source is uncompiled, unformatted and unexecuted. No actual new event stream, fixture admission, observer purity, lower-leaf attribution, whole-inventory success, installation, eligibility or diagnostic success is established.

The offline rules continue to require complete authenticated C0/C1 rows, original first Results and held state before later reads, explicit failure-terminal attribution, and UNKNOWN for malformed ordering, observer/persistence faults, unmodeled continuation or ambiguous families. The prior actual Source2 refusal remains failed historical evidence. Six main preparation Ok1 observations do not prove the enclosing inventory returned. Neither finding authorizes relaxed parsing or a guessed lower error leaf.

The whole F362 plan remains draft. Desired first-public Ok0, hardphysical202/SAMEreaderArc/factory0, borrowed Program/Item repair, all18 feature criteria and A1-A12/B1-B4, actual LOCAL/provider, scoped/mutant/microscope/HLD, installed/native/Word/hash49/CI/SemVer/F286 and final sprint obligations remain open. The18 diagnostic families supply no acceptance credit. Review ends here and ownership returns to INT for distinct remediation.
