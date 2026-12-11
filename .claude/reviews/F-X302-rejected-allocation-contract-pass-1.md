# F-X302 rejected allocation diagnostic contract, pass1

Independent source-only review by Codex scope_successor_design_review. Actual author Codex s96_parallel_readiness. Affected D302-W1 contract addition only, before implementation. No repeat credit for the prior kernel/controller review.

**Verdict: 0 defects, 0 smells, 0 nitpicks.** The proposed additive observation closes the missing diagnostic contract. D302-W1's actual code and controls remain unimplemented/unexecuted at this boundary. Root adoption must precede those edits.

## Authenticated scope

Reviewed the complete33-line PLAN_APPEND.md at /private/tmp/rdocx-s961-f302-rejected-allocation-contract-1, SHA256625b0ac9386804e655e065c23a38f794ca998a53641b63dda1bf7287f69e56e8, and PROPOSAL.json SHA2560efea2919aacfe6ab321ca61dda4d9700300cb1c8c4ea57148b1c288fea1fb8a. Its actual prior review55f804558ded2ada502a0e52aa83c3809133dbdd3091fa68411591dfc3cace99 and current canonical plan ce8823bb11fde4e09e14fd3318764b8dbcf112246684e3722fea0f5bccc939bb authenticate. All19 frozen GREEN packet members and both current Rust owners remain byte-identical. No authoritative plan/code adoption is inferred.

## Contract closure

PLAN_APPEND.md:3-11 defines the three exact cumulative units and their order: completed capacity-rejected successful allocations, actual requests for those events, actual returned capacities for those events. It explicitly excludes failed TryReserveError from completed allocation count and preserves ordinary request<=L, retained capacity<=L, original42 counters,8 metadata slots and retained metadata[1]. The observation is made at the actual successful reserve/capacity-decline site before buffer drop, which supplies the missing real value at `crates/rdocx-oxml/src/placeholder.rs:407`. It is not inferred from the request, reason bit, type size, failed reserve or final retained bytes. No resource ceiling or physical-memory claim is introduced.

PLAN_APPEND.md:13-22 defines an additive debug-only, doc-hidden Rust observer returning `Option<([u64;3],bool)>` for the actual OOXML and Native diagnostic consumers. It belongs in the same public debug observation surface as begin/end, rather than cfg(test)-only Native dependency code. No installed Python or shipping release export is implied. The shared invalid boolean keeps the existing meaning: true means invalid, including unfinished pending work under the existing end rule at `crates/rdocx-oxml/src/placeholder.rs:81`. It is not an inverted valid flag or independent forgiveness path.

Before any successful end and during an active observation, the getter returns None. After end, it returns the completed snapshot until the next successful begin. Successful begin resets all three scalars with the existing window. Refused nested begin does not reset them or expose an active snapshot. Checked event/request/capacity accumulation or conversion overflow invalidates the same observation and cannot earn valid work credit. An empty completed window can legitimately return Some zeros with its actual invalid state. Initial/active None is not fabricated zero evidence. These semantics can be implemented inside the existing fixed ledger without a heap, model/root/history owner or observer I/O.

PLAN_APPEND.md:24-33 gives a distinct real cfg(test) request at the same fresh-Vec reserve call. On actual L+1 success, the returned capacity must exceed L, so the recorded event precedes drop and complete legacy fallback. Count/model/first-error and observer comparisons remain real. Retained capacity and copied direct-projection bytes stay zero for that rejected stream. The transport restores on every exit and a subsequent ordinary window must have no rejected event. If the real reserve or another premise fails, that outcome remains a failed control, not an assumed successful allocation. The existing usizeMAX TryReserveError has a separate failed-reservation meaning and cannot be relabelled as this completed-allocation observation.

## Scope and remaining gates

The three fixed scalars are additional diagnostic state, not a new cache or allowed product allocation. Their real fixed cost and composed/private observation overhead remain accountable in applicable qualification. Native can consume the public debug observer through its actual OOXML dependency, while the OOXML libtest consumes the same ledger directly. This does not create cfg(test) counter visibility in installed bindings.

No source, mode, output, Source/Field/error/ownership rule, budget, test threshold, end tuple, metadata meaning or existing failed receipt is replaced. Actual code placement, overflow/reset/None behavior, real L+1 event, legacy equivalence and restored ordinary controls still need separately reviewed source and successful producer evidence. The earlier kernel report's other bounded findings and all public/final gates remain unchanged. No F295 provider completion, F286 repair, allocator observation, timing or RSS result follows from this contract review.

## End

Only this private report was written. No canonical, source, packet, controller, progress or prior evidence changed. Read-only hash/source inspection supplied evidence. No compiler, formatter, test/controller, product import/parser, prototype, native operation or performance action ran. Return to Root for adoption and a separate author implementation phase.
