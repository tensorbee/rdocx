# F-X387 Source30 actual failure causal pass 1

Genuine independent read-only assessment. This reviewer authored no F387 product. Findings: 1 defect, 0 smells, 0 nitpicks. The finding is an inherited parser handoff gap exposed by current execution, not a regression in the Q1700 accounting remedy. No source, fixture, plan, scratch, target, compiler or runtime change was made.

## Authenticated source and actual execution

Authenticated all19 Source30 members under manifestd65a5a89db44db2ee72eb7c60979300e8dd546210c6d98940a795dce5562a918. Current worker comparison4d4e3ce1463631a359a8f7c6b252949b28c7c649bdc2757753530d2140348f8c and progress634c395f8ea218debf593a3f5b07dcd4fd79b83d63b4e742a68caaa54c082189 remain exact. Canonical d194 and clean affected applied pass2, SHA-2562893e091985e719c42cad42f984f8062fe65bc4cb7a81eb88aaa73cd45ecf59c, retain their source scope. Source citations below bind the frozen F387 worker's `crates/rdocx/src/comparison.rs`.

Authenticated all332 members of `.claude/scratch/F-X387-Source30-native-preparation1-20261130/EXECUTION-MANIFEST.json`, SHA-256618569ebc197741d96bf92b87e7b9b1bf70a3e2eacea8468e3602fcfe2c08992. EXECUTION-HANDOVER isb418fb6fd319677357efe9ac8c612efa7eace428117ef6a8a7a7f1adad3d6c13. Final readback is2cfc52594d79eae0ceb2f2054b4ddb26644b743846868020c71178fa7cedf15a.

Actual RUN84191/tool73678 was waited to outer exit1 after93.018247875 seconds. Independently read34 child END records:29 exit0,5 ordinary101, all guarded and ended. Versions, CHECK, fresh upper LIB and all15 exact positive catalogues passed. The actual copied executable is237790712 bytes,7a46a75fec2ea3676bd070c5335c3d92fc3201c9cf9f3e62d70cabd943a1ae21, with Cargo fresh=false and the authenticated test profile/seven features. The lane was released. No command was rerun in this review.

## Actual qualification boundary

| Body | Observed frontier and exact source citation | What it does not qualify |
|---|---|---|
| 07, original Mixed | Other correlation error at the compare unwrap, comparison.rs43950 | Current iteration, nested option, role, checkpoint, representation/cell counts and that iteration's diagnostic/Accept/Reject/save/reopen tail are unknown or unvisited. No current Mixed Q1577 rows exist. Source28's earlier numbers cannot fill these blanks. |
| 12, real owner/single cell | Missing matching child logical owner at comparison.rs43085, after root site count1 | Later distinct-view, representation/cell and custody assertions are unvisited. The entire preceding Q1700 direct-constructor/copy-prefix/overflow block did complete, so that reached discriminator is qualified while the function remains FAIL. |
| 13, damaged proofs | origin.parser.as_mut().unwrap is None at comparison.rs43223 | The proposed arena mutation was not reached. This is not an arena-mismatch rejection. The current partner's later guard assertions and later partners are unqualified. |
| 14, local domains | found0 versus required1 at comparison.rs43333 | The selected geometry/depth is unprinted. No preceding-sibling, enclosing-container or depth-specific success is inferred from source order. |
| 15, actual policy endpoints | Healthy reconciliation returned the correlation error at comparison.rs43408 | Wrong-role, foreign-real-cell and conflicting-replacement partner loops are unvisited. Source presence supplies no runtime credit. |

The other ten prior functions completed their unchanged assertions. Those fresh bounded passes and the reached Q1700 block are real evidence. They do not turn this15-function batch into GREEN or qualify the unvisited lifecycle/resource controls.

## Defect

### D1. Cached descendant capture receives the enclosing parser instead of the actual selected Field parser

`SourceSnapshots::paragraph` computes the selected Field's physical/parser coordinates at `comparison.rs:20643` through line20675. Those coordinates describe the actual Field start/end, path, arena and source relationship. The same existing `field_parser` is used for that Field's metadata origin at `comparison.rs:20707`.

However, the occurrence handoff at `comparison.rs:20676` supplies the enclosing paragraph's `parser` at line20684. `capture_field_occurrence` then forwards that operand unchanged into `capture_result_descendants` at `comparison.rs:19440`.

The descendant consumer requires Field-relative coordinates. It obtains interval from `outer.source`, which is the selected Field source, then adds that interval to parser.owner.start at `comparison.rs:19852`. For a complex Field it removes the selected Field's final path component at `comparison.rs:19858` before adding the actual result ordinal. These operations are appropriate only when the supplied parser describes that Field, not its enclosing paragraph.

For the genuine direct complex paragraph fixtures, this mismatch deterministically loses the descendant parser. The body capture creates the paragraph owner with an empty path. Paragraph arena initialization retains/clears that path at `comparison.rs:20455` through line20460. Thus the enclosing operand passed at20684 has no Field component to pop, and the complex path.pop()? at19858 makes result_parser None. Even when a different enclosing path is nonempty, adding Field-relative result offsets to an enclosing owner is not the selected Field-coordinate handoff.

The missing parser is then preserved by the real existing chain. `frame.paragraph` receives result_parser.as_ref at `comparison.rs:19957`. Its child metadata origin copies its actual optional parser at `comparison.rs:19184`, rather than inventing one. Prepared-to-original binding copies the genuine occurrence and association at `comparison.rs:20018` and the complete metadata Arc at `comparison.rs:20167`. It does not reconstruct a missing parser. This explains why a real captured child record can exist while origin.parser is None.

The new logical-owner qualifier correctly requires that parser at `comparison.rs:14993`. The physical-proof helper also correctly requires it at `comparison.rs:12958`. Therefore the missing Field-relative handoff is a real producer closure defect for the selected cached-control support. The strict consumer refusal is not itself the defect and must not be weakened. The required actual constructor/parser/occurrence custody is explicit in `.claude/plans/F-X387-design.md:4459` and its independently validated per-Field view rule at line4514.

BODY13's actual None corroborates the failed prerequisite in this real fixture. BODY12's missing logical owner is consistent with that required gate. This source trace does not establish that D1 is the sole cause of every failed body, or the earliest dynamic cause of the original Mixed failure. No new parser, record, Source or witness is inferred from these failures.

## Caller closure and minimum repair requirements

There are two production capture_field_occurrence callers. The paragraph caller has an already computed selected field_parser distinct from its enclosing parser. The direct-control caller at `comparison.rs:21440` similarly passes payload_parser, while its separate Field metadata-origin call uses child_parser at `comparison.rs:21459`. That producer must be included in the exact operand/coordinate review, without assuming the current failed bodies exercised it. The one capture_result_descendants invocation and its prepared-child bind must remain part of the closure.

A bounded repair must transfer genuine selected Field-relative owner/path/arena coordinates from their existing physical selection into descendant capture, then preserve them through the existing result parser and owned metadata handoff. It must prove the actual full source interval and result ordinal, including complex sibling-run geometry and simple Field geometry, and account namespace/synthetic wrapper offsets exactly once. An arbitrary nonempty path, copied ancestor descriptor, second parser/getter, equal bytes or fallback default cannot supply those facts.

Retain actual original/edited roles, story, owner/slot, ancestry, part map/hash, retained physical Arc, constructor completeness and the independent canonical-cell/domain proof. Missing/unproved input must keep its strict fallback/refusal. Check both producers, recursion and old Result/work order before any source application. This causal review does not approve an unseen mechanism or a particular patch.

Preserve original Mixed and all four new fixtures/oracles. In particular, BODY13's failed mutation setup must not be made into arena-negative coverage by adding a synthetic parser. Establish the genuine positive prerequisite through the product handoff, then rerun the unchanged negative. The new positive, local-domain and healthy-policy tests likewise require actual qualification before later controls count. No section, marker, child, expected diagnostic or accepted grammar change is justified by this evidence.

Smells: 0. Nitpicks: 0. No separate test-oracle defect is asserted for these unqualified premises, and Q1700 remains qualified at its reached direct prefix. D1 is open. Inherited temporary cleanup, HLD, full working review, strict/FMT, scoped/LOCAL, source-resource and final union gates remain pending. END, return control without remediation.
