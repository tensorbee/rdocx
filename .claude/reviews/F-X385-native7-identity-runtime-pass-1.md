# F-X385 Native7 identity runtime pass 1

## Actual evidence and disposition

Defects: 2, consisting of unresolved Q1220 and the distinct source-test gap below. Smells: 0. Nitpicks: 0. No new finding ID is allocated here.

Source7 manifest `4798c57df08f73268ebb762af5650b61ed28f190b14ccc0e8a2b4f0818584764` and all ten members authenticate. Runtime manifest `67d6c604d817cd1cd9ebab17878a061ac08b3f7724c2907013856fc68a7c22ae` and all 84 members independently authenticate. Source references below identify immutable source7 comparison.rs.fixed, not a subsequent live author epoch.

All nine actual children started and were directly waited. LIB96620 and four catalogues97723/97882/97911/97935 exit zero. New-unit BODY97963 and R3 BODY98009 exit101. R4 BODY313 and F298 BODY1479 exit zero. The actual source/configuration and compiler artifact records remain preserved. No failing body is credited as GREEN or a meaningful mutant kill.

## D1. Q1220 remains unresolved after the real cache correction

The production gate at `crates/rdocx/src/comparison.rs:16576` now uses the actual existing physical-cache accessor. The unit explicitly verifies both real normally parsed PAGE fields before the helper at `comparison.rs:39531`. Actual CURRENT-BODY1.stderr line101 records complex PAGE, rich cache None, one physical plain cached run, cache1, both sides true. This qualifies the corrected cache premise and supersedes no earlier failed epoch.

Nevertheless `comparison.rs:39660` still receives None for the first identity case with ignore_formatting false. The first case's ledger and all following case/mode coverage remain unvisited. R3 still fails the accepted-repeat revision-empty predicate at `comparison.rs:38830`. No exact remaining first-decline stage is printed, so neither root-attribute carriers, graph membership, frame scope nor final model equality can honestly be named as the exclusive runtime cause.

The unchanged static model gates at `comparison.rs:16503` and `comparison.rs:16535` prohibit all run raw carriers. The frame context builder at `comparison.rs:16599` invokes that model gate before it creates a record. The no-op itself first needs that record at `comparison.rs:16989`. Later source/root/run qualification and XML ranges remain independent fallible optional gates. A final None does not tell which of these ran or failed. No further blind qualifier change or whole-body replay is justified by the existing output alone.

The smallest next observation is one existing first identity unit case, with passive diagnostic stage labels on the real optional exits, not another production behavior change. Capture the context builder's first model/source/graph decline and the no-op's first option/context/side/frame/root/run/range/physical-equality/model-equality decline. For a model failure record the actual ordinary paragraph counts, outer/inner run carrier counts and existing root-attribute classification. For a context failure record actual current-frame membership, graph row uniqueness/type/internal status, Some media/type status and equality booleans. For scope/range failure record only actual compared operands and checked offsets needed to distinguish the failed predicate. Existing cache assertions need no additional getter or Field construction.

Use the existing actual operand evaluations once, with test-only/presence-gated reporting and original None/error behavior intact. Do not add normalization, prepare, another Source reader, parser receipts, fake positive graph records or blanket root-carrier permission. A concrete correction follows the captured first cause and retains every later proof obligation. This review does not execute or authorize that diagnostic.

## D2. Five named physical negative controls only duplicate stale-source mismatch

At `crates/rdocx/src/comparison.rs:39621` through `comparison.rs:39627`, duplicate-docPr, duplicate-docPr-value, foreign-docPr, unqualified-id and malformed-source all execute the same frame.paragraphs mutation: append a space. It is the same predicate as the explicit stale-source control at `comparison.rs:39593`. No extra docPr, duplicate or namespaced id attribute, foreign expanded element or malformed XML is created.

Consequently those labels do not exercise their promised physical/name/attribute/grammar discriminators, even if their future assertions return None. Their current execution is also unvisited after D1. This is a source-level test-contract gap, not evidence that the production guard currently accepts malformed input. Construct the actual distinct physical contradiction for each axis and bind it to the relevant captured source/model setup. Keep any deliberately contradictory private frame labelled private, without claiming public admission. Ensure an earlier stale-source mismatch cannot decide these five checks in place of the intended grammar or identity guard. Preserve genuine stale-source coverage as its own case. This is the separately reserved Q1221 invariant if Root adopts it.

## Limits

The physical-cache premise is now actual, while the new positive domain and its later negative matrix remain unqualified. R4 and F298 preserve only their executed current assertions. Both-format public R3 repeat success, full implementation microscope, strict/scoped verification, installed Python, meaningful mutants and final riders remain pending. No source, plan, scratch, target, compiler, native execution or probe was changed or run during this review.
