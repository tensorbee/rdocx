# F-X358 Source24 interim snapshot meter applied pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

This is an independent static review of the implemented property snapshot subset in INTERFACE-CHECKPOINT5. It is not a full Source24 working review, final source approval, test result or acceptance decision. The reviewer authored earlier readiness material, not this implementation. No compiler, Cargo, runtime, target or in-flight typecheck result was consulted.

## Basis and boundary

The immutable packet is `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT5`. Its HANDOVER is 4520 bytes with SHA-256 prefix `d44afccd`. Its 25-member array manifest is 3825 bytes, SHA-256 `f63c4f76dc220a652df912393eacc43fe7c52a6e590e1f7080b8fe0643c73e07`. Every member's complete hash and declared size authenticated. Review uses those SOURCE images and sealed canonical, not later live writer files. Text is the checkpoint's 3141919-byte `a1370c62` epoch and progress is the 100963-byte `91fec8cc` epoch.

The operative contract is the sealed canonical revision4.5 adoption at canonical.md:9753-9772 and revision4.6 immediately following it. Review covers the 25 owned composite routes, completed leaf payload/capacity accounting, Field temporary storage, ordinary None/debug event behavior, the selected run-property snapshot and real work merges, and the fourteen listed existing-module test bodies. The unfinished producer graph, physical/logical Field pairing, source/alias handback and proposed crop/assembly revision4.7 are outside this interim verdict. Their disclosed absence is not an unclaimed completion finding.

All source citations below are to `INTERFACE-CHECKPOINT5/SOURCE/` followed by the stated repository-relative path. They identify this immutable reviewed epoch.

## Findings

### Defects

0.

### Smells

0.

### Nitpicks

0.

## Static assessment

- The selected final reader clones only its actually selected completed `properties` after the original reader work, records a snapshot, then attempts the actual returned-row reserve. Work remains in the local accumulator even if that reserve fails. The old Result is retained and the local work merges outside the closure, including an old parser failure. See `crates/rdocx-oxml/src/text.rs:17399`, `crates/rdocx-oxml/src/text.rs:17426` and the selected property reader at `crates/rdocx-oxml/src/text.rs:16795`. This adds no extra snapshot to the old None reader.
- The work units distinguish copied typed/string payload, actual completed destination capacities, real dropped Field scratch, handle copies and visits. Checked additions and multiplications retain sticky invalid and preserve reached prefixes. The merge includes every new private unit. See `crates/rdocx-oxml/src/text.rs:6355`, `crates/rdocx-oxml/src/text.rs:6379` and `crates/rdocx-oxml/src/text.rs:6385`. Parent read-map append merges child work after moving its rows, including children with no retained successful row, at `crates/rdocx-oxml/src/text.rs:22422` and `crates/rdocx-oxml/src/text.rs:22476`.
- Field cloning preserves the existing iterative Enter/Finish construction. Actual pending growth, per-node discovered-child storage, reached frozen-child storage, completed growth and split-off storage are measured while alive. Completed children move into their parent and stop node-local recursive accounting. See `crates/rdocx-oxml/src/text.rs:2445`, `crates/rdocx-oxml/src/text.rs:2474`, `crates/rdocx-oxml/src/text.rs:2493`, `crates/rdocx-oxml/src/text.rs:2599` and `crates/rdocx-oxml/src/text.rs:75420`. This does not replace dropped scratch with a final-result capacity estimate.
- The direct cached CT_R construction keeps its existing event behavior. It propagates snapshot work into copied properties and non-Field content, consumes already cloned Field slots, then counts only its own destination buffers. It does not call CT_R::clone merely to meter that construction. See `crates/rdocx-oxml/src/text.rs:2688` and `crates/rdocx-oxml/src/text.rs:75462`. Ordinary Field Clone and receipt-producing preparation retain None at `crates/rdocx-oxml/src/text.rs:2435` and `crates/rdocx-oxml/src/text.rs:2545`.
- The owner-local property route preserves all existing CT_RPr fields and its debug event order. It counts actual String/Vec/Box storage, including unknown string enums and raw revision XML, without separately charging inline CT_RPr storage already owned by a parent buffer. See `crates/rdocx-oxml/src/run_properties.rs:5218`, `crates/rdocx-oxml/src/run_properties.rs:5325` and `crates/rdocx-oxml/src/run_properties.rs:5408`. CT_P/CT_R ordinary debug Clone selects None at `crates/rdocx-oxml/src/text.rs:25360` and `crates/rdocx-oxml/src/text.rs:15986`.
- The remaining owned construction closure carries the meter through real revision/prior-property, paragraph/table/cell, control/retained-inline-original, drawing/shape/body and section branches. Leaf-only copies are measured from the completed actual destination. Reviewed seats include `crates/rdocx-oxml/src/revision.rs:5001`, `crates/rdocx-oxml/src/revision.rs:5040`, `crates/rdocx-oxml/src/paragraph_properties.rs:6183`, `crates/rdocx-oxml/src/table.rs:7359`, `crates/rdocx-oxml/src/table.rs:7382`, `crates/rdocx-oxml/src/table.rs:7405`, `crates/rdocx-oxml/src/table.rs:7475`, `crates/rdocx-oxml/src/table.rs:7495`, `crates/rdocx-oxml/src/table.rs:7546`, `crates/rdocx-oxml/src/content_control.rs:5308`, `crates/rdocx-oxml/src/content_control.rs:5360`, `crates/rdocx-oxml/src/content_control.rs:5373`, `crates/rdocx-oxml/src/drawing.rs:3823`, `crates/rdocx-oxml/src/drawing.rs:3883`, `crates/rdocx-oxml/src/drawing.rs:3897` and `crates/rdocx-oxml/src/document.rs:42440`.
- Arc/Weak cuts preserve actual source and receipt identity without walking shared backing. Ruby's state and optional source-fact handles are counted at `crates/rdocx-oxml/src/ruby.rs:2308`. Body content retains its Arc domain at `crates/rdocx-oxml/src/document.rs:42419`. Field source/span/receipt and ordered result handles are counted once per actual copied handle at `crates/rdocx-oxml/src/text.rs:75450` and `crates/rdocx-oxml/src/text.rs:75617`. No Source or allowance is manufactured by these counters.
- Private retained control slots/binding/inline originals, math Preservation and section reference anchors are included rather than reduced to visible model fields. See `crates/rdocx-oxml/src/content_control.rs:5399`, `crates/rdocx-oxml/src/content_control.rs:5480`, `crates/rdocx-oxml/src/math.rs:4872` and `crates/rdocx-oxml/src/document.rs:42639`.

## Test source and limits

All fourteen TEST-DECLARATIONS entries identify actual existing-module test bodies. Their source assertions cover selected read geometry/old None, old-error work prefixes, typed Ruby occurrence rows, real Arc cuts, exact copy/splice geometry, populated leaf/Box payload and destination-capacity equations, real nested revision/Field scratch, ordinary debug-event parity, real operation-minted Weak receipt identity, overflow and all selected work merges. See `crates/rdocx-oxml/src/text.rs:74903`, `crates/rdocx-oxml/src/text.rs:74964`, `crates/rdocx-oxml/src/text.rs:74985`, `crates/rdocx-oxml/src/text.rs:75020`, `crates/rdocx-oxml/src/text.rs:75049`, `crates/rdocx-oxml/src/text.rs:75122`, `crates/rdocx-oxml/src/text.rs:75173`, `crates/rdocx-oxml/src/text.rs:75224`, `crates/rdocx-oxml/src/text.rs:75255`, `crates/rdocx-oxml/src/revision.rs:4966`, `crates/rdocx-oxml/src/content_control.rs:5263`, `crates/rdocx-oxml/src/math.rs:4757`, `crates/rdocx-oxml/src/document.rs:42360` and `crates/rdocx-oxml/src/document.rs:42393`.

The rich leaf's fixed 40-byte string/raw term is source-derived. Typed storage uses actual size_of terms, and capacity expectations use actual cloned destinations rather than source spare capacity. Private control/math/section contrasts remove only the named owned clone payload and preserve the other asserted model data. The nested revision/Field fixture explicitly identifies an owned-model clone case rather than claiming its edited payload came from the raw revision parser. The debug-event contrast is debug-only. No deterministic reserve-one allocator failure was run or claimed.

Every listed test is UNRUN in this review. This verdict supplies no compile success, current whole-body PASS, complete Source24 source correctness, provider readiness, resource acceptance or final sprint gate credit. Further coherent-source applied review and Root-owned qualification remain required.
