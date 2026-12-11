# F-X357 Native8 section runtime pass 1

## Scope and actual outcome

Defects: 3, classified separately below. Smells: 0. Nitpicks: 0.

This is a bounded actual-frontier and new section-slot assessment, not a full component microscope. The immutable source18 packet `.claude/scratch/F-X357-section-conditional2-20261128/` authenticates against manifest `23697fa0bc39ca408806bc27e61d909f35c7460b4ba3a7d5a61d326d21cb7aea`. Native8 runtime41 authenticates against manifest `4b8160164858d06e011f2f3ed761e32b1b7960c018582d7489dd91abb65c8ecc`. Every payload in both manifests independently matches its recorded size and hash. Source citations below name these immutable afterimages unless otherwise stated.

All five children started and were directly waited with exact guards. LIB and both catalogues exit zero. BODY1 exits101 at `styles.rs:7550`, header_refs length zero versus expected one. This is before the ordinary writer or publication plan. BODY2 exits zero with its exact conditional selector and one-pass footer. Its marker records two actual items, ten layers, physical parents, opaque exclusion and ordinary fragment parity. No section writer success can be inferred from BODY1.

## Findings

### D1. The generated section control assumes an imported reference the actual reader did not produce

`crates/rdocx-oxml/src/styles.rs:7536` constructs a local relationship namespace on sectPr and expects imported header/footer references at `styles.rs:7550`. Actual BODY1.stderr records the header length failure, so all later section writer and plan assertions are unvisited. This is the fixture-premise finding provisionally identified as Q1216, not an emitter runtime failure.

A producer control may explicitly assert the actual empty parsed reference state and then populate real public HdrFtrRef model values before serializing. It must retain the columns, notes, borders, ordinary parity and geometry predicates and label the authored reference path accurately. That change qualifies a generated producer only. It cannot turn the existing imported reader omission into supported behavior or erase D3.

### D2. Three new emitted section slots disagree with the existing reader family

The new titlePg callback at `crates/rdocx-oxml/src/document.rs:13383` uses Section slot13, textDirection at `document.rs:13411` uses14, and docGrid at `document.rs:13470` uses15. The actual reader assigns textDirection13 at `document.rs:11493`, docGrid14 at `document.rs:11508`, and titlePg15 at `document.rs:11596`. These are semantic slot identities, not serialization positions. The new metadata would correlate different fields across reader and emitter paths even though their XML is valid.

Use the existing reader identities in these three new callbacks, preserving writer order and ordinary XML. Add a generated control with all three actual typed fields and independent expected QName-to-slot assertions. This is the new slot finding provisionally Q1217. BODY1's earlier setup failure does not execute or dynamically expose it.

### D3. The existing PPr-to-section reader drops the required relationship lookup context

The public styles fixture genuinely reaches the existing PPr section consumer. `crates/rdocx-oxml/src/paragraph_properties.rs:1105` constructs local/full owner bindings and forwards them separately at `paragraph_properties.rs:1118`. Its prefix operand is produced by `crates/rdocx-oxml/src/properties.rs:543`, which retains only namespace prefixes whose decoded URI is Word. It does not encode the local relationship binding into that operand.

The section reader at `crates/rdocx-oxml/src/document.rs:11325` derives child prefixes from that list. Header reference parsing at `document.rs:11545` uses attribute_in_namespace with this prefix list, not its separate owner bindings. `document.rs:14238` requires a NUL-encoded prefix/URI entry to recognize the relationship id. The existing beforeimage has the same lookup at `document.rs.before:11542` and the same child prefix calculation at `document.rs.before:11325`. Thus this is an existing reader-context loss on the demonstrated PPr/styles consumer, not a new observation callback changing the parser.

The valid local r binding cannot be dismissed as unsupported simply to make a namespace-only producer control pass. Retain this as the distinct existing reader finding provisionally Q1218. A reader repair needs its own bounded ownership/context contract and discriminating imported-section tests before implementation. This review establishes the demonstrated missing-reference path and actual loss, not admission or failure of every public section reader or every parent namespace arrangement. No new namespace policy, fallback literal prefix guess or widened F357 source grant follows here.

## Limits and disposition

The generated reference fixture correction and three emitted-slot correction can proceed separately from a future reader repair. Preserve all failed input and runtime evidence. The conditional positive is real but limited to its executed assertions. Section producer qualification remains pending, as do other unfinished F357 mechanisms, full165/23, strict/scoped verification, independent full microscope, meaningful mutants and final riders. No source, target, compiler, probe, plan or runtime operation was changed or rerun during this review.
