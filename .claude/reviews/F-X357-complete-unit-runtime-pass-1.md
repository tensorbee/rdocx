# F-X357 complete-unit runtime pass 1

## Verdict and actual scope

Defects: 2, the provisionally reserved Q1232 test-slot finding and Q1233 vector-frame finding. Smells: 0. Nitpicks: 0. This is a bounded complete-unit/retained-producer assessment, not a full feature microscope or B1/full165 approval.

Read source14 complete-unit1 and mechanical source9 complete-unit2 handovers before their members. Manifests `2fdee19fe8da777c26aa9d02aff7fcd28ab3a0b6d91a9df74fe7034466cc8a78`, `b9a41bdb7561037a3c5c6b9d08099a15cb969be2b715dbb8988da5714893a011` and Native11 runtime80 `8581a2b6d1856a04c397a661ee225ad3c5ef5363b35083e0d4ed7ce8bad512ba` independently authenticate with every member size/hash. Source citations below name immutable complete-unit2 styles.rs.after, not subsequent live author code.

All eleven children started, were directly waited and have exact recorded guards: LIB86980, CAT87252/87259/87262/87269/87282, BODY87287/87290/87295/87298/87301. LIB/catalogues and bodies1/2/5 exit zero. Bodies3/4 exit101. Earlier mechanical compile failures remain separate, with no semantic credit.

## D1. Retained-default controls use the bold-CS slot for italic

At `crates/rdocx-oxml/src/styles.rs:8927`, the partial case expects slots1/3 for fonts plus italic. The foreign/property rows at `styles.rs:8936` and `styles.rs:8941` likewise expect3. Actual `crates/rdocx-oxml/src/run_properties.rs:42` defines italic slot4, while slot3 is bold-CS at line41. The fixture really parses italic true and bold absent, asserted before the slot comparison. BODY3 fails at `styles.rs:8981` with actual1/4 versus expected1/3.

Correct only independently expected italic slot literals to4, retaining fonts1, absence of earlier bold and all last-wrapper/property/foreign/opaque/copy/range assertions. This is a test-oracle error, not proof that actual italic membership is wrong. The first partial case blocks later cases and their final ledger.

## D2. Conditional reader frames use scalar replacement identity for vector items

`StylesLayerObservation::begin_property` at `crates/rdocx-oxml/src/styles.rs:1465` always supplies item None. `assigned` at `styles.rs:987` finds a row by family, slot, parent and item. Occurrence is not part of its identity. A new matching assignment retires the old generation's descendants at `styles.rs:994` before replacing the same row.

The newly observed conditional reader at `styles.rs:3130` passes conditional_table_styles.len only as occurrence for StyleProperty slot25. It therefore gives every sibling the same scalar row identity. In the actual fixture at `styles.rs:8863`, the first known firstRow region is followed by an unknown region. The latter replaces the first region frame and retires its five known property-family descendants during the mandatory whole-unit reader. Distinct vector items are not scalar LAST assignments.

The complete-unit path at `styles.rs:545` invokes that actual reader and `styles_reader_owns_roots` at `styles.rs:552`. It needs the initial producer's known-region ranges to remain represented by current reader rows. The overwritten row cannot provide those original ranges. BODY4 reaches `styles.rs:8911` with unit.qualified false after ordinary byte parity, one known region, all five family children, actual parent/containment and copied-source assertions have passed. No exact internal refusal marker is printed, but the source-supported destructive vector identity and its failed required positive are concrete.

Carry the actual conditional vector item index into both frame assignment and lookup/parent-generation identity. Preserve scalar None identity for genuine replacing wrappers/properties. Keep current reader/decoder order and unknown-region parsing, and preserve the producer-membership upper bound so an unknown region never becomes eligible merely because the reader sees its children. Do not fix this by skipping mandatory readers, suppressing false qualification or dropping the unknown peer.

Add known/unknown order inverses and multiple known vector-item cases, checking distinct actual frames, five-family parents, preserved raw bytes and successful unchanged complete-unit ownership. Same-region vector occurrences must follow the real collection semantics, rather than being silently collapsed by the observation mechanism.

## Actual passing coverage and limits

BODY1 passes actual same-view1/distinct-view2 reader controls, same-context reuse, changed/foreign refusal and wrong-view error. BODY2 passes the corresponding default-view/clear/foreign-root controls. BODY5 passes the unchanged generated-conditional two-item/ten-layer parent/opaque/parity control. Their exact selected tests and one-pass footers are present. These are real finite positives, not all root contexts, all165 fields, all23 families or all error/drop schedules.

B1 remains disabled. The two failed retained controls, pending source branches/unit closure, Q1223/Q1228 implementation, meaningful mutants, strict/scoped/full microscope, HLD completion and final integrated riders remain due. No source, plan, tracker, target, compiler, runtime or process operation occurred during review. Only this report was written.
