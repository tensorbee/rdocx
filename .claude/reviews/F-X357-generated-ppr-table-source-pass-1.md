# F-X357 generated PPr and table source pass 1

## Scope and verdict

Independent first review of the new generated PPr and table component against the governing M1 contract and Q1199. Defects: 0. Smells: 0. Nitpicks: 0. This is a bounded component assessment, not full feature acceptance.

The reviewed images are the four `.after` files in worker357 `.claude/scratch/F-X357-generated-ppr-table2-20261128/`. Manifest `486e51076407a26fabb68e3aeb68312df413e997cad40a07b9405c65489d8c08` and all 22 members independently authenticate. The styles, paragraph_properties, borders and table image hashes are respectively `a20031c0`, `8a5778c1`, `42e00ab0` and `532bf8bb`. References below name these immutable images, not subsequent live author source. Complete before/after and forward/inverse artifacts were inspected.

## Changed source assessment

- `crates/rdocx-oxml/src/paragraph_properties.rs:1870` preserves the ordinary None path and original early empty decision. The observed positioned branch uses the existing generated buffer with its actual local position, then transports only its actual copied subtree or rewritten leaf ranges through the existing replay mechanism at `paragraph_properties.rs:3304`. No posthoc semantic reader or Source entitlement is introduced. The existing emission branch remains separate.
- Canonical PPr callbacks follow successful actual producer bytes, including numPr at `paragraph_properties.rs:2105`, generated ilvl/numId at `paragraph_properties.rs:2193`, and nested pBdr, tabs and paragraph-mark RPr. Raw number carriers and revision payload do not acquire child membership merely from a QName. Existing generation-scoped replay checks at `styles.rs:785`, `styles.rs:834` and `styles.rs:882` require the actual owner and completed transport, retaining pending metadata on an incomplete mapping.
- The changed successful-empty handling at `styles.rs:1084` retires the owner's selected descendants and output ranges, then restores the previous parent/displacement. It does not add an old-operation error. Normal None writes perform the original operations without observation allocation.
- Table, row and cell callbacks surround the existing schema-ordered writes at `table.rs:1486`, `table.rs:2387` and `table.rs:3075`. Extras and revision writes remain outside individual modeled-field frames. Existing omission conditions, including gridSpan greater than one and height-dependent hRule, remain intact. Nested border and margin writers preserve actual parent frames, with the explicit left/bottom slot permutation at `table.rs:446` and `borders.rs:753`. Equal physical composite roots retain the existing alias treatment rather than inventing extra publication geometry.
- Generated defaults forward the actual PPr writer at `styles.rs:3007`. Tests at `styles.rs:6837` and `styles.rs:6917` independently assert literal ordinary-fragment equality, physical nested containment, concrete family/slot identity and opaque payload nonmembership. These assert the selected component, not the complete inventory.

## Actual evidence and limits

Native6 runtime manifest `e52d84580b28259e5ea501873de3c1ab80ee6a527baa945e550dddbe6533befe` and all 54 members independently authenticate. Its seven children are started, directly waited and exit zero: LIB3172, CAT3352/3364/3367 and BODY3372/3375/3378. All receipts record exact guards. The compiler-selected artifact is fresh false, SHA `7ec2d7ca311f19b79364c0ea13f2a572dfb3a37f5c957cc272448b218fc4a0be`. Each raw body contains its exact selected test and a one-pass, zero-failure completion footer.

The three actual positives establish the generated default wrappers and two properties, five selected nested PPr roots, and three table layers with five nested border/margin leaves. Their actual assertions preserve ordinary fragment bytes and keep the opaque KEEP payload present and outside nested modeled leaves. They do not dynamically exercise every newly instrumented field or every error path. The Cargo JSON retains WIP warnings, so this is not a strict-lint pass.

Retained merge and prefix transport, numbering writer work, main-style and conditional/section closure, complete-unit qualification, B1, the full 165/23 inventory, meaningful mutants, HLD completion, scoped/full verification and final integrated riders remain pending as recorded in the handover. Explicitly unfinished work is not represented as implemented or approved by this report. No compiler, native test, target access or source change was performed during review.
