# F-X357, full-field hook and contract aspect, pass 1

**Reviewed**: Immutable fullfield-audit-freeze-20261128, manifest ad13d9b4df453454ec1ff20939730c1cf857a3fe90f6353ba26dbc3140b4d8b4, all12 members authenticated. Ten product snapshots contain250361 lines, plus the sole approved plan and handover. This is a targeted contract/callback audit of those snapshots, not a claim to have reviewed every line or a whole-feature completion verdict.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

The reviewer did not implement F357. Earlier F391 authorship is unrelated. Citations below use original product paths and the immutable snapshot line coordinates. No product, plan, progress, target, compiler or UI action occurred.

## Defects

### D1, Q1260 proposed, tint/shade-only successful color assignments do not update ownership

`crates/rdocx-oxml/src/run_properties.rs:1390`
`crates/rdocx-oxml/src/run_properties.rs:1399`
`crates/rdocx-oxml/src/run_properties.rs:1758`

The actual Empty color reader sets color_theme_tint and color_theme_shade on successful hexadecimal decoding, but neither branch sets styles_assigned. That flag starts false for each event at1239. The final assignment callback at1758 is entirely conditional on it. Unlike val and themeColor, a valid occurrence containing only tint or shade therefore changes a promised projected typed field without reporting its successful physical assignment.

A concrete qualified case is an rPr with an earlier color val112233 followed by a later color carrying only themeTint80, with real Word element/attribute namespace bindings. The old parser retains the earlier val and adds the later tint. The governing LAST-successful-group rule requires the later physical color root as winner, even though group values have multiple contributors. The observation instead retains the earlier callback and receives no later assignment. A later shade-only event has the same defect. This concerns valid typed assignments, not ownership inferred merely from retained raw attributes.

These fields are real producer inputs. has_color at3093 explicitly includes tint/shade, and the actual writer emits their attributes at2428/2438 and completes the color owner at2461. Thus a tint-only root is not automatically excluded as canonically suppressed. The required source reader in styles.rs3333 consumes the actual selected rPr, and unchanged-copy transport begins at3423. A later complete-unit reader uses the same callback behavior. It cannot supply the missing real assignment or justify the wrong earlier occurrence. The definite source defect is missing LAST assignment evidence. Depending on later correspondence, it can leave the wrong initial winner or cause an otherwise promised valid owner to decline. No executed published omission or corruption is claimed.

The approved plan at1429 and1450 requires complete field disposition and LAST successful assignment rather than last QName or same-occurrence-only proof. styles.rs1422 implements that replacement policy only when the real reader calls assigned. The shared reader also serves defaults, known conditional rPr and nested PPr/rPr through existing observed forwarding, so correction should cover those consumers without changing their parser values, old errors or ordinary None behavior.

Recommended bounded correction: report the actual successful tint/shade assignment through the existing flag/callback, preserving decode and raw-carrier behavior. Qualify real partial color contributors with independent expected LAST physical ranges, both tint and shade, valid no-assignment/foreign partners, ordinary bytes and affected source-copy/unit consumers. Do not fabricate rows from names or enable B1 to bypass the missing proof.

## Coverage and observations without additional findings

- Reconciled the complete165 field inventory against the five concrete borrowed projections at styles.rs2349,2416,2474,2506,2531. The excluded fields match the documented raw/revision/position/carrier dispositions. This static roster reconciliation is not runtime165 coverage.
- Reconciled the23 nested typed inventories with concrete comparators at styles.rs2554 through2964, including borders, margins, tabs, numbering parents, section attributes, columns and header/footer/note-reference vectors. Typed attribute groups remain single root owners, while actual vectors retain item identities.
- Traced actual assignment/emitter seams in RPr, PPr and table/row/cell readers, including Start versus Empty admission, successful assignment flags, composite begin/finish, canonical suppression and preserved-source copies. PPr's observed nested readers begin at paragraph_properties.rs1105. Row assignment is gated after its actual reader at table.rs2390. Cell's supported Start/Empty path shares parse_property_element and observed completion at table.rs3063. No additional supported defect was established in these inspected routes.
- Checked current-parent/generation replacement and descendant retirement at styles.rs1422, exact emitted completion/clear handling at2021, and nested frame restoration at2081. Checked physical-depth exclusion on permissive column parsing at lower document.rs12713. Read source-root/positioned transport and actual retained/generated conditional/default entry paths, including ordinary observerNone entrypoints. No new non-source authority or new reader admission is inferred.
- Checked complete-unit source ownership, actual one/two-view readers, typed comparisons and model drops at styles.rs606,686,754. The Native publishing path retains actual conservative read/proof/classifier before pending planning consumption at Native document.rs34280 through34320. This audit does not independently requalify allocation refusal, every error schedule or all Native consumers.
- Consumed ended Q1253 implementation-pass2 and Native24 runtime supplement. Their clean cached-table component6/8/6/14 observations, explicit extra-reader costs and ordinary/error boundaries remain bounded historical evidence. They do not prove the remaining165/23 obligations and were not rerun or relabeled here.

## Smells

0.

## Nitpicks

0.

## Limits and exclusions

B1 is explicitly still disabled at styles.rs345. This report does not call that honest pending state a defect or claim actual namespace deletion. Remaining full-field tests, meaningful mutants, complete Native/installed consumers, Source/resource qualification, scoped gates and final integrated Word/SDK/hash/CI obligations remain pending as recorded in the sole plan. No compiler or new runtime was executed. No universal callback completeness or whole-feature clean result follows from this aspect audit. The defect above is supported by the actual reader assignment and shared callback path, independently of those pending tests.

END. Report-only lease released.
