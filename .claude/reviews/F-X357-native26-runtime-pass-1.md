# F-X357, Native26 full-field OLD runtime, pass 1

**Verdict**: 4 defect invariants observed or established, 0 smells, 0 nitpicks. These comprise existing Q1260, shared product finding Q1264 and two test-oracle findings Q1265/Q1266. No repair or whole-feature success is claimed.

**Evidence**: Authenticated all119 payloads of worker357 .claude/scratch/F-X357-full-field-native26-results-20261128, manifest98b3da032729df949f95cc38dc45ea9b4f00de66a749e35c349c1949867e225e. Authenticated all10 Source tests members660cee55072573fb67ada3487d0706070343f50287477eb15ed898198251a6b5. styles.rs.after f165d191 is the test source. Other production citations use the earlier immutable Root fullfield-audit freeze ad13d9b4, whose Native24 product is unchanged. No evolving worktree is used as the causal source authority.

All17 actual child records exactly join their saved started/waited receipts. LIB and eight catalogues exit0. BODY1/2/6/8 exit101, BODY3/4/5/7 exit0. Fatal and final error are null, with no unvisited child. The actual compiler-selected rdocx-oxml libtest artifact is fresh=false, SHA b9a9f4ebc3459bc6e0776d590e64f98791389f3c9df262e60f5dea6a4ff36dc2,57999736 bytes. Actual positive catalogue and body argv use that artifact. Initial/final and all PRE/POST guards match after respecting POST's guard/error envelope:229 source/contract rows,14 external configuration entries,6907 membership entries and11 retained environment entries. No target or binary was queried by this review.

## Defects and actual classification

### D1, existing Q1260, real successful color LAST assignments are missed

`crates/rdocx-oxml/src/run_properties.rs:1392`
`crates/rdocx-oxml/src/run_properties.rs:1758`
`crates/rdocx-oxml/src/styles.rs:14943`

BODY1.stdout92/94/96/98 records the two tint/shade fields with selected ownershipfalse and canonical complete-unitfalse, despite actual typed premise and ordinary output equality. BODY6.stdout3-5 independently records actual parsed val/tint/shade facts, ordinary equality and complete-unittrue for main/default/conditional, but LASTfalse with the first val-only root selected. Those three actual old-hook failures qualify the earlier source finding. Their typed values are asserted before the records at Source10 styles.rs14900. They are not setup failure or namespace inference.

The fourth paragraph-mark caller reaches its typed and ordinary assertions, then fails the real complete-unit assertion at14943. It does not print its completed case or reach the final four-case ledger. Its unit failure is the distinct Q1264 below. No successful fourth-case LAST observation is invented. Q1260 remains unchanged OLD source here and receives no repair credit.

### D2, Q1264, nested paragraph-mark roots disagree on their physical parent role

`crates/rdocx-oxml/src/styles.rs:587`
`crates/rdocx-oxml/src/styles.rs:416`
`crates/rdocx-oxml/src/styles.rs:650`
`crates/rdocx-oxml/src/paragraph_properties.rs:3106`

BODY2.stdout172/174 records actual PPr.rpr premises and emitted ownershiptrue with ordinary equality, but complete-unitfalse in both selected and canonical modes. Its full114-context aggregate fails only those two units at BODY2.stderr573. The input at Source10 styles.rs14034 is a real admitted pPr/rPr containing bold. This is not an unsupported PPr fixture or a reason to weaken the unit assertion.

The actual producer opens Paragraph slot33 around the nested writer, whose coextensive Run root has the same range. Publication coalesces identical parent/child spans at styles.rs416, keeping the outer role. The reader's actual child parent is the Run root. styles_reader_owns_roots skips equal-span reader ancestors but compares the resulting physical parent role to the published role. styles_root_role maps the other composite aliases, including paragraph borders/numbering/tabs/section, but omits Paragraph33 to Run root. Thus valid equal-range ownership cannot match. The same chain explains BODY6's fourth paragraph-mark unit failure. A separate focused reviewer independently confirmed this exact chain. Reuse Q1264 once, not one ID per failed caller.

Recommended boundary is the existing concrete role equivalence with real ranges, parents and typed proof retained. No broad role equality, namespace waiver or generic parent masking is justified.

### D3, Q1265, canonical language carrier is tested against pre-writer entity spelling

`crates/rdocx-oxml/src/styles.rs:12857`
`crates/rdocx-oxml/src/styles.rs:13483`
`crates/rdocx-oxml/src/run_properties.rs:3436`
`crates/rdocx-oxml/src/run_properties.rs:2867`

The language-extra fixture contains x:keep spelled as numeric entity65. In canonical mode the test intentionally removes the public retained rPr source group at styles.rs12772. The old language reader decodes and normalizes attribute values, then the ordinary language writer escapes the decoded value through e.push. The original entity spelling is therefore not the canonical writer's custody boundary.

The helper first asserts exact full-publication unit equality with the real ordinary writer at12800. That assertion passes. It later requires the input entity spelling merely because case.xml contains it, and BODY1.stderr553 fails precisely there. This is a test oracle defect, not evidence that F357 changed conservative output or lost the decoded value. BODY1.stdout219-221 confirms the selected case completed and the canonical case reached its raw-exclusion check before this failure. Canonical final field/unit values are not printed, so this report does not invent them.

Keep selected raw-custody controls exact. Canonical controls must independently test the actual existing decoded/escaped language contract and ordinary-output equivalence, rather than force a product writer change to preserve an input spelling it already decodes.

### D4, Q1266, unknown-font-attribute occurrence is a real assignment

`crates/rdocx-oxml/src/styles.rs:15342`
`crates/rdocx-oxml/src/styles.rs:15449`
`crates/rdocx-oxml/src/run_properties.rs:1318`

The fonts fixture expects the second hAnsi occurrence as winner and calls a third x:keep occurrence unassigned. The real parser appends that third attribute to font_extra_attributes and explicitly sets styles_assignedtrue. Its earlier Alpha/Beta typed values remain, so the fixture's typed premise passes while failing to establish its asserted no-assignment condition.

BODY8.stderr10 reports the actual selected third root. That result is consistent with LAST successful current group assignment and shared attribute-carrier disposition. The test then fails at15449 before any completed group record. This is not proof that the planner wrongly selected a no-assignment QName. The language recipe has the same labeling risk because parse_language_attributes at3447 also stores unknown attributes and reports assignment, but that later context is unvisited here.

Use a genuinely no-assignment peer through actual parser behavior, or separately assert unknown-attribute assignment and its correct winner. Preserve carrier bytes and typed values. Do not weaken production assignment semantics to fit the label.

## Complete and reached boundaries

| Body | Planned cohort | Actual reached or completed result |
| --- | --- | --- |
| 1 RPr | 59 fields,118 selected/canonical contexts | 109 complete field records. Canonical context110, language-extra field55, reaches its literal assertion and stops. Four later fields, revision_markers/change/revision_xml/revision_xml_positions, have eight unvisited contexts. No59-field completion ledger |
| 2 PPr | 57 fields,114 contexts | All114 records and complete aggregate. Two rpr unit failures, no other aggregate failure |
| 3 table | 20 fields,40 contexts | All40 records, complete aggregate and actual body0 |
| 4 row | 17 fields,17 canonical contexts | All17 records, complete aggregate and actual body0 |
| 5 cell | 12 fields,12 canonical contexts | All12 records, complete aggregate and actual body0 |
| 6 shared color | Four callers | Three completed parsed/ordinary/unittrue observations with LASTfalse. Fourth reaches typed/ordinary success then unitfalse before completed case and final ledger |
| 7 nested | 23 types,129 concrete member discriminators | All23 type records and final129 completion, actual body0 |
| 8 partial groups | Four groups times main/default, eight contexts | First fonts/main reaches typed premise, ordinary equality, exactly one owner and actual selected-root assertion. It fails there. Remaining seven contexts and final ledger are unvisited |

The child UNVISITED array is empty because every scheduled body ran. It does not certify complete inner case rosters. Across five field-family bodies there are301 planned contexts,292 completed field records and one additional partially reached canonical context. These numbers are execution frontiers, not substitutes for165 field qualification. The raw/foreign descendant exclusion controls remain independent of the known-root owner checks.

## Limits and handback

This OLD full-field epoch is failed. Four actual body0 results remain earned within their exact scopes, and successful partial assertions in failed bodies remain bounded observations. No wrapper return, catalogue, parsed model or101 supplies repair or sensitivity credit. B1 remains off. No native save, Source allowance, quota, schema/Word, installed/full-suite or final acceptance is granted.

No source, fixture, plan, progress, scratch, Git, Rust, target or UI change occurred. Only this report was written. Recommendations belong to a later authorized remediation phase. Smells0. Nitpicks0.

END. Report-only lease released.
