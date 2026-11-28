# F357 Native26 nested paragraph RPr diagnostic pass 1

Defects: 1, Q1264 missing composite role alias. Smells: 0. Nitpicks: 0. This is a focused actual-failure causal assessment, not full field/runtime classification.

Authenticated the twelve-member canonical immutable product freeze manifest `ad13d9b4df453454ec1ff20939730c1cf857a3fe90f6353ba26dbc3140b4d8b4` and all119 Native26 runtime members under `98b3da032729df949f95cc38dc45ea9b4f00de66a749e35c349c1949867e225e`. Current tests are the already-authenticated source660cee55/stylesf165. Product citations below refer to original paths as represented by `.claude/scratch/F-X357-fullfield-audit-freeze-20261128`. Test citations refer to the worker's immutable Q1262/Q1263 styles after-image. No mutable author source, target, executable, Rust, UI or probe was used.

The focused actual BODY2 and BODY6 direct receipts join RESULTS and preserve the same229 source/contract/configuration/membership PRE/POST maps. Actual artifact is SHA `b9a9f4ebc3459bc6e0776d590e64f98791389f3c9df262e60f5dea6a4ff36dc2`, 57999736 bytes. Whole-batch assessment remains the separate reviewer's scope.

## Actual frontiers

BODY2 completes all114 paragraph contexts. Only rpr/unit fails, once in selected and once in canonical mode. Both rows have actual typed premise, expected_owner=true, actual_owner=true, ordinary parity and unit=false (`F-X357-full-field-native26-results-20261128/BODY2.stdout:172`, `BODY2.stdout:174`). The final strict failure ledger confirms exactly those two unit failures (`BODY2.stderr:572`, `BODY2.stderr:573`). The concrete fixture is valid nested `<w:rPr><w:b/></w:rPr>` with actual bold=true (`crates/rdocx-oxml/src/styles.rs:14034` in the tests image). It is not a foreign/opaque or unsupported-field premise.

BODY6 reaches actual parsed color values, ordinary parity and unit=true for main/default/conditional, with their separately known wrong LAST color owner. Paragraph-mark then fails its complete-unit assertion before its own final observation/complete four-case ledger (`BODY6.stderr:20`, `BODY6.stderr:21`). The earlier Q1260 color-assignment issue does not explain why the simple bold nested-RPr case also loses unit qualification.

## Q1264 source-supported mechanism

The concrete PPr run-properties slot is33 (`crates/rdocx-oxml/src/paragraph_properties.rs:565`). Its producer opens a Paragraph33 frame around the real paragraph-mark RPr writer (`paragraph_properties.rs:3111`, `paragraph_properties.rs:3127`). That real RPr writer opens its own Run/u8::MAX frame over the same emitted rPr root (`run_properties.rs:1932`). The child bold row has that Run frame as its semantic parent.

record_emission intentionally coalesces equal-span parent/child frames into one physical publication root, retaining the outer root's role and setting the inner row's published index to it (`styles.rs:416`). Thus the one physical rPr root keeps Paragraph33 while the producer's bold child refers to that shared publication parent. This is legitimate physical deduplication, not duplicate XML or missing ownership.

The actual required PPr reader independently opens its Paragraph33 captured-property frame (`paragraph_properties.rs:1110`) and calls the real scoped RPr reader. That reader opens a Run/u8::MAX frame (`numbering.rs:1820`) and records actual typed child assignments under it (`run_properties.rs:1767`). finish_captured_property maps those actual captured-source ranges back into the PPr source. No QName guess or generated model alone supplies their authority.

styles_reader_owns_roots compares normalized role and exact physical parent geometry. For the bold child, expected_parent is the coalesced published Paragraph33 root, while the nearest distinct-span reader parent is Run/u8::MAX (`styles.rs:623`, `styles.rs:650`). styles_root_role maps other concrete coextensive composite wrappers, including Paragraph6/8/10/34, but omits Paragraph33 to Run/u8::MAX (`styles.rs:585`). These roles remain unequal, so the required ownership check returns false. This explains both nested-RPr unit failures and the paragraph-mark color unit frontier without weakening the fixture. The raw log does not print individual row roles, and this chain is established from the actual source producers/reader and fixed input, not invented runtime row telemetry.

## Bounded disposition

Add only this demonstrated concrete composite-role alias in the existing styles_root_role mapping: Paragraph33 represents the same physical Run/u8::MAX owner. The justification is the actual producer and required-reader pair above, plus existing equal-span publication deduplication. Do not infer roles from arbitrary rPr strings, normalize unrelated Paragraph slots, ignore parent mismatches, relax complete-unit qualification or replace actual reader/model proof with a label.

Keep exact physical span, current parent/generation, selected occurrence and typed-reader correspondence checks. Preserve ordinary XML and real copy/IO behavior. Require the focused selected/canonical nested-bold controls and paragraph-mark unit control to qualify, alongside shared main/default/conditional contexts. Concrete wrong-parent/role, stale generation, cleared/replaced occurrence and raw/opaque descendant controls must retain their strict refusal or nonmembership. No new parser, row cache, Source permission or framework is needed for this bounded role normalization.

The known shared-color LAST issue remains Q1260 and needs its own actual corrected winner proof. An alias alone must not claim those wrong physical color owners are fixed. Q1265/Q1266 and all other Native26 observations are classified separately. No source remediation occurred. Current Q1264 remains open until changed-source assessment and actual affected qualification. Full165/23, B1, meaningful faults, Native/public consumers, full microscope, scoped and final gates remain pending.

END. Review-only lease released.
