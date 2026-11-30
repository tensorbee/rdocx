# F-X374, GHR main owner and mandatory environment census, pass 1

Reviewed the bounded one-entry test correction and finite request. Result: 0 defects, 0 smells, 0 nitpicks. No execution or feature acceptance is approved by this source assessment.

## Scope and independence

The author/applicator is f401. I authored older F378/F380 work and earlier F374 work, but neither this correction nor runtime3 capture. This assessment covers the changed roster and complete selected helper environment requirements, not a new full working review of my earlier implementation.

Authenticated all23 members of `.claude/scratch/F-X374-GHR-main-owner-source1-20261130/MANIFEST.json`, SHA256 9a1712f96ec8140c253403f44aed0b360c1facc34228b727bd335f23163c4892. Authenticated all168 members of runtime3 MANIFEST795175686e63f8a77a93abce8d1fca0b042b273d5665ae8af49324f24cad736b. Actual worker after maps match all7333 tracked inputs,355 source,24 Native and30 configuration entries. Only document.rs changes between source before/after maps, all configuration entries remain exact. Current approved75358ca4 and recorded progress acknowledgment govern this bounded change.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source correction

The frozen `OWNED.diff:7` adds only `("/word/document.xml", None)` to the sorted G-H-R expected owner roster. Removing that exact50-byte line recovers the entire authenticated document beforeimage10d21a68. The forward/inverse patches describe that same single insertion. Afterimage is b2a11a59462ace664103ecbd60a1ef6aeae959142fbc593c9b71a771844af396. No shipping code or other test byte changes.

The expectation follows the existing producer, not observed ID calibration. `../rdocx-s961-f-x374-codex/crates/rdocx/src/field.rs:11927-11945` obtains actual Body owners from original.main_part/main_storage and pushes each with owned_id None before selected H/F processing. The actual owner scanner at packet `document.AFTER.rs:36243-36262` constructs StoryId, original full range and scope from the physical storage. G-H-R retains actual story/part agreement, bounded nonempty ranges, imported owner correspondence and Arc identity at65575-65603, plus every later allocation/map/graph/held/donor/reopen assertion. The literal main owner is therefore required independently of runtime's roster values. No comment, paragraph or relationship ID expectation changes.

Runtime3 remains historical: `F-X374-affected39-runtime3-20261130/HANDOVER.md:17-27` records19 library cases,17 pass and2 aggregate failures. G-H-R returned from public Native import before the roster mismatch. Its later graph assertions were unvisited. This new source has not compiled or run.

## Complete helper environment closure

Inspected the entire preserved `document.AFTER.rs:68202-72511`, including inner helper functions. It contains exactly these direct environment operands:

- `F380_OLDP_NUMBERING_DIR` at71490 is mandatory for the14 oldP exports.
- `F380_NUMBERING_PAIR_DIR` at72301 is mandatory for the7 paired exports.
- `F380_FIXTURE_DIR` at69080 is optional through if-let and must remain absent in this request.

The whole F380 aggregate is byte-exact to the beforeimage. The separate following installed-binding carrier's three keys at72516-72532 are outside this selected function. Its environment is not required or authorized here. The disclosed initial author census failure is preserved in SEAL-ATTEMPT1.json and corrected by distinguishing the optional key, without product execution.

`REQUEST.json:60-69` requires two fresh separate packet-owned empty archive directories, both exported only to LIB-BODY-19, their exact effective values captured, and both complete or partial file inventories bound to the actual child END. Both proposed paths were absent during this review. Optional F380_FIXTURE_DIR stays absent. Unapproved inherited F374/F378/F380 export overrides are rejected, rather than silently replaced. No directories were created.

The request preserves the finite39 membership and existing build/catalogue/body commands. Its order at80-95 requires all19/4/16 positive catalogues before any body and stops after an abnormal aggregate. Both directories'56/28 full counts remain prospective until actual successful row completions. Runtime3's seven exact `fresh derivative same-input directory is mandatory` panics are setup omissions before paired operations, not seven semantic failures. Existing oldP56 exports and core/numbering passes remain bound to that old epoch.

## Limits and END

The source correction and environment census are coherent. A separate Root grant and actual source-bound compile/artifact/catalogue/body capture remain required. Neither the unvisited G-H-R tail nor paired graphs, integration4/regression16 bodies,31 sensitivities, installed consumers, full LOCAL, scoped completion or final riders gain credit here. No source/progress/request/helper changes, import, formatter, compiler, runtime, directory creation or target action occurred. Only this review file was written.

END
