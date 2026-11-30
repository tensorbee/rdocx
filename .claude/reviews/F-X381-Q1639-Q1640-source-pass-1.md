# F-X381, Q1639/Q1640 compiler repairs, pass 1

Result: 0 defects, 0 smells, 0 nitpicks. Bounded affected source assessment only, not a new full implementation review or runtime qualification.

## Scope and authentication

Different author f401 made these three repairs. I authored older F381 test work and the coupled design crosswalk, but not these changes. Untouched legacy test design is not self-approved here.

Authenticated all17 members of Source4 MANIFESTc0096f33921a0a1ffb5dabba7dcf700ceb59fa6720bd56b902ab0c633b2f3538 and all49 members of actual execution1 EXECUTION-MANIFESTe633fac4627e7cdcd021fa7ae9b60ab54d3b3d0ed2300d157521b4fcda6f7281. Recorded Source4 field ab12a3d4 and template a3618ce6 afterimages match their full hashes. Before/after7415 maps differ only in those two files, leaving7413 entries unchanged. Source353 and configuration30 preservation remains applicable. The progress acknowledgment distinguishes actual Root approved399ff6fd from historical worker1673, with unchanged Base/HEADac8 and branch work/f-x381-codex.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Three-site assessment

At packet `OWNED.diff:6-11`, the Text branch introduces only `let bytes: &[u8] = text.as_ref()` before the same byte iterator and u8::is_ascii_whitespace predicate. It still sets namespace_only false under precisely that predicate. The borrowed view introduces no allocation, XML decoding, changed whitespace policy or new error.

At `OWNED.diff:17-24`, the CData branch uses the same explicit borrowed byte view, then retains exactly one to_vec in the same event2 outer vector. Event ordering, opaque bytes, copy count and allocation shape are unchanged. Comment, PI and GeneralRef branches remain exact. The borrow ends inside the branch without escaping the event lifetime.

At `OWNED.diff:27-35`, the existing cfg(test) helper qualifies only OpcPackage as oxml_opc::OpcPackage. The existing reexport at `crates/oxml-opc/src/lib.rs:25` supplies that concrete type. resolve_rel_target receives the identical actual candidate main owner and relationship target. The following actual current storage/Source and no-synthetic-original assertions remain unchanged. No import, Source fallback, public API or helper behavior is added.

Independently reconstructed both complete afterimages from their beforeimages using exactly these substitutions. The exact reverse substitutions recover both complete Source3 files. Thus no other shipping policy, fixture, assertion, literal, allocation or source-lifecycle closure is changed. The earlier Source3 functional/source assessment remains applicable within this exact delta, without treating that assessment as compiler success.

## Actual frontier and limits

Actual failed CHECK stderr at `F-X381-fixed-native-execution1-20261130/EXECUTION1/CHECK.stderr:2-23` identifies the two ambiguous byte views as E0282. Its line29-33 identifies undeclared OpcPackage as E0433. The repeated library/test diagnostics are not separate semantic failures. The actual execution handover records versions0/0 and CHECK101 with all3 child END receipts, no LIB/artifact/catalogue/body and no modern or Source semantic result.

Source4 standalone formatting/diff/prose checks are author preparation evidence only. Fresh compilation and separately granted source-bound six standalone/interim aggregate execution remain pending. Original Native51/28, Python8 and standalone30 inputs/assertions are unchanged by these repairs. Coupled F407 T/S guard/consumer qualification, Source/resource work, installed/sensitivity/HLD/scoped/full working/LOCAL and all final riders remain due. No source/progress/helper changes, compiler, runtime, formatter or target action occurred in this pass. Only this review was written.

END
