# F-X359 public T5 baseline tests, independent pass 1

## Scope and authentication

Independent tests-only source assessment. This reviewer authored neither the new baseline nor the F359 implementation proposal. Read HANDOVER before members, the approved sole plan, current-owned-hunks review83513456 and the entire new test. No test, helper, target, Cargo or Source operation was run.

Packet P is `.claude/scratch/F-X359-public-T5-baseline-source1-20261127/`. Independently authenticated all34 members against manifest7cd0f62a5791eefbc0eb311b859399bbc9f3c957156a17c31524d583d0d2a605. Current field.rs is676c582ac04a110f099b061cc35ff25ccda86fd80064a643b8c452466a4c46bf. Complete beforeimage is9535e0df39615c09f6d47f2e4c1e2fdc09021b3fa78ae0abfe51563ac6be9dc0. All221 recorded source/build and13 contract roles match actual worker bytes at review.

Independently applied the forward and inverse unified diffs in memory and recovered exact full images. Removing the sole11667-byte inserted block recovers every original source byte. The insertion is immediately after the actual unique cfg-test module opening and its newline at `crates/rdocx/src/field.rs:25338`. Its new test starts at`:25340`, as a direct module item. No last-file-brace inference or nested-test placement is used. Existing importers, providers and all prior tests remain unchanged. Candidateee462109 and its future-helper tests are not installed or treated as baseline RED.

## Defect

### D1, selected donor literal is changed despite an exact-identity claim

Citation: `crates/rdocx/src/field.rs:25463`.

The new raw body literal has12 leading spaces before its three paragraph lines and8 before the closing raw-string delimiter. The retained current regression donor has8 before its paragraph lines and4 before the delimiter. These spaces are inside the raw string, so moving Rust code indentation does not leave the fixture bytes unchanged.

Independently extracted both raw body values. The actual donor is407 bytes with SHA25675495216c09cbe9c49264bfd2b56b9ec705825ddd29bfba64c42c36603c51c6a. The inserted value is423 bytes with SHA25670a8850bb6c304bd4ed66a143ee589c8df0268631b62bb482e968fee0e8e2a26. There are16 additional whitespace bytes. Per-line trimming shows unchanged element/text content, but does not establish literal identity.

P`DONOR-PINS.json:6` records the donor hash and`:7` asserts literal_body_exact=true. P`HANDOVER.md:7` likewise claims literal-identical w input. Those claims are contradicted by the actual selected test bytes. This is a supported fixture/provenance defect, not an observed product error or evidence that the whitespace variation changes the eventual public result.

Preserve the exact selected donor raw body bytes in the w baseline, then derive ns0 only by the declared namespace spelling substitution. Keep all four cases, assertions, normal package construction, actual public calls and strict ledgers. Re-freeze source/provenance and obtain affected assessment before interpreting actual baseline results. Do not silently call the current whitespace variation the exact donor or change the retained donor hash to hide the delta.

## Other assessed baseline behavior

The test uses existing public Document construction/save, real OPC main-part replacement/write, normal reader and public rebuild_toc. It does not call a planned fragment-index helper or manufacture Source. Each w/ns0 case has live and actual save/reopen branches, making four independent cases at `crates/rdocx/src/field.rs:25456`.

The first successful rebuild must report1entry and1new bookmark before the deciding repeat. Snapshot records complete main XML, all namespace-qualified marker id/name events, actual public bookmark id/name/text and generated TOC display/hyperlink/PAGEREF target. The test requires exactly one public target containing Real heading, the complete matching start/end vector and one TOC1 entry referencing that same actual name at`:25481` to`:25511`. First-call failure or a wrong target cannot qualify the later counter assertion.

The reopen branch reads freshly serialized bytes through the normal reader and requires the complete first snapshot unchanged at`:25521`. The live branch retains the same Document object. Snapshot itself serializes in both branches, so live here is not a claim of save-free execution. Three later unchanged public rebuilds each require1entry,0new allocations and exact XML/marker/public target/reference state at`:25529`.

Per-case assertion capture preserves failed stages. attempted4, first-call premises4, completed4 and an empty failure list are mandatory at`:25564`. Catching a panic cannot make the body pass. A compiler, API, normal-reader, first-rebuild or snapshot setup failure is not the expected repeat-allocation RED. All four cases remain uncompiled and unrun in this source assessment.

The runtime proposal remains a request, not a grant. Existing preserved controls, actual positive catalogue selection, current artifact/Source/config/wait evidence, scoped verification and independent implementation review remain due. This assessment does not qualify an executable or review a future runtime controller.

## Findings and end

1 fixture/provenance defect, 0 supported product defects, 0 smells and 0 nitpicks. Current source outside the inserted baseline is preserved exactly. No semantic RED, first-call premise, repeat-allocation result or fixed GREEN exists yet. The full F359 A1-A14/P1-P10/B1-B3, aliases/history/owner/property/source/refusal/mutant obligations, later F378 integration reconciliation, installed/native/Word/schema/hash/resource and final gates remain unchanged.

Only this assigned worker review report was written and prose-checked. No source, plan, scratch, progress, status or Git mutation, remediation, Cargo, target, native/helper/test or Source operation occurred. END releases the worker359 report-only lease and returns control to INT.
