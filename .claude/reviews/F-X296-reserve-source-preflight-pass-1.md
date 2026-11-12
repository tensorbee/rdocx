# F-X296 actual reserve-error source preflight, pass 1

Independent reviewer: cell_picture_review. Proposal author: Root.

Reviewed the new private two-file proposal at /private/tmp/s961-f296-reserve-source-preparation-1, not the earlier L or K/R design as new independent work. The exact patches add175 lines and remove10 across existing OPC package.rs and relationship.rs. Read the complete current approved F296 plan, HANDOFF, SOURCE.json, both patches/candidates, actual reserve/getter/allocator/test-module paths and existing error alias. Both private before files still equal the held worker files. No source adoption, formatting, compiler, import/parser, operation, test or runtime occurred in this review. Only this report was written.

Verdict: 2 defects, 0 smells, 0 nits. No actual compiler/test failure is asserted. These are concrete source-preflight defects before that execution.

## Defects

### D296-RS1, both observer signatures resolve Result to the wrong one-parameter alias

Locations: `/private/tmp/s961-f296-reserve-source-preparation-1/package.rs:4036`, `/private/tmp/s961-f296-reserve-source-preparation-1/package.rs:1703`, `/private/tmp/s961-f296-reserve-source-preparation-1/package.rs:16`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:2031`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:1091`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:12`, `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x296-codex/crates/oxml-opc/src/error.rs:97`.

Each new record_reserve declares its argument as Result<(), std::collections::TryReserveError>. In both candidate files, the enclosing module imports crate::error::Result and the test module imports super::*. That name is the actual one-parameter alias Result<T> = std::result::Result<T, OpcError>. No local standard Result import overrides it. The new two-argument uses therefore do not express the actual std reserve result and cannot type-check in the test build. The actual six reserve results are std Result values whose error is TryReserveError, not OpcError.

Close the concrete type association in both signatures before compiling the controls. The new hooks are cfg(test), so this does not imply an observed ordinary-build failure or a production reserve regression. Standalone rustfmt parsing cannot prove this name resolution or type check. No compiler was run in this pass.

### D296-RS2, the alleged duplicate-ID setup replaces its first record before the first-result assertion

Locations: `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:2048`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:2049`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:2057`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:716`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:717`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:536`, `/private/tmp/s961-f296-reserve-source-preparation-1/relationship.rs:830`.

The fixture adds rId1 with target first.xml, then calls add_with_id again with rId1 and duplicate.xml. The real method removes every matching ID before appending the replacement. This creates one rId1 record with target duplicate.xml, not two records with a first-occurrence winner. Consequently the later get_by_id assertion expecting first.xml is false under the actual API. Once RS1 is fixed, this source-defined control cannot reach its collision-set reserve lane after that assertion.

The current pre-reserve to_xml is not itself a duplicate-ID refusal, because this setup contains no duplicate. Conversely, constructing a real duplicate through the supported public items vector would encounter the existing validate_ids refusal if the same unconditional to_xml unwraps were retained. Preserve that existing writer policy while making the finite fixtures and references prove the promised duplicate lookup and allocation fallback separately. Simply changing the expected target to duplicate.xml would lose the claimed first-duplicate discriminator. No test was executed here and no allocator/product fault is inferred from this fixture defect.

## Assessed source boundaries without additional findings

| Aspect | Source-only assessment |
|---|---|
| Actual six reserve sites | 0 additional findings. Package rows reserve at candidate package.rs172 and186, normalization segment/output reserves at1059 and1078, relationship rows at relationship.rs181 and collision membership at772. The override changes the actual capacity argument immediately at those statements, then the observer receives their actual returned result. This is distinct from the old early None/skip switches, which remain in place. |
| Natural non-test behavior | 0 additional findings. Override/record references exist only under cfg(test). Ordinary capacities remain the original map/vector length or checked source-derived normalization capacity. The collision branch still skips reservation for the old decline flag, otherwise tries the same reserve before the same set fill. No public signature, mutable collection authority, persistent state or normal selector is added. |
| Request safety and observation | 0 additional findings in the finite source mechanism. Overrides use usize::MAX for nonzero-sized row/segment elements, the actual String backing and the ID membership set. They are capacity-overflow probes, not an allocator that forces physical exhaustion or a huge successful allocation. The bitmask records actual is_err at the designated statement. No actual error kind, reserve failure, allocation, OOM, memory or runtime outcome was observed in this pass. The two source defects prevent treating these definitions as successful controls. |
| Package fallback and identity | 0 additional findings. package.rs4062 builds the actual view before failure selection. Construction lanes require whole-view None and preserved parts/relationship bytes. Query lanes force normalization failure through the actual view and compare each matching old getter, including present/missing/empty queries, Arc pointer identity and relationship reference identity. The old getters use the independent existing normalization path. The final natural alias check retains the lexical-min payload. Actual caller-level fallback/runtime remains pending. |
| Relationship sequence | 0 additional findings beyond RS2. The intended membership lane preserves the real first candidate scan and compares actual add result, same_as full items/next_id/source state and serialized output against the natural cloned reference. Those assertions cannot yet earn evidence because RS2 stops their premise. Existing forced-decline/default/wrap controls are unchanged and receive no new runtime credit here. |
| Panic and lifecycle | 0 additional findings beyond the concrete false assertion in RS2. Site numbers are the finite constants0 through3 or0 through1, within the u8 bitmap. Thread-local failure selection has a drop guard restoring the previous selector on unwind. No cross-thread/global ordinary policy is introduced. |
| OOXML and Source | 0 additional findings. The increment does not change XML readers/writers, alias or duplicate-ID validation, byte preservation, Source authority, actual callbacks or document publication. The proposal must retain duplicate writer refusal when repairing RS2. |
| Structure and scope | 0 additional findings. Helpers are substantive cfg(test) functions in the two existing private test modules. No product module/file, feature, trait, unsafe code, public export or retained index is added. This is six-site K/R source preflight only. All scalar L reserve/capacity/Field and full F296/F295/final obligations remain distinct and pending. |

## Custody and applicability

Authenticated all eight supplied files. SOURCE.json SHA8986885d5d8f2fa88f9f82a65fef5a18acdd73f248fe74fc5d9a5f91441ea395. HANDOFF SHAa1736f55c88131356f0a0624d9bfba99587034b5bf20a26c63959e5b0526773d.

| File | Before SHA256 | Candidate SHA256 | Patch SHA256 |
|---|---|---|---|
| package.rs |493c04f96c174e8e88d6a972c586b614338444c7f75f73ee0ac3d587a104f47a|1bc99e925387815d46d1c99e90cb28ce02a9eaf17ca3c1e245d1064a7b99f72d|45dec2698f579ddd64fbcbde36078b9adc179fb6e920ffee215e74c5f1f438da|
| relationship.rs |0ce990ff99075ec5bd9574f1ea86b843ed281b7d86c9e4eac11c599b004d9f80|e282b680b8915e1f641cc57b29ba07a8b600e2e5a96e1efce6584105ddaeb5f7|0b85efab9e1cff38a07268c27ac1d928cbb984a7daaa905c7d72bd97a660cc12|

Both patches reproduce their supplied candidates exactly from the before bytes. Both before hashes match the actual held work/f-x296-codex worker files at review. The worker was not edited. Actual approved plan SHAe296abd8c8df466b5e1df3877fc92b8759b020cd375ce6e5267c4f342183674c. Actual worker error.rs SHAd3a1ac7c78b1ca0e222fd1e03d5df84397ca1dab6e396e631dcd68cf8cec8b26. Microscope guidance SHA2e131f65f14adb65686b10be39fc1e1c61f0e23f7b64feaa638624d546e9401a.

Root reports two private standalone rustfmt0 outcomes. The supplied eight-file packet has no raw formatter receipt, so this pass authenticates source syntax/custody rather than independently attributing that execution. There is no actual compile, producer, collection, test, fallback, count, budget, timing or allocator result to approve. No new gate is added and no existing gate is waived.

Fix the two findings in a distinct normal author phase. Retain this proposal and report. F289 remains frozen and was not re-reviewed or edited. Review pass ends with this file.
