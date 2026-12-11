# F-X357 unit-consuming implementation pass 1

Verdict: 0 defects, 0 smells, 1 nitpick within the bounded consuming implementation. No blocking implementation finding was identified in this scope. This is not a formal or full-story microscope, API approval, resource certification, genuine LOCAL decision or final acceptance.

## Independence and frozen inputs

Reviewer is the actual F362 author and contributed earlier F353 investigations. Reviewer did not author F357 source, tests, helpers, core, wiring, candidate readiness or plan text. Earlier review-only encounters with F357 references do not constitute implementation authorship. This pass audits author334's implementation independently.

Canonical input head is `2b77bbfa60aa04b600fcc06a9eb29f5170dae702`. The sole shared catalog is `/private/tmp/s961-unit-scope-implementation-review-input1/INPUTS.json`, SHA-256 `c4a5c1e55e402a9e25521f0872a65dcb1d2f67554c4ed97ce5f8042c72b1de3b`. Independently streamed every catalog file in 8 MiB blocks before and after the audit. Both passes authenticated exactly 151966 files and 73629791363 bytes with zero missing files or hash mismatches. Both catalog hashes matched. The two designated report exceptions are outside the frozen catalog. Excluded private353 was not accessed.

Read repository guidance, canonical workflow and microscope material, the sole F357 draft and progress, cited HLD/specification context, and the source and runtime HANDOVERs before their materials. Actual reviewed source is `/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs`, SHA-256 `0bdbbaefef43934479964e5d8eda9091875de65f858476bbf89653a0249e761f`. Source packet is `/private/tmp/s961-f357-unit-consuming-source1`. Runtime packet is `/private/tmp/s961-f357-unit-consuming-runtime1`. No source edit, Cargo invocation, binary replay, formatting, remediation or other file write occurred in this pass.

## Findings

### Defects: 0

No new defect found in the bounded result transport, certified-unit selection or final whole-unit retirement. Historical D1 is addressed for the exercised complete-unit consuming domain. This does not close F357's unimplemented families or full contract. Historical D2 and S1 are not reopened by this delta.

### Smells: 0

No new structural smell found in these owned changes. The implementation reuses the existing reader and concrete state rather than adding a second semantic validator or forwarding abstraction.

### N1. Stale helper-stage comment

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:1099` still states that no consuming publication caller is wired. The actual new consuming call is at `styles.rs:1373`. The statement became inaccurate when this delta wired the helper, and can mislead a reader about whether qualification affects publication. Remove or update only that stage statement in a later authorized change. This is documentation-only and does not invalidate the recorded execution.

## Implementation assessment

The exact inverse was independently applied in memory: all 11 inverse hunks recover the entire prior `e1dcf245ac808cd48470659e0e16bf1d699a81d40817a86a32430b08f00fd264` file. The complete test-module suffix is byte-identical before and after. Helper, classifier and semantic core are unchanged by the consuming patch. No fixture or desired vector was repinned.

The close path qualifies only a complete recorded immediate style or docDefaults unit under the actual selected styles root, with checked original/final coordinates, physical containment and the complete recorded subtree (`styles.rs:1271`). The helper receives the actual selected root header, so namespace changes are evaluated in their emitted context rather than inferred from original prefix spelling (`styles.rs:1119`). The existing scalar and group transfers run first. The final veto then retires every record in the unit slice, after those transfers and before leaving its scope (`styles.rs:1369`). A later same-unit wrapper cannot restore authority after the unit has closed. Namespace planning skips retired records (`styles.rs:1524`). Independently healthy emitted siblings remain eligible.

The private Result widening preserves typed infrastructure errors rather than converting every failure into a semantic decline. The unchanged classifier propagates both direct and nested XML IO errors and treats the enumerated reader semantic failures as unqualified (`styles.rs:1100`). Owned metadata Coordinates and Allocation errors are converted at their own boundaries, while the old writer still precedes consuming qualification (`styles.rs:1190`, `styles.rs:1740`). The selected buffer and pending-error transport are covered separately. Actual reader IO or environmental OOM reachability is not established by the injected transport tests.

The shared MetadataSemantic core retains ordinary FixedPublication guards in the ordinary path. This bounded purpose skips the fixed-writer namespace policy guards, while running the same semantic reader body (`styles.rs:1989`, `styles.rs:2082`, `styles.rs:2309`). No Native validation, public Source permission, selected-child admission policy or opaque byte ownership is changed by this consuming delta.

## Actual assertions and evidence

Independently checked all 27 command receipts: actual waited exit 0, no timeout, and exact source guards. The executed and preserved executable is `a56405f9d385b5543c2cb7da1b7ca347022363d8e1882d08a83fa4c71705926d`, with recorded fresh:false, test profile opt1/debug2, assertions and overflow checks enabled. The packet records two compiler commands, thirteen listings and twelve independently selected functions. No execution was repeated by this reviewer.

Inspected the independent physical QName, parent, namespace, ordinary-reader error/cursor and selected-unit premises. The new twelve-row aggregate retains healthy before/after siblings, actual failing defaults and header scalar cases, later wrappers and conditionals, and foreign/local-rebinding controls. It derives omission membership independently and reaches the final complete-byte assertions (`styles.rs:8600`, `styles.rs:8720`, `styles.rs:8761`). The old twenty-four-row aggregate also reaches its complete-output assertions. Independently compared all 36 separately retained actual/expected XML pairs byte for byte. Every pair is equal. Complete unchanged test-module bytes rule out an implementation-time expectation rewrite.

The former seven old whole-style failures and three new defaults/header-scalar failures pass without changed assertions. H-invalid-type is an already passing boundary, not a newly repaired case. D1/D2, closed-layer, late-frame, compact-owner, pending-result and supplied/default/alias controls remain distinct from these 36 rows. Four actual usizeMAX try_reserve capacity-overflow cases preserve bytes and buffer pointer, and the actual prior mandatory border-writer error precedes the consuming stack (`styles.rs:8323`). These prove the named private boundaries, not universal allocator recovery or all public first-error paths.

## Limits and pending obligations

Actual helper reads add namespace-context construction, scans, temporary models and, for defaults, capture and closure buffers. Successful model/drop logs and current frame/owner layout observations are real evidence. Internal failure-path allocation and destruction, URI/hash traversal, complete phase admission and transitive allocator work remain unmeasured. No zero-copy, free-work, universally linear or environmental OOM claim is supported. See runtime HANDOVER lines 19-23.

No new replay was performed for helper24, direct19 or round_trip_styles. Their source-bounded earlier evidence remains separate. The premechanics roundtrip mismatch, actual 935 versus expected 1148 bytes differing by three redundant Word declarations, remains unmodified debt. It is not a failure caused by this consuming patch and is not waived.

The full 165-family and general-layer matrix, complete B2/backend/resource and finite-phase proof, current Native port and proof/append/error consumers, public API review, fifteen meaningful mutants, strict scoped gates, formal claim and all final Source/Word/schema/bindings/hash49/CI/SemVer/F286/full-verification and delivery riders remain pending. No A1-A10 or B1-B4 whole-story closure follows from this review. The sole draft explicitly retains that boundary at `.claude/plans/F-X357-design.md:907`.

The sole report is the only audit write. Review pass ended after writing it. All reviewer ownership is returned to INT. Shared freezes remain under INT coordination until its reauthentication and handback.
