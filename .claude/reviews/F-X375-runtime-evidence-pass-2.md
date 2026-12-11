# F-X375, actual runtime evidence, pass 2

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The reached omission failure is an expected-order TEST defect: the complete direct-child expectation omits the modeled leading w:trPr. It does not demonstrate a shipping boundary-rebasing failure. GREEN8 remains failed and all unreached acceptance remains pending.

Actual different-author evidence assessment, not a product microscope or full GREEN review. The reviewer authored neither Source6/7 nor the failing tests. Read frozen Source7 HANDOVER first, actual source/helper/setter/lower writer, retained runtime request, raw logs/bindings, executable metadata/bytes, stage receipts and leases. Only this canonical report was written. No source/packet/plan/progress/status changed. No project/controller import, function/AST execution, Cargo, tests/controls, formatter, process/target probe, cleanup or fix occurred. Root's full current/archive/artifact custody authentication is separate.

Worker-relative paths below refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex/`. Runtime-relative paths refer to its `.claude/scratch/F-X375-green-run8/`.

## Defects

### D1, complete row-child expectation omits legal omission properties

`crates/rdocx/src/table.rs:3964` invokes the actual leading omission setter. It deliberately stores grid_before=Some(1), grid_after=None through `table.rs:2270`. The existing lower row writer emits nonempty row properties before the boundary/control/cell loop at `crates/rdocx-oxml/src/table.rs:3253`. Its property writer emits w:trPr and gridBefore at `:1770` and `:1788`, and Some(1) is nonempty under `:1914`.

The test's row_boundary_order helper records EVERY qualified direct row child at `crates/rdocx/src/table.rs:3773`. Its expected token schedule for leading omission at `:3976` contains only marker/control/cell tokens. Therefore the complete equality at `:4001` omits the required modeled row-property node. The actual failure at `inner/case-boundary.log:6` shows left16tokens with initial w:trPr and right15tokens. Independently parsing those raw lists confirms left[1:] equals the ENTIRE expected list exactly. This is consistent with legal modeled omission-property emission in the existing row writer, not an extra raw/control boundary or reordered row child.

Recommend a narrowly scoped expectation correction: keep row_boundary_order collecting all direct children and preserve the complete interleaving equality. Give forward leading/trailing omission schedules an explicit qualified w:trPr prefix, exactly once and at the fixture's first-child position. Keep span expectations without that prefix. Assert the forward model omission values and serialized qualified gridBefore=1 or gridAfter=1, with the opposite value absent. On the controlled inverse calls using None/None at `table.rs:4008`, the properties object becomes empty and the existing property writer suppresses it. Require no emitted w:trPr there while retaining the full original restoration order and coordinate checks. Do not decide property presence merely from Option::is_some, since an empty Some properties object is valid in this path.

Do not filter every property node, strip arbitrary first children, compare only a suffix in the corrected test, weaken the expected child order or alter shipping omission/property serialization. The suffix comparison here classifies the actual failure only. Separate unchanged schema/SDK/Word gates must still validate the full outputs. This recommendation supplies no new schema-validation result.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual source, artifact and execution frontiers

Actual Native independently hashes Source7 `e69dcadb9dd9e746720eefe04adeac7d46e806979b10526cce951b18a4d4bf7f`. The case request binds source catalog `fe29ac83aae79277d4a66555f3c07f3acda4b5a1a71afd7135965f3ef3d52e7a`, controller85925118 and actual retained existing-lib-tests. That retained executable hashes `68fd9574c8b9946cfef54504621d5e3be822c614f63dfad59ec285848bc19c53`,77410600bytes, matching lib-EXECUTABLE.json and the raw binding. Its compiler row records fresh:false, opt1, debuginfo2, debug assertions/overflow checks/test true. No executable under the target was accessed.

Raw and retained boundary logs are byte-identical,1181bytes, SHA256 `6067c8ea3c74c768a19a9fcdce2c192b8c4f1c8617355898152e8ba64207ee51`. All6literal raw bindings match their actual offsets/bytes/hashes. The actual filter is table::tests::row_boundary_ with --nocapture and one test thread. It selects4functions, not one exact omission function.

The five inner stage receipts record actual check0, build0, lib-list0, integration-list0 and boundary-batch101. Each lease records actually_waited=true, no timeout, groupGone/leaderReaped/leaseReleaseSafe true and no signals. The actual outer lease records wait=true and exit1. The final Source guard records5131tracked/224compiler inputs, unchanged catalog and source_writes=false. These are retained runtime facts, not a new live process/idleness observation. Inner SUMMARY's controller_return2 does not replace the actual outer exit1 or boundary test101.

The boundary log explicitly reports atomicity, helper control-order and span functions ok, including the span function after the omission panic. The Rust test binary continued its selected batch. Its aggregate is3passed/1failed/1305filtered. The controller then rejected the fixed failure and did not advance dependent stages. Neither complete collection nor semantic_success is true.

Within the failed omission function, the first call is controlled LEADING at `crates/rdocx/src/table.rs:4132`. Its initial grammar checks and actual leading setter returned before failure. Its post-setter control count, exact control boundary/raw-before coordinates, payload equality, raw preservation and qualified serialized control-tag sequence at `table.rs:3879` all precede the failing direct-child equality and were reached without failure. This qualifies those bounded observed leading facts only.

The leading inverse at4008, controlled trailing call at4133 and subsequent raw-only omission loops are UNREACHED. Public integration/saved-row, selected F293/issue432 batches and all later controller stages are also unexecuted. Positive integration membership is not execution. Installed bindings, mutants and scoped/final gates remain due. No test expectation is corrected by this report, and prior static reviews/failed seals remain immutable historical records. The runtime finding adds the missing premise they did not establish. Root must preserve the failed Source7/runtime bindings and any adopted amendment before a separate sole-writer successor scope. Review ends and control returns to INT.
