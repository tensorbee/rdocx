# F-X368, Close Markdown import error priority contract

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: independent contract review and workflow metadata regression.

Normal documentation contract closure under Q-S961-INT-102. INT approves this narrow documentation contract after actual independent affected pass2 reports0defects0smells0nitpicks. This does not approve F344 product implementation or complete its runtime qualification. The sole F344 design remains the implementation contract, with actual product and runtime qualification owned by F344.

## Problem and original evidence

Independent F344 readiness pass1 report8fb9df5d establishes0defects1smell0nitpicks. F344rev2 proposed collecting events before diagnosing raw HTML, leaving precedence against later resource failures unspecified. Current project_markdown at html.rs:575 checks whole input first, then per-event count, depth/retained text, source bookkeeping and immediate raw diagnostic cap. Earlier unsupported diagnostics can prevent later event work. Original importer SHA1239c9bd remains unchanged. Static b/retained-text discriminator in the report is not an executed regression.

Read-only priority note b5a40f1d, authenticated one-member manifest1de6c658, traces exact existing callable and public/file consumers and proposes bounded unresolved segments. That note is its author's recommendation, not independent approval. Every new small-limit example remains unexecuted. No shipping defect, new budget policy, API or duplicate implementation story is inferred.

## Spec reference

- .claude/WORKFLOW.md, Acceptance contracts and composition checks, observable failure and resource contracts before implementation.
- docs/hld/04-opc-and-packaging.md, Producer read and writer authority, lines21-37, exact resource/first-cause boundaries and no borrowed Source authority.
- docs/hld/10-bindings-spec.md, Native Word facade stability, HTML/Markdown import paragraphs at lines2207-2237, HtmlReadResult, bounded failures, template atomicity and Native/Python/CLI routes.
- docs/hld/12-testing-strategy.md, Test taxonomy, lines318-354, named regression gates, actual control owners, exact outcomes and first-error controls.
- docs/hld/14-development-backlog.md, F-X368 and F-X344, separate documentation closure and actual product acceptance.
- .claude/plans/F-X344-design.md, revision3 Original-event failure priority, the sole complete proposed algorithm and required runtime matrix.

## Approach and compatibility

Close S1 in the sole F344 draft. Preserve streaming original checks and immediate diagnostics until an exact supported InlineHtml OPENING needs lookahead. Use one bounded unresolved segment and the actual same-container top-stack pairing rule. Flush resolved diagnostics in original event order before requesting the next parser event. On a first original scan failure exclude that event, request no suffix and arbitrate only definite drops from the admitted segment before returning its saved original error. Still-live exact openings at a cut are unresolved, unlike real-End/EOF retired openings.

This preserves unsupported-only priority and early exit. Completed pairs intentionally cease contributing raw diagnostics. The unresolved-at-cut boundary intentionally may change priority even when the full source would leave that opener unmatched. Explicitly accept this consequence without scanning beyond the bound or inventing a universal latency, allocation or panic guarantee. Keep same-event event/retention guards before diagnostics, existing numeric bounds, successful diagnostic byte ranges, public combined diagnostics and atomic template behavior. The exact algorithm lives only in F344rev3 and is not duplicated here.

No product source, dependency, public/private API, feature, crate, file or module change is implemented by this story. Normal design/review artifacts are existing workflow artifacts. F344 later implements in existing html.rs and tests in existing entrypoints under its own normal lifecycle. It must execute every original/fixed priority discriminator, all14writer spaces, nine mutants and all named riders. Documentation approval cannot turn those observations green.

## Consumer map

| Consumer | Contract consequence | Evidence owner |
| --- | --- | --- |
| project_markdown small Limits | Original per-event checks and segmented priority | F344 actual Base/fix assertions |
| Native from_markdown and options | Same shared projection, successful diagnostics and atomic template failure | F344 Native/public controls |
| Both file paths | Existing read/UTF8 order, projection before local-image discovery | F344 file controls |
| Python and CLI | Same supported grammar/refusal boundary and intentional compatibility exception | Final F344 binding/CLI union |
| INT and reviewers | One actionable draft rule with explicit unperformed evidence | F368 independent documentation review |

## Acceptance criteria and discriminators

| ID | Observable requirement | Local documentation proof | Remaining product proof |
| --- | --- | --- | --- |
| A1 | Current original error order is correctly cited | Exact callable/source audit and independent review | F344 Base execution |
| A2 | Sole F344 plan defines streaming, segment retirement, flush, cut and EOF behavior | Independent contract pass rejects rev2 ambiguity and reaches0D0S0N | Actual implementation and wrong-priority mutants |
| A3 | Unaffected priority and intentional exact-candidate exception have distinct messages/locations and parser premises | Static15-row matrix retained, no invented execution | F344 small-limit assertions, real public combined-limit control |
| A4 | No suffix scan or changed numeric/resource/Source policy is promised | Bounded admitted-event metadata/work and explicit parser/allocation limits | Actual F344 work/control verification |
| A5 | Documentation changes remain separate from product acceptance | Prose, diff and workflow policy256tests2skipped, independent clean review | All final F344/full-sprint riders |

S1 original review is the actual nonzero contract observation. A genuinely independent review of the revised draft supplies its documentary closure, without calling a static example executable RED/GREEN. No test that mirrors a paragraph is added. Run only affected metadata gates and actual independent review.

## Test plan and genuine local boundary

Read and authenticate original report and priority note, inspect actual html.rs and current public/file callers, then review the sole revised plan against A1-A4. Obtain an independent affected contract pass with0defects0smells0nitpicks. Before normal completion obtain an independent documentation microscope of the exact implemented diff with the same zero exit condition. Run prose/diff checks and the mandated full workflow policy after each status change, expected256tests2skipped. No Cargo, external oracle or sample harness is earned by these documentation changes.

This story has no dependency-prefix completion exception. Keep final acceptance explicit and use the normal reviewed checkpoint if final union checks remain. Do not mark F344 implemented, approve its entire design, tick its product checklist or unblock product dependencies merely because S1 closes.

## HLD impact

- docs/hld/14-development-backlog.md

HLD14 records the contract-closure disposition and links the sole F344 rule. Product HLD10 changes remain F344's already declared work. No other HLD intent changes.

## Risk routing and hash harness

Documentation-only contract closure, no runtime/public signature change in this story. The intentional future Markdown acceptance and cut-priority consequence stays in F344's final SemVer and consumer union. Actual resource, parser, Source and atomicity obligations are neither waived nor claimed here. Baseline49 SHAa15fbb00 remains immutable and expected unchanged. Final hash, Source/Native/Python/CLI/WASM/schema/Word/F286/CI/three-host SemVer/full verify/review/delivery debt remains with its existing owners and final union.

## Implementation checklist

- [x] Approve this narrow documentation contract after independent closure.
- [x] Start normally and reconcile the sole F344 draft without a product edit.
- [x] Independent documentation microscope reaches0D0S0N on the exact diff.
- [x] Actual affected metadata/prose/diff gates pass, all unexecuted product rows remain pending.
- [x] Prepare/integrate or checkpoint normally and retain final acceptance debt.

## Open questions

Q-F368-1 selects streaming diagnostics with bounded unresolved segments and the explicit unresolved-at-cut exception. INT approves that recommendation under the standing ruling after actual independent closure. Normal documentation implementation, microscope and affected metadata checks remain required. No user question or F344 Source grant is pending.

## INT documentation approval

Actual independent pass1 d7d29def records0defects0smells1nitpick with S1 mechanism closed. Three specific citation entries were corrected with an exact inverse to the reviewed16b63before-image. Actual affected pass2 report15623100 independently verifies those ranges and records0defects0smells0nitpicks. The full F344rev3 priority mechanism, compatibility exception and pending execution remained unchanged. Draft policy passes256tests2skipped, with actual intake and registration-refresh policies also retained. INT approves this documentation scope and no product scope.

Start normally, record the documented S1 disposition in HLD14 and existing progress, then obtain an actual independent documentation microscope before the reviewed checkpoint. Keep F344 draft, all15priority cases unexecuted, all14current writer spaces/nine mutants/consumer/resource and final gates pending. This story has no LOCAL dependency exception. No delivery ledgers or final plan completion before final acceptance.

## Actual documentation implementation checkpoint

Normal canonical start at92fa6019 sets this story in-progress/codex without a product-source writer or new test file. HLD14 now states the approved streaming/segment/cut/EOF rule as current requirements, removing the superseded unresolved registration narrative. The sole F344rev3 priority contract is unchanged from independent review. Existing signature, numeric limits, unsupported early exit, explicit candidate cutoff consequence, real public/template obligations and no Source authority are preserved.

No executable assertion or F344 runtime GREEN is invented for a documentation change. The actual nonzero review observations and clean affected contract pass remain the documentary discriminator. Independent documentation microscope and current running-state metadata policy now pass as recorded below. Final acceptance debt remains unchanged.

## Actual scoped documentation evidence

Actual independent documentation microscope pass1 report0319054c records0defects0smells0nitpicks on immutable micro-input1, WORKING.patch015dec02 and exact HLD14/status/plan preimage. The reviewer did not author Root's HLD translation and consumed independent334 contract closure for the mechanism. Root authenticated every reviewed input against current files before recording this evidence. No product diff exists. Running-state policy passes256tests2skipped, authenticated log and receipt retained in progress. Prose/diff pass and generated adapter drift is checked at the scoped checkpoint.

This supplies local documentation evidence only. The normal reviewed checkpoint and final union remain pending. F344's15priority runtime cases,23core cases,all14current writer spaces, both judges, nine mutants, Native/Python/CLI/template/file/resource and every final rider remain due. There is no LOCAL dependency completion, final plan completion or delivery ledger entry.

## Actual reviewed documentation checkpoint

Actual canonical documentation source c1db45fb records the HLD14 priority contract and normal in-progress/codex status. Independent affected contract15623100 and documentation microscope0319054c each report0defects0smells0nitpicks. The reviewed HLD14 input and sole F344 priority rule remain exact. Scoped policy/prose/diff and adapters26 pass. Reviewed-state policy passes256tests2skipped with an authenticated log/receipt. No product crate, API, test source, allowance or baseline changed.

F368 is reviewed in run state and stays in-progress/codex in shared delivery records. Its plan remains approved. No LOCAL dependency exception, done status, AS_BUILT, SPRINT_TRACKER or final plan completion is recorded. F344 remains draft and owns all15runtime priority cases,23core cases,all14current writer spaces, both independent judges, nine mutants and Native/Python/CLI/template/file/resource/final qualification. Documentary S1 closure supplies no product GREEN. Final integrated metadata/fullverification/review/delivery remains pending.
