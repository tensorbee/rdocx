# F-X296 strict-lint repair, affected pass 1

Independent reviewer: s96_parallel_readiness, codex. Author: Root in a separate
normal remediation phase. Scope is exactly the two-hunk successor2 repair and
its introduced effects, not another whole F295/F296 implementation review.

**Verdict: 0 defects, 0 smells, 0 nitpicks.** No source repair, formatting,
compiler, test binary, product import/parser, native or runtime action occurred.
Only this private review report is written.

## Exact source and complete functions

Read the full proposed modeled_main_cell_route and
f296_ppt_load_lookup_keeps_slide_master_order_and_errors functions, their old
worker bodies, the complete REPAIR.patch/REPORT/PROPOSED_SOURCE, actual prefix
failure and retained composition review/contract. Actual worker HEAD remains
4d039454fcb401d638218f774637ef375417be91. All4647 worker bytes still match the
old adopted composition4 map. This private proposal changes exactly two paths
and preserves every other4645 entry. Reconstructed two-file unified diff is
byte-exact REPAIR.patch. Reinstating the two old hunks recovers the old full
file bytes. There is no worker adoption or implicit current-source refresh.

REPORT SHA isf6f8d9c8a74d4764c926bfcc4adb50a78307e898559bb4185b38e70237942ecf.
REPAIR.patch SHA is626ce92ec62862660684b86f46d2e7d71dcddc5c50cca034dedcbe4701fcfa47.
PROPOSED_SOURCE SHA is517668c39faa97077ddc2f625f9c342a9c422da17145a608ec4fd25000efe09f.
Both private candidate hashes agree with that proposed map and REPORT.

## Native lazy join

At /private/tmp/s961-f296-strict-repair-preparation-2/candidate/crates/rdocx/src/document.rs:23455,
the lazy let-chain evaluates the same typed_dispatch.is_some_and condition
first. It matches/moves the optional mutable retained slot only when that
condition succeeds, as the old nested if did. The same absent/true-dispatch
cases do not publish inventories. A present retained slot receives exactly the
same owners/direct_items move. The same cfgtest owners transfer then items
transfer remain after that assignment and before the old return.

The complete function beginning23387 preserves the first source scan,
body selection, direct-item read/container validation, second source scan,
cell-index selection and all original errors. All required inventory charges,
closure return/question-mark boundaries and drop/transfer behavior remain.
F295 enter/leave row4 still encloses the actual Result. No extra source read,
allocation, clone, counter predicate or fallback/callback change is introduced.
The proposal corrects the reported collapsible_if lint without an allow.

Old Native SHA is8cadf304779804a5d7ccf49b3e9b72db99b2451dc1a685c370a9b6b92674b855.
Proposed SHA is2d76589d5837ae6480fb44719a5a382805891ba7b38745c8f81d3f84600fd945.

## PPT refusal capture

At /private/tmp/s961-f296-strict-repair-preparation-2/candidate/crates/rpptx/src/lib.rs:32687
and32690, each let-else extracts the same owned Err from the same ordinary
open invocation. Old loading still runs first on damaged.clone, indexed loading
second on damaged, both with earlier None. The existing open closure's Restore
guard and actual lookup switch lifetime are unchanged. The exact returned
errors still reach the original full message comparison and kind/part/ID
matches. No error normalization or relaxed refusal is added.

An unexpected Ok remains a failing test premise with the original respective
panic string, old load must refuse or indexed load must refuse. The proposed
code does not add expect_err's Debug bound for a successful Presentation and
does not format or accept that unexpected value. This is cfgtest-only capture,
not a changed product error path. The complete successful fresh/staged
order/output/Arc checks and final original package/input assertions remain.
The proposal removes both reported err_expect lints without an allow.

Old PPT SHA is66cec594dcccd1e0edf4f66ed63b3ff585cde54a0028b1b5e5bfe454c210b640.
Proposed SHA isd15295b53c077951243f6244dd7fd9dd98c2c9abc3e478c15a54b0f6c1e58569.

## Failed attempts and remaining qualification

The actual earlier prefix format0 and strict3 exit101 remain their original
source evidence. The earlier private formatter attempt failed while resolving
an absent copied RPPTX child module. Its raw logs remain in preparation1.
No recorded PID/exit or format success is invented for that attempt. The new
packet explicitly claims no full formatting proof. A changed-source actual
format check and strict retry are earned after authorized adoption, even though
format0 held on the earlier bytes. No test or new producer ran here.

Correctness, contract/error order, ownership/RAII, source/private Field,
observability, tests and structure have zero introduced findings in this
narrow repair. Earlier whole-composition review retains its bounded scope.
Actual strict success, fresh current artifacts, all33 composition outcomes and
scoped completion remain pending. No old30/31, work RED, source equality,
formatting or final numerical/native/F286/full-union result is relabeled.

The review ends with this report and returns control to Root before any author
phase or runtime admission preparation resumes.
