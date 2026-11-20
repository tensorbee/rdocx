# F-X357 M2 coupled allocator Source1, pass 1

Defects: 2. Smells: 0. Nitpicks: 0.

The owner/request mechanism and narrow thread gate are source-backed, but the pilot cannot satisfy its assertions as proposed. Receiver snapshots target the wrong public method, and the proof-only causal-order assertion contradicts the actual main-before-proof order. Both are test/instrumentation defects, not actual compiler/runtime or product outcomes. No source application or execution should be inferred from this assessment.

## Independent scope and preservation

I authored neither this source nor its plan/contract. My preceding independent M2 contract report remains5a1b48e422c60af62ef63125bc8e0a366f0869a22cf62db32b081dd8fbdf151b. Read both handovers first, the complete source report, adopted contract/sole6c705b21 draft and genuine adoption, all22owned hunks with their surrounding consumers, complete before/proposed files, byte directions, peers/preservation, primitive ABI, source/SDK evidence and unissued profile. Only this report is written. No candidate parser/AST/compiler/import/helper/function/control/probe/runtime, Cargo or session wait occurred.

P denotes `/private/tmp/s961-f357-m2-coupled-source-proposal1`. A denotes `/private/tmp/s961-f357-m2-coupled-source-author1`. L, N and T below denote P/PROPOSED/crates/rdocx-oxml/src/styles.rs, P/PROPOSED/crates/rdocx/src/document.rs and P/PROPOSED/crates/rdocx/tests/regression_test.rs. Alias citations resolve to those exact paths.

P manifest authenticates as `5336fb8e079613b0bf500d9a25c156ecdf79a51050f8b0d818b29377cd5a59a0`, A as `674ae5fc1e3288657f44c3a11d04ccfda730258a3f709481896c779b0c2a9590`. All31P/5956A declared payload hashes/lengths/modes/integer mtimes, complete regular memberships and32P/230A root-inclusive directory memberships/modes/child rosters authenticate. Whole original/preserved Source4, run, APP3 and contractP/A histories independently match every complete hash/full physical row and membership. Copies retain distinct inodes, single links and exact bytes/modes/mtimes.

Actual original Source remains5476files/146directories. All5473peers and every directory physical row/child roster are exact. Independently reconstructed all22owned hunks forward and backward, seven lower/thirteen Native/two regression, recovering complete originals and complete proposed images. A/FINAL-PROPOSED agrees. Current contract/adoption references and all12Darwin primary/SDK payload pins authenticate, including actual SDK copy equality.

Proposed lower SHA is8f2df975344dc21e643f1eb33188f95cad3bfbb198eeae99b4436b7312728ff6, Native d4056ee2f2c6bfde3913f1f16fcdde6d7038a1858c60fc968315d1ae610eeda7 and regression b7fcf69aed26707b9fca6a7144d64e352a7807588af523fc39d5569a42063c66. Preservation is exact outside the declared variant, including old tests/literals/allocator statements and provider composition. Exact inverse does not establish correct observer placement, as D1 demonstrates.

## Defects

### D1, receiver before/after snapshots are in save while the pilot calls to_bytes

Citations: N:30934, N:30941, N:30947, N:31211, N:31212, N:31224, T:425266, T:425275, T:425276, T:425282.

The required kind30 pre-staging and kind31 post-staging snapshots were inserted into Document::save. The actual pilot invokes Document::to_bytes. That method retains its original direct staged_current_output(None)? and only adds kind33 after successful ZIP publication. It does not call save and cannot emit kind30/31 through this source path.

The first healthy schedule therefore lacks both required rows and cannot pass the unconditional find(kind30).unwrap/find(kind31).unwrap assertions. Its kind32 snapshot count also cannot match three, and failing schedules cannot observe kind31 at their actual returned staging Err. This is a source-derived inevitable assertion gap, not a claimed observed panic.

The adopted contract requires actual receiver model/source/cache identities and original byte evidence at the PUBLIC to_bytes staging boundary and Result, particularly on failures. Snapshotting a different uncalled public method cannot establish it. The bounded remediation must place the observation at that actual existing boundary, preserving the original call count, Result/error/commit order and all identity assertions. Do not weaken the row requirements or call another save merely to populate them. Any unrelated save instrumentation must be reconciled with the exact scoped consumer contract.

### D2, proof-only pending is required to precede the earlier authored-main result

Citations: T:425245, T:425285, T:425306, T:425307, T:425308, N:32655, N:32657, N:32675, N:32689, N:32691, L:968.

For the role2 proof-only schedule, pending_at selects the actual lower Allocation observation while CONSERVATIVE_PROOF is active. outer_at unconditionally selects the first kind20 row, which is emitted only for the authored main full_publication_plan Result. The code emits that main result before retaining root attributes, namespace-plan consumption and conservative parsing, and only afterward enters role2 and reaches its reserve/pending event.

Consequently the intended valid proof-only trace has outer_at BEFORE the proof pending_at. The assertion instead requires pending_at < outer_at for every faulted schedule. That condition is impossible for the adopted proof-only success case, even after D1 is fixed. Its position cannot be changed without changing the actual consumer order the contract preserves.

The cause/result ordering must be matched to the actual selected role's own completion/proof-return event, while also retaining the real global main-before-proof order. Main refusal and the later old-writer error still need their original main-result dominance checks. Do not delete the causal check, relabel the main event as a proof result, move product work or accept an unobserved proof outcome.

## Mechanism, thread gate and ABI assessed without further findings

The lower pilot keeps the real normal-dependency roots.try_reserve(1), bracketed by actual recorder/Vec/model/active-role/start/model_next/local/parent/len/capacity/request/occurrence observations. Native role envelopes use the actual authored and parsed models. The selected first recorder consumes its one-use permit on mismatch, so a later owner cannot become a replacement opportunity. The allocator records actual Layout within the authenticated extent and returns null once before existing header/System allocation. reserve_leave checks actual Err and unchanged empty storage, followed by a separate actual pending Allocation observation. No nth-allocation/Layout-only/backtrace/capacity-overflow/typed-pending substitute is used. Citations: L:948, L:959, L:968, T:425139, T:425152, T:425163, T:425185.

The thread gate precedes every new hook/allocator LocalKey access. Zero returns without pthread_self or TLS. Other threads compare actual pthread identity before try_with. The actual test thread initializes fixed TLS before publishing its identity, and Drop clears the atomic gate before restoring TLS and retiring the scope. The fixed Copy state,256rows/eight prior-role slots and nonallocating closures perform no formatting, heap collection, lock or pointer dereference in hooks. Bounds/mismatch/unwind paths latch failure. Actual compiler stack/code-generation behavior remains unverified. Citations: T:425090, T:425095, T:425100, T:425209, T:425234.

The preserved SDK declares pthread_self(void) and an opaque-pointer pthread_t, agreeing with the Rust opaque-pointer return and usize identity comparison on the selected aarch64 target. The content-pinned official valid-thread path uses direct existing TSD/register access and scalar signature validation. Its corruption abort is explicitly outside ordinary live-thread qualification. These are retrieved main-ref source contents and actual SDK declarations, not an authenticated installed-libpthread binary or portable theorem. Citations: P/DARWIN-PRIMARY/SDK/pthread.h:494, P/DARWIN-PRIMARY/SDK/sys/_pthread/_pthread_types.h:118, P/DARWIN-PRIMARY/src/pthread_tsd.c:439, P/DARWIN-PRIMARY/src/inline_internal.h:168, P/DARWIN-PRIMARY/libpthread/private/pthread/private.h:174, P/DARWIN-PRIMARY/xnu/libsyscall/os/tsd.h:149.

All five primitive link functions use matching usize parameters and no returned product decision, with explicit C ABI and no_mangle definitions. Actual linking remains pending. The profile selects only the existing normal regression integration binary, sharing custom cfg/check-cfg with its normal dependencies. It supplies no lib-unit symbol assumption, public feature/API, second allocator or new binary. Disabled-cfg semantic branches remain original, but warning applicability still requires the declared check-cfg and separate actual build evidence. Instrumented unarmed calls and fixed state copies/thread reads/literal scans have real costs. They confer no artifact identity, zero-cost, environmental OOM or universal allocation-recovery claim. Citations: P/UNISSUED-PROFILE.json:4, L:3, N:3, T:425113, T:425139, T:425201.

The four fresh public fixtures, exact147/359byte literals, public Added border witness, main/proof role distinctions, old error precedence and immutable receiver assertions are preserved as obligations. The main plan's pending namespace result and proof plan's unused outer-is_ok result remain distinct. The old border failure occurs after the intended Base reserve fault and before later consumers. No source observation fabricates a product error or output. D1 and D2 prevent this candidate from demonstrating the complete required four rows. No actual compiler or body has run.

## Categories and handback

Defects: 2. Smells: 0. Nitpicks: 0. Root owns new finding registration and remediation direction. This pass performs neither.

All application/compiler/discovery/body, exact backend request and actual thread/ABI/link applicability remain pending. Full165/M1/M2, other reserve owners/proof sites/retries/constructors/reference helpers, uninstrumented product/provider/API/Field/rich/foreign consumers, mutants/B4/HLD/formal all-drafts and every strict/full/Word/schema/installed/resource/CI/SemVer/F321/review/close gate remain. No actual source/Target/Root/canonical/shared/Git/HOME/custody mutation, cleanup or held-tree access occurred.

END. The sole review writer lease is ended and returns to Root without remediation or execution.
