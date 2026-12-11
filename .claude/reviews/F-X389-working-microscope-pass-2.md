# F-X389, working microscope, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** Q1135 and Q1136 are resolved in the source. Their required successor native and strict Clippy results remain unrun. This pass reviews changed source and its bounded execution protocol, without claiming those results.

## Scope and identity

This independent remediation pass follows the full implementation review `.claude/reviews/F-X389-working-microscope-pass-1.md`, SHA-256 `81a6640aae46ce17db14834076d8aad12de70b88ca3bf802d7a55cffc2c96d55`. The reviewer authored no F389 implementation or remediation. The inherited correctness, contract, panic, OOXML, test and structure assessment remains applicable subject to the exact changes examined here.

HANDOVER was read before each packet. Source packet manifest `33d72de5c9c27a45e698454f2c8a76dddf227c97161e4ec954790ed5441e029b` authenticates all 17 payloads. Native17 preparation manifest `380b530546b8cb2e4f2d7f2f8b2bf94be299358a072e3eb7d580be1517a31064` authenticates all three payloads. All payload sizes and hashes were independently checked.

Comparison changes from `3df49d5aa6056469a4df31231a31b2652baf458a6a9ab5c6f2bafb25d9f26756` to `4bed3ced9fb60f027e3287cb44f7804194d887a3f1c94ec5901e05a5272596a1`. The complete diff contains three hunks, four added and three removed lines. Only the structural helper and observer body change. Semantic and complete forward/inverse diffs were independently compared with their full before/after images. The semantic image equals the final image. Both formatting diffs are empty, so no token-changing formatting claim is needed.

The 1,136,456-byte production prefix retains SHA-256 `7c7c117a4e2c81bb43ca373f07773c330648981ba890c7f62fea9ebac5bf98ff`. Revision retains `57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2`. All live 35 source/configuration and 221 tracked Rust/build roles match the packet's successor guards. Other production, HLD five, test bodies and fixtures remain unchanged. The sole plan has only the bounded Q1135/Q1136 dispositions appended. No public API, source-authority rule, fixture, suppression or shipping construct was added.

## Affected assessment

At `crates/rdocx/src/comparison.rs:44994`, the function-local `LocatedStructuralOwner` alias names exactly the existing tuple `(usize, Vec<usize>, Option<usize>, Vec<usize>)`. At `crates/rdocx/src/comparison.rs:44998`, the closure result uses that concrete alias. All tuple values, ownership, optional position, collection order and caller destructuring remain unchanged. This resolves the source cause of Q1135 without introducing a wrapper or generic abstraction.

At `crates/rdocx/src/comparison.rs:49154` and `crates/rdocx/src/comparison.rs:49226`, `std::slice::from_ref` supplies one Range with the exact previous start/end operands. The temporary Range remains borrowed through its call expression. Neither expression becomes a collection of offsets. Accept, selected IDs, the inside-deleted-leaf and whole-preceding-run identities, and the exact refusal assertions remain unchanged. This resolves the source cause of Q1136 without weakening the observer negatives.

The actual nested/typed lifecycle consumer at `crates/rdocx/src/comparison.rs:46264` calls the final-window helper at `crates/rdocx/src/comparison.rs:46479`. That helper calls the changed structural roster at `crates/rdocx/src/comparison.rs:45636` and `crates/rdocx/src/comparison.rs:45644`. Thus the requested body exercises the aliased result through real source/destination structural custody. It is not an unused-helper compilation check. The observer body at `crates/rdocx/src/comparison.rs:49041` exercises both changed singleton slice arguments alongside its positive and negative owner/scope controls.

No new correctness, contract, panic, OOXML, test or structure issue was found in these changes or their callers. No unchanged acceptance obligation from the full pass is discharged by this narrow review.

## Actual mutation evidence applicability

The full pass independently authenticated and classified the actual fourteen original mutations at the immutable 3df comparison epoch. This successor does not execute or reclassify a new mutation campaign. All fourteen product operators and their deciding source predicates remain semantically unchanged. Thirteen deciding bodies are byte-identical. M11 uses the observer body whose two range expressions retain the exact singleton operands and whose deciding Reject assertion is unchanged. The local tuple alias likewise changes no structural predicate or fixture.

The prior fourteen meaningful semantic observations therefore remain applicable as historical evidence to this source-only remediation. M08 still proves the specifically declared exact first-error difference, not unsafe Field admission. M09 still proves both raw Results changing from baseline Err to Ok after all sixteen premises and both plain lifecycles, with only its original isolated guard disabled. Neither the campaign's immutable zero-automatic-credit records nor any prior raw result was rewritten. No fresh kill execution or successor runtime result is claimed.

## Native17 protocol assessment

Prepared runner SHA-256 is `2ab92016964e06aba56d79c270299ae0186dda849a8d939b1a5b2ae9699443f8`. The full runner and request were read as ordinary text. No runner or native command was executed in this review.

The bounded sequence is fresh library compilation, the exact nested/typed structural lifecycle body, the exact observer body and the same cached scoped all-targets/all-features strict Clippy command. Cargo uses the required pinned toolchain, locked/offline mode, two jobs, stack setting and owned F389 target. Existing positive exact catalogues remain applicable because both selector names, test attributes and admission configuration are unchanged. The fresh Cargo library artifact supplies the actual executable used for both exact single-body commands.

The runner checks exact 35+221 inputs before and after each child, records direct stdout/stderr hashes and started/waited receipts, and checks artifact identity across body execution. A failed compile, source/build drift, artifact mismatch or launch/wait exception stops qualification. A waited body 101 remains a recorded semantic failure while permitting the other independently requested control and Clippy to expose remaining diagnostics. Exact body success requires both the selected test's success line and the one-pass/zero-failure summary. Clippy qualification requires its own waited zero exit with unchanged guards. Aggregate success requires all four commands and no unqualified stage. This provides no automatic mutation credit and makes no source changes.

## Categories and remaining work

Defects: 0. Smells: 0. Nitpicks: 0.

The actual failed scoped Clippy epoch remains retained. Source inspection supports both fixes, but a successful successor Clippy exit is pending. Native17's fresh compile and two affected bodies are also pending separate integrator execution authorization. Scoped completion, metadata, structured preparation, integration and all installed/native Word/schema/hash/final sprint riders listed in pass 1 remain pending under the normal workflow.

END. Only this report was written. The worker report lease is released to the integrator. No remediation or execution occurred in this pass.
