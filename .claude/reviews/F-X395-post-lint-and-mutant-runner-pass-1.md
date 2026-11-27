# F-X395 post-lint source and mutant runner, independent pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

**Reviewed**: current Q1109 source capsule339c2d687f4a33a5be3f382326ec6e734924944ac99f7b9e9058e0ab9c25b8e8 with15members, recipes4 manifest dae81cb6684bdf0f090c57da875b24ddebf0bf4affcbc1f8da6e8ec547d2ec7d with33members, and runner2 manifest132c077ba0a926c2e595f82c93a9fe32752d15d47d4d1e99f2ca3bad0e252a70 with8members. Runner is237lines/13002bytes, SHA3d45b112acd4bec17b9759e694d511b67b9f8303775b9d423754f3073f52afee. All56 declared members were independently byte-counted and SHA-authenticated.

## Independence and scope

Reviewer is Codex agent /root/f398_repair6. I did not author F395 product source, Q1109 correction, recipes4 or runner2. Prior F395 read-only recipe assessment and independent naming-controller review are disclosed, along with separate F398 implementation/delivery work. The maintenance agent's suggested launch-window issue was treated as a hypothesis and verified directly against the complete current runner.

Read each exact packet HANDOVER before contents, current canonical Q1109 and qualification boundaries, full runner/request and source diff, selected source/guard/literal evidence, actual current product operands and relevant killer correspondence. Only this report was written. No runner/controller import or execution, fixture/test/Cargo/formatter replay, source correction, target/saved executable access, process query, cleanup, canonical/shared metadata or Git mutation occurred.

## Defects

### D1. A known returned child can bypass owned wait and lose its handle

`.claude/scratch/F-X395-ten-mutant-runner2-20261127/RUNNER.py:112-120`,:122-127,:149-150 and:198-199.

Popen assignment and the subsequent record.update are inside one launch try. If an interruption arrives after Popen has returned and assigned a real handle to child, but before or during the following update at113, the BaseException handler at117 labels the launch unknown, sets unresolved and raises. Control then bypasses both owned wait calls at122/127. The outer handler stores the interruption, raw files close and the receipt is written, then run raises at150. Its known child handle is only a local variable and is not retained in batch/state for recovery. The per-variant finally refuses restoration because unresolved is true at198.

This is distinct from a genuine launch call that never returns a handle. A definitely owned compiler/test child can continue after the runner exits, with no retained wait-capable handle and no completed restoration. Fail-closed lane reporting avoids a false success, but does not satisfy the promised owned-child wait/recovery or preserve the known-versus-unknown launch fact. No execution or simulated reproduction is claimed by this source proof.

Recommendation: keep genuine no-return launch uncertainty separate, and place every operation after obtaining the actual child handle, including record publication/update, inside the same bounded owned-child recovery path as wait. Preserve the original first cause, wait only that known child and retain the actual handle if recovery cannot resolve ownership. Do not restore or release the lane while unresolved. This needs a bounded discriminating interruption case at the post-Popen/pre-record-update boundary before a native grant. No broad process discovery or general framework is required.

## Q1109 source assessment

The lower document correction is mechanically equivalent within this finite scope. The same empty/local-jc/ParagraphProperties conditions are evaluated first, then the same optional owner lookup. False conditions never evaluate that lookup. None skips aliases/preflight. Some reaches the same ordered helper calls, borrowed namespace vector, error propagation and failed assignment. Combining the nested if-let into the condition does not change an owner, predicate or Source permission. The only additional formatter composition is the same is_word_element arguments on one line with the optional final argument comma removed. See `.claude/scratch/F-X395-Q1109-clippy-source1-20261127/FORWARD.diff:4-45` and the actual fixed `crates/rdocx-oxml/src/document.rs:4567-4594`.

I verified current document22b90dbc507ad65feb3c7215282a1806cd146e5b7b175a4ff4160a2ecbf89dba equals the retained fixed image and the complete source26/config7 maps match current worker bytes. Actual formatter/check0 retain their own receipts. Fresh affected strict Clippy remains pending and is not inferred from source equivalence or formatting.

## Recipe and evidence applicability

All ten current old/new literals are unique. I independently reconstructed every variant in memory, checked full bytes/hash, unique entire inverse and the exact corresponding26-member variant guard map. No variant was written or executed. Text/engine bases and their killer bodies remain the selected unchanged images. Q1109 changes only lower document source metadata in every baseline/variant map. M08/M09 engine faults remain exact, while M10 retains its explicit possible-survivor policy.

The four historical lower selected-body/production correspondences remain finite applicability evidence, not fresh lower execution or a universal pipeline claim. The actual current six-body positives retain their old source epoch and are reusable only under the accepted Q1109 mechanical equivalence. The packet explicitly preserves those limits. No kill follows from a failure to build or from byte equations.

## Remaining runner assessment

The ordinary noninterrupted path authenticates request/recipe identities and complete known images, constructs the actual cleared pinned child environment, reserves an exclusive attempt and direct exclusive raw files, and guards full26/config7 before commands. Successful Cargo build is required before exact positive catalogue and the sole named body. It retains raw outcomes for manual INT semantics and assigns no automatic kill. Actual one-test passes remain survivors with zero credit. Known variant restoration checks the complete inverse, atomically replaces only known bytes, verifies all inputs and stops on unresolved ownership or unexpected source. These reviewed paths do not close D1's post-launch recovery gap.

## Empty categories and qualification boundary

Smells:0. Nitpicks:0. Correctness/contract identified D1 only. Panics, OOXML, tests and structure produced no additional supported finding in the bounded affected-source and runner review. I did not manufacture extra metadata findings or convert explicitly pending runtime evidence into defects.

Runner2 is not ready for a native mutation grant until D1 is repaired and independently reviewed. Q1109 affected strict Clippy, actual ten-mutant outcomes, scoped completion, implementation/final acceptance, integration and all final sprint gates remain pending. Root owns finding registration and the distinct remediation phase. No fixes were made during this review.

END. Report-only worker395 lease released.
