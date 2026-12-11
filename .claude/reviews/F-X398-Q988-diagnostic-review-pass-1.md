# F-X398 Q988 passive diagnostic review, pass 1

Verdict: 0 defects, 0 smells, 0 nitpicks. This approves the bounded observation proposal only. The candidate is unapplied, uncompiled and unrun. No producer repair or new acceptance result follows.

## Authenticated proposal and live source

Authenticated all10 ordinary members of active398 `F-X398-Q988-diagnostic-source1-20261125`, manifest `038904fed1de6f291c271342d266d49a7b3b24fd2788d37b859a47596364fd5c`. Read the complete forward/inverse diffs, before/fixed whole source, HANDOVER, configuration, proposed batch and strip proof. Baseline is `507e407ec3cdcb783190fea386395f6cd98b1da50c9f68dfe01672e2a765b7e7`. Candidate is `f276187ed27e96551e6329d4bb8f4cdafe0bffdf8337cd3ee9bb6bef07cc8b52`. All10 live baseline source pins still match. Candidate pins differ only for comparison.rs. No source was installed by this reviewer.

Independently checked all six distinct marked span ranges and hashes, removed them in reverse physical order, and reproduced the ENTIRE baseline file byte-for-byte. Forward apply-check and inverse reverse-apply-check both return0 against the live baseline without application. This establishes exact removal and restoration content, not permission to leave a temporary block in shipping source.

## Actual label, gating and lifecycle

The new parent-module thread-local at immutable fixed-comparison.rs:65-71 is cfg(test), private and const-initialized to Cell<Option<bool>>::None. Cell holds a Copy value and supplies no source owner, namespace fact, group selection or product parameter. The two uses inside the existing cfg(test) comparison::tests module at:27681-27689 set Some(deleted) from the actual helper argument before the two existing calls, then clear it after successful capture. Both original call expressions and unwraps are unchanged. The normal expected capture panic aborts that test invocation before clearing, with no added catch or continuation. No persistent cross-test or production lifecycle is introduced.

Each print is independently cfg(test) and requires the exact libtest thread name, explicit F398_Q988_DIAGNOSTICS=1, and a present caller phase. A Some(false) phase remains observable for insertion, so the gate does not silently omit the successful control. The baseline failure stderr already identifies the same exact thread name used by the proposed selector. Normal unflagged test execution emits no diagnostic records, and non-test builds exclude the static and observation blocks. Other threads or an unset label also emit nothing. Actual runtime must still establish which proposed observations were reached.

## Borrowed producer operands and unchanged failure

Before-overlay and after-overlay blocks at fixed-comparison.rs:20123-20142 and:20173-20192 borrow the xml String already produced by the real paragraph writer and existing overlay loop. They log both the callee deleted parameter and the actual caller label. They add no paragraph_xml, parser, getter, namespace planner, selection, owner lookup or normalization call. They neither replace nor take ownership of the String. Current writer errors still propagate before any later capture, with no substitute producer invocation.

The final matcher block at fixed-comparison.rs:19596-19613 executes inside the ORIGINAL unmatched-member condition. It borrows existing source/staged strings, actual parent frames, already-computed run vectors, cursors and completed groups. It does not recompute their contents. WholeRunGroup already derives Debug at baseline comparison.rs:19427-19432, and its fields are ranges and vectors of ranges. Namespace bindings and strings use their existing Debug implementations. The formatting introduces no model callback or additional source operation.

The original condition and Err remain at fixed-comparison.rs:19595 and:19614-19616. No scanner extent, source assignment, tuple, cursor, comparison, acceptance condition, return or current child bytes change. The source-proved conversion and group mismatch from cause pass1 remain hypotheses to join with actual operands, rather than facts manufactured by diagnostic selection.

## Configuration, execution and exact restore obligations

CONFIG records the pinned native Cargo, unique398codex target, locked/offline/jobs2 protocol and stack8388608. It clears all14 standing compiler/profile/diagnostic variables. The additional F398_Q988_DIAGNOSTICS value is explicitly1 for BODY only and is explicitly cleared in other stages. BATCH requires independent review and Root permission before exact candidate application or execution. It proposes a fresh current Native LIB, one positive exact catalogue and only the unchanged group body with nocapture and one test thread. A Root-required CHECK may precede those stages. Compilation or discovery failures cannot fall through to an older binary.

The unchanged body is expected to retain its prior shared-insertion success and shared-deletion unmatched-member failure. That expected101 is observation evidence, not qualified shared deletion, semantic RED or feature acceptance. Missing captures stay missing. Later split/zero/public-held/raw-root branches remain unvisited unless actual execution reaches them, which the current unchanged first failure does not predict.

On every exit restore the entire baseline comparison file, verify all10 baseline source pins, and release the compiler lane before extended analysis. Preserve the candidate, exact inverse and actual raw runtime separately. No saved historical executable may be queried or reused directly. Source10 and actual per-stage environment/configuration joins must be recorded. The plan and original data remain unchanged, with no integration overlay, Source permission, public API, HLD or namespace behavior added.

Defects: 0. Smells: 0. Nitpicks: 0. End of this diagnostic review pass. No worker progress, source, runtime, Cargo, artifact or target was modified or executed.
