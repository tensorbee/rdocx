# F-X358 Q731 fixture diagnostic source pass 7

**Reviewed**: Independent affected diagnostic-only source assessment of `.claude/scratch/F-X358-q731-fixture-diagnostic-source-20261123`,13 members, against the fresh8-member actual fixture input. No implementation or fixture redesign review.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Diagnostic source assessment

The sole edit extends the existing NEW test assertion message with actual mode, returned error and counter values. All three names are already live in that assertion's lexical scope. Debug formatting borrows error and calls without moving them, retaining the subsequent error.to_string comparisons. The additional formatting is only diagnostic output for the existing assertion failure. It does not classify, replace or suppress the actual error or assign any counter. See fixed/document.rs:16729 within the candidate and SOURCE-PROOF.md:3.

The actual assertion expressions and expected tuple remain exactly the same. Fixture bytes, mode loop, real public formatter call, hook setup, error extraction, all later assertions and healthy/fallback completion requirements remain unchanged. No failed prerequisite is accepted, no frontier expectation is lowered, and no fake provider/Root/capture/work/model state is introduced. This is an appropriate narrow change to expose the actual earlier failure before proposing a replacement fixture.

The retained old failure shows selected helper/final-write/admission/close/old-Err counters all0 against required all1. Its mode0 fails before later modes run. The actual returned error was not printed by that assertion. The retained17-case summary is16 passed and1 failed. These facts establish failed fixture qualification, not late-error precedence, semantic RED or a known underlying cause. The proposed diagnostic message has not been executed here. No fixture admission or product failure classification follows until Root obtains the actual error output.

## Identity and exact protection

Authenticated candidate manifest SHA-256 `5a4a5ada350cdc03f8e8fbaee21b613cc2e745fe5ceea7087680ff6f5525ca86`, all13 members, fresh input manifest `a7f0a30415077a01f3a78e46ca05c7f47dc787bd5c8de8827af50a859c3efe5d` and all8 authority members before and after assessment. All8 directly pinned ordinary input members also authenticate, with no recursive path following.

The1663968-byte beforeimage SHA-256 `f9229783734b6e71326ee88644e772e08ba0223976cc7af7e4ea0eb5b7027e6d` exactly matches the supplied current run31 baseline. Independently applied the unique message substitution, reproduced the1664015-byte fixed image SHA-256 `6ad3dd4156118c08d51418c0379693cdf139c3c73f68d44ae9d892622e745cfb`, and applied its inverse to recover the complete original. Independently reproduced both full unified diffs, including headers. Every byte outside this one message is exact.

That full-file equation preserves all production code, assertion conditions, expected values, other16 new bodies and old1208/995/16 controls. It requires no new test-body census or implementation audit. Compared the full own5567 metadata,220 Rust/Cargo content and13 selected descriptor sets by path. Only document.rs size/hash/image changes, with its mode preserved. All219 other compiler rows and12 other selected descriptors remain exact. This is the supplied actual-epoch/virtual-recipe equation, not an actual-tree walk or another tree's identity.

Prior product gates, saved215/216 receipts and original run31 failure retain their own recorded source and outcomes. No later compile, lint, link, body pass or qualification is inferred from this source-only diagnostic repair.

## Read account and limits

Read the complete handoffs, ACK, source/read/protection/edit/inverse records, full differences, actual failed stdout/stderr and structured17-case summary. Semantically inspected only the named new test and its exact diagnostic context. Remaining D/source bytes were opaque identity and outside-edit protection data. Saved executable, target and actual-source paths stayed inert ordinary receipt text.

The source author's READ-ACCOUNT.md truthfully discloses a finite57-line context over-read into the existing factory/write body already examined in earlier source phases. It reports no callee following, source expansion or use of that over-read to broaden this diagnostic change. This disclosure is retained. It is not a new semantic grant, and this reviewer did not follow those extra body references for this affected pass.

No actual tree, target, executable, compiled artifact, Native/C++, archive, held worktree, controller/process/helper record, network, Cargo/Rust parser, compiler, formatter, test or runtime was accessed or run. No source/shared record/status/ID changed. Only this report is written.

Root owns actual application, compilation and the diagnostic rerun. The actual earlier error text and genuine late-fixture prerequisite remain pending. RED/GREEN, broader provider/funding/B3, Native, SemVer and formal/final gates remain open. Review END.
