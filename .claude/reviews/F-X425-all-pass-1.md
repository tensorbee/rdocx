# F-X425, all aspects, pass 1

**Reviewed**: `work/f-x425-codex` working diff at Base `6eed90f064512718571c1c75796aa2cd9f1a07f2`, one file and 19 inserted lines in HLD12.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, Word-save protocol drops the metadata comparison

`docs/hld/12-testing-strategy.md:5273`, `docs/hld/12-testing-strategy.md:5279`, `.claude/plans/F-X425-design.md:31`

The reporter contract requires metadata preservation through Word save and reopen. The new HLD procedure checks IDs, anchors and the parent edge for that case, then compares graphs and physical markers for the other two cases. It omits metadata from the Word-save comparison. In the retained two-comment pair, both comments have absent initials before the save and present empty initials afterwards. The nested moved and untouched pairs show the same absent-to-empty change. The protocol can credit the reporter case on its listed checks while overlooking the metadata change. Carry the metadata observation into the acceptance inventory and compare it before and after for the relevant moved and untouched cases. Q-S97-07 concerns the specified parent-edge changes. The outcome for metadata still needs explicit disposition under the approved contract. See `/private/tmp/rdocx-s962-moved-thread.doiUFS/native-comments.jsonl:1` through line 6.

Also retain the ID comparison separately from logical identity. Examining `word/comments.xml` in the two imported Word saves shows Ada and Ben keep IDs 0 and 1 in the moved save and receive 1 and 0 in the untouched save. Their own anchors and range/reference markers survive. The matched parent-edge changes therefore establish equality of those specific edges only. See `/private/tmp/rdocx-s962-moved-thread.doiUFS/native-comments.jsonl:7` through line 10 for the package digests.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- The exact local Python case checks live IDs, both destination anchors, parent ID and author/text after source removal, then IDs and anchors after a library reopen. The worker's recorded run has applicable crate source at this Base. It provides local coverage for A425-1. `crates/rdocx-py/tests/test_core.py:5221`, `.claude/scratch/F-X425-progress.md:5`.
- The F-X292 controls cover native original-operation ordering, sparse transitive descendants with an unrelated neighbor, and the imported full-range child. The retained CLI check covers thread output and reopen. No fresh Rust or CLI execution is claimed by this review. `crates/rdocx/src/comments.rs:7951`, `crates/rdocx/src/comments.rs:8179`, `crates/rdocx/src/comments.rs:8184`, `crates/rdocx-cli/tests/integration.rs:5414`, `docs/sprints/AS_BUILT.md:21954`.
- Independently rehashed the ten historical Word receipt packages and the packages in the retained SDK receipts. These are authentic historical artifacts. The reviewed plan requires applicable S97 Word and complete SDK Office 2019/2021 evidence or explicit adoption. In particular, the retained exact reporter pair includes the moved and saved files, and lacks a separate untouched reporter control. A425-1 through A425-4, Q-S97-07 and the integrated deterministic hash gate remain pending. `.claude/plans/F-X425-design.md:36`, `.claude/plans/F-X425-design.md:42`, `.claude/plans/F-X425-design.md:63`, `.claude/plans/F-X425-design.md:92`.

## Not found

No product correctness, panic, OOXML write-order, structure or hygiene findings. The only changed file contains qualification prose. The ignored worker progress record and retained native receipt directory are active evidence. No unrelated untracked worker files were reported.
