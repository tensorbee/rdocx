# F-293, correctness, pass 2

**Reviewed**: `work/f-293-codex` working diff against `9a9b29236aab3a6d14534b1a591455b886df3faf`. Fourteen files, 2,491 insertions and 671 deletions, SHA-256 `29801c616b28bdd82ec4d467ca4efac78d1e96eca150876e242645e699a0c132`.
**Reviewer**: Codex, independent review agent.
**Verdict**: FAIL. Two defects, zero smells, zero nitpicks.

## Defects

### D1, resolution replaces a dangling imported CommentEx relationship with a guessed root

`crates/rdocx/src/comments.rs:3464`, `crates/rdocx/src/comments.rs:3479`, `crates/rdocx/src/comments.rs:3510`, `crates/rdocx/src/comments.rs:5862`, `.claude/plans/F-293-design.md:88`.

Duplicate definition and CommentEx-row cases from pass 1 now refuse. Resolution still allows a missing target behind the qualified commentsExtended relationship solely because the route passes `may_publish_missing_part = true`. It does not distinguish an in-memory reserved target from a genuinely dangling imported edge. With no imported CommentEx model, the path treats the selected definition as a standalone root and writes a new extension.

On exact wheel `baf855029445b35e19fc771e78b3aa55e9e68762714401de2120cedbe2499546`, I authored an ordinary modern root and reply. I removed only `word/commentsExtended.xml` from the packet, leaving its relationship and all other companion data. Reopen admitted the packet. Resolving the reply returned true, changed the saved package and created a done CommentEx row for the reply without its parent. Resolving the root separately also published. Retain the real legacy positive in which the extension relationship is absent and the in-memory reserved target positive. The legacy upgrade test removes the extension bytes and their relationship. `crates/rdocx/src/comments.rs:12966`.

### D2, terminal comment edits proceed with an ambiguous people association for the edited author

`crates/rdocx/src/comments.rs:3277`, `crates/rdocx/src/comments.rs:6301`, `crates/rdocx/src/comments.rs:6352`, `crates/rdocx/src/comments.rs:6423`, `.claude/plans/F-293-design.md:39`, `.claude/plans/F-293-design.md:90`.

The terminal paragraph publisher checks comment, CommentEx and durable-ID linkage. It does not check the edited definition's exact-author people association before publishing. Under A293-5, the changed thread's people association must be retained as a qualified join and ambiguous graph ownership must refuse atomically.

On the exact installed wheel, I opened a two-author modern package with two qualified people rows for the edited root's author, each carrying a different user ID. The public identity getter refused that author as ambiguous. Appending to the root still changed its terminal paragraph ID from `00000001` to `00000003` and published the companion rebind while leaving the ambiguous people bytes intact. A matched positive with the duplicate confined to the unrelated author's row also published while preserving those exact unrelated bytes and the edited root's original identity. Keep that unrelated-author behavior. The paragraph and picture routes share the same publisher. `crates/rdocx/src/document.rs:30808`.

## Verified controls and remaining evidence

- The worker plan is byte-identical to the approved amendment at `8aa1658300ad3cb56e8b1459cd259ed40484ef74`, SHA-256 `5d30f9ea1c1eb6ea83de573af4fd66a7de306840e259d9613d751d2bd0b86600`. Q-S99-06 and Q-S99-07 are now approved implementation obligations.
- A293-4's three Native operations preserve the selected root and reply, resolution, anchors, date and UTC value, compatible people identity and selected opaque row. The scoped control starts with occupied destination durable IDs and ends with four distinct durable IDs and the two original destination joins still exact. It excludes the unrelated source author, preserves the unrelated destination identity, and proves a conflicting identity refuses without changing destination bytes or publishing a break. The implementation retains prior Native physical-owner checks, reuses selected modern-row transport and limits the people merge to Native. `crates/rdocx/src/field.rs:10846`, `crates/rdocx/src/comments.rs:1791`, `crates/rdocx/tests/regression_test.rs:439149`.
- The A293-5 positive controls preserve each durable ID, both root and reply links, resolution, timestamp and exact extensible and people bytes through the paragraph and drawing changes. The drawing is verified through its actual relationship and media bytes after reopen. A duplicate selected ID row refuses and legacy edit controls still pass. `crates/rdocx/tests/regression_test.rs:439313`.
- The recorded semantic RED covers the earlier D1 cases and both amended routes. The exact affected regression run recorded 108 passed. Six focused units, 56 installed runtime cases, installed strict typing and affected strict Clippy passed. The source-built terminal edit specimen SHA-256 is `a790b2ce8d2d043c1b14a9cdaa7c78ca7cc38311d76d3d7ed1bacb24a16b5dd2`. It still needs independent Word qualification. The prior Word root and reply observation and its people normalization remain applicable to the earlier witness. Full suite, final integrated reopen and Word, harness, WASM and publication checks remain due. `/private/tmp/rdocx-s99-f293-pass1/regression-final.log:1`, `/private/tmp/rdocx-s99-f293-pass1/final-python.log:1`, `.claude/plans/F-293-design.md:80`.
- The frozen diff passed `git diff --check`. The independent probes ran in memory and created no fixture files. No further finding in the examined binding or scoped hygiene paths.
