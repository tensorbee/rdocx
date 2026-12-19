# F-295, correctness, pass 1

**Reviewed**: `work/f-295-codex` working diff against `fa24adff2c3aea85fb7bf7a9419c14dc5a90cba7`. Nine files, 828 insertions and 62 deletions, SHA-256 `4770ee002186c850a2633d18fed4e01198b9e4373ff0c9ad92733a07c986629f`.
**Reviewer**: Codex, independent review agent.
**Verdict**: FAIL. Three defects, zero smells, zero nitpicks.

## Defects

### D1, case-equivalent inbound relationships lose their comment companion target

`crates/rdocx/src/comparison.rs:391`, `crates/rdocx/src/comparison.rs:617`, `crates/oxml-opc/src/package.rs:1200`, `.claude/plans/F-295-design.md:62`.

Comment companion replacement scans retained inbound edges using string equality on their resolved spellings. The package resolves case-equivalent part names, so replacing a selected part can delete bytes that an unrelated edge still owns.

On exact installed wheel `c09bfb37e544c2e046ce817497db9be4b41159880c7561701bf3915b83935b96`, I compared an original people part at `annotations/people-base.xml` with an edited people part at `annotations/people-edited.xml`. The original also had an unrelated main-document edge to `annotations/People-Base.xml`, which names its existing physical part. Comparison published with no diagnostic. Pending and accepted output retained that unrelated edge but removed the part it resolved to. Using the byte-identical lowercase target on that edge correctly refused and preserved the input bytes. A positive control with no second edge accepted the new identity and rejected to the original. Use the package's part identity throughout custody checks and orphan removal.

### D2, version-2 reject can overwrite a newly owned unrelated descendant part

`crates/rdocx/src/comparison.rs:354`, `crates/rdocx/src/comparison.rs:657`, `crates/rdocx/src/comparison.rs:2984`, `crates/rdocx/src/revision.rs:4403`, `.claude/plans/F-295-design.md:62`.

Version 2 checks call-time collisions on comment graph roots but recursively writes descendants by stored name. The forward comparison remaps its selected target graph. Rejection applies the original snapshot without an equivalent check against the current destination graph.

In the exact installed build, I compared a people part with its own ordinary XML child `word/annotation-profile.xml` to an edited people part without that child. Pending comparison retired the orphaned original child. I reopened the pending packet after adding a different unrelated XML part at the freed path with its own main-document relationship. Reject All returned one and overwrote the unrelated bytes with the original people child, without changing the unrelated relationship. Preserve the later owner by atomically refusing the collision or remapping the selected version-2 child and its edge before publication. The version-1 compatibility path stays distinct.

### D3, explicitly spelled default geometry suppresses valid row and cell formatting revisions

`crates/rdocx/src/comparison.rs:29839`, `crates/rdocx/src/comparison.rs:30242`, `crates/rdocx/src/comparison.rs:31188`, `.claude/plans/F-295-design.md:61`.

The new row and cell property paths compare raw optional geometry fields. An explicit zero leading grid offset has the same placement as absence, and a span of one has the same placement as absence. The resulting formatting diagnostic suppresses the whole row or cell revision despite unchanged physical geometry.

In the exact installed build an unchanged one-column table with edited row no-split and cell bottom alignment emitted two revisions and accepted both. Adding only `w:gridBefore w:val="0"` to the edited row emitted one revision and a formatting diagnostic. Accept kept bottom alignment but lost no-split. Adding only `w:gridSpan w:val="1"` to the edited cell in the matched case caused the mirror result and lost bottom alignment. Use the same normalized placement semantics as the table grid policy while distinguishing genuine occupancy and merge changes.

## Verified controls and pending gates

- The three A295 regression paths and adjacent ordinary controls passed in the ten-test Rust run. The eleven installed cases, strict installed typing, four CLI integration cases and affected strict Clippy passed. The CLI property comparison produced two revisions and no diagnostics, and both resolved views had the expected property values. The local no-op, source immutability and width ignore controls remain applicable to their tested cases. `/private/tmp/rdocx-s99-f295/rust-final.log:9`, `/private/tmp/rdocx-s99-f295/python-final.log:1`, `/private/tmp/rdocx-s99-f295/cli-property.log:1`.
- The existing version-1 replay produced the same accepted and rejected package digests on the Base and current installed builds and kept its original people identity. Version 2 has independent positives for physically relocated comment companions, exact accepted and original DateUtc and people values, and metadata-only ignore preserving original bytes. Those positives do not exercise the ownership collisions above. `crates/rdocx-py/tests/test_core.py:29983`, `/private/tmp/rdocx-s99-f295/legacy-v1-base.log:1`, `/private/tmp/rdocx-s99-f295/legacy-v1-final.log:1`.
- Verified the exact pending library row and cell Word input SHA-256 `7ed0f321789db3ec7e25a5aeddf94c6a1d662696ec3604ba6f82f8e8fa261e6b`, and the saved Word output hashes `a56d3576e36a9e9af1fd7f5925da0bcf09ca1c85b104c0708c1797e6e0166bf9` and `f77b6b8780d2c99dd5694f09735baab6dd14a71bb5ca12b7da9ea6344b800ce0`. The recorded projections agree with their library counterparts for row no-split, cell alignment, stable text and no remaining history in both directions. This evidence is bounded to the observed pair. Final integrated verification and the S113 original-reporter evidence for issues 430 and 453 remain pending. `/private/tmp/rdocx-s99-f295/row-cell-word-resolution.json:1`, `.claude/plans/F-295-design.md:53`.
- The live diff matched the frozen patch and passed `git diff --check`. Independent probes used in-memory packages. No other finding in the examined ordinary scope.
