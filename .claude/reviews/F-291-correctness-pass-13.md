# F-291, correctness, pass 13

**Reviewed**: `work/f-291-codex` working diff against `1cf4896c59e1b4fc27ea015085b29bd14bd0de1e`. Eight files, 1,364 insertions and 54 deletions. SHA-256 `2217418b5d127407d62ba84b3fd0132b813cde628e5f40c417c317d4c60facfe`.
**Reviewer**: Codex, independent review agent.
**Verdict**: FAIL. One defect, zero smells, zero nitpicks.

## Defects

### D2, selected grid resolution discards unmodeled XML events

`crates/rdocx/src/revision.rs:2277`, `crates/rdocx/src/revision.rs:2305`, `crates/rdocx/src/revision.rs:2429`, `crates/rdocx/src/revision.rs:7278`, `crates/rdocx/src/revision.rs:7367`, `.claude/plans/F-291-design.md:61`.

The shared typed proof closes the copied-row case, including qualified and foreign unknown children. Imported grid history still earns group authority using widths, attributes and named element children alone. That leaves raw XML events in the active grid and history wrapper outside the proof. Reject replaces the whole active grid with its prior snapshot. Accept removes the history wrapper.

I changed one part in memory using the pass-13 regenerated `tracked-for-accept.docx` and exact installed wheel `eef77f02fd7d0bc6edd7ee2962121b289ed40b1c6dccb95f1192d43caf971bfc`. In two independent runs I inserted an XML comment or a processing instruction immediately after the active outer `w:tblGrid` opening tag. Ordinary save retained each token byte for byte. All six revision IDs, 0 through 5, remained selectable. Rejecting ID 0 reported six resolutions and the saved token disappeared in both runs. A third run put a comment inside `w:tblGridChange` before its prior grid. Ordinary save retained it and accepting ID 0 reported six resolutions and dropped it. A fourth run put a comment in active `w:tcPr` before its history. That correctly left the grid unqualified, selecting ID 0 resolved zero revisions, and the token survived.

The admitted resolution surface needs a custody check for opaque raw events wherever grid acceptance or rejection retires bytes. The unmodified native cases should remain qualified. A rejected qualification must keep the unmodeled event intact, including if an unrelated operation resolves independently.

## Prior findings and evidence

- D1 resolved. The shared structural check now covers directly competing table properties. The exact regression and installed probe show authoring refusal with stable bytes, imported grid selection returning zero, and separate authority for the ordinary table-property revision. `crates/rdocx/src/revision.rs:2237`, `crates/rdocx/tests/regression_test.rs:436966`.
- D2 copied-row case resolved. Authoring and both imported copies use the same qualified residual proof, including modeled ownership and captured source. The installed probe reports writer refusal and byte-stable opaque import selection for both Word and foreign unknown children. The grid and grid history have the remaining gap above. `crates/rdocx/src/revision.rs:2105`, `crates/rdocx/src/revision.rs:2203`, `crates/rdocx/src/revision.rs:2488`.
- D3 resolved. The installed test imports the public exception and uses story-scoped locations for both copies. It verifies exact stability after each checked tracked edit refuses and proves both ordinary scalar edits survive their respective resolutions. `crates/rdocx-py/tests/test_core.py:29010`, `crates/rdocx-py/tests/test_core.py:29091`.
- Exact recorded results were three named Rust regressions passed, package Clippy passed, one installed Python runtime test passed and installed mypy passed. The regenerated tracked accept and reject input digest `2b53ecf4a02d284cb5a2537f64113dde50f94158964ab2272e430765622a4437` matches between both copies and binds the existing native evidence. The twelve imported selected cases each resolve six joined revisions and record accepted widths `[700, 400, 1900]` or rejected widths `[1100, 1900]`. Receipts are in `/private/tmp/rdocx-s99-f291-grid/`. The integrated sprint gates remain separate.
- No additional correctness finding in the checked structural overlap, selected owner, scalar editing or binding path. Worktree status showed only the reviewed product changes and the preceding review. The in-memory probes created no fixture files.
