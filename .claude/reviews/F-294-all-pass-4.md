# F-294, all aspects, pass 4

**Reviewed**: Working diff on `work/f-294-codex` at `6cd12e4ab2c95d7915ecb86d7cc6cfa984cc55ab`. Twelve files, 1,556 insertions and 106 deletions. Diff SHA-256 `32bb113fecd4d80e6de329fa974aef171fbce4cfd3ad68dd8602db7ff9fccdde`.

**Implementer**: Codex, F-294 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, sorting checked peers hides a crossing within one permission partition

`crates/rdocx/src/comments.rs:520`

The comparison partitions checked endpoints at each permission marker and sorts their identities within the partition. Two peer starts can swap on the same side of a permission without changing that comparison. Their ends may be in another paragraph, where the replacement does not change their corresponding order. The checked inventory still uses one LIFO order across the kinds at `crates/rdocx/src/comments.rs:640`.

I reproduced this through the exact installed pass 4 wheel on an ordinary unprotected package. The first paragraph contained bookmark start, comment start and permission start. The next contained permission end, comment end and bookmark end. Checked authoring accepted the source. The setter accepted both an empty and a nonempty replacement and published comment start, bookmark start and permission start while keeping the original far ends. After save and reopen, an unrelated checked edit refused because the identities cross. A positive source whose comment and bookmark starts already match the writer's order stays valid for both replacements. Preserve the checked endpoint sequence in paragraphs with a permission endpoint, or refuse the unsupported reorder atomically. Keep the permission-free behavior separate.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- The actual output comparison at `crates/rdocx/src/paragraph.rs:1173` fixes the specific previous D2 examples because peers no longer move across a permission boundary. The exact regression and installed reducers cover both mixed bookmark nests, disjoint order, crossings with comment and proofing endpoints in adjacent paragraphs, empty and nonempty replacements, and unchanged checked authoring after refusal. The compatible containing comment remains a positive. The new D2 discriminator keeps peers on one side and changes their own order.
- D1 remains resolved. The common qualified path, active revision header policy, stale owner and physical extent validation, and opaque-first controls are unchanged. The installed opaque reducer confirms ordinary ID allocation and unrelated operation compatibility.
- The three exact named Rust tests, five adjacent owner and protection tests, affected Clippy and the installed runtime and typing witness passed. The independent expanded probe used wheel SHA-256 `660bc2dabd2c5973bc0183d6280888a5515fe6de63de372658aefbdc4ec9b98c`.
- Exact source-bound replay retained all three A294-2 input hashes. The independently observed Word read-only, forms and nonmatching named-principal results remain applicable, as does the separate recorded native dual-principal observation. Final integration and delivery gates remain separate.

## Not found

- **Correctness and contract.** No other issue identified in the reviewed qualified marker routes or original opaque, geometry and settings boundaries.
- **Panics and OOXML.** No newly reachable panic or independent namespace issue found. D2 concerns preserved endpoint order in serialized OOXML.
- **Tests and structure.** The new cases cover the previous cross-boundary failure. Peers within a checked partition need their own discriminator.
- **Hygiene.** The only untracked worktree entries before this review were the previous required review files. The inspected temporary receipts support the active implementation and native gates.
