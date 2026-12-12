# F-X419, all, pass 1

**Reviewed**: working tree diff against `d0bf6e3e88d86f17f4860de017254cae60a063fd` (`18 files changed, 2687 insertions(+), 308 deletions(-)`) across all seven lenses (`correctness`, `contract`, `panics`, `ooxml`, `tests`, `structure`, `hygiene`)
**Verdict**: 3 defects, 2 smells, 0 nitpicks

## Defects

### D1, Removing `staged.to_xml()?` in revision resolution weakens serializability refusal
`crates/rdocx/src/revision.rs:2792`

Removing `staged.to_xml()?;` after `CT_Document::from_xml(&output)?` drops a fallible serialization guard before reopening. Downstream `Document::from_package_with_blocks` swallows `MainPartBlocks::serialize(...).ok()` into an optional proof, so an unserializable resolved document would no longer fail atomically at resolution time. Restore `staged.to_xml()?;` and update `docs/hld/03-architecture.md` accordingly.

### D2, Clean-paragraph predicates omit property extra/revision XML and equation candidates
`crates/rdocx/src/document.rs:11174`

`paragraph_is_clean_for_open_validation` (`crates/rdocx/src/document.rs:11174`) does not check `paragraph.properties` for `extra_xml`, `change`, `revision_xml`, `numbering_revision`, or `numbering_revision_xml`, nor `run.properties` for `extra_xml` or `revision_xml`. Likewise, `paragraph_may_contain_textbox` (`crates/rdocx/src/document.rs:11228`) does not treat `paragraph.equations` as a candidate requiring the raw-XML scan, and `anchor_comment_in_body` (`crates/rdocx/src/comments.rs:2204`) constructs a standalone `<w:document xmlns:w="...">` fragment without checking that `paragraph.properties` and `run.properties` have no `extra_xml` or `revision_xml` that could reference non-`w` prefixes. Tighten all three guards so only strictly clean paragraphs take the fast paths.

### D3, `refresh_plain_cell_fingerprint` does not verify table owner slot alignment
`crates/rdocx-py/src/document.rs:13205`

`refresh_plain_cell_fingerprint` locates `table_index` from `self.indexes.body_tables.get(table_ordinal)` without verifying `self.owners[table_index].body_slot == Some(body_slot)` as `try_local_plain_cell_edit` does at `crates/rdocx-py/src/document.rs:12329`. Add the same `body_slot` guard so an out-of-sync table ordinal falls back instead of updating a different slot's cell metadata.

## Smells

### S1, Unused `#[doc(hidden)] pub fn has_defined_table_style`
`crates/rdocx/src/document.rs:45957`

`Document::has_defined_table_style` has zero callers anywhere in the workspace. Remove the dead method so no speculative API surface remains.

### S2, Production `panic!` in `commit_direct_body_table_cell`
`crates/rdocx/src/document.rs:49897`

`commit_direct_body_table_cell` calls `panic!("qualified direct table changed kind")` in its `else` branch. Replace the unconditional panic with a safe `if let` check plus `debug_assert!`, avoiding a production panic site if an internal caller ever passes a non-table slot.

## Nitpicks

None.

## Not found

- `ooxml`: single-cell fingerprinting (`plain_cell_fingerprint`) serializes the exact `CT_Tc` XML and hashes it with the existing `structural_fingerprint`, preserving `<w:tcPr>` child index offsets and schema child order verbatim. `has_clean_main_namespaces` rejects default namespaces, body-level declarations, aliased Word prefixes and non-canonical serializer prefixes.
- `tests`: all new regression tests (`fx419_*`) live inside the existing integration test entrypoints (`crates/rdocx/tests/regression_test.rs` and `crates/rpptx/tests/integration.rs`), with no new files added under `tests/`.
- `hygiene`: `git status --short` shows only the expected modified tracked files, `.claude/scratch/` is empty, the temporary benchmark script has been deleted, and no `/tmp/fx419*` files remain.
