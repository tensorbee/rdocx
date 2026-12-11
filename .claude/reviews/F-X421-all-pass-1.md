# F-X421, all, pass 1

**Reviewed**: working tree diff against `812f0ce256c7fe01eca71a69bd5946e9d2582461` (`4 files changed, 1821 insertions(+), 12 deletions(-)`: `crates/rdocx/src/comparison.rs`, `crates/rdocx/tests/regression_test.rs`, `docs/hld/03-architecture.md`, `docs/hld/12-testing-strategy.md`)
**Verdict**: 2 defects, 2 smells, 0 nitpicks

## Defects

### D1, Matched generated bookmark remap can collide with a fixed bookmark in edited
`crates/rdocx/src/comparison.rs:10268`

In `reconcile_renumbered_generated_bookmarks`, matched generated bookmarks map `rec.id -> target.id` and `rec.name -> target.name` without checking whether `target.id` or `target.name` is already occupied by a fixed (non-remapped) bookmark in `edited`, such as a custom user bookmark or a related-part bookmark sharing an ID with an original `_Toc` bookmark. When `edited` holds a fixed bookmark with ID `1` alongside shifted `_Toc` bookmarks (`Alpha` at ID `2` matching original `Alpha` at ID `1`), mapping `2 -> 1` creates two bookmarks with ID `1` in `edited`. Track `fixed_edit_ids` and `fixed_edit_names` separately and refuse or bypass any target that collides with a fixed bookmark in `edited`.

### D2, Matched footnote remap can collide with a fixed unreferenced or special owner in edited
`crates/rdocx/src/comparison.rs:10607`

In `reconcile_shifted_footnote_ids`, matched referenced footnotes map `note.id -> orig_id` without checking whether `orig_id` is already occupied by a fixed (unreferenced or special) `<w:footnote>` owner in `edited`'s `word/footnotes.xml`. If `edited` contains an unreferenced footnote at `id="1"` alongside a shifted referenced footnote at `id="2"` matching original `id="1"`, mapping `2 -> 1` produces duplicate `w:id="1"` owners in `edited`'s `word/footnotes.xml`. Check `fixed_edit_ids` before applying the remap and bail out cleanly if any matched target ID is already occupied by a fixed owner in `edited`.

## Smells

### S1, Unnecessary change to `compare_body_impl` move branch
`crates/rdocx/src/comparison.rs:17961`

Adding `carried.original.contains(&left)` and `carried.edited.contains(&right)` at `crates/rdocx/src/comparison.rs:17961` and `crates/rdocx/src/comparison.rs:17969` widens the `whole_paragraph` move path outside F-X421's bounded input-reconciliation scope and is not needed for A1, A2 or A3. Revert those two lines so the diff stays strictly confined to the approved reconciliation contract.

### S2, Missing regression assertions for fixed-owner collision guards and anchor-text shift fallback
`crates/rdocx/tests/regression_test.rs:429805`

`fx421_compare_handles_renumbered_toc_bookmarks` and `fx421_compare_handles_shifted_footnote_ids` do not yet exercise D1/D2 fixed-owner collision cases (a custom bookmark or unused footnote in `edited` occupying the target original ID) or Pass 2 anchor-paragraph matching when an existing footnote's text is edited at the same time its ID shifts. Add focused assertions for those boundaries inside the two existing `fx421_*` tests.

## Nitpicks

None.

## Not found

- `panics`: checked all new helpers (`apply_byte_edits`, `word_attribute_value_span`, `lcs_pairs`, `extract_subtree_visible_text`, `rewrite_bookmark_tokens_in_raw`, `reconcile_renumbered_generated_bookmarks`, `reconcile_shifted_footnote_ids`, `ordered_referenced_normal_notes`). There is no `unwrap`, `expect`, unchecked indexing or unchecked arithmetic on untrusted XML input, and tree traversal is iterative.
- `ooxml`: simultaneous byte-span splicing preserves namespace prefixes, aliases, quote styles, attribute ordering, XML entity escapes and unmodeled XML verbatim without altering schema child order.
- `structure`: no new traits, generics, wrapper types, feature flags, crates or modules introduced.
- `hygiene`: `git status --short` shows only the four expected tracked files, `.claude/scratch/` is empty, and all new tests run purely in memory without creating temporary files on disk.
