# F-X374, all, pass 1

**Reviewed**: working tree diff against `fbb9e039cf4e6db849326087d217991b5a4cc979`, 9 files changed, 2078 insertions(+), 219 deletions(-)
**Verdict**: 1 defect, 0 smells, 0 nitpicks

## Defects

### D1, generated sample outputs left on disk in worker worktree
`samples/`

Running `python3 scripts/hash_harness.py --check` inside the worker worktree generated 35 files totaling 17 MB under `samples/` (`contract.*`, `feature_showcase.*`, `invoice.*`, `letter.*`, `proposal.*`, `quote.*`, `report.*`). Although gitignored, these generated PDF, PNG, DOCX, HTML and Markdown artifacts remain on disk unnecessarily in the worker worktree and should be removed before completion to avoid host disk-space pressure.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: audited `FragmentImportCaller` routing across `Document::insert_document`, `Document::append`, `Document::append_with_break`, `Document::append_document_content` (`crates/rdocx/src/document.rs`), `import_fragment_content_with_state` and all three style planners plus `validate_fragment_identity_ownership` (`crates/rdocx/src/field.rs`), `validate_native_document_fragment_comments` and `inherit_fragment_comment_entry_context` (`crates/rdocx/src/comments.rs`), and the `Document::import_fragment` post-canonicalization target refresh (`crates/rdocx/src/document.rs`). No defects found.
- `contract`: public signatures (`insert_document`, `append`, `append_with_break`, `import_fragment`, `FragmentConflictPolicy` constructors and setters, Python `Document.insert_document`) are unchanged. Native insert effective-default/style-remapping policy, Native append destination-wins and mandatory bundle/style error priority, Native imported-cardinality admission with complete physical source-union proof, intentional Native selected-modern refusal separated from General F-X381 modern transport, and all five `## HLD impact` files (`03-architecture.md`, `04-opc-and-packaging.md`, `10-bindings-spec.md`, `12-testing-strategy.md`, `14-development-backlog.md`) match `.claude/plans/F-X374-design.md`. No shared sprint trackers were modified.
- `panics`: no unchecked `unwrap`, slice indexing or arithmetic overflow on untrusted input in added production code. All new validation paths return `Result<()>`. Pre-existing `expect` invariants on initialized comment models and finite namespace-scope search remain sound.
- `ooxml`: schema child order, namespace declarations, resolved `mc:Ignorable` grants on normal and extended comment entries, and post-canonicalization relationship ID consistency (`hash_harness: 49 entries match`) are preserved.
- `tests`: eight discriminating `fx374_*` regression tests in `crates/rdocx/tests/regression_test.rs` and one unit test in `crates/rdocx/src/comments.rs` exercise all three Native entry points across comments, multi-level replies, footnotes, endnotes, pictures, hyperlinks, selected headers and footers, imported cardinalities versus General strict refusal, modern-comment refusals versus unrelated-modern and General positives, unselected-header markers, missing notes, style/numbering/empty/priority contracts, inherited `mc:Ignorable` context versus opaque root refusal, and unsaved destination header/image relationship consistency. All new tests construct fixtures strictly in memory with zero temp files written to disk, and zero new files were added under `tests/`.
- `structure`: no new crate, module, file, trait, generic parameter, `Box<dyn>`, forwarding wrapper or feature flag introduced. The single private `FragmentImportCaller` enum has three variants matching the three live callers (`General`, `NativeInsert`, `NativeAppend`).
