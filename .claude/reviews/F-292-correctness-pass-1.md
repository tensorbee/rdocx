# F-292, correctness, pass 1

**Reviewed**: Working tree diff on `sprint/s99` over `efa13928e` (11 files changed, 4419 insertions, 37 deletions, 4456 lines touched).
**Verdict**: 6 defects, 4 smells, 3 nitpicks

## Defects

### D1, Rejecting an imported `w:tblPrChange` with an empty prior `w:tblPr` deletes the required `w:tblPr` child from `w:tbl`
`crates/rdocx/src/revision.rs:9768-9782`

`render_rejected_property_owner` omits the restored prior element whenever `prior_element.local` matches `"pPr" | "tblPr" | "trPr" | "tcPr"`, `retained` is empty, `element_has_attributes(prior)` is `false`, and the prior element is empty or whitespace-only. In ECMA-376 `CT_Tbl`, `w:tblPr` is required (`minOccurs="1"`) as the first child before `w:tblGrid`, which is why `render_ordinary` at `crates/rdocx/src/revision.rs:8350` already excludes `"tblPr"` from empty-shell removal.

Any Word-authored or imported table whose `w:tblPrChange` holds `<w:tblPr/>` with `xmlns:w` inherited from `<w:document>` (so `element_has_attributes(prior)` returns `false`) triggers this branch on `reject_all()` or `reject_revision_id()`. The rejection emits `<w:tbl><w:tblGrid>...</w:tblGrid>...</w:tbl>` with no `w:tblPr`, producing schema-invalid OOXML. The existing regression `s99_property_changes_restore_each_physical_owner` missed this only because `revise_story_properties` writes `<w:tblPr xmlns:w="..."/>`, where the local `xmlns:w` attribute makes `element_has_attributes(prior)` return `true`.

### D2, `move_tracked_content` publishes hyperlink-bearing paragraphs that `rdocx` can never resolve
`crates/rdocx/src/document.rs:63736-63762`, `crates/rdocx/src/document.rs:2427`, `crates/rdocx/src/revision.rs:3258-3269`, `crates/rdocx/src/revision.rs:5817-5839`, `crates/rdocx/src/revision.rs:7077-7091`

`move_tracked_content` checks `src_tree` for revisions, annotations, fields, drawings, and `sectPr`, but admits `<w:hyperlink>`. `build_moved_paragraph_xml` then delegates to `tracked_paragraph_children`, whose `paragraph_publication_frames` treats `w:hyperlink` as a frame and places `w:moveFrom` and `w:moveTo` inside `<w:hyperlink>` while leaving `<w:hyperlink>` as a direct child of `<w:p>`.

Both `paragraph_side` (`crates/rdocx/src/revision.rs:3258-3269`) and `qualified_paragraph_moves` (`crates/rdocx/src/revision.rs:5817-5839`) require every direct child of `<w:p>` other than `w:pPr` and the range start to carry `el.revision.is_some()`. Because `<w:hyperlink>` has `revision == None`, the authored move fails qualification, `malformed_move_stories` flags its story via the `rdocx-move-` range start, and every subsequent `accept_all()`, `reject_all()`, `accept_revision_id()`, or `reject_revision_id()` fails with `"unmatched or malformed move range cannot be resolved"`. Either refuse `w:hyperlink` atomically in `move_tracked_content` or qualify and collect move revisions inside admitted hyperlink frames consistently in `paragraph_side`.

### D3, Malformed `rdocx-move-` whole-paragraph moves bypass `malformed_move_stories` on paragraph-mark markers
`crates/rdocx/src/revision.rs:8242-8254`

In `render_selected_revision`, the guard that refuses unresolved moves in `malformed_move_stories` includes `&& !self.is_contextual_marker(index)`. Because `is_contextual_marker` (`crates/rdocx/src/revision.rs:10470-10477`) returns `true` for any marker whose parent is `w:rPr`, `<w:moveFrom/>` and `<w:moveTo/>` inside `w:pPr/w:rPr` skip the refusal check and return `Ok(Vec::new())` at `crates/rdocx/src/revision.rs:8277-8280`.

This triggers on two malformed inputs that should refuse atomically without mutation:
- An unmatched `rdocx-move-` whole-paragraph `moveFrom` half-pair (or duplicate `moveFromRangeEnd`) on an empty moved paragraph under `reject_all()`, or the symmetric unmatched `moveTo` empty paragraph under `accept_all()`.
- Any malformed `rdocx-move-` whole-paragraph move (even non-empty) when resolving only the paragraph-mark revision ID via `reject_revision_id(from_mark_id)` or `accept_revision_id(to_mark_id)`.

In both cases resolution succeeds, strips the paragraph-mark move revision, and leaves orphaned `moveFromRangeStart`/`moveFromRangeEnd` or `moveToRangeStart`/`moveToRangeEnd` markers in the document.

### D4, `StoryPropertyChange::Paragraph` silently hides a pending `w:numPr/w:ins` revision inside `w:pPrChange`
`crates/rdocx/src/document.rs:62596-62693`, `crates/rdocx/src/document.rs:2280-2290`

`StoryPropertyChange::Numbering` explicitly refuses when `current_ppr.numbering_revision.is_some() || !current_ppr.numbering_revision_xml.is_empty()` (`crates/rdocx/src/document.rs:62744-62750`). The `StoryPropertyChange::Paragraph` arm owns the same `w:pPr` and `w:numPr` subtree, but omits that check.

When a paragraph carries an imported `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins w:id="7" .../></w:numPr></w:pPr>` and the caller revises base paragraph properties (such as `jc`) with `StoryPropertyChange::Paragraph`, `prior_base_xml` (`crates/rdocx/src/document.rs:62638-62639`) moves the pending `<w:ins w:id="7"/>` inside `<w:pPrChange><w:pPr>` while `new_ppr` drops it from the live `<w:pPr>`. Revision `7` vanishes from `story_revisions()`, accepting the new `pPrChange` silently discards revision `7` while keeping the numbering, and rejecting it resurrects revision `7` as pending.

### D5, `move_tracked_runs` duplicates pending `w:rPrChange` and nested `mc:AlternateContent` drawings into both move sides
`crates/rdocx/src/document.rs:63512-63548`

`move_tracked_runs` checks only direct `run.children` (`crates/rdocx/src/document.rs:63518-63536`) for fields, reference owners, and drawings. It does not inspect descendants of each selected `<w:r>` for revision elements (such as `w:rPr/w:rPrChange`) or nested drawings, pictures, and objects (such as `w:drawing`, `w:pict`, or `w:object` inside `mc:AlternateContent`).

Calling `move_tracked_runs` on an ordinary direct run that already carries a pending `w:rPrChange` (for example after `revise_story_properties(..., StoryPropertyChange::Run { .. })`) or an alternate-content drawing copies the entire run verbatim into both `<w:moveFrom>` and `<w:moveTo>`. That duplicates the live `w:rPrChange` revision ID across two elements in the same part (inflating resolution counts and breaking unique-ID assumptions) and duplicates drawing/reference owners. Contrast `move_tracked_content` at `crates/rdocx/src/document.rs:63737-63762`, which inspects all descendants of `src_tree`.

### D6, `strip_para_id_attributes` corrupts XML when a moved paragraph carries a single-quoted attribute containing `"`
`crates/rdocx/src/document.rs:2355-2359`

When a paragraph moved by `move_tracked_content` carries `w14:paraId` or `w14:textId` alongside another attribute delimited by single quotes that contains a literal double quote (for example `x:label='say "hi"'`), `strip_para_id_attributes` sets `changed = true` and rewrites every retained attribute with `b"=\""`, `attr.value.as_ref()`, and `b'"'`. Because `quick_xml` keeps raw unescaped bytes from inside the single quotes in `attr.value`, the rewritten start tag becomes `x:label="say "hi""`, producing malformed XML on the `moveTo` paragraph. Decode and escape the attribute value or splice out only the removed attribute spans.

## Smells

### S1, Rust regressions omit promised A292-1 nested/layout checks, unrelated-header assertions, and author/date move-pair filtering
`crates/rdocx/tests/regression_test.rs:439925-440491`, `crates/rdocx/tests/regression_test.rs:440504`, `crates/rdocx/tests/regression_test.rs:440608`, `crates/rdocx/tests/regression_test.rs:440543-440643`, `crates/rdocx/src/revision.rs:2861-2885`

`A292-1` in `.claude/plans/F-292-design.md:69` calls for direct and nested owners and the renderer consumer, but `s99_property_changes_restore_each_physical_owner` tests no nested owner (such as a paragraph or run inside a table cell or a nested table) and asserts no layout or rendered view. In `s99_move_pairs_resolve_atomically_and_preserve_unrelated_story`, the fixture seeds `"unrelated-header"` (line 440504) and `"hdr-kept"` (line 440608) but never asserts that either header survived unchanged after pending, accepted, or rejected moves. In addition, the new `RevisionScope::Author` and `RevisionScope::DateRange` expansion branch at `crates/rdocx/src/revision.rs:2861-2885` has no test coverage.

### S2, Python tests omit destination `rPr`/`sectPr` preservation on paragraph copy, stale handle refusal, and per-kind extraneous kwarg checks
`crates/rdocx-py/tests/test_core.py:29630-29663`, `crates/rdocx-py/tests/test_core.py:29752-29779`

`.claude/plans/F-292-design.md:23` requires Python paragraph copy to preserve destination paragraph-mark `w:rPr` and `w:sectPr`, yet `p_dest` in `test_s99_property_revisions_cover_all_seven_families_and_arg_validation` has neither child. The Python tests verify foreign `SectionHandle` refusal but do not exercise stale `ContentLocation` or stale `SectionHandle` refusal after a prior mutation, and only `"paragraph"` is tested for extraneous keyword arguments (`crates/rdocx-py/src/document.rs:21828-21927` for `"run"`, `"row"`, `"cell"`, `"numbering"`, `"table"`, and `"section"` remain uncovered).

### S3, Tracked-move resolution setup is duplicated verbatim between main and related story renderers
`crates/rdocx/src/revision.rs:4230-4272`, `crates/rdocx/src/revision.rs:4829-4871`

The 43-line setup populating `completed_move_ranges`, `qualified_move_revisions`, `paragraph_moves`, and `malformed_move_stories` is duplicated verbatim in `Document::resolve_revisions_with_note_publication` and `render_with_source_ranges`. Extract one shared helper so main-body and related-story move resolution cannot drift when fixing D2 and D3.

### S4, `Paragraph` and `Numbering` duplicate prior-snapshot extraction and Python `revise_story_properties` clones the document three times per call
`crates/rdocx/src/document.rs:62630-62672`, `crates/rdocx/src/document.rs:62773-62815`, `crates/rdocx-py/src/document.rs:21973-21983`, `crates/rdocx/src/document.rs:62380`, `crates/rdocx/src/document.rs:62552`

The `Paragraph` and `Numbering` arms duplicate the same 43-line `pPr` snapshot and independent `rPr`/`sectPr` extraction logic, which contributed directly to `Paragraph` missing the `numbering_revision` guard (D4). On the Python path, `PyDocument::revise_story_properties`, `revise_story_properties_from`, and `revise_story_properties_inner` each call `clone_for_staging()`, cloning the full document three times per invocation.

## Nitpicks

- `crates/rdocx/src/document.rs:63012-63017`, `new_table_end` calls `candidate.story_item_source(loc)?` a second time and casts through `isize` instead of saving `xml.len()` before `xml.splice` and using checked arithmetic.
- `crates/rdocx/src/document.rs:2261-2271`, `normalize_rpr_formatting` clears `revision_xml` on both sides before comparing `new_ppr.rpr` to `current_ppr.rpr`, so a Rust paragraph payload that alters only `rpr.revision_xml` is silently ignored rather than refused.
- `crates/rdocx/src/revision.rs:2878-2883`, when a partial `RevisionScope::Author` or `RevisionScope::DateRange` match expands into `RevisionScope::Ids`, an unrelated imported revision in the same part that happens to reuse the same `w:id` under a different author or date would also be selected.

## Not found

- `panics`: No reachable `unwrap`, `expect`, out-of-bounds index/slice, or arithmetic overflow on untrusted OOXML input was found across the new code in `crates/rdocx/src/revision.rs`, `crates/rdocx/src/document.rs`, and `crates/rdocx-py/src/document.rs`.
- `hygiene`: `git status -uall` shows zero untracked files in the worktree, no editable `.so` remains in `crates/rdocx-py/python/rdocx/`, no new tests or helpers write to disk, and no ad hoc temp files were left by the current working tree. Pre-existing `.claude/scratch/F-292-progress.md` and `/tmp/rdocx-s99-f292` are retained sprint checkpoints and earlier evidence.
- `contract` (public surface and HLD prose): Rust public signatures and re-exports, Python `revise_story_properties` / `move_tracked_runs` / `move_tracked_content` signatures and `_rdocx.pyi` stubs, and scoped HLD updates (`docs/hld/08-rendering-spec.md`, `docs/hld/10-bindings-spec.md`, `docs/hld/12-testing-strategy.md`) match `.claude/plans/F-292-design.md`, with `docs/hld/02-scope-and-non-goals.md` appropriately left for integrator reconciliation at `/complete-feature`, and `python3 scripts/prose_check.py` passes with 0 violations on the modified HLD files. Execution and coverage gaps are recorded in D1 to D6 and S1 to S2.
- `structure` (new abstractions): No new traits, generics, `Box<dyn>`/`Arc<dyn>`, forwarding wrappers, feature flags, crates, or files were introduced. Structural duplication issues are recorded in S3 and S4.
