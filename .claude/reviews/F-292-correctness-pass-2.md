# F-292, correctness, pass 2

**Reviewed**: Working tree diff on `sprint/s99` over `efa13928e` (12 files changed, 4915 insertions, 55 deletions, 4970 lines touched).
**Verdict**: 4 defects, 0 smells, 2 nitpicks

## Pass 1 verification

All Pass 1 defects (D1 to D6) and smells (S1 to S4) are resolved in the current working tree:

- D1 resolved at `crates/rdocx/src/revision.rs:9736-9746` (`"tblPr"` excluded from empty-shell removal) with regression coverage at `crates/rdocx/tests/regression_test.rs:440512-440529`.
- D2 resolved at `crates/rdocx/src/document.rs:63787-63788` (`"fldSimple"` and `"hyperlink"` refused in `move_tracked_content`) with regression coverage at `crates/rdocx/tests/regression_test.rs:441255-441269`.
- D3 resolved at `crates/rdocx/src/revision.rs:8210-8221` (malformed move refusal now applies to paragraph-mark `moveFrom`/`moveTo` markers) with regression coverage at `crates/rdocx/tests/regression_test.rs:441405-441469`.
- D4 resolved at `crates/rdocx/src/document.rs:62698-62704` (`StoryPropertyChange::Paragraph` refuses pending `w:numPr/w:ins`) with regression coverage at `crates/rdocx/tests/regression_test.rs:440484-440510`.
- D5 resolved at `crates/rdocx/src/document.rs:63539-63568` (`move_tracked_runs` scans all descendants of each selected run) with regression coverage at `crates/rdocx/tests/regression_test.rs:441271-441356`.
- D6 resolved at `crates/rdocx/src/document.rs:2355-2364` (`strip_para_id_attributes` decodes and escapes every retained attribute) with regression coverage at `crates/rdocx/tests/regression_test.rs:440836-440875`.
- S1 resolved at `crates/rdocx/tests/regression_test.rs:440531-440611`, `440665-440748`, and `440803-440834` (nested cell owner with deterministic layout assertions, unrelated-header preservation assertions, and author/date move expansion tests).
- S2 resolved at `crates/rdocx-py/tests/test_core.py:29630-29866` (per-kind kwarg validation across all seven kinds, destination `rPr`/`sectPr` custody on Python paragraph copy, and stale `ContentLocation`/`SectionHandle` refusal).
- S3 resolved at `crates/rdocx/src/revision.rs:2974-3024`, `4282`, and `4839` (`populate_move_state` shared helper).
- S4 resolved at `crates/rdocx/src/document.rs:2380-2431`, `62436`, `62461`, and `crates/rdocx-py/src/document.rs:21973` (`extract_paragraph_property_custody` shared helper and single `clone_for_staging()` per call).

## Defects

### D7, `has_move_range_overlap` always returns `Ok(false)` for `StoryKind::TableCell` stories, permitting overlapping move ranges inside table cells
`crates/rdocx/src/revision.rs:2727-2780`, `crates/rdocx/src/document.rs:63588`, `crates/rdocx/src/document.rs:63641`, `crates/rdocx/src/document.rs:63746-63747`

`has_move_range_overlap` resolves `story` by binary-searching `story_start` (`owner.full.start`) and then populates `stories[index]` only for `"body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"`. When `move_tracked_runs` or `move_tracked_content` runs in a `StoryKind::TableCell` story, `owner.full.start` is the `<w:tc>` element (`crates/rdocx/src/document.rs:18556-18562`), so `story` is the `<w:tc>` node index while every descendant inside the cell receives `stories[index] == Some(enclosing_body_or_header_index)`. Line `2755` (`if stories[index] != Some(story)`) therefore skips every move range endpoint inside the table cell, and line `2752` (`if element.start < story_start || element.end > story_end`) also skips any enclosing move range in the surrounding story that spans across the table.

Authoring a second overlapping `move_tracked_runs` or `move_tracked_content` inside a table cell (or inside a cell enclosed by a pending body move range) succeeds instead of refusing atomically, emitting intersecting move ranges that cause `qualified_tracked_move_pairs` to mark the story malformed and break subsequent `accept_all()` and `reject_all()`. Resolve `story` through `self.owning_story_root(owner_idx)` and scan `self.elements[story].start..self.elements[story].end` so overlap detection uses the same revision story root as `qualified_tracked_move_pairs`.

### D8, `revise_story_properties` allows `Paragraph`, `Numbering`, and `Run` revisions on a pending whole-paragraph move, poisoning move resolution
`crates/rdocx/src/document.rs:62659-62749`, `crates/rdocx/src/document.rs:62779-62869`, `crates/rdocx/src/document.rs:62888-62944`, `crates/rdocx/src/revision.rs:3290-3294`, `crates/rdocx/src/revision.rs:3322-3330`, `crates/rdocx/src/revision.rs:5780`

`StoryPropertyChange::Paragraph`, `StoryPropertyChange::Numbering`, and `StoryPropertyChange::Run` check `check_tracked_owner_is_editable` (which checks only full-grid copy rows and locked content controls), but do not check whether the target paragraph participates in a pending whole-paragraph move or whether the target run sits inside a pending `w:moveTo` wrapper.

Calling `move_tracked_content` on a paragraph and then calling `revise_story_properties` with `Paragraph`, `Numbering`, or `Run` on either the `moveFrom` or `moveTo` paragraph publishes a `w:pPrChange` or nested `w:rPrChange` into that moved paragraph. On resolution, `paragraph_side` disqualifies any moved paragraph containing `w:pPrChange` (`crates/rdocx/src/revision.rs:3292`) or any unexpected nested revision (`crates/rdocx/src/revision.rs:3325-3328`), and `qualified_paragraph_moves` rejects `w:pPrChange` (`crates/rdocx/src/revision.rs:5780`) and unselected nested revisions (`crates/rdocx/src/revision.rs:5837`). `populate_move_state` then flags the story in `malformed_move_stories`, making subsequent `accept_all()`, `reject_all()`, `accept_revision_id()`, and `reject_revision_id()` fail permanently with `"unmatched or malformed move range cannot be resolved"`. Refuse `Paragraph`, `Numbering`, and `Run` property revisions atomically when the target paragraph overlaps a pending move range or carries a pending paragraph-mark `moveFrom`/`moveTo` revision (and for `Run`, when the run sits inside a pending `moveTo` wrapper).

### D9, `move_tracked_content` writes schema-invalid `CT_ParaRPr` child order when moving a paragraph that already has paragraph-mark `w:rPr` formatting
`crates/rdocx/src/document.rs:2447`, `crates/rdocx/src/document.rs:2956-2963`

`build_moved_paragraph_xml` (`crates/rdocx/src/document.rs:2447`) delegates paragraph-mark `w:moveFrom` and `w:moveTo` insertion to `tracked_structural_mark`. When the moved paragraph's `<w:pPr>` already contains a `<w:rPr>` with formatting children (for example `<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>`), `tracked_structural_edit` (`crates/rdocx/src/document.rs:2956-2963`) sets `boundary` to `tracked_word_children(tree, parent, "rPrChange").first().map_or(parent.close_start, |child| child.start)` and inserts `<w:moveFrom .../>` and `<w:moveTo .../>` at `parent.close_start`, after `<w:b/>`.

In ECMA-376 Part 1 section 17.3.1.29 `CT_ParaRPr`, `EG_ParaRPrTrackChanges` (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`) must appear first inside `w:pPr/w:rPr`, before `EG_RPrBase` formatting children (as documented at `crates/rdocx-oxml/src/run_properties.rs:2022` and enforced on rejection at `crates/rdocx/src/revision.rs:9660`). Emitting `<w:pPr><w:rPr><w:b/><w:moveFrom .../></w:rPr></w:pPr>` violates `xsd:sequence` child order and fails Open XML SDK validation. Insert paragraph-mark track-change markers at `parent.open_end` (first child of `w:pPr/w:rPr`).

### D10, `docs/hld/02-scope-and-non-goals.md` overclaims `Layout`/`Render` on `DOCX-042` and `Python` on `DOCX-059`
`docs/hld/02-scope-and-non-goals.md:240-244`, `docs/hld/02-scope-and-non-goals.md:309`, `docs/hld/02-scope-and-non-goals.md:325-327`

`DOCX-042` ("bookmarks, paired ranges, and annotations", line `309`) promotes `Layout` and `Render` from `P | P` to `Y | Y`, even though F-292 makes no comment or annotation layout or rendering changes and `DOCX-060` ("comments, replies, people, and modern metadata", line `327`) keeps `Layout: P | Render: P`. In addition, `DOCX-059` ("property revisions and move ranges", line `326`) sets `Python` to `Y` even though its own boundary notes `boundary:Python property copies read same-document checked handles`. Under the matrix legend (`docs/hld/02-scope-and-non-goals.md:243`, "`B` means the binding deliberately exposes only a narrower boundary") and the sibling convention on `DOCX-058` (line `325`, `Python: B` with `boundary:Python structural payloads use checked same-document handles`), Python cannot pass arbitrary typed property payloads directly and therefore exposes a narrower boundary `B`. Keep `DOCX-042` at `Layout: P | Render: P` and `DOCX-059` at `Python: B`.

## Smells

Zero smells found.

## Nitpicks

- `crates/rdocx-py/tests/test_core.py:29703,29853`, `pytest.raises((ValueError, Exception))` is redundant because `ValueError` subclasses `Exception`, and catching bare `Exception` masks unexpected errors. Assert the concrete expected exception type (`RdocxError` or `ValueError`).
- `crates/rdocx/src/revision.rs:2878-2883`, retained from Pass 1: when a partial `RevisionScope::Author` or `RevisionScope::DateRange` match expands into `RevisionScope::Ids`, an unrelated imported revision in the same part reusing the same `w:id` under a different author or date would also be selected.

## Not found

- `panics`: No reachable `unwrap`, `expect`, out-of-bounds index or slice, or arithmetic overflow on untrusted OOXML input was found across the diff.
- `structure`: No new traits, generics, `Box<dyn>`/`Arc<dyn>`, forwarding wrappers, feature flags, crates, or files were introduced, and Pass 1 duplication smells S3 and S4 are resolved.
- `hygiene`: `git status -uall` shows no new untracked files other than `.claude/reviews/F-292-correctness-pass-1.md`, no editable `.so` remains in `crates/rdocx-py/python/rdocx/`, and no new tests or helpers write to disk.
- `tests`: Pass 1 coverage gaps S1 and S2 are closed. New regression coverage should accompany the fixes for D7, D8, and D9 in Pass 3.
