# F-X320, Write story editor items without redundant namespace declarations

**Status**: completed
**Sprint**: S96.1
**Size**: M (resized from S by the INT under the Q-F320-2 decision, applied at approval)
**Depends on**: none
**Test gate**: regression

Draft revision 5 of 2026-11-14. It answers design contract pass 4 (`DESIGN/F-X320-design-contract-pass-4.md`, sha256 dd5f9473, 0 defects, 1 smell, 4 nitpicks) and the INT's ruling on its smell, and folds in the F-X331 Word fact so `extras.py` changes once. Pass 4 closed D1 and confirmed the writer-rank placement over twelve producer root orders. The product prototype, its mutants and its evidence are unchanged from revision 4. Revision 4 is kept as `DESIGN/F-X320-design.rev4.md` (sha256 6ce6c375) with its pass 3 finding table, revision 3 as `F-X320-design.rev3.md` (a39719af), revision 2 as `.rev2.md` (a692d48c) and revision 1 as `.rev1.md` (693631b1).

| Finding | Where answered | How |
|---|---|---|
| S1 | A9c, Word session extra, Q-F320-6, `DESIGN/F-X322-step10-draft.md` | The INT ruled that a user-operated open replaces F-X279b's CUA-controlled open, because the user operates Word in this session, and that the user must also record what Word shows. Step 10 now has the user answer three fixed questions about the comment pane in `word-16.115/extras/fx320-word-observation.txt`, written from a template by one Terminal command, and `extras.py` records the file's text and answers. A9c states the replacement and its reason |
| N1 | Word session extra | A docx beside the repair marker is now `ambiguous_repair: true` and `authenticated: false` in its own record |
| N2 | Word session extra | `matches_input` compares by content and thread position, not by comment or paragraph id. A thread is resolved when its root is done. A reply's own done flag and own range are recorded and not compared. A renumbered save and a save that marks the reply done both match, where revision 4's id-keyed comparison reads both as mismatches |
| N3 | `DESIGN/F-X322-step10-draft.md` | The pane opens with "Comments at the right of the ribbon, or Review, then Show Comments" |
| N4 | Pins, A9d | Re-pinned at 87e1958c: `regression_test.rs` 995e5b2f, A9d's test at `:405654`. The A9d edit applies by content (`DESIGN/proto/a9d-regression-test.diff`, giving `regression_test.f320r5.rs`) |
| F-X331 fold | Word session extra | For F-X331 A11, the `fx329` kind records `body_bookmark_paragraphs`, each bookmark start's body paragraph by document-order index, with its text and whether the start is inside it, parsed with ElementTree. The draft's regex (`s961-f331-f333-design-1/word-fixtures/F-X331-word-step-draft.md`, read only) reports index 1 where a self-closing `<w:p/>` precedes `item` and the answer is 2, and nothing for a body-level start |

Revision 4's finding table, for pass 3, is in `F-X320-design.rev4.md`.

Pins: canonical `sprint/s96.1` at 87e1958c. Since b4cfc02f it integrated F-X330 and F-X332, approved F-X329 (95da7d53) and claimed it (87e1958c). Of the crates, only `rdocx-html` and `crates/rdocx/tests/regression_test.rs` moved: `regression_test.rs` is 995e5b2f, with 451 F-X330 test lines inserted at `:404136`, so A9d's test moves from `:405203` to `:405654` and `body_and_text_box_assets_do_not_depend_on_operation_order` stays at `:5030`. `document.rs` 1cea5d93, `field.rs` 85c4d0b7, `comments.rs` 141a8038, `integration_test.rs` a244bdbd, `rdocx-oxml/src/document.rs` 27d5427f and `text.rs` 893dc32e are unchanged, so every other citation holds. The revision 4 evidence below ran at b4cfc02f, whose crate sources equal these apart from the F-X330 tests. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1` (`DESIGN`). Revision 4 ran in two `git archive b4cfc02f` exports, `/private/tmp/s961-f320-329-r4-export` and `/private/tmp/s961-f320-329-r4-v-export`, each with its own target, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`, removed with `rm -r` after the runs (`DESIGN/logs/cleanup.txt`). Probes: `DESIGN/probes/probe_f320.rs`, `probe_f320_r2.rs`, `probe_f320_r3_order.rs` (the A20 fixture and, new in revision 4, the two cross pairs), `probe_f320_r4_vfirst.rs` (A20 and the pairs on the producer-order variant), `probe_f320_r4_tab.rs` (the delimiter and producer-order legs of A21) and `probe_f320_r2_comment.rs` (the F-148 candidate), appended to `crates/rdocx/src/document.rs` as lib test modules. Revision 4 logs: prototype `r5-f320-proto.log`, its mutants `r5-f320-mutant-*.log` (`r5-f320-mutant-shas.txt`), the candidate `r5-f320-comment-proto.log`, whole binaries `r5-f320-proto-regression-full.log` and `r5-f320-proto-integration-full.log`, full lib `r5-f320-proto-lib-full.log` and harness `r5-f320-proto-hash-harness.log`. The first draft (`document.f320r4.rs`, now M15) on the tracked fixture `r4-f320-proto.log`, with revision 3 `r4-f320-r3.log`, the predecessor `r4-f320-base.log` and the revision 3 mutants rebased onto the draft `r4-f320-mutant-*.log`, and on the variant `r4-f320-vfirst-<side>.log` for the draft, revision 3, M12 and the predecessor. Revision 3 and 2 logs hold for every leg revision 4 does not change. The prototype is `DESIGN/proto/document.f320r5.rs` (42185364), with the test-only `integration_test.f320r2.rs` (bcd0c35a, A9b), `regression_test.f320r3.rs` (02decec4, A9d) and `comments.f320r2.rs` (793ce2d3, A9c), and mutants `DESIGN/proto/mutants320r2/`, `mutants320r3/` and `mutants320r5/`. The prototype is evidence only and is not a product change.

## Problem

A story editor that rewrites or adds a block item places a fragment whose root carries every binding of the writer's document root, and nothing drops the declarations its position already binds. Three placement shapes in `crates/rdocx/src/document.rs` share the cause:

1. **Replacement through `replace_story_content`** (`:37728-37800`). `ContentFragment::paragraph` (`:1697-1700`) serializes inside a fresh `CT_Document` and closes the item with the writer root's bindings (`serialize_content_fragment`, `:16443-16460`). Both splice sites (`:37779-37794`) close again with the item scope (`close_content_fragment_namespaces`, `:16375`, which only adds) and splice.
2. **Replacement outside it.** `insert_story_run_staged` (`:34024-34047`) and `anchor_story_range` (`:34049-34211`) serialize the edited paragraph the same way and splice it with the same closure. `replace_scoped_candidate` (`:52272`) splices a paragraph from `ScopedWordOperation::replace_block_with_literal_input` that redeclares `xmlns:w`. `bind_building_block_placeholder` (`:33696-33737`) closes the original control with the full item scope and splices it back.
3. **Insertion through `insert_story_fragment`** (`:16872-16912`). Every insert route reaches it: `append_fragment_to_story` (`:35994`), `insert_picture_candidate` (`:36457`), `insert_content` (`:40140`), `insert_html_fragment` (`:40216`), `import_fragment` (`:40292`), `clone_content` (`:40376`), and `template_require_cell_paragraph` (`:53372`) with a bare `<w:p/>`. It splices the fragment as given.

Observed on the predecessor (`r2-f320-base-run3.log`, `f320-base-run3.log`), each on the F-X286 P1 input (main part 864 bytes, 3035726d) unless named, cell (0,0,0,0):

| Leg | Route | Saved part, predecessor |
|---|---|---|
| P1 story | `edit_story_paragraph` to `F286 direct cell changed` | 1180, d63e1705, against the writer's 878, 4cf86b7c |
| A2 | the same edit to `F286 again` on the 1180-byte part | 1166, 6c89c81b |
| Body, table | body item 0 edit, unchanged `edit_story_table` | 1173 4011ac21, 1166 d73a48b3 |
| Paired | text box paragraph in `mc:AlternateContent` | 3690, 6f968044, two `<w:p xmlns` |
| Runs | `insert_field` at run 1, `create_footnote_at`, `create_endnote_at`, `insert_picture_with_options_at` | 1231 5cd55c23, 1260 4571c668, 1258 f8814754, 2059 7025f4a3 |
| Ranges | `add_story_bookmark` over runs 0 to 1, `add_story_proofing_range`, `move_story_range` of that bookmark to cell (0,0,1,0) | 1233 0751ec5b, 1230 79231894, 1233 596e6a86 |
| Scoped | `try_replace_text_at` `first` to `FIRST` | 935, b2c461e4, `<w:p xmlns:w=...>` |
| Inserts | `insert_content` at the cell end, `add_hyperlink_to_story`, `insert_picture_to_story`, `import_fragment` of one and of two paragraphs | 1207 da61e6bb, 1364 0749b527, 2070 37606cbe, 1207 96045176, 1558 9cd08f8f (two items with four declarations each) |
| Header HTML | `insert_html_fragment` at the end of a header story | header part 676, 9a720426 |
| Placeholder | `bind_building_block_placeholder` on a block control placed before the P1 table | 1814, 853189e9, `<w:sdt xmlns:mc=...>` |

The output is valid and reopens. It is not what the writer saves. Three tracked tests pin the predecessor bytes: `document::tests::fx286_related_checked_reference_keeps_literal_cell_source` (`:58192`), `document::tests::issue437_qualified_foreign_extension_keeps_opaque_source_scope` (`:59992`), and Python `test_fx286_related_paragraph_text_uses_checked_cell_publication` (`crates/rdocx-py/tests/test_core.py:25463`). A fourth depends on them by accident: `content_control_create_round_trips_each_placement` (`crates/rdocx/tests/integration_test.rs:27971`) asserts `!block.contains("w:sdt><w:sdt")` to rule out a nested control, and the substring only failed to match the control's own `<w:sdt><w:sdtPr` because the predecessor's control carried declarations. On the prototype it fails on a correct, unnested control (`r2-f320-proto-controls-integration.log`). A fifth is a native evidence pin: `comments::tests::word_comment_candidate_is_bound_to_recorded_sha` (`crates/rdocx/src/comments.rs:8030`) binds the F-148 Word comment candidate to `WORD_COMMENT_CANDIDATE_SHA256` (`:7148`, 03ca23e6), the bytes Word 16.114.4 (`WORD_VERSION`, `WORD_BUILD`, `:7146-7147`) opened without repair. The candidate's commented body paragraph is written by `add_comment` through the anchor path and carries the four declarations. On the prototype only `word/document.xml` changes, the paragraph loses them, and the package hash becomes 1189834a (`r2-f320-comment-base.log`, `r2-f320-comment-proto.log`, parts under `r2-f320-comment-<side>/`).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, the generic story content mutation paragraph, lines 420 to 433.
- `docs/hld/04-opc-and-packaging.md`, the cross-document block fragments paragraph, lines 2217 to 2223, "Local namespace declarations and unrelated destination XML survive insertion."
- `docs/hld/04-opc-and-packaging.md`, lines 2520 to 2523, the standalone fragment rule, unchanged.
- `docs/hld/04-opc-and-packaging.md`, lines 2810 to 2813, "Matching current global bindings suppress redundant raw-root closure."
- `CLAUDE.md`, Domain conventions, "Prefix-tolerant on read, fixed prefix on write."
- `docs/hld/14-development-backlog.md`, F-X320, lines 9450 to 9458.

## Approach

Only `crates/rdocx/src/document.rs` changes, plus the pinned tests. The prototype diff is `DESIGN/proto/f320r5-proto.diff` (6ae40fba, against `document.base.rs`). Revision 3's is `f320r3-proto.diff` (0d86a859), and `f320r3-to-r5.diff` (7875199b) holds only the Approach 5 change between them.

### 1. The scope scanner also returns the parent scope

As revision 1. `story_namespace_scope_at` (`:15415`) keeps its signature and result. Its loop moves into `story_namespace_frames_at(xml, offset) -> Result<(BTreeMap<String, String>, Option<BTreeMap<String, String>>)>`, which returns the scope the element at `offset` inherits, moved out with `pop`, and the scope its own declarations give it. The FX237 and a9 counters stay in the loop. The 90 existing callers are unchanged.

### 2. One strip rule, for every top-level element of a fragment

```rust
/// Drop, from the start tag of each top-level element of `fragment`, every
/// declaration that repeats a binding `parent` already holds. A dropped
/// declaration binds its prefix to the URI already in scope there, so no name
/// in the fragment resolves differently.
fn strip_inherited_fragment_declarations(
    fragment: &[u8],
    parent: &BTreeMap<String, String>,
) -> Result<Vec<u8>>
```

It maps `parent` to `(xmlns or xmlns:prefix, URI)` pairs, finds the offset of each depth-0 start or empty tag with a `quick_xml::Reader`, and in reverse order replaces the tail at each offset with `strip_marker_root_namespace_declarations` (`:4152`) of that tail, which edits only the first start tag. Declarations below a top-level element are never touched.

```rust
/// Bind `fragment` for the element it replaces at `offset` in `xml`: close it
/// with the item scope, then drop what the parent already binds.
fn place_content_fragment_namespaces(xml: &[u8], offset: usize, fragment: &[u8]) -> Result<Vec<u8>> {
    let (inherited, changed) = story_namespace_frames_at(xml, offset)?;
    let closed = close_content_fragment_namespaces(fragment, changed.as_ref().unwrap_or(&inherited))?;
    strip_inherited_fragment_declarations(&closed, &inherited)
}
```

Both are private, placed before `reject_section_owning_content_fragment` (`:16423`).

### 3. Replacements use the placement helper

- `replace_story_content`, both splice sites, as revision 1.
- `insert_story_run_staged`: `place_content_fragment_namespaces(&xml, item.full.start, &replacement)?` in place of the closure at `:34044`.
- `anchor_story_range`: inside the reverse edit loop, `place_content_fragment_namespaces(&updated, span.start, &xml)?` in place of the scope and closure at `:34198-34200`.
- `bind_building_block_placeholder`: `let updated = place_content_fragment_namespaces(&xml, item.full.start, &updated)?;` before the splice at `:33733`.
- `replace_scoped_candidate`: the replacement from `replace_block_with_literal_input` is already closed. Each splice, the single one and each paired edit, first takes `let (parent, _) = story_namespace_frames_at(&xml, start)?;` and applies `strip_inherited_fragment_declarations(&raw, &parent)?`.

### 4. Insertions strip against the owner scope

At the top of `insert_story_fragment`:

```rust
// The inserted items become children of the owner, so declarations that
// repeat the owner's own scope are dropped from their start tags.
let parent = story_namespace_scope_at(source, owner.full.start)?;
let fragment = strip_inherited_fragment_declarations(&fragment, &parent)?;
```

The owner's effective scope is exactly what its new children inherit. Every insert route reaches this one function, so no route-level change is needed. A self-closing owner is expanded afterwards as before.

### 5. In the main part, strip against the writer's root bindings too

Pass 2 D1 showed that a placement stripped against the scope at the moment of the edit depends on edit order. The writer's main-part root always binds `r`, `mc` and `wp` (`CT_Document::root_start`, `rdocx-oxml/src/document.rs:14690-14719`), but a part kept as source keeps its producer root until a later edit makes the writer re-serialize it. On the `f255_story_document` fixture, whose root binds only `w`, `r`, `v` and `x`, a text box picture placed first kept `xmlns:mc` and `xmlns:wp` inside the retained `w:pict` run, the next edit re-rooted the part with `mc` and `wp`, and the retained run kept its now redundant declarations. Placed after a body edit, the same paragraph was stripped. The saved parts differed, 3058 against 3211 bytes in pass 2 (`r3-f320-order-r2proto.log` on this fixture: 2946 against 3099).

A constant and three private functions in `document.rs`, beside the placement helpers:

```rust
/// The bindings `CT_Document::root_start` emits on every main-part root.
const WRITER_ROOT_BINDINGS: [(&str, &str); 3] = [("r", R_NS), ("mc", MC_NS), ("wp", WP_NS)];

/// For a main part (root `document` in the Word namespace), the writer root
/// bindings whose prefix the root does not declare. Empty for a related part.
fn writer_root_guarantee(xml: &[u8]) -> Result<BTreeMap<String, String>>;

/// Declare on a main part's root each writer root binding the part uses by a
/// qualified name and the root does not bind, as `declare_w14_on_part_root`
/// does for `w14`. Each declaration goes directly before the first root
/// declaration that `CT_Document::root_start` would emit after it (`w`, `r`,
/// `mc`, `wp`, then every other binding), otherwise after the last
/// declaration. A root in the writer's order keeps it, and a later re-root
/// emits the same bytes whether or not the declaration came first.
fn declare_writer_root_bindings(xml: &mut Vec<u8>) -> Result<()>;

/// Each namespace declaration on a start tag, in order, as its prefix (empty
/// for `xmlns`), the offset of the whitespace before it and the offset just
/// past its closing quote.
fn root_declarations(tag: &[u8]) -> Vec<(String, usize, usize)>;
```

- Every placement merges `writer_root_guarantee(xml)` into the parent scope with `or_insert`, so a prefix that any ancestor binds, to any URI, keeps its own binding: `place_content_fragment_namespaces`, `insert_story_fragment`, and both strip sites of `replace_scoped_candidate`.
- `set_story_source_xml`, on the unscoped main-part path, calls `declare_writer_root_bindings` directly before `declare_w14_on_part_root`. A prefix is declared on the root only when the part uses it in an element or attribute name, found by the raw-name test of `uses_w14_qualified_name` (`rdocx-oxml/src/text.rs:1654`): the prefix and a colon preceded by `<`, `/`, space, tab, CR or LF.
- Placement, the INT's Q-F320-8 ruling. `CT_Document::root_start` writes `xmlns:w`, `xmlns:r`, `xmlns:mc`, then `xmlns:wp` unless the source root declared `wp`, then every other source binding in source order (`extra_namespaces`, `rdocx-oxml/src/document.rs:14219-14247`, which keeps a declared `wp` among them and drops only `w`, `r`, `mc` and the default namespace). Each missing binding, taken in the order `r`, `mc`, `wp`, is spliced directly before the first declaration of the root whose writer rank is higher (`w` 0, `r` 1, `mc` 2, `wp` 3, any other 4), otherwise after the last declaration, otherwise after the element name. Two properties follow. On a root already in writer order the result is the root the writer emits. And a declared `wp` precedes every producer binding, so when the writer later re-roots the part it replays `wp` first and emits exactly the root it emits for the undeclared part. The final root is therefore the same whichever edit re-roots the part last. The position depends only on the root and the set of bindings declared, not on the order of declaration. Revision 3 appended the bindings before the closing `>` (pass 3 D1), and the first draft of this revision placed each after the last canonical binding before it, which leaves `wp` after a producer binding declared before `r` and so after the producer bindings on re-root (M15).

So a placement in the main part never leaves a declaration the writer's root will hold, whether the writer has re-rooted the part yet or not, and the root declares what the placed bytes now rely on before the part is parsed again, at a position that makes the saved bytes the same whichever edit re-roots the part last (A20, A21). Related parts are unchanged: their roots are not re-rooted by the writer, so the scope at the moment of the edit is final. The template engine's scoped main-part path (`set_story_source_xml_in` with a writer) is not touched.

### What changes and what does not

| Input | Before | After |
|---|---|---|
| A top-level fragment declaration whose prefix and URI equal the parent's binding | kept | dropped |
| A declaration the parent lacks or binds to another URI | kept | kept (the header HTML leg keeps `xmlns:mc` because the header root lacks it) |
| Declarations below a top-level element | kept | kept |
| An old item that carried redundant declarations | copied | dropped (A2) |
| Raw XML a caller supplies through the checked element routes | kept | kept, see Publisher inventory |
| `move_content`, which moves the original bytes | kept | kept |

### Semver and outputs

`rdocx` (published 0.17.0) gains no public item and changes no signature. Saved bytes change on every route marked "fixed" in the inventory, each now the writer's placement. This is a declared shipping output change outside the hash harness, which no sample reaches (Hash harness). It answers the backlog's "needs a declared hash delta". Python output changes through the same Native routes.

## Publisher inventory

Mechanical: every function in `crates/rdocx/src` that calls `close_content_fragment_namespaces`, `serialize_content_fragment` or `insert_story_fragment` (`DESIGN/logs/r2-f320-closure-inventory.tsv`, 86 rows, each with file, line, test or product, splice and publication flags), plus a behaviour search over every caller of `set_story_source_xml` for a splice of serialized or operation-produced item bytes. Rows that only parse, compare, snapshot or prove a closed fragment do not publish it and are not listed. The publishing splices:

| Function | Shape | Disposition | Evidence |
|---|---|---|---|
| `replace_story_content` | replacement | fixed, Approach 3 | A1 to A6 |
| `insert_story_run_staged` (via `insert_field`, `insert_picture_with_options_at`, `create_footnote_at`, `create_endnote_at`) | replacement | fixed | A10, M6 |
| `anchor_story_range` (via `add_story_bookmark`, `add_story_proofing_range`, `move_story_range`, `add_story_comment`) | replacement | fixed | A10, M7. `add_story_comment` already wrote no item declaration, 965 bytes 3a904caa on both trees |
| `replace_scoped_candidate` (via `try_replace_text_at` and its selector, cell and story-cell variants) | replacement | fixed, found by behaviour | A11, M8 |
| `bind_building_block_placeholder` | replacement | fixed | A12, M9 |
| `insert_story_fragment`: `insert_content`, `append_fragment_to_story` (`add_hyperlink_to_story`), `insert_picture_candidate` (`insert_picture_to_story`), `insert_html_fragment`, `import_fragment`, `clone_content`, `template_require_cell_paragraph` | insertion | fixed, Approach 4 | A13 to A16, M5, M10. `clone_content` (907 b195efd7) and the cell HTML branch (901 b69a8ae6) already wrote none and are equal on both trees |
| `set_picture_size_at` | maps the closed picture back to its raw span | unchanged, observed equal, 1761 041583ea | A17 |
| `replace_checked_element_content`, `replace_cell_xml` | caller raw XML | excluded, the caller's XML is the authority and identical replacement preserves exact bytes (`docs/hld/04-opc-and-packaging.md:2525-2530`) | existing controls |
| `move_content` | moves original bytes | excluded, same-owner moves retain exact bytes (`:424-425`) | existing controls |
| `omit_glossary_selected_body_comments_in`, `omit_glossary_fragment_note_comments_in` | glossary fragment preparation | excluded. They edit the fragment's own package before import, not a destination story. A body item from it reaches a destination through `insert_story_fragment`, which now strips | by source |
| `DocumentFragment::from_range` | builds a fragment package | excluded, not a destination publication | by source |
| `update_bibliography_caches` (`field.rs:31278`) | parses one closed cache at `:31513`, and splices citation runs closed by `xml_fragment_with_namespaces` at `:31542-31576` | excluded, field result publication, see the next row | by source |
| `xml_fragment_with_namespaces` (`field.rs:9507`) and its 14 call sites: `dynamic_content_control_is_typed` (`:9568`), `simple_heading_toc_edit` (`:10291`), `toc_retarget_style` (`:14000`), `toc_close_fragment_namespaces` (`:14116`, `:14130`), `generated_write_paragraph` (`:29937`), `generated_simple_span` (`:30379`), `generated_simple_cache_xml` (`:30526`), `generated_normalize_simple_tables` (`:30586`), `update_bibliography_caches` (`:31339`, `:31427`, `:31450`, `:31542`), and `bibliography.rs:1256` | adds the given bindings, usually `w`, to the first start tag of a regenerated run or paragraph and splices it as a field result | excluded. These publish field results under the field update, TOC and bibliography contracts, not story items, and some of their bytes are compared with Word-captured runs. The redundant `xmlns:w` they can write inside a parent that binds `w` is F-X334 (Q-S961-INT-44, `docs/hld/14-development-backlog.md:9590`), which depends on F-X320 | by source |
| `comparison.rs` closures | comparison output generator | excluded, its own byte contract and tests | by source |
| Template engine closures (`template.rs`, `template_import_repeated_blocks`) | fragment selection for import | not a destination splice. Copies are placed by the importer and template publication | by source |

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A replaced item declares only what its position does not bind | Every "fixed" replacement row above, and Python `Paragraph`, `Table`, field, note, picture, bookmark, comment and replacement methods on related locations | `place_content_fragment_namespaces`, or the strip in `replace_scoped_candidate` | Saved part bytes, reopen, namespace scan, re-edit |
| An inserted item declares only what its owner does not bind | Every insert route through `insert_story_fragment`, and Python `insert_content`, HTML, fragment and picture insertion | `strip_inherited_fragment_declarations` in `insert_story_fragment` | Same |
| Declarations a position needs stay | Header roots that lack a prefix | Parent or owner scope, never the item scope | Exact bytes, namespace scan |
| Snapshot XML unchanged | `story_range_paragraph_snapshot`, `StoryItemSnapshot::xml`, Python `item.xml` | Not changed | `FX286_RELATED_CLOSED` still equals the snapshot (A7) |
| Excluded | Raw XML routes, `move_content`, glossary preparation, comparison, template selection, WASM, CLI | See inventory | Existing controls |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `edit_story_paragraph<T>(&mut self, location: &ContentLocation, edit: impl FnOnce(&mut Paragraph<'_>) -> Result<T>) -> Result<T>` on a main-part cell | P1: 878 bytes, 4cf86b7c, equal to the writer | `:39887-39908` | A1 |
| `insert_field(&mut self, position: &StoryRunPosition, field: Field) -> Result<()>` and the other run inserts | The edited paragraph declares nothing the root binds | `field.rs:642`, `:34024` | A10 |
| `add_story_bookmark(&mut self, name: &str, range: StoryRunRange) -> Result<i32>`, `add_story_proofing_range`, `move_story_range` | Same | `comments.rs:759`, `:827`, `:1061`, `:34049` | A10 |
| `try_replace_text_at(&mut self, location, placeholder, replacement, expected) -> Result<Result<usize, ReplacementCountMismatch>>` | The replaced paragraph has no `xmlns:w` | `:52017`, `:52272` | A11 |
| `insert_content(&mut self, destination: &ContentLocation, fragment: ContentFragment) -> Result<()>` and every insert route | Inserted items declare nothing the owner binds, every top-level item | `:16872`, `:40125` | A13 to A16 |
| Header without `mc` | Inserted or replaced items keep `xmlns:mc` | Parent or owner scope | A5, A15 |
| Namespace correctness | A scan resolves every element and attribute prefix and every token of `mc:Ignorable`, `mc:ProcessContent`, `mc:MustUnderstand` and `Requires` against the in-scope bindings, and returns the unresolved names. `Document::from_bytes` alone does not prove it, because it reopened the M2 header with `wp` unbound | `probe_f320_r2.rs` `unresolved`, moved into the test as a private helper | A18, M2 |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9454`). `docs/sprints/BACKLOG.md` reads `pending`. F-X286 is `in-progress` and its private overlay carries the P1 exception this story removes. F-X320 does not wait for F-X286. F-X329 edits `field.rs`, `template.rs` and `template_import_repeated_blocks` in `document.rs`, disjoint from every function above, so the two compose by content, and whichever lands second reruns both stories' tests. Re-pin by content at claim.

## F-X286 consequences, for the INT to route

With the prototype the story side of P1 saves 878 bytes, 4cf86b7c, byte-equal to the direct side, unchanged by revision 3 (the P1 root already binds `r`, `mc` and `wp`). Identifiers are in overlay m18.1 (`s961-f286-rebuild-1/overlay/PRIVATE.rebuild-m18.1-microscope-m18-remediation.patch`, sha256 8f50d0cd, `overlay/BASE.m18.1.json` 91793099) and controller revision 8.1 (`s961-f286-rebuild-1/scripts/f286_controller.rev8.1.py`, sha256 f21342bc). Each identifier below occurs in m18.1 with the same count as in m16.1 and m17. The overlay has since moved to m18.2 (`PRIVATE.rebuild-m18.2-receipt-shape-rows.patch`, 0b1897b6, `overlay/BASE.json` cfd30eb8, controller revision 8.2 at `scripts/f286_controller.py`, 5872e3fa), which carries the same identifiers with the same counts. The INT rechecks this list against whichever overlay the retirement revision rebases on. In controller revision 8.1 the items of point 5 are the constants from `:156`, the receipt block at `:655`, the guard at `:868`, the relabel at `:992` and the summary print at `:996`. In controller revision 8.2, which `scripts/f286_controller.py` holds now, they are at `:164`, `:660`, `:875`, `:1001` and `:1005`. F-X286 must retire:

1. **The P1 record and assert path in `memory_native_local_cell_observation`.** The `normal_direct` and `record_p1` selection, the `p1` vector, `memory_native_f286_p1_checkpoint`, and the write of `native-f286/P1-{policy}.json`. The three checkpoints `metadata-direct-cell-prepared-versus-story`, `metadata-direct-cell-saved-bytes` and `metadata-direct-cell-saved` return to `memory_native_checkpoint` twice and `assert_eq!(saved, reference_saved)` for every policy.
2. **The P1 helpers that become unused**, which `cargo clippy --all-targets -- -D warnings` would otherwise fail on: `memory_native_f286_p1_pair`, `memory_native_f286_p1_saved`, `memory_native_f286_retained_p1`, `memory_native_f286_assert_retained_p1`, `memory_native_f286_p1_control` and `memory_native_f286_panic_message`.
3. **The P1 selectors and tests.** `F286_P1_SCOPE_MUTANT`, `F286_P1_EXTRA_DIFFERENCE` (modes 1 and 2), and the tests `memory_native_f286_p1_scope_mutant`, `memory_native_f286_p1_extra_difference_control` and `memory_native_f286_p1_main_part_difference_control`. The fields `retained_p1_recorded` and `retained_p1_asserted_exact` go from the JSON the observation returns.
4. **The Normal package operand diagnostic, by decision.** `memory_native_capture_cell_package_operands` and its `PACKAGE_MAP_BEFORE_ORIGINAL_ASSERT` output ran only under `normal_direct`, to explain P1 before the original assertion. Its gate disappears with item 1. Q-F320-5.
5. **The controller.** `P1_CHILD`, `P1_MAIN` and `RETAINED_P1`, the receipt read and exact-match block that sets `record["retained_p1"]` and fails on a mismatch, the outcome relabel `pass, retained P1 recorded`, the `"retained_p1_exact": record["retained_p1"]["exact_match"]` entry of the final summary `print` (removing the block without it raises `KeyError`), the module docstring paragraphs for revisions 2, 3 and 4 that describe P1, and the "Review pass 11 N2" comment. The "unexpected P1 receipt" guard over `split-LocalCell` and `comparator-Normal` is extended to `split-Normal`, so a stale P1 write fails, rather than removed.
6. **The custody script** `s961-f286-rebuild-1/scripts/m13_n3_mutant.py`, the mutant for the exact P1 assertion, has no target.
7. **Plan text.** `.claude/plans/F-X286-design.md`: the sentence "The retained P1 878/1180/302-byte failure stays failed historical evidence" in the Related text paragraph, the "Retained P1 difference", "Carrying P1" and "P1 scope" paragraphs, and the whole "INT correction to the P1 scope" section. The run 79, 87 and 111 to 120 receipts stay as history. The M12-proposed HLD 12 sentence is not applied.
8. **Tracked tests F-X320 changes itself**, listed for composition, together with the F-148 Word comment candidate pin (A9c): `fx286_related_checked_reference_keeps_literal_cell_source` and Python `test_fx286_related_paragraph_text_uses_checked_cell_publication` expect the bare edited paragraph, and `issue437_qualified_foreign_extension_keeps_opaque_source_scope` and `content_control_create_round_trips_each_placement` are updated as A8 and A9b state. The sealed `checked.docx` written through `RDOCX_FX286_NATIVE_REFERENCE_DIR` moves from a 1180-byte to an 878-byte main part.

**Proof obligation for the retirement revision.** On an F-X320 base it must show `metadata-direct-cell-prepared-versus-story`, `metadata-direct-cell-saved-bytes` and `metadata-direct-cell-saved` exact under Normal and under each of the five per-endpoint policies (`IdentifierParts`, `StylesReuse`, `CloneModelProof`, `WriterVectorWitness`, `StandaloneValue`), not only that no P1 receipt appears.

**Word session extra.** The F-148 candidate generated from this revision (`DESIGN/logs/r3-f320-comment-proto/fx320-word-comment-candidate.docx`, sha256 1189834a, listed in `DESIGN/word-fixtures/SHA256SUMS`, and regenerated unchanged from revision 4 in `r5-f320-comment-proto.log`) is copied byte for byte into the F-X322 session package as `s961-f322-design-1/extras-fixtures/fx320-word-comment-candidate.docx`. In that package, outside the tracked tree:

- `extras.py` (revision 3 kept as `extras.r3.py`, b17b2131, revision 4 as `extras.r4.py`, 5c6c7241, now 639dcdaa) names the candidate, its optional output `fx320-word-comment-candidate-word.docx` (owner F-X320 A9c, kind `fx320`), a marker output `fx320-repair-offered.txt` (kind `marker`) and the observation file `fx320-word-observation.txt` (kind `observation`).
  - For kind `fx320`, `docx_facts` reads from the saved file, by namespace rather than prefix: each comment's id, author, initials, text and paragraph ids, each `w15:commentEx` with its parent link and done flag, the thread with each reply's parent comment resolved through `paraIdParent`, each comment's range starts, ends and references with the body text between start and end, and the resolved state per comment.
  - `matches_input` compares the saved file with the input candidate by content and thread position, never by comment or paragraph id. For each thread, in `comments.xml` order of its root, it compares the root's author and text and its replies' authors and texts in order (`thread`), the root's range text and counts (`anchors`), and whether the thread is resolved, read from the root's done flag (`resolved`). A reply's own done flag is recorded and not compared, because Word may mark every comment of a resolved thread done, and a reply's own range is recorded and not compared, because the thread's anchor is its root's. A mismatch is recorded, not a failed authentication.
  - The observation file is recorded with its text and its three answers, each the text after the question's colon, and `observation_answered`. A blank answer, or an observation without the saved docx, is a note and leaves the observation unauthenticated.
  - The marker records "Word offered repair". A marker beside a saved docx is a note, and the docx record reads `ambiguous_repair: true` and `authenticated: false`.
  - For F-X331 A11, the `fx329` kind also records `body_bookmark_paragraphs`: for each bookmark name, the body paragraphs holding its start, by 0-based document-order index among every `w:p` under `w:body`, with the paragraph's text and whether the start is inside it. A body-level start is credited to the next paragraph with `inside` false. Every other `fx327` and `fx329` fact is unchanged on the three fixtures.
- `session.py` (revision 3 kept as `session.r3.py`, b6c76233, revision 4 as `session.r4.py`) is unchanged from revision 4, 7e97b012. It prints the extras count against `len(extras.OUTPUTS)`, now seven.
- Validated by `DESIGN/extras-validation/validate_fx320.py` on ten cases (`fx320-<case>.json`, revision 4's five kept under `extras-validation/r4/`):
  - the candidate copied unchanged: facts read, three authentication notes
  - a Word-like save with renamed prefixes and renumbered paragraph ids: authenticated, matches on all three
  - a save with the thread unlinked, the comment reopened and one range moved: authenticated, mismatches on all three
  - the repair marker alone: authenticated
  - the marker beside a saved docx: the note, and the docx `ambiguous_repair` and unauthenticated
  - a save with comment ids renumbered 0 and 1 to 4 and 9: matches on all three
  - a save with the reply marked done: matches on all three. Revision 4's id-keyed comparison reads this and the renumbered save as mismatches (`r4-matching-on-r5-cases.json`)
  - the docx with a filled observation: both authenticated, three answers recorded
  - an observation with a blank answer: the note naming it
  - an observation without the docx: the note
  
  The step 10 template command, run unfilled, reads as three blank answers (`fx320-printf-template.txt`). `validate_fx331.py` (`fx331-w2.json`) gives `Loop` at index 1 on the W2 input and on a hand-made Word paste of `item` and its section break before `after`, at index 2 when a self-closing `<w:p/>` precedes `item`, and at index 1 with `inside` false for a body-level start. The draft regex gives 1 and nothing for the last two.
- The session step is drafted in `DESIGN/F-X322-step10-draft.md` (revision 4 kept as `F-X322-step10-draft.rev4.md`) as item 10, in the style of items 7 to 9, with the lead-in, closing paragraph and count edits around it and the line the F-X331 note adds. If Word offers repair, the user clicks No and creates the marker, so the record tells "repair offered" apart from "not run".

No F-X322 core file, `SESSION_PINS.json`, `MANIFEST.sha256` or tracked file was edited. The INT applies step 10 to `.claude/plans/F-X322-design.md`, with its extras table (`:291-297`) and pins (`:281`), and refreshes `SESSION_PINS.json` and `MANIFEST.sha256` for the new `extras.py` and, from revision 4, `session.py`. Its outcome is non-gating for F-X322 and is A9c's native evidence.

**Window.** Until that revision exists, an F-X286 overlay rebased onto F-X320 fails by design: the Normal child's receipt no longer equals `RETAINED_P1` and the five per-endpoint tests assert the retained difference. The single retirement revision closes it (Q-F320-3).

## Acceptance criteria

Fixtures. P1 is the F-X286 input, built in the test from its 864-byte main part through `Document::from_package`, as revision 1. The tracked tests keep `FX286_RELATED_P1_B64`. The header fixture moves every root declaration except `xmlns:w` onto the header paragraphs. Each leg reduces to one `(name, String)` pair holding the saved part's bytes, sha256, item declarations and the unresolved list, and one `assert_eq!` compares the vector.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | P1, `edit_story_paragraph` and the direct writer route | Equal models. Both parts 878 bytes, 4cf86b7c | Story editor | `fx320_story_editor_writes_only_needed_namespace_declarations` in `crates/rdocx/src/document.rs` | none |
| A2 | P1 with `first cell` replaced by `FX286_RELATED_CLOSED` (the predecessor's 1180-byte part, d63e1705), edited to `F286 again` | 864 bytes, e8f3bc18, no declaration below the root | Re-edit of output saved before the fix | Same test | none |
| A3 | P1 body item 0, unchanged `edit_story_table` | 871 d54e0ded, 864 3035726d | Paragraph and table | Same test | none |
| A4 | Text box paragraph in `mc:AlternateContent` | Two copies, Choice and Fallback, no `<w:p xmlns`, 2622 bytes a46a0a95 | Paired branch | Same test | none |
| A5 | Header fixture, add a run | 1147 bytes 132f548f, keeps `mc`, `r` and `wp`, drops `w`, nothing unresolved | Needed declarations | Same test | none |
| A6 | Cell paragraph holding `mc:AlternateContent Requires="w14"` under a root binding `w`, `r`, `mc` and `w14` with `mc:Ignorable="w14"` (the saved root also declares `wp`, five prefixes) | No local declaration, AlternateContent kept, 861 bytes 3aa780b0, nothing unresolved including the `Ignorable` and `Requires` tokens | `mc` content | Same test | none |
| A7 | Existing | Snapshot still `FX286_RELATED_CLOSED`. Saved part is the input with only the cell text changed | F-X286 related route | `fx286_related_checked_reference_keeps_literal_cell_source`, updated | none |
| A8 | Existing | Both publications contain `<w:p><q:extension`, byte-equal at 764 bytes | Checked against direct | `issue437_qualified_foreign_extension_keeps_opaque_source_scope`, updated | none |
| A9 | Existing, Python | Saved part the input with the cell text changed, equal to the sealed Native `checked.docx` | Python `Paragraph.text` | `test_fx286_related_paragraph_text_uses_checked_cell_publication`, updated | Python suite in the final gate |
| A9b | Existing, content control creation | The saved body control has no adjacent control or doubled control start, checked by the next element name exactly (`w:sdt><w:sdt>` or `w:sdt><w:sdt `). A control nested inside `w:sdtContent` is outside what either form checks | Content control creation | `content_control_create_round_trips_each_placement` (`crates/rdocx/tests/integration_test.rs:27971`), updated as `DESIGN/proto/integration_test.f320r2.rs` applies it | none |
| A9c | F-148 Word comment candidate | `WORD_COMMENT_CANDIDATE_SHA256` moves from 03ca23e6 to 1189834a in the labelled behaviour commit, old and new self-hash recorded, as `.claude/plans/F-X279b-design.md` prescribes for this pin. Revision 3 regenerated the candidate from its own prototype, which resolves D1, and the hash is unchanged (`r3-f320-comment-proto.log`). The behaviour commit changes only the SHA. The Word session's evidence commit sets `WORD_VERSION` and `WORD_BUILD` from the bundle the session observes, and the ignored `word_opens_comment_reply_and_resolved_thread_without_repair` keeps checking the digest and that bundle | Native comment gate | `word_comment_candidate_is_bound_to_recorded_sha` (`comments.rs:8030`), updated | Pending: in the Word 16.115 session, item 10 of `DESIGN/F-X322-step10-draft.md`, a user-operated open of the new bytes without repair, the user's written answers to three fixed questions about the comment pane (how many comments and replies the thread shows, which text the comment is anchored to, whether it shows as resolved) in `fx320-word-observation.txt`, and the thread, range and resolved state of the file Word saved, compared with the candidate's. `EXTRAS.json` records all of it, beside the candidate SHA its preflight hashes and the Word version and build `SESSION.json` records (see Word session extra). This replaces F-X279b's "CUA-controlled open" (`.claude/plans/F-X279b-design.md:237`) under the INT's ruling on pass 4 S1: the user operates Word in this session, so a CUA adds no control over the open, and the observation file supplies the human thread UI evidence the gate and the ignored test's reason name. A repair marker reopens Q-F320-6. The self-hash is not Word evidence |
| A9d | Existing, paired text box replacement | `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` (`crates/rdocx/tests/regression_test.rs:405654` at 87e1958c) cuts the Fallback paragraph out of the saved part and parses it alone. On the predecessor that paragraph carried the redundant `xmlns:w` of the scoped literal replacement, so it stood alone. The test now binds `w` on the cut paragraph when it lacks one, as `DESIGN/proto/regression_test.f320r3.rs` applies it to 9213bce2 and `regression_test.f320r5.rs` (4c36361e) to 995e5b2f, the same 21-line edit (`DESIGN/proto/a9d-regression-test.diff`, applied by content), and keeps every other assertion | Scoped replacement, paired | Same test, updated | none |
| A20 | The `f255_story_document` fixture, a picture and a hyperlink added to the body story and to the text box story, in both orders. With a body paragraph `first` added, two cross pairs, each in both orders: a text box picture and a body `insert_content`, and a text box `insert_content` and a body picture. All of it again on a producer-order variant whose root reads `v`, `w`, `x`, `r` | Equal saved packages in each pair and order, on both fixtures. The A20 main part is 2946 bytes, 0029104a, in both orders, its root declaring `w`, `r`, `mc`, `wp`, `v` and `x` in that order, the writer's own order, with no local `mc` or `wp` below it. The pairs save 1716 bytes, c4dc64bc in both orders of the first and a2af9617 in both orders of the second, every root in the writer's order, nothing unresolved, the same bytes on both fixtures (`r5-f320-proto.log`). Revision 3 saved A20 as 0bd730f5 in both orders, but the first pair as 7c2a5f26 against c4dc64bc and the second as a2af9617 against af5da6f0 (`r4-f320-r3.log`, `r4-f320-vfirst-r3.log`), and the predecessor saves A20 as 3550 bytes and the second pair as 2320 against 2018 bytes (`r4-f320-base.log`) | Order independence in the main part, the text box story placed before and after a body edit that re-roots the part, whatever the producer's declaration order | `body_and_text_box_assets_do_not_depend_on_operation_order` (`regression_test.rs:5030`), unchanged, and the new test's order and pair legs on both fixtures | none |
| A10 | P1: `insert_field` (simple `PAGE`, cached `1`) at run 1, `create_footnote_at` and `create_endnote_at` at run 1, `insert_picture_with_options_at` of a 2 by 2 PNG at run 1, `add_story_bookmark("Probe")` and `add_story_proofing_range("spell")` over runs 0 to 1, `move_story_range` of that bookmark to cell (0,0,1,0) | 929 fd73a691, 958 4cb0311c, 956 fe954ed4, 1757 b090569d, 931 ffcc68f1, 928 e91e150c, 931 6668f1ae, no item declaration | Run and range editors | Same test | none |
| A11 | P1 `try_replace_text_at(cell, "first", "FIRST", None)` | 864 bytes 42b8cf02, no `xmlns:w` on the paragraph | Scoped literal replacement | Same test | none |
| A12 | P1 with a rich text block control before the table, a placeholder-gallery block built from a one-paragraph fragment, `bind_building_block_placeholder` | 1512 bytes 60f7fc85, no `<w:sdt xmlns` | Placeholder binding | Same test | none |
| A13 | P1 `insert_content` of a paragraph at the cell end, `add_hyperlink_to_story`, `insert_picture_to_story` | 905 75f97028, 1062 a10ff711, 1768 5b4e6c4d | Insert routes | Same test | none |
| A14 | P1 `import_fragment` of one and of two body paragraphs at the cell end, `reuse_equivalent` | 905 246c566d and 954 0502575b, no item declaration on any imported paragraph | Fragment import, every top-level item | Same test | none |
| A15 | `insert_html_fragment` `<p>html</p>` at the end of a `set_header` header story | Header part 445 bytes 17eb6070, the new paragraph keeps only `xmlns:mc`, which the header root lacks | Header HTML branch | Same test | none |
| A16 | Already clean: `clone_content`, cell `insert_html_fragment`, `add_story_comment` | 907 b195efd7, 901 b69a8ae6, 965 3a904caa on both trees | No change where none was needed | Same test | none |
| A17 | P1 `set_picture_size_at` on a picture inserted at run 1, after save and reopen | 1761 041583ea on both trees | Picture resize | Same test | none |
| A18 | Every saved part of A1 to A17 and A20 | Nothing unresolved | Namespace correctness | Same test | none |
| A21 | `declare_writer_root_bindings` on two main parts: a root binding `w`, `r` and `v` whose only use of `mc` is `<w:p\n\tmc:Ignorable="v"/>`, an attribute after a line break and a tab, and a root reading `v`, `w`, `x`, `r` whose body uses `mc` and `wp` | The first root becomes `w`, `r`, `mc`, `v`. The second becomes `mc`, `wp`, `v`, `w`, `x`, `r`, both bindings before the first producer binding. Revision 3 and M14 leave the first root without `mc`, M13 appends both bindings, and M15 puts the second root's bindings after `r` | The raw-name test and the placement | New `fx320_writer_root_declarations_follow_the_writer_order` beside the main test, calling the private function directly. It lands with the product, because the function does not exist on the predecessor | none |
| A19 | Existing controls | Unchanged outcomes | Every other lib, integration and regression test | Test plan | Final gate |

Semantic predecessor RED: A1 to A6 and A10 to A15, observed in `r2-f320-base-run3.log` and `f320-base-run3.log`. A7 to A9 are RED on the predecessor with their new expectations. A9b's tightened assertion holds on both trees, while its old form fails on the fix. A16 to A18 are controls equal on both trees. The new test uses only items in scope at e3ffa6c9, so it compiles on the predecessor. A20's second pair is RED on the predecessor (2320 against 2018 bytes) and both pairs are RED on revision 3. A21 has no predecessor form. Its discriminators are revision 3, M13 and M14.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Main-part cell paragraph, single branch | Writer bytes | No strip (M1), old single branch (M4) |
| C2 | Paired text box | No local declarations | Old paired branch (M3, A4 only) |
| C3 | Header whose root lacks prefixes the item uses | Needed declarations kept, every prefix resolves | Strip against the item scope (M2: A5 part 987 bytes, the scan reports `element wp:inline`, `wp:extent`, `wp:docPr` and `attribute r:embed` unresolved) |
| C4 | Item carrying redundant declarations (A2) | Dropped | A rule that keeps the old item's own declarations, which revision 1's fixture could not tell apart |
| C5 | `mc:Ignorable` and `Requires` naming a prefix the strip removes from the item | Tokens still resolve through the parent | A strip below the root, or a scan that ignores value prefixes |
| C6 | Run inserts | No item declaration | Old `insert_story_run_staged` (M6, RED in the field, footnote, endnote and picture legs only) |
| C7 | Range anchors | Same | Old `anchor_story_range` (M7, RED in the bookmark, proofing and move legs only) |
| C8 | Scoped replacement | Same | No strip in `replace_scoped_candidate` (M8, A11 only) |
| C9 | Placeholder binding | Same | Old splice (M9, A12 only) |
| C10 | Insert routes | Same | No strip in `insert_story_fragment` (M5, RED in A13, A14, A15 and the revision 1 `insert_content` leg) |
| C11 | Two imported paragraphs | Both clean | Strip of the first top-level element only (M10, the two-paragraph A14 leg only) |
| C12 | Routes already clean | Unchanged | Any extra rewrite (A16, A17) |
| C13 | A related story in the main part edited before and after a body edit that re-roots the part, and the two cross pairs, on the tracked and the producer-order fixture | Equal bytes | A strip against the scope at the moment of the edit only (revision 2, and M11: A20 RED, forward 2946 bytes 0029104a against reverse 3099 bytes 45344de7, and the first pair RED, 1869 bytes bb76a6ce against c4dc64bc, on both fixtures). Declarations appended at the end of the root (revision 3, and M13: both pairs RED with revision 3's bytes on both fixtures). Declarations placed after the last canonical binding before them (M15, this revision's first draft): equal on the tracked fixture, both pairs RED on the producer-order fixture with revision 3's bytes, because `wp` lands after the producer's `v` and `x` and the writer replays it after them. A header is a separate part whose root the writer does not re-root, so it has no order axis |
| C14 | A placement in a main part whose root lacks a writer root binding the placed bytes use, including a use only in an attribute after a tab and a line break | The root declares it, at the writer's position, before the part is parsed again | No root declaration (M12): every leg stays namespace-correct and order-independent, because each probed route either re-roots the part through the writer at save or places a drawing whose `wp:inline` declares `wp` itself, and A20 and the pairs save revision 4's bytes, but the single text box picture saves 1360 bytes with no root `wp` against 1442. The narrower raw-name test of revision 3 (M14, and revision 3 itself): the delimiter leg `<w:p\n\tmc:Ignorable="v"/>` under a root binding `w`, `r` and `v` leaves the root without `mc`, where revision 4 declares it after `r` (`r5-f320-mutant-M14-space-only.log`). The declaration is a guard by construction, which Q-F320-8 keeps |

Omitted axes. Footnote, endnote and comment parts reach the same helpers. A default-namespace main part is refused before any splice on both trees ("cannot serialize a modified document with a shadowed `default` namespace"), so the `xmlns` key matters only in related parts, where the closure and strip treat it like any prefix. Python reaches only the Native routes, and A9 covers its pinned case.

## Rejected alternatives

- Unclosed `ContentFragment`s. The type is public and its XML must stand alone.
- Strip against the item scope. M2 shows the unbound `wp`.
- Strip unused declarations. That changes declarations a position needs or a producer placed on purpose.
- Change `close_content_fragment_namespaces` in `rdocx-oxml`. It has 95 callers whose closed output is compared or parsed.
- Fix each insert route separately. They all reach `insert_story_fragment`, so one strip covers them.
- Strip caller raw XML. The checked element routes treat the caller's bytes as the authority.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `fx320_story_editor_writes_only_needed_namespace_declarations` in `crates/rdocx/src/document.rs`, inside `mod tests` after `fx286_related_checked_history_preserves_resource_error_before_callback`, with the namespace scan as a private test helper | A1 to A6, A10 to A18, A20 pairs |
| local scoped | regression | New `fx320_writer_root_declarations_follow_the_writer_order` in the same `mod tests`, added with the product | A21 |
| local scoped | regression | Updated expectations in the two Rust pins, as `document.f320r2t.rs` applies them, and the integration assertion, as `integration_test.f320r2.rs` applies it | A7, A8, A9b |
| local scoped | regression | Predecessor: claim Base with the new test and the updated expectations, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --lib -- fx320_ fx286_related issue437_qualified` | RED in A1 to A15 |
| local scoped | regression | Fixed source, same command | GREEN |
| local scoped | regression | Mutants M1 to M10 as `DESIGN/proto/mutants320r2/` applies them (revision 2 evidence, unchanged by revision 3 on every leg they kill), and M11 to M15 as `DESIGN/proto/mutants320r5/` applies them to this revision (`r5-f320-mutant-*.log`, `r5-f320-mutant-shas.txt`: M11 80bd7ef5, M12 8110d682, M13 10ed74c3, M14 46776da4, M15 5de4d98c), each with sha256 and a fresh copy of the prototype before every run | Each RED exactly on the legs C1 to C14 name, all observed (`r2-f320-mutant-*.log`, `r5-f320-mutant-*.log`): M11 the order leg, the first pair and the single legs on both fixtures and both A21 legs, M12 the four single legs only, M13 both pairs on both fixtures and both A21 legs, M14 the A21 delimiter leg only, M15 both pairs on the producer-order fixture and the A21 producer-order leg only |
| local scoped | regression | Full `cargo test --locked --offline -p rdocx --lib` on the fixed source with the updated expectations | Observed on this revision (`r5-f320-proto-lib-full.log`, 6540 s): 1215 passed, 0 failed, 13 ignored, with the A9c constant updated as `DESIGN/proto/comments.f320r2.rs` applies it. Revision 3's run with the predecessor's constant failed only that pin (`r3-f320-proto-lib-full.log`) |
| local scoped | regression | The whole `integration_test` and `regression_test` binaries on predecessor and fixed, because the filtered runs found pins no name search would find | Same per-test outcomes, with the A9b and A9d updates. Observed on this revision at b4cfc02f: the whole `regression_test` binary passes, 2532 passed and 7 ignored, with per-test outcomes equal to the predecessor's and to revision 3's (`r5-f320-proto-regression-full.outcomes` against `r3-f320-base-regression-full.outcomes` and `r3-f320-proto-regression-full.outcomes`, the same predecessor sources), `body_and_text_box_assets_do_not_depend_on_operation_order` and `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` included. The whole `integration_test` binary has per-test outcomes equal to the predecessor's, 590 passed, 8 ignored and the same two failures, which come from the export having no git checkout and a missing local file (`legacy_forms_and_building_blocks::cross_consumer_render_fallback_before_empty_assignment`, `public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage`, `r5-f320-proto-integration-full.outcomes` against `r3-f320-base-integration-full.outcomes`). A machine restart stopped the first run of these binaries, and `DESIGN/probes/r5_f320_resume.sh` reran them in full |
| local scoped | regression | Python, in the worker's own virtualenv with its own `CARGO_TARGET_DIR` (never the canonical tree's), `maturin develop` for `crates/rdocx-py`, then `pytest crates/rdocx-py/tests/test_core.py -k "fx286_related or story or insert_content or html or fragment"` | A9 GREEN, others unchanged |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness as declared |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the generic story content mutation paragraph (lines 420 to 433): after "Removal returns one namespace-aware owned fragment." add "When an item is replaced or inserted, each declaration on the start tag of a placed top-level element that repeats a binding its parent or owner already holds is dropped, so the story saves the bytes the writer saves for an equal model. A binding the position lacks stays local, and declarations below that start tag are untouched. In the main part the `r`, `mc` and `wp` bindings the writer's root always declares count as held, and the root declares any of them the part uses, each before the first root declaration the writer would emit after it, so the saved bytes do not depend on the order of edits."
- `docs/hld/04-opc-and-packaging.md`, the cross-document block fragments paragraph (line 2218): "Local namespace declarations and unrelated destination XML survive insertion." becomes "Local namespace declarations and unrelated destination XML survive insertion, except a declaration on a placed top-level element that repeats its destination owner's binding."
- `docs/hld/14-development-backlog.md`: the F-X320 size, M, applied by the INT at approval.

## Risk routing

- **Serializer output change in a published crate**: every fixed route in the inventory. Exact bytes per route, the namespace scan, the three pinned tests, the full lib suite and the filtered integration, regression and Python runs. Final `/verify --full`.
- **XML placement and namespace correctness**: the parent and owner scope rule, A5, A15, A18, M2.
- **Shared semantic behavior with multiple consumers**: one helper behind every insert route and five replacement publishers, each with its own leg and mutant.
- Not triggered: no unit, layout rule, crate edge, trait, generic, module, file, flag or public signature.

## Hash harness

Expected unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs`, which calls none of the inventory's publishers (`grep -nE "edit_story|replace_story_content|story_table|insert_field|footnote_at|endnote_at|picture_with_options_at|story_bookmark|proofing_range|move_story_range|story_comment|replace_text_at|insert_content|hyperlink_to_story|picture_to_story|insert_html_fragment|import_fragment|clone_content|building_block" crates/rdocx/examples/generate_all_samples.rs` finds nothing). Observed: `python3 scripts/hash_harness.py --check` on this revision's prototype reports "49 entries match" (`DESIGN/logs/r5-f320-proto-hash-harness.log`, which starts with the `document.rs` hash, 42185364). Any delta at implementation blocks.

## Implementation checklist

- [x] Re-pin by content at the claim Base, including F-X329 and F-X286 composition
- [x] Predecessor RED with the new test and the updated Rust expectations, own target
- [x] Product: Approach 1 to 5
- [x] GREEN, then M1 to M15 with sha256 and restore
- [x] Full rdocx lib suite, the whole `integration_test` and `regression_test` binaries, Python leg
- [x] `WORD_COMMENT_CANDIDATE_SHA256` old and new self-hash in the behaviour commit, the candidate regenerated from the implemented source and checked against 1189834a, and `WORD_VERSION` and `WORD_BUILD` left to the Word session's evidence commit
- [x] HLD 04 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X320, write story editor items without redundant namespace declarations`, with `Tests,` and `Harness,` trailer lines

## Contract closure

Every publisher that places a closed or serialized item into a story is in the inventory, found mechanically by helper and by behaviour, with a disposition. Each fixed shape has a leg and a mutant that fails only there. Each excluded publisher has its reason. No public operation is added. The scanner returns both scopes from one pass. Insertion adds one owner-scope scan per insert. The F-X286 retirements are listed once, by identifier, with the proof obligation and the expected failure window. No cached projection, numeric rule or performance budget is involved. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F320-1 | F-X320 Approach 3, A1 to A12 | Fix the shared splice (A) or paragraphs only (B) | Answered A by the pass 1 ruling, extended to the replacement publishers outside `replace_story_content` (D2), adopted by the INT |
| Q-F320-2 | F-X320 Approach 4, A13 to A16, size | Fold the insert routes in (A), a separate story (B), or log them (C) | Answered by the INT: A, every insert route missing the strip, size M at approval |
| Q-F320-3 | F-X286 | F-X320 first, then one F-X286 overlay revision on m16.1 that retires the list above, with its own independent review and the window recorded | Answered by the pass 1 ruling, adopted |
| Q-F320-4 | F-X320 A9 | Python leg local (A) or final gate only (B) | Answered A by the pass 1 ruling: the worker's own virtualenv, interpreter and `CARGO_TARGET_DIR`, and the `pytest -k` selector in the Test plan |
| Q-F320-6 | F-X320 A9c, Q-S961-INT-34 | The fix changes the bytes of the F-148 Word comment candidate, whose Word 16.114.4 no-repair evidence is bound to the old hash. Route the native open of the new candidate to the planned Word 16.115 session with F-X322 and F-X329's W1 and W2 (A), or keep the old candidate bytes by excluding the comment anchor path (B). Recommendation A, because B would keep the redundant declarations on one route only to preserve a pin, and the session already reruns every native Word rider | Answered A by the pass 2 ruling and reaffirmed by pass 3. After pass 4 the INT ruled that a user-operated open replaces F-X279b's CUA-controlled open, with the user's written observation of the comment pane, which `DESIGN/F-X322-step10-draft.md` and the `extras.py` `observation` kind supply for the INT to apply |
| Q-F320-8 | F-X320 Approach 5, C13, C14 | Keep `declare_writer_root_bindings` (A) or drop it (B). Pass 3 D1 showed that revision 3's A, appending the binding at the end of the root, made two cross pairs save different bytes by order | Answered by the INT after pass 3: A, with each missing binding inserted where `CT_Document::root_start` would place it, in canonical order, not appended. Revision 4 does so by writer rank: each binding goes before the first root declaration the writer emits after it, which on a producer root that declares bindings before `r` puts `wp` ahead of them, where the writer's re-root replays it. Both pairs and A20 save one set of bytes in either order on the tracked and the producer-order fixture. The append form is mutant M13, and the first draft's after-predecessor placement, order-dependent on the producer-order fixture, is M15 |
| Q-F320-7 | F-X320 Publisher inventory | The field result publishers that close runs and paragraphs with `xml_fragment_with_namespaces` can write a redundant `xmlns:w` inside a parent that binds `w`. Fold them in (A), register a story (B), or log (C) | Answered B by the user under Q-S961-INT-44: F-X334, "Write field results without a redundant run-level w namespace" (`docs/hld/14-development-backlog.md:9590`), depends on F-X320 |
| Q-F320-5 | F-X286 item 4 | Retire `memory_native_capture_cell_package_operands` with P1 (A) or keep it under a new gate (B). Recommendation A, because its only purpose was explaining P1 | Answered A by the claude INT on 2026-11-14, applied in the F-X286 m19 P1 retirement after F-X320 integrated at `2523a3af` |

## INT approval, 2026-11-14

The claude INT approves revision 5 (sha256 360cf4a7) after 5 independent design contract passes, the last with 0 defects, 0 smells and 2 nitpicks (`.claude/reviews/F-X320-design-contract-pass-5.md`). The evidence paths `proto/`, `logs/`, `probes/`, `word-fixtures/` and `extras-validation/` in this plan are relative to `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1/`, where revisions 1 to 4 are also kept. At approval the INT applies the Q-F320-2 resize to M and the retitle to "Write story editor items without redundant namespace declarations" on every carrier, and applies step 10 to the F-X322 plan with the session package pins refreshed. Both pass 5 nitpicks are taken. Step 10 tells the user to expand the thread if the comments pane shows it collapsed. A9c passes only when the saved docx is authenticated with no repair marker and no `ambiguous_repair`, `matches_input` is true on all three comparisons, and an observation beside that authenticated docx describes one comment with one reply, anchored to "Review this sentence.", shown resolved. An observation counts only beside an authenticated docx. Root bindings follow the writer rank ruling of Q-F320-8. F-X334 owns the field result publishers this plan excludes. F-X286 retires its P1 exception after this story integrates.

## INT clarification, microscope pass 1 scope, 2026-11-14

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f320-impl-1/reviews/F-X320-microscope-pass-1.md`, 1 defect, 2 smells and 3 nitpicks). Every finding is fixed inside this story.

- D1. `declare_writer_root_bindings` adds the story source displacement to the root end it reads from the reader, so a main part that starts with a byte order mark gets its missing root bindings in writer order. A21 gains a BOM leg on both fixtures, and a mutant that drops the displacement must fail.
- S1. A11 gains a paired text box `try_replace_text_at` leg that pins the saved bytes, and a mutant that splices the paired edit unstripped must fail.
- S2. A story edit declares a run-level binding only when the part scope at that point does not already supply it, so `add_story_bookmark` on a part whose root binds Word only as `ns0` saves bare `ns0:r` runs, as the untouched runs already are. A10 gains that leg with two SEQ caption paragraphs, edited before and after a save and reopen, and the HLD 04 clause on equal-model bytes stays true as written. The test helper that counts item declarations counts run-level declarations and declarations placed after another attribute too, so the gate sees this case.
- N1. The strip copies the tail once in total, not once per top-level root.
- N2. The repeated guarantee merge at the four call sites is written once and called from each site.
- N3. Closed by S2.

If any change moves the bytes of the A9c Word candidate, the writer records the new candidate hash, and the claude INT refreshes the F-X322 session package pins before the user's Word session.

## INT clarification, microscope pass 2 scope, 2026-11-14

Recorded by the claude INT from microscope pass 2 (`~/rdocx-temp-custody-20261112/s961-f320-impl-1/reviews/F-X320-microscope-pass-2.md`, 0 defects, 2 smells and 2 nitpicks). The Base is now `615790ca`, which integrates F-X329, and the writer's four departures in the pass 2 remediation are accepted: the third A21 fixture, the run strip limited to Word runs, the HLD 04 wording on other declarations, and the widened counter.

- S1. The model writer still declares on a retained run, such as a `w:pict` or `w:object` run, every non-root binding its content uses, so a paragraph holding such a run saves different bytes depending on whether a story edit or a model edit comes first. That is the writer's behaviour, present on the Base, and is registered as F-X342 under Q-S961-INT-53. Until it lands, the HLD 04 clause on equal-model bytes states its exception for runs holding retained content exactly, and A10 gains a both-orders leg on a `w:pict` paragraph that pins today's bytes for each order, which F-X342 then moves to equal. Removed by F-X342: both orders now save the later order's bytes, the A10 pict legs pin them equal, and 16 A20 legs lose the retained run's `xmlns:v` and `xmlns:x`.
- S2. A direct-call leg on `strip_inherited_fragment_declarations` covers a prefix rebound inside the fragment, a Word run under an ancestor that rebinds `w`, and a run under `xmlns=""`, and a mutant that drops the inherited-URI guard must fail it.
- N1. The two HLD 04 paragraphs are reflowed.
- N2. `fx320_item_declarations` counts only Word-namespace `r` start tags among runs.

Checklist note, 2026-11-14, claude INT at integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f320-impl-1`, and the worker ticked them in its behaviour commit `5cef3379`. The claim Base moved by fast-forward from `4c046584` to `615790ca` after F-X329 integrated, with no conflict, and every evidence run was repeated there. Microscope passes 1 and 2 widened the story by INT ruling at `1b576202` and `34416ebc`: a main part with a byte order mark gets its root bindings in writer order, a story edit no longer redeclares a run-level binding the part scope supplies, the paired text box replacement and the fragment strip's rebinding guard have legs and mutants, the strip is linear, and the HLD 04 equal-bytes clause states its exception for runs holding retained content, which F-X342 removes. The predecessor fails 49 of 61 legs, every mutant M1 to M19 fails, the `integration_test` and `regression_test` outcomes and the full lib match the predecessor in matching exports apart from the new tests, F-X329's 70-leg test still passes, the A9c Word candidate stays at 1189834a so the F-X322 session pins stand, the hash harness reports 49 entries matching, and independent microscope passes 1 to 4 ended at 0 defects, 0 smells and 0 nitpicks. The A9c open in the user's Word 16.115 session as F-X322 step 10, the F-X286 P1 retirement, `/verify --full` with the Python suite and every final sprint obligation stay pending. Its outside findings are registered as F-X342.

## Local provider checkpoint, 2026-11-14

The claude INT records the scoped local gate as passed at integration. F-X320 owns the story editor's namespace scoping and the writer-rank root bindings that F-X334 and F-X342 build on, and its integration lets F-X286 retire its P1 exception. It actually passed the predecessor RED on 49 of 61 legs on a `615790ca` export, the new tests GREEN with M1 to M19 each RED and every restore hash-checked, the `integration_test`, `regression_test` and full lib outcomes equal to the predecessor in matching exports apart from the new tests, F-X329's 70-leg test, the Python leg at 43 passed, strict clippy, format, the hash harness at 49 entries and prose, and independent microscope passes 1 to 4 ending at 0 defects, 0 smells and 0 nitpicks. The source is integrated at `2523a3af`, the squash of the reviewed worker head `1484dd76`. The worker's progress file is kept in custody. The A9c Word open as F-X322 step 10, the F-X286 P1 retirement, `/verify --full` and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
