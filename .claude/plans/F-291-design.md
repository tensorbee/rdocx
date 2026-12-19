# F-291, Tracked insertion and deletion authoring

**Status**: completed
**Sprint**: S99
**Size**: L
**Depends on**: F-253, F-254

## Problem

`Document::insert_content`, `remove_content_at` and `replace_story_content` publish ordinary edits. `Document::set_track_revisions` writes a Word setting. `Document::story_revisions`, `accept_all` and `reject_all` project and resolve existing revisions. The authoring path needs explicit tracked equivalents for text, paragraphs, tables, rows and cells in checked story owners. The Base recognizes the schema slots for `cellIns` and `cellDel` in `rdocx-oxml/src/table.rs` but retains their children as ordered raw cell-property XML. The existing native revision resolver has no cell insertion and deletion owner handling. A291-2 includes the bounded semantic support required to stage, enumerate, project and resolve those two markers.

## Spec reference

- HLD08, Word revision views. HLD10, Word checked XML owner authority. HLD14, F-291.
- [WordprocessingML revision elements and paragraph-mark resolution](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-accept-all-revisions-in-a-word-processing-document) and [SDK 3.0.1 cell deletion](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.celldeletion?view=openxml-3.0.1).

## Approach

Propose `Document::insert_tracked_text(&mut self, at: StoryRunPosition, text: &str, author: &str, timestamp: &str) -> Result<Vec<i32>>`, `delete_tracked_text(&mut self, range: StoryRunRange, author: &str, timestamp: &str) -> Result<Vec<i32>>`, `insert_tracked_content(&mut self, at: &ContentLocation, content: ContentFragment, author: &str, timestamp: &str) -> Result<Vec<i32>>`, and `delete_tracked_content(&mut self, at: &ContentLocation, author: &str, timestamp: &str) -> Result<Vec<i32>>`. Text uses the existing checked run boundaries. For a partial ordinary run, also propose `replace_tracked_run_text(&mut self, run: StoryRunPosition, start: usize, end: usize, replacement: &str, author: &str, timestamp: &str) -> Result<Vec<i32>>` with half-open Unicode scalar offsets. A zero-length insertion or deletion is a no-op. Existing checked fragment insertion supplies paragraphs, tables and the existing row/cell handle paths supply structural payloads through additive `insert_tracked_row(&mut self, table: &ContentLocation, index: usize, row: CT_Row, author: &str, timestamp: &str) -> Result<Vec<i32>>`, `delete_tracked_row(&mut self, table: &ContentLocation, index: usize, author: &str, timestamp: &str) -> Result<Vec<i32>>`, `insert_tracked_cell(&mut self, table: &ContentLocation, row: usize, index: usize, cell: CT_Tc, author: &str, timestamp: &str) -> Result<Vec<i32>>`, and `delete_tracked_cell(&mut self, table: &ContentLocation, row: usize, index: usize, author: &str, timestamp: &str) -> Result<Vec<i32>>`. Python mirrors text and fragment signatures on `Document` with `list[int]` results. Python row and cell insertion accept a destination `ContentLocation` and the existing typed row or cell handle as the source payload, cloned within the same document. The proposed Python calls are `insert_tracked_row(table, index, row, author, timestamp) -> list[int]`, `delete_tracked_row(table, index, author, timestamp) -> list[int]`, `insert_tracked_cell(table, row_index, index, cell, author, timestamp) -> list[int]`, and `delete_tracked_cell(table, row_index, index, author, timestamp) -> list[int]`. Keep namespace-qualified custody and refusal rules on imported or relational fragments. Indices are unsigned and zero-based. Explicit author and RFC 3339 time are required, and every returned ID denotes a newly published modeled revision in traversal order. Stage, validate and publish once using the existing checked mutation discipline. The approved Q-S99-01 contract keeps ordinary setters and edits on their existing publication paths even when the Word Track Changes setting is present.

Q-S99-04 extends the same checked cell insertion entry points to a full grid. Keep the existing path for a span that can be split at the requested insertion boundary. If that boundary has no splittable span, stage the new cell and the affected table geometry as one reversible structural edit. The accepted view must expose the added cell and a valid grid. Rejection must restore the original grid, surrounding cell placements and widths, and table and related-part custody. Keep the affected revisions linked for selected resolution. Refuse if metadata, an unsupported merge or a related payload would make either result invalid or unprovable. Qualify the Word representation and both native lifecycle outcomes before final acceptance.

For the full-grid branch, split one existing grid column next to the requested boundary into two positive widths. Use a representable explicit payload width in twips, or a deterministic even split when no explicit width is supplied. Keep the total declared grid width. The prior row and the added-cell row use paired deleted and inserted row marks. The inserted cell retains its `w:cellIns` marker. Emit one `w:tblGridChange` holding the previous grid and direct `w:tcPrChange` snapshots for original cells whose spans must change to cover the split column. Unaffected rows keep their existing widths and content. A copy of the affected row is admitted only when both copies can coexist without duplicating annotation or drawing ownership. Qualify the revision group by its exact table owner, unique member IDs and reversible grid and row relationship. No group authority follows from matching authors or timestamps alone. Keep unrelated imported grid revisions opaque when the shape cannot establish a group. The grid marker carries only its schema-qualified ID. Its effective author and time for enumeration come from the qualified structural group. [SDK TableGridChange](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablegridchange?view=openxml-3.0.1)

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Tracked publication | New Document operations, Python Document and its stub, and F-295 internal publisher | Checked owner resolution and candidate validation precede ID allocation and publish | Held locations, fresh revision list, saved and reopened package |
| Resolution | Document::story_revisions, accept_all, reject_all, original and accepted layout | Existing resolver consumes the physical owner, extended for the two qualified cell marker variants | Pending, accepted, rejected, save and reopen |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Source-built local witnesses and exact Word acceptance evidence are planned.

Word 16.115.3 build 26112915 kept the required final body paragraph when tracking deletion of all its text. Its saved package contains the deleted text under `w:delText` with no deleted mark on that paragraph. SHA-256 `2d0a7e93528fb937644fab72ab8d254a3a1c80bfb77df0ff97a91fc490126584`.

Word opened qualified `w:cellIns` and `w:cellDel` inputs without repair. To keep the cell, it cleared its marker and retained its geometry. To remove a cell, it increased the preceding survivor's span and width, or the following survivor's when removing the first cell. Removing the only cell removed its row. Removing the last row removed the table and kept the required body paragraph. For matched fixed-width inputs, unchanged rows and grid widths survived resolution. The 4900-twip middle-cell control preserved grid widths 1100, 1900 and 1900, and the first survivor covered the first two columns with a 3000-twip width. Its resolved package SHA-256 is `d489a1cf0cbae1b033968e5761b3fac0dda6ad5a06d51faba9806c278f70baf6`. Check the same owner, cell occupancy and geometry in the pending accepted projection and after explicit resolution.

Word's Shift Cells Right command emitted table, row and cell property changes in compatibility mode 15. Its Shift Cells Left command warned that deletion would be untracked. The explicit cell-marker lifecycle controls and the two Word UI command observations establish separate behavior. The final differential also requires library-authored packages reopened and resolved by Word.

Word Reject All on the native Shift Cells Right output left the newly created blank cell and a changed grid. Output SHA-256 `301bf61cae746ac3840d859562df30a698cd0b8903164c9779a1489581648488`. A separate cell-only compound control removed the inserted cell but kept an extra grid column and changed adjacent widths on rejection. Output SHA-256 `e558ccfb87d9c287894064e37163d8c70506267b56310becaa105aee4b74610d`. Both controls distinguish a reversible cell insertion from layout-only or incomplete grid history.

The schema-validated paired-row control has input SHA-256 `070d6e2f986e88f1003b19f1eba81bc81da67cf5134534228ca80f8b1b7532d0`. Open XML SDK 3.0.1 reported no schema errors for both supported versions on the input and each Word output. Word opened both copies without repair. Accept All kept the inserted cell and the current grid widths 700, 400 and 1900, with the adjacent row retaining its text and widths. Output SHA-256 `e7d826fa3924dba34b4fb26997bfa33610484ab55f3ce92241c2f58649b2cdd6`. Reject All restored the prior widths 1100 and 1900 and both original rows with their initial cell widths and spans. Output SHA-256 `b53a568d0dc3616e10824f95a0fbc776990d78780fd77b9bb6105db72d2461b9`. The final physical-source library author generated tracked input SHA-256 `ad71286a471d576e4a72818eba4387f29366891f50f149ec704f491d54aa2a19`. Word 16.115.3 build 26112915 reopened the accept copy without repair. Its Accept All SHA-256 is `1ea0101ab996c5328b04a474c8b776ac5cb201a2d7555217772e1a1cb2868afe`, and the Rust expected outcome matches the body order, stable text, active widths and spans, cell offsets and absence of revisions. Both tracked copies and both library expected outputs report zero schema errors with Open XML SDK 3.0.1 for Office 2019 and 2021. Word reopened the reject copy without repair, and Reject All saved SHA-256 `9d858af3657abf02cef820b3d7af15f1677a6bdd8bc7928dfb386aa37568b2c5`. It matched the Rust expected outcome across original body order, cell text, grid offsets, restored widths and spans, and absence of revisions. Both Word outputs passed the same Office 2019 and 2021 schema checks. An earlier Word replay on separate library input `2b53ecf4a02d284cb5a2537f64113dde50f94158964ab2272e430765622a4437` matched the Rust outcome in both directions, with native Accept All `e80b04d2c2d2ecd098bcdf9051feb478a3c50326609750e236b99a7acf6fcd48` and Reject All `6b4b1af58fd8521c10c617dbcdc24bcab6611bbc83ce3ab679122049f2533ae9`. That receipt applies to the earlier input.

Word reopened the library-authored scalar replacement and whole final-paragraph deletion without repair. Acceptance saved `AΩD` and the unchanged following paragraph, and rejection saved `Aé界D` and that same neighbor. Acceptance of the final-paragraph deletion kept one empty paragraph. Rejection restored its original text. Both Word saves cleared the admitted markers. The scalar outputs have SHA-256 `f88c0743696a303aa6a95ab123530803fa598c633eeb9683127c84eca9f64605` and `d0b6d8d85fde4e9a81fae44b2c73918e8a6db106fa8a9b0fc2092655dee9d91c`.

Word also accepted the library-authored interior paragraph deletion, retaining both neighboring paragraphs, and the library-authored first-cell deletion, expanding its adjacent cell to span 2 and width 3000 twips. The two grid columns and second row were unchanged. Their output SHA-256 values are `523edabfa795acbe050e0528d5b3794b9b87c2156bcb6144139af954132c0d22` and `47945c22523b278306a1c5cb29865300e665eaaca3951b5f0a1186e6ff3967a5`. Additional paragraph, structural and related-story cases remain due.

Word also opened the table-only input without repair. Accepting its single marked cell deletion removed the table and saved one empty paragraph before the original section boundary. Input SHA-256 `64be09fcf0906ac24ae5a9124af99036305980ceeb1fa5d07bf960eb6be0b848`, output SHA-256 `dd3186bbb6c20c482b091a16589c87aa08eb04298433ec9eb1872d8318a0589c`.

Two copies of the consolidated authoring control have input SHA-256 `5a77750441b2b7e4b571d104e6c72fd58d51aa0c4d9262c8eee6391ab6a0d23c`. They cover 14 marker IDs across whole paragraphs, tables, rows, cells, a nested cell, headers, footers and a footnote. Word Reject All matched all compared body, table and related story values and cleared every marker. Output SHA-256 `aa048817fcc18307e1e644768537ce04f7b4d5ff3b18161d87e665b31e3e5c95`. Word Accept All cleared every marker and matched body and related story text and cell ownership. Its auto-fit inserted table changed grid widths from 4680 and 4680 to 4508 and 4852 twips and wrote two explicit zero cell widths. Its nested table collapsed the two grid columns to one 3000-twip column after removal of the first cell. The library preserves the two-column grid and its surviving cell has span 2 and width 3000. Output SHA-256 `ebbe0478edffa9ef60425fda5b989e039582f411b646ab75b1071de28db93cad`.

The fixed-width whole table and multi-row nested control has tracked input SHA-256 `7674365e410b99cd0f3bb112546ae0c8ce006bd3c0e05d682b2a879781fdf902`. Word opened both copies without repair and accepted or rejected all changes. Both resolved snapshots matched the library across body order, nested and top-level table geometry, headers, footers and notes, with all markers cleared. Output SHA-256 `9f3f08889f3b5d40938d87895eaff32f4356af071bd6dac175f7b312d96143aa` and `b7a46ea8054972141e38bef9ee6cffa4a08e05d4010a4925a451511063965c85`.

The library-authored text-box insertion has tracked input SHA-256 `084b6f496afc64723d32f68ea246904ec8022fc67b097127d43ece7fd816d476`. Word reopened without repair and matched the library's accepted and original text inside the box. Both surrounding body paragraphs survived and both saves cleared the box revision. Accepted and rejected SHA-256 values are `a609e9fe56099896cafdf304c8bdf8e4f535e2b31a3f6511a3c55273cdb0e52e` and `9b3fbb5fa2e86693da9541e69885e4db86a2c84e38ab053ba706df289de5b2f9`. Auto-fit and isolated nested-grid normalization, remaining related-story qualification and integrated verification are still due.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| Text and paragraph | Run insertion/deletion wrappers stay in the admitted inline owner. Deleted run text uses `w:delText`. Whole paragraph change uses the admitted paragraph mark under its paragraph run properties and marks contents independently of mark existence. Same empty or stale-location checks occur before mutation. | Word SDK revision example | `s99_tracked_text_and_paragraph_marks_resolve_in_both_views` |
| Table, row and cell | Whole tables are represented through schema-admitted structural row/content revisions. Row markers belong in `w:trPr`. Qualified cell markers belong in `w:tcPr` and use existing insertion and deletion kinds. Empty and final-row/cell cases keep valid table and story structure. Grid-preserving edits retain the existing widths. Full-grid insertion stages the geometry transition and cell as a linked group. Selected resolution changes all members of that group atomically and preserves unrelated revisions, opaque XML, qualified owner boundaries and part custody. | SDK 3.0.1 cell deletion, pinned grid-preserving Word results and pending full-grid controls | `s99_structural_revisions_keep_table_and_cell_grammar` |
| Checked scope and IDs | Reserve distinct modeled revision IDs beyond admitted occupied IDs in deterministic traversal. Exhaustion, unrelated owners, protected/invalid layout placement or non-XML input refuse atomically. Use current mutable owner authority for tables, controls, furniture, comments, notes and text boxes. Imported valid revisions and opaque XML survive unrelated edits. | Source references above and existing checked owner policy | `s99_tracked_story_edits_refuse_stale_and_foreign_owners` |

## Dependency readiness

F-253 and F-254 are done. Before F-292, F-293, F-295 or F-296 starts, the integrated native writer and resolution contract must pass the approved scoped provider gate and independent microscope. Word differential stays due at final acceptance.

The sprint approves a local dependency-prefix gate for the provider contract. All named scoped cases must demonstrate actual RED and GREEN on their intended paths, pass scoped verification and independent microscope, and continue to pass any affected integrated reconciliation before the provider is recorded complete. Native Word and integrated final gates remain due.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A291-1 | Interior scalar replacement, whole paragraph insertion and deletion, and empty text | Exact author, date, distinct IDs, and accepted/original text and paragraph boundary joins | Native, Python, views | s99_tracked_text_and_paragraph_marks_resolve_in_both_views | Word-saved insert/delete original and accepted controls |
| A291-2 | Insert and delete tables, rows and cells including nested cell tables, plus insertion into a full grid | Valid marker placement, correct occupancy and surrounding owner custody. Full-grid insertion publishes valid current geometry. Rejection restores the prior grid. Selecting any constituent revision resolves the whole geometry edit with both views intact. | Structural editing, resolver, Python | s99_structural_revisions_keep_table_and_cell_grammar | Word structural insert, delete, accept and reject, including the full-grid case |
| A291-3 | Body, header/footer, note and text-box edits with stale and foreign owner controls | Correct physical part, imported markup preserved, atomic refusal, repeatable IDs and bytes | Checked story APIs and revision enumeration | s99_tracked_story_edits_refuse_stale_and_foreign_owners | Word-supported related-story rows and installed Python contracts |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Interior scalar replacement, whole paragraph insertion and deletion, and empty text | Exact author, date, distinct IDs, and accepted/original text and paragraph boundary joins | Treating a paragraph mark and its text as the same revision, or counting bytes as scalar offsets. |
| C2 | Insert and delete tables, rows and cells including nested cell tables, then insert into a full row and resolve by a constituent ID and by the whole document in each direction | Valid marker placement, expected current and original grid widths and occupancy, surrounding owners preserved, both resolution entry points recover the intended body | Applying a cell marker without reversible grid history, losing the last-cell grammar, or publishing or resolving only part of the geometry change. |
| C3 | Body, header/footer, note and text-box edits with stale and foreign owner controls | Correct physical part, imported markup preserved, atomic refusal, repeatable IDs and bytes | Allocating IDs or replacing the outer drawing before validating the physical text-box owner. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_tracked_text_and_paragraph_marks_resolve_in_both_views --exact` | Exact author, date, distinct IDs, and accepted/original text and paragraph boundary joins |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_structural_revisions_keep_table_and_cell_grammar --exact` | Valid marker placement and surrounding owners. Full-grid acceptance and rejection establish exact current and original geometry by whole-document and constituent selection, with unrelated revisions preserved. |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_tracked_story_edits_refuse_stale_and_foreign_owners --exact` | Correct physical part, imported markup preserved, atomic refusal, repeatable IDs and bytes |
| Final sprint | differential | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **differential**. Word 16.115.3 build 26112915. Create independent native Word captures, retain input and output SHA-256, native build and operation settings, and inspect initial and resolved state. Remaining native comparisons are pending. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

## Scoped provider checkpoint

The grid-preserving implementation passed the original local provider checks and the independent scoped review. Local evidence covers the three named Rust regressions, the installed Python tracked authoring witness, affected strict Clippy and the checked owner and typing controls. Integration commit `0ff07dc8ed0161f58c6477ce3db4e63a8568e908` retains byte-identical source, tests and HLD from the reviewed worker. The Q-S99-04 extension passes the scoped local provider gate against claim Base `1cf4896c59e1b4fc27ea015085b29bd14bd0de1e`, with true Rust and installed Python RED before the implementation. The existing named Rust cases and installed Python witness check the six-member grid transition, both selected resolutions for each member, the accepted layout, both bulk resolutions and the controlled original widths. The installed witness also exercises ordinary scalar edits on either pending row and atomic refusal of checked tracked edits that would overlap them. Integration commit `381e77c248eb4f48bb8e87cfd0cb7127098f6b0d` retains the exact source, tests and HLD reviewed in microscope pass 14. The integrated local provider checkpoint permits dependent stories to start. Final sprint acceptance and delivery recording remain due.

The retained native comparisons support the grid-preserving and full-grid outcomes recorded above. The independent schema-qualified input also supports each selected group resolution through rdocx. Final acceptance retains the observed earlier Word normalization differences, remaining related-story checks and integrated obligations.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`
- `docs/hld/08-rendering-spec.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

- Public API, PyO3 and XML creation or relocation. Run installed runtime and typing, both WASM target checks, and workspace publication dry run with archive size assertions. Check qualified XML order, unchanged opaque subtree bytes and existing parent/owner refusals.
- External oracle, shared semantics and scope. Capture the pinned native controls, compare the accepted and original observations across named consumers, and check valid and invalid related-story ownership before and after authoring.

## Hash harness

Expect all existing deterministic harness entries to remain unchanged. Record intentional effects only if an existing fixture exercises the revised behavior and the exact difference is reviewed before recording a baseline.

## Implementation checklist

- [x] Integrate and review the grid-preserving scope with its named native and installed Python regressions.
- [x] Implement the full-grid extension against the integrated provider and demonstrate actual scoped RED/GREEN in Rust and installed Python.
- [x] Update the affected HLD sections, verify the expanded source and obtain independent microscope review.
- [ ] Retain the individual final acceptance evidence and verify the integrated sprint.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|----|--------------------------|-----------------------------|--------------------------|
| Q-S99-01 | F-291 A291-1 to A291-3, F-292 A292-1 to A292-3 | Recommend additive explicit tracked operations. Existing setters and ordinary mutation keep their current behavior, and trackRevisions remains a Word settings flag. Making that flag change every library setter is a larger compatibility commitment and changes what existing callers save. | Answered by the user in the S99 consolidated design round: use explicit tracked-edit methods. Existing ordinary mutations retain their behavior. |
| Q-S99-04 | F-291 A291-2 | Word's Shift Cells Right command uses a separate structural representation. The integrated provider handles grid-preserving edits. | Answered by the user after the first provider checkpoint. Include reversible full-grid reshaping in F-291 and verify its own structural acceptance cases. |
