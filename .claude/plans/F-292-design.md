# F-292, Property revisions and move ranges

**Status**: completed
**Sprint**: S99
**Size**: L
**Depends on**: F-275, F-291

## Problem

`revision.rs` reads and resolves property and move markup, while generic story operations publish ordinary moves and property changes. This story adds checked authorship for property snapshots and paired moves, including their pending and resolved views.

## Spec reference

- HLD03, Comparison source and analysis ownership. HLD08, Word revision views. HLD10, Word checked XML owner authority. HLD14, F-292.
- [Word paragraph property changes and named move ranges](https://learn.microsoft.com/en-us/office/open-xml/word/how-to-accept-all-revisions-in-a-word-processing-document).

## Approach

Use `Document::revise_story_properties(&mut self, at: &StoryPropertyLocation, change: StoryPropertyChange, author: &str, timestamp: &str) -> Result<Option<i32>>`. `StoryPropertyLocation` has variants `Item(ContentLocation)`, `TableRow { table: ContentLocation, row: usize }`, `TableCell { table: ContentLocation, row: usize, cell: usize }` and `MainSection { body: StoryId, index: usize }`. The caller supplies a current checked item, a current checked table with zero-based row and cell positions, or a current checked body owner with a zero-based section position. The section position includes the final body section. Invalid owner and payload combinations refuse before mutation. Existing `ContentLocation` users keep their current addressing rules.

The exact typed payloads are `Paragraph(CT_PPr)`, `Run { index: usize, value: CT_RPr }`, `Table(CT_TblPr)`, `Row(CT_TrPr)`, `Cell(CT_TcPr)`, `Numbering(Option<(u32, Option<u32>)>)` and `Section(CT_SectPr)`. An unchanged typed payload returns `None`. `Document::move_tracked_runs(&mut self, source: StoryRunRange, destination: StoryRunPosition, author: &str, timestamp: &str) -> Result<Vec<i32>>` and `move_tracked_content(&mut self, source: &ContentLocation, destination: &ContentLocation, author: &str, timestamp: &str) -> Result<Vec<i32>>` stage both sides together.

Paragraph and numbering revisions own the base paragraph properties. Keep the current paragraph-mark run properties and the current section properties in place. The prior paragraph snapshot contains only the base paragraph properties. A Rust paragraph payload that changes either independent child refuses before publication. The Python paragraph copy uses the source's base paragraph properties and keeps those two destination children.

Author inline and whole-paragraph moves within one checked physical story. Admit body and related paragraph owners that support the qualified placement and source custody checks. Whole-paragraph moves use paired endpoints, paragraph-mark revisions and the corresponding run revisions. Refuse unsupported block kinds and incompatible or foreign story owners atomically. F-295 covers table structure in comparison output.

Python `revise_story_properties(at: ContentLocation | SectionHandle, source: ContentLocation | SectionHandle, property_kind: Literal['paragraph','run','table','row','cell','numbering','section'], author: str, timestamp: str, *, run_index: int | None = None, row_index: int | None = None, cell_index: int | None = None, source_row_index: int | None = None, source_cell_index: int | None = None) -> int | None` reads the source's typed property from the same document. Require `run_index` on the run path. Row and cell paths use checked table locations and require their applicable destination and source indices. The section path requires two checked section handles from the current document. Refuse missing or extraneous arguments for each kind. Checked source and destination handles provide Python move arguments. Keep existing checked replace and move paths as ordinary operations under Q-S99-01.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Property snapshots | `revise_story_properties`, Python source-backed setter, F-295 comparison publication | Extract old property as-is and stage new typed properties at the physical owner | Layout current view, rejection restores old property, related story reopen |
| Move pairing | `move_tracked_runs`, `move_tracked_content`, revision reader/resolver, F-295 | Checked source and destination and shared move name decide both placements before publish | Pending source/destination, accept, reject and malformed half-pair refusal |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Source-built local witnesses and exact Word acceptance evidence are planned.

Word 16.115.3 build 26112915, compatibility mode 15, wrote the previous empty `w:rPr` and `w:pPr` snapshots when applying bold and center alignment under tracking. The current paragraph properties stored alignment and paragraph-mark run properties before `w:pPrChange`. The current text run stored bold with a previous empty `w:rPr` under `w:rPrChange`. SHA-256 `17c37787aee5bd784cef1b5f957552a72666962aa6a88aa16e8532888482fc13`.

Word Accept All retained bold text and center alignment, and Reject All restored their absence. Both actions preserved the two paragraphs in order and consumed all property changes. Accepted SHA-256 `ad575d11221a7d17af15312223eedb47a9319ea6ac47ef2ea9b029679508f3d1`. Rejected SHA-256 `bc894b0861c0fa11cb56a678995a36eea86627b25b67f42c0173b63ae0643b00`.

Cutting a selected passage and pasting it at another paragraph in the same tracked document emitted two paired move ranges with a shared name and distinct source and destination revision IDs. Word separately tracked the space it introduced at the paste boundary. SHA-256 `2d50bb6dc7e03bd9ee0ffa28a1b38c09952e77562ffeff6866e230898b398bca`. Full authoring and resolution differentials remain due.

Under tracking, applying numbering wrote level 0 and number ID 1 under current `w:numPr`, with the former empty paragraph properties under `w:pPrChange`. SHA-256 `e55997bbc68becd3690e4044d5da628de015b6c4a5935f65e459c496c895357d`. Removing that numbering from an accepted numbered baseline omitted current `w:numPr` and retained prior number ID 1 under `w:pPrChange`. SHA-256 `24361ec029ad6ee564ee8803e30b35513729a51aa9a85286bed7914bd69fc270`. Selecting Narrow margins kept an ordered `w:sectPrChange` with the prior 1440-twip margins, while the current outer margins were 720 twips. SHA-256 `9a6945754c6687319b085d24770564e89ef7fc106a7d0f83aa4d96fa6deb254e`. Library-authored and directly resolved property-family controls remain due.

Changing table alignment to Center, disallowing the first row to break across pages and setting its first cell to Bottom in one Word Table Properties action wrote `w:tblPrChange`, `w:tblGridChange` and four `w:tcPrChange` snapshots. The first row gained `w:cantSplit` and centered alignment in `w:trPr`. This combined action emitted no `w:trPrChange`. SHA-256 `505dc78d48aa3f6d7ec2ec6551241ad5ca766e0d0b8b920f6b7cc11333a39fbf`.

Word Accept All retained table and row alignment, the no-split setting and the bottom cell alignment. Reject All removed those settings. Both consumed all property revisions from the combined input. Accepted SHA-256 `2a46c316215ed1fd0c86dededadd97d38a252b19e933e2621d84424c9d2fcce1`. Rejected SHA-256 `3887756da809f117b9e0f2dd68cab978dad97f0ab60644c0aea4db768b263a7a`.

Setting only the first row's height to 1276 twips in Word wrote table, grid and cell history alongside the current row height. SHA-256 `4c408eaf23134eb1e1278e381723305ec9e05f9c1f566ec5e969c1ceeb63a94d`. To isolate the explicit row property form, a synthetic control used the same current height and an empty prior row property snapshot under `w:trPrChange`. Input SHA-256 `a7c2024d59a4a1fafd0a5b02608464c22296fa46c82f4bf08c146bfcca4e6b64`. Word opened both copies without repair. Accept All retained the height and Reject All removed it. Both consumed the row property revision. Accepted SHA-256 `a02bb8e342a805510d72d3369ec6b88e2f5d92e71676b32262a2852e46065cbe`. Rejected SHA-256 `dbfb7505e0d19fd715f22045521a02da7e3a3840d89eaeaa3b9e1b8cc335b3d7`. The input and both outputs passed Open XML SDK 3.0.1 validation for Office 2019 and 2021.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| Property families | Write `pPrChange`, `rPrChange`, `tblPrChange`, `trPrChange`, `tcPrChange` and `sectPrChange` only in their matching owner properties, with one old property snapshot and schema child order. Numbering maps to the existing `CT_PPr.num_id` and `num_ilvl` fields. `None` clears direct numbering properties, while `Some((0, None))` preserves an explicit off value. A stored prior state distinguishable from either new value must return on rejection. New numbering set and clear use the qualified Word paragraph property history. Imported numbering insertion markers retain the existing resolution behavior. Include the first/last section and row/cell distinctions. | Word SDK property example and full schema checks due | `s99_property_changes_restore_each_physical_owner` |
| Pair integrity | Distinct run revision IDs, paired range endpoints per side and one deterministic shared move name. Reject self-overlap, foreign or stale owners and unproved relationship transfers before mutation. Consume complete paired moves atomically in selected revision operations. Unknown imported siblings remain source-owned. | Word SDK move source and destination sections | `s99_move_pairs_resolve_atomically_and_preserve_unrelated_story` |

## Dependency readiness

F-275 and F-291 are done. F-292 completes its approved local dependency-prefix provider checkpoint on `sprint/s99`, unblocking F-295 for local implementation.

The sprint approves a local dependency-prefix gate for the provider contract. All named scoped cases must demonstrate actual RED and GREEN on their intended paths, pass scoped verification and independent microscope, and continue to pass any affected integrated reconciliation before the provider is recorded complete. Native Word and integrated final gates remain due.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A292-1 | Every property family and numbering set, clear and no-op across direct/nested owners | Correct typed snapshot, distinct owner, whole rejection and acceptance, stable no-op | Native, Python, renderer, resolver | s99_property_changes_restore_each_physical_owner | Word-authored property history and resolved views |
| A292-2 | Inline and whole-paragraph forward/backward moves, paired endpoints and an intersecting range | One valid linked pair across source/destination, atomic selection and both views | Checked moves, revision enumeration, F-295 | s99_move_pairs_resolve_atomically_and_preserve_unrelated_story | Pinned Word move and repair-free reopen controls |
| A292-3 | Valid related placement versus wrong parent, stale handle and unmatched imported pair | Publish only valid owner and related-part state, preserve opaque siblings and refuse without changes | Typed and Python clients | s99_revision_moves_reject_stale_or_invalid_owner_pairs | Word-related story parity and typed smoke |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Every property family and numbering set, clear and no-op across direct/nested owners | Correct typed snapshot, distinct owner, whole rejection and acceptance, stable no-op | Saving the new properties as the rejection snapshot or attaching numbering to the wrong paragraph. |
| C2 | Inline and whole-paragraph forward/backward moves, paired endpoints and an intersecting range | One valid linked pair across source/destination, atomic selection and both views | Writing one move side or resolving a linked move as two unrelated edits. |
| C3 | Valid related placement versus wrong parent, stale handle and unmatched imported pair | Publish only valid owner and related-part state, preserve opaque siblings and refuse without changes | Allowing a valid source to publish into an invalid destination or crossing a stale selection. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_property_changes_restore_each_physical_owner --exact` | Correct typed snapshot, distinct owner, whole rejection and acceptance, stable no-op |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_move_pairs_resolve_atomically_and_preserve_unrelated_story --exact` | One valid linked pair across source/destination, atomic selection and both views |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_revision_moves_reject_stale_or_invalid_owner_pairs --exact` | Publish only valid owner and related-part state, preserve opaque siblings and refuse without changes |
| Final sprint | differential | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **differential**. Word 16.115.3 build 26112915. Create independent native Word captures, retain input and output SHA-256, native build and operation settings, and inspect initial and resolved state. These captures are pending. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md` for the integrator to reconcile the capability row before recording delivery status.
- `docs/hld/08-rendering-spec.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

- Public API, PyO3 and XML creation or relocation. Run installed runtime and typing, both WASM target checks, and workspace publication dry run with archive size assertions. Check qualified XML order, unchanged opaque subtree bytes and existing parent/owner refusals.
- External oracle, shared semantics and scope. Capture the pinned native controls, compare the accepted and original observations across named consumers, and check valid and invalid related-story ownership before and after authoring.

## Hash harness

Expect all existing deterministic harness entries to remain unchanged. Record intentional effects only if an existing fixture exercises the revised behavior and the exact difference is reviewed before recording a baseline.

## Implementation checklist

- [x] Reconcile the approved signatures, supported XML owners, and provider boundaries against the integrated Base.
- [x] Run the named local RED/GREEN regressions across native and installed Python callers where exposed.
- [x] Update the listed HLD sections, pass scoped verification and obtain independent microscope review.
- [ ] Retain the individual final acceptance evidence and verify the integrated sprint.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|----|--------------------------|-----------------------------|--------------------------|
| Q-S99-01 | F-291 A291-1 to A291-3, F-292 A292-1 to A292-3 | Recommend additive explicit tracked operations. Existing setters and ordinary mutation keep their current behavior, and trackRevisions remains a Word settings flag. Making that flag change every library setter is a larger compatibility commitment and changes what existing callers save. | Answered by the user in the S99 consolidated design round: use explicit tracked-edit methods. Existing ordinary mutations retain their behavior. |

## Local provider checkpoint

The integrated source on `sprint/s99` passed the named local RED and GREEN Rust regressions (`s99_property_changes_restore_each_physical_owner`, `s99_move_pairs_resolve_atomically_and_preserve_unrelated_story`, `s99_revision_moves_reject_stale_or_invalid_owner_pairs`), adjacent F-291 controls, all 49 `revision::` unit tests, installed Python runtime tests (`test_s99_property_revisions_cover_all_seven_families_and_arg_validation`, `test_s99_tracked_moves_resolve_atomically_and_reject_invalid_handles`, `test_s99_explicit_tracked_text_and_owned_row_handles`), `mypy --strict`, F-292 `mypy.stubtest`, Clippy, formatting, WASM checks, and independent microscope pass 4 (0 defects, 0 smells). This qualifies F-292 as a local provider for F-295. Native Microsoft Word 16.115.3 differentials, Open XML SDK validation, full workspace tests, crates.io dry run, and hash harness checks remain pending for the final integrated sprint gate.

## S99 acceptance waiver

On December 19, 2026, the user approved completing F-292 for S99 on its reviewed integrated implementation and passing local tests. The final Microsoft Word Accept All and Reject All differential and the final Open XML SDK validation are waived for S99. Both checks remain unverified. The existing local provider evidence remains the basis for acceptance. The waiver applies only to F-292 and supplies no native result.
