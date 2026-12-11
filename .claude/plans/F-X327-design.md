# F-X327, Evaluate fields in even headers and footers while even and odd headers are off

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

Draft revision 2 of 2026-11-13, written under `/design F-X327 --draft`. The user moved this finding into S96.1 under Q-S961-INT-38 (`docs/sprints/CURRENT_SPRINT.md:346-348` at 8af7366b). It is registered at `docs/hld/14-development-backlog.md:9520-9528` under the title "Evaluate fields in a first-page header part retyped as an even header", which the INT changes to the heading above in every carrier at approval (S2). Every citation is pinned to canonical `sprint/s96.1` at 8af7366b unless it names a custody file. `git diff --stat f9618d84 8af7366b -- crates Cargo.lock Cargo.toml scripts` is empty, so revision 1 runs on f9618d84 still apply to this source. `DESIGN/` below is the custody directory `~/rdocx-temp-custody-20261112/s961-f324-f327-design-1/`, and `DESIGN/r2/` holds the revision 2 runs on an 8af7366b export.

Revision 2 answers design contract pass 1 (`DESIGN/F-X327-design-contract-pass-1.md`, 0 defects, 3 smells, 4 nitpicks) by finding ID. The INT adopted the reviewer's rulings. Revision 1 is kept as `DESIGN/r2/F-X327-design.rev1.md` (sha256 2fd8cda9).

| Finding | Where answered | How |
|---|---|---|
| S1 | Acceptance criteria A6 and A8, Test matrix C4 to C7, Test plan, Rejected alternatives | Mutant M4 keys the branch on an even reference while the setting is off. The aliased default and even header on one relationship kills it. Mutant M5 also unplaces a first reference without `w:titlePg`, and the first-page leg kills it. The explicit `w:val="false"`, the retyped first part and the unreferenced footnote are now legs of the same test, not design probes. All observed on the 8af7366b export |
| S2 | Title, HLD impact, checklist | Retitled. The INT applies the title in every carrier at approval, as for F-X318. `docs/hld/14-development-backlog.md` is in HLD impact, and the commit subject matches the title |
| S3 | A7, Q-F327-2 | The INT answered yes. A7 is the pending, non-gating Word 16.115 observation, carried by the F-X322 session as one extra export |
| Nitpick 1 | Dependency readiness | F-X320, F-X328 and F-X329 are in the overlap inventory, with the F-X329 composition stated |
| Nitpick 2 | The cause | Comments are cited at `field.rs:3282-3284` |
| Nitpick 3 | HLD impact | The HLD 10 sentence states the SEQ and REF consequence |
| Nitpick 4 | Why "not laid out" | The silent parse-drop path does not reach the new branch |
| Q-F327-1 | Open questions | Approved by the INT |

**Outcome (a), a real defect.** rdocx refuses valid input that python-docx 1.2.0 writes by default and that LibreOffice 26.2.5.2 opens and lays out. The refusal is not limited to the synthetic shape.

## Problem

### The reproduction

F-X318 design contract pass 3 (`.claude/reviews/F-X318-design-contract-pass-3.md:29`, `:78-80`) built a document with `set_header` and `set_first_page_header`, then retyped the first-page reference to `w:type="even"`. Reproduced at f9618d84 (`DESIGN/logs/f327-base-probe2.log`, fixture R0). The section reads `<w:headerReference w:type="default" r:id="rId1"/><w:headerReference w:type="even" r:id="rId2"/>...<w:titlePg/>` and settings carry no `w:evenAndOddHeaders`. `evaluate_fields`, `update_fields` and `mail_merge` each fail with exactly

```
source inventory identified 0 of 1 paragraphs in header:/word/headerFirst1.xml
```

and `update_page_fields` succeeds. The refusal does not need a field. R0 has none, and it still refuses. With `set_even_and_odd_headers(true)` on the same document (R0on) every route succeeds.

### Authored documents

python-docx 1.2.0 (the pinned oracle, from the custody environment `rdocx-s96-published-rdocx-0170-verification-1/env-py312`) wrote five documents with `DESIGN/probes/f327_python_docx_fixtures.py`, and the published rdocx 0.17.0 Python package ran `Document.update_fields()` on each (`DESIGN/logs/f327-python-docx-fixtures.log`):

| Fixture | References | `evenAndOddHeaders` | `titlePg` | rdocx 0.17.0 `update_fields` |
|---|---|---|---|---|
| `pd-even-setting-off` | default, even | absent | absent | `RdocxError: source inventory identified 0 of 1 paragraphs in header:/word/header2.xml` |
| `pd-even-setting-on` | default, even | present | absent | ok 0 |
| `pd-first-even-odd-on` | default, even, first | present | present | ok 0 |
| `pd-first-titlepg-off` | default, first | absent | absent | ok 0 |
| `pd-first-even-setting-off` | default, even, first | absent | present | same refusal on `header2.xml` |

python-docx writes an even reference whenever a caller defines `section.even_page_header`, and it leaves the setting to `document.settings.odd_and_even_pages_header_footer`, which defaults to off. Its docstring says the even definition "is ignored unless the document setting `odd_and_even_pages_header_footer` is set True" (`docx/section.py:71-77`), and `_Header._add_definition` adds the reference without touching settings (`docx/section.py:446-450`). So a plain python-docx document with a text-only even header cannot have its fields updated by rdocx. The native probe repeats every row through `evaluate_fields`, `update_fields`, `mail_merge` and `update_page_fields`, with and without added fields, plus an explicit `<w:evenAndOddHeaders w:val="0"/>` and an even footer instead of an even header. Every even-reference row with the setting off refuses on the three evaluation routes, and every other row succeeds (`DESIGN/logs/f327-base-probe2.log`). The CLI `rdocx fields update` refuses `pd-even-setting-off.docx` with the same message and exit 1 (`DESIGN/logs/f327-cli-base-fields-update.log`).

Other consumers accept the shape. LibreOffice 26.2.5.2 converts a two-page variant to PDF with "Odd header" on both pages (`DESIGN/logs/f327-lo-2page-text.txt`). rdocx's own layout leaves the even story out and `update_page_fields` already succeeds on it, which `update_page_fields_writes_body_and_nested_caches_preserving_footer_sources` pins with "the even footer is not laid out while even and odd headers are off" (`crates/rdocx/tests/regression_test.rs:10462-10630`, message at `:10628`). The Word 16 corpus document `corpus/docx/redlined_no_footer.docx` (AppVersion 16.0000, manifest `scripts/docx-corpus-manifest.tsv`) carries the parallel first-page shape, `w:type="first"` references without `w:titlePg`, and rdocx evaluates it.

### ECMA-376 semantics

ECMA-376 Part 1, 17.10.1 `evenAndOddHeaders`, 17.10.5 `headerReference` and 17.10.6 `titlePg`, the clauses `docs/hld/08-rendering-spec.md:2259` already cites. A `headerReference` of type `even` names the even page header of its section. `evenAndOddHeaders` decides whether even pages use it. When the setting is off or absent, the default header is used on every page and the even definition is ignored, not invalid. `titlePg` plays the same role for a `first` reference. The schema places no constraint linking the reference type to the setting. This is the reading `docs/hld/08-rendering-spec.md:2536-2541` implements for layout. The clause text is paraphrased here, and the python-docx docstring above states the same rule.

### The cause

`evaluate_fields_with_policy` (`crates/rdocx/src/field.rs:3181-3392`) builds the layout input (`:3192`) and groups its sequence source nodes by story (`:3195-3208`). It then walks `field_story_parts(source, true)` (`:3224`, defined at `:1004-1037`), which lists every internal header and footer part any section references, of every type (`referenced_header_footer_parts`, `:18862`). For a header or footer part it takes the source nodes of the first laid-out story with that part name (`:3238-3266`). The layout input leaves out an even reference while the setting is off (`header_footer_rel_ids_for_layout`, `crates/rdocx/src/document.rs:53653-53665`, applied at `:55219` and `:55240`), so the part has no laid-out story and gets an empty node list. `evaluate_story` then compares the node count with the paragraph count and refuses (`field.rs:17536-17542`). A first reference is not filtered by `titlePg`, so its part is always laid out and never refuses. Comments, which layout never places, already take `vec![None; paragraphs.len()]` (`field.rs:3282-3284`).

The refusal is present at f9618d84, at 8af7366b (`DESIGN/r2/r2-base.log`) and in the published 0.17.0, so it predates F-X318 and F-X319, as pass 3 said.

## Spec reference

- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", lines 2764-2785, field evaluation: "SEQ and REF include qualified physical related and selected text-box owners. Other fields preserve their established discovery boundary."
- `docs/hld/04-opc-and-packaging.md`, "Relationship types", lines 1100-1118, header and footer reference eligibility and the typed `w:evenAndOddHeaders` setting.
- `docs/hld/08-rendering-spec.md`, "Word watermarks", lines 2536-2541, header variant selection under `w:evenAndOddHeaders`.

## Approach

### The product change

In the header and footer arm of the `sequence_nodes` assignment (`field.rs:3261-3266`), a part that no laid-out story carries takes one `None` node per paragraph, as comments do:

```rust
evaluator.sequence_nodes =
    if matches!(kind, PackageStoryKind::Header | PackageStoryKind::Footer) {
        if input
            .story_part_names
            .values()
            .all(|laid_out| *laid_out != part_name)
        {
            // Layout leaves out an even header or footer while
            // w:evenAndOddHeaders is off, so its paragraphs have
            // no physical source node, as comments have none.
            vec![None; paragraphs.len()]
        } else {
            owners
                .first()
                .map(|(_, nodes)| nodes.iter().copied().map(Some).collect())
                .unwrap_or_default()
        }
    } else {
```

The prototype is `DESIGN/proto/f327-fix.diff` (sha256 853a2b88), producing `field.rs` sha256 85c4d0b7. Nothing else changes.

### Why "not laid out" and not "no owners"

The condition reads the same `input.story_part_names` the layout built, so evaluation follows exactly the inclusion rule layout applies, from one owner. A laid-out part with paragraphs but no source nodes would still be an inventory defect, and the guard keeps refusing it. Testing `owners.is_empty()` would silence that guard too. No fixture can make a laid-out part lose its nodes today, so the choice is recorded rather than tested.

The predicate is also narrower than "any even reference while the setting is off", the cause as Problem words it. A part that one section references as both default and even, on one relationship, is laid out through its default reference and keeps its physical owner. Keying on the reference type (M4) would unplace it. The page-field route already decides placement by the same membership, `input.story_part_names` (`field.rs:3546`), so evaluation now agrees with it.

One other way to be absent from `story_part_names` exists. `build_layout_input` silently drops a header or footer whose `CT_HdrFtr::from_xml` fails (`document.rs:55227`, `:55248`). That path does not reach the new branch. `legacy_story_paragraphs` parses the same part first and refuses with its own error (`field.rs:19244-19246`). Design contract pass 1 tried six malformed variants of an active default header: an undefined entity in a root attribute, a bad character reference, an undefined entity in an unknown child, an undefined entity in text, a bad `w:jc` value and a duplicate root attribute. Five refuse in `legacy_story_paragraphs`, and in the sixth both parsers accept the part and it is laid out.

### Resulting field outcomes

Fields in the unplaced even part keep the established discovery boundary. They are reported, and they are visible because `general_parts` (`field.rs:3219-3223`) already lists every referenced header and footer part. A formula or another field that needs no physical owner resolves as it does in any header. A SEQ has no unique physical accepted source, so it keeps its stored display with the existing `KeepStored` diagnostic "SEQ lacks a unique physical accepted source, stored display retained", and `update_fields` keeps its cache and marks it dirty. The same SEQ in a laid-out header resolves to "Error! Main Document Only.". This follows HLD 10, which limits SEQ and REF to qualified physical owners and promises a stable stored-display fallback (`docs/hld/10-bindings-spec.md:2783-2785`). The text-box arm already does the same when no unique physical node matches (`field.rs:3386`). Turning the setting on makes the part laid out, and the SEQ then resolves as in the odd header (A2). The INT approved this as Q-F327-1.

### What does not change

Layout, rendering, `update_page_fields` and every laid-out header and footer. That includes a part aliased by a default and an even reference, and a first-page part without `w:titlePg`, which layout keeps whatever `titlePg` says (`document.rs:53653-53665`). The odd header in the fixture keeps its node and its "Error! Main Document Only." SEQ result. Mutants M2, M4 and M5 each lose one of these results. Notes, comments and text boxes take other arms. An unreferenced footnote already evaluates (`DESIGN/logs/f327-base-probe2.log`, `boundary-unreferenced-footnote`).

### Semver

No signature changes. `evaluate_fields`, `update_fields`, `update_all_fields`, `mail_merge`, `mail_merge_sections`, `save_with_field_updates`, `to_bytes_with_field_updates`, Python `Document.update_fields` and `update_all_fields`, and CLI `fields update` now succeed on input they refused. A patch-level fix.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A referenced header or footer part that layout leaves out evaluates without a physical owner | `Document::evaluate_fields` (`field.rs:3161`), `update_fields` (`:3395`), `update_all_fields` (`:3407`), `mail_merge` (`:5095`), `mail_merge_sections` (`:5122`), `save_with_field_updates` (`:5259`), `to_bytes_with_field_updates` (`:5269`), Python `update_fields` and `update_all_fields` (`crates/rdocx-py/src/document.rs:17613`, `:17663`), CLI `fields update` (`crates/rdocx-cli/src/commands.rs:2829`) | All reach `evaluate_fields_with_policy`. The layout input owns the inclusion rule | Evaluate, update and save, merge, setting off against on |
| Laid-out header and footer parts keep their source nodes | Same | `owners.first()`, unchanged | Odd header SEQ result unchanged (A1, A2, M2). Aliased default and even part, and first part without `w:titlePg` (A8, M4, M5) |
| Layout and page fields unchanged | `layout`, `update_page_fields` | `header_footer_rel_ids_for_layout`, unchanged | A4, existing `update_page_fields_writes_body_and_nested_caches_preserving_footer_sources` |
| Excluded | `mail_merge_rich`, `mail_merge_sections_rich`, WASM | Do not call `evaluate_fields_with_policy` (the F-X318 pass 3 Q1 even legs merged without refusal) | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Even reference, setting absent or `w:val="false"` | Fields evaluated, no refusal. Formula `= 2+3` resolves `5`. SEQ keeps stored `9`, `KeepStored`, cache dirty after update | `field.rs:3261-3266`, `document.rs:53653-53665` | A1, A3, A6 |
| Same document, setting on | Unchanged from predecessor, SEQ in every header `Error! Main Document Only.` | Same | A2 |
| Even header and even footer | Both arms of the header and footer kind | `field.rs:3262` | A1, M3 |
| Laid-out odd header | Keeps its node and its SEQ result | `field.rs:3238-3266` | A1, M2 |
| One part referenced as default and even on one relationship, setting off | Laid out through the default reference, SEQ `Error! Main Document Only.` | `document.rs:53653-53665`, `:55219` | A8, M4 |
| First reference without `w:titlePg` | Laid out, SEQ `Error! Main Document Only.` | `document.rs:53653-53665` | A8, M5 |
| ECMA-376 17.10.1, 17.10.5 | Even definition ignored, not invalid, while the setting is off | Clauses as HLD 08 cites them, python-docx 1.2.0 `docx/section.py:71-77` | Fact, no product choice |
| Word 16.115 | Whether Word itself writes the shape after "Different Odd & Even Pages" is turned off | Not runnable here | A7, pending and non-gating. python-docx and LibreOffice already establish valid input |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9524`). `docs/sprints/BACKLOG.md:909` and `docs/sprints/CURRENT_SPRINT.md:66` read `pending`. F-X318 and F-X319, the last stories to edit `field.rs`, are `done` (`docs/sprints/BACKLOG.md:900-901`) and integrated (20a0a684, 07975428), so every pin above already includes them. None of the pending S96.1 stories is registered against `field.rs:3261-3266` or `header_footer_rel_ids_for_layout`: F-X320 (story editor, `crates/rdocx/src/document.rs:39889`), F-X321, F-X322, F-X324 to F-X326, F-X328 (rpptx tests) and F-X329 (`crates/rdocx/src/template.rs`), the last three registered at 8af7366b. F-X329 changes header references, because each template range copy gets its own header parts and references. It composes with this story through the layout inclusion rule. A copied default or first reference is laid out and keeps its physical owner, and a copied even reference while the setting is off is unplaced and evaluated without one, as here. F-X329 must not rely on the inventory guard to catch a reference it fails to copy. Whichever of F-X327 and F-X329 integrates later reruns both stories' regressions on the integrated tree. Re-pin at the claim Base by content: the header and footer arm still reads `owners.first().map(...).unwrap_or_default()`, comments still take `vec![None; paragraphs.len()]`, `header_footer_rel_ids_for_layout` still drops even references when the setting is off, and `evaluate_story` still compares the counts. The intake requires landing before the F-X321 claim.

## Acceptance criteria

Fixture, built in code in the test: `Document::new()`, `add_paragraph("Body text.")`, `set_header("Odd header")`, saved and reopened through `OpcPackage`. `/word/header2.xml` (`w:hdr`) and `/word/footer2.xml` (`w:ftr`) are added with their content type overrides and relationships, and the body section gains `<w:headerReference w:type="even" .../><w:footerReference w:type="even" .../>` at its start. Settings carry no `w:evenAndOddHeaders`. The body paragraph, the odd header and both even parts each carry `<w:fldSimple w:instr=" = 2+3 ">stale</w:fldSimple><w:fldSimple w:instr=" SEQ Figure ">9</w:fldSimple>` after their text. "Off" is the document as built. "On" is the same document after `set_even_and_odd_headers(true)`. "Explicit off" is the same document after `set_even_and_odd_headers(false)`, saved and reopened, whose settings then carry `<w:evenAndOddHeaders w:val="false"/>`. Four further documents, each with the same two fields in the body paragraph, complete the test. "Aliased" has one header part `Shared header`, with fields, that the section references as both default and even on the same relationship. "First without titlePg" has a `set_first_page_header("First header")` part with fields and the `<w:titlePg/>` removed. "Retyped" is the F-X318 pass 3 shape, `set_header` and `set_first_page_header` text with the first reference retyped as even. "Footnote" has an unreferenced `add_footnote("Unreferenced note.")`. Each leg reduces to `(name, String)` and one `assert_eq!` compares the vector, so the predecessor shows every leg.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Off, `evaluate_fields` | `= 2+3 Resolved("5") \| SEQ Figure Resolved("1")` for the body, then the even header `= 2+3 Resolved("5") \| SEQ Figure KeepStored {..}`, the odd header `= 2+3 Resolved("5") \| SEQ Figure Resolved("Error! Main Document Only.")` and the even footer as the even header, in section reference order | `evaluate_fields` | `field_updates_accept_even_stories_while_even_and_odd_headers_are_off` in `crates/rdocx/tests/regression_test.rs` | none |
| A2 | On, `evaluate_fields` | All four as before, with every header SEQ `Error! Main Document Only.` | Control, laid-out even parts | Same test | none |
| A3 | Off, `update_fields` then `to_bytes` | Count 8. Odd header caches `[("=", "5", Some(false)), ("SEQ", "Error! Main Document Only.", Some(false))]`. Even header and even footer `[("=", "5", Some(false)), ("SEQ", "9", Some(true))]` | `update_fields`, save | Same test | none |
| A4 | Off, `mail_merge(&[BTreeMap::new()])` and `update_page_fields` | One document, and `0` page fields | Merge, page fields control | Same test | none |
| A5 | Existing controls | Unchanged | Related-story SEQ, REF, PAGEREF, STYLEREF and page field tests | Test plan list | Final gate |
| A6 | Explicit off, and Retyped, `evaluate_fields` | Explicit off gives the A1 outcomes with the odd header first, because saving writes the default reference before the even ones. Retyped gives the body's two outcomes and no refusal | `evaluate_fields`, the backlog's synthetic shape | Same test | none. The python-docx rows stay design evidence in `DESIGN/logs/f327-proto-probe.log` |
| A7 | Word 16.115, the user's session. Open `DESIGN/fixtures/pd-even-setting-off-2page.docx`, confirm page 2 shows "Odd header", turn "Different Odd & Even Pages" on and off once, save as DOCX | Record whether the saved `document.xml` keeps `w:headerReference w:type="even"` and whether `settings.xml` lacks `w:evenAndOddHeaders` or sets it off | Word as producer | none, native observation | Pending and non-gating for approval and completion. The F-X322 Word session carries it as one extra export |
| A8 | Aliased, First without titlePg, Footnote, `evaluate_fields` | Aliased and First without titlePg each give the body's outcomes then `= 2+3 Resolved("5") \| SEQ Figure Resolved("Error! Main Document Only.")`, a laid-out part. Footnote gives the body's outcomes | Laid-out arm, notes arm | Same test | none |

Predecessor RED at 8af7366b: A1, A3, the merge half of A4 and both A6 legs show the refusal, on `header2.xml` or, for Retyped, on `headerFirst1.xml` (`DESIGN/r2/r2-base.log`). A2, the page half of A4 and A8 are controls equal on both. Fixed GREEN: `DESIGN/r2/r2-fix.log`, 2 passed. Revision 1's smaller test gave the same split on f9618d84 (`DESIGN/logs/f327-planned-base.log`, `f327-planned-f327.log`).

Backlog promises: whether rdocx refuses input Word accepts is established with authored even headers and an odd and even document, by python-docx, LibreOffice and the Word corpus analogue (Problem). The Word-saved document the backlog names is A7, pending and non-gating, because the python-docx rows already rule out outcome (b), which needed both "only the synthetic shape refuses" and "Word would not write it". It does, so `evaluate_fields` accepts it (A1 to A4), with predecessor RED and fixed GREEN, independent review and its own labelled commit (checklist), harness unchanged (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Setting off, even header and even footer | Both evaluate | M3, the `None` branch for headers only, refuses on `footer:/word/footer2.xml` (observed RED in A1, A3, A4) |
| C2 | Setting off, laid-out odd header beside the unplaced even parts | Odd header SEQ keeps its physical result | M2, `None` nodes for every header and footer, turns the odd header SEQ into `KeepStored` and its cache into a dirty `9` (observed RED in A1, A2, A3) |
| C3 | Setting off against on | Only the even SEQ outcome differs | A fix that flips the setting or lays out the even story, which would change A2's controls or layout |
| C4 | Explicit `w:val="false"`, and the retyped first part with no field in its header | Both accepted (A6) | A fix that reads only an absent setting, or one that needs a field in the unplaced part. Observed RED on the predecessor |
| C5 | Unreferenced footnote | Unchanged acceptance (A8) | A broadened refusal or relaxation in the notes arm |
| C6 | One part referenced as default and even on one relationship, setting off | Laid out, SEQ `Error! Main Document Only.` (A8) | M4, the branch keyed on "an even reference while the setting is off", turns it into `KeepStored`. Observed RED only on this leg (`DESIGN/r2/r2-M4.log`) |
| C7 | First reference without `w:titlePg` | Laid out, SEQ `Error! Main Document Only.` (A8) | M5, the branch also taken for a first part whose section lacks `w:titlePg`, turns it into `KeepStored`. Observed RED only on this leg (`DESIGN/r2/r2-M5.log`) |

Omitted axes: comments and text boxes take other arms of the same assignment. Python, CLI and the other Rust routes reach this code only through `evaluate_fields_with_policy`, so one Rust test covers them, and the design ran the CLI on both binaries (`DESIGN/logs/f327-cli-base-fields-update.log`, `f327-cli-proto-fields-update.log`, exit 1 then 0).

## Rejected alternatives

- Outcome (b), close without a product change. python-docx writes the shape by default and the published 0.17.0 refuses it, so the input is valid and reachable.
- Drop inactive even parts from `field_story_parts` for evaluation. It changes the established discovery boundary. Their fields would vanish from the results and stay stale on update, unlike an inactive first-page header (`pd-first-titlepg-off`), which is evaluated and updated.
- Lay the even story out, or add it to the layout input without rendering it. It changes the layout input that F-X300 and the deterministic caches share, for an evaluation-only problem.
- Treat an empty owner list as unplaced. It also silences the guard for a laid-out part that lost its nodes.
- Key the branch on an even reference while the setting is off (M4). It unplaces a part that layout places through another reference.
- Treat every inactive variant alike, first parts without `w:titlePg` included (M5). Layout keeps those parts, so it would discard their physical owner.
- Catch the error in the public `evaluate_fields` wrapper. `update_fields`, `mail_merge` and the bindings would still refuse.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `field_updates_accept_even_stories_while_even_and_odd_headers_are_off` in `crates/rdocx/tests/regression_test.rs`, a top-level `#[test]` directly after `update_page_fields_writes_body_and_nested_caches_preserving_footer_sources` (ends `:10630`), using the file's `top_level_field_caches` (`:10443`). The rustfmt-clean text is `DESIGN/r2/f327-test-r2.diff` (sha256 792c2b91) | A1 to A4, A6, A8 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test -- field_updates_accept_even_stories update_page_fields_writes_body_and_nested_caches_preserving_footer_sources` | RED in the new test at A1, A3, A4 merge and A6. The existing test passes (`DESIGN/r2/r2-base.log`) |
| local scoped | regression | Fixed source, same command | GREEN, 2 passed (`DESIGN/r2/r2-fix.log`) |
| local scoped | regression | Mutants on the fixed source, each with sha256 and verified restore. M2 replace the condition with `true` (`DESIGN/proto/M2.diff`, sha256 ef6d0682). M3 add `matches!(kind, PackageStoryKind::Header) &&` to the condition (`M3.diff`, sha256 bbe97daa). M4 replace the condition with "the setting is off and an even reference resolves to this part" (`DESIGN/r2/M4.diff`, sha256 eca540f4). M5 add "or a first reference in a section without `w:titlePg` resolves to this part" (`DESIGN/r2/M5.diff`, sha256 cffa7c17) | All four RED in the new test on the revision 2 test (`DESIGN/r2/r2-M2.log` to `r2-M5.log`). M2 on A1, A2, A3, A6 and both A8 laid-out legs. M3 on A1, A3, A4 merge and A6 explicit off. M4 only on the A8 aliased leg. M5 only on the A8 first-page leg. The existing test stays GREEN, and the restore gives `field.rs` 85c4d0b7. M2 also turns three existing controls RED, `suppressed_styleref_number_keeps_position_and_related_story_refusal`, `f280_ordinary_ref_consumes_related_targets_and_retains_cross_story_positions` and `ordinary_sequence_updates_preserve_related_table_and_control_owners` (`f327-M2-regression-controls.log`, 6 passed, 3 failed) |
| local scoped | regression | Controls on predecessor and fixed: `cargo test -p rdocx --test regression_test -- update_page_fields_writes_body_and_nested_caches_preserving_footer_sources related_only_pageref_discovers_its_body_target f280_ordinary_ref_consumes_related_targets_and_retains_cross_story_positions ordinary_sequence_updates_preserve_related_table_and_control_owners ref_f_targets_related_story_nested_tables_without_flattening_owner_payloads f280_numbered_ref_qualifies_related_nested_cell_target_and_rejects_duplicate_name suppressed_styleref_number_keeps_position_and_related_story_refusal page_fields_in_related_tables_and_controls_keep_physical_owners sectioned_mail_merge_scans_header_references_in_block_content_controls` | 9 passed on both (`f327-base-regression-controls.log`, `f327-proto-regression-controls.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --lib -- -D warnings`, `cargo clippy -p rdocx --test regression_test -- -D warnings`, `python3 scripts/prose_check.py` | Pass. Both clippy runs and rustfmt passed on the prototype (`proto-clippy-rdocx-lib.log`, `f327-proto-clippy-regression-test.log`), and the revision 2 test passed clippy and `cargo fmt --all --check` at 8af7366b (`DESIGN/r2/r2-clippy.log`, `r2-fmt.log`) |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", line 2785: after "Other fields preserve their established discovery boundary." add "A referenced even header or footer that layout leaves out while `w:evenAndOddHeaders` is off is still evaluated, without a physical owner, so SEQ and REF there keep their stored display."
- `docs/hld/14-development-backlog.md`, `### F-X327` at line 9520: the INT retitles the heading to "F-X327, Evaluate fields in even headers and footers while even and odd headers are off" at approval, with `docs/sprints/BACKLOG.md:909` and `docs/sprints/CURRENT_SPRINT.md:66`, as for F-X318. Completion adds one sentence to the story body: "Outcome (a): python-docx 1.2.0 writes an even reference with the setting off by default, and the fix evaluates such a part without a physical owner."

## Risk routing

- **Shared semantic behavior with multiple consumers**: one input through evaluate, update and save, merge and page fields, setting off against on (C1 to C3).
- **Compatibility**: the ECMA-376 clauses and the python-docx 1.2.0 source are pinned in Problem. The Word check is A7, pending and non-gating.
- **Cached read facts or projections**: not triggered. Evaluation reads a fresh staging clone and layout input, and no cache is added or invalidated.
- Not triggered: no parser or serializer, unit, layout rule, crate edge, public API change, trait, generic, module, file, flag or binding change.

## Hash harness

Unchanged. The samples call no field evaluation route, and the change is confined to header and footer parts that layout leaves out. On the prototype, which also carried the F-X324 change, `python3 scripts/hash_harness.py --check` reported 49 entries matching (`DESIGN/logs/proto-hash-harness.log`).

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states
- [x] Predecessor RED with only the new test added, own target
- [x] Product: the `None` branch of the header and footer arm as Approach shows
- [x] GREEN, then M2 to M5 with sha256 and verified restore
- [x] Controls on predecessor and fixed with equal per-test outcomes
- [x] fmt, both clippy runs, prose check
- [x] HLD 10 sentence and the HLD 14 outcome sentence under the title the INT applied
- [x] Independent `/microscope` review
- [ ] Record A7 when the F-X322 Word session returns, or carry it as pending at completion
- [x] Labelled behaviour commit `F-X327, evaluate fields in even headers and footers while even and odd headers are off`, with `Tests,` and `Harness, unchanged` trailer lines
- [ ] Final sprint: `/verify --full` with the hash harness and the Python suite

## Contract closure

The backlog asks first to establish whether Word input reaches the refusal. Problem answers with an oracle-authored document and the published package, so outcome (a) applies, and every promised route has an entry point and an A-ID: evaluation (A1, A2), update and save (A3), merge and page fields (A4), existing controls (A5), the explicit setting and the synthetic shape (A6), the Word observation (A7, pending) and the laid-out and notes controls (A8). Both header and footer arms are covered (M3). The laid-out arm is protected (M2), and the predicate is pinned to layout inclusion rather than reference type (M4) or variant activity (M5). The SEQ outcome in an unplaced part follows the existing HLD 10 rule and is stated once. No public signature, cached projection, numeric conversion, XML placement or performance budget is involved. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F327-1 | F-X327 A1, A3 | SEQ in an unplaced even part keeps its stored display, marked dirty, while a laid-out header SEQ shows `Error! Main Document Only.`. Recommended: accept, as HLD 10 limits SEQ and REF to qualified physical owners. The alternative special-cases related-story SEQ without a node, which the backlog does not ask for | Answered: accepted, approved by the INT on 2026-11-13, adopting design contract pass 1 |
| Q-F327-2 | F-X327 A7 | One check in the user's Word 16.115 session, as A7 states. It settles whether Word itself writes the shape | Answered: yes, by the INT on 2026-11-13. A7 is pending and non-gating for approval and completion, and the F-X322 session carries it as one extra export |
| Title (pass 1 S2) | F-X327, HLD 14, every carrier | The registered title names the synthetic shape. The defect is any even reference with the setting off | Answered: retitle as "Evaluate fields in even headers and footers while even and odd headers are off" in every carrier. The INT applies it at approval, as for F-X318 |

## INT approval, 2026-11-13

The claude INT approves revision 2 (sha256 c7e4dad7) after design contract passes 1 and 2, the last with 0 defects, 0 smells and 2 nitpicks (`.claude/reviews/F-X327-design-contract-pass-2.md`). Outcome (a) holds: a real defect, since python-docx writes even references with the setting off by default. The title is applied in every carrier at approval, including `features.F-X327.title` in the run state. A7, the pending non-gating Word 16.115 check, is carried by the F-X322 Word session and recorded in `docs/sprints/CURRENT_SPRINT.md`. The pass 2 nitpicks are for the implementer: re-pin by content at claim, and note that F-X330 does not overlap.

## INT clarification, HLD 10 field outcome wording, 2026-11-13

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f327-impl-1/reviews/F-X327-microscope-pass-1.md`, D1). The HLD impact sentence above says SEQ and REF in an unplaced even part keep their stored display. That is wrong for REF: `evaluate_ref` needs a physical source only for `\p` and the numbering switches, so a plain REF, `REF \h` and a REF to a bookmark inside the even part resolve and `update_fields` rewrites their caches. The code is correct. The HLD 10 sentence instead says that in such a part SEQ and STYLEREF keep their stored display, as REF does with `\p` or a numbering switch, while other fields, plain REF included, evaluate normally. The regression test adds a plain REF and a STYLEREF to its even part to pin that sentence, puts a field in the footnote leg so that leg catches a relaxation as well as a refusal, and checks that the MERGEFIELD in the even header is merged.

## INT clarification 2, REF numbering switches, 2026-11-13

Recorded by the claude INT from microscope pass 2 (`~/rdocx-temp-custody-20261112/s961-f327-impl-1/reviews/F-X327-microscope-pass-2.md`, D1). The first clarification wrongly grouped REF numbering switches with `\p`. `evaluate_ref` passes the caller's numbering as an optional value that only `\r` uses, falling back to full context, so `REF \n`, `\r` and `\w` resolve in an unplaced even part exactly as in a laid-out header. The HLD 10 sentence therefore says that there SEQ and STYLEREF keep their stored display, as REF does with `\p`, while other fields, plain REF and REF with a numbering switch included, evaluate normally. The regression test adds a `REF \n` to a numbered target in the even part to pin it.

Checklist note, 2026-11-13, claude INT at batch integration: the local items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f327-impl-1`, with one folder per review pass, and the worker ticked them in its behaviour commit. Predecessor RED held on the five refusing legs, M2 to M5 and M9 were RED on their targets, and microscope passes 1 to 3 ended at 0 defects and 0 smells after the two HLD 10 wording corrections recorded above. Pass 1 nitpicks are AS_BUILT notes: a part referenced both as an even header and a default footer still refuses as on Base, and the reviewer's surviving M6 is the recorded trade-off of deciding by layout inclusion. A7 stays pending for the Word 16.115 session.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the F-X329 composition, which reruns this regression. It actually passed predecessor RED and fixed GREEN, mutants M2 to M5 and M9, the nine named controls, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope passes 1 to 3 ending at 0 defects and 0 smells. The source is integrated at `40103978`, the squash of the reviewed worker head `f933524b`. A7 and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
