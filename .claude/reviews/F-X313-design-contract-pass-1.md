# F-X313, design contract, pass 1

**Reviewed**: `/private/tmp/s961-f313-design-1/F-X313-design.md`, draft revision 2, sha256 5f67a3d1f4c4c5963fab29fd7e8457c7cd8e160ce5c80e14da8050da4bdf0ef1, 269 lines, pinned at canonical 972180c0. Story: `docs/hld/14-development-backlog.md:9371-9381`. Probes: `/private/tmp/s961-f313-design-1/scripts` and `logs`, run on wheels 3344584e and 8bee753c.
**Reviewer**: claude, independent of the author. No build, test or probe was run. Source was read at canonical 972180c0, and the probe logs were read as recorded.
**Verdict**: 0 defects, 2 smells, 3 nitpicks

The user decisions Q-S961-INT-12 and Q-S961-INT-16 to Q-S961-INT-19 are binding and are not reopened here.

## Defects

None.

## Smells

### S1. The planned HLD 04 sentence claims more than the inventory covers, and is false while F-X315 is pending
`/private/tmp/s961-f313-design-1/F-X313-design.md:227`

The sentence is appended to the HLD 04 identifier paragraph (`docs/hld/04-opc-and-packaging.md:1242-1253`). That paragraph covers relationship, bookmark, comment, drawing, numbering-instance and abstract-numbering identifiers. The sentence reads: "Python writers and the HTML and Markdown importers return such a failure as an error before any change. Only the documented infallible Native facades ... panic on it." It has two problems:
- **"Such a failure" covers every identifier kind in the paragraph.** The inventory and acceptance rows cover only relationship ids and numbering-instance ids (`F-X313-design.md:19-69`, A1 to A9). Nothing probes bookmark, comment or drawing id exhaustion on a Python writer, so the universal claim is unproven.
- **"Only the documented infallible Native facades ... panic on it" is false at F-X313 completion.** The plan itself records that Native `mail_merge_rich` and `mail_merge_sections_rich` return `Result` but panic through `embed_image` at `crates/rdocx/src/field.rs:8139` (`F-X313-design.md:69`). That repair is F-X315 (`docs/hld/14-development-backlog.md:9395-9405`), which depends on F-X313. So after F-X313 lands, the HLD would state a property the code does not have.

Required: narrow the sentence to relationship and numbering identifiers, the scope actually inventoried. Name the rich mail merge exception until F-X315, or drop the "Only ..." clause.

### S2. A1's expected observation fails a correct implementation on one of its four placements
`/private/tmp/s961-f313-design-1/F-X313-design.md:171`

A1 has four placements: `_fx310_body_paragraph("direct")` and `("block_control")`, `_fx310_cell_or_related("cell")` and `_fx310_link_owner("cell")`. It expects the "held paragraph text `"held body"` and run count unchanged". `_fx310_cell_or_related("cell")` returns the empty first paragraph of `add_table(1, 1)` (`crates/rdocx-py/tests/test_core.py:14612-14620`), whose text is `""` with no run. A test written to this row fails on a correct fix.

Separately, the planned helper is built on `_fx261_replace_part`, which returns a new `Document.from_bytes` (`test_core.py:12089-12100`). So the "held" paragraph has to be fetched from the exhausted document, not carried over from the fixture's document.

Required: state the expectation as text and run count equal to their values before the call, and say the paragraph is taken from the exhausted document.

## Nitpicks

- `F-X313-design.md:161`, `:178`. A8 pins only the payload suffix of `add_list_definition`. The text the user accepted under Q-S961-INT-18, `an in-memory document can add a list definition`, is therefore not asserted, so a helper wrapper with a different prefix would pass. Assert the whole payload, for example `an in-memory document can add a list definition: Other("numbering relationship allocation failed: relationship id range is exhausted")`.
- `F-X313-design.md:119`, `:217`. H5 discriminates only the first `0` sentinel, the invalid-level return at `crates/rdocx/src/document.rs:45333-45340`. The second, the `validate_numbering_graph` failure at `:45370-45372`, has no acceptance row or mutant. The `merge_list_level(...).expect("list level was validated before staged allocation")` at `:45366-45367` also stays inside the helper. That is fine because it is unreachable, but Approach does not say so.
- `F-X313-design.md:237`, `:221`. Risk routing calls "Public API of a published crate" not triggered. But the plan changes the behaviour of published `rdocx` functions (fallible importers that panicked now return `Err`) and a panic text, and it states semver at `:139`. The routing row asks for the semver statement plus `cargo publish --dry-run` and the `.crate` size assertion (`.claude/skills/risk-routing.md:28`). The final gate row at `:221` names `/verify --full` but not its packaging step. Mark the row triggered and name that step, as F-X311 did.

## Verified

### Inventory

- **Binding calls to infallible writers.** I grepped `crates/rdocx-py/src`, `crates/rdocx-cli/src` and `crates/rdocx-wasm/src` for every writer in `logs/in-memory-expects.txt`. The only production binding call is `crates/rdocx-py/src/paragraph.rs:614`. The rdocx-py hits at `document.rs:21954` and `:22199`, and the WASM hits at `crates/rdocx-wasm/src/lib.rs:138` and `:144`, are inside `#[cfg(test)]`. The CLI calls none of them directly.
- **Indirect production callers** (`logs/infallible-callers.txt`):
  - `html.rs:3331`, `:3970` and `:4144` are covered.
  - `html.rs:3359` (`set_list_level`) runs only after a definition exists.
  - `html.rs:4187` is `Paragraph::add_picture`, which reserves nothing.
  - `add_background_image` and `add_anchored_image` have no binding.
  - The `store_image_part` `.expect` sits on `reserve_part_name` (`document.rs:6520-6537`), which loops and never returns `Err`.
  - `replace_rich_run` is reached only from `mail_merge_rich` and `mail_merge_sections_rich`, which have no binding. Python `render_template` goes through `Document::render_template`, not the rich merge.
  - ODT and RTF have no binding or CLI template path.
- **Python HTML importers.** Python `from_html` and `open_html` pass `template = None` to `imported_text` (`crates/rdocx-py/src/document.rs:13344`, `:13354`), so they always start from `Document::new()`.
- **CLI.** `rdocx convert --template` reaches `open_markdown_with_local_images` and `open_html_with_local_images` (`crates/rdocx-cli/src/commands.rs:782-786`), as the plan says.
- **Already-raising rows.** Each row in `F-X313-design.md:37-61` matches its recorded outcome in `logs/exhaustion-inventory-fixed.json`, `numbering-id-probe-fixed.json` and `importer-extra-probe-fixed.json`. Each panicking row, with its exact payload, matches `exhaustion-inventory`, `template-probe`, `numbering-id-probe`, `importer-extra-probe` and `cell-xml-probe`.
- **Already-raising routes stay unchanged.** They use their own checked admissions or the story importer route (`html.rs:4140-4142`, `:3962-3967`). The plan touches neither those routes nor `rdocx_to_pyerr`.

### Binding placement

The `_ if url.chars().all(oxml_core::xml::is_xml_1_0_character)` arm uses the same `pub` predicate (`crates/oxml-core/src/xml.rs:391-396`) that `try_add_hyperlink_relationship` uses. So the carriable branch can never raise the URL `XmlError`.

The admission `add_external_relationship_checked` (`document.rs:32064-32087`) reserves through `reserve_relationship_id_checked` and `ensure_relationship_capacity` (`:6392-6414`, `:6502-6518`). Neither reads the target. So `try_add_hyperlink_relationship("")` on `candidate.clone_for_staging()`, which takes `&self`, reports exhaustion exactly as the real admission would and leaves `candidate` untouched. The invalid branch then stages the same unchecked relationship as today.

The new error fires at the current panic point (`paragraph.rs:614`). That is:
- after `validate`, the `anchor`, missing-`url` and `#` refusals (`:1082-1094`) and `location.read` (`:603-605`)
- before the tooltip edit, the two-level route, the F-X310 and F-X311 checks and publication

On a non-exhausted document the outcome is unchanged, so the pinned cell message stands. I checked it: `logs/cell-xml-probe-fixed.json` records exactly `OPC package error: /word/_rels/document.xml.rels holds U+0001 at line 7, column 140, a character XML 1.0 cannot carry`. P3 is the right discriminator for a probe on the real candidate.

Every invalid-URL input on the non-Related arm is refused later: the Body URL check, the cell edit through `replace_story_content`, or the two-level route. So the probe clone costs only on inputs that are always refused. The Related arm is untouched.

### Importer helpers

- **`stage_embedded_image`.** It is the `embed_image` body (`document.rs:42986-42996`) with `?`. The kept `.expect("an in-memory package cannot exhaust every relationship identifier")` keeps the exact payload `...: Other("relationship id range is exhausted")` that `template-probe-fixed.json` records.
- **Hash harness.** `add_background_image` calls `candidate.embed_image(...)` (`:42836`), so its success output is unchanged. `generate_all_samples.rs:130` and `:1453` exercise it. The samples call none of `add_list_definition`, `add_hyperlink_relationship`, `append_hyperlink` or the importers (grep), so the harness statement is accurate.
- **`stage_list_definition`.** Both `.expect`s become `?`, and both `return 0` become `Ok(0)`. The importer call becomes the `match` the plan gives, since `unwrap_or_else` cannot propagate. HTML levels are always `decimal` or `bullet`, so the importer never reaches the invalid-level sentinel.
- **Accepted change.** The single list panic text is the only change to an infallible writer's observable behaviour, as Q-S961-INT-18 accepts.
- **`stage_hyperlink_relationship` to `pub(crate)` at `html.rs:4144`.** It keeps the unchecked admission. So F-X311 `url_importers` (`from_html` U+FFFF as `PackageError`) holds, and H2 discriminates the checked alternative.

### Error class

`rdocx_to_pyerr` maps `Error::Other` to `RdocxError` with the bare display (`crates/rdocx-py/src/lib.rs:117-134`). The Python importers map through the same function (`document.rs:10426`, `:10438`), and the importer errors are not rewrapped (`html.rs:356-361`, `:405-409`). The three exact messages match the recorded sibling outcomes:
- "relationship id range is exhausted"
- "numbering relationship allocation failed: relationship id range is exhausted"
- "numbering instance id range is exhausted"

### Discrimination

| Mutant | Fails |
|---|---|
| P1 | F-X311 `url_order` and `url_routes` |
| P2 | `exhausted_order`, at the bad-URL step |
| P3 | `cell_message`, because of the extra relationship line |
| P4 | `exhausted_links`, by exact type |
| P5 | the cell legs |
| H1, H3, H4 | A7 and the Python importer legs |
| H2 | F-X311 `url_importers` |
| H5 | A8 |

Each mutant's claimed RED follows from the source above. The cross-checks that P mutants leave the importer legs GREEN and H mutants leave the binding legs GREEN are sound, because the two edits share no code path. Apart from the nitpicks above, every acceptance row has a discriminator or is explicitly a control.

### Pins

These all hold at 972180c0:
- **`test_core.py`:** `:757`, `:3833`, `:6332`, `:12083`, `:12089`, `:14589`, `:14612`, `:14623`, `:14861`, `:14880`, `:14892`, `:14910`, `:15030`, `:23830`, `:23845`.
- **`document.rs`:** `:39146`, `:42986`, `:43175`, `:43189`, `:45332`, `:56028`, `:77681`, `:86671`, `:86718`, `:86861`, `:86916`.
- **HLD anchor sentences:** HLD 10 `:1827` and `:2133`, HLD 14 `:9371-9381`.

### Docs and routing

- **HLD 10.** Both sentences are true to source.
  - The links sentence matches the order traced above and the already-raising Related, story and `set_hyperlink_url` rows.
  - The import sentence matches A5 and A7.
- **HLD 14.** The addition and the spec reference extension are accurate.
- **HLD 04.** See S1.
- **Risk routing.** It covers PyO3 and WASM, shared semantics and the grammar and empty cases. See the nitpick on the public API row.
- **F-X312 overlap note.** It is accurate.
  - The F-X312 draft (`/private/tmp/s961-f312-design-1/F-X312-design.md:162`) changes the `oxml-opc` relationships writer, not `append_run`, `html.rs` or the helpers.
  - The order-dependent items are named: the A3 line and column, and the A6 digests for tab, LF and CR URLs.
  - F-X315's backlog text names the "non-panicking image helper F-X313 adds", which matches `stage_embedded_image`.

### Contract closure

- **Coverage.** Every promised operation names an existing entry point and an A-ID.
- **API surface.** No public Native operation is added, so no binding disposition is owed.
- **Placement and order.** Defined once, in Approach.
- **Dependencies.** The F-X311 `done` blocker is named for implementation.
- **Unresolved items.** Only S1, S2 and the nitpicks above.
