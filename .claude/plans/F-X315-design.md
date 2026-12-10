# F-X315, Return an error instead of panicking when rich mail merge exhausts template relationship ids

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X313
**Test gate**: regression

Approved by the claude INT on 2026-11-12 after design contract passes 1 (`.claude/reviews/F-X315-design-contract-pass-1.md`, 0 defects, 1 smell, 2 nitpicks) and 2 (`-pass-2.md`, 0 defects, 0 smells, 1 nitpick). Revision 2 (sha256 c6b1e73c) is pinned at 43d1ab5f. Pass 2 nitpick applied here: A0 runs `to_bytes` and `from_bytes` on a twin built from the same template bytes, so no merge leg shares a template that A0 has already serialized. Claim waits for F-X313 to be done, and the re-pin list below applies at claim.

Draft revision 1 of 2026-11-12, written under `/design F-X315 --draft`. The user routed this defect under Q-S961-INT-19, registered at 972180c0 (`docs/hld/14-development-backlog.md:9395-9405`). The provider is F-X313, whose plan `.claude/plans/F-X313-design.md` was approved at e55b6548 after design contract passes 1 and 2 (`.claude/reviews/F-X313-design-contract-pass-1.md`, `-pass-2.md`). F-X313 is approved but not implemented, so this plan pins its stated signature and behaviour and lists what to re-pin once it integrates (Dependency readiness).

Draft revision 2 of 2026-11-12 answers design contract pass 1 (`.claude/reviews/F-X315-design-contract-pass-1.md`, 0 defects, 1 smell, 2 nitpicks) by finding ID. S1 switches the exhausted fixture to the External hyperlink relationship that the F-X313 probes saved, adds the fixture control A0 and corrects the support citation. N1 adds `<w:tblPr/>` to the A1 (b) table. N2 records the INT decisions on Q-S961-INT-20 and Q-S961-INT-21. Revision 1 is kept as `/private/tmp/s961-f315-design-1/F-X315-design.rev1.md` (sha256 9f110acc). No product pin changed.

Pins: canonical `sprint/s96.1` at 43d1ab5f. `git diff --quiet 49753f76 43d1ab5f -- crates docs/hld` succeeds, so every `crates/` and HLD line cited below is identical at 49753f76, the F-X313 plan's pin. Read-only scans ran with `python3 -I` from `/private/tmp/s961-f315-design-1/scripts` (`inventory.py`, `inventory_lib.py`, `admission_unwraps.py`, `panic_macros.py`), logs in `/private/tmp/s961-f315-design-1/logs`. No cargo or wheel build ran. Every runtime claim below is therefore by source and is confirmed or refuted by the predecessor run in the checklist.

## Problem

`Document::mail_merge_rich` (`crates/rdocx/src/field.rs:4837-4876`) and `Document::mail_merge_sections_rich` (`:4880-4898`) return `Result`, but an image value reaches the infallible `Document::embed_image` at `field.rs:8139` inside `replace_rich_run` (`:8066-8154`). `embed_image` (`crates/rdocx/src/document.rs:42986-42996`) `.expect`s `add_image_relationship_checked` (`:32053-32062`), whose relationship admission `add_internal_relationship_checked` (`:32019-32031`) calls `reserve_relationship_id_checked` (`:6392-6414`). On a template whose `/word/_rels/document.xml.rels` already holds `rId4294967295`, `ensure_relationship_capacity` (`:6502-6518`) and `ensure_numeric_relationship_capacity` (`:7064-7073`) return `Error::Other("relationship id range is exhausted")`, and `embed_image` panics with the payload `an in-memory package cannot exhaust every relationship identifier: Other("relationship id range is exhausted")`. The same payload is pinned for direct `embed_image` by `image_facades_fail_before_mutating_on_relationship_exhaustion` (`document.rs:77680-77750`) and by F-X313 A8.

No binding reaches either method. `grep -rn "mail_merge_rich\|mail_merge_sections_rich" crates` finds only `field.rs` and the Native tests `crates/rdocx/tests/integration_test.rs` and `regression_test.rs`, none in `rdocx-py`, `rdocx-wasm` or `rdocx-cli`. The defect is Native only.

## Inventory at 43d1ab5f

Method: `inventory.py` lists every production `.expect` in `crates/rdocx/src` whose message names an in-memory admission, maps it to its enclosing function, and follows production callers through infallible functions into `rdocx`, `rdocx-py`, `rdocx-wasm` and `rdocx-cli` (`logs/inventory.txt`). `admission_unwraps.py` independently lists every production statement that applies `.expect(` or `.unwrap()` to an admission call (`reserve_*`, `*_checked`, `ensure_relationship_capacity`, `*_bundle`, `stage_*`) (`logs/admission-unwraps.txt`). `panic_macros.py` finds no production `panic!` or `unwrap_or_else(|_| panic!)` beside an admission (`logs/panic-macros.txt`). The two scans agree with the F-X313 Native inventory (`.claude/plans/F-X313-design.md`, "Native infallible writers and their Python reach").

### Result-returning Native paths that can panic on relationship or numbering exhaustion

| Call site | Infallible writer and panic | Public fallible entry points | Reachable on an exhausted owner | Disposition |
|---|---|---|---|---|
| `field.rs:8139`, `replace_rich_run` | `embed_image`, `document.rs:42989-42991` | `mail_merge_rich`, `mail_merge_sections_rich` | Yes, the merge candidate is a clone of the caller's template (`field.rs:4853`) | **F-X315** |
| `html.rs:4144`, `:3970`, `:3331` | `add_hyperlink_relationship`, `embed_image`, `add_list_definition` | template importers, `insert_html_fragment` | Yes | F-X313, approved |
| `html.rs:3359`, `list_definition` | `set_list_level`, `document.rs:46056-46058` | same | No, it runs only after a numbering part exists (F-X313) | none |
| `odt.rs:3611`, `:3885` | `add_list_definition`, `embed_image` | `from_odt_bytes`, `from_odt_bytes_with_limits` (`odt.rs:97-120`) | No. The importer projects onto `Document::new()` (`odt.rs:3318`), and exhaustion would need about 2^32 allocated relationships or numbering instances in one bounded import | Excluded |
| `rtf.rs:2309`, `:2316`, `:2349` | `add_list_definition`, `embed_image` | `from_rtf_bytes`, `open_rtf` (`rtf.rs:53-60`) | No, same reason, projection onto `Document::new()` (`rtf.rs:2173`) | Excluded |
| `document.rs:43908`, `:44645` | `store_image_part`, `:42931-42933` | `set_image_watermark`, `set_raw_hdr_ftr_with_images` | No. Its only `.expect` covers `reserve_image_part`, whose `reserve_part_name` (`:6520-6537`) loops until a free name and never returns `Err` | none |

The other admission `.expect`s (`add_footnote`, `add_picture`, `append_hyperlink`, `set_header`, `set_footer`, the first-page and image header and footer setters, `set_title`, `set_author`, `set_subject`, `set_keywords`, and the drawing-id `.expect`s in `add_background_image` and `add_anchored_image`) have no production caller inside a `Result`-returning function. The `add_picture` and `set_header` rows in `logs/inventory.txt` are name collisions: `html.rs:4187`, `odt.rs:3737` and `rtf.rs:2398` call `CT_P::add_picture`, `table.rs:2512` calls the row builder's `set_header`, and `crates/rdocx-py/src/document.rs:21954` and `:22199` are inside `#[test]` functions.

### Every other admission in the rich merge functions already returns

| Step | Source | Error on exhaustion |
|---|---|---|
| Drawing id for an image value | `field.rs:8142`, `reserve_drawing_id()?` (`document.rs:6370-6372`, `reserve_u32` at `:7047-7062`) | `Other("drawing id range is exhausted")` |
| Fragment value, internal relationship closure | `field.rs:6131-6158`, `add_internal_relationship_checked` mapped at `:6146-6150` | `Other("rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted")`, the text the F-X313 Python probe recorded for `insert_document` (`/private/tmp/s961-f313-design-1/logs/exhaustion-inventory-fixed.json`) |
| Fragment value, note relationships | `field.rs:6174-6200`, `add_relative_internal_relationship_checked(...)?` | the unchanged admission error |
| Fragment value, styles and numbering bundles | `insert_document_fragment_content_staged` (`field.rs:6453`, `document.rs:50218`), `reserve_merge_bundles` (`:50273-50302`) with `ensure_relationship_capacity`, `reserve_styles_bundle()?` and `reserve_numbering_bundle()?` | the admission error |
| Fragment numbering ids | `remap_merged_numbering` (`document.rs:50406-50544`), `reserve_abstract_numbering_id()?` and `reserve_numbering_instance_id()?` | `Other("abstract numbering id range is exhausted")` or `Other("numbering instance id range is exhausted")` |
| Body identity remaps, regions and section assembly | `remap_body_identities` and `remap_fragment_xml_identities` (`field.rs:13882-13939`), `reserve_bookmark_id()?`, `reserve_drawing_id()?` | their own `Result` |
| External fragment relationships | `field.rs:5629-5633`, `:6053-6067` | refused before admission, "rich mail merge fragment has a non-internal relationship" |

Rich merge calls no numbering writer outside the fragment import, so no rich merge path panics on numbering exhaustion. `field.rs:8139` is the only panic F-X315 repairs.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Part naming", lines 1242 to 1253, the Word relationship identifier paragraph ending "exhausted ranges, and pending collisions fail before a staged candidate is published."
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", lines 2773 to 2785, the rich mail merge paragraph, in particular "Invalid markers, value kinds, dimensions, XML text, fragments, relationships, or callback results fail atomically." (`:2782-2784`).
- `docs/hld/14-development-backlog.md` at 43d1ab5f, F-X315, lines 9395 to 9405.
- `.claude/plans/F-X313-design.md`, Approach, "Native importer routes", the `stage_embedded_image` bullet (`:122`), the provider contract.

## Approach

### The one product change

At `crates/rdocx/src/field.rs:8139` replace

```rust
let rel_id = document.embed_image(&image.data, &image.filename);
```

with

```rust
let rel_id = document.stage_embedded_image(&image.data, &image.filename)?;
```

`stage_embedded_image` is the F-X313 provider, `pub(crate) fn stage_embedded_image(&mut self, image_data: &[u8], filename: &str) -> Result<String>` in `crates/rdocx/src/document.rs`. Per the F-X313 plan it is the body of `embed_image` moved verbatim with `?` in place of the `.expect`: on a `clone_for_staging` candidate it runs `add_image_relationship_checked`, `register_pending_relationship` and `invalidate_layout`, then `commit_staged_mutation`, and returns the id. On `Err` it returns before the commit. `embed_image` keeps its signature and panic payload. F-X313 leaves `field.rs:8139` unchanged. No other line, function, type or file changes in product code.

### Error value

`Err(rdocx::Error::Other("relationship id range is exhausted".to_owned()))`. `to_string()` is exactly `relationship id range is exhausted` and `Debug` is exactly `Other("relationship id range is exhausted")`. It is the admission error unchanged, with no prefix, which is what the backlog's "return the admission error through the existing Result" asks for, and what `Document::add_picture_auto`, `insert_html` and the F-X313 importers return for the same exhaustion. The INT decided this under Q-S961-INT-20.

### Placement and order

The `?` sits exactly where the panic fires. For one image value field the order inside `replace_rich_run` becomes:

1. A `TableStart:` or `TableEnd:` field that does not own its block (`field.rs:8083-8087`).
2. Output sequence overflow (`:8088-8090`).
3. Non-positive image dimensions, "rich mail merge image {field_name} has non-positive dimensions" (`:8134-8138`).
4. **F-X315**: the image relationship admission, `relationship id range is exhausted`.
5. Drawing id exhaustion, "drawing id range is exhausted" (`:8142`).

Across the call, every error that the predecessor raised before reaching `:8139` keeps its position, because nothing earlier changes and the new error is raised only where the predecessor panicked. That covers `mail_merge_rich`'s empty-records refusal (`:4844-4848`), record number overflow (`:4852`), `BodyIdentityState::from_documents` (`:4854-4855`), and in document order every region marker, region depth and record refusal, fragment refusal, text field refusal including the formatter callback and the invalid XML character refusal (the text route, `:8091-8131`) of every field before the image. Fields after the image, later records, `prepare_and_reopen_staged` (`:4873`) and, for `mail_merge_sections_rich`, the identity remap and section assembly (`:4888-4897`) are not reached, exactly as they were not reached before the panic. `mail_merge_sections_rich` starts with `self.mail_merge_rich(data, formatter)?` (`:4887`), so it returns the same error at the same point.

### Atomicity

Both methods take `&self`, so the template is never mutated. The merge candidate is `self.clone_for_staging()` (`:4853`) and `stage_embedded_image` stages on its own clone of that candidate, so on `Err` the candidate is unchanged, then dropped with the partly built `outputs` (`:4850`) when `?` returns. Outputs of earlier records are dropped too, so the caller receives `Err` and no document. The formatter callback is the only caller-visible side effect, and it has run exactly for the text fields before the image, as on the predecessor up to the panic.

### Semver

`rdocx` (published 0.17.0) gains no public item and changes no signature. `mail_merge_rich` and `mail_merge_sections_rich` return `Err` where they panicked. That is a patch-level fix. `rdocx-py`, `rdocx-wasm`, `rdocx-cli`, `oxml-*` and `rpptx-*` are untouched.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| An exhausted main relationship range met by an image value returns the admission error at the image | `Document::mail_merge_rich`, `Document::mail_merge_sections_rich`. Image fields in a body paragraph and in a table cell (`replace_rich_table` to `replace_rich_cell` to `replace_rich_paragraph`, `field.rs:8157`, `:8392`, `:8025`). Content-control placements reach the same `replace_rich_run` through `replace_rich_control` (`:8447-8534`) | F-X313 `stage_embedded_image`, error unmapped | Call result and exact error, formatter calls, template package bytes |
| Earlier refusals keep their order | Same entry points, an invalid XML text value before the image, a non-positive image dimension | Unchanged code before `:8139` | Exact error, template bytes |
| Later admissions stay later | Drawing id reservation (`:8142`) | Unchanged | Exact error when both ranges are exhausted |
| Already-returning rich merge admissions, unchanged | Fragment relationship closure (`:6131-6158`), drawing ids | Their checked admissions | Exact error, template bytes |
| Success output unchanged | Image merge on a non-exhausted template, both entry points | `stage_embedded_image` is `embed_image`'s body | Saved part digests before and after |
| Infallible `embed_image`, unchanged | Direct Native callers, `add_background_image`, `add_anchored_image` | `stage_embedded_image` plus `.expect` | Owned by F-X313 A8 and `image_facades_fail_before_mutating_on_relationship_exhaustion` |
| Excluded | ODT and RTF importers, `store_image_part` callers, `html.rs:3359` | Unreachable by the Inventory reasons | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `mail_merge_rich(&self, data: &MailMergeData, formatter: Option<&mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>`, image value, main rels holding `rId4294967295` | `Err(Error::Other("relationship id range is exhausted"))`, no output, template package bytes unchanged, no panic. Signature unchanged | `field.rs:4837-4876`, `:8139`, `document.rs:6392-6414`, `:7064-7073` | A1 |
| `mail_merge_sections_rich(&self, data, formatter) -> Result<Document>`, same input | Same error from the inner `mail_merge_rich` | `field.rs:4880-4898` | A1 |
| Order | Earlier invalid XML text and non-positive dimensions keep their errors on an exhausted template. Formatter sees only fields before the image. Relationship error precedes the drawing id error | `field.rs:8083-8142` | A2 |
| Exhausted template without an image | Text-only merge returns `Ok` | Nothing on the text route allocates a relationship. `mail_merge_rich` saves and reopens (`:4873`). The fixture uses the External hyperlink relationship the F-X313 probes injected (`/private/tmp/s961-f313-design-1/scripts/run_exhaustion_inventory.py:43-44`) and then saved with `to_bytes()` before and after every call (`:51-60`), and A0 proves this fixture saves and reopens before any merge leg | A0, A3 |
| Fragment relationship on an exhausted template | `Err(Other("rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted"))` on both | `field.rs:6140-6150` | A3 |
| Valid parity | Saved `word/document.xml`, `word/_rels/document.xml.rels` and `[Content_Types].xml` of an image merge equal across predecessor and fixed | F-X313 moves `embed_image`'s body verbatim | A4 |
| Drawing ids exhausted alone | `Err(Other("drawing id range is exhausted"))` on both | `field.rs:8142` | A4 |

## Dependency readiness

F-X313 is `pending` at 43d1ab5f (`docs/sprints/BACKLOG.md:895`, `docs/sprints/CURRENT_SPRINT.md:53`), with its design approved at e55b6548. This plan relies on its approved contract for `stage_embedded_image` (`.claude/plans/F-X313-design.md:122`, checklist `:256`): crate-private, exactly `pub(crate) fn stage_embedded_image(&mut self, image_data: &[u8], filename: &str) -> Result<String>`, every fallible step on a staging candidate before the commit, `Err` leaving `self` unchanged, `embed_image` keeping its payload, `field.rs:8139` untouched. F-X315 cannot be started or claimed until F-X313 is `done` at its own completion or an approved dependency-prefix checkpoint. Approval of this plan does not mark F-X313 done.

Re-pin at the F-X315 claim Base, after F-X313 integrates:

- `stage_embedded_image` exists with exactly the signature above and the moved body, and `embed_image` is its `.expect` wrapper with the payload `an in-memory package cannot exhaust every relationship identifier`.
- `field.rs:8139` still reads `document.embed_image(&image.data, &image.filename)`, and the `field.rs` lines cited here are unchanged (F-X313 does not edit `field.rs`).
- The `document.rs` lines cited here move, because F-X313 adds `stage_embedded_image`, `stage_list_definition` and three tests (A7, A8, A10) beside `image_facades_fail_before_mutating_on_relationship_exhaustion`. Record the new test anchor.
- The F-X313 HLD 04 sentence lands as its plan states (`.claude/plans/F-X313-design.md:232`), because F-X315's HLD 04 edit follows it.
- Rerun `inventory.py` at the claim Base and confirm the only Result-returning row left in the first Inventory table besides the excluded ones is `field.rs:8139`.

Other in-sprint stories: F-X312 (`in-progress`, claimed at 43d1ab5f) changes `oxml_opc::relationship::Relationships::to_xml` for tab, line feed and carriage return in relationship values. F-X314 (`pending`, undesigned) changes Word part attribute values for the same characters. Neither touches `field.rs`, and no F-X315 fixture holds those characters, so A4 digests do not depend on their order. If either lands first, F-X315 still rechecks its `document.rs` test anchor at its claim Base.

## Acceptance criteria

Fixture, built inside the new test: `Document::new().to_bytes()` read into `OpcPackage`, `/word/document.xml` with the template body inserted after its first `<w:body>` (the test asserts the tag is present), and for an exhausted template an External hyperlink relationship pushed onto `package.get_or_create_part_rels("/word/document.xml").items`: `oxml_opc::relationship::Relationship { id: format!("rId{}", u32::MAX), rel_type: rel_types::HYPERLINK.to_owned(), target: "https://example.com/max".to_owned(), target_mode: Some("External".to_owned()) }`. That is the relationship the F-X313 probes injected (`/private/tmp/s961-f313-design-1/scripts/run_exhaustion_inventory.py:43-44`), whose documents saved with `to_bytes()` around every probed call, and the struct shape `add_external_relationship_checked` pushes (`crates/rdocx/src/document.rs:32071-32079`). It replaces the `urn:exhaustion` relationship to the absent `unchanged.bin` that `image_facades_fail_before_mutating_on_relationship_exhaustion` uses, because no test saves or reopens that shape and A1 (c) and A3 (a) need `prepare_and_reopen_staged` to succeed. Then `write_to` and `Document::from_bytes`. A field is `<w:p><w:fldSimple w:instr="MERGEFIELD {name}"><w:r><w:t>stored</w:t></w:r></w:fldSimple></w:p>`, the form `crates/rdocx/tests/regression_test.rs:32224-32235` uses. The image is `MailMergeImage { data: super::watermark_tests::PNG.to_vec(), filename: "logo.png".to_owned(), width: Length::emu(11), height: Length::emu(19) }`. Each call is wrapped in `catch_unwind(AssertUnwindSafe(..))` and reduced to one string: `returned`, `error {error:?}`, or `panic {payload}` with the `String` or `&str` payload. `EXHAUSTED` below is `error Other("relationship id range is exhausted")`. Every leg also asserts the template's `package.write_to` bytes equal those read before the call.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A0 | The exhausted body-`Logo` template, before any merge leg | `Document::from_bytes(&template.to_bytes().unwrap())` returns `Ok`. A failure here stops the test with a fixture message, not a merge leg outcome | Fixture | Same test, first assertion, GREEN on predecessor and fixed | none |
| A1 | Exhausted template. (a) body `Logo` field, one record with an image, `mail_merge_rich(&data, None)`. (b) the field in a one-cell table (`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>field</w:tc></w:tr></w:tbl>`), same data. (c) body field, two records, the first with `Logo` as `Text("first")`, the second with the image. (d) (a) through `mail_merge_sections_rich(&data, None)` | Each `EXHAUSTED`, template bytes unchanged | Native rich and sections | `rich_mail_merge_returns_relationship_exhaustion_instead_of_panicking`. RED on the predecessor: each leg is `panic an in-memory package cannot exhaust every relationship identifier: Other("relationship id range is exhausted")`. GREEN fixed | none |
| A2 | Exhausted template. (a) fields `Before`, `Logo`, `After` in three body paragraphs, record `Before: Text("before")`, `Logo` image, `After: Text("after")`, with a formatter that pushes `context.field_name` into a `Vec<String>` and returns `Ok(())`. (b) template body `Before`, `Logo`, record `Before: Text("\u{0}")`, `Logo` image. (c) body `Logo`, image with `width: Length::emu(0)`. (d) body `Logo`, image, and before the call `template.identifiers.drawing_ids.insert(u32::MAX)` | (a) `EXHAUSTED` and the formatter log exactly `["Before"]`. (b) `error Other("rich mail merge field Before contains invalid XML character U+0000")`. (c) `error Other("rich mail merge image Logo has non-positive dimensions")`. (d) `EXHAUSTED`, not the drawing error | Native rich | Same test. Predecessor: (a) and (d) panic with the A1 payload, the (a) log is already `["Before"]`, and (b) and (c) equal the fixed values. GREEN fixed | none |
| A3 | Exhausted template. (a) body `Logo`, record `Logo: Text("plain")`. (b) body `Insert`, record `Insert: Fragment(bytes)` where `bytes` is `Document::new()` after `add_picture(super::watermark_tests::PNG, "a.png", Length::pt(1.0), Length::pt(1.0))`, saved with `to_bytes()` | (a) `returned`, and the output's first paragraph text is `plain`. (b) `error Other("rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted")` | Native rich | Same test, GREEN on predecessor and fixed | none |
| A4 | Not exhausted. (a) body `Logo`, one image record, `mail_merge_rich`. (b) the same through `mail_merge_sections_rich`. (c) body `Logo`, image, and `template.identifiers.drawing_ids.insert(u32::MAX)` | (a) and (b) `returned`, and the test prints `FX315 rich {name} sha256 {hex}` and `FX315 sections {name} sha256 {hex}` for `word/document.xml`, `word/_rels/document.xml.rels` and `[Content_Types].xml` read from `output.to_bytes()` through `zip::ZipArchive`, the pattern of `infallible_hyperlink_writers_and_story_writers_keep_their_url_contract` (`document.rs:86717-86803`). (c) `error Other("drawing id range is exhausted")` | Native rich and sections | Same test, GREEN on both. The six digests are equal on the predecessor and fixed runs, recorded in the progress file | none |
| A5 | Rerun `scripts/inventory.py` and `admission_unwraps.py` on the fixed source | `logs/inventory.txt` differs from the claim-Base run only by the removed `embed_image: crates/rdocx/src/field.rs:8139` caller row. `admission-unwraps.txt` is equal | Inventory | Recorded diagnostic in the progress file | none |

Semantic predecessor RED: legs A1 (a) to (d), A2 (a) and A2 (d) panic on the predecessor through the existing public `mail_merge_rich` and `mail_merge_sections_rich`, and the single equality assertion over all leg strings shows each panic payload in the failure diff. The test uses only existing public API and the existing private `identifiers.drawing_ids` field, so it compiles on the predecessor. A0, A2 (b), A2 (c), A3 and A4 are controls, GREEN on both. If any control differs from its stated value on the predecessor, stop and revise this plan before implementing, because that would be a different defect or a wrong source reading.

Backlog promises: reproduce the panic (A1, A2 RED), return the admission error through the existing Result (A1, Error value), use the F-X313 helper (Approach), before any change (A1 template bytes, Atomicity), existing carriers with predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness), no new public API, file or module (Approach, Semver). The user's request adds the inventory of every Result-returning Native path (Inventory, A5).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Exhausted and not, image value, body and table cell, one and two records, rich and sections | Exhausted: the admission error. Not exhausted: unchanged output digests | No fix (R0 panics), a swallowed error that leaves the field or skips the image (M5), a prefixed error (M3) |
| C2 | Exhausted with an earlier text refusal, an earlier dimension refusal, a formatter, and drawing ids also exhausted | Earlier errors win, the formatter sees only earlier fields, the relationship error precedes the drawing error | An entry pre-check (M1), admission before the dimension check (M2), drawing id before the admission (M4) |
| C3 | Exhausted with no image, and with a fragment image | Text merge succeeds, the fragment keeps its prefixed error | An entry pre-check (M1) that refuses every merge on an exhausted template |
| C4 | Drawing ids exhausted alone | Drawing error on both | A fix that remaps or masks the later admission |

Omitted axes: content-control placements and nested row regions reach the same `replace_rich_run` call (`field.rs:8508`, `:8037`) with no branch on placement, so the table-cell leg covers the nested route. Header and footer stories are not merged by rich merge. The formatter is not called for an image value (`:8132-8151`). Python, WASM and CLI expose neither method.

## Rejected alternatives

- Keep `embed_image` and wrap it in `std::panic::catch_unwind` at `:8139`. It prints the panic hook output and depends on the unwind profile.
- A relationship capacity pre-check at the top of `mail_merge_rich`. It refuses merges that allocate nothing and preempts earlier errors (M1).
- Prefix the error with the field name. It adds a mapping the backlog did not select and differs from every sibling image writer. Declined by the INT under Q-S961-INT-20.
- A new public fallible image embedder. The registration selects no public API, and F-X313 already provides the crate-private helper.
- A test in `crates/rdocx/tests/regression_test.rs` beside `invalid_rich_merge_input_leaves_the_template_and_outputs_uncommitted` (`:32779`). The integration binary cannot reach the private `identifiers.drawing_ids` that A2 (d) and A4 (c) need, and the brief places the test beside the existing exhaustion test.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `rich_mail_merge_returns_relationship_exhaustion_instead_of_panicking` in `crates/rdocx/src/document.rs` `mod tests` (opened at `:56869`), directly after `image_facades_fail_before_mutating_on_relationship_exhaustion` (`:77680-77750`) and any F-X313 tests placed beside it, before `background_and_anchored_images_roll_back_drawing_id_exhaustion` (`:77752`). Merge types are named as `crate::MailMergeData`, `crate::MailMergeRecord`, `crate::MailMergeValue`, `crate::MailMergeImage`, `crate::MailMergeFormatContext` and `crate::MailMergeFormattedText` (re-exported at `crates/rdocx/src/lib.rs:96-103`). One `assert_eq!` compares the vector of `(leg, outcome)` pairs with the expected vector, so the predecessor failure shows every leg | A0 to A4 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test -p rdocx --lib -- rich_mail_merge_returns_relationship_exhaustion --nocapture` | RED at the single equality: A1 (a) to (d), A2 (a) and (d) show the `embed_image` payload. Record the A4 digests |
| local scoped | regression | Fixed source, same command in a new target | GREEN, A4 digests equal the predecessor's |
| local scoped | regression | Mutants, each its own export and target, on the new test: M1 `self.clone_for_staging().stage_embedded_image(b"probe", "probe.png")?;` at the top of `mail_merge_rich`, M2 the admission moved above the dimension check, M3 `.map_err(\|error\| Error::Other(format!("rich mail merge image {field_name}: {error}")))` on the admission, M4 `reserve_drawing_id()?` moved above the admission, M5 `let Ok(rel_id) = document.stage_embedded_image(..) else { continue };` | M1 RED in A2 (a) log `[]`, A2 (b), A2 (c), A3 (a) and A3 (b). M2 RED in A2 (c). M3 RED in A1 and A2 (a), (d). M4 RED in A2 (d), now the drawing error. M5 RED in A1 (`returned`) and A2 (a) log `["Before", "After"]` |
| local scoped | regression | Existing controls on the predecessor and fixed: `image_facades_fail_before_mutating_on_relationship_exhaustion`, `background_and_anchored_images_roll_back_drawing_id_exhaustion`, the F-X313 A7, A8 and A10 tests, and `cargo test -p rdocx --test regression_test -- rich_merge mail_merge` (covering `invalid_rich_merge_input_leaves_the_template_and_outputs_uncommitted`, `nested_source_built_records_generate_ordered_rich_content_without_stale_fields`, `rich_merge_preserves_schema_order_and_unmodelled_xml_after_reopen` and the flat merge tests) | Unchanged |
| local scoped | regression | A5 inventory rerun | Only the stated row changes |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx --all-targets`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`, including step 10, Packaging (`.claude/commands/verify.md:182-229`), workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the identifier paragraph at lines 1242 to 1253 as F-X313 leaves it: after F-X313's sentence "Python writers and the HTML and Markdown importers return an exhausted relationship or numbering-instance identifier range as an error before any change.", add "Native `Document::mail_merge_rich` and `mail_merge_sections_rich` return an exhausted main relationship range met by an image value as the same error, with the template unchanged." Re-pin the anchor after F-X313 integrates.
- `docs/hld/10-bindings-spec.md`, the rich merge paragraph, after "Invalid markers, value kinds, dimensions, XML text, fragments, relationships, or callback results fail atomically." (`:2782-2784`): "An image value on a template whose main relationship id range is exhausted fails the same way with `relationship id range is exhausted`, after its dimension check and before its drawing id and any later field."
- `docs/hld/14-development-backlog.md`: none. The F-X315 entry (`:9395-9405`) already names the helper route and its spec references.

## Risk routing

- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`, `CLAUDE.md` structural rules): no item added, no signature changed. Published `rdocx` behaviour changes as Semver records. Final gate `/verify --full` step 10, Packaging (`.claude/commands/verify.md:182-229`), already in the sprint union through F-X313.
- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`, Composition and discriminating fixtures): one exhausted fixture compared across `mail_merge_rich`, `mail_merge_sections_rich`, body and table placements, the fragment route and the drawing admission (A1 to A4).
- **Grammar, scope, compatibility mode or empty collection**: exhausted and not, one and two records, image and text values, ranges exhausted singly and together, with atomicity controls (C1 to C4).
- Not triggered: no binding, parser or serializer, unit, layout, crate edge, trait, generic, module, file or flag.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs `crates/rdocx/examples/generate_all_samples.rs` (`scripts/hash_harness.py:319-330`), and `grep -rn mail_merge crates/rdocx/examples` finds nothing, so no sample reaches `field.rs:8139`. Byte evidence for the changed route is A4.

## Implementation checklist

- [x] Confirm F-X313 is `done` at the claim Base, and complete every re-pin in Dependency readiness, including the `inventory.py` rerun
- [x] Predecessor RED: the new test alone on an export of the claim Base, own target, failure diff recorded with the six panic legs and the A4 digests. Stop and revise if any control differs
- [x] Product: the single line at `crates/rdocx/src/field.rs:8139`
- [x] GREEN on the fixed source, A4 digests equal, then M1 to M5 each in its own export and target
- [x] Existing controls and the A5 inventory rerun, exits and counts from the runs
- [x] HLD 04 and HLD 10 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X315, return relationship exhaustion from rich mail merge images`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: the fixture save and reopen (A0), `mail_merge_rich` and `mail_merge_sections_rich` on an exhausted template (A1), order (A2), unaffected routes (A3), valid parity and the later drawing admission (A4), the inventory (A5). No public operation is added, so no binding disposition is needed. The error value and the order are defined once, in Approach. The provider signature is named once, in Approach, and its re-pins in Dependency readiness. No cached projection, XML placement change or performance budget is involved. Q-S961-INT-20 is decided, an unprefixed error. Q-S961-INT-21 is an open candidate defect outside this story. The plan stays a draft until independent review, INT approval and F-X313's approval chain.

## Open questions

The INT confirmed the numbers Q-S961-INT-20 and Q-S961-INT-21 in design contract pass 1.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-19 | F-X315 all | Route the Native rich mail merge panic to its own story | Answered by the user on 2026-11-12, relayed by the claude INT: F-X315, depending on F-X313 and consuming `stage_embedded_image` |
| Q-S961-INT-20 | F-X315 A1, A2, M3, HLD 10 sentence | Error text. A, return the admission error unchanged, `relationship id range is exhausted`, as every sibling image writer and the F-X313 importers do. B, prefix it with the field, for example `rich mail merge image Logo: relationship id range is exhausted`, as the fragment route prefixes its owner. Recommendation A: smallest diff, matches the backlog wording, and the caller already knows the call failed in a merge | Decided by the INT on 2026-11-12, recorded in `.claude/reviews/F-X315-design-contract-pass-1.md`: A, the unprefixed error, a technical consistency choice. The Error value, A1, A2 and M3 follow it |
| Q-S961-INT-21 | None in F-X315 | Out-of-scope observation, by source only and not reproduced. `combine_mail_merge_sections` keeps only the first candidate's package (`field.rs:4943`) and appends later bodies (`:4948`), and `remap_body_identities` (`:13882-13939`) remaps bookmark, content control, drawing and name identities but no relationship id. Every candidate is a clone of the same template (`:4853`), so each record's image reserves the same next relationship id and media part name. By source, `mail_merge_sections_rich` with image values in two or more records would make later records show the first record's image, or refer to a relationship the combined package lacks. No test calls `mail_merge_sections_rich` today. Recommendation: reproduce it and register a separate story. F-X315's section legs use one record, so they do not depend on the answer | Recorded by the INT on 2026-11-12 (`.claude/reviews/F-X315-design-contract-pass-1.md`) as an open candidate defect, out of scope for F-X315. Not reproduced, not registered |

## Local provider checkpoint, 2026-11-12

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X316, under the run-sprint dependency-prefix route. It actually passed: predecessor `catch_unwind` RED on six legs and fixed GREEN, five discriminating mutants M1 to M5, equal A4 digests, the A5 inventory rerun, strict lint, format and prose, and independent microscope pass 1 (`.claude/reviews/F-X315-microscope-pass-1.md`) with 0 defects and 0 smells. The provider source is integrated at `3f8300fc`, the squash of the reviewed worker commit `71b0bcfd`, and is an ancestor of the canonical head F-X316 claims from. The rich mail merge image staging through `stage_embedded_image` that F-X316 builds on is in that source. Every final sprint obligation stays pending, including the hash harness, which is expected unchanged. No AS_BUILT or SPRINT_TRACKER entry is written here.
