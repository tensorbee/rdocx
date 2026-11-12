# F-X315, design contract, pass 1

**Reviewed**: `/private/tmp/s961-f315-design-1/F-X315-design.md`, draft revision 1, sha256 9f110accc7b33dfe24f13a86749a25b93c77ee3262c8ba8cf8bfaf899ecef130, 227 lines, pinned at canonical 43d1ab5f. Story: `docs/hld/14-development-backlog.md:9395-9405`. Scans: `/private/tmp/s961-f315-design-1/scripts` and `logs`.
**Reviewer**: claude, independent of the author. No build, test or scan was run. Source was read at canonical HEAD e55b6548. `git diff --quiet 43d1ab5f HEAD -- crates docs/hld` is clean, so every pin is current.
**Verdict**: 0 defects, 1 smell, 2 nitpicks

The INT decisions are binding: Q-S961-INT-19 (provider `stage_embedded_image`), Q-S961-INT-20 (unprefixed error) and Q-S961-INT-21 (out of scope).

## Defects

None.

## Smells

### S1. Legs A1 (c) and A3 (a) need a save and reopen of the exhausted fixture, which nothing has shown to succeed
`/private/tmp/s961-f315-design-1/F-X315-design.md:118`, `:139`, `:143`, `:145`

**What the fixture is.** The fixture gives `/word/document.xml` an internal relationship `rId4294967295` of type `urn:exhaustion` to `unchanged.bin`, a target part that does not exist (`:139`).

**Two legs need a successful save and reopen of that package:**
- **A1 (c):** record 1 is a text value, so `mail_merge_rich` runs `candidate.prepare_and_reopen_staged()?` (`crates/rdocx/src/field.rs:4873`) before record 2 reaches the image. The leg expects `EXHAUSTED` from record 2.
- **A3 (a):** the leg expects `returned`, which also requires that save and reopen.

**The cited support does not cover this fixture.** The plan says "the F-X313 probes saved the same fixture shape" (`:118`). They did not. The F-X313 probe injected an External hyperlink relationship, `Type="{HYPER}" Target="https://example.com/max" TargetMode="External"` (`/private/tmp/s961-f313-design-1/scripts/run_exhaustion_inventory.py:43-44`).

**No existing test saves this fixture either.** Every Native test that builds the `urn:exhaustion` fixture compares raw `package.write_to` bytes and never calls `to_bytes` or a reopen:
- `crates/rdocx/src/document.rs:77573`, `:77631`, `:77688`
- `crates/rdocx/src/comments.rs:7102`, `:7183`

**Why it matters.** `Document::from_bytes` admitting the fixture does not show that `prepare_staged_package` and the staged reopen admit it. If either refuses a dangling internal target, two things go wrong:
- A1 (c) fails on the fixed source with an unrelated error. That RED leg then proves nothing.
- A3 (a) cannot return.

The predecessor stop-and-revise guard (`:149`) catches this only for controls, not for the A1 (c) RED leg.

Required, either of:
- use the External hyperlink relationship the F-X313 probes proved savable, or
- add a fixture control that `to_bytes()` and `Document::from_bytes` succeed on the exhausted template before the merge legs.

Also correct the `:118` citation.

## Nitpicks

- `F-X315-design.md:143`. The A1 (b) table fixture `<w:tbl><w:tblGrid>...` omits `<w:tblPr/>`. That element is first and required in `CT_Tbl`, and the cited fixture form includes it (`crates/rdocx/tests/regression_test.rs:32230`). Add it so the template is schema-valid and the leg cannot depend on reader leniency.
- `F-X315-design.md:217`, `:226`. Q-S961-INT-20 is still "Open, non-blocking". The INT has decided A, the unprefixed error. Record that answer in the table and in Contract closure.

## Verified

### Inventory

**The image call is the only rich-merge panic.**
- `field.rs:8139` is the only call from rich merge to an infallible writer. It sits in `replace_rich_run` (`:8066-8154`), reached from `replace_rich_paragraph` (`:8037`), `replace_rich_control` (`:8508`) and through `replace_rich_body_item` (`:7972`). Those are reached only from `expand_rich_body` in `mail_merge_rich` (`:4860`).
- Both scans support it. `logs/admission-unwraps.txt` lists no admission `.expect` or `.unwrap()` in `field.rs`. `logs/inventory.txt` lists `field.rs:8139` as the only rich merge caller of an infallible admission writer. `logs/panic-macros.txt` reports none.

**Every other admission on the path already returns.** I checked each against source:
- the drawing id via `reserve_u32` at `document.rs:7047-7062` (`Err("drawing id range is exhausted")`)
- the fragment relationship closure at `field.rs:6131-6150`, with the prefixed message
- the bundle and numbering reservations

**ODT and RTF are correctly excluded.**
- Both importers project onto `Document::new()` (`odt.rs:3318`, `rtf.rs:2173`).
- Neither has a template entry (`odt.rs:97-120`, `rtf.rs:53-60`).
- Neither is bound in `rdocx-py` or `rdocx-cli` (grep).

**The `store_image_part` exclusion holds.** Its `reserve_part_name` (`document.rs:6520-6537`) loops and never returns `Err`.

**There is no binding.** Grep finds `mail_merge_rich` only in `field.rs` and the Native tests.

### Placement, order and atomicity

`?` at `:8139` fires exactly where the panic fires. The order inside `replace_rich_run` for an image value is:
1. region marker refusal (`:8083-8087`)
2. sequence overflow (`:8088-8090`)
3. dimension check (`:8134-8138`)
4. the new admission error
5. the drawing id (`:8142`)

The `continue` M5 relies on is legal inside the `for content in &mut run.content` loop.

**Text route message.** The text route's invalid-character message, "rich mail merge field {field_name} contains invalid XML character U+{:04X}" (`:8118-8126`), is what A2 (b) expects. No earlier step rejects U+0000 (`resolve_mergefield_text` and `apply_formats` only refuse switches and missing input).

**Template unchanged.** Both methods take `&self`, so the template is never mutated. The candidate is `self.clone_for_staging()` (`:4853`). `stage_embedded_image` stages on its own clone and commits only on success, per F-X313 (`.claude/plans/F-X313-design.md:122`). So `Err` leaves the template untouched and drops every output.

**Sections.** `mail_merge_sections_rich` starts with `self.mail_merge_rich(...)?` (`:4887`), so it returns the same error at the same point.

### The `catch_unwind` RED is genuine

There is no `panic` setting in the workspace or `rdocx` manifests, so tests unwind. The leg strings record the predecessor's observable behaviour: a public `Result` method panicking with `an in-memory package cannot exhaust every relationship identifier: Other("relationship id range is exhausted")`. That is the defect itself, not a test artefact.

The test uses only existing API and in-crate items, so it compiles on the predecessor:
- `crate::MailMerge*` re-exports
- `MailMergeImage { data, filename, width, height }` (`field.rs:2394-2399`)
- `super::watermark_tests::PNG`, which is `pub(super)` (`document.rs:94726`)
- `identifiers.drawing_ids` (`:5836`)

In-memory `drawing_ids.insert(u32::MAX)` survives `clone_for_staging`, as `background_and_anchored_images_roll_back_drawing_id_exhaustion` relies on (`:77752-77775`).

### Mutants

| Mutant | Fails |
|---|---|
| M1, entry probe | A2 (a) with log `[]`, A2 (b), A2 (c), A3 (a) and A3 (b), each becoming `EXHAUSTED` on the exhausted template |
| M2, admission above the dimension check | A2 (c) |
| M3, prefixed error | A1 and A2 (a), (d) |
| M4, drawing id first | A2 (d), which yields the drawing error |
| M5, swallow and continue | A1 (`returned`) and A2 (a), whose log becomes `["Before", "After"]` |

Each claimed RED follows from the source order above, subject to S1 for the legs that need a reopen.

### Re-pin list against F-X313

The approved plan `.claude/plans/F-X313-design.md` (sha256 a218363d) holds:
- the `stage_embedded_image` signature and moved body at `:122`
- the HLD 04 sentence F-X315 extends at `:232`
- the "leave `field.rs:8139` unchanged" checklist item at `:256`

F-X313 is `pending` (`docs/sprints/BACKLOG.md:895`, `CURRENT_SPRINT.md:53`), so the re-pins and the F-X313 `done` gate are correctly named blockers for claim. The list covers what moves:
- the signature and the `embed_image` wrapper payload
- `field.rs:8139` unchanged
- the `document.rs` test anchor that F-X313's A7, A8 and A10 shift
- the HLD 04 anchor
- the inventory rerun

### Q-S961-INT-21 independence

The sections legs A1 (d) and A4 (b) each use one record.
- **A1 (d)** fails inside the inner `mail_merge_rich` before any combination.
- **A4 (b)** combines a single candidate, so the `remap_body_identities` loop over `.skip(1)` (`:4894-4896`) never runs.

Neither depends on the suspected multi-record relationship remap defect.

### HLD and routing

- **HLD 10 anchor.** The anchor sentence is at `docs/hld/10-bindings-spec.md:2782-2784`. The planned addition states the error and the order the source gives.
- **HLD 04.** The sentence follows F-X313's, which pass 2 already narrowed, and it correctly limits itself to an image value on the main relationship range.
- **HLD 14.** No change, which is correct.
- **Risk routing.**
  - The published-API row is triggered, with semver and `/verify --full` step 10 (`.claude/commands/verify.md:182-229`).
  - Shared semantics and the grammar and empty rows are covered.
  - "Not triggered" is accurate.
- **Hash harness.** The statement holds: no example calls `mail_merge`.
