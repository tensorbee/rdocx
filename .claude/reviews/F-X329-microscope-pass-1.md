# F-X329, all aspects, pass 1

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x329-claude`, branch `work/f-x329-claude`, claim Base 87e1958c. 6 files, 1138 insertions and 39 deletions: `crates/rdocx/src/field.rs` (116 lines changed), `crates/rdocx/src/template.rs` (192), `crates/rdocx/src/document.rs` (59), `crates/rdocx/tests/integration_test.rs` (795), `docs/hld/04-opc-and-packaging.md` (11) and `docs/hld/10-bindings-spec.md` (4). `git diff 87e1958c` in the worker hashes to sha256 ca33cc3c7b3300437c4179bf6ece06ed3aa82b66f10b6096ef63c168bb859da4, equal to the custody `F-X329-impl.diff`. The worker status shows only those 6 files, before and after this pass. The contract is `.claude/plans/F-X329-design.md` revision 4 with its INT approval of 2026-11-14.

**Verdict**: 1 defect, 3 smells, 3 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Two exports under `/private/tmp/s961-f329-mic1-*`, made by `git archive 87e1958c`. The fix export had the custody diff applied with `git apply`. The predecessor export had only the test file applied, with `git apply --include`. After applying, the fix export's four source and test files matched the writer's `F-X329-impl-shas.txt` by sha256. Each export had its own target. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`. All exports, targets, logs and probe sources were removed with `rm -r` afterwards.

Run in this pass:

- GREEN on the fix export: `template_range_copies_get_their_own_header_and_references` passed, 1 passed. Its 49 printed legs equal the writer's `green-run2.log` line for line.
- RED on the predecessor export: exit 101, the `assert_eq` at `integration_test.rs:35399` fails, 39 of 49 legs differ from GREEN. The 10 equal legs are the 0-item legs, the mail merge legs, the five A9 legs (package digests included) and A20, as the plan states. My RED equals the writer's `red-base-run1.log` except A13 X5. There the predecessor's sections name `headerFirst1.xml` in my process and `header1.xml` in the writer's. That is the hash-order reuse the plan's A19 describes, and both differ from GREEN.
- A throwaway probe test, built from the writer's own helper functions with new legs, run on both exports. Its results are quoted in the findings and under Not found.
- One mutant, N1, described in S3, with a verified restore of `field.rs` to 1a57d36f.
- `rustfmt --check --edition 2024` on the three changed source files passed. `python3 scripts/prose_check.py` on both changed HLD files reported 0 violations.

Recorded evidence consumed without rerunning: the writer's clippy, fmt and hash harness logs (exit 0, "49 entries match"), the lib control logs (93 passed on both trees), the whole-binary outcome files and the M1 to M13 logs. The M13 mutant file was diffed against the fix `template.rs`. It changes only `holds_field_element` to the element-and-item-scope reader and its kill set is G5 and G6. The M12 file restores the byte match and kills G2 and G6. The whole `regression_test` outcomes are identical between trees. The whole `integration_test` outcomes differ only in the new test and in N1 below.

## Defects

### D1, a scalar beside a field in a copied header table cell or block control skips the named refusal
`crates/rdocx/src/template.rs:2976-2982`

The copy pass checks only the copy program's top-level items, `source.items` with `program.scalars[index]`. `parse_program` puts the paragraphs of a table or a block content control in `ParsedProgram::children` (`template.rs:1196-1219`), and their scalars are not in the parent's `scalars[index]`, so a nested paragraph is never checked. The render then fails later, at publication, with the internal error that the plan's C12 names as the wrong behaviour (M11).

Observed on the fix, `items` = `["one", "two"]`, the copy forced by a `REF Loop` paragraph in the same part:

| Leg | Fix | Predecessor |
|---|---|---|
| Header table cell `<w:p>{{ title }} PAGE-fldSimple</w:p>`, versioned | `Oxml(InvalidValue("normalized result exceeds its preflight source work"))`, unchanged | renders 3, shared header, REF dangling, marks `MailMerge1` twice |
| Same, formatter route | same internal error, after 5 callbacks: `Body item #0`, `#1`, `TableCell:/word/header1-merge-1.xml title #2`, `TableCell:/word/header1-merge-2.xml title #3`, `TableCell:/word/header1.xml title #4` | renders 3 |
| Footer table cell, same paragraph, versioned and legacy | same internal error, unchanged | renders 3 |
| Header block `w:sdt` holding the same paragraph | same internal error, unchanged | renders 3 |
| Control: header table cell holding `{{ title }}` and no field | renders 5, each copy `TITLE` and its own resolved REF | renders 3 |

The document stays unchanged, so the HLD 10 sentence ("fails without mutation") still holds. But A12 and the Residual refusal promise the named error, `invalid template: a copied header or footer paragraph holds a scalar beside a field`, and that "the formatter route makes no callback at all, because the copy pass refuses before formatting". In a table cell the caller gets an internal `Oxml` message after its formatter has already run for every copy. A layout table holding a page number beside a title is a common header shape. The plan's own text says "every item whose `program.scalars[index]` is not empty" (plan Residual refusal), so the plan did not consider nested items. That is a contract gap, and the implementation follows it.

Suggested fix: walk the copy's `ParsedProgram` recursively. For each child program of an item, check each of its items against its own `scalars[index]` with `holds_field_element(&item.raw, &item.scope)`, and refuse with the same named error. Add legs for a header table cell on the versioned and formatter routes, a footer table cell on the legacy route and a header block control, each expecting the named error, `unchanged true` and `calls []`. Keep the no-field table cell as the positive control.

## Smells

### S1, the new HLD 04 sentence says every other header stays shared, but a header with its own relationship is copied
`docs/hld/04-opc-and-packaging.md:2213-2217`, with `crates/rdocx/src/field.rs:7052-7057` and `:6562-6570`

The sentence ends "Any other header or footer stays shared." `equivalent_fragment_leaf_part` still returns `None` for any part with relationships, so a picture header is copied with every range copy whether or not it references anything. The importer now records that copy in `note_copy_sources` (`field.rs:6562-6570`), and `render_grammar` binds it to its own program. The predecessor refused that copy, and the fix renders it.

Observed, a header holding only a picture (from `set_header_image`), no reference, the P14 range body:

- Fix: renders 2. `header1-merge-1.xml` docPr `2`, `header1-merge-2.xml` docPr `3`, `header1.xml` docPr `1`. `loop-only` renders 2 with the same three parts.
- Predecessor: `invalid template: expanded owner has no prepared source provenance`, and for `loop-only`, `invalid template: template physical owner disappeared during staging`.
- With `{{ title }}` beside a `PAGE` field in that logo header, the fix gives the named refusal and the predecessor the provenance refusal.

The behaviour looks right. It is the plan's Problem cause 1 fixed for every related header, not only those with a REF. But the sentence describes a narrower rule than the code. No A-ID or leg covers a reference-free related header, and the plan's Semver list does not name it as a changed output. Suggested fix: reword the HLD sentence, for example "A header or footer that a copied section names is copied with the range when it has relationships of its own or references a bookmark the copies rename, and runs its own template program ...". Then add the logo-only header, on the versioned and `loop-only` routes, as a leg.

### S2, nested ranges leave intermediate header copies in the package, related and still holding raw template tags
`crates/rdocx/src/template.rs:2945-2960`

`copy_parts` takes every copied story, but `copy_sources` keeps only the parts that a current program owns. A header copied by an outer range copy, and then copied again by each inner copy, is owned by no section once the inner copies replace it. It is never rendered, and it is not removed.

Observed on the fix, `{% for g in groups %}{% for item in g.items %}` with the bookmarked inner item paragraph ending a section, header `<w:p>{{ title }}</w:p><w:p>REF Loop</w:p>`, groups `[a, b]` and `[c]`, formatter route:

- Renders 7, with sections naming `header1-merge-1-merge-1.xml`, `-1-merge-2.xml`, `-2-merge-1.xml` and the final `header1.xml`. Each REF resolves to `a`, `b` and `c`, and the formatter is called once per named header. All of that is correct.
- `header1-merge-1.xml` and `header1-merge-2.xml` stay in the saved package with the text `{{ title }} |ref|jump`, unrendered. Their relationships `rId2` and `rId5` are kept on `document.xml`, and no `w:headerReference` names them.
- The predecessor's `rId2` and `rId5` were also unreferenced, but they pointed at the rendered `header1.xml`. The orphan parts holding raw tags are new.

A4 accepts the superseded template header staying in the package. These parts are a new shape: copies made by the render itself, saved with tags no reader will render. A text extractor or a second render over the result sees them. Suggested fix: remove a copied story part and its relationship when no section names it after expansion, or extend A4 to name this case. Either way, add the nested leg.

### S3, no leg discriminates the note and comment sources of `renamed_names`
`crates/rdocx/src/field.rs:6465-6477`

The plan builds `renamed_names` from the selected content, each copied note and the comment dependency XML. The test kills only the over-approximation (M10, "every note name"). No leg puts a renamed bookmark in a note or comment that the range copies. The test adds no comment at all.

Mutant N1 changed `for note in &note_copies {` at `:6465` to iterate nothing. With `Compiling rdocx` in the log, the writer's whole test passed: `template_range_copies_get_their_own_header_and_references ... ok`. A probe leg kills it. The leg puts a footnote reference inside the range, the footnote defines `NoteLoop`, and the header holds `REF NoteLoop` with an anchor:

- Fix: `header1-merge-1.xml` and `-2.xml` hold `REF MailMerge1` and `REF MailMerge2`, resolving to each copy's footnote. The footnote marks are `NoteLoop`, `MailMerge1` and `MailMerge2`.
- N1: one shared `header1.xml` in every section, `REF NoteLoop` resolving to the template's footnote.

`field.rs` was restored to 1a57d36f and verified. Suggested fix: add this footnote leg, and a matching comment leg if a comment can carry the bookmark, to the main test.

## Nitpicks

- `~/rdocx-temp-custody-20261112/s961-f329-impl-1/logs/base-integration-full.log:623`, the predecessor and fixed whole-binary controls ran in different trees. Base ran in a `git archive` export and fixed in the worker tree. So `sanitized_public_authoring_fixture_passes_every_conformance_stage` fails on base with `git ls-files` exit status 128 and passes on fixed. This is the only non-story outcome difference in the two `.outcomes` files. It is environmental, and the plan's "same two failures" wording does not describe this run.
- `crates/rdocx/src/template.rs:2862` and `crates/rdocx/src/document.rs:53361`, the new refusals "copied story has no original prepared provenance" and "copied story part {story} is missing" are reached by no leg. The test text contains no "copied story" string.
- `crates/rdocx/src/document.rs:53281-53286`, one shared state makes header copies consume names that a copied header's own loop then discards. A copied header with its own `{% for %}` over a bookmarked paragraph renders 8 correctly. The body marks are `MailMerge1` and `MailMerge3`, and the header copies hold `MailMerge5` to `MailMerge10`, so `MailMerge2` and `MailMerge4` appear nowhere. The names are unique, and the gaps are cosmetic.

## Not found

- **correctness**, outside D1, S1 and S2. The probe found each of these correct on the fix, and each wrong on the predecessor with a shared header, a dangling REF or repeated marks:
  - a header with only a hyperlink anchor to `Loop`, copied, each anchor `own`
  - a complex-field `REF Loop` with no `fldSimple`, copied and resolved
  - a copied header with its own loop, rendering 8, with the formatter called at each copy's own location
  - nested ranges, mapping and resolving per inner copy
  - a header control `w:id="9"` beside a body control `w:id="9"` in the range, giving body ids `1`, `3`, copy ids `2`, `4` and the template header `9`
- **namespace handling**. All of these refuse with the named error on the fix:
  - a default-namespace header (`<hdr xmlns="...main">`, unprefixed `fldSimple`)
  - G5, the writer's rebound `r` prefix
  - a complex `PAGE` field in one paragraph
  
  G6 (`q` bound elsewhere) renders. A complex field whose `begin` and `instrText` sit in the paragraph before the scalar renders 5 correctly. So does a `w:delInstrText` beside a scalar. Neither needs the refusal. `holds_field_element` reads with `NsReader::read_resolved_event`, so a declaration on any ancestor inside `raw` is in scope, as the INT approval requires.
- **contract**:
  - The product matches the plan's Approach 1 to 4 apart from D1's gap.
  - The `Bytes` arm of `template_import_repeated_blocks` inlines `import_content_staged` exactly (`import_document_fragment_content`, then `package_authoritative_body_fragment` with an empty map), adding only the shared state.
  - Every non-template importer caller passes `&mut Vec::new()` for the copy list: building blocks at `building_block.rs:523` and `:581`, `document.rs:40285`, `import_rich_fragment` at `field.rs:5569`. So the new header and footer entries reach only `render_grammar`.
  - Both HLD sentences equal the plan's HLD impact text word for word, at the places it names. Their accuracy is S1.
- **byte stability**: the five A9 legs and A20 print identical outcomes and package digests on both trees.
- **panics**: no `unwrap` or `expect` was added to product code. `program.scalars[index]` is pushed once per item in `parse_program`, so the index is in range. `programs[**origin]` indexes origins taken from `programs`.
- **ooxml**: no element is written in a new order. Copied parts are made by the existing importer.
- **tests**: RED is real and matches the plan's RED list. M1 to M13 are recorded with restores, and their kill sets match the plan apart from the added M13. The gaps are D1's missing legs, S1, S2 and S3.
- **structure**: no new trait, generic, module, file, feature or public item. `BodyIdentityState` and `from_documents` widen to `pub(crate)` only. `for_template_repeat` follows the `for_native_insert_document` precedent. The `is_story` closure and `holds_field_element` are local.
- **prose**: both HLD files pass `prose_check.py`. No em-dash or prose semicolon appears in the changed comments.
