# F-X311, microscope, pass 1

**Reviewed**: `git diff 882222d0` in worker `rdocx-s961-f-x311-claude` (branch `work/f-x311-claude`), uncommitted, sha256 aecce4faff3885ebe6731e50974961f4393549d8e0e23020ad7a18002fdc89be, equal to `/private/tmp/s961-f311-impl-1/F-X311.patch`. 6 files, 588 insertions, 13 deletions: `crates/rdocx/src/document.rs` (+340 -7), `crates/rdocx-py/src/paragraph.rs` (+7 -3), `crates/rdocx-py/tests/test_core.py` (+219), `docs/hld/04-opc-and-packaging.md` (+7), `docs/hld/10-bindings-spec.md` (+13 -1), `docs/hld/14-development-backlog.md` (+2 -2). Contract: `.claude/plans/F-X311-design.md` (approved, sha256 6e0834a84bdc66e4e85e162538253f8a785ebc45074b268d612764701d5cfb92) with design contract passes 1 and 2.
**Reviewer**: claude, independent of the author. No build or test was run. Recorded evidence was inspected and its hashes, trees and logs rechecked, not rerun.
**Verdict**: 0 defects, 1 smell, 1 nitpick

## Defects

None.

## Smells

### S1, the Python samples hold literal U+FFFE, U+FFFF and U+FFFD, against the plan's ASCII-escape rule
`crates/rdocx-py/tests/test_core.py:14819`, `:14820`, `:14829`, `:15013`

The plan requires every sample constant "written as ASCII escapes in both languages" (`.claude/plans/F-X311-design.md:278`) and repeats "all samples as ASCII escapes" in the checklist (`:309`). This rule exists because of F-X310 microscope pass 1 N1, which F-X310 then closed. The Rust constants comply (`crates/rdocx/src/document.rs` adds no non-ASCII byte). The Python test does not. `_FX311_INVALID_URLS` holds literal bytes EF BF BE and EF BF BF at `:14819-14820`. `_FX311_VALID_URLS` holds a literal EF BF BD at `:14829`. The `url_importers` HTML holds a literal EF BF BF at `:15013`. Behaviour is unaffected, because the RED, GREEN and mutant runs used these exact bytes (test sha256 5a95444b in every tree). But the contract is unmet, the progress record does not list it as a deviation, and an editor or tool that normalizes noncharacters would silently change three samples. The fix is `"￾"`, `"￿"`, `"�"` and `￿` in the HTML string, with `LC_ALL=C grep -n '[^ -~]'` finding nothing in the F-X311 block. That is a byte-for-byte equal test at the Python value level, so the recorded runs stay valid.

## Nitpicks

- `docs/hld/10-bindings-spec.md:1824-1826`, "Table-cell and related-story links ... already refuse such a URL at checked publication". The adjacent F-X310 sentence at `:1819-1820` says the same Cell and Related appends "already refuse inside their checked edit". The plan's own Problem text says the Cell route refuses in `edit_cell_paragraph` "before publication" (`.claude/plans/F-X311-design.md:18`). The Related route refuses even earlier, when `add_hyperlink_relationship_to_story` stages the relationship (`:52`, `crates/rdocx-py/src/paragraph.rs:611`). The sentence is the plan's HLD impact text verbatim (`F-X311-design.md:287`), so the implementation conforms. But two adjacent sentences now name different refusal points for the same routes. "Already refuse such a URL before publication" would fit all four writers.

## Contract conformance

### Native methods, helpers and infallible writers

- **New checked methods.** `try_append_hyperlink(&mut self, text: &str, url: &str) -> Result<()>` (`document.rs:43136-43140`) checks `"hyperlink text"` and then `"hyperlink URL"` before `stage_appended_hyperlink`. `try_add_hyperlink_relationship(&mut self, url: &str) -> Result<String>` (`:43184-43187`) checks `"hyperlink URL"` before `stage_hyperlink_relationship`. Both match plan Approach (`F-X311-design.md:91-130`). Neither contains an `.expect`.
- **Private helpers.** `stage_appended_hyperlink` (`:43142-43166`) and `stage_hyperlink_relationship` (`:43189-43197`) are the old bodies with `?` in place of `.expect` and `Ok(..)` after the commit. Each helper does every step before `commit_staged_mutation` on `candidate` from `clone_for_staging(&self)` (`:26515`), and that function takes `&self`. In `stage_appended_hyperlink` the relationship is admitted before the trailing-paragraph push. So an admission error leaves `self` untouched and creates no paragraph.
- **Infallible writers.** `append_hyperlink` (`:43126-43129`) and `add_hyperlink_relationship` (`:43175-43178`) keep their signatures and `.expect` the helper with the unchanged text "an in-memory document can install a hyperlink relationship". `Result::expect` formats the payload as `msg: {err:?}`, so the panic string is unchanged. A9 asserts that exact payload on both trees (Base panics at the old lines 43159 and 43129). Each gains the planned doc sentence. `cargo doc -p rdocx --no-deps` ran with `-D warnings` and passed, which covers the four intra-doc links.
- **Nothing else changes.** No Native method outside these four, no shared-admission check, no `oxml-*`, rpptx, WASM or CLI change. The binding uses neither new method.

### Python URL check and full error order

`crates/rdocx-py/src/paragraph.rs:651-659` adds `if let Some(url) = url` with the `"hyperlink URL"` check inside the F-X310 Body-only block, after the text check. The comment at `:647-650` gains "and its URL", as planned. The staging call at `:614` stays the infallible writer. The resulting order for an external `add_hyperlink` on the Body route matches plan steps 1 to 8 (`F-X311-design.md:168-176`):
1. `validate` (`:1082`, `:595`)
2. `anchor`, missing `url`, `#` dispatch (`:1083-1094`)
3. the staged route read and the unchecked staged relationship
4. the tooltip in the candidate edit
5. the two-level route at `location.native`
6. F-X310 text
7. F-X311 URL
8. `prepare_word_revision`

Everything before step 7 touches only the staging candidate, so the refusal leaks no relationship id. A1 shows this: a later valid link equals a fresh twin. Cell and Related are untouched by the Body guard.

## Acceptance rows and discrimination

| A-ID | Test | Wrong implementation rejected | Observed |
|---|---|---|---|
| A1 | `url_direct`, `url_block_control` (`test_core.py:14913-14937`) | No check (RED `DID NOT RAISE` at `:14919`), a direct-only check, a C0-only check, a byte or UTF-16 position (astral at 22), a leaked reserved id (twin parts after a later link), a check after commit (held run, one run) | RED both, GREEN both. M3 fails both through the infallible `.expect` panic |
| A2 | `url_valid` | Over-broad check (`\x7f`, `\x85`, U+FFFD, empty) | Passes on both wheels. 16 entries of document and relationship digests plus reread URLs, equal across Base and fixed, two runs each (`logs/digests-*.json`, rechecked) |
| A3 | `url_order` (`:14949-14979`) | A check at the staging site (M1 fails at the tooltip step `:14961`), URL before text (M4 fails at the invalid-text step `:14974`) | RED at the last step `:14977`, GREEN passes |
| A4 to A6 | `url_routes`, `url_story`, `url_importers` | A shared admission check (M3 fails all three, turning `PackageError` into `XmlError`) | Pass on Base and fixed. The anchored regex and part equality pin each owner's relationship part |
| A7, A8 | `checked_hyperlink_relationship_refuses_non_xml_url_before_change` (`document.rs:86861`) | N1 stage then check (fails at unchanged bytes), N5 delegate to the infallible writer (fails with the A13 panic) | Fixed passes |
| A9 | `infallible_hyperlink_writers_and_story_writers_keep_their_url_contract` (`:86718`) | A shared admission check (M3 native fails A9 and the existing EPUB control), a helper refactor that changes the panic text (exact payload) | Passes on the Base export and on fixed. Valid `append_hyperlink` digests 45a20650 and 016616c0 are equal across both and all five Native mutants |
| A10, A11 | `checked_append_hyperlink_refuses_non_xml_text_and_url_before_change` (`:86916`) | N2 no text check, N3 URL before text (both-invalid case), N4 stage then check (paragraph count 0 to 1), N5 delegate (panic) | Fixed passes. Each Native mutant fails exactly the planned test(s), and every other selected test passes |
| A12 | Inventory rerun | Any unplanned route change | I rechecked it. Against `url-inventory-fixed-r3.json` exactly the two body `bad_url` rows, `order` "bad url position astral" and the five `valid` "invalid body_direct_fresh" rows change, each to the `hyperlink URL` `XmlError` with unchanged bytes. The import inventory equals the F-X310 run except its `module` path |
| A13 | Exhausted fixture inside both checked tests | N5 (panic instead of `Err`) | Fixed passes, N5 fails both |

A12 import attempt 1 (`logs/import-inventory-fixed-attempt1-wrong-args.log`) and the first control runs (exit 4, node ids passed as one argument) are recorded as failed attempts, not results. The reruns `controls-base-2` and `controls-fixed-2` passed 18 of 18 on each wheel.

## Mutant trees

I compared every tracked file of each mutant tree with the worker. m1 and m4 differ only in `crates/rdocx-py/src/paragraph.rs`. m3 differs only in `paragraph.rs` and `crates/rdocx/src/document.rs`. n1 to n5 differ only in `document.rs`. Regenerating `diff -u` from the worker against each tree reproduces the added and removed lines of its `MUTANT-*.diff`. m1 and m3 also remove the late URL check, which is the stated design: each stands for an alternative placement. The diffs were cut from the worker at its current mtimes (`document.rs` 13:19:19Z, `paragraph.rs` 13:14:37Z), which are unchanged since.

## Provenance

- **Python wheels.** Base 8bee753c is from `base-py`, which is 882222d0 plus only `test_core.py` (scratch-index diff, test bytes equal to the worker's). Fixed 3344584e is from the worker, built 13:19:47Z, after the last product edit. m1 20f097d4, m3 da6650e4 and m4 210b892b are from their own trees. Each compiled rdocx-py from its own path, 174 crates, in its own `target-*`. Each wheel's `_rdocx.abi3.so` member equals the installed `.so` in its own venv (d573525b, 412baa68, 2aadb571, 75f53024, 90c4d62e). Each pytest record names the extension in the matching venv and carries the captured process exit.
- **Native runs.** Each used its own `target-native-*`. Fixed, m3 and n1 to n5 compiled 197 units from their own tree. `target-native-base` recompiled only rdocx in its passing run because attempt 1 had built the same `base-native` tree in it. That is the same tree, not a shared target.

## A9 attempt 1 correction

Attempt 1 failed with exit 101, "story location for Header at /word/header1.xml[0] is stale" (`logs/native-base-attempt1-stale-storyid.log:356`). The cause was a test fixture fault: the header `StoryId` was captured before `add_hyperlink_to_story` revised the story. Both trees now read a fresh id per writer (`document.rs`, "Each refusal leaves the story revision, so a fresh id is current", followed by `let header = header(&stories)`). The 111 lines `base-native` adds to 882222d0 are a contiguous, byte-identical slice of the worker's added lines: the two fixture helpers and the A9 test. So the predecessor control and the fixed run executed the same corrected test.

## HLD text

- `docs/hld/04-opc-and-packaging.md:733-739` is the plan text verbatim (`F-X311-design.md:285`), after "remain intact.".
- `docs/hld/10-bindings-spec.md:1793-1799` is the plan's Native paragraph sentence verbatim (`:286`). `:1821-1826` is the plan's story links sentence verbatim (`:287`). See the nitpick on "at checked publication".
- `docs/hld/14-development-backlog.md:9353` extends the spec reference and `:9357` appends the approved-shape sentence, both verbatim from `:288`.
- All three are accurate against the source traced above.

## Adjacent regressions

None found.
- **Python controls.** All 18 passed on both wheels: five hyperlink tests and the thirteen F-X310 legs.
- **Native controls.** These passed on the Base export and on fixed: `append_hyperlink_round_trips`, `paragraph_hard_break_and_table_cell_hyperlink_round_trip`, `writer_hyperlink_tooltip_and_table_indent_round_trip` and both EPUB hyperlink tests, among the selected tests.
- **Infallible writer callers.** `html.rs:4144`, the Python Cell route and the EPUB test keep the same behaviour, because the infallible writers are behaviour-identical on every non-exhausted input and identical in panic on an exhausted one.

## Not found

- `correctness`: nothing. `text` precedes `url` in both the binding and `try_append_hyperlink`. Empty values stay valid.
- `contract`: S1 only.
- `panics`: nothing new. The checked variants contain no `.expect`, and the two kept `.expect` calls are the pre-existing infallible contract (Q-S961-INT-12, F-X313).
- `ooxml`: not applicable, no parser, serializer or schema-order change.
- `tests`: no gap in discrimination. Every planned mutant fails exactly where the plan says.
- `structure`: nothing. Two private helpers with two callers each, no trait, generic, wrapper, module, file or flag.

Final-sprint gates remain pending as the progress record states: the `/verify --full` packaging dry run, WASM, workspace docs, the full installed Python suite, workspace tests and the hash harness.
