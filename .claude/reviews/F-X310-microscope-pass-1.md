# F-X310, microscope, pass 1

**Reviewed**: `git diff 90905bb6` in worker `rdocx-s961-f-x310-claude` (branch `work/f-x310-claude`), uncommitted, sha256 a58eeda08d2f58d7cf46ba857725f7668a3afd55e63639ec42f33e92ab68d0ff, equal to `/private/tmp/s961-f310-impl-1/F-X310.patch`. 5 files, 127 insertions, 3 deletions: `Cargo.lock` (+1), `crates/rdocx-py/Cargo.toml` (+1), `crates/rdocx-py/src/paragraph.rs` (+6 -1), `crates/rdocx-py/tests/test_core.py` (+112), `docs/hld/10-bindings-spec.md` (+6 -2). Contract: `.claude/plans/F-X310-design.md` revision 2 (approved), with design contract passes 1 and 2.
**Reviewer**: claude, independent of the author. No build or test was run. Recorded evidence was inspected, not rerun.
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx-py/tests/test_core.py:14574`, `:14575`, the U+FFFE and U+FFFF samples are literal noncharacters in the source (bytes EF BF BE and EF BF BF), invisible in most editors and the first such literals in the file. `"￾"` and `"￿"` would say the same thing visibly.
- `crates/rdocx-py/tests/test_core.py:14628-14632`, the `valid` leg asserts in-run determinism and reopen equality but never that the edit landed. A Body setter that returned early for valid text would pass this leg (the `field` leg at `:14670-14674` catches that mutant by requiring `"Rewritten"` to raise). The cross-wheel A2 digests in the progress record carry the real discrimination. An `assert paragraph.text == text.replace("\r", "\n")` would make the leg self-standing.
- `crates/rdocx-py/src/paragraph.rs:967-968`, the comment says "inside a block content control" where HLD 10 and the plan say "one level inside". Not wrong, since deeper Body-indexed paragraphs are refused earlier by `paragraph_route`, but the two descriptions differ.
- `docs/hld/10-bindings-spec.md:694-696`, pre-existing and not introduced by this diff: "stales every earlier handle, the assigned paragraph included". The existing `test_core.py:4553` and the new `:14632` both read the held paragraph after a successful assignment without `StaleElementError`, and `paragraph.rs:965-966` says earlier handles follow their owner scope. Route to `/realign-docs` or INT rather than to F-X310.
- `/private/tmp/s961-f310-impl-1/scripts/runs.py:44-48`, the pytest `exit` values in `RUNS.json` are literals, not captured process exits. The JUnit files agree (red 3 failures of 7, green 0 of 7, mutant 2 of 7, existing 0 of 3 on both wheels), so nothing is misstated, but the record asserts rather than captures.

## Contract conformance

- Check: `crates/rdocx-py/src/paragraph.rs:978-981` is the plan snippet verbatim (`.claude/plans/F-X310-design.md:36-41`). Body-only via `matches!(&location, ParagraphLocation::Body(_))`.
- Placement and order: after `validate` (`:972`) and `paragraph_route` (`:975-977`), before `try_local_cell_paragraph_text` (`:982-986`), `clone_for_staging` (`:987`), the Native edit (`:988-990`) and `prepare_word_revision`/`commit_word_revision` (`:992-994`). That is the plan's five-step order (`F-X310-design.md:49-54`).
- Conversion: `rdocx::Error::from(OxmlError)` then `crate::rdocx_to_pyerr`, the same `?` path `preflight_checked_paragraph` takes (`crates/rdocx/src/document.rs:41628`), with the same label `"paragraph text"`. The fixed diagnostics show `XmlError` "OXML parsing error: invalid value: paragraph text holds U+0001 at character 1, ..." and the test asserts `str()` equality with `add_paragraph` for every sample.
- Dependency: `crates/rdocx-py/Cargo.toml:31` adds `oxml-core = { workspace = true }`. `Cargo.lock` adds only `"oxml-core"` to rdocx-py's dependency list, in sorted position, with no new package, version or feature. oxml-core is already in the graph through `rdocx` (`crates/rdocx/Cargo.toml:30`) and `oxml-py-support` (`crates/oxml-py-support/Cargo.toml:19`). rdocx-py stays `publish = false`, which the release-family assertions in `scripts/test_sprint_workflow.py:1482-1484` and `:1540-1542` check. Direction rdocx to oxml is permitted.
- Nothing beyond the plan: no Native change, no Cell or Related change, no namespace probe, no new API, type, file or flag.

## Test discrimination per A-ID

| A-ID | Leg | Wrong implementation rejected | Observed |
|---|---|---|---|
| A1 | `direct`, `block_control` (`test_core.py:14609-14624`) | No check (setter returns), a direct-only check (block-control paragraph is `paragraphs[1]` inside `w:sdtContent`, asserted at `:14593`), a C0-only check (NUL, U+FFFE, U+FFFF), a byte or UTF-16 position (astral prefix expects "character 2"), a refusal after publication (held `Run` must still read, which Base stales per `diag-base-1.json`) | RED both legs `DID NOT RAISE XmlError`, GREEN pass |
| A2 | `valid` (`:14625-14632`) plus progress digests | Over-broad control-character check (tab, LF, CR raise) | Pass on both wheels. Ten digests equal Base to fixed and run to run, all distinct per text except LF and CR which both become `w:br` |
| A3 | `stale` (`:14633-14639`) | A check before `validate` | Pass on both wheels with the same message |
| A5 | `cell`, `related` (`:14640-14654`) | Route-wide check | Pass on Base and fixed. The route-wide mutant (`MUTANT-route-wide.diff`, `if true`) fails both at `type(...) is rdocx.PackageError` |
| A6 | `field` (`:14655-14676`) | A check after the Native edit (`"\x01"` would raise field `RdocxError`), a check that swallows structural refusals (`"Rewritten"` must raise exactly `RdocxError`) | RED fails with `RdocxError` field, GREEN pass. Fixture equals `test_core.py:4583-4591` |
| A4 | Diagnostic only | Not asserted, per plan | Recorded identical on both wheels |

## Evidence provenance

Checked independently, not taken from the progress record:

- Worker key files now hash to the `fixed` `key_files` in `RUNS.json` (paragraph.rs 86242cfd, Cargo.toml 9cea3ac3, Cargo.lock 6628a538, test_core.py 8c2ba25d, HLD 10 a1779c22). All five worker mtimes (11:36:19Z to 11:37:04Z) precede the fixed build start 11:38:30Z, so the fixed wheel was built from the reviewed source.
- The `base` tree, compared to commit 90905bb6 through a scratch index, differs only in `crates/rdocx-py/tests/test_core.py`, whose hash equals the worker's. Its product files equal 90905bb6. So RED ran the reviewed test against Base product source.
- The `mutant` tree differs from the worker only by `MUTANT-route-wide.diff` (sha256 7559541a), confirmed by its paragraph.rs hash fb268c84 and identical other key files.
- Wheel hashes 4513eff5, 325a9d9d and 9d8bb211 match. Each wheel's `rdocx/_rdocx.abi3.so` member equals the installed `.so` in its own venv (131fa91c, a12edd67, debd771c). Each build used its own fresh `CARGO_TARGET_DIR`, compiled 174 crates, and compiled `rdocx-py` from its own tree path.
- Imported module: diagnostics record `rdocx._rdocx.__file__` in the matching venv for base and fixed, and the mutant traceback names `venv-mutant`. Pytest ran with `-P`, so the source `python/` package could not shadow the installed one.

## HLD 10 sentence

`docs/hld/10-bindings-spec.md:683-687` is accurate. `ParagraphLocation::Body(index)` resolves through `Document::paragraph_story_location` (`crates/rdocx/src/document.rs:42055-42088`), which only finds direct body paragraphs and paragraphs directly owned by a top-level block control. Deeper Body-indexed paragraphs return `None` and `ParagraphLocation::native` (`crates/rdocx-py/src/paragraph.rs:203-205`) raises "paragraph has no checked physical owner" before the new check. The worker's depth probe confirms that for a two-level control and a table inside a control, identically on both wheels with bytes unchanged. That refusal is structural, not caused by the probe's missing `w:sdtPr`. "Precedes the unbalanced field and lone range refusals" holds because both live inside Native `set_text`, which runs after the check. Only the field case is tested, which the plan accepts.

## Deviations

All six recorded deviations in `.claude/scratch/F-X310-progress.md` are acceptable. The parametrized seven-leg layout keeps per-A-ID RED outcomes. The extra position assertion, the exact-type `RdocxError` assertion and the mutant wheel only strengthen the plan. Taking A2 digests from a scratch script over the test's own helpers is what A2 asked for ("recorded in the progress file").

## Out of scope, for INT

- A4 found a separate defect, recorded identically on both wheels: body `Paragraph.add_run("\x01")` and `Paragraph.add_hyperlink("\x01", ...)` return a `Run` and the next `to_bytes` raises `PackageError`. Per the plan this is reported to INT, not repaired here.
- Cell and Related `Paragraph.text` still refuse at publication with a line and column, not the one-based character position HLD 04:147-157 asks of fallible free-text entry points. That is the user's character-only scope (Q-S961-INT-06) and a rejected alternative in the plan, not a finding.

## Not found

- `correctness`: nothing. `None` maps to `""`, which is valid. The scan is linear in the text and runs once per Body assignment.
- `contract`: nothing beyond the plan, nothing missing from it.
- `panics`: nothing. No `unwrap`, `expect`, indexing or arithmetic added.
- `ooxml`: not applicable, no parser, serializer or namespace change.
- `tests`: no defect or smell. See the nitpick on the `valid` leg.
- `structure`: nothing. No trait, generic, wrapper, module or file added. The one dependency was approved in the plan.
- Adjacent regressions: Cell and Related refusal class and message, stale order, valid-text bytes and the three existing setter tests are unchanged on the fixed wheel.
