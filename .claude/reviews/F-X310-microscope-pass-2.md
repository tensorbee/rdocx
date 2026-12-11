# F-X310, microscope, pass 2

**Reviewed**: `git diff 90905bb6` in worker `rdocx-s961-f-x310-claude` (branch `work/f-x310-claude`), uncommitted, sha256 fc445241a0ed6af3a18f2cba60c32a70f3ac8f00f2bc6d0a40240f61562efc2c, equal to `/private/tmp/s961-f310-impl-1/F-X310-r32.patch`. 6 files, 281 insertions, 9 deletions: `Cargo.lock` (+1), `crates/rdocx-py/Cargo.toml` (+1), `crates/rdocx-py/src/paragraph.rs` (+20 -3), `crates/rdocx-py/tests/test_core.py` (+244), `docs/hld/10-bindings-spec.md` (+13 -2), `docs/hld/14-development-backlog.md` (+3 -3). Contract: plan revision 3.1 at canonical bb55b3fd (`git show bb55b3fd:.claude/plans/F-X310-design.md`, sha256 21905441302b3543b8caf9d859aac772230ca2d6f21ab74fe7614792cb13f911), with design contract pass 3 and the 3.1 note in the plan header. The worker's own revision 2 plan copy was not used as the contract.
**Reviewer**: claude, independent of the author. No build or test was run. Recorded evidence was inspected and its hashes rechecked, not rerun.
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Pass 1 nitpicks

| ID | Status | Evidence |
|---|---|---|
| N1, literal U+FFFE and U+FFFF | Closed | `crates/rdocx-py/tests/test_core.py:14574-14575` use `"￾"` and `"￿"`, and `:14577` uses `"é中"`. `LC_ALL=C grep '[^ -~]'` finds no non-ASCII byte in `:14564-14810` or in any added line of the diff |
| N2, `valid` leg did not prove the edit landed | Closed | `test_core.py:14676` asserts `paragraph.text == text.replace("\r", "\n")` |
| N3, setter comment lacked "one level" | Closed | `crates/rdocx-py/src/paragraph.rs:975-976` |
| N4, pre-existing HLD 10 staleness statement | Open, out of scope | `docs/hld/10-bindings-spec.md:695` still says "the assigned paragraph included". Plan 3.1 routes it to `/realign-docs`. Not an F-X310 finding |
| N5, literal pytest exits | Closed | `/private/tmp/s961-f310-impl-1/scripts/run_pytest.py` records `proc.returncode`, the imported extension path and JUnit counts per run into `logs/pytest-exits.json`, which `RUNS.json` `revision_3.pytest` carries |

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx-py/tests/test_core.py:14768-14778`, the two-level route step of `append_order` is discriminating only by source reasoning. The early-placement mutant (`MUTANT-m-early.diff`, wheel 6edc9a0c) fails first at the tooltip step (`:14765`, recorded in `logs/r3-m-early.log`), so no run isolates the route step. It is the only step that rejects the plan's other rejected placement, a check inside the `append` closure (plan 3.1 Rejected alternatives), which no mutant built. By reading, both mutants would raise `XmlError` there, and `pytest.raises(rdocx.RdocxError, match="no checked physical owner")` would fail on the message, so the leg is sound. The record just does not show it.
- `docs/hld/10-bindings-spec.md:695`, pass 1 N4 carried forward unchanged, routed outside F-X310 by plan 3.1.

## Contract conformance

**Label selection and placement in `append_run`.** `paragraph.rs:637-641` is the plan's `(operation, label)` tuple verbatim, `"hyperlink text"` when `url.is_some()` and `"run text"` otherwise. The check at `:651-654` is Body-only and sits after the publication route at `:642-646` and before `prepare_word_revision` at `:655-656`, as plan 3.1 Approach states. `append_run` has two callers, `add_run` (`:1070`) and the non-`#` branch of `add_hyperlink` (`:1096`), so the label cannot reach the internal path. `append_internal_run` (`:528-583`) is untouched.

**Full error order, traced in source for `add_run` and external `add_hyperlink`:**
1. Stale handle: `add_hyperlink` calls `validate` at `:1082`, and `append_run` again at `:595`.
2. `add_hyperlink` arguments: `anchor` raises `NotImplementedError` at `:1083-1087`, a missing `url` raises `TypeError` at `:1088-1092`, and `#` dispatches to `append_internal_run` at `:1093-1094`.
3. With a `url`: `location.read` on the candidate at `:602-604`, then the relationship is staged on the candidate only (`:605-614`).
4. The candidate edit at `:634-636`: the Native tooltip check raises `"hyperlink tooltip"`. A Body index past the list raises `RdocxError`.
5. The publication route `location.native(&document.inner)` at `:644-645`: a two-level control paragraph raises "paragraph has no checked physical owner".
6. The new character refusal at `:651-654`.
7. `prepare_word_revision` at `:656`, then `capture_prepared`, `bind_prepared`, `commit_word_revision` (`:679`) and `install_inner`.

This matches plan 3.1 steps 1 to 7. Everything before step 6 touches only `candidate` from `clone_for_staging`. So the refusal leaves `document.inner`, the revisions and every handle unchanged, which A7's held-run and byte assertions confirm. The setter keeps its revision 2 placement at `:981-990`.

**Nothing beyond the plan.** No Native change, no check in `append_internal_run`, no URL check (Q-S961-INT-08 stays open for the INT), no new API, type, file or flag. Cargo files are unchanged since pass 1. I also checked the nearest free-text sibling, `Paragraph.replace_text` (`paragraph.rs:903`), and it already refuses through Native `replace_scoped_owned` (`crates/rdocx/src/document.rs:51059`, label `"replacement text"`). So no equivalent append publisher is left unrepaired among the methods listed in `paragraph.rs`.

## A7 to A11 legs and discrimination

| A-ID | Leg | Wrong implementation rejected | Observed |
|---|---|---|---|
| A7 | `append_direct`, `append_block_control` (`test_core.py:14719-14737`) | No append check (RED `DID NOT RAISE XmlError` at `:14726`), one label for both (exact `str()` with the per-append label), a direct-only check (block-control placement), a check after commit (held `run.text` and `len(paragraph.runs) == 1`), a C0-only check or a byte or UTF-16 position (the six A1 samples) | RED fails both legs, GREEN passes |
| A8 | `append_valid` (`:14738-14750`) | An over-broad control check, or an append that drops or rewrites CR (`append(...).text == text`, `paragraph.text == "held body" + text`) | Passes on both wheels. 20 digests, all distinct, equal between Base and fixed and between two runs each (`logs/r3-digests-{base,fixed}-{1,2}.json`, rechecked) |
| A9 | `append_order` (`:14751-14781`) | A check after `validate` in `append_run` (tooltip step), a check in `add_hyperlink` before its argument checks (anchor and `TypeError` steps), a check before `validate` (stale step) | RED at `:14779` (the final `add_run("\x01")`), GREEN passes. `m-early` fails at `:14765` with `hyperlink text holds U+0001` where `hyperlink tooltip` was expected |
| A10 | `append_cell_related` (`:14782-14792`) | None, by design. A no-change control | Passes on Base, fixed and the route-wide mutant |
| A11 | `append_internal` (`:14793-14808`) | A Body check added to `append_internal_run` before Native `add_internal_hyperlink_at`, placed where it can fire (pass 3 N2) | Passes on Base and fixed. `m-internal` (wheel fa55ec35) fails at `:14807` with `run text` in place of `internal hyperlink` |

RED on the reused Base wheel 4513eff5 failed exactly `direct`, `block_control`, `field`, `append_direct`, `append_block_control` and `append_order` (6 of 13). The mutants failed exactly `append_order` and `append_internal` respectively, every other leg passing, which is plan 3.1's Test plan row. The eight control tests passed on both wheels, including both parameters of `test_repeated_add_run_does_not_reread_every_changed_piece`.

## A10 no-change control and route-wide equivalence

The equivalence holds from source and is not just observed. For Cell, `edit_cell_paragraph` (`crates/rdocx/src/document.rs:38748`) either delegates to `edit_story_paragraph` (`:38767-38776`) or takes the local path only when `validate_strict_xml_1_0` passes on the edited fragment (`:38785-38789`). Text with a literal non-XML character fails that gate and reaches `replace_story_content` (`:38828-38839`). For Related, `edit_story_paragraph` (`:38881-38900`) always calls `replace_story_content`. `replace_story_content` (`:36785`) stages and flushes through the OPC writer, whose refusal is the `holds U+XXXX at line N, column M` message (`crates/oxml-opc/src/error.rs:37`). Every Cell or Related append with such text therefore raises inside `location.edit` at `paragraph.rs:634-636`, before the check at `:651`. So no placement of the check at or after `:651` can be observed on those routes. The route-wide wheel 764ae9fb passing all 13 legs agrees. A10 still pins the `PackageError` class, the OPC message and the absence of the new labels, which is what a no-change control should do. The 3.1 record is accurate.

## Evidence provenance

- Fixed wheel 8b8834f8 was built from the worker (rdocx-py compiled from the worker path, 174 crates, fresh `target-fixed-r3`). The recorded fixed-r3 `paragraph.rs` (4d42d8c6) equals `/private/tmp/s961-f310-impl-1/paragraph.rs.fixed-r3` and the pre-image all three mutant diffs were cut from (worker mtime 12:10:20, build start 12:13:20Z).
- Each mutant tree differs from that pre-image only by its own `MUTANT-m-*.diff`. Its `Cargo.lock`, `Cargo.toml`, `test_core.py` and HLD 14 equal the worker's.
- The `base-r3` test tree differs from 90905bb6 only in `test_core.py`, which equals the worker's 56876317. Reusing Base wheel 4513eff5 is sound because product source is unchanged.
- For wheels 8b8834f8, 6edc9a0c, fa55ec35 and 764ae9fb, each wheel's `_rdocx.abi3.so` member equals the `.so` installed in its own venv. Every pytest record names the imported extension in the matching venv.

## Comment-only change

The claim holds. `COMMENT_ONLY.diff` (sha256 9786f01a) replaces two comment lines at `paragraph.rs:649-650`. Stripping `//` lines, `paragraph.rs.fixed-r3` and the worker file are identical. The worker's `test_core.py`, `Cargo.toml`, `Cargo.lock` and HLD 14 equal the fixed-r3 key files. The only other change since fixed-r3 is the 3.1 HLD 10 wording, which is not compiled or imported. So the GREEN, mutant, control and A2 and A8 digest evidence still binds the reviewed product and test bytes. `cargo fmt`, `check`, strict clippy, `git diff --check` and the prose check were rerun on r3.2 (`logs/r32-*.log`, all clean). The corrected comment now matches HLD 10 and plan 3.1 ("already refuse inside their checked edit").

## HLD text against plan 3.1

- `docs/hld/10-bindings-spec.md:683-687`, the setter sentence, is unchanged from pass 1 and still accurate.
- `docs/hld/10-bindings-spec.md:1808-1814` is the plan 3.1 HLD impact text verbatim, placed after "returns the new hyperlink run." as specified. Each clause is true by the order trace above: Body scope through `paragraph_story_location`, the labels, the one-based position from `reject_non_xml_characters`, "follows the handle, argument, tooltip and route refusals", the unchanged document, the Cell and Related checked-edit refusal and the unchanged internal link label.
- `docs/hld/14-development-backlog.md:9335`, `:9341` and `:9345` are the retitle, the added story links spec reference and the replacement sentence that plan 3.1 quotes, which resolves design pass 3 S2. The dropped clause about serial, held text and later save is the plan's own quoted text, and A1 and A7 still assert those observations.

## Deviations

None beyond the plan. The progress record's revision 3.2 entry is the comment correction the INT instructed, covered above.

## Not found

- `correctness`: nothing. The label cannot reach the internal path. `add_run("")` and `None` setter text stay valid.
- `contract`: nothing beyond plan 3.1, nothing missing from it.
- `panics`: nothing added. The existing `expect` in the `append` closure at `paragraph.rs:631` is unchanged.
- `ooxml`: not applicable, no parser, serializer or namespace change.
- `tests`: no defect or smell. See the A9 nitpick.
- `structure`: nothing. One tuple binding and one guarded call, no trait, generic, wrapper, module or file.
- Adjacent regressions: the existing hyperlink, internal link, issue 432, FX202 and repeated `add_run` tests are unchanged on the fixed wheel. Cell, Related and internal link refusals keep class and message.
