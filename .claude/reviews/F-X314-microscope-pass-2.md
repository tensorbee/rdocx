# F-X314, all aspects, pass 2

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x314-claude`, Base 7f5f04e0. `git diff` has sha256 aad20dc9, equal to the frozen `F-X314.patch`. It spans 34 files, with 4735 lines added and 262 removed. `RUNS.json` is 96c4fc18 and `TESTS-ONLY.patch` is abd58531. Contract: `.claude/plans/F-X314-design.md` at canonical HEAD, including INT clarification 3 (bc369bff).

The product diff is unchanged since pass 1. I regenerated the `rdocx-oxml` `text.rs`, the scalar reader files and the `rdocx` and `rpptx` source diffs, and each is byte-identical to the pass 1 copies. The remaining product files keep their pass 1 line counts. The delta since pass 1 is limited to these files:
- `integration_test.rs`, 121 lines
- `test_core.py`, 27 lines
- `rpptx/tests/integration.rs`, 30 lines
- HLD 04, HLD 10

**Reviewer**: independent, did not write the code. No code or tracked file was changed. No cargo build or test was run.

**Verdict**: 0 defects, 1 smell, 5 nitpicks

## Pass 1 findings

| ID | Status | Evidence |
|---|---|---|
| D1 | Closed | INT clarification 3 revises A9. Under it, the malformed leg is a behaviour control, and the refusal is pinned at function level. The leg comment at `crates/rdocx/tests/integration_test.rs:38461-38468` now says so. Base and fixed are both GREEN for it (`logs/native-base-integration8.log`, `native-fixed-integration8.log`). |
| D2 | Closed | `A9 STYLEREF layout` (`integration_test.rs:38486-38503`) lays out a reopened document in deterministic mode. It asserts `Target` twice and no `OLD`, and asserts the runs equal the fresh twin. Base is RED with `"TargetOLD"` (`native-base-integration8.log:313`). M7 is RED on the same leg (`native-mut-M7-integration-r4.log`, tree `mut2-M7` with `integration_test.rs` 5f2b6a2b). The layout resolver reads only `style.name` and `style.style_id` from the model (`crates/rdocx-layout/src/engine.rs:9448-9456`), so the repaired model reader is the one discriminated. I accept that no separate layout-reader mutant is needed. |
| S1 | Closed | `fx314_pdf_fonts` now calls `to_pdf_deterministic` (`integration_test.rs:37321-37322`). A7 also compares `fx314_layout_runs` from `layout_deterministic` for the twins: text, origin, total advance and face family. It asserts `Liberation Mono` for the twin run, and asserts that the reopened embedded run's face data equals the embedded bytes (`:38117-38184`). Python uses `system_fonts=False` (`crates/rdocx-py/tests/test_core.py:16012`, `:16018`, `:16437`). |
| S2 | Closed | A11 (a) compares the first save with the rewritten package parts, in Native (`integration_test.rs:38652-38653`) and Python (`test_core.py:16336-16341`). The Base run fails A11 at `:38655`, the style name getter. So (a) itself passed on Base, as the plan's control requires (`native-base-integration8.log:326-329`). |
| S3 | Partly open | The namespace and R2 wording now matches the code. One new sentence still overstates the fallback. See S3 below. |
| N1 | Open | Unchanged code, see N1 below. |
| N2 | Open | Unchanged code, see N2 below. |
| N3 | Closed | `pqSp ace` is added with its literal written form, without an A14 row, in both suites (`integration_test.rs:37004-37009`, `test_core.py:15840-15842`). |
| N4 | Closed | The leg `A6 building_block_gallery` (`integration_test.rs:38051-38071`) pins "a building block gallery must be a schema enumeration" for every value. It is GREEN on Base, as a control. |
| N5 | Closed | The rpptx leg reopens a part that declares `xmlns:x="urn:x"` and splices `x\ty` (`crates/rpptx/tests/integration.rs:18121-18148`). See N5 below for a remainder. |
| N6 | Open | Unchanged code, see N6 below. |
| N7 | Open | Unchanged code, see N7 below. |
| N8 | Closed | HLD 10 now says the instruction model trims trailing whitespace (`docs/hld/10-bindings-spec.md:1838-1847`). |
| N9 | Closed | INT clarification 3 records the predecessor RED of the tab leg. |

## Defects

None.

## Smells

### S3, HLD 04 says every R1 reader keeps the raw text of an undecodable value
`docs/hld/04-opc-and-packaging.md:171`

The new sentence reads "A value an R1 reader cannot decode, such as one holding `&nbsp;` or a bare `&`, is read as its raw text". Only the readers repaired here behave that way: `attribute_text` (`crates/rdocx-oxml/src/properties.rs:525-532`) and the table caption path. The pre-existing R1 readers propagate the decode error. The comment reader, for example, uses `decoded_and_normalized_value(..)?` (`crates/rdocx-oxml/src/comments.rs:445`, `:479`). The plan's Problem section records this: "The R1 comment reader refuses the same bytes for the whole document." `word_value_text` in `rdocx` `field.rs` also refuses by design.

INT clarification 3 asks that the paragraph "matches the reader classes". This sentence does not match them. It should name the repaired readers, meaning font names, style names, ids, references, `w:val` tokens and the legacy theme typeface, as the ones with the raw-text fallback. It should also say that other R1 readers refuse the value as before. This is a documentation fix only.

## Nitpicks

- N1, `crates/rdocx-oxml/src/text.rs:1016`: carried from pass 1. For a namespace URI holding a referenced tab, the Plan and Record root-merge paths can write different bytes, a literal tab against a space.
- N2, `crates/rdocx-oxml/src/text.rs:5495`: carried from pass 1. A re-recorded `w:fldSimple` rewrites a literal tab in `w:instr` as `&#9;`. This is neither stated nor tested.
- N5, `crates/rpptx/tests/integration.rs:18121`: the new `xmlns:x` sub-leg is reached only on fixed. Base and M19 both stop at `:18094` (`native-base-rpptx8.log`, `native-mut-M19-rpptx-r4.log`). Its own discrimination is therefore not shown, although the leg as a whole is RED on both.
- N6, `crates/rdocx/tests/integration_test.rs:38353`: carried from pass 1. The rich mail merge public route is not exercised. The rename is covered through fragment import.
- N7, `crates/rdocx/src/redaction.rs:1177`: carried from pass 1. Neither these match arms nor the facade namespace envelope sites have a discriminating leg.

## Writer claims checked

- **Native.** The Base run has 72 RED and 3 GREEN: `A6 building_block_gallery`, `A9 malformed fragment reference (control)` and `A9 comparison`. The fixed run has 75 GREEN and 0 RED. Both runs compiled `rdocx` from their own tree. The fixed source record matches the worktree: `integration_test.rs` 5f2b6a2b, `text.rs` 3c307f84, `field.rs` c2c5bb24, `styles.rs` ce49b505.
- **Python A13.** `a13-base-3.log` has 20 failed and `a13-fixed-3.log` has 20 passed. The pytest root is `trees/fixed/crates/rdocx-py`, whose `test_core.py` (707ad541) equals the worktree file. Base `ws_font_matching` fails on the decoded font name getter (`a13-base-3.log:183`).
- **Wheel not rebuilt.** The claim holds. The fixed wheel 69dfc482 was built at 18:42 from `trees/fixed`. Its recorded key files equal the current worktree: `Cargo.lock`, `text.rs`, `properties.rs`, `styles.rs`, `run_properties.rs`, `table.rs`, `theme.rs`, `rdocx` `lib.rs` and `field.rs`, and `custom_properties.rs`. For the files outside that key list, I compared every tracked non-test file under `crates/` with the custody tree `trees/mut2-M7`, which was exported from the fixed tree at 18:40. 231 files were checked, plus the root `Cargo.toml` and `Cargo.lock`. Only `rdocx-oxml/src/styles.rs` (the M7 mutation) and `rpptx/src/lib.rs` (the later rename) differ. The wheel build compiled no `rpptx` crate (`build-fixed.log`, compiling list). So the wheel's product inputs equal the current product source, except for content that might have changed and reverted within those two minutes.
- **Mutants.** M7 kills `A9 STYLEREF layout`. M19 kills the rpptx leg (`native-mut-M19-rpptx-r4.log`, exit 101). The other mutant results come from pass 1. Each product function a mutant changes is unchanged since then, and every leg those mutants killed is still present.
- **Checks.** In `logs/checks.json`, `pass1` reports exit 0 for fmt, strict clippy, prose and `git diff --check`, all started at 20:55. The frozen patch has an mtime of 20:55:51.

## Not found

- **panics, ooxml, structure and correctness.** The product code is unchanged since pass 1, and the pass 1 conclusions stand.
- **tests.** Each new leg was read for its input and assertions. The STYLEREF layout, A7 deterministic and A11 (a) legs each reject the wrong behaviour they target, and each has a Base or mutant RED recorded.
- **contract.** Clarification 3 closes the A9 malformed row and the tab leg evidence. The only residual contract text issue is S3.
- **F-X298 composition.** Nothing changed since pass 1. No product file moved, so the pass 1 composition notes stand.
