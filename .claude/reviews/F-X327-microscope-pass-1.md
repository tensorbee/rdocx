# F-X327, microscope, pass 1

**Reviewed**: the uncommitted worktree diff of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x327-claude` on `work/f-x327-claude`, claim Base 49e4c4ce. 4 files, 283 insertions, 8 deletions: `crates/rdocx/src/field.rs` (+15 -4), `crates/rdocx/tests/regression_test.rs` (+262), `docs/hld/10-bindings-spec.md` (+5 -3), `docs/hld/14-development-backlog.md` (+1 -1). `git diff | shasum -a 256` gives fe536c2e7c6910ca07694ebe8ad57bba995751ed818e559435cfb023c6b3bf5b, equal to custody `f327-impl.diff`. The four resulting files match custody `final-file-sha256.txt` (`field.rs` 85c4d0b7, `regression_test.rs` 7d1cb0f1, HLD 10 bc196830, HLD 14 29a1f60a).
**Contract**: `.claude/plans/F-X327-design.md` revision 2, approved at 73fc3fb7, with design contract passes 1 and 2.
**Reviewer**: independent microscope reviewer, not the implementer or a design contract reviewer
**Verdict**: 1 defect, 0 smells, 4 nitpicks

## Method

I exported 49e4c4ce with `git archive` to `/private/tmp/s961-f327-mic1-export`, applied the custody diff and checked every resulting file hash above. Own target `/private/tmp/s961-f327-mic1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Each state swapped only `field.rs`, checked its sha256 and restored 85c4d0b7 afterwards.

| Run | `field.rs` | Result |
|---|---|---|
| New test and the 9 plan controls | fixed 85c4d0b7 | 10 passed |
| Full `regression_test` binary | fixed 85c4d0b7 | 2532 passed, 0 failed, 7 ignored |
| New test, base | base 8b1027df | RED on evaluate off, evaluate explicit off, update off, mail merge off (`0 of 1 paragraphs in header:/word/header2.xml`) and evaluate retyped first part (`header:/word/headerFirst1.xml`). Equal to the writer's `logs/base-planned.log` |
| M2 and M3 from custody `mutants/` | 7476e46c, e4293708 | RED on the legs RUNS.json records. M2 on evaluate off, on, explicit off, update off, aliased and first without titlePg. M3 on evaluate off, explicit off, update off and mail merge off |
| M6, the rejected `owners.is_empty()` predicate | b7d7fa9d | Survives the new test and all 9 controls |
| M8, the predicate restricted to `WordStory::Header` keys | 0a8b4f09 | RED on the new test at evaluate on only, plus two controls |
| M9, `None` nodes in the notes arm too | 7b931b32 | New test GREEN. Two controls RED |
| Probe, see Correctness | base and fixed | Below |

I parsed the writer's M2 to M5 logs with custody `tools/legs.py`. They give the leg split RUNS.json claims, and M4 (ca55fe7f) and M5 (92419643) are the files design contract pass 2 already reran.

## Defects

### D1, the HLD 10 sentence says REF in an unplaced part keeps its stored display, and it does not
`docs/hld/10-bindings-spec.md:2785-2787`, from the plan's HLD impact text at `.claude/plans/F-X327-design.md:204`

The added sentence ends "so SEQ and REF there keep their stored display". I put the same field set in the laid-out odd header and the unplaced even header of one document (setting off) and ran `evaluate_fields` and `update_fields` on the fixed source:

| Field in the unplaced even header | Outcome | Same field in the laid-out odd header |
|---|---|---|
| `REF Target` (body bookmark) | `Resolved("target text")`, cache rewritten, `w:dirty="0"` | `Resolved("target text")` |
| `REF HM_even` (bookmark in the even part itself) | `Resolved("hmark even")` | `Resolved("hmark odd")` |
| `REF Target \h` | `Resolved("target text")` | same |
| `REF Target \p` | `KeepStored`, "REF relative source lacks an accepted physical binding" | `KeepStored`, "REF relative position is unavailable across story owners" |
| `SEQ Figure` | `KeepStored`, cache `9`, `w:dirty="1"` | `Resolved("Error! Main Document Only.")` |
| `STYLEREF "Heading 1"` | `KeepStored`, "STYLEREF field lacks an accepted physical binding" | `Resolved("Heading text")` |
| `= 2+3`, `IF 1 = 1 "yes" "no"` | `Resolved("5")`, `Resolved("yes")` | same |

`evaluate_ref` (`crates/rdocx/src/field.rs:18070-18124`) reads `self.bookmarks` for a plain REF and needs `current_field_source` only for `\p` and the numbering switches, so a plain REF resolves with no physical owner. The code is right, since a REF in a laid-out header resolves the same way. The spec sentence is wrong: plain REF does not keep its stored display, and STYLEREF, which does change, is not named. The test (`crates/rdocx/tests/regression_test.rs:10639-10892`) carries only `=` and `SEQ`, so nothing pins the REF claim either way.

The implementer copied the approved HLD impact text exactly, so this is also a plan contract finding. Fix: amend the plan's HLD impact line and the HLD 10 sentence to state what the code does, for example "so SEQ and STYLEREF there keep their stored display, as REF does with `\p`". Adding a plain REF and a STYLEREF to the even part of the main fixture would pin the corrected sentence. The wording change needs the INT, because it edits approved text.

## Smells

None.

## Nitpicks

- `crates/rdocx/tests/regression_test.rs:10777-10789`, `:10889`. The unreferenced footnote holds no field, so the leg rejects only a refusal in the notes arm. Plan C5 (`.claude/plans/F-X327-design.md:172`) also claims it rejects "a relaxation in the notes arm". M9, `None` nodes for every note, keeps this leg and the whole new test GREEN. Existing controls `f280_ordinary_ref_consumes_related_targets_and_retains_cross_story_positions` and `ordinary_sequence_updates_preserve_related_table_and_control_owners` kill it, so the gate holds. Only the C5 wording overstates the leg.
- `crates/rdocx/tests/regression_test.rs:10842-10848`, `:10884`. The mail merge leg asserts only "1 documents". My probe showed `mail_merge` with `Name = Ann` writes "Ann" into the unplaced even header's MERGEFIELD, so the behaviour is right, but the leg would not notice a merge that skipped the even part.
- `crates/rdocx/src/field.rs:3263-3266`. The predicate is kind-agnostic while the owner filter at `:3238-3259` is kind-matched. A part referenced as an even header and also as a default footer is laid out only as a footer, so the header listing still refuses (`0 of 4 paragraphs in header:/word/header2.xml`). Base refuses the same input with the same message, and no producer writes it, so it is not a regression.
- `crates/rdocx/src/field.rs:3263-3271`. "No laid-out story carries this part" is today equivalent to "only even references while the setting is off", because `build_layout_input` (`crates/rdocx/src/document.rs:55215-55252`) has no other silent omission that reaches this arm (the parse-failure path refuses earlier in `legacy_story_paragraphs`, plan `:105`). A future layout input change that drops another header would now evaluate it without an owner instead of refusing. The plan records this trade at `:101` and `:143` for F-X329. M6 survives as the plan predicts, because no fixture can make a laid-out part lose its nodes. Recorded, no action.

## Correctness

The change gives `vec![None; paragraphs.len()]` only when no value of `input.story_part_names` equals the part name (`crates/rdocx/src/field.rs:3263-3271`). That map holds only Document, Header, Footer, Footnote and Endnote stories (`crates/rdocx/src/document.rs:55174`, `:55229`, `:55250`, `:55311`, `:55329`). A header or footer enters it only through `header_footer_rel_ids_for_layout` (`document.rs:53653-53665`), which drops a reference only when it is `even` and the setting is off. So the `None` branch is reached exactly by parts that layout leaves out. A part that is laid out still takes `owners.first()` with `unwrap_or_default()`, and an empty owner list still refuses at `field.rs:17547-17553`.

Paths checked, on the fixed source with the probe fixture (odd header and even header each holding a bookmark, a paragraph of 13 fields, a table cell SEQ and a VML text box SEQ):

- `evaluate_fields`: 30 evaluations, outcomes as in D1. Setting on gives 30 evaluations identical between base and fixed.
- `update_fields`: count 30. The even header keeps SEQ `9`, `8` and the text box `7`, each `w:dirty="1"`. The formula becomes `5`, REF becomes `target text`, both `w:dirty="0"`.
- `update_all_fields` and `update_layout_backed_fields`: succeed. The layout-backed route is unchanged and keeps the existing "source did not reach pagination" diagnostics.
- `mail_merge`: MERGEFIELD in the even header merged. `mail_merge_sections` with two records: succeeds, and `evaluate_fields` on the result succeeds.
- `mail_merge_rich` and `mail_merge_sections_rich` (F-X318 code): succeed on base and fixed, since neither calls `evaluate_fields_with_policy`. `evaluate_fields` on their output refuses on base and succeeds on fixed, with the same split of outcomes.
- Aliased default and even relationship, first-page part without `w:titlePg`, and the footnote: the test legs, confirmed GREEN.
- Text boxes inside the even header take the text box arm (`field.rs:3299-3400`), which always assigns one node slot, so they never refused. They keep SEQ stored in both headers, a pre-existing text box behaviour outside this story.

On base, every probe route that evaluates refuses with `0 of 4 paragraphs in header:/word/header2.xml`. This confirms the product change is the whole fix.

## Interaction with nearby stories

- **F-X318.** Rich merge copies header and footer parts with fresh identities. A copied part reaches evaluation through the same `field_story_parts` listing and the same `story_part_names` membership, and no code keys on part name patterns. A copy referenced as even while the setting is off is unplaced and evaluated without an owner, as the source part is. My rich merge probes had no fragment, so they did not copy a part. The composition argument rests on the shared predicate, not on a copy fixture.
- **F-X329.** Its plan does not exist yet. The backlog row (`docs/hld/14-development-backlog.md:9540` on `sprint/s96.1` e3ffa6c9) gives each template range copy its own header parts and references. The F-X327 plan states the composition and the warning not to rely on the inventory guard (`.claude/plans/F-X327-design.md:143`). The fourth nitpick above is the same point. If F-X329 copies an even reference while the setting is off, the copy is unplaced and SEQ and STYLEREF there keep their stored display, as D1 corrects the sentence to say.

## Discrimination

| A-ID | Leg | Discriminated by |
|---|---|---|
| A1 | evaluate off | Base RED, M2, M3 |
| A2 | evaluate on | M2, M8 |
| A3 | update off | Base RED, M2, M3. Asserts SEQ `9` with `Some(true)` and formula `5` with `Some(false)` |
| A4 | mail merge off, update pages off | Base RED on merge. Pages is a control |
| A6 | explicit off, retyped | Base RED on both, M2 and M3 on explicit off |
| A8 | aliased, first without titlePg, footnote | M4, M5, M2. Footnote, see the first nitpick |
| A5, A7 | controls, Word observation | Final gate, and pending and non-gating as approved |

M2 to M5 cover the wrong fixes that matter: unplacing every part, forgetting footers, keying on reference type and treating inactive first parts as unplaced. M8 is killed. M6 survives as the plan records. M9 survives the new test and is killed by existing controls.

## HLD text

- HLD 10 `docs/hld/10-bindings-spec.md:2785-2787` equals the plan's HLD impact text word for word. It is wrong on REF, see D1.
- HLD 14 `docs/hld/14-development-backlog.md:9528` ends with the plan's outcome sentence word for word, under the title the INT applied at approval (`:9520`).

## Not found

- **contract**: one product hunk, as Approach shows, byte equal to the prototype (`inputs/f327-fix.diff` against `f327-impl-field.diff`). The test equals `inputs/f327-test-r2.diff` line for line. Nothing beyond the plan.
- **panics**: `vec![None; paragraphs.len()]` cannot panic, and no indexing or arithmetic was added.
- **ooxml**: no parser, serializer or child order change.
- **structure**: no new trait, generic, wrapper, module, file or flag. The comment states the reason.
- **tests**: the new test fails on the predecessor and passes on the fix, discriminating as tabled above.

## Cleanup

The export, target and probe directory were removed with `rm -r` after the runs.

Verdict: not ready. 1 defect (D1), which is a text correction to approved HLD wording and needs the INT.
