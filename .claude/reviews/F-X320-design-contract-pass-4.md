# F-X320 design contract review, pass 4

Independent review of `F-X320-design.md` draft revision 4, sha256 6ce6c375ef50ffd1c1e9de26b1481be91970cf49609b41cb80828f64b6cd3424, prototype diff `DESIGN/proto/f320r5-proto.diff` (6ae40fba), against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`, and against pass 3 (`F-X320-design-contract-pass-3.md`, sha256 33aa1578). The reviewer is not the author. Every `plan:N` below is a revision 4 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1` and `F322/` is `~/rdocx-temp-custody-20261112/s961-f322-design-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable, on one Smell. No Defect, one Smell, four Nitpicks. Pass 3's D1 is closed. The writer-rank placement is order-independent on every producer root order I tried, twelve of them, across five commuting edit sets and two three-edit sets, and M13 and M15 fail where they should. The session package now records the thread, range and resolved state from the saved file and carries a repair marker, and the F-X322 core flow is unaffected. The Smell is what A9c's evidence now is. F-X279b's gate asks for a CUA-controlled open and observations, while step 10 has the user open the file and observe nothing. The plan dropped "CUA-controlled" from A9c without recording that the gate was relaxed.

## Pin and source verification

- Canonical is a6ab74da, which integrates F-X330 and F-X332. `git diff --stat b4cfc02f a6ab74da -- crates` touches `rdocx-html` and `crates/rdocx/tests/regression_test.rs` only. `document.rs` 1cea5d93, `field.rs` 85c4d0b7, `comments.rs` 141a8038, `integration_test.rs` a244bdbd, `rdocx-oxml/src/document.rs` 27d5427f and `text.rs` 893dc32e are unchanged. `regression_test.rs` moved from 9213bce2 to 995e5b2f: 451 lines of F-X330 tests inserted at `:404136`, so `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` moves from `:405203` to `:405654`. `body_and_text_box_assets_do_not_depend_on_operation_order` stays at `:5030` (Nitpick 4).
- Prototype and mutant hashes match plan:22 and `DESIGN/logs/r5-f320-mutant-shas.txt`: `document.f320r5.rs` 42185364, M11 80bd7ef5, M12 8110d682, M13 10ed74c3, M14 46776da4, M15 5de4d98c.
- Recorded evidence: `r5-f320-proto-lib-full.log` 1,215 passed, 0 failed, 13 ignored. `r5-f320-proto-regression-full.outcomes` and `r5-f320-proto-integration-full.outcomes` equal the predecessor's `r3-f320-base-*-full.outcomes` line for line. `r5-f320-proto-hash-harness.log` records 42185364 and "49 entries match". The kill sets in `r5-f320-mutant-*.log` match plan:291. The producer-order fixture prints under `FX320V3` and `FX320V4`: on revision 4 the order leg and both pairs are equal. M11 breaks the order leg and the first pair, M13 and M15 break both pairs, and M12 and M14 break neither.

## Runs made for this pass

One `git archive a6ab74da` export at `/private/tmp/s961-f320-329-cp4-export` with its own target `/private/tmp/s961-f320-329-cp4-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both paths were removed with `rm -r` at 2026-11-14T00:09:30Z. Another agent's cargo processes were left alone.

**Order matrix.** A lib test module of mine builds the A20 fixture with a body paragraph `first` and a text box, under twelve producer roots:
- `w r v x`, `v w x r`, `x v r w`, `w v r x`, `v x w r`, `r x w v`
- `w r mc v x`, `v mc w x r`, `x mc v w r`
- `y v w x r`
- `w r mc w14 v x` with `mc:Ignorable="w14"`
- `w14 v mc x w r` with the same

It runs every order of seven edit sets on each root. Five of the sets commute: text-box picture with body `insert_content`, text-box `insert_content` with body picture, the two pictures, text-box picture with body `insert_field`, and those three together. The two others are a text-box picture, a text-box hyperlink and a body picture, and a text-box `insert_content`, a body `insert_content` and a body picture. Two edits on one story do not commute, so I grouped those orders by the relative order of the same-story edits. That gives 108 comparison groups per tree. The same test ran on the predecessor, revision 4, M12, M13 and M15:

| Tree | Groups with more than one saved main part | Namespace scan over 312 saved parts |
|---|---|---|
| Predecessor (1cea5d93) | 72 | clean |
| Revision 4 (42185364) | **0** | clean |
| M12, no root declaration | 0 | clean |
| M13, append | 72, each differing only in where `wp` sits on the root | clean |
| M15, after the last canonical predecessor | 54, six on each of the nine roots where a producer binding precedes a canonical one, none on the three whose producer bindings all follow the canonical ones | clean |

Every revision 4 root comes out in the writer's order (`w r mc wp`, then the producer's other bindings in source order). That fits the plan's argument at plan:135. The save always re-roots through `CT_Document::root_start`, which replays a declared `wp` among the producer bindings, so only a `wp` placed before every producer binding comes out where the writer's own `wp` would.

## Pass 3 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed. The writer-rank placement removes the order dependence on every root and set I tried, with M13 and M15 as discriminating controls, and keeps the root declaration that Q-F320-8 chose | plan:135, :239, :269, :291, the matrix above |
| S1 | Partly closed, see S1 below | plan:217-222, :237, `F322/extras.py`, `F322/session.py`, `DESIGN/F-X322-step10-draft.md` |
| N1 | Closed. F-X334 cited, Q-F320-7 answered | plan:172, :343 |
| N2 | Closed. `f320r5-proto.diff`, `f320r3-proto.diff` and `f320r3-to-r5.diff` are in custody and cited | plan:60 |
| N3 | Closed. The raw-name test takes `<`, `/`, space, tab, CR and LF, A21's tab leg is RED under M14 only | plan:134, :248, `r5-f320-mutant-M14-space-only.log` |
| N4 | Closed | plan:204 |

## The session package

- **`extras.py`, b17b2131 to 5c6c7241.** The new code is confined to these:
  - the docstring
  - the `marker` output `fx320-repair-offered.txt`
  - `ElementTree` parsing in `part_by_type` and `comment_facts`, by namespace
  - the `fx320` branch of `docx_facts`
  - the marker branch of `postflight`
  - `matches_input` for `fx320`

  Every other output keeps its path. `comment_facts` resolves a reply's parent through `paraIdParent` to the comment whose last paragraph carries that `paraId`, which is how Word links threads. It counts range starts, ends and references, and takes the text between start and end. The five validation records in `DESIGN/extras-validation/` show what the drafter claims. The unchanged candidate is refused on all three authentication checks. The faithful save is authenticated and matches. The reopened save is authenticated and mismatches on thread, anchors and resolved state. The marker alone is authenticated. Marker and docx together produce the note.
- **`session.py`, b6c76233 to 7e97b012.** It changes one comment and prints the count against `len(extras.OUTPUTS)`. That count is read inside the existing guard, so a failed `load("extras")` prints "an unknown number" and still writes `SESSION.json` and `DECISION.json` first. The F-X322 core flow is unaffected.
- **The marker is unambiguous as a positive record.** If it is present inside the session, Word offered repair. A docx alone is authenticated as a Word save, and under step 10 that means the open needed no repair. Both together is the recorded ambiguity. In that case the docx record itself still reads `authenticated: true` and `matches_input` all true, and only the marker's record and the `problems` list carry the ambiguity (Nitpick 1).

## Smells

### S1, A9c's evidence no longer meets F-X279b's gate, and the plan does not say the gate was relaxed
`DESIGN/F-X320-design.md:237`, `DESIGN/F-X322-step10-draft.md`, `.claude/plans/F-X279b-design.md:237`, `crates/rdocx/src/comments.rs:8043`

F-X279b's gate for this pin reads "a separate CUA-controlled open of those exact new bytes without repair and the required thread/range/resolved-state observations". The ignored test's reason is "requires pinned Microsoft Word and human thread UI evidence". Revision 3's A9c said "a CUA-controlled native open". Revision 4's says "a native open", and step 10 says "the user is not asked to judge whether the thread, the range or the resolved state survived". So the planned evidence has three parts:
- a user-operated open, not a CUA-controlled one
- no repair, inferred from the absence of a marker
- the thread, range and resolved state read from the file Word saved, not observed in Word's comment pane

That is good evidence that Word opened the bytes and re-serialized the thread intact. It is not evidence that Word displayed the thread, the reply under the root, the range or the resolved state, and that display is what the gate and the ignored test name.

The fix is one of two:
- Add a short observation the user writes in step 10 and the postflight records. For example: the comment pane shows one thread of two comments, the reply sits under Ada Lovelace's comment, that thread is shown resolved, and the range covers "Review this sentence.".
- Have the INT record, in the plan and against F-X279b, that a user-operated open plus saved-file facts satisfies this gate for the 16.115 session.

Either way, A9c should state which.

## Nitpicks

- `F322/extras.py`, postflight marker branch. When the marker and the docx are both present, mark the docx record too, `authenticated: false` or an `ambiguous_repair` flag, so a reader of that record alone cannot take it as a clean open.
- `F322/extras.py`, `comment_facts` and `matches_input`. The comparison keys threads, anchors and resolved state by comment id. A Word save that renumbers comment ids, or that writes `done` on a reply of a resolved thread, reads as a mismatch though nothing was lost. State how the INT reads a mismatch, or compare by thread position and parent structure instead of ids.
- `DESIGN/F-X322-step10-draft.md`. In Word 16.115 for Mac the comment pane opens from the Comments button at the right of the ribbon, or Review, then Show Comments. "Review, then Comments" may not match the label the user sees. Name both, as items 8 and 9 name both ways to update a field.
- `DESIGN/F-X320-design.md:22`, `:238`. Re-pin at a6ab74da: `regression_test.rs` is 995e5b2f, and A9d's test now starts at `:405654`. `regression_test.f320r3.rs` was built on 9213bce2, so A9d's edit applies by content.

## Rulings asked of this pass

- **Q-F320-8 as implemented.** Confirmed. Writer rank keeps the root declaration and is order-independent on every producer order and edit set I tried. M13 and M15 are the right controls, and M12, the alternative the INT did not choose, is also order-independent on the same matrix.
- **The session package.**
  - The `fx320` facts cover the "observed result" and the thread, range and resolved state as saved, not as displayed (S1).
  - The repair marker is unambiguous as a positive record (Nitpick 1).
  - The F-X322 core flow is unaffected.
  - Step 10 is clear apart from the pane label (Nitpick 3).

## Not found

- Placement correctness. Every one of the 1,560 parts saved by the matrix across five trees resolves every element, attribute and value prefix.
- The A21 raw-name and producer-order legs, and the M11 to M15 kill sets, as recorded.
- Whole binaries and harness, as recorded at b4cfc02f, with `crates/rdocx` source unchanged at a6ab74da.

Verdict: revise
