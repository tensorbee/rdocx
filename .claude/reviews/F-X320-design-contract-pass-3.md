# F-X320 design contract review, pass 3

Independent review of `F-X320-design.md` draft revision 3, sha256 a39719af94c0cadda89bf874fde86761cfce25f90f43a7b0da18c2730bd886ce, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`, and against pass 2 (`F-X320-design-contract-pass-2.md`, sha256 e99ca01f). The reviewer is not the author. Every `plan:N` below is a revision 3 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`, `F286/` is `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1` and `F322/` is `~/rdocx-temp-custody-20261112/s961-f322-design-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable. One Defect, one Smell, four Nitpicks. Pass 2's D2 and S1 are closed, and D1 is closed for the tracked fixture. The extras.py change is exactly what the INT described and leaves the F-X322 flow alone. Two problems remain. First, the root declaration that Q-F320-8 keeps still makes saved bytes depend on edit order. It appends the binding at the end of the root, while the writer re-roots in canonical order, so two orders of the same edits save the same declarations in a different order. Without the declaration (M12) every pair I tried is order-independent. Second, the Word session package carries the A9c candidate, but no session step tells the user to open it, and nothing records the thread, range and resolved-state observations the F-148 gate requires.

## Pin and source verification

- Canonical is b4cfc02f (F-X333 widened, F-X334 and F-X335 registered). `git diff --stat f0ada780 b4cfc02f -- crates` is empty. At f0ada780 `document.rs` is 1cea5d93, `field.rs` 85c4d0b7, `comments.rs` 141a8038, `integration_test.rs` a244bdbd and `regression_test.rs` 9213bce2, equal to `DESIGN/logs/r3-base-file-shas.txt` and `DESIGN/proto/field.r3base.rs`, `regression_test.base.rs`.
- Prototype hashes match plan:22: `document.f320r3.rs` 175a70b2, `regression_test.f320r3.rs` 02decec4, `integration_test.f320r2.rs` bcd0c35a, `comments.f320r2.rs` 793ce2d3, mutants M11 4c737ff0 and M12 a286820b (`r3-f320-mutant-shas.txt`).
- Recorded whole-binary outcomes: `r3-f320-base-regression-full.outcomes` and `r3-f320-proto-regression-full.outcomes` are equal line for line (2,539 lines, 2,532 passed and 7 ignored on each). The `integration_test` outcome files are equal too (600 lines, the same two environment failures on each). `r3-f320-proto-hash-harness.log` records 175a70b2 and "49 entries match".

## Runs made for this pass

One `git archive b4cfc02f` export at `/private/tmp/s961-f320-329-cp3-export` with its own target `/private/tmp/s961-f320-329-cp3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both paths were removed with `rm -r` at 2026-11-13T20:03:22Z.

| Run | Result |
|---|---|
| `DESIGN/probes/probe_f320.rs`, `probe_f320_r2.rs`, `probe_f320_r3_order.rs`, `probe_f320_r2_comment.rs` on the predecessor (1cea5d93, 141a8038) and on revision 3 (175a70b2, 793ce2d3) | Every route line equals `r3-f320-<side>-run1.log` (the only differences are the scan lines, which need `FX320_SCAN`, and the single-edit legs, which ran in the drafter's second export). The A20 fixture saves 3,550 bytes in both orders on the predecessor and 2,946 in both orders on revision 3. The F-148 candidate is 03ca23e6 and 1189834a. My own namespace scan over the 39 saved parts per tree finds nothing unresolved |
| `body_and_text_box_assets_do_not_depend_on_operation_order` and `fx202_paired_distinct_siblings_three_branches_and_unequal_runs` on revision 3 with `regression_test.f320r3.rs` | Both pass |
| Four further order pairs on the A20 fixture with an added body paragraph, each run in both orders, on the predecessor, revision 3 and M12 | See D1 |

## Pass 2 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed for the tracked fixture, open in general, see D1 below | plan:114-137, :239 |
| D2 | Closed. A9d binds `w` on the cut paragraph, and the whole `regression_test` and `integration_test` binaries are in the evidence with equal outcomes | plan:238, :293, the outcome files |
| S1 | Closed. The 14 `xml_fragment_with_namespaces` sites and the bibliography splice have rows, excluded with the field-result reason, and the user has since answered Q-F320-7 with F-X334 (Nitpick 1) | plan:171-172, :343 |
| N1 | Closed. The list is pinned to m18.1 and controller 8.1 by identifier. Every identifier has the same count in m18 (4214e581), m18.1 (8f50d0cd) and m18.2 (0b1897b6) as in m17. m18 adds four lines containing `P1`, all PackageCompressedEntries phase names (`"P1".into()`, `RP1`, the `k0_roster`), not retained P1 sites. In controller revision 8.2 (`scripts/f286_controller.py`, 5872e3fa) the items sit at `:164`, `:660`, `:875`, `:1001` and `:1005` | plan:204 |
| N2 | Closed | plan:22 |
| N3 | Closed | plan:236 |
| N4 | Closed | plan:237, :324 |
| A9c conditions | Three of four closed: the candidate is regenerated from revision 3 and unchanged, it is in `word-fixtures/SHA256SUMS` and the session package, and the version constants are left to the session commit. The session route itself is S1 below | plan:217, :237 |

## Defects

### D1, the root declaration still makes saved bytes depend on edit order
`DESIGN/F-X320-design.md:114-137`, `:270`, `:302`, `:342`, `DESIGN/proto/document.f320r3.rs` (`declare_writer_root_bindings`, the splice at `root_end - 1`)

`declare_writer_root_bindings` inserts each missing writer binding immediately before the root's closing `>`, after every producer declaration. When the writer later re-roots the part, it emits its canonical bindings first and the producer's after them. So a part that the writer re-roots after the placement saves `w r mc wp v x`, and a part whose last edit does not re-root saves `w r mc v x wp`. I added a body paragraph (`first`) to the A20 fixture and ran four pairs of edits in both orders on each tree:

| Pair | Predecessor | Revision 3 | M12 (no root declaration) |
|---|---|---|---|
| text box picture, body `insert_content` | equal | **differ**, 1,715 bytes each, e1d61e27 against f0773a05 | equal, f0773a05 |
| text box `insert_content`, body picture | differ (2,318 against 2,016) | **differ**, 1,714 bytes each, bd5de9c9 against 7d2b2dae | equal, bd5de9c9 |
| text box picture, body picture | equal | equal | equal |
| text box picture, failed body edit | equal | equal | equal |

In both differing revision 3 pairs the only difference is the root declaration order: `... xmlns:v xmlns:x xmlns:wp` against `... xmlns:mc xmlns:wp xmlns:v xmlns:x`. The first pair is a new order dependence that the predecessor did not have, and the second is an old one that M12 removes and revision 3 keeps. My namespace scan finds every M12 output correct. So the plan's claim that the saved bytes "do not depend on the order of edits" (plan:137, and the HLD 04 sentence at plan:302) is false with the declaration as written, and the Q-F320-8 recommendation (plan:342) rests on that claim. Either insert each binding where `CT_Document::root_start` would put it, directly after the last canonical binding that precedes it in writer order, so a declared root is byte-equal to the root the writer emits, or take M12 and show namespace correctness across the inventory routes. Add at least the two differing pairs to A20, so the order invariant is tested on more than the tracked fixture, and put the result back to the INT, because the Q-F320-8 ruling was made on the stated premise.

## Smells

### S1, the A9c Word session route has no step and records none of the required observations
`DESIGN/F-X320-design.md:217`, `:237`, `.claude/plans/F-X322-design.md:206-219`, `:281`, `:291-297`, `F322/extras.py`, `F322/session.py:229`, `:245-246`

The extras.py edit is exactly the five replacements the INT named. I rebuilt the pre-edit file by reversing them and it hashes to 0d0c7f7b, the hash `F322/rev4/SESSION_PINS.json` and `rev4/MANIFEST.sha256` record. The new fixture is byte-equal (1189834a) in `extras-fixtures/`, `SESSION_PINS.json` (6b407bc3) and `MANIFEST.sha256` (e717627d). Kind `fx320` falls through `docx_facts` to the generic facts, and the postflight still applies the copy refusal, the session-window `dcterms:modified` check and the Word `Application` check. Preflight and postflight treat it as optional and non-gating like the other extras. The F-X322 flow is unaffected, apart from the closing message's hard-coded "of 4" (`session.py:245-246`), which now reads one short with five outputs.

But the session cannot produce A9c's evidence as packaged. The ordered step list the user follows, in the approved `.claude/plans/F-X322-design.md:206-219` and the custody copy, has items 7 to 9 for F-X327 and F-X329 and no item for the comment candidate, so nothing tells the user to open it, inspect the thread, its range and its resolved state, and save `fx320-word-comment-candidate-word.docx`. `.claude/plans/F-X279b-design.md:237` requires those observations, recorded with the candidate SHA and the running Word version and build. `extras.py` records only generic facts, no comments part, reply link, range or `w15:done` state, and the session has no field for a human observation. The F-X322 plan's extras table (`:291-297`) and its `SESSION_PINS.json` hash (`:281`, still 7e26114a) also predate the change. Before the session, the INT must add a step 10 with the exact clicks and observations, record those observations (as notes the user writes, or as comment facts `extras.py` extracts from the saved file), and update the F-X322 plan's extras table, pin and the "of 4" count. A9c stays pending until then.

## Nitpicks

- `DESIGN/F-X320-design.md:15`, `:172`, `:343`. Q-F320-7 is answered B under Q-S961-INT-44: the run-level `xmlns:w` from `xml_fragment_with_namespaces` and the bibliography publishers is F-X334 (`docs/hld/14-development-backlog.md:9590`), after F-X320. Cite F-X334 in the inventory row and mark Q-F320-7 answered.
- `DESIGN/F-X320-design.md:60`. "The prototype diff is `DESIGN/proto/f320r2-proto.diff`" is revision 2's. Revision 3 adds Approach 5, and no revision 3 diff is in custody. Add one, or cite `document.f320r3.rs` against `document.base.rs`.
- `DESIGN/F-X320-design.md:135`. The raw-name test is not "the same conservative raw-name test `plan_w14_on_part_root` uses". `uses_w14_qualified_name` (`rdocx-oxml/src/text.rs:1654`) accepts `<`, `/`, space, tab, CR and LF before the prefix. The prototype checks only `<prefix:` and ` prefix:`, so an attribute after a tab or line break is missed. Placed writer fragments use single spaces, so I found no reachable case, but use the same delimiter set, or say why the narrower test is enough.
- `DESIGN/F-X320-design.md:204`. Give controller 8.2's lines (`:164`, `:660`, `:875`, `:1001`, `:1005`) beside 8.1's, since 8.2 is what `scripts/f286_controller.py` holds now.

## Rulings asked of this pass

- **Q-F320-8.** Revisit it. As implemented, A reintroduces order dependence (D1). A with canonical-position insertion keeps the guard and should remove the dependence. B is order-independent in every pair I ran and namespace-correct in every output I scanned.
- **A9c route.** The Word 16.115 session remains the right place, as pass 2 ruled, but only once S1's step and observation record exist.

## Not found

- Placement correctness. Every saved part of both trees, the order pairs and the M12 outputs resolves every prefix and value token.
- A9d. The updated assertion binds `w` only when the cut paragraph lacks it, and the test passes on revision 3.
- Hash harness. Recorded at 49 entries matching on 175a70b2.
- F-X286 retirement list. Complete against m18.2 by identifier.

Verdict: revise
