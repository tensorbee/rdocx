# F-X329 design contract review, pass 3

Independent review of `F-X329-design.md` draft revision 3, sha256 926959d8b12dbe6bbf17375f22c4b754dec95a7a268ae6ebd6af43a076080003, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`, and against pass 2 (`F-X329-design-contract-pass-2.md`, sha256 5c57db9e). The reviewer is not the author. Every `plan:N` below is a revision 3 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`. Other paths are relative to the canonical root.

## Verdict

Closed. No Defect, no Smell, four Nitpicks. Both pass 2 Smells are closed with discriminating legs and mutants, and every pass 2 Nitpick is closed. My new legs found no wrong render and no unpinned mechanism. The nitpicks are a stale owner name for the follow-up story (the user's Q-S961-INT-45 ruling makes it F-X333), a stale diff citation, a refusal check that matches the literal word `instrText`, and an HLD 10 sentence that reads wider than the check.

## Pin and source verification

- Canonical is b4cfc02f, which registers F-X333 to F-X335. `git diff --stat f0ada780 b4cfc02f -- crates` is empty. At f0ada780 `field.rs` is 85c4d0b7, `template.rs` c0aacb25, `document.rs` 1cea5d93 and `integration_test.rs` a244bdbd, as plan:22 says. The F-X327 shift of eleven lines at `:3260` is applied to every `field.rs` citation.
- The revision 4 prototype matches `DESIGN/logs/r4-fx329-proto-shas.txt`: `field.f329r4.rs` d5a63ef3, `template.f329r4.rs` c6ec61a3, `document.f329r2.rs` b2c30bfb. `r4-f329-proto-hash-harness.log` records those three hashes and "49 entries match".
- Recorded whole-binary outcomes: `r4-f329-base-regression-full.outcomes` equals `r4-f329-proto-regression-full.outcomes` (2,539 lines, 2,532 passed and 7 ignored on each), and the `integration_test` outcome files are equal (600 lines, the same two environment failures).
- `docs/hld/14-development-backlog.md:9580` registers F-X333, "Credit template range header copies in the scoped Field work ledger", depending on F-X329. The user widened it under Q-S961-INT-45 to cover any field beside a scalar in a copied header or footer paragraph, including X8c, and it removes F-X329's interim refusal.

## Runs made for this pass

One `git archive b4cfc02f` export at `/private/tmp/s961-f320-329-cp3-export` with its own target `/private/tmp/s961-f320-329-cp3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both paths were removed with `rm -r` at 2026-11-13T20:03:22Z. `DESIGN/probes/fx329_probe_r4.rs` ran as an extra integration binary on the predecessor and on revision 4, with one test of mine added.

| Run | Result |
|---|---|
| Probe on revision 4 | Every leg equals `r4-fx329-proto-run2.log` (`legdiff.py`). S1 twins: all four runs name `header1.xml` for default references and `headerFirst1.xml` for first references |
| Probe on the predecessor | Equal to `r4-fx329-base-run2.log` except X7 and the S1 twins, where my process chose `headerFirst1.xml` for every range reference: one fixed answer per process, differing across processes, as A19 says |
| G1: a complex `PAGE` field whose `instrText` is in one header paragraph and whose result run, with `{{ title }}`, is in the next, the REF in a third | Predecessor renders 3. Revision 4 renders 5, each copy shows `TITLE` and `1` and resolves its REF. The ledger does not refuse this shape, and the check does not fire |
| G2: literal text `instrText ` beside `{{ title }}`, no field in the paragraph | Revision 4 refuses with the named error, document unchanged. See Nitpick 3 |
| G3: `{{ title }}` inside a `w:hyperlink w:anchor="Loop"`, versioned and formatter | Revision 4 renders 5 on both routes |
| G4: a footer copy whose paragraph holds `{{ title }}` beside a `PAGE` field | Revision 4 refuses with the named error, no formatter call, document unchanged, as A12 says for headers |
| Recorded mutants M1 to M11 against `r4-fx329-proto-run2.log` | Each changes exactly the legs plan:231 names. M9 changes only the S1 twins, M10 only S2, M11 only the five A12 legs, M7 Y3 and S2, M3 also the S1 twins |

## Pass 2 findings

| Finding | Status | Evidence |
|---|---|---|
| S1 | Closed. `equivalent_fragment_leaf_part` prefers the source's own part name, otherwise the lowest. A19 runs the twin headers four times, and M9 (lowest name only) is RED on it alone | plan:96-109, :190, :210, my rerun |
| S2 | Closed. `renamed_names` comes from the selected content, the notes the import copies and the comment dependency XML, the importer map's own sources. A20 keeps a header referencing an outside-range footnote bookmark shared, and M10 is RED on it alone | plan:77-92, :191, :211 |
| N1 | Closed. F-X331 is named as owner of out-of-range references | plan:17, :137, :274 |
| N2 | Closed. A14 states X6's outcome as X7's | plan:187 |
| N3 | Closed | plan:206 |
| N4 | Closed | plan:22 |
| A12 ruling | Closed in substance. The refusal is a named template error raised before any publication or formatter call, `Oxml` no longer leaks, M11 pins it, and the HLD 10 sentence states the limit. The follow-up is now F-X333 (Nitpick 1) | plan:128-132, :185, :212, :243 |

## Nitpicks

- `DESIGN/F-X329-design.md:15`, `:132`, `:185`, `:243`, `:282`. The "admission story the INT is putting to the user" is F-X333 (`docs/hld/14-development-backlog.md:9580`), widened under Q-S961-INT-45 to any field beside a scalar in a copied header or footer paragraph, X8c included, and removing this plan's interim refusal and HLD 10 sentence. Name F-X333 in those places and mark Q-F329-3 answered.
- `DESIGN/F-X329-design.md:65`. "The prototype diff is `DESIGN/proto/f329r3-proto.diff`" is revision 3's. Revision 4 changed `field.rs` and `template.rs` again (`field.f329r4.rs`, `template.f329r4.rs`) and no revision 4 diff is in custody. Add one, or cite the two files against the f0ada780 base.
- `DESIGN/F-X329-design.md:132`. The check tests whether an item's raw bytes contain `fldSimple` or `instrText`, so text that merely contains those words refuses (G2). Test for a `w:fldSimple` or `w:instrText` start tag by qualified name. The input is unlikely and the refusal atomic, so this is cosmetic, and F-X333 removes the check.
- `DESIGN/F-X329-design.md:243`. "one of its paragraphs holds both a scalar tag and a field" reads as covering G1, a scalar in the result paragraph of a field that begins in an earlier paragraph. G1 renders correctly and the check does not fire. Say "a scalar tag and a field instruction or simple field".

## Not found

- Copy programs. Scalars, structural blocks, footers, first and even references, row and sibling ranges and the formatter all behave as the A-table says, on my reruns and the recorded mutant kills.
- Confinement. The policy bit and identity state stay template-only, F-X318 A7 holds in the controls, and the deterministic reuse is the only change that reaches `import_fragment` and building blocks, declared at plan:109 and :142.
- Correct sharing. Y1, Y2, Y6, Y3, Z1 and S2 stay shared and byte-equal to the predecessor.
- Atomicity. Every refusal leg, G2 and G4 included, leaves the document unchanged and makes no formatter call.
- F-X327 composition. X6 resolves like X7 on the composed prototype.
- Hash harness. 49 entries match on the recorded revision 4 sources.

Verdict: approve
