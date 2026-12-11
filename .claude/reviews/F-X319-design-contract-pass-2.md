# F-X319 design contract review, pass 2

Independent review of `F-X319-design.md` revision 2, sha256 08983ec820fcc69b816da2af12dabc51ebdab3a8f61bf6daeea2d6bab940ba17, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", and against every finding of pass 1 (`F-X319-design-contract-pass-1.md`, sha256 0a72778f). The reviewer is not the author. No build was run. Every `F-X319-design.md:N` below is a revision 2 line.

Evidence read: revision 2 and its diff against revision 1.1 (e03bf2a8), `probes/f318_f319_probe.rs` (the `f319_rev2_probe` test, `owned_companion_report`, `tagged_rows`, `tag_after`), `logs/rev2-base-run2.log`, `logs/f319-alone-run3.log`, `logs/f319-alone-mutant-A-N{1,2,3,4}-*.log`, `logs/rev2-f319-mutants-red-legs.txt`, `logs/mutants-summary.txt`, `logs/mutant-file-shas.txt`, `logs/prototype-file-shas.txt`, every `.sha.txt` and `*-existing-field-sha.txt` file, `logs/f319-alone-existing-*.log` against `logs/base-existing-*.log`, `logs/s1-variant-run1.log`, `logs/s1-variant-f316-test.log`, `logs/rev2-mutant-N4c-*.log`, `logs/cleanup.txt`, `proto/s1-pre-expansion-variant.diff`, `proto/mutant-f319-alone-mutant-A-N*.rs.diff`, `F-X318-design.md` Rule 2, and canonical HEAD 695c76c1 with a clean tree.

## Verdict

Closed. Zero Defects, zero Smells, four Nitpicks. Every pass 1 finding is closed on the evidence. The four Nitpicks are wording and record items that do not change the contract. No finding needs a user decision. The plan can go to the INT for approval. Approval does not make F-X316 `done`.

## Pin and source verification

- HEAD 695c76c1 has e430ac35 as an ancestor. `git diff --stat f5724b85 695c76c1` touches only `.claude/plans/F-X300-design.md`, `F-X301-design.md`, `F-X306-design.md`, `docs/hld/14-development-backlog.md` and three sprint trackers, and nothing under `crates/`. `field.rs` is b38a6324 and `document.rs` is 8740d3bc at HEAD. The pin statement at `F-X319-design.md:30` is correct, so every pass 1 source anchor still holds.
- Backlog `docs/hld/14-development-backlog.md:9440-9448` holds, `:9444` reads `Depends on: F-X316`. F-X316 is still `in-progress` at `docs/sprints/BACKLOG.md:898` and `docs/sprints/CURRENT_SPRINT.md:56`, and the plan still blocks the claim on it (`F-X319-design.md:186`).
- Run identity. `f319-alone-run3.sha.txt` and `f319-alone-existing-field-sha.txt` give `field.rs` 15ec493f and `document.rs` 8740d3bc. `rev2-base-run2.sha.txt` gives b38a6324 and 8740d3bc. `s1-variant-run1.sha.txt` gives 233d3f15, equal to `proto/field.f319-pre-variant.rs` in `prototype-file-shas.txt`. Each F-X319-alone mutant was restored to 15ec493f with a verified equality (`mutants-summary.txt`).
- Prose. `python3 scripts/prose_check.py` on revision 2 reports 0 violations.

## Pass 1 findings

| Pass 1 | Status | Evidence |
|---|---|---|
| D1 comment exclusion undiscriminated | Closed | A5 now holds a template comment ranged on the `Item` paragraph whose text carries `REF Item \h` and an anchor `Item` (`F-X319-design.md:208`, probe `:1238-1307`). N4 on the F-X319-alone source drops only `&shared_comments` (`proto/mutant-f319-alone-mutant-A-N4-no-comment-exclusion.rs.diff`) and is RED only in `O5` (`rev2-f319-mutants-red-legs.txt`). Its O5 lines show the held comment at `MailMerge2` and the held note unchanged at `Item`, exactly as `:245` states |
| D2 answer provenance | Closed | `docs/sprints/CURRENT_SPRINT.md:325` at e430ac35 records both answers: "F-X319 is claimed and integrated before F-X318, and F-X318 depends on F-X319", and the held note on a region row is "logged as findings outside both stories". `docs/hld/14-development-backlog.md:9434` reads `Depends on: F-X316, F-X319`. The plan cites both at `:188`, `:296`, `:297`. Canonical assigns no Q-S961-INT number, so the provisional IDs stand (`:292`) |
| S1 overstated rejection evidence | Closed | The variant was prototyped (`proto/s1-pre-expansion-variant.diff`). `s1-variant-run1.log` shows every O leg `own`, held entries at `Item`, R1 `MailMerge1`, `MailMerge2`, R3 `MailMerge1` to `MailMerge4`, and `I2 identities region` body `wp:docPr` `1`, `2` against `2`, `4` on the predecessor and on F-X319. `s1-variant-f316-test.log` passes the F-X316 test, so the A6 (b) claim was rightly withdrawn. The rejection at `:76` and `:234` now rests on observed churn, and the unprobed axes are named |
| S2 presence, not ownership | Closed | `owned_companion_report` (probe `:1106-1176`) maps each bookmark to the `target-T` tag in its paragraph and reports `own`, `other-row U` or `dangling NAME` per tagged entry. `tag_after` reads up to the next `<`, so `t1` and `t12` cannot alias. O1, O4 and O5 are all `own` on F-X319 alone and all `dangling` on the predecessor. A1 to A4 now state `own` (`:204-207`) |
| S3 policy stated as necessity | Closed | `:146` states the exclusion as the Q-F319-1 no-behaviour-change policy and cites N2 resolving the held note to row 1. The HLD 04 sentence keeps only the imported-companion rule (`:254`). The consumer map and contract rows at `:167` and `:180` match |
| S4 evidence on the combined prototype | Closed | N1 to N4 ran on 15ec493f. N1 and N3 are RED in O1, O4, O5 and the R legs. N2 is RED in R2 and O5. N4 is RED in O5 only. The F-X319-alone controls give 66, 12 with 1 ignored and 16 passed, as on the predecessor, and the 19 F-X316 digest lines of `f319-alone-existing-integration.log` equal those of `base-existing-integration.log`. The combined runs are labelled extra evidence (`:39`, `:245`) |
| N1 A5 setup | Closed | `w:bookmarkEnd` present, held note and comment expectations stated (`:208`) |
| N2 doc comment | Closed in the plan | Whole comment given, reflowed (`:131-139`). See P1 |
| N3 cost | Closed | `:155-156` |
| N4 zero rows | Closed | A7, `tagged_rows(1, 0)`, `[[]]` in both modes on predecessor and F-X319 (`O0 zero rows`) |
| N5 one-caller helper | Closed | Kept with a reason. F-X318 Rule 2 calls `rich_shared_companions(&candidate, &template)` (`F-X318-design.md:274`), and F-X318 now depends on F-X319 |
| N6 title | Closed as a proposal | `:256`. See P3 |
| N7 test size | Closed | About 300 lines, helpers named (`:194`) |
| N8 benign literal rename | Closed | Semver `:160` and contract row `:182`, marked unprobed |

## Checks on what revision 2 adds

- Mutant RED legs. All four agree with the test plan at `:245`, and each is RED in at least the named A-IDs. No mutant is RED in a control (A6, A7).
- Zero-row path. On predecessor and fix the zero-row region returns and reaches nothing, so the extra helper call adds no refusal, consistent with Error order at `:151`.
- A5 in sections mode, `tagged_rows(2, 1)`. Both records keep the held note and comment at `Item`, and each section's fragment entries are `own`. The region set and the F-X316 section set agree on the held entries.
- Rejection choice. The variant is a correct rename once with a smaller product diff, since it needs no helper and no exclusion. Revision 2 no longer claims otherwise, and it states the deciding criterion, byte stability of output the defect does not require changing (`:71`, `:76`). That criterion is consistent with the registration in `CURRENT_SPRINT.md:313`, under which the story changes no other story contract.

## Findings

### Defects

None.

### Smells

None.

### Nitpicks

**P1.** `F-X319-design.md:129-139`, `:40`. The specified doc comment differs from the prototype's, which still carries the revision 1 partial edit (`proto/field.f319.rs:7485-7492`, unchanged 15ec493f). The rustfmt and clippy evidence at `:40` therefore covers different comment text. The change is comment-only. Say that the implementation takes the comment from `:131-139`, not from the prototype.

**P2.** `F-X319-design.md:296`, `:288`. The Q-F319-1 quotation starts in the middle of a compound subject, "a template-held note on a region row that names a bookmark inside the region are logged as findings outside both stories". The canonical answer names only a held note. The plan's finding and A5 extend it to a held comment, which is the same policy. Quote the full sentence from `CURRENT_SPRINT.md:325` and say that the plan applies it to the comment half too.

**P3.** `F-X319-design.md:256`, `:278`. The proposed retitle touches four carriers: `docs/hld/14-development-backlog.md:9440`, `docs/sprints/BACKLOG.md:901`, `docs/sprints/CURRENT_SPRINT.md:59` and `docs/sprints/SPRINT_PLAN.md:3572`. The commit subject at `:278` already uses the new title. If the INT keeps the registered title, the subject and the trackers diverge. State that the commit subject follows whichever title is recorded at claim.

**P4.** `F-X319-design.md:76`. The evidence label "I2 region" is the probe leg `I2 identities region rich0` and `sections` in `s1-variant-run1.log`. Use the leg name.

## Closure check summary

- Promised operations: the existing `mail_merge_rich` and `mail_merge_sections_rich`, unchanged signatures. A1 to A4 prove each imported reference names its own row's bookmark. A5 proves both exclusion halves. A6 proves body parity, and A7 the zero-row control.
- Kinds and placements: body region rows at depth one and two in both modes, zero, one and many rows. Table row regions, cells and controls stay excluded at `field.rs:8788-8792`.
- Mutants N1 to N4 are each RED in a named A-ID on the source that integrates first.
- Dependency readiness: F-X316 `in-progress` blocks the claim. The F-X319 before F-X318 order is recorded on canonical. The open questions are answered with sources that exist. No item needs a user decision.
