# F-X318 design contract review, pass 3

Independent review of `F-X318-design.md` revision 4, sha256 2ec8ffed52226ecf3406d5fdce991e1156c10c02392e4aa94e58b058bc0c341f, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", and against pass 2 (`F-X318-design-contract-pass-2.md`, sha256 504cdac9). The reviewer is not the author. Every `plan:N` below is a revision 4 line. Other paths are relative to the canonical root unless they start with `DESIGN/`, the custody directory.

## Verdict

Closed. No Defect, no Smell, six Nitpicks. Pass 2's D1 and S1 and every pass 2 Nitpick are closed. The allocate-all-then-patch-once design applies each part's map exactly once, and I found no new defect in it across 7 fixtures, 3 consumers, both policies and region rows, 63 legs in all.

## Pin and source verification

- Canonical `sprint/s96.1` HEAD is f32b593f, clean. `field.rs` is 39efd021, `document.rs` is still 0bba2cd6, `integration_test.rs` is 3df65e51.
- `DESIGN/proto/f318r4-on-f319.diff` is exactly `diff -u` from the canonical f32b593f `field.rs` to `DESIGN/proto/field.f318r4.rs`, so the prototype layers on the integrated F-X319 with no drift. Layering it and `f318r4-document.diff` onto a `git archive f32b593f` export gives `field.rs` 0c53a341 and `document.rs` 52a34bd2, as `rev4-proto-run1.sha.txt` records.
- The mutant diffs reproduce their recorded sha256 when applied to `field.f318r4.rs`: M15 ccc9ac68, M14 2b6af15e (plan:523, `DESIGN/logs/mutants-summary.txt:43-44`).
- `rev4-proto-run1.log` and `rev4-r3-run1.log` each hold 102 `PROBE` lines. Exactly 10 differ, all K1 and K2. Every other leg is byte-equal on revisions 3 and 4, as plan:68 says. `rev4-mutants-red-legs.txt` shows M15 RED only in K1 and K2 and M14 RED only in X1 and X2.
- Controls: `rev4-fixed-existing-*.log` give 66, 12 with 1 ignored, and 16. With the f32b593f `integration_test.rs`, `rev4-fixed-existing-integration-f319test.log` gives 13 with 1 ignored. `rev4-proto-fmt.log` is empty and `rev4-proto-clippy.log` finishes clean.
- Test placement at f32b593f: `rich_section_merge_keeps_each_record_part_and_identity` at `integration_test.rs:31171`, `rich_region_row_companions_follow_renamed_bookmarks` at `:32869`, `fn form_tag` at `:33414`, as plan:444 and :448 say. `docs/sprints/BACKLOG.md:901` reads F-X319 `done`.

## Line translation after F-X319

The hunks of `git diff d1d597b7 f32b593f -- crates/rdocx/src/field.rs` are `+2` after `:5459`, `:5476` replaced by 10 lines, `:7457-7460` replaced by 21 and `:7462-7464` replaced by 2. I compared 36 cited `field.rs` anchors line for line between the two files. Every one outside the rewritten lines matches under plan:58's rule, for example `:5783` to `:5794`, `:6487` to `:6498`, `:6662` to `:6673`, `:7465` to `:7492`, `:7479` to `:7506`, `:8012` to `:8039`, `:8913` to `:8940`, `:14532` to `:14559`, `:18704` to `:18731`. The two cited anchors on rewritten lines are N3.

## Runs made for this pass

One `git archive f32b593f` export at `/private/tmp/s961-f318-cp3-export` with its own target `/private/tmp/s961-f318-cp3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the revision 4 prototype layered in. The custody probe was copied in as an extra integration binary with one added test. Each fixture went through `mail_merge_rich` and `mail_merge_sections_rich` with records `a`, `b`, `c`, region rows (2 records of 2 rows) in both methods, and two imports under `default()` and `rename_all()`. The report lists whether bookmark ids and names are distinct across the main part, headers and footers, then every REF outcome. Both paths were removed with `rm -r` afterwards.

| Fixture | What it probes | Revision 4 |
|---|---|---|
| Q1 first | Three-part chain: default header defines `HdrMark` and references `FirstMark`, first-page header defines `FirstMark` and references `FtrMark`, footer defines `FtrMark` and references `HdrMark` | every leg distinct, every REF resolves to its own record's or row's `HdrMark-T`, `FirstMark-T`, `FtrMark-T` |
| Q1 even | Q1 with the second header referenced as `w:type="even"` | every leg distinct, every part's references renamed to the same three names as Q1 first. `evaluate_fields` refuses with `source inventory identified 0 of 1 paragraphs in header:/word/headerFirst1.xml`, and so does the unmerged source fragment, so that refusal predates F-X318 |
| Q2 dup | Header and footer each define an original `Dup`, at the same id 7, and each references `Dup`. The body references `Dup` | distinct names. The header REF resolves `dup-h-T`, the footer REF `dup-f-T`, the body REF `dup-h-T` (the earlier definition keeps the key, plan:283) |
| Q3 shared | One header bookmark part referenced by two mid-body section breaks | copied and allocated once per import, distinct, every REF `hm-T` |
| Q4 cross decoy | Header defines an original `MailMerge2` and references `FtrMark`. Footer defines `FtrMark` and references `MailMerge2`. The body references both | distinct, `hmm2-T`, `fm-T`, `target-T` on every route |
| K1, K2 | The plan's decoy fixtures, also through region rows and the default policy | every REF `target-T` |

## Pass 2 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed. Each part's own map is allocated through `allocate_copied_story`, every part's defined names join the importer map, and then each part is patched once from its original `wrapped` bytes (plan:196-226). No attribute is mapped twice, so a fresh name equal to an original name can no longer chain. plan:285 states the reason correctly. A15 and C11 pin it, M15 rejects patch-twice, M14 rejects patching before every definition is joined | plan:15, :194-265, :285, :483, :503, :523, `rev4-proto-run1.log`, `rev4-r3-run1.log` K1 and K2, my Q4, K1 and K2 legs |
| S1 | Closed. HLD 10 is the implementer's edit (plan:16, :535, :556). The HLD 14 bullet reads "none by this story". The six carriers are named, and the backlog sentence covers `import_fragment`'s repeated id | plan:535 |
| N1 | Closed | plan:562 |
| N2 | Closed. The A14 section values match `rev3-proto-run1.log` X1 and X2 | plan:482 |
| N3 | Closed | plan:448 |
| N4 | Closed | plan:421 |
| N5 | Closed. The translation rule is stated and holds, see above. N3 below is a residue | plan:58, :444 |
| N6 | Closed | plan:392 |

## New-defect hunt

- **Name collisions between parts allocated in one pass.** All parts draw names from the one `BodyIdentityState`, so their fresh names are distinct. Where two parts define the same original name, each part's own rename wins inside that part, because its own map is joined under the importer map with `or_insert` (plan:213-219). The joined map takes the first definition for the body. Q2 confirms both.
- **Preserved reserved ids.** `allocate_copied_story` preserves every reserved bookmark id before any patch (plan:254-260). Q2 shows two parts that share an original id 7 receive distinct ids. Q1, Q3 and K2 show distinct ids in sections, rows and imports.
- **Parts shared across sections.** The fresh-copy guard keeps a part referenced twice out of `copied_stories` a second time (Q3).
- **First-page and even headers.** They take the same `HEADER` branch (Q1 first and even).
- **Repeated imports.** The state is rebuilt from the destination for each import (`field.rs:5577` at d1d597b7), so the second copy draws fresh names and ids (Q1 to Q4 and K1 and K2 under both policies).
- **F-X319's region row remap.** Rule 2 renames row header references with the row map once, and section mode renames them again with the record map, together with the body that defines them. Both maps' keys are names the import allocated, so neither chains. Q1 to Q4 and K1 and K2 are GREEN through region rows in both methods.

## Title carriers and backlog sentence

- `git grep` at f32b593f finds the current title in four tracked places: `docs/hld/14-development-backlog.md:9430`, `docs/sprints/BACKLOG.md:900`, `docs/sprints/CURRENT_SPRINT.md:58` and `docs/sprints/SPRINT_PLAN.md:3571`. The other two carriers are `.claude/scratch/S96.1-run.json` (`features.F-X318.title`, line 5663) and this plan's H1 (plan:1). That is the six plan:535 names. The proposed title equals the commit subject at plan:558 after its capital letter.
- The backlog sentence goes after the Q-F318-2 sentence that ends the F-X318 entry at `docs/hld/14-development-backlog.md:9438`. It is grammatical and true. N4 notes one case it leaves out.

## Nitpicks

- **N1.** plan:417, the Rule 1 consumer row, still names `freshen_copied_story` as the shared provider. Revision 4 removed that function. Name `allocate_copied_story` and the patch loop.
- **N2.** plan:483, A15's revision 3 evidence says it was "RED for record 1 and the first import". That holds for sections and imports. In `mail_merge_rich` every output was RED, because each output is its own first record (`rev4-r3-run1.log`: K1 `decoy-a`, `decoy-b`, `decoy-c`, K2 `hdecoy-a`, `hdecoy-b`, `hdecoy-c`).
- **N3.** Three cited anchors fall on text F-X319 rewrote or reflowed. The translation rule (plan:58) does not cover them.
  - `field.rs:5476` (plan:562, "region remaps") is the line F-X319 replaced. The region remap is now at `:5478-5487`.
  - `:7457` starts the doc comment F-X319 rewrote. It appears in the ranges `:7457-7489` and `:7457-7624` (plan:77, :433, :444).
  - The HLD 04 sentence "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" is now at `docs/hld/04-opc-and-packaging.md:2193-2194`, not `:2191-2193` (plan:130, :533).

  Re-pinning by content covers all three.
- **N4.** plan:535, the backlog sentence scopes the refusal to "section mode or region rows". The shared-id case A13 (g) also refused in `mail_merge_rich` (`rev3-base-run1.log`, `C3 shared id rich error Other("duplicate bookmark id 0 in authored XML")`). The sentence stays true but promises less than A13 delivers.
- **N5.** plan:535 gives lines for two carriers. Add `docs/sprints/CURRENT_SPRINT.md:58`, `docs/sprints/SPRINT_PLAN.md:3571` and the run-state key `features.F-X318.title` so the INT edits are exact.
- **N6.** The evidence pointers are behind revision 4 in two places.
  - plan:525 cites only the revision 2 and 2.1 clippy and rustfmt logs. Cite `rev4-proto-clippy.log` and `rev4-proto-fmt.log`, which pass.
  - plan:68 counts 163 changed lines in `f318r4-on-f319.diff`. The diff has 166 `+` and `-` body lines.

## Observation outside scope

Q1 even shows that `evaluate_fields` refuses a document whose `headerFirst1.xml` part is referenced with `w:type="even"`, with `source inventory identified 0 of 1 paragraphs in header:/word/headerFirst1.xml`. The unmerged source fragment refuses the same way, so the refusal does not come from F-X318 or F-X319. The fixture is synthetic, a part created by `set_first_page_header` and re-typed. The INT may log it for triage if an authored even header reproduces it.

## Counts

Defects 0, Smells 0, Nitpicks 6.

Verdict: approve
