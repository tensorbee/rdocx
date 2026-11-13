# F-X327, design contract, pass 2

**Reviewed**: `F-X327-design.md` draft revision 2 (sha256 c7e4dad71df94282262b3cb287057aee75affe49ebb7230ca53b56221b65f862, 241 lines), diffed against revision 1 (`r2/F-X327-design.rev1.md`, sha256 2fd8cda9, equal to the pass 1 subject). Also reviewed: the revision 2 test (`r2/fx327_planned_test_r2.rs`, equal to the added lines of `r2/f327-test-r2.diff`), mutants `r2/M4.diff` and `r2/M5.diff`, and the logs `r2/r2-base.log` to `r2-M5.log`. Every hash in `r2/r2-sha256.txt` verified. Source read at canonical `sprint/s96.1` 5966c8a2.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Pin check

Revision 2 pins 8af7366b. `git diff --stat 8af7366b 5966c8a2` touches only tracker and backlog text, for the F-X330 registration. At 5966c8a2, `crates/rdocx/src/field.rs` is sha256 8b1027df, equal to `r2/field.base.rs`, and `crates/rdocx/tests/regression_test.rs` is sha256 e0a7a363, equal to `r2/regression_test.base.rs`. Every cited source line is therefore unchanged. The F-X327 backlog heading, `docs/sprints/BACKLOG.md:909` and `docs/sprints/CURRENT_SPRINT.md:66` still carry the old title. The plan states that the INT applies the new title at approval (`F-X327-design.md:9`, `:241`), so this is expected.

## Independent rerun

I ran the revision 2 test on a `git archive` export of 5966c8a2 at `/private/tmp/s961-f324-327-cp2-export`, with its own target `/private/tmp/s961-f324-327-cp2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the oracle bin first on PATH. The test text was compiled unchanged in a standalone test binary, with `top_level_field_caches` copied from `crates/rdocx/tests/regression_test.rs:10443-10459`. For each state I copied the drafter's `field.<state>.rs` in and checked its sha256. I also built my own pass 1 M4 against the fixed source, as a second, independently written implementation of the same wrong rule.

| State | `field.rs` sha256 | Result | Legs that differ from the expected vector |
|---|---|---|---|
| base | 8b1027df | RED | evaluate off, evaluate explicit off, update off, mail merge off (all `0 of 1 paragraphs in header:/word/header2.xml`), evaluate retyped first part (`header:/word/headerFirst1.xml`) |
| fix | 85c4d0b7 | GREEN | none |
| M4 (drafter) | ca55fe7f | RED | evaluate aliased default and even only, `KeepStored` for the shared header |
| M5 (drafter) | 92419643 | RED | evaluate first without titlePg only, `KeepStored` for the first-page header |
| M4 (reviewer, pass 1 text) | 5a20529c | RED | evaluate aliased default and even only |

The restore gave `field.rs` 85c4d0b7. These results equal the drafter's RED/GREEN split in `r2/r2-base.log`, `r2-fix.log`, `r2-M4.log` and `r2-M5.log`. I parsed the drafter's `r2-M2.log` and `r2-M3.log` the same way without rerunning them. M2 differs on evaluate off, on, explicit off, update off and both laid-out A8 legs. M3 differs on evaluate off, explicit off, update off and mail merge off. These match the Test plan row (`F-X327-design.md:195`). With the revision 2 test placed in `regression_test.rs` (`r2/regression_test.r2.rs`) and the fixed `field.rs`, `cargo fmt --all --check` passed on the export.

I also checked A6's ordering fact. A separate probe built the main fixture's section, with the raw order even header, even footer, default header. A plain `Document::from_bytes(..).to_bytes()` with no setting change writes the default header, the even header, then the even footer. `set_even_and_odd_headers(false)` and `(true)` write the same order. So the test comment "Saving writes the default reference before the even ones" is accurate. That reordering is pre-existing writer behaviour, and `EG_HdrFtrReferences` admits any order. It is outside this story.

## Pass 1 findings

| Pass 1 finding | Status | Evidence |
|---|---|---|
| S1, no discriminator for layout inclusion against reference type, C4 and C5 only as design probes | Closed | A8 adds the aliased and first-without-titlePg legs, and A6 adds explicit `w:val="false"` and the retyped shape (`F-X327-design.md:147`, `:156`, `:158`). C4 to C7 name local legs (`:171-174`). M4 and M5 are in the mutant row (`:195`) and in Rejected alternatives. The rerun above observed each mutant RED only on its target leg. The explicit-off leg asserts that settings carry `<w:evenAndOddHeaders w:val="false"/>`, so it is not a duplicate of the absent case |
| S2, title, commit subject and HLD impact diverged | Closed | Heading, checklist commit subject and the title row agree (`F-X327-design.md:1`, `:241`). HLD impact lists `docs/hld/14-development-backlog.md` with the retitle at approval and the outcome sentence at completion (`:202-205`), following the F-X318 precedent |
| S3, the Word-saved document was dropped without a decision | Closed | A7 is a pending, non-gating native observation (`F-X327-design.md:157`). Q-F327-2 is answered with provenance (`:240`), the backlog-promise paragraph states why it is not decisive, and the checklist carries it (`:228`) |
| Nitpick 1, overlap inventory | Closed | `F-X327-design.md:143` names F-X320, F-X328 and F-X329, states how F-X329 composes through the layout inclusion rule, and requires the later integration to rerun both regressions |
| Nitpick 2, comments citation | Closed | `field.rs:3282-3284` |
| Nitpick 3, HLD 10 sentence | Closed | `F-X327-design.md:204` now states the SEQ and REF consequence |
| Nitpick 4, parse-drop path | Closed | `F-X327-design.md:105` |

## Defects

None.

## Smells

None.

## Nitpicks

- `F-X327-design.md:157`, `:228`, `:240`. A7 is to be carried by the F-X322 Word session "as one extra export", but only this plan records that. No F-X322 plan exists under `.claude/plans/`, and the F-X322 custody folder holds only its design contract pass 1. To keep the export from being lost when the session is planned, add it to the F-X322 session checklist, or note it in `docs/sprints/CURRENT_SPRINT.md` with the session.
- `F-X327-design.md:9`, `:143`. At 5966c8a2 the sprint also carries F-X330 (`docs/hld/14-development-backlog.md:9550-9557`), which edits only the `rdocx-html` Markdown writer and does not overlap. Re-pin the header to 5966c8a2, or add F-X330 to the inventory, at the next edit or at claim.

## New findings introduced by revision 2

None. The additions are the A6 and A8 legs, the M4 and M5 rows, the two rejected alternatives, the F-X329 composition text and the parse-drop paragraph. Each is consistent with the source and with the rerun above. The Behavior contracts rows for the aliased and first-page shapes cite `document.rs:53653-53665`, which keeps first references whatever `w:titlePg` says and admits an aliased relationship through its default reference. The added legs build all fixtures in code, so the no-binary-fixture rule holds. prose_check reports 0 violations on revision 2.

## Not found

- **correctness**: the product change is identical to revision 1 (`proto/f327-fix.diff`, `field.rs` 85c4d0b7).
- **contract**: every route keeps an entry point and an A-ID, and A7 is explicitly pending.
- **tests**: predecessor RED and fixed GREEN were reproduced independently at 5966c8a2. The decisive predicate is pinned by M4 and M5 on separate legs.
- **panics, ooxml, structure, hash harness**: unchanged from pass 1.

## Cleanup

The export and target were removed with `rm -r` after the run.

Verdict: approve
