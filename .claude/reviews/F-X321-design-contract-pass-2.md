# F-X321 design contract pass 2

Reviewer: independent design contract reviewer, S96.1. I did not write the draft or pass 1.

Subject: `F-X321-design.md`, sha256 2d0ef5ebfe7d2fea015e9668d633da22dca81ea354914a4b2fd22fa5c4306a0d, draft revision 2 of 2026-11-13. Revision 1 (`F-X321-design.rev1.md`) and pass 1 (`F-X321-design-contract-pass-1.md`) read beside it.

## Base and method

The plan pins d1d597b7. At the start of this review canonical `sprint/s96.1` was e1118639, and `git diff --stat d1d597b7 e1118639` is `docs/sprints/CURRENT_SPRINT.md | 8 ++++++++` only, so the pin claim held. During the review canonical moved to 07975428 (6283bf73, 82d55a77 F-X307 pin, d6fe39bc, 07975428 F-X319). That delta touches `crates/rdocx/src/field.rs`, `crates/rdocx/tests/integration_test.rs`, `crates/rpptx/tests/integration.rs` (one SHA pin line), `docs/hld/04-opc-and-packaging.md`, plans, reviews and the tracker. It adds or removes no `0.1[5-8].0` literal, and the HLD 04 AppVersion sentence is still at `:276`. The re-pin at claim (plan `:194`) covers it.

The revision 2 prototype ran at 1d0cd644, before F-X308 integrated at e7cc614b. I therefore reran it at e1118639 in a `git archive` export at `/private/tmp/s961-f321-cp2-export` with a throwaway git index, toolchain 1.97.1, `CARGO_NET_OFFLINE=true`, Python 3.12.13. Results:

- Predecessor, whole `scripts.test_sprint_workflow` module: `Ran 251 tests`, `OK (skipped=2)`.
- `f321_bump_rev2.py` applied with every asserted count, `106 edits`, 50 files.
- Old carriers with the new test file, the 21 tests of `f321r2-policy-tests.txt`: `FAILED (failures=15, errors=2)`, 15 methods, T6 in three subtests, T10 and T11 raising. This matches A4 exactly.
- `cargo update --workspace --offline`: 26 `Updating` lines, `Cargo.lock` 26 insertions and 26 deletions, `imagesize` and `pdf-writer` unchanged, `cargo metadata --format-version 1 --locked --offline` exit 0.
- Bumped tree, whole module: `Ran 251 tests`, `OK (skipped=2)`, before and after K13.
- `unified-release-family`: `v0.18.0` and `rpptx-v0.16.0` print `ok`, `v0.17.0` and `rpptx-v0.15.0` refuse with the two messages of the Behavior contracts row.
- Every K10 literal in the seven Rust tests is a substring of the bumped manifests. I did not compile the Rust tests.
- K13: the recorder plus `f321_transcribe.py` reached a fixed point after two passes, then `validate_inventory` printed `27 distinct workspace READMEs and 22 publishable package inventories validated` and `validate_measurement_evidence` returned True. It still validated after committing the result to a clean tree. The bump diff with K13 is 53 files, as the plan says. `oxml-layout` 0.16.0 measured 9,719,044 compressed bytes, 14,842,125 member bytes, 92 members, which leaves 766,716 bytes under the 10 MiB limit.

Both `/private/tmp/s961-f321-cp2-export` and `/private/tmp/s961-f321-cp2-target` were removed afterwards and `ls -d` confirms neither exists. No tracked file was edited.

## Pass 1 findings against revision 2

| Pass 1 | Status | Evidence |
|---|---|---|
| D1 | Closed | Grouping every `0\.1[57]\.0` hit of `scripts/test_sprint_workflow.py` by enclosing method at e1118639 gives exactly the K14 rows T1 to T14, the named fixture ranges (`:415-540`, `:723-782`, `:1094-1106`, all synthetic), the tool pins (`:1551`, `:4740`, `:4795`, `:4811`, `:5068-5072`), the mode refusal `:1192`, the skipped history `:6827`, `:6831` and the published notes `:1262`, `:1265`. No current carrier is left out. The RED count was reproduced |
| D2 | Closed | K12 now owns all four constants, the K13 procedure is a transcription with a fixed-point rule, and Contract closure (`:294`) lists the transcribed set. Reproduced at e1118639, but see S2 for one missing precondition |
| D3 | Closed | `:188` and the Q-F321-1 row (`:300`) carry the full answered set plus F-X298. The F-X308 rule (`:192`) is one-directional. BACKLOG status at `:188` matches `docs/sprints/BACKLOG.md:868-905` |
| S1 | Closed | K17 (`:94`) gives two in-place substring edits, and T14 passes on the bump with the `"prepared at\n  0.18.0"` key |
| S2 | Closed | HLD 04 is cited (`:52`, `:156`), A7 is relabelled as GREEN on both (`:206`, `:212`), Hash harness and the checklist name the `docProps/app.xml` change. Precedent supports the claim that no test pins a saved Word container through AppVersion: `word_chart_candidate_is_bound_to_recorded_sha` (`crates/rdocx/src/document.rs`) pins a Minimal-profile save whose digest last changed in bbc21a86, and survived every minor bump since |
| S3 | Closed | K17 and HLD impact classify `docs/hld/15-build-and-toolchain.md:1516-1519`, A9 names the headroom. See N4 for wording |
| S4 | Closed for its stated case | `:117` and A6 name the INT under Q-S961-INT-36 when the offline record fails. The wider case is S1 below |
| S5 | Closed | T1's published-history block carries the comment, and `:142` explains why it is kept |
| N1 | Closed | `:152`, A10 cite `.github/workflows/wheels.yml:915-935` |
| N2 | Closed | K18 cites `.github/workflows/ci.yml:319` |
| N3 | Closed | `:99-100`. The 183 history hits reproduce at d1d597b7 and e1118639 |
| N4 | Closed | `f321r2-base-family-preflight.log` refuses `rpptx-v0.16.0` with exit 1 |
| N5 | Mostly closed | Re-pinned at d1d597b7, but several lines are still at their 1d0cd644 positions, see N1 below |

## Fresh review

Carrier search. I grepped every tracked file outside the history classes for `0.17.0`, `0.15.0`, `0.17` and `0.15` without a patch digit, `0_17_0`, `0_15_0`, `00.0017`, `v0.17`, `v0.15`, the previous releases `0.16.4` and `0.14.4`, and collisions with `0.18.0` and `0.16.0`. Every hit is a K-row carrier, a named exclusion, a float, the `pdf-writer = "0.15"` dependency, historical issue text in `crates/rdocx-py/tests/test_core.py`, or the env-gated F-X237 baseline check at `crates/rdocx-py/tests/test_core.py:9275`. No `package.json`, `__version__`, `.pyi`, `AGENTS.md` or `.agents/skills` carrier exists. `Cargo.lock` holds 10 workspace entries at 0.17.0 and 16 at 0.15.0. Ten manifests inherit the workspace version and 17 are explicit. No missed carrier.

Claim order. The backlog edge `F-X298, F-X301` (`docs/hld/14-development-backlog.md:9464`) is kept as the semantic dependency and the INT order is a separate gate. That is consistent with `.claude/commands/design.md` step 3.

Release order. `git tag --contains 03701b9c` is empty, and the stable family's `oxml-*` pins are checked with `cargo info` at `.github/workflows/wheels.yml:915-935`, so the Shipping order section is right.

### Smells

#### S1. No owner for a K13 record invalidated by a packaged-source change after F-X321

Plan `:115`, `:117`, `:205` (A6), `:300` (Q-F321-1).

The plan says F-X321 "re-records on its own claim Base, which by Q-F321-1 holds every other source change" (`:115`), and the Q-F321-1 row itself states that "a re-record is valid only until the next packaged source change" (`:300`). The claim gate is a list of F-IDs, but packaged sources also change outside F-IDs. During this review the INT landed 82d55a77, an F-X307 test-only pin repair routed at c0241637 after the plan pin, which edits `crates/rpptx/tests/integration.rs`. That file is a member of the `rpptx` crate archive (`tar -tzf target/package/rpptx-0.16.0.crate` lists `rpptx-0.16.0/tests/integration.rs`). Every archive also packages `Cargo.lock`. Sprint review remediation and final-gate fixes after F-X321 are the same class. The member-byte check is exact (`scripts/readme_doctests.py:1348-1349`), so any such change turns `python3 scripts/readme_doctests.py` red. The only named handoff (`:117`) is for an offline record that "cannot resolve a dependency". A6 says only that "U032 reruns the gate on the final source". U032 in the final gate union is a plain rerun with no re-record step. The HLD 15 `oxml-layout` sentence, whose N comes from the final K13 row (`:264`, `:288`), has the same gap in both cases.

Fix: extend `:117` and A6 so that any packaged-source change integrated after F-X321's record, and the offline-failure case, both route to the INT, which reruns the K13 procedure at the final gate under Q-S961-INT-36 before `/verify --full` and updates the HLD 15 `oxml-layout` figure from the new row. Say in Dependency readiness that INT repairs outside the F-ID list, such as 82d55a77, belong to the claim Base when they land before the claim.

#### S2. The K13 recorder only works with the default Cargo target directory

Plan `:109`, `:113`, `:117`, `:250`.

`build_package_archive` runs `cargo package` and then reads `REPO_ROOT / f"target/package/{name}-{version}.crate"` (`scripts/readme_doctests.py:1282`). With `CARGO_TARGET_DIR` set elsewhere, which is how the plan's own prototype was described (`:27`, "its target at `/private/tmp/s961-f323-design-target`") and how S96.1 commonly runs isolated builds, the recorder exits 1 with `README doctest error: missing generated archive .../target/package/oxml-chart-0.16.0.crate`. I hit exactly that at e1118639 before unsetting the variable. Step 5 (`python3 scripts/readme_doctests.py`) reaches the same function. An implementer can read this failure as "the offline record cannot resolve", which is the trigger for the INT handoff at `:117`, and hand off a step that would have worked.

Fix: in step 1 say that the recorder and step 5 run with `CARGO_TARGET_DIR` unset, so the archives land in the tree's own `target/package`, and that the `:117` handoff applies only to a dependency resolution failure, not to a missing archive.

### Nitpicks

- **N1.** Plan `:27`, `:99`, `:101`, `:156`, `:206`. The plan says every line was re-read at d1d597b7, but these are still at their 1d0cd644 positions. At d1d597b7 the AppVersion tests are at `crates/rdocx/tests/integration_test.rs:1772` and `:1796`, not `:1763` and `:1787`. The `00.0015` fixture is at `crates/rdocx/tests/regression_test.rs:299033`, not `:299009`. The wasm-pack pins are at `docs/hld/12-testing-strategy.md:4207` and `:4687`, not `:4177` and `:4657`. 07975428 adds 549 lines to `integration_test.rs`, so the A7 lines move again. A7's `app_version` filter is unaffected.
- **N2.** Plan `:27`. "106 exact edits ... eleven of them confined to one test method". `f321_bump_rev2.py` makes nine `edit_method` calls and its log has nine `::` lines. The script's comments also number the tests T2 to T7 where the plan's table says T1 to T6.
- **N3.** Plan `:91`, `:121`, `:294`. "Fifteen test methods ... reach current carriers" counts table rows, not methods. T3 is a helper reached by two methods, so T1 to T15 cover 16 methods, of which 15 are RED and T15 is GREEN on both. Contract closure's "every one of the fifteen policy methods is RED on the predecessor" therefore reads as including T15. Say "15 RED methods, T1 to T14, plus T15 with no test edit".
- **N4.** Plan `:264`, `:267`. The HLD 15 rewrite has keeping the TTF files raise the archive "from 4,936,099 bytes at 0.15.0 to N bytes at 0.16.0". N also includes the version move, README growth and every other S96.1 change to `oxml-layout`. At e1118639 plus the bump N is 9,719,044 against F-X308's 9,718,737. Prefer "keeps the verified `oxml-layout` 0.16.0 crate archive at N bytes, against 4,936,099 bytes before the encoded assets". Also, `:267` keeps the joined-number spelling, but the HLD 10 and HLD 15 rewrites write "main eb980e94..." and "at eb980e94..." with a space where the source has "main24af95d3...".
- **N5.** Plan HLD impact `:258-265`. `docs/hld/15-build-and-toolchain.md:753-754` says "Preparation changes release carriers, assertions, and selected-family notes without changing runtime behavior." This preparation writes no notes (`:142`, K16) and moves the AppVersion stamp. Either list that sentence in HLD impact or say why it stays.

## Counts

Defects 0, smells 2, nitpicks 5.

Verdict: revise
