# F-X321 design contract pass 1

Reviewer: independent design contract reviewer, S96.1. I did not write the draft.

Subject: `F-X321-design.md`, sha256 33a87e64d6fa0757eca4468e97b9c41385cc38bef0edc48e5296c38ac98eb03e, draft revision 1 of 2026-11-13.

Read at canonical `sprint/s96.1` HEAD 695c76c1. The only delta from the draft's pin 38ba5ee8 is in `.claude/plans/F-X301-design.md`, `.claude/plans/F-X306-design.md`, `docs/hld/14-development-backlog.md:9434` and `docs/sprints/CURRENT_SPRINT.md:325`, so every source line the draft cites still reads as cited. I also read the uncommitted worktrees `rdocx-s961-f-x308-claude` and `rdocx-s961-f-x306-claude`, the drafter's probes and logs, and the F-X275 bump commit 0c7c62f0 and measurement refresh af9d7042 as precedent. No build, no tracked change.

INT answers checked: Q-F321-1 (claim F-X321 last, after F-X308, F-X301, F-X306, F-X286, F-X318, F-X319, F-X322 and F-X323), Q-F321-2 (offline record first, then the Q-S961-INT-36 final gate network allowance), Q-F321-3 (F-X321 edits `CLAUDE.md`).

## Verdict

Not closed. 3 defects, 5 smells, 5 nitpicks. No user decision is needed. Every fix is mechanical or follows from the INT answers.

What holds:

- Family membership is right. It matches `RELEASE_CRATES` (`scripts/sprint_workflow.py:813-823`) and `validate_unified_release_family` (`:3749-3793`). `rpptx-wasm` stays 0.12.1 at `crates/rpptx-wasm/Cargo.toml:5`, its root pin on `rpptx` follows K3 and its CI literal at `.github/workflows/ci.yml:671` stays.
- K1 to K4, K6 to K12 and K10 are complete for manifests, the lock, Python projects, the WASM CI literal, README install snippets and the Rust manifest-contract tests. I re-derived the 25 `Cargo.toml` lines, the 16 explicit manifests, the 10 inherited manifests, the 26 lock entries and all seven Rust sites. No package uses an explicit path-dependency version. No `.pyi`, `__init__.py` or `package.json` carries a version. The CLI `--version` is clap-derived (`crates/rdocx-cli/src/main.rs:14`, `crates/rpptx-cli/src/main.rs:12`). The only runtime stamp is `rdocx_app_version` (`crates/rdocx/src/document.rs:9561-9567`). `rpptx` stamps AppVersion `"1"` (`crates/rpptx/src/lib.rs:41124`) and is not version-derived.
- The SemVer expectation is right. `_semver_scope` (`scripts/sprint_workflow.py:2075-2092`) reads the manifests. 0.18.0 and 0.16.0 are first unpublished minors with explicit empty-line applicability, which `.claude/commands/verify.md:286-288` accepts without claiming old-line compatibility. The probe log matches.
- The shipping order is right. The stable pins require shared 0.16.0, so `rpptx-v0.16.0` must precede `v0.18.0`.
- The hash harness is unaffected. `scripts/hash_harness.py:42-48` hashes no `docProps` part.

## Defects

### D1. K14 misses eight policy test methods that pin current carriers

`F-X321-design.md:73`, `:81-95`, `:159`, `:176`, `:198`, `:247`

The draft lists six assertion sites reached by seven methods. The draft's own grep, `git grep -n -E "0\.1[57]\.0" -- scripts/test_sprint_workflow.py`, also returns these current-carrier sites. None of them is in K14, in the exclusions at `:79` or in `f321_bump.py`:

| Test method | Lines | Effect on the bumped source with no edit |
|---|---|---|
| `test_measurement_rows_require_complete_dated_provenance` | `scripts/test_sprint_workflow.py:7512` | The mutation `"| 0.17.0 |"` becomes a no-op. The unmutated README validates, so `assertFalse` fails. Discrimination is lost silently |
| `test_incubating_release_family_is_prepared_at_0_13_1` | `:7719`, `:7721`, `:7754-7768`, `:7777-7799` | The incubating and workspace versions, 14 README requirements and the seven K10 Rust literals, read as source text. Fails |
| `test_python_release_contract_keeps_distribution_versions_independent` | `:8232-8233` | Fails |
| `test_rdocx_v0_15_0_unified_family_contract` | `:8358`, `:8360`, `:8371` | `validate_unified_release_family("v0.17.0")` raises on the bumped source, as the draft's own `f321-family-preflight.log` shows (exit 1) |
| `test_rpptx_v0_13_1_unified_family_contract` | `:8435`, `:8437` | Same for `rpptx-v0.15.0` |
| `test_chart_ownership_uses_shared_crate_and_exact_legacy_shim` | `:9449` | Compares the `oxml-chart` workspace pin to `"0.15.0"`. Fails after K3 |
| `test_rpptx_0_13_1_recovery_is_version_aligned_and_line_ending_safe` | `:9549` | Compares 16 manifests to `"0.15.0"`. Fails after K4 |
| `test_agent_facing_claim_contract_rejects_stale_mutations` | `:10550`, positive check at `:10441-10449` | Requires `CLAUDE.md`'s "prepared at X across the exact seven-package stable family" to equal the workspace version. Its `"prepared at\n  0.17.0"` mutation becomes a no-op after K17 |

Precedent: F-X275 changed 126 lines of this file in 0c7c62f0, including the incubating family test. The prototype changes about 40. The A4 predecessor shape ("RED in exactly the seven test methods ... nine failures") and the twelve-test list in `f321-policy-tests.txt` are therefore wrong. The prototype GREEN covered only those twelve tests and never ran the module. The Test plan does run the whole module at implementation (`:199`), which would expose the failures. But the contract's inventory and its RED/GREEN expectation must be right before approval, and closure (`:247`) claims every grep hit is classified.

Fix: add the eight methods to K14 and to the Policy assertions table with their exact edits. Add them to the named predecessor list, re-run the old-carriers-with-new-tests RED and record the true count. Note that the `:7777-7799` literals double-pin the K10 Rust sites, so a K10 edit with no matching test edit is RED.

### D2. K13 describes a regeneration the tool does not perform, and omits two edit targets

`F-X321-design.md:71-72`, `:161`, `:204`, `:240`, `:247`

`python3 scripts/readme_doctests.py --record-measurements` only prints a Markdown table (`scripts/readme_doctests.py:1545-1590`). It writes nothing. The README gate compares each README table to `MEASUREMENT_ROWS` (`:731-733`), which is built from `ARCHIVE_MEASUREMENTS` (`:395-418`), `PACKAGE_VERSIONS` (`:420-423`) and `ARCHIVE_REMEASUREMENT_DATES` (`:369-392`) through `archive_row` (`:438-451`). `validate_archive_measurement` compares the packaged archive to those constants too (`:1337-1365`). A re-record therefore means editing `ARCHIVE_MEASUREMENTS` and `ARCHIVE_REMEASUREMENT_DATES` in `scripts/readme_doctests.py` and the 22 README rows, all transcribed from the recorder output. F-X275 did exactly that in af9d7042. The printed rows also carry the old dates, because `archive_row` reads `ARCHIVE_REMEASUREMENT_DATES` (`:449`), so the date column needs its own rule.

The draft says "never hand-edited" (`:72`). K12 lists only `README_REQUIRED_TEXT` and `PACKAGE_VERSIONS` (`:71`), and closure counts K13 as "regenerated" (`:247`). An implementer following the contract cannot reach A6.

Fix: state the procedure exactly. Run the recorder, then transcribe compressed bytes, member bytes and member count into `ARCHIVE_MEASUREMENTS` for every changed package. Set each re-measured package's `ARCHIVE_REMEASUREMENT_DATES` entry to the recording date. Update the 22 README rows to equal the regenerated `MEASUREMENT_ROWS`. Copy only recorder output. Add both constants to the edited set in Contract closure.

### D3. Claim gate and overlap rule are inconsistent with the Q-F321-1 answer

`F-X321-design.md:141-150`, `:236`, `:253-255`

The answer makes F-X321 the last claim, after F-X308, F-X301, F-X306, F-X286, F-X318, F-X319, F-X322 and F-X323. The draft does not match:

- The Q-F321-1 row (`:253`) lists F-X301, F-X308, F-X318, F-X319, F-X322 and F-X323. It omits F-X306 and F-X286 and still reads "Open".
- Dependency readiness (`:146`) and the first checklist item (`:236`) gate the claim only on F-X301 and the two declared providers.
- The F-X308 overlap rule (`:148`) is symmetric ("Whichever of F-X308 and F-X321 integrates second"). Under the answer, F-X321 always integrates second.

Fix: record all three answers in Open questions with their provenance. Restate the claim gate as the answered set, each done or covered by an approved dependency-prefix checkpoint. Make the overlap rule one-directional: F-X321 re-pins and re-applies on the integrated tree. The backlog edge `F-X298, F-X301` can stay as the semantic dependency, with the ordering recorded as an INT claim-order gate.

## Smells

### S1. The `CLAUDE.md` replacement text is underspecified against its policy test

`F-X321-design.md:220`, `:76`

The draft rewrites "`CLAUDE.md:14-16`" to a two-sentence text. Line 16 also starts the sentence "The immutable v0.11.0 attempt published only `rdocx-opc` and `rdocx-oxml`", which continues on line 17. `scripts/test_sprint_workflow.py:10446-10449` requires that sentence. The mutation at `:10550` keys on the exact wrap `"prepared at\n  0.17.0"`. A wholesale rewrite of lines 14 to 16 can drop the v0.11.0 sentence or rewrap the line. Specify two in-place substring edits instead. On line 15, change `0.17.0 across` to `0.18.0 across`. On line 16, change `release was 0.16.4.` to `release was 0.17.0.`. Keep the wrap. Under Q-F321-3 this file is a required carrier, not an optional one, because `:10441-10445` fails when the workspace version moves without it.

### S2. The AppVersion change is disclosed but under-evidenced and not tied to its spec

`F-X321-design.md:77`, `:109-111`, `:162`, `:168`, `:230-232`

The change from `00.0017` to `00.0018` in `docProps/app.xml` of every fresh or repaired Word package, through Rust, Python, WASM and the CLI, is by specification. `docs/hld/04-opc-and-packaging.md:275-279` defines AppVersion as the crate major and minor in `XX.YYYY`, so the stamp is a version carrier and its move is consistent with the backlog's "No product behaviour changes". It needs no hash declaration, because the harness hashes no `docProps` part. It needs no golden update, because `git grep "00\.0017"` finds nothing and the only stored AppVersion literal is the input fixture `00.0015` at `crates/rdocx/tests/regression_test.rs:299009`.

But A7's named test checks only the `XX.YYYY` shape (`crates/rdocx/tests/integration_test.rs:1763-1784`). It is GREEN on both sources, so `:168` ("A7 observed" as predecessor RED) overclaims, and nothing local pins `00.0018`. Cite HLD 04:275-279 in Output changes. Say in the Hash harness section and the commit body that `docProps/app.xml` bytes change in every saved Word package. Then either keep `00.0018` as probe-only evidence (`probe_f321_appversion.rs`) or drop it from A7's expected observation.

### S3. The F-X308 overlap analysis misses an incoming version literal and the archive headroom

`F-X321-design.md:148`, `:164`

F-X308's uncommitted HLD 15 diff adds "Keeping the original TTF files beside the encoded assets raises the verified `oxml-layout` 0.15.0 crate archive from 4,936,099 to 9,718,737 bytes, which leaves 767,023 bytes under the 10,485,760-byte crates.io limit." After F-X308 integrates, the re-pin grep (`:150`) will find this new `0.15.0` hit. Classify it in advance. It is a measurement at 0.15.0, so either it stays as historical or it is re-measured at 0.16.0 with the K13 record. Also note the oxml-layout archive at about 9.7 MB for A9's "each below 10 MiB" and the K13 row.

### S4. The Q-F321-2 fallback leaves the full README gate red with no named owner

`F-X321-design.md:161`, `:204`, `:240`, `:254`

If the offline record cannot resolve, F-X321 lands with archive rows whose version column differs from the manifests, and `scripts/readme_doctests.py:751-757` rejects them. `--scoped` skips step 9 (`.claude/commands/verify.md:179-180`), so F-X321's own gate passes while `--full` is red. That fits the answer, but A6, the risk-rider row and the checklist must say so explicitly. They should name the final gate under Q-S961-INT-36 as the owner of the record and transcription, and say that D2's procedure applies there.

### S5. The release-notes leg of `test_s96_release_targets_match_exact_prepared_families` stops discriminating

`F-X321-design.md:87`, `:97`

Rendering the published tags `v0.17.0` and `rpptx-v0.15.0` keeps a valid assertion, but it no longer depends on any F-X321 carrier. It duplicates `test_s96_release_notes_keep_exact_family_contribution_inventory` (`scripts/test_sprint_workflow.py:1259` onward), which already renders `v0.17.0` and `rpptx-v0.15.0`. The rationale at `:97` is sound, and `/release` checks the new notes at `.github/workflows/wheels.yml:938`. Say explicitly that this leg is now a published-history control and not a prepared-family check, so a later reader does not mistake it for coverage of `v0.18.0` notes.

## Nitpicks

- **N1.** `F-X321-design.md:101-107`. The step "Verify published shared dependencies for stable release" (`.github/workflows/wheels.yml:914-934`) already guards stable publication by running `cargo info` for every shared pin the stable crates require, before "Publish stable allowlist". That is the release-time enforcement of the order. Cite it beside A10.
- **N2.** `F-X321-design.md:68`, `:77`. `.github/workflows/ci.yml:318-319` asserts that `rdocx --version` equals the installed wheel's distribution version. Both are derived. Add it to K9 or K18 as a derived consumer.
- **N3.** `F-X321-design.md:79`, `:150`. The exclusions name neither the historical hits in `docs/sprints/{AS_BUILT,SPRINT_TRACKER,SPRINT_PLAN,BACKLOG,CURRENT_SPRINT}.md`, `.claude/plans/` and `.claude/reviews/` (about 100 lines) nor the wasm-pack tool pins at `crates/rpptx-wasm/src/lib.rs:269-270` and `:338`. The re-pin step says to reconcile every hit, so name these classes.
- **N4.** `F-X321-design.md:133`, `:178`. `f321-base-family-preflight.log` refuses `v0.18.0` on HEAD but does not run `rpptx-v0.16.0`. Add it, so C3's both-direction claim is observed for both families.
- **N5.** `F-X321-design.md:11`. The pin is 38ba5ee8. HEAD 695c76c1 changes only plans and trackers, and every cited line still holds. Re-pin at the claim Base as `:150` already requires.

## Counts

Defects 3, smells 5, nitpicks 5.
