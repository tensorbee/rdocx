# F-X332, Make the CI gate fail when any required CI job fails

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X325
**Test gate**: regression

Draft revision 5 of 2026-11-13. It answers design contract pass 4 (`F-X332-design-contract-pass-4.md` in this folder, sha256 fa8dd571, 0 defects, 1 smell, 0 nitpicks). Pass 4 closed pass 3's S1 and N1 and the spanning gap revision 4 raised. The INT ruling on S1 is the same blunt form as the pass 3 fix. Revision 4 is kept as `F-X332-design.rev4.md` (sha256 6bbdef67). Only the flow-collection character rule and two scan mutations change. Everything else is unchanged and the pin stays f0ada780.

| Finding (pass 4) | Where answered | How |
|---|---|---|
| S1, a `#` comment inside a single-line flow collection hides its real close | Approach 3, A5, Test matrix T7, Accepted strictness, the pass 3 table row on spanning collections | Inside a single-line `[` or `{` flow collection the scan now also refuses any `#` character anywhere, quoted parts included, under the new label "F-X332 workflow flow comment: line N" (`F332_NODE_PROPERTIES` gains `#`). The stated rule is now exact: a single-line flow collection may hold no quote except at a node start, and none of the characters `&`, `*`, `!`, `?` and `#`. So its first unquoted close is YAML's close, and any other shape fails closed. New mutations `flow-comment-hides-close-mapping` (`env: {A: b, # }` then three lines) and `flow-comment-hides-close-sequence` (`needs: [a, b, # ]` then two lines). The revision 4 scan accepts both (`logs/r5/comment-red.log`), and PyYAML pure and on libyaml load one mapping `{'A': 'b', 'C': 'd', 'E': 'f'}` and one sequence `['a', 'b', 'c']`, each spanning four lines (`logs/r5/comment-loaders.log`). The revision 5 scan refuses both at their opening line (`logs/r5/comment-green.log`). The one-rule-off probe shows both depend on this rule alone and every earlier row is unchanged (`logs/r5/discriminate.log`). ci.yml's eight flow collections hold no `#` (`logs/r5/comment-red.log`) |

Revision 4 answered design contract pass 3 (`F-X332-design-contract-pass-3.md` in this folder, sha256 23e3de53, 0 defects, 1 smell, 1 nitpick) by finding ID. Pass 3 closed pass 2's D1 and N1. The INT ruling on its S1 was to take the reviewer's fix. Revision 3 is kept as `F-X332-design.rev3.md` (sha256 ccc5a6d8).

| Finding (pass 3) | Where answered | How |
|---|---|---|
| S1, the flow-collection check misses four input shapes | Approach 3, A5, Test matrix T7, Accepted strictness, Rejected alternatives | Inside a single-line `[` or `{` flow collection the scan now refuses any `&`, `*`, `!` or `?` character anywhere, quoted parts included, with the anchor, alias, tag or explicit-key label of the first such character. The quote-blanking regex is gone, so apostrophe pairing no longer matters for this check. The five reviewer inputs are named mutations: `flow-adjacent-alias-value` (`{"x":*b}`), `flow-apostrophe-anchor`, `flow-apostrophe-alias-key`, `flow-explicit-key-alias-mapping` and `flow-explicit-key-alias-sequence`. The revision 3 scan accepts all five, and with the needed anchor hidden in an apostrophe flow line, which revision 3 also accepts, PyYAML pure and on libyaml load `{'x': 'q'}`, an anchored `x`, a `continue-on-error: True` key in a mapping and in a sequence (`logs/r4/flow-red.log`, `logs/r4/flow-loaders.log`). The revision 4 scan refuses each at its line (`logs/r4/flow-green.log`). The ci.yml flow collections the scan sees are the eight `[`/`{` collections `branches`, `runs-on`, `needs` and the five matrix entries, with none of those characters and every quote at a node start (`logs/r4/ci-flow-collections.log`) |
| S1, spanning flow collections, raised by this revision | Approach 3, A5, Test matrix T7 | Revision 3 refused a plainly spanning collection (`flow-sequence-spans-lines`) but not one disguised by a literal apostrophe. `X: [it's, ']` pairs `'s, '` as a quote and looks closed, while YAML reads `it's` as plain and `']` as a single-quoted scalar continuing to the next line. Closed by a comment line `      # ']` after the Pandoc gate step, that step disappears in PyYAML pure, PyYAML on libyaml and Ruby Psych (23 of 24 steps), while the revision 3 scan, `assert_pinned_pandoc_ci_gate` and the gate assertion accept it. This is the swallow class of pass 1 D1. `f332_flow_end` now opens a quote only at a YAML node start and refuses any other quote as "F-X332 workflow quoting", so its quote pairing is YAML's. With revision 5's `#` refusal the rule is exact: a single-line flow collection may hold no quote except at a node start, and none of the characters `&`, `*`, `!`, `?` and `#`. So its first unquoted close is YAML's close, and any other shape fails closed. New mutation `flow-apostrophe-hides-spanning-quote`. The one-rule-off probe shows it depends on this rule alone (`logs/r4/discriminate.log`) |
| N1, `tagged-quote-swallows-clippy` rests on the tag rule alone | Approach 3, Test matrix T7 | Recorded. With the tag rule off, the tagged swallow is accepted, because a value starting with `!` never reaches the quote check (`logs/r4/subtest-counts.log`). A later relaxation of the tag rule must restore revision 2's tag stripping before the quote check |

Revision 3 answered design contract pass 2 (`F-X332-design-contract-pass-2.md` in this folder, sha256 c44d4401, 1 defect, 0 smells, 1 nitpick) by finding ID. Pass 2 closed all six pass 1 findings. The INT ruling on its D1 is to fail closed whatever GitHub's loader does. Revision 2 is kept as `F-X332-design.rev2.md` (sha256 8be476e7) and revision 1 as `F-X332-design.rev1.md` (sha256 2ba79700).

| Finding (pass 2) | Where answered | How |
|---|---|---|
| D1, an alias can spell a key a line policy refuses in plain form | Problem D3, Approach 3, A5, Test matrix T7, Accepted strictness, Rejected alternatives, HLD impact | The scan now refuses an `&` anchor, a `*` alias and a `!` tag at every node start it already inspects, a key, a value or a sequence entry, and at every node start inside a single-line flow collection, with labels "F-X332 workflow anchor: line N", "F-X332 workflow alias: line N" and "F-X332 workflow tag: line N". ci.yml has none of them. RED on the revision 2 prototype: `NOTE: &k continue-on-error` in the `test` job's checkout step env plus `*k : true` as a `test` job key passes the scan, the gate assertion, `assert_poppler_consumers_contract` and the whole suite (256 tests, OK, 2 skipped), while the plain `continue-on-error: true` fails the suite in `test_every_poppler_consumer_uses_the_pinned_installer` (`logs/r3/alias-red.log`, `logs/r3/r2-suite-alias.log`, `logs/r3/r2-suite-plain.log`). PyYAML pure, PyYAML on libyaml and Ruby Psych all load `continue-on-error: true` on `test` (`logs/r3/alias-loaders.log`), so a failing `test` job would conclude `success` and pass the gate. GREEN: the revision 3 scan refuses it, and the gate assertion with it (`logs/r3/alias-green.log`). New scan mutations `alias-key-job-continue-on-error`, `anchor-only`, `alias-without-anchor`, `tag-key-step-if` and `flow-sequence-anchor`. Each discriminates its own rule (`logs/r3/discriminate.log`). `tagged-quote-swallows-clippy` now meets the tag label first |
| N1, `explicit-key-spells-step-if` targets an unpoliced step | Approach 3 | Kept as a scan mutation of the rule. The rationale now rests on the swallow cases and on the D1 alias case, which do evade a policy. A plain `if: false` on that step also passes the suite, as the reviewer observed |

Revision 2 answered design contract pass 1 (`F-X332-design-contract-pass-1.md`, 2 defects, 0 smells, 3 nitpicks) by finding ID, and the INT adopted the reviewer's rulings on Q-F332-1 to Q-F332-5. That pass confirmed the gate restructure and the job list.

| Finding (pass 1) | Where answered | How |
|---|---|---|
| D1, the scan ignores the explicit-key indicator `?` | Approach 3, A5, Test matrix T7, Accepted strictness, HLD impact | The scan now refuses any line that opens an explicit key, after sequence dashes, with label "F-X332 workflow explicit key: line N". Refusal was chosen over stripping `? ` like `- `, because an explicit key can spell any key across two lines. `        ? if` then `        : false` under a step is read as `if: false` by all three loaders, and no line based check reads it as `if`. ci.yml has no explicit key. New scan mutations `explicit-key-swallows-clippy`, `dash-explicit-key-swallows-clippy`, `explicit-key-swallows-pandoc-step` and `explicit-key-spells-step-if`. Revision 1's scan, the gate assertion, the F-X325 assertion and the Pandoc policy accepted all four. PyYAML pure, PyYAML on libyaml and Ruby Psych drop `clippy` for the first two, drop the Pandoc gate step for the third (23 of 24 steps), and load `if: false` for the fourth (`logs/r2/explicit-keys-red.log`, `logs/r2/explicit-keys-loaders.log`). The revision 2 scan refuses all four (`logs/r2/explicit-keys-green.log`). F-X325's table gains `ci-explicit-key-swallows-clippy` |
| D2, pinned before F-X328 | Pins, Approach 5, Dependency readiness, A4, A6, every line cite | Re-pinned to f0ada780, where F-X328 is integrated at 7f8db145. Approach 5 now targets `assert_f325_pinned_job`, the shared tail of F-X325's `assert_reduced_presentation_profiles_are_linted` and F-X328's `assert_default_template_presentation_suite_runs`, with `f325_job_steps` unchanged. F-X328's `ci-shallow-comment-between-steps` moves to its controls. Counts: F-X325 48 mutations and 5 controls (was 47 and 4), F-X328 38 and 3 (was 39 and 2), suite 256 (was 253). The `yaml_block` call comparison on f0ada780 shows 2 changed outputs, both on mutated sources (`logs/r2/yaml-block-calls.log`). The full prototype suite passes on f0ada780 (`logs/r2/policy-proto-suite.log`) |
| N1, hosted CI wording and inputs | Hosted CI, Q-F332-6 | Stated as an INT reading of Q-S961-INT-36, one push plus one normal manual dispatch with `owner_compatibility=false`, to be confirmed with the user before the final gate. Precedent S96 run 42551910212. Every required dispatch input listed with its consumer |
| N2, name check and ruleset limits | Known limits | Recorded as pre-existing limits outside this story |
| N3, scan strictness | Accepted strictness | Listed, each fail-closed |
| Q-F332-1 to Q-F332-5 | Open questions | Answered with the reviewer's rulings, adopted by the INT |

Pins. The plan stays pinned to f0ada780 ("F-X328, complete approved local provider checkpoint"). Canonical `sprint/s96.1` is now 159ecec5, and `git diff --name-only f0ada780 159ecec5` lists only `.claude/plans/F-X330-design.md`, `docs/hld/14-development-backlog.md` and the three sprint tracker files, so ci.yml, the test file and the F-X332 backlog text are unchanged and the pin holds by content. Every revision 3 run used a `git archive f0ada780` export at `/private/tmp/s961-f332-r3-base`, the revision 2 prototype rebuilt from `logs/r2/proto-gate.diff` at `/private/tmp/s961-f332-r3-r2proto` (ci.yml 03c6daa5 and test file 2372bfbb, byte-identical to revision 2), the revision 3 prototype at `/private/tmp/s961-f332-r3-proto`, and two whole-suite scratch copies, all removed with `rm -r` after the runs. Revision 3 prototype values are in `logs/r3/proto-files.sha256`: ci.yml 03c6daa5, unchanged from revision 2, test file cbfef115, and `logs/r3/proto-gate.diff` f8ff7ea7. `logs/r3/r2-to-r3.diffdiff` is the difference between the two prototype diffs. Every revision 2 run used a `git archive f0ada780` export at `/private/tmp/s961-f332-r2-base` and a prototype copy at `/private/tmp/s961-f332-r2-proto`, each with a throwaway `git init` index because the policy suite reads `git ls-files`, plus scratch copies `/private/tmp/s961-f332-r2-red` and `/private/tmp/s961-f332-r2-mutscratch`. All were removed with `rm -r` after the runs. Predecessor sha256 values are in `logs/r2/predecessor-files.sha256` (ci.yml 7a0c9124, test file 49c1bb20, HLD 12 e170b300, HLD 15 18e8dc32). Prototype values are in `logs/r2/proto-files.sha256` (ci.yml 03c6daa5, test file 2372bfbb, `logs/r2/proto-gate.diff` 47a06b31). The revision 1 diff applied to f0ada780 with only two hunks rejected, the scan call (its target helper moved) and the new block (its anchor moved). Both were placed by content. Policy Python is CPython 3.12.13 (`~/.local/share/uv/python/cpython-3.12.13-macos-aarch64-none`).

Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f332-design-1`, called `DESIGN` below. The prototype is evidence only and changes no tracked file. Revision 2 logs are under `DESIGN/logs/r2/`: `policy-base.log`, `policy-proto-suite.log`, `red-gate.log`, `red-policy.log`, `differential.log`, `yaml-block-calls.log`, `mutations.log`, `subtest-counts.log`, `explicit-keys-red.log`, `explicit-keys-green.log`, `explicit-keys-loaders.log`, the four mutated workflows in `explicit-keys/`, and `proto-gate.diff`. New probes `f332r2_explicit_keys.py` and `f332r2_loaders.py`. Revision 5 ran on a fresh `git archive f0ada780` export at `/private/tmp/s961-f332-r5-base` (canonical still 159ecec5, with no change to ci.yml, the scripts or HLD 12 and 15), the revision 4 prototype rebuilt from `logs/r4/proto-gate.diff` at `/private/tmp/s961-f332-r5-r4proto` (test file 52350cbf, byte-identical), and the revision 5 prototype at `/private/tmp/s961-f332-r5-proto`, all removed with `rm -r`. Revision 5 prototype values are in `logs/r5/proto-files.sha256`: ci.yml 03c6daa5, still unchanged, test file 7a01b8a9, and `logs/r5/proto-gate.diff` e892c9ee. Revision 5 logs are under `DESIGN/logs/r5/`: `comment-red.log` (with the tracked flow-collection listing), `comment-green.log`, `comment-loaders.log`, `discriminate.log`, `subtest-counts.log`, `policy-proto-suite.log`, the two mutated workflows in `comment/`, `proto-gate.diff` and `proto-files.sha256`. New probes `f332r5_comment.py` and `f332r5_discriminate.py`. Revision 4 ran on a fresh `git archive f0ada780` export at `/private/tmp/s961-f332-r4-base` (canonical is still 159ecec5, unchanged for these files), the revision 3 prototype rebuilt from `logs/r3/proto-gate.diff` at `/private/tmp/s961-f332-r4-r3proto` (test file cbfef115, byte-identical), and the revision 4 prototype at `/private/tmp/s961-f332-r4-proto`, all removed with `rm -r`. Revision 4 prototype values are in `logs/r4/proto-files.sha256`: ci.yml 03c6daa5, still unchanged, test file 52350cbf, and `logs/r4/proto-gate.diff` 60ba9265. Revision 4 logs are under `DESIGN/logs/r4/`: `ci-flow-collections.log`, `flow-red.log`, `flow-green.log`, `flow-loaders.log`, `discriminate.log`, `subtest-counts.log`, `policy-proto-suite.log`, the mutated workflows in `flow/`, `proto-gate.diff` and `proto-files.sha256`. New probes `f332r4_flow.py`, `f332r4_loaders.py` and `f332r4_discriminate.py`. Revision 3 logs are under `DESIGN/logs/r3/`: `alias-red.log`, `alias-green.log`, `alias-loaders.log`, `discriminate.log`, `r2-suite-alias.log`, `r2-suite-plain.log`, `policy-proto-suite.log`, `subtest-counts.log`, `yaml-block-calls.log`, the six mutated workflows in `alias/`, `proto-gate.diff` and `proto-files.sha256`. New probes `f332r3_alias.py`, `f332r3_loaders.py` and `f332r3_discriminate.py`. Because the prototype ci.yml did not change, the revision 2 differential, mode matrix and gate mutation evidence still apply to revision 3. The revision 1 probes were rerun unchanged against the f0ada780 exports. Revision 1 logs directly under `DESIGN/logs/` stay as revision 1 evidence at e57d313a, and `f332-loaders.log` and `f332-swallowed-ci.yml` still apply because the gate, word-fidelity and clippy text they use is unchanged apart from F-X328's third clippy lint.

## Problem

Three defects, each with RED on the predecessor at f0ada780.

**D1, the gate ignores six required jobs outside owner mode.** The `ci-gate` job (`.github/workflows/ci.yml:1562-1736`) needs every other job (`:1565-1587`) and binds their results in the `Validate filtered jobs` step env (`:1593-1630`), including `NO_DEFAULT_FEATURES_RESULT` to `PACKAGE_OXML_LAYOUT_RESULT` (`:1605-1610`). The script (`:1631-1705`) reads those six results only inside `if [ "$OWNER_MODE" = "true" ]` (`:1655-1670`), where it requires `skipped`, then `exit 0`. Outside owner mode no line reads them. Repository ruleset `21823007` requires only the `CI gate` context (read-only `gh api`, one rule, `required_status_checks` with `[{"context":"CI gate"}]`, bypass RepositoryRole 5 `always`). So a pull request whose clippy, fmt, doc, no-default-features, release-regressions or package-oxml-layout job fails, is cancelled or is skipped still shows a passing required check. Observed: with every other input valid, the predecessor script accepted 96 of 96 wrong values (`failure`, `cancelled`, `skipped`, empty) for those six results across pull request, push, schedule and normal dispatch modes (`logs/r2/red-gate.log`). Since F-X328, the `no-default-features` job also runs the reduced `rpptx` suite, which is advisory in CI for the same reason.

**D2, the shared `yaml_block` helper stops at a shallow comment line.** `yaml_block` (`scripts/test_sprint_workflow.py:1559-1571`) ends a block at the first non-blank line indented no deeper than the header, a comment line included. YAML gives a comment line no structure, so the content after it still belongs to the block. Every policy built on `yaml_block` (54 tests during a suite run) misses content that follows such a line. Observed: one `  # note` line truncates 23 of 23 job blocks of ci.yml (revision 1, `logs/f332-red-yaml-block.log`), and four policies accept a real change hidden after a comment line, the Pandoc gate and the large-document gate with `continue-on-error`, the `test` job env with debug assertions off, and the new gate assertion with `continue-on-error` on the gate job (`logs/r2/red-policy.log`, section 3b).

**D3, the accepted F-X325 residual, YAML structure a line based check misreads.** A double-quoted scalar opened in one job and closed in a comment line after the clippy steps turns the whole clippy job into string content for a lenient loader, while every line based check still sees the job. Observed on the predecessor: `test_reduced_presentation_profiles_are_linted`, `test_ci_gate_rejects_failed_selected_jobs_and_accepts_unselected_skips`, `test_owner_dispatch_aggregate_requires_only_its_actual_success` and `test_docs_only_changes_skip_expensive_jobs_and_still_report_the_ci_gate` all pass on it (`logs/r2/red-policy.log`, section 4). PyYAML 6.0.3 pure `SafeLoader`, PyYAML `CSafeLoader` on libyaml and Ruby 2.6.10 Psych on libyaml 0.2.1 all load it with 22 jobs and no `clippy` (`logs/f332-loaders.log`). The same holds for a double-quoted explicit key, and an unquoted explicit key can spell a step key such as `if` across two lines (`logs/r2/explicit-keys-loaders.log`). A swallow inside a job's steps, such as the Pandoc gate step, leaves the workflow valid, so the fail-closed `needs` reference does not cover it. An alias used as a key spells a key whose text appears on no line: `NOTE: &k continue-on-error` in a step env and `*k : true` as a `test` job key load as `continue-on-error: true` in all three loaders, and pass `assert_poppler_consumers_contract`, which refuses the plain key in that job (`logs/r3/alias-red.log`, `logs/r3/alias-loaders.log`). A tag such as `!!str if: false` loads as `if: false`. GitHub's own loader was not tested for any of these.

## Spec reference

- `docs/hld/12-testing-strategy.md`, "What CI runs", the `ci-gate` row (line 4534) and the paragraph from "`ci-gate` has `if: always()`" (lines 4560-4572).
- `docs/hld/15-build-and-toolchain.md`, "CI job matrix", the paragraph from "The `ci-gate` job always runs" (lines 950-956), and the ruleset paragraph (lines 1017-1024).
- `docs/hld/14-development-backlog.md`, F-X332 (lines 9570-9578).
- `.claude/plans/F-X325-design.md`, "INT clarification, structural CI policy assertion" and "INT clarification 2, pinned workflow structure", and the checklist note that moves "Full YAML structure checks and the shared `yaml_block` early stop" to F-X332.

## Approach

CI and policy only. Two tracked files change, `.github/workflows/ci.yml` and `scripts/test_sprint_workflow.py`, plus the two HLD files. No product source, no new file, no dependency. The full prototype diff is `logs/r2/proto-gate.diff`.

### The job list decision

Unchanged from revision 1 and confirmed by the pass. Every one of the 22 jobs the gate needs stays needed. The gate decides per mode whether each job must be `success` or must be `skipped`, and each choice mirrors the job's own `if:`.

| Jobs | Pull request | Push to `main` | Schedule | Normal dispatch | Owner dispatch | Why |
|---|---|---|---|---|---|---|
| `changes` | success | success | skipped | success | skipped | The detector's `if:` (`ci.yml:56`) excludes schedule and owner mode |
| `test`, `msrv`, `wasm`, `python-bindings`, `presentation-fidelity`, `word-fidelity`, `hash-harness`, `prose` | detector output | detector output | skipped | detector output | skipped | Path-filtered product and prose jobs. Word fidelity is one of them, not owner-only |
| `supply-chain` | detector output | detector output | success | detector output | skipped | Its `if:` adds `always()` and the weekly schedule (`ci.yml:1042-1045`) |
| `no-default-features`, `release-regressions`, `clippy`, `fmt`, `doc`, `package-oxml-layout` | success | success | success | success | skipped | Unfiltered. Their `if:` excludes only owner mode (`ci.yml:566`, `:715`, `:837`, `:854`, `:865`, `:881`). They are the lint, format, doc, reduced-feature, release-contract and package checks `/verify` runs locally, and the D1 defect |
| `owner-compatibility` | skipped | skipped | skipped | skipped | success | The only owner-only job, on the admitted self-hosted runner with actor and SHA pins (`ci.yml:1060-1069`) |
| `f283-linux-release-benchmarks` | skipped | skipped | skipped | success when requested | skipped, a request is refused | Opt-in benchmark (`ci.yml:1419-1423`) |
| `semver-linux`, `semver-macos`, `semver-windows`, `semver-sign` | skipped | success | skipped | success | skipped | Native SemVer jobs need this repository and a push or a normal dispatch (`ci.yml:1089`, `:1174`, `:1261`, `:1345`). On a fork they are skipped. `semver-sign` is a three-cell matrix whose aggregate result the gate reads |

No Word or native job is owner-only. Hosted runs 42551910212 (normal dispatch), 42562824559 (main push) and 42638184635 (schedule) show this pattern with all six unfiltered jobs `success`.

### 1. The gate script, `.github/workflows/ci.yml`

Unchanged from revision 1. Only the `Validate filtered jobs` script changes. `check_result` and the F283 owner refusal stay. The mode branches only choose selections, and every needed result is read exactly once, in one `check_result` line after the branches:

```bash
if [ "$OWNER_MODE" = "true" ]; then
  changes_selected=false
  unfiltered_selected=false
  test_selected=false
  ...                       # every filtered selection false
elif [ "$EVENT_NAME" = "schedule" ]; then
  changes_selected=false
  unfiltered_selected=true
  ...                       # every filtered selection false except supply_chain_selected=true
else
  changes_selected=true
  unfiltered_selected=true
  test_selected="$TEST_SELECTED"
  ...                       # every filtered selection from the detector output
fi

check_result "$OWNER_MODE" "$OWNER_RESULT" owner-compatibility
check_result "$F283_REQUESTED" "$F283_RESULT" f283-linux-release-benchmarks
check_result "$SEMVER_REQUIRED" "$SEMVER_LINUX" semver-linux
check_result "$SEMVER_REQUIRED" "$SEMVER_MACOS" semver-macos
check_result "$SEMVER_REQUIRED" "$SEMVER_WINDOWS" semver-windows
check_result "$SEMVER_REQUIRED" "$SEMVER_SIGN" semver-sign
check_result "$changes_selected" "$CHANGES_RESULT" changes
check_result "$unfiltered_selected" "$NO_DEFAULT_FEATURES_RESULT" no-default-features
check_result "$unfiltered_selected" "$RELEASE_REGRESSIONS_RESULT" release-regressions
check_result "$unfiltered_selected" "$CLIPPY_RESULT" clippy
check_result "$unfiltered_selected" "$FMT_RESULT" fmt
check_result "$unfiltered_selected" "$DOC_RESULT" doc
check_result "$unfiltered_selected" "$PACKAGE_OXML_LAYOUT_RESULT" package-oxml-layout
check_result "$test_selected" "$TEST_RESULT" test
...                         # the eight other filtered jobs, in the predecessor order
```

The env block, the job keys, `needs` and the other three steps are unchanged. `shell: bash` makes GitHub run `bash --noprofile --norc -eo pipefail {0}`, so the first failing `check_result` ends the step with its message. `changes` is checked before the filtered jobs, so a failed detector is reported as `changes`. A skipped required job fails because `check_result` accepts only `true:success` and `false:skipped`, and a mode skips a job by design only where that job's own `if:` skips it.

Behavioural difference from the predecessor at f0ada780, over 3791 cases (7 mode baselines, every single deviation of every input, 3000 seeded random multi-input deviations, `logs/r2/differential.log`), identical to revision 1: the prototype never accepts what the predecessor refused. It newly refuses exactly two classes. A non-success unfiltered result outside owner mode (120 single deviations, 90 random), which is the fix. An empty `OWNER_MODE` or `SEMVER_REQUIRED` flag (8 single, 13 random), which the predecessor read as `false`. Both flags are GitHub boolean expressions that render `true` or `false`, so the second class cannot occur and fails closed. Owner mode and the owner plus F283 refusal agree exactly.

### 2. `yaml_block`, a comment line never ends a block

Unchanged from revision 1:

```python
    def yaml_block(self, source: str, header: str) -> str:
        """Return the header line and every line YAML nests under it. ..."""
        lines = source.splitlines()
        matches = [index for index, line in enumerate(lines) if line == header]
        self.assertEqual(len(matches), 1, header)
        start = matches[0]
        indentation = len(header) - len(header.lstrip())
        end = len(lines)
        trailing = None
        for index in range(start + 1, len(lines)):
            line = lines[index]
            stripped = line.strip()
            shallow = stripped and len(line) - len(line.lstrip()) <= indentation
            if shallow and not stripped.startswith("#"):
                end = index
                break
            if shallow and trailing is None:
                trailing = index
            elif stripped and not shallow and not stripped.startswith("#"):
                trailing = None
        if trailing is not None:
            end = trailing
        return "\n".join(lines[start:end]) + "\n"
```

The block ends at the first non-blank, non-comment line no deeper than the header. A run of shallow comment lines directly before that end belongs to what follows, so it is left out. The result equals the predecessor's for every block that has no shallow comment followed by deeper content. A shallow `#` line can never be block scalar content, because block scalar content is indented deeper than its key.

Compatibility on f0ada780, observed by `f332_yaml_block_calls.py`, which runs the whole predecessor suite returning the old output and computing the new one beside it: 253 tests, 5279 calls from 54 tests, 160 on the tracked ci.yml and 58 on wheels.yml with 0 differences, and 5061 on mutated or synthetic sources with exactly 2 differences (`logs/r2/yaml-block-calls.log`). Both are a comment line between two steps, which YAML ignores: F-X325's `ci-shallow-comment-between-steps` on the clippy block (14 to 18 lines) and F-X328's mutation of the same name on the `no-default-features` block (14 to 23 lines). Both become accepted controls (section 5).

### 3. The workflow lexical scan

```python
    def f332_flow_end(self, text: str, start: int) -> int | None: ...
    def assert_workflow_scalars_close_on_their_line(self, source: str) -> None: ...
```

`assert_workflow_scalars_close_on_their_line(ci)` first requires the whole file to be printable ASCII with LF line ends (label "F-X332 workflow ascii"), which ci.yml is. It then walks the lines. Block scalar content after a `|` or `>` indicator on a key is skipped by key column, because a quote there is literal. Comment lines are skipped. After removing sequence dashes:

- A line that opens an explicit key, text `?` or text starting with `? `, is refused (label "F-X332 workflow explicit key: line N").
- A node that starts with an `&` anchor, a `*` alias or a `!` tag is refused, at the start of a key or sequence entry and at the start of a value (labels "F-X332 workflow anchor: line N", "F-X332 workflow alias: line N", "F-X332 workflow tag: line N").
- Inside a single-line `[` or `{` flow collection, any `&`, `*`, `!`, `?` or `#` character anywhere is refused, quoted parts included, with the label of the first such character, `?` taking "F-X332 workflow explicit key: line N" and `#` taking "F-X332 workflow flow comment: line N". In YAML a `#` after a space starts a comment inside a flow collection too, and the comment swallows any bracket after it, so a collection with one could look closed while spanning lines. Quoted scalars outside a collection are not checked this way, because ci.yml's cron string `"0 6 * * 1"` holds `*`. Both rules are the helper `assert_f332_no_node_property(self, node: str, flow: bool, number: int) -> None`, with the class constant `F332_NODE_PROPERTIES` mapping `&`, `*`, `!`, `?` and `#` to the five names. It replaces revision 2's stripping of tags and anchors and revision 3's quote-blanking pattern.
- A quote, `[` or `{` that opens a key or a value must close on the same line (label "F-X332 workflow quoting: line N"). `f332_flow_end(self, text: str, start: int) -> int | None` finds the end. It opens a quote only at a YAML node start: the opening position, after a bracket or a comma, or after a `:` that a space follows or a quoted or bracketed key precedes. Any other quote is a literal character of a plain scalar in YAML, so it is refused as quoting. That keeps the quote pairing exactly YAML's. Together with the character rule above, which refuses `#` so no comment can hide the close, the rule is exact: a single-line flow collection may hold no quote except at a node start, and none of the characters `&`, `*`, `!`, `?` and `#`. So its first unquoted close is YAML's close, and any other shape fails closed. Double quotes honour `\` escapes and single quotes honour `''`.
- Plain scalars are ignored, since a quote inside one is literal and a plain scalar cannot carry a `: ` key line.

Why refuse rather than strip. Every policy in this suite reads the workflow line by line, so the scan's rule is that ci.yml uses no YAML construct that lets a loader see structure the lines do not show. Two kinds of evidence support it, and both evade a real policy:

- The swallow cases. A quoted scalar or a quoted explicit key spanning lines hides whole jobs or steps from the loader while every policy still sees them, as in `explicit-key-swallows-pandoc-step`, which `assert_pinned_pandoc_ci_gate` accepts while three loaders drop the Pandoc gate step.
- The alias case. `*k : true` with `&k` naming `continue-on-error` gives the `test` job `continue-on-error: true` in three loaders while `assert_poppler_consumers_contract`, which refuses that key in plain form, accepts it. Its text appears on no line, so no line based policy can match it.

So the scan refuses explicit keys, anchors, aliases and tags outright, as constructs, rather than stripping their indicators and checking what follows. ci.yml has 0 of each, and GitHub workflows do not need them. Tags are refused in the same place because they serve no purpose here and would otherwise be the one node property left. A tagged key keeps its text on the line, so it does not evade a substring policy, but refusing it makes the rule "no node properties at all". The tag rule is now the only thing that refuses `tagged-quote-swallows-clippy`. A value starting with `!` never reaches the quote check, so with the tag rule off that swallow is accepted. A later relaxation of the tag rule must restore revision 2's tag stripping before the quote check. `explicit-key-spells-step-if` stays as a scan mutation of the explicit-key rule. It sits on a step no policy checks, where a plain `if: false` also passes the suite, so it shows only that the rule holds, not that a policy is evaded. The INT ruling is to fail closed whatever GitHub's own loader does with these constructs.

On the tracked ci.yml at f0ada780 the scan passes, F-X328's new quoted values included. On the swallowed workflows it refuses the opening line. No YAML loader is added. PyYAML is absent from the policy Python and was used only in design probes. The scan runs for ci.yml only (Q-F332-2).

### 4. The structural gate assertion and the mode matrix

Unchanged from revision 1 apart from the explicit-key, anchor, alias and tag refusals reaching it through the scan. Class constants in `SprintWorkflowTests`, beside F-X325's and F-X328's: `F332_UNFILTERED` (the six result prefixes), `F332_GATE_ENVIRONMENT` (the 35 env lines, moved verbatim out of `test_ci_gate_rejects_failed_selected_jobs_and_accepts_unselected_skips`, which now compares against the constant), `F332_GATE_JOB_LINES`, `F332_GATE_NEEDS` (the 22 needs in their current order), `F332_GATE_STEPS` (the four step names), `F332_GATE_CHECKS` (22 triples of selector, result variable and job) and `F332_GATE_SCRIPT_HEAD` (the script lines before the checks). A new job, or any change to the gate script, needs a deliberate edit of these `F332_GATE_*` constants (Q-F332-3).

`assert_ci_gate_requires_every_job(self, ci: str) -> None`, in the F-X325 style, checks with these labels:

| Label | Check |
|---|---|
| F-X332 gate coverage | The job names under `jobs:` (parsed with `f325_workflow_entries`) are exactly the 22 checked jobs plus `ci-gate`. `F332_GATE_NEEDS` holds the same jobs. Each checked result variable is bound in `F332_GATE_ENVIRONMENT` to `needs['<job>'].result` or `needs.<job>.result` exactly once |
| F-X332 gate job lines | The gate's direct keys are exactly `name: CI gate`, `if: always()`, `needs:`, `runs-on: ubuntu-latest`, `permissions:`, `steps:`, in that order, and permissions are exactly `contents: read` and `actions: read` |
| F-X332 gate needs | The `needs` entries equal `F332_GATE_NEEDS` exactly, so a dropped or duplicated job is refused |
| F-X332 gate name | ci.yml has exactly one `name: CI gate` line, quoted or not. The test also requires no other workflow file to contain the text `CI gate` (see Known limits) |
| F-X332 gate steps | The step names are exactly `F332_GATE_STEPS` in order, and no gate line holds `continue-on-error` |
| F-X332 gate validate keys | The Validate step's direct keys are exactly `shell: bash`, `env:`, `run: |` |
| F-X332 gate environment | The Validate env lines equal `F332_GATE_ENVIRONMENT` |
| F-X332 gate script | The non-blank script lines equal `F332_GATE_SCRIPT_HEAD` followed by one `check_result "<selector>" "$<VARIABLE>" <job>` line per `F332_GATE_CHECKS` entry, compared raw, so an added comment or `|| true` is refused |
| F-X332 workflow ascii, quoting, explicit key, anchor, alias, tag | `assert_workflow_scalars_close_on_their_line(ci)`, called last |

`assert_ci_gate_modes(self, script: str) -> None` is the independent semantic layer. It runs the script with `bash --noprofile --norc -eo pipefail -c`, the shell GitHub uses, from five mode environments built on `ci_gate_environment` (pull request with test, wasm and prose selected, push with the native jobs required, normal dispatch with the native jobs required and F283 requested, schedule, owner). Each baseline must pass, and each of the 22 results set to any of the other values of `success`, `skipped`, `failure`, `cancelled` and empty must fail (label "F-X332 gate modes: <mode> accepted <job>=<value>"). That is 445 script runs, about 4 seconds.

`ci_gate_environment` gains the six unfiltered results as `success`, so every existing caller describes a valid non-owner run. The existing owner-mode tests already set them to `skipped`.

New tests, after F-X328's test and before `test_every_test_publish_yml_names_resolves_to_a_real_test` (`:10312` at f0ada780):

- `test_ci_gate_requires_every_covered_job_in_every_mode`: both layers on the tracked ci.yml, the no-other-workflow check, 2 accepted controls (`shallow-comment-between-steps`, `column-zero-comment-in-needs`) and 25 named mutations, each required to raise with its label. The 10 mutations that change behaviour must also fail the mode matrix on their own, so the exact pin is not the only defence.
- `test_ci_workflow_scalars_close_on_their_line`: the scan on the tracked ci.yml, 4 accepted controls and 26 named mutations, 9 from revision 1, the 4 explicit-key mutations of revision 2, the 5 anchor, alias and tag mutations of revision 3, the 6 flow-collection mutations of revision 4 and the 2 flow-comment mutations of revision 5.
- `test_policies_see_past_shallow_comment_lines`: two synthetic `yaml_block` cases (a column zero comment and a shallow comment followed by deeper content are read past, a trailing shallow comment before the next sibling is left out) and 4 named mutations against existing policies and the gate assertion.

### 5. Edits to the F-X325 and F-X328 assertions

INT clarification 2 says F-X328 and F-X332 extend the F-X325 assertion, and the INT moved the residual here. At f0ada780 both stories' helpers end in the shared `assert_f325_pinned_job(ci, name, job_lines, steps, label)` (`:9613-9666`), which reads the raw job, pins its lines and its steps through `f325_job_steps` (`:9498`), and compares the raw job with `yaml_block` under "<label> block". F-X332 edits:

- `assert_f325_pinned_job` calls `assert_workflow_scalars_close_on_their_line(ci)` as its last line. Both `assert_reduced_presentation_profiles_are_linted` (`:9558`) and `assert_default_template_presentation_suite_runs` (`:9973`) reach it after all their own checks, so every F-X325 and F-X328 mutation still meets its own label first, the non-ASCII ones included. `f325_job_steps` and `assert_f325_workflow_shape` are not changed.
- `test_reduced_presentation_profiles_are_linted` (`:9668`):
  - `ci-shallow-comment-between-steps` (`:9942`) moves from the mutations to the controls, and the now unused local `block` is removed.
  - New mutation `ci-quote-swallows-clippy`, `      - run: "echo` before `  clippy:` and `  # "` after the last clippy step, refused with "F-X332 workflow quoting". This closes the accepted F-X325 residual inside F-X325's own test.
  - New mutation `ci-explicit-key-swallows-clippy`, the same with `      - ? "echo`, refused with "F-X332 workflow explicit key".
  - Counts move from 47 mutations and 4 controls to 48 and 5.
- `test_default_template_presentation_suite_runs` (`:9999`):
  - F-X328's `ci-shallow-comment-between-steps` (`:10233`, a comment before the fetch step) moves to its controls, and its unused local `block` is removed.
  - Counts move from 39 mutations and 2 controls to 38 and 3.
- The "<label> block" comparison in `assert_f325_pinned_job` stays. Under the fixed helper it agrees with the raw extraction, and it still guards a regression of the helper on both pinned jobs.

All counts are observed in `logs/r2/subtest-counts.log`, predecessor and prototype, and are unchanged in revision 3 (`logs/r3/subtest-counts.log`) revision 4 (`logs/r4/subtest-counts.log`) and revision 5 (`logs/r5/subtest-counts.log`).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A required job's failure, cancellation or unexpected skip fails `CI gate` in every mode | `ci-gate` job, `Validate filtered jobs` step, the `CI gate` check run | Ruleset `21823007` (required context `CI gate`), `/release` strict SemVer preflight ("actual final-source CI gate and run success", `.claude/commands/release.md:152-157`), and the evidence collector in `scripts/sprint_workflow.py:2951-2996`, which selects the job named `CI gate`. The name is unchanged, so each consumer now implies the six unfiltered jobs passed | Predecessor and prototype script over 3791 cases, the mode matrix, the hosted run |
| The owner-only compatibility flow keeps passing | Owner dispatch, `owner-compatibility` job | `OWNER_MODE` expression unchanged, six unfiltered jobs required `skipped` there as before | Differential owner baselines, `test_owner_dispatch_aggregate_requires_only_its_actual_success`, `test_f283_success_keeps_normal_native_signer_and_owner_checks` |
| Policies see past comment lines | `yaml_block`, 54 calling tests | One shared helper | Old and new output on all 5279 suite calls at f0ada780 |
| Workflow scalars close on their line, and ci.yml uses no explicit keys, anchors, aliases or tags | ci.yml | The scan, called by the F-X332 test, the gate assertion and `assert_f325_pinned_job` for F-X325 and F-X328 | Tracked file, swallow, explicit-key, anchor, alias and tag mutations, three real loaders at design time |
| The F-X328 reduced suite blocks | `no-default-features` job, its uv, corpus and suite steps from 7f8db145 | The gate's unfiltered requirement | Its result is one of the six checked results |
| Scheduled runs on `main` | `schedule` event | Gate now requires the six unfiltered jobs there too, which already run on schedule | Schedule run 42638184635 shows all six `success` |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `Validate filtered jobs` script | Outside owner mode each of the six unfiltered results must be `success`. In owner mode they must be `skipped`. `failure`, `cancelled`, `skipped` where `success` is due, `success` where `skipped` is due, and empty all fail | `ci.yml:1631-1705` at f0ada780, prototype in `logs/r2/proto-gate.diff` | A1, A2 |
| Selection flags | `OWNER_MODE`, `SEMVER_REQUIRED` and `F283_REQUESTED` must be `true` or `false`. Empty now fails for all three (it already failed for `F283_REQUESTED`) | GitHub renders the env expressions at `ci.yml:1596-1603` as booleans | Differential, 21 cases |
| `yaml_block(source, header) -> str` | Same signature. Unique header still required. Output equal to the predecessor's unless a shallow comment is followed by deeper content | `scripts/test_sprint_workflow.py:1559-1571` | A4 |
| `assert_workflow_scalars_close_on_their_line(source)`, `assert_f332_no_node_property(node, flow, number)` | Printable ASCII and LF. No line opens an explicit key. No node starts with an anchor, alias or tag, and no flow collection holds `&`, `*`, `!`, `?` or `#`. A quote inside a flow collection only at a node start. Every quote, `[` or `{` opening a key or value closes on its line. Block scalar content and comments skipped | New, in the test class | A5 |
| `assert_ci_gate_requires_every_job(ci)`, `assert_ci_gate_modes(script)` | As tabled in Approach 4 | New, in the test class | A3 |
| `assert_f325_pinned_job(...)` | Same signature and checks, then the scan | `scripts/test_sprint_workflow.py:9613-9666` | A5, F-X325 and F-X328 tests |

## Dependency readiness

`**Depends on**: F-X325` (`docs/hld/14-development-backlog.md:9574`). F-X325 is `done` in `docs/sprints/BACKLOG.md:907` through the approved genuine LOCAL provider checkpoint at def3c831, whose plan names F-X332 as a formal consumer, with its source integrated at dcb5a909. That satisfies the edge for claim under `.claude/WORKFLOW.md`. F-X325's CI clippy and wasm jobs and its final riders stay pending at the sprint gate.

F-X328 is integrated at 7f8db145 with its local provider checkpoint at f0ada780 (`docs/sprints/BACKLOG.md:910`, `done`). It is not a formal dependency of F-X332, but this plan is drafted on top of it. It added the uv, corpus and reduced-suite steps to `no-default-features` and a third lint to `clippy`, refactored the shared helper into `f325_job_steps` and `assert_f325_pinned_job`, and added no CI job, so the needs list and `F332_GATE_CHECKS` are unaffected. With F-X332, F-X328's new `no-default-features` steps and its third clippy lint become blocking in CI.

Re-pin at claim by content: the six results still read only in the owner branch, `yaml_block` still the predecessor body, the needs list still the 22 jobs, `assert_f325_pinned_job` still the shared tail, and both `ci-shallow-comment-between-steps` mutations still present.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | The gate script, every mode, each of the six unfiltered results set to `failure`, `cancelled`, `skipped` or empty | Predecessor exit 0 on 96 of 96 (`logs/r2/red-gate.log`). Prototype exit nonzero on all | Ruleset, `/release`, collector | `test_ci_gate_requires_every_covered_job_in_every_mode` through `assert_ci_gate_modes` | Hosted dispatch run, H1 and H2 |
| A2 | Predecessor and prototype scripts over 3791 cases | The prototype accepts nothing the predecessor refused. New refusals are exactly the six unfiltered results outside owner mode and empty mode flags. Owner mode unchanged (`logs/r2/differential.log`) | Owner compatibility flow | `test_owner_dispatch_aggregate_requires_only_its_actual_success`, `test_f283_success_keeps_normal_native_signer_and_owner_checks`, `test_semver_ci_gate_requires_actual_admitted_union_and_preserves_skips`, `test_ci_gate_rejects_failed_selected_jobs_and_accepts_unselected_skips`, unchanged except the env constant | Design probe, rerun at implementation |
| A3 | The new test on the predecessor ci.yml | Fails with "F-X332 gate script", and the mode matrix alone fails with "pull_request accepted no-default-features=skipped" (`logs/r2/red-policy.log`). Passes on the prototype, rejecting 25 of 25 mutations with their labels and accepting 2 controls. 12 of the 25 pass every pre-existing gate test, including `job-not-gated`, `clippy-read-only-in-owner-mode`, `gate-continue-on-error`, `validate-step-if-false` and `quote-swallows-gate` (`logs/r2/mutations.log`). The 10 behavioural mutations also fail the mode matrix on their own | The gate | `test_ci_gate_requires_every_covered_job_in_every_mode` | `/verify --full` step 6 |
| A4 | `yaml_block` | Predecessor helper fails the synthetic case and accepts all 4 hidden-change mutations (`logs/r2/red-policy.log`, sections 3 and 3b). Fixed helper refuses all 4. Over the whole suite at f0ada780, 0 changed outputs on tracked files and 2 on mutated sources, F-X325's and F-X328's `ci-shallow-comment-between-steps`, both moved to controls (`logs/r2/yaml-block-calls.log`) | 54 calling tests | `test_policies_see_past_shallow_comment_lines`, full suite | `/verify --full` step 6 |
| A5 | The quote, explicit-key, anchor, alias and tag residual | Predecessor suite accepts the swallowed ci.yml, and three loaders drop the clippy job (`logs/r2/red-policy.log` section 4, `logs/f332-loaders.log`). Revision 1's scan, the gate, F-X325 and Pandoc assertions accept all four explicit-key inputs, and the three loaders drop `clippy`, drop the Pandoc gate step or load `if: false` (`logs/r2/explicit-keys-red.log`, `logs/r2/explicit-keys-loaders.log`). The revision 2 scan refuses each at its opening line (`logs/r2/explicit-keys-green.log`). The revision 2 scan, the gate assertion, the Poppler policy and the whole revision 2 suite accept the alias key, and three loaders load `continue-on-error: true` from it (`logs/r3/alias-red.log`, `logs/r3/r2-suite-alias.log`, `logs/r3/alias-loaders.log`). The revision 3 scan refuses it and every other anchor, alias and tag mutation at its line (`logs/r3/alias-green.log`), and rejects all 18 revision 3 scan mutations (`logs/r3/subtest-counts.log`). The revision 3 scan accepts the five flow-collection inputs of pass 3 and the apostrophe-disguised spanning quote, PyYAML loads aliases and anchors from them, and three loaders drop the Pandoc gate step for the last (`logs/r4/flow-red.log`, `logs/r4/flow-loaders.log`). The revision 4 scan refuses each at its line (`logs/r4/flow-green.log`), and rejects all 24 revision 4 scan mutations (`logs/r4/subtest-counts.log`). The revision 4 scan accepts the two flow-comment inputs, which PyYAML loads as collections spanning four lines (`logs/r5/comment-red.log`, `logs/r5/comment-loaders.log`). The revision 5 scan refuses both (`logs/r5/comment-green.log`), rejects 26 of 26 scan mutations and accepts 4 controls (`logs/r5/subtest-counts.log`). F-X325's `ci-quote-swallows-clippy` and `ci-explicit-key-swallows-clippy` and the gate's `quote-swallows-gate` are refused with their F-X332 labels | ci.yml, F-X325, F-X328 and gate assertions | `test_ci_workflow_scalars_close_on_their_line`, `test_reduced_presentation_profiles_are_linted`, `test_default_template_presentation_suite_runs` | `/verify --full` step 6 |
| A6 | Whole policy suite | Predecessor at f0ada780 253 tests, OK, 2 skipped (`logs/r2/policy-base.log`). Prototype 256, OK, 2 skipped, on revision 2 (`logs/r2/policy-proto-suite.log`) on revision 3 (`logs/r3/policy-proto-suite.log`) on revision 4 (`logs/r4/policy-proto-suite.log`) and on revision 5 (`logs/r5/policy-proto-suite.log`). The `yaml_block` call comparison on f0ada780 is unchanged in revision 3 (`logs/r3/yaml-block-calls.log`) | Every policy | `python3 -m unittest scripts.test_sprint_workflow` in a git worktree | `/verify --full` step 6, CI `release-regressions` |
| A7 | HLD 12 and HLD 15 | The new sentences in HLD impact present, `python3 scripts/prose_check.py` 0 violations | Spec set | Command run | `/verify --full` |
| A8 | The final hosted run under Q-S961-INT-36 | H1 to H4 under "Hosted CI" | Ruleset, `/release` | None, hosted only | Pending until the final gate |

Semantic predecessor RED: A1, A3, A4 and A5. A2, A6 and A7 are controls. Backlog promises: every covered job required in every mode (job list, A1, A2), structural policy assertion with named mutations (A3), CI and policy only with no product source change (Approach), before the final hosted push (Hosted CI, A8), independent review and its own labelled commit (checklist), harness unchanged (Hash harness). The two INT-routed F-X325 items are A4 and A5.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Five modes by 22 results by 4 wrong values | Every wrong value fails, every baseline passes | D1 itself, a result read only in owner mode (`clippy-read-only-in-owner-mode`, the predecessor's shape), a removed check line |
| T2 | Script accepts too much | Fails | `clippy-or-true`, `clippy-or-colon`, `skipped-as-success` (`true:skipped` added), `any-skip-accepted` (`*:skipped`), `unfiltered-skipped-by-design-outside-owner`, `check-returns-zero`, `errexit-off` (`set +e`), `early-exit` |
| T3 | Coverage drifts | Fails | `needs-drops-clippy`, `needs-duplicates-fmt`, `job-not-gated` (a new job outside `needs`), `env-rebinds-clippy` (bound to fmt's result), `env-owner-mode-constant` |
| T4 | Gate cannot fail or is not the one required | Fails | `gate-if-success` (a skipped required check counts as passing), `gate-continue-on-error`, `gate-strategy-matrix`, `gate-key-after-shallow-comment`, `validate-step-if-false`, `validate-step-continue-on-error`, `validate-shell-sh`, `step-before-validate` (a step that could write `BASH_ENV`), `second-ci-gate-name`, `quote-swallows-gate` |
| T5 | Owner, owner plus F283, schedule, empty flags | Owner flow identical, F283 owner refusal identical, empty flags now fail | A restructure that changes owner or schedule behaviour |
| T6 | Comment lines | Reading past them, trailing ones left out, tracked outputs identical, both comment-between-steps inputs accepted | A helper that still stops early, or one that pulls the next sibling's leading comment into the block |
| T7 | Quoted scalars, flow collections, explicit keys and node properties | Single-line quoting passes, spanning quoting fails, any explicit key, anchor, alias or tag fails | `double-quote-swallows-clippy`, `single-quote-swallows-clippy`, `tagged-quote-swallows-clippy`, `escaped-quote-does-not-close`, `doubled-single-quote-does-not-close`, `quoted-key-swallows-clippy`, `flow-sequence-spans-lines`, `explicit-key-swallows-clippy`, `dash-explicit-key-swallows-clippy`, `explicit-key-swallows-pandoc-step`, `explicit-key-spells-step-if`, `alias-key-job-continue-on-error` (refused by the anchor rule, and by the alias rule alone when the anchor rule is off), `anchor-only`, `alias-without-anchor`, `tag-key-step-if`, `flow-sequence-anchor` (refused only by the flow-interior check), `flow-adjacent-alias-value`, `flow-apostrophe-anchor` and `flow-apostrophe-alias-key` (each refused by the flow property rule and, independently, by the node-start quote rule), `flow-explicit-key-alias-mapping` and `flow-explicit-key-alias-sequence` (refused by the flow check through `?` and, independently, `*`), `flow-apostrophe-hides-spanning-quote` (refused only by the node-start quote rule), `flow-comment-hides-close-mapping` and `flow-comment-hides-close-sequence` (refused only by the flow-comment rule), `line-separator`, `carriage-return`. `tagged-quote-swallows-clippy` is refused by the tag rule alone. Controls: an unbalanced quote inside a block scalar, a quote inside a plain value, `#` inside a quoted value, a quote in a trailing comment |

Omitted axes: GitHub's own YAML loader and a hosted negative run are not available locally (Q-F332-1, answered). Matrix cells of `semver-sign` and `python-bindings` reach the gate as one aggregate result, which is what the script reads.

## Accepted strictness

Each refuses legal YAML and fails closed. ci.yml uses none of them today.

- A block scalar indicator that opens a sequence entry, `- |`. The scan does not recognize it as a block scalar, so its content is scanned as structure, and an unbalanced quote in that content is refused.
- Any explicit key, including `? |` and a legal single-line `? "key"`, and a plain continuation line that starts with `? `.
- Any anchor, alias or tag, including a harmless anchor never aliased and a standard tag such as `!!str`.
- Any `&`, `*`, `!`, `?` or `#` character anywhere inside a flow collection, including inside a quoted string such as `["a*b"]` or `["#1"]` and in a plain scalar such as `[a?b]` or `[a#b]`. A trailing comment after the collection's close, such as `[main] # note`, stays allowed.
- A quote inside a flow collection that is not at a node start, such as the apostrophe in `[it's]`, which YAML reads as a literal character.
- A plain continuation line that starts with `&`, `*` or `!`, which the scan reads as a node start.
- A plain multi-line scalar whose continuation line starts with a quote that does not close on that line.
- A comment or any other text mentioning `CI gate` in another workflow file, refused by the no-other-workflow check.
- An added comment line inside the gate script, refused by the exact script pin.

## Known limits

Pre-existing, outside the stated defect, and not closed by this story:

- The no-other-workflow check is a substring search for `CI gate`. A job name built by an expression, such as `${{ format('CI {0}', 'gate') }}`, in another workflow evades it.
- The ruleset's required status check carries no `integration_id`, so any check run named `CI gate` on the commit can satisfy it.

Both could be tightened in a later story. Changing the ruleset is a repository setting, not a tracked file.

## Rejected alternatives

- Add six `check_result true` lines after the owner block and keep the rest. A smaller diff, but each result is then read in two places under two rules, and the structural rule "read once, after the branches" cannot be stated.
- Drop the owner-mode reads and accept any result there. Weakens the owner flow, which today proves the owner run started nothing else.
- Exclude the six unfiltered jobs from the schedule. A trigger change no one asked for, and the schedule already runs them green.
- A real YAML loader in the policy suite. PyYAML is not in the policy Python 3.12, and adding it is a new dependency.
- Strip `? ` like `- ` in the scan. Closes the quoting gap but leaves explicit keys usable for structure the lines do not show.
- Strip anchors and tags and check what follows, revision 2's form. Accepts an alias key whose text appears on no line, which evades the Poppler policy.
- Quote-aware flow parsing for the property check, revision 3's form, blanking quoted text and matching property characters only at parsed node starts. It missed an adjacent value after a quoted key, a literal apostrophe paired as a quote, and an explicit key inside a collection. Refusing the characters anywhere needs no model of flow syntax, and ci.yml's flow collections hold none of them.
- Refuse only aliases. An anchor has no effect without an alias, but refusing all node properties gives one simple rule, and each kind is a separate named mutation.
- Extend `yaml_block` to also trim deeper trailing comments. Changes current outputs for no defect.
- Pin only the six new lines instead of the whole script. Accepts `set +e`, `exit 0` and case-pattern edits elsewhere in the script.
- Call the scan first, in `assert_f325_workflow_shape`. The F-X325 and F-X328 non-ASCII mutations would then meet the F-X332 label instead of their own.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | On the claim Base with only the new tests and helpers added, so ci.yml and `yaml_block` are still the predecessor's, run `python3 -m unittest` on `test_ci_gate_requires_every_covered_job_in_every_mode` and on `test_policies_see_past_shallow_comment_lines` | A3 and A4 RED, as in `logs/r2/red-policy.log` |
| local scoped | regression | `probes/f332_red_gate.py`, `probes/f332r2_explicit_keys.py` against the revision 1 scan and `probes/f332r3_alias.py` against the revision 2 scan, on the claim Base | A1 RED, 96 of 96 accepted, A5 RED for the four explicit-key inputs and for the alias key |
| local scoped | regression | The fixed files: `test_ci_gate_requires_every_covered_job_in_every_mode`, `test_ci_workflow_scalars_close_on_their_line`, `test_policies_see_past_shallow_comment_lines`, `test_reduced_presentation_profiles_are_linted`, `test_default_template_presentation_suite_runs` | A3, A4, A5 GREEN with every named mutation and control |
| local scoped | regression | `probes/f332_differential.py` and `probes/f332_yaml_block_calls.py` against the claim Base and the worktree | A2 classes unchanged, 0 tracked-file differences, 2 mutated-source differences |
| local scoped | risk rider | Whole policy suite in the worktree, `python3 scripts/prose_check.py`, `python3 scripts/sync_agent_skills.py --check` | A6, A7 |
| final sprint | external | The single hosted push and dispatch of Q-S961-INT-36 | A8, H1 to H4 |

Test gate: regression.

## Hosted CI

Q-S961-INT-36 (`docs/sprints/CURRENT_SPRINT.md:327`) says the final gate may "push `sprint/s96.1` once for hosted CI". The INT reads that as one push of `sprint/s96.1` followed by one normal manual dispatch of `ci.yml` on that ref with `owner_compatibility=false`. A push alone does not trigger `ci.yml`, whose push filter is `main` only, and the S96 precedent is run 42551910212, a `workflow_dispatch` on `sprint/s96` at a3dc3b02 by `mantissaman` that concluded `success` (read-only `gh api`). This reading is the INT's and will be confirmed with the user before the final gate (Q-F332-6). F-X332 must be integrated before that push.

The dispatch needs these inputs (`ci.yml:8-40`):

| Input | Required | Value for the normal dispatch | Consumed by |
|---|---|---|---|
| `owner_compatibility` | default `false` | `false` | `OWNER_MODE`, `SEMVER_REQUIRED`, every job `if:` |
| `f283_benchmark` | default `false` | `false` | `F283_REQUESTED` and the F283 job |
| `source_sha` | yes | the pushed sprint SHA | the three native SemVer jobs (`:1109`, `:1194`, `:1281`), the owner and F283 jobs |
| `source_ref` | yes | `refs/heads/sprint/s96.1` | as `source_sha` |
| `workflow_sha` | yes | the pushed sprint SHA, the workflow at that commit | as `source_sha` |
| `runner_label` | yes | any non-empty string, the dispatch form requires it | only the owner job and F283, both skipped |
| `config_sha` | yes | any non-empty string, the dispatch form requires it | only the owner job and F283, both skipped |
| `f283_approval_bundle` | no | empty | F283 only |

The run then verifies the new gate with read-only `gh` calls:

- H1. `gh run view <run> --json headSha,event,jobs` shows `workflow_dispatch`, the head equal to the pushed SHA and to `source_sha`, `CI gate` concluded `success`, and every needed job's conclusion matching the normal dispatch column of the job list: the six unfiltered jobs `success`, `owner-compatibility` and F283 `skipped`, the three native jobs and three sign cells `success`, `changes` `success`, and each filtered job `success` exactly when the detector selected it.
- H2. The `CI gate` job log (`gh run view --log --job <id>`) shows the F-X332 script, for example the line `check_result "$unfiltered_selected" "$CLIPPY_RESULT" clippy`, so the success is the new gate's.
- H3. The failing path is covered by local evidence, the mode matrix (445 runs) and the differential (3791 cases), as ruled under Q-F332-1. What only GitHub supplies, the rendered result strings and `if: always()` running after a failed need, was proved hosted for the same mechanism by S58's PR 60 (run 33276064981, gate job 99162924862 failed).
- H4. `gh api repos/tensorbee/rdocx/rulesets/21823007` still lists exactly the `CI gate` context.

## HLD impact

- `docs/hld/12-testing-strategy.md`, "What CI runs":
  - the `ci-gate` row (line 4534) becomes "Always run, need every other job, and require each to succeed when its mode selects it and to be skipped otherwise. Outside owner-only mode that includes `no-default-features`, `release-regressions`, `clippy`, `fmt`, `doc` and `package-oxml-layout`".
  - The paragraph from "`ci-gate` has `if: always()`" (lines 4560-4564, up to "On the scheduled route, it requires the detector to be skipped and the supply-chain job to succeed.") becomes: "`ci-gate` has `if: always()` and needs every other job of the workflow. It reads each needed result once, after the mode is decided, and accepts only `success` for a job the mode selects and only `skipped` for one it does not. The detector and the nine filtered jobs follow the detector outputs. The six unfiltered jobs are selected in every mode except owner-only, owner compatibility only in owner-only mode, the F283 benchmark only when requested, and the native SemVer jobs only on a push to `main` or a normal manual run of this repository. Failure, cancellation, an unexpected skip, an empty result or a failed change detector makes the aggregate gate fail. On the scheduled route, it requires the detector to be skipped and the supply-chain and six unfiltered jobs to succeed. A structural policy test pins the gate's needs, keys, steps and script and runs the script in every mode. The workflow stays printable ASCII, uses no explicit keys, anchors, aliases or tags, and closes every quoted scalar and flow collection on its own line, because a lenient loader such as libyaml would otherwise read structure that no line shows, such as later jobs or steps swallowed as string content or a key spelled by an alias." The ruleset sentences that follow are unchanged.
- `docs/hld/15-build-and-toolchain.md`, "CI job matrix", the paragraph at lines 950-956 becomes: "The `ci-gate` job always runs and needs every other job of the workflow. It fails unless every job its mode selects succeeded and every other job was skipped. This includes failure, cancellation, unexpected-skip, empty-result and change-detector failure paths. A documentation-only change runs prose while the filtered product jobs skip, yet the same stable aggregate gate reports. The scheduled path skips change detection and requires supply-chain success. The six unfiltered jobs keep their ordinary triggers, and the gate requires their success in every mode except owner-only, where they are skipped."
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- No product row of `.claude/skills/risk-routing.md` applies. No source, feature, dependency or public item changes.
- "Shared semantic behavior with multiple consumers" applies by analogy to the shared `yaml_block` helper and to `assert_f325_pinned_job`. Its check is the same-input comparison across every consumer, which is `f332_yaml_block_calls.py` over all 5279 suite calls, plus the F-X325 and F-X328 tests with all their mutations and controls, rerun at implementation.
- No command or skill changes, so no adapter regeneration. `python3 scripts/sync_agent_skills.py --check` still runs as a control.

## Hash harness

Unchanged. No product source, sample or harness input changes. The workflow edit touches only the gate script.

## Implementation checklist

- [x] Re-pin the claim Base by content (Dependency readiness)
- [x] Predecessor RED: `f332_red_gate.py`, the explicit-key probe against the revision 1 scan, the alias probe against the revision 2 scan, then the new tests and helpers alone on the claim Base (A1, A3, A4, A5)
- [x] ci.yml: the `Validate filtered jobs` script as in Approach 1
- [x] Test file: fixed `yaml_block`, `ci_gate_environment` defaults, `F332_*` constants with the env tuple moved, the two gate helpers, the scan with the explicit-key, anchor, alias and tag refusals, the three new tests, and the F-X325 and F-X328 edits of Approach 5
- [x] GREEN: the five named tests, then the whole policy suite, the differential and the call comparison
- [x] HLD 12 and HLD 15 text, prose check
- [x] Independent `/microscope` review
- [x] One labelled commit `F-X332, make the CI gate fail when any required CI job fails`, with a body paragraph naming the gate restructure, the helper fix and the scan, and `Tests,` and `Harness, unchanged` trailer lines
- [ ] Integrated before the single hosted push, then H1 to H4 at the final gate

## Contract closure

Every promise has an entry point and an A-ID: the gate in every mode (A1, A2, T1, T2, T5), the needs list tied to the workflow's jobs (A3, T3), a gate that cannot be skipped, softened or impersonated within ci.yml (A3, T4, with the Known limits stated), the helper fix with all tracked policy output unchanged (A4, T6), the residual closed inside the F-X325, F-X328 and gate assertions for quoting, explicit keys, anchors, aliases and tags (A5, T7), and hosted confirmation (A8). Gate consumers were found by searching for `CI gate` and `ci-gate` across `scripts/sprint_workflow.py`, `.github/workflows/wheels.yml` and `.claude/commands/`. The collector selects the job by name, which does not change. No public signature, XML placement, numeric conversion, cache or performance budget is involved. Q-F332-1 to Q-F332-5 are answered. Q-F332-6 is open for the INT's confirmation with the user and does not block approval.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F332-1 | F-X332 A8, H3 | Hosted negative proof, local evidence (A) or a disposable failing pull request (B) | Answered: A. Reviewer ruling in `F-X332-design-contract-pass-1.md`, adopted by the INT on 2026-11-13. The mode matrix and differential cover the bash function, and S58's PR 60 already proved the hosted mechanism |
| Q-F332-2 | F-X332 A5 | Scope of the lexical scan | Answered: ci.yml only. The required context comes from ci.yml. wheels.yml quoting and its two checkbox glyphs can be a later story. Reviewer ruling, adopted by the INT |
| Q-F332-3 | F-X332 A3 | The whole gate script pinned exactly | Answered: keep, following INT clarifications 1 and 2. A new job, or a changed gate script, needs a deliberate edit of the `F332_GATE_*` constants. Reviewer ruling, adopted by the INT |
| Q-F332-4 | F-X332 A1, Consumer map | Scheduled runs on `main` now fail when an unfiltered job fails | Answered: keep. A red scheduled run on `main` is the visibility the story asks for, and the six jobs already run green there (run 42638184635). Reviewer ruling, adopted by the INT |
| Q-F332-5 | F-X332 A5 | No YAML loader in the policy suite | Answered: agreed. With pass 1 D1 and pass 2 D1 fixed, the scan covers the quoting forms libyaml accepts across lines in key, value and explicit-key positions, and refuses anchors, aliases and tags. Reviewer rulings, adopted by the INT |
| Q-F332-6 | F-X332 A8, Hosted CI | Whether Q-S961-INT-36's single push includes one normal manual dispatch with `owner_compatibility=false` and the inputs tabled under Hosted CI | Open. INT reading, to be confirmed by the INT with the user before the final gate. Non-blocking for approval |

## INT approval, 2026-11-13

The claude INT approves revision 5 (sha256 fa9ad609) after 5 independent design contract passes, the last with 0 defects, 0 smells and 0 nitpicks (`.claude/reviews/F-X332-design-contract-pass-5.md`). The evidence paths `logs/` and `probes/` in this plan are relative to `~/rdocx-temp-custody-20261112/s961-f332-design-1/`, where revisions 1 to 4 are also kept. The INT rulings recorded across the passes stand. Explicit keys, anchors, aliases and tags are refused fail-closed whatever GitHub's loader does, and inside a single-line flow collection any `&`, `*`, `!`, `?` or `#` is refused, quoted parts included. F-X328 is integrated at `7f8db145`, so the pin `f0ada780` already carries both providers. The implementation rebases its prototype onto the canonical Base at claim and records any drift. Q-F332-6 stays open as a non-blocking INT confirmation with the user before the final gate.

## INT clarification, microscope pass 1 scope, 2026-11-13

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f332-impl-1/reviews/F-X332-microscope-pass-1.md`). Two policy gaps are closed inside this story, so the HLD 12 and HLD 15 sentences stay true as written. First, the policy refuses any operative `continue-on-error` key anywhere in ci.yml, at workflow, job or step level, because on GitHub it turns a failing selected job into `success` before the gate reads it. ci.yml has none today. Second, every job's direct `name:` line is pinned exactly as a single-line scalar, so a second job cannot carry the `CI gate` name through an escape, a folded or plain multi-line scalar or an expression, and a new job or a renamed one needs a deliberate test edit. The ruleset's acceptance of a same-named check run from another workflow or app stays the Known limit already recorded. Every single-line scan change the review found surviving becomes a named scan mutation, the mode matrix gains cases that tell each job selector apart, the shallow-comment mutations check their label, and the HLD 12 sentence on which jobs follow the detector outputs is made exact for owner-only mode and the scheduled route.

Checklist note, 2026-11-13, claude INT at integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f332-impl-1`, and the worker ticked them in its behaviour commit `0bd22152`. Microscope pass 1 widened the story by INT ruling at `0af573ac` to refuse any operative `continue-on-error` and to pin every job's name line. The writer also refuses a backslash in a double-quoted key or a single-line flow collection, because an escaped key can spell `continue-on-error`, and requires every direct job key to be a plain unrepeated key, because a spaced or quoted duplicate `name` can carry `CI gate`. The HLD 12 policy sentence also names those rules, beyond the HLD impact text, and pass 3 judged it accurate. The predecessor gate accepts 96 of 96 wrong results, the new tests fail on the Base and pass with every named mutation, the differential and the `yaml_block` call comparison show only the intended differences, and the policy suite passes. Independent microscope passes 1 to 3 ended at 0 defects, 0 smells and 0 nitpicks. The single hosted push and one normal manual dispatch, A8 and H1 to H4, stay pending at the final gate and are confirmed with the user under Q-F332-6 first.

## Local provider checkpoint, 2026-11-13

The claude INT records the scoped local gate as passed at integration. F-X332 owns the CI gate and the shared `yaml_block` helper that every later CI policy and the single hosted push of Q-S961-INT-36 consume. It actually passed the predecessor gate RED on 96 of 96 wrong results, the new tests RED on the Base and GREEN with every named mutation and control, the 3791-case differential, the `yaml_block` call comparison with 0 tracked-file differences, the whole policy suite at 256 tests with 2 skipped on the integrated tree, the agent adapters, format and prose, and independent microscope passes 1 to 3 ending at 0 defects, 0 smells and 0 nitpicks. The source is integrated at `cd9f3286`, the squash of the reviewed worker head `0bd22152`. The hosted push and one normal manual dispatch, A8 and H1 to H4, and every final sprint obligation stay pending, and the hosted step is confirmed with the user first under Q-F332-6. No AS_BUILT or SPRINT_TRACKER entry is written here.
