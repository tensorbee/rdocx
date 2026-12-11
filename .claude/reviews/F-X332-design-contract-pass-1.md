# F-X332, design contract, pass 1

**Reviewed**: draft revision 1,
`~/rdocx-temp-custody-20261112/s961-f332-design-1/F-X332-design.md`, sha256
2ba79700f6dab937d49c51fcb30ecc79f576b7049d9dc7df58ac83854685d016, 307 lines,
pinned at e57d313a. Also reviewed: its probes, logs and prototype diff
`logs/f332-proto-gate.diff` (sha256 2c189a8f). The contract shape is
`.claude/commands/design.md`.

**Verdict**: 2 defects, 0 smells, 3 nitpicks. Revise before approval.

## How this pass ran

- **Exports.** `git archive e57d313a` exports at
  `/private/tmp/s961-f332-cp1-base` and, with the prototype diff applied,
  `/private/tmp/s961-f332-cp1-proto`. The prototype ci.yml (92cfe1e3) and test
  file (ac10510d) equal `logs/f332-proto-files.sha256`.
- **Current canonical.** `sprint/s96.1` is now f0ada780, so I added a
  `git archive f0ada780` export at `/private/tmp/s961-f332-cp1-canon`.
- **Tools.** Each export had a throwaway `git init` index. Policy Python was
  cpython 3.12.13. Loader checks used PyYAML 6.0.3 (pure `SafeLoader` and
  `CSafeLoader` on libyaml) under the system Python 3.14, and Ruby Psych.
- **gh calls, read-only only.** `gh run view` on 42551910212, 42562824559 and
  42638184635, `gh api` on ruleset 21823007, and `gh api` on the run
  42551910212 triggering actor.
- All scratch was removed afterwards.

**Reproduced from the draft:**
- The prototype policy suite ran 255 tests, OK, 2 skipped. The four named tests
  pass.
- `probes/f332_differential.py` gives the same 3791 cases and the same
  disagreement classes as `logs/f332-differential.log`.
- `probes/f332_yaml_block_calls.py` on e57d313a gives 252 tests, 5274 calls
  (158 on ci.yml, 58 on wheels.yml, 5058 other) and exactly 1 changed output.
- The hosted runs and the ruleset match the draft: one rule,
  `required_status_checks` `CI gate`, bypass RepositoryRole 5 `always`. All six
  unfiltered jobs and `CI gate` are `success` in the dispatch, push and schedule
  runs, and `Detect changes` is skipped on the schedule.

## Judgements on the seven questions

1. **Job table. Correct.**
   - I checked every row against the job's own `if:`, loaded from ci.yml at
     e57d313a:
     - `changes`, `:56`
     - the eight path-filtered jobs, which carry `needs.changes.outputs.X == 'true'`
       without `always()`, so they skip with the detector
     - `supply-chain`, which adds `always()` and the schedule
     - the six unfiltered jobs, each exactly `!(dispatch && owner_compatibility)`,
       which is the same expression as `OWNER_MODE` negated
     - `owner-compatibility` and F283, with their actor and SHA pins
     - the four SemVer jobs, whose condition equals `SEMVER_REQUIRED`
   - No job that should block is optional in a mode that runs it.
   - The owner flow is unchanged. The owner and owner-plus-F283 baselines agree
     in the differential. In owner mode every result, the six included, is
     still required to be `skipped`, and owner compatibility to be `success`.
2. **Gate script. No failure path passes.**
   - Each of the 22 results is read once, after the branches, by `check_result`.
     That function accepts only `true:success` and `false:skipped`.
   - Under `bash -eo pipefail` the first refusal ends the step.
   - A failed, cancelled, unexpectedly skipped or empty result fails in every
     mode. This was observed singly by the mode matrix and in multi-input
     combinations by the differential.
   - A cancelled run still reaches the gate through `if: always()` and fails it.
3. **`yaml_block` fix. Correct for every call site at e57d313a, but not at the
   current canonical (D2).**
   - The rule matches YAML. A comment never ends a block, and a shallow-comment
     run directly before the next sibling is left out.
   - Tracked outputs are unchanged, and no existing test passes vacuously.
   - At f0ada780, F-X328's own `ci-shallow-comment-between-steps` mutation flips
     from refused to accepted, and its test fails.
4. **Quote-balance scan. No false negatives for `- `, `: `, tags, anchors,
   escapes, `''`, flow collections or block scalars. It misses the explicit-key
   indicator `?` (D1).**
   - Its false positives are all fail-closed (N3).
5. **Structural assertion and its 25 mutations.**
   - They discriminate. The draft's claim that 12 mutations pass every
     pre-existing gate test is consistent with the pins.
   - They compose with F-X325's assertion at e57d313a.
   - They do not compose as drafted with F-X328, which integrated after the pin
     (D2).
6. **Hosted CI. Fits Q-S961-INT-36 as a single push plus one normal dispatch**,
   with two wording gaps (N1).
7. **Q-F332-1 to Q-F332-5.** Ruled below.

## Defects

### D1, the lexical scan ignores YAML explicit keys, so a `? "` opener swallows later lines unseen
`logs/f332-proto-gate.diff`, `assert_workflow_scalars_close_on_their_line`
(prototype `scripts/test_sprint_workflow.py:10421-10464`). Contract: plan
`:133`, `:211` (A5) and `:228` (T7).

The scan strips sequence dashes (`- `), tags and anchors. It then checks a quote
or bracket only at the start of the text or after the first `: `. A line that
opens with the explicit-key indicator `? ` matches neither, so `? "start` is
never checked. YAML 1.2 and libyaml both support explicit keys, and a
double-quoted explicit key spans lines exactly like the double-quoted value
D3 describes.

Observed on the prototype, each closed by a comment line `  # "` (or `      # "`)
after the swallowed content:

| Input | Scan | Other policy | PyYAML pure, PyYAML libyaml, Ruby Psych | Whole prototype suite |
|---|---|---|---|---|
| `          ? "start` added under the `with:` of `word-fidelity`'s upload step, closed after the clippy steps | accepted | gate assertion and F-X325 assertion accept | 22 jobs, no `clippy`. The upload step gains an input named `start\nclippy: if: ...` | 255 tests, OK, 2 skipped |
| `        env:` / `          ? "x` added to the EPUBCheck step of the `test` job, closed after the Pandoc step | accepted | `assert_pinned_pandoc_ci_gate` accepts | the Pandoc texmath gate step is gone, 23 of 24 steps | 255 tests, OK, 2 skipped |
| `      - ? "start`, the same swallow as a sequence-entry explicit key | accepted | | no `clippy` (PyYAML pure and libyaml) | not run |

The single-quoted form fails to load, because the pinned clippy `if:` line holds
`'workflow_dispatch'`. The double-quoted form loads in all three loaders.

The second row is the case the draft itself names as uncovered by fail-closed
`needs`. It is a swallow inside a job's steps, and the workflow stays
structurally valid. So the A5 claim, "exact for the residual class", does not
hold.

Fix:
- Treat `? ` like `- `. Strip any run of `- ` and `? ` indicators before the
  opener check, and keep the existing `: ` value check. Or refuse explicit keys
  in ci.yml outright, since the tracked file has none.
- Add named mutations `explicit-key-swallows-clippy`,
  `dash-explicit-key-swallows-clippy` and `explicit-key-swallows-pandoc-step` to
  `test_ci_workflow_scalars_close_on_their_line`.
- Add the explicit-key form beside `ci-quote-swallows-clippy` in F-X325's table.

### D2, the plan is pinned before F-X328's integration, and its F-X325 edits and the helper fix break F-X328's test
Plan `:11`, `:165-173`, `:199-201`, `:208-212`. Current canonical f0ada780,
F-X328 commit 7f8db145.

The draft says F-X328 has "no commits yet" (`:199`). Canonical now carries
F-X328 at 7f8db145 and its checkpoint at f0ada780. That commit:
- refactors the F-X325 helper that Approach 5 edits: `f325_clippy_steps` becomes
  `f325_job_steps`, and `assert_f325_pinned_job` is new, so the prototype hunks
  at `:9614-9905` no longer apply by position
- adds 13 lines to ci.yml in the `no-default-features` and `clippy` jobs
- adds its own `ci-shallow-comment-between-steps` mutation, which expects the
  shallow-comment block label, and `ci-shallow-comment-then-job-continue-on-error`

Observed: I put the prototype `yaml_block` and the two scan helpers, unchanged,
into the f0ada780 test file. Then:
- `test_reduced_presentation_profiles_are_linted` fails on
  `ci-shallow-comment-between-steps`, as the draft predicts and handles.
- `test_default_template_presentation_suite_runs`, F-X328's test, fails on its
  own `ci-shallow-comment-between-steps` with "AssertionError not raised". The
  plan does not handle this.
- The scan accepts the f0ada780 ci.yml, so F-X328's new quoted values
  (`"0.10.2"`, `"${{ runner.temp }}/uv-cache"`, `"8388608"`) are fine.

Fix:
- Re-pin to f0ada780 or later.
- Restate Approach 5 against the post-F-X328 helper names.
- Move F-X328's `ci-shallow-comment-between-steps` to its controls, as for
  F-X325's.
- Recompute the F-X325 and F-X328 mutation and control counts and the suite
  count in A6.
- Rerun `f332_yaml_block_calls.py` on f0ada780, which should now show 2 changed
  outputs, both on synthetic sources.
- Update Dependency readiness. F-X328 is integrated, and its new
  `no-default-features` steps become blocking with this story.

## Smells

None.

## Nitpicks

- **N1.** Plan `:257-262`, the hosted procedure.
  - Q-S961-INT-36 (`docs/sprints/CURRENT_SPRINT.md:327`) says only "push
    `sprint/s96.1` once for hosted CI". The dispatch is an inference from the
    `main`-only push filter and S96's run 42551910212, triggered by mantissaman.
    State it as that reading, so the INT confirms it rather than inherits it.
  - Name the dispatch inputs the workflow requires even in normal mode:
    `source_sha`, `source_ref`, `workflow_sha`, `runner_label` and `config_sha`,
    with `owner_compatibility` and `f283_benchmark` false. H1's SHA check then
    has a defined source.
- **N2.** Plan `:148`, the "gate name" leg.
  - The no-other-workflow check is a substring search for `CI gate`. A job name
    built by an expression, such as `${{ format('CI {0}', 'gate') }}`, evades
    it.
  - The ruleset's required check carries no `integration_id`.
  - Both are pre-existing and outside the stated defect. Record them as a known
    limit, or tighten them in a later story.
- **N3.** Plan `:133` and `:237`, scan strictness. Three legal YAML shapes are
  refused, all fail-closed, and ci.yml uses none of them today:
  - a block scalar indicator that opens a sequence entry or explicit key
    (`- |`, `? |`), whose content is then scanned as structure
  - a plain multi-line scalar whose continuation line starts with a quote
  - a comment mentioning `CI gate` in another workflow

  The plan should list them as accepted strictness, as it does for
  `F332_GATE_*`.

## Rulings on the open questions

- **Q-F332-1, Option A.**
  - The negative path is a pure bash function. The mode matrix runs it with the
    exact `shell: bash` flags (445 runs), and the differential covers 3791
    cases.
  - What only GitHub supplies has already been proved hosted for the same
    `needs.X.result` mechanism. That is the rendered result strings and the
    `if: always()` gate running after a failed need, shown by S58's PR 60 (run
    33276064981, gate job 99162924862 failed).
  - A second push is not warranted.
- **Q-F332-2, ci.yml only.** The required context comes from ci.yml. wheels.yml
  quoting and glyphs can be a later story.
- **Q-F332-3, keep the exact script pin.** It follows INT clarifications 1 and 2.
  Record that a new job, or a changed gate script, needs a deliberate edit of
  the `F332_GATE_*` constants.
- **Q-F332-4, keep.** A red scheduled run on `main` is the visibility the story
  asks for, and the six jobs already run green there (run 42638184635).
- **Q-F332-5, agreed.** No loader dependency. With D1 fixed, the scan covers the
  quoting forms that libyaml accepts across lines: double, single, flow
  sequence, flow mapping, in key, value and explicit-key positions.

## Not found

- **Product source, harness, adapters.** No change, as stated.
- **Consumers.** The `CI gate` consumers (ruleset, `/release` preflight,
  collector) select the job by name, and the name is unchanged.
- **`ci_gate_environment` defaults.** Setting the six unfiltered results to
  `success` keeps every existing non-owner caller valid. The owner-mode callers
  already set them to `skipped`.
- **HLD text.** The HLD 12 and HLD 15 replacements match the prototype's
  behaviour. They need the explicit-key form added to the quoting sentence once
  D1 is fixed.
