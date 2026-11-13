# F-X332, all default aspects, pass 1

**Reviewed**: the uncommitted worker diff of `work/f-x332-claude` against the
claim Base 175684356067ba23cc5461ba15957eb6f988402c, sha256
b54c8ce398b4961618ee723ee57ac90d7bd9d745e71f68b8da6565a8385e45f8, checked
before and after the review. Four files, 896 insertions and 95 deletions:
`.github/workflows/ci.yml` (53), `scripts/test_sprint_workflow.py` (884),
`docs/hld/12-testing-strategy.md` (38) and `docs/hld/15-build-and-toolchain.md`
(16). The contract is `.claude/plans/F-X332-design.md`, revision 5, with its
INT approval section.

**Verdict**: 0 defects, 3 smells, 3 nitpicks

## What I reproduced

All runs used the policy Python, CPython 3.12.13, on scratch copies under
`/private/tmp/s961-f332-mx1-*`, removed after the review. The worker tree was
only read.

- The worker ci.yml and test file are byte-identical to the revision 5
  prototype (`03c6daa5`, `7a01b8a9`, as in `logs/r5/proto-files.sha256`).
- Whole policy suite in the worker tree: 256 tests, OK, 2 skipped.
- Subtests of the five named tests: gate 25 mutations, 2 controls and 1
  workflow, scan 26 and 4, shallow comment 4, F-X325 48 and 5, F-X328 38 and 3.
  All match the plan.
- Predecessor RED on a `git archive 175684356` export with only the worker
  test file added and the predecessor `yaml_block` body restored.
  - `test_ci_gate_requires_every_covered_job_in_every_mode` fails with "F-X332
    gate script".
  - `assert_ci_gate_modes` alone fails with "F-X332 gate modes: pull_request
    accepted no-default-features=skipped".
  - `test_policies_see_past_shallow_comment_lines` fails its synthetic case.
  - The predecessor helper accepts the Pandoc, large-document and test
    environment hidden-change mutations.
- The writer's `yaml_block` call comparison, rerun on my export: 256 tests,
  5459 calls, 168 on ci.yml and 58 on wheels.yml with 0 differences, 16 on
  synthetic or mutated sources, all inside the new tests and the moved
  controls.
- Gate script under `bash --noprofile --norc -eo pipefail` (GNU bash 5.3.15),
  every mode of `f332_gate_modes`. No result spelled `Success`, ` success`,
  `success `, `neutral` or `true` is accepted for any of the 22 jobs. Empty
  results fail. The owner plus F283 refusal holds. An empty `OWNER_MODE` or
  `SEMVER_REQUIRED` fails closed, as the plan says.
- `python3 scripts/prose_check.py` from the canonical tree on both HLD files: 0
  violations.

## Defects

None.

## Smells

### S1, a job-level `continue-on-error` on an unfiltered job defeats the new gate and passes the whole suite
`.github/workflows/ci.yml:853` (`fmt`), `.github/workflows/ci.yml:864` (`doc`),
`scripts/test_sprint_workflow.py:10527`

The story's invariant is that a failing selected job fails `CI gate`. The gate
reads `needs.<job>.result`. With a job-level `continue-on-error: true`, a
failing job reports `success` there. That is the premise design contract pass 2
recorded (`.claude/reviews/F-X332-design-contract-pass-2.md:103`) and the reason
the alias case mattered. The new gate assertion refuses `continue-on-error` only
inside the gate job (`:10527`). Among the six jobs this story newly gates, `fmt`
and `doc` have no policy that reads their ci.yml job at all, and the `package-oxml-layout` policy checks
only its inventory script.

Failing input: insert `    continue-on-error: true` as a job key after
`ci.yml:862` (`      - run: cargo fmt --all -- --check`). PyYAML pure, PyYAML
on libyaml and Ruby Psych all load `continue-on-error: true` on `fmt`. The
whole policy suite on that ci.yml: 256 tests, OK, 2 skipped. A failing rustfmt
check then gives a passing required check, while HLD 12 (`:4567`) and HLD 15
(`:951`) now say failure in any selected job fails the gate. The plain key needs
no alias or swallow, so it is not a scan question.

ci.yml has no `continue-on-error` line today. Suggested fix: in
`assert_ci_gate_requires_every_job`, refuse any operative line of ci.yml that
contains `continue-on-error` under label "F-X332 gate coverage", with a
mutation `fmt-job-continue-on-error`. If the INT rules this out of scope,
record it under Known limits and qualify the two HLD sentences.

### S2, the `CI gate` name check is spelling-based and accepts four other spellings of a second `CI gate` job
`scripts/test_sprint_workflow.py:10511-10519`, plan `.claude/plans/F-X332-design.md:392`

Contract closure promises "a gate that cannot be skipped, softened or
impersonated within ci.yml". Known limits covers only expression names in
other workflows. The "F-X332 gate name" check matches the regex
`(- )?name: *["']?CI gate["']?` on single lines, so a second job named
`CI gate` in ci.yml passes when it is spelled any other way. Each input below
replaces `ci.yml:55`, `    name: Detect changes`.

| Spelling | PyYAML pure, libyaml, Psych | Gate assertion and scan |
|---|---|---|
| `    name: "CI\x20gate"` | `changes.name == "CI gate"` | accepted |
| `    name: >-` then `      CI gate` | `changes.name == "CI gate"` | accepted |
| `    name: CI` then `      gate` | `changes.name == "CI gate"` | accepted |
| `    name: ${{ 'CI gate' }}` | the literal expression, which GitHub renders as `CI gate` (not run hosted) | accepted |

The whole policy suite on the first spelling: 256 tests, OK, 2 skipped. The
plan itself says (`:305`) that any check run named `CI gate` on the commit can
satisfy the ruleset.

Suggested fix: pin every job's direct `name:` line. Either keep a constant of
the 23 current lines, or require each to fullmatch a plain single-line pattern
with no quote, backslash or block indicator, allowing `${{ matrix.<id> }}` only,
and require exactly one rendered `CI gate`. If the INT rules it out of scope,
add it to Known limits beside pass 1 N2 and amend the Contract closure
sentence.

### S3, four implemented scan rules have no discriminating test
`scripts/test_sprint_workflow.py:10919`, `:10907`, `:10829`, `:10904`, matrix at `:10966`

I mutated single lines of the scan and ran the five named tests. Each mutant
below survives all five, while each accepts a concrete input that the real scan
refuses and that real loaders read as hiding structure. The plan describes each
rule (Approach 3), but T7 names no mutation for it, so a later regression of
these lines is invisible.

| Line | Mutant | Input the mutant accepts and the real scan refuses | What the loaders read |
|---|---|---|---|
| `:10919` | `block_key_indent = indent`, the dash column instead of the key column | After `ci.yml:874-876`, the `doc` job's `      - run: >-` block, add `        env:` and `          A: "x`, and close with `      # "` after the README step at `:877` | PyYAML pure and libyaml: 4 `doc` steps instead of 5, the README step swallowed into `A`. Psych: 4 steps |
| `:10907` | the quoted key's value ignored | The same, with `          "A": "x` | The same in all three |
| `:10829` | every `:` a node start | The same, with `          X: [a:', ']` and `      # ']` as the close | PyYAML pure and libyaml: 4 `doc` steps. Psych refuses the file |
| `:10904` | no property check on a key-line flow collection | Replace `ci.yml:862` with `      - {name: &k continue-on-error, run: echo}` and `      - {*k : true, run: cargo fmt --all -- --check}` | All three: the `fmt` step has `continue-on-error: true` |

The real scan refuses the first three with "F-X332 workflow quoting" and the
fourth with "F-X332 workflow anchor". Smaller survivors, not loader-tested:
`while` to `if` for dash stripping at `:10892` (no `- - "x` input), dropping
`text == "?"` at `:10895` (no bare `?` line), and dropping `!` from the flow
class at `:10856`.

Suggested fix: add the four inputs above as named scan mutations with those
labels, and one each for `- - "x`, a bare `?` line and `[!t x]`.

## Nitpicks

- `scripts/test_sprint_workflow.py:10560`, every non-owner mode baseline
  selects the same jobs, `test`, `wasm` and `prose`. A cross-wired selector
  such as `msrv_selected="$PYTHON_BINDINGS_SELECTED"` or
  `test_selected="$WASM_SELECTED"` passes `assert_ci_gate_modes`. Only the raw
  script pin catches it. A second pull request baseline with the complementary
  selection would make the semantic layer discriminate the detector wiring.
- `docs/hld/12-testing-strategy.md:4563`, "The detector and the nine filtered
  jobs follow the detector outputs" is wrong for owner-only mode, where all of
  them are skipped, and for the eight filtered jobs other than supply-chain on
  the schedule, and the detector does not follow its own outputs. The text comes
  from plan `:364`. Suggested: "Outside the scheduled and owner-only routes the
  detector must succeed and the nine filtered jobs follow its outputs. The
  owner-only route skips all of them."
- `scripts/test_sprint_workflow.py:11091`, the four hidden-change mutations
  accept any `AssertionError`. `ci-gate-continue-on-error` (`:11079`) could
  require "F-X332 gate job lines", so a fixture failure cannot pass as a
  refusal.

## Not found

- **correctness**, gate script: the branches only choose selections, all 22
  results are read once after them, and `check_result` failing under `-e` ends
  the step. Every job's `if:` in ci.yml matches its column in the plan's job
  list. The extra actor and SHA pins on the owner and F283 jobs can only turn
  an expected `success` into a refused `skipped`, which fails closed. `yaml_block`: the
  trailing-comment rule leaves every tracked output unchanged, and a shallow
  comment can never be block scalar content. Scan inputs where a quote follows
  a closed quoted or flow node on the same line (`A: "b" "c`, `A: [b] "c`,
  `"A" "c`) and an explicit key in value position (`A: ? "x`) are accepted by
  the scan but refused by all three loaders, so they cannot hide a job.
- **contract**: the ci.yml script, the test file and the HLD text match the
  plan's Approach and HLD impact. No new file, no new dependency. The F-X325
  and F-X328 edits match Approach 5 with the stated counts.
- **panics**: the test helpers slice with bounds-safe slices, and
  `f332_flow_end` returns `None` on an unterminated escape or quote.
- **ooxml**: not applicable, no OOXML is touched.
- **tests**: apart from S3 and the nitpicks, every other single-line mutant I
  tried was killed. That covers the block-skip boundary `>=`, the key property
  check, the value flow property check, the `&` flow class, the bracket node
  start, both `yaml_block` trailing rules, the needs pin, the gate
  `continue-on-error` check, the name check, and the scan calls in the gate and
  in `assert_f325_pinned_job`.
- **structure**: no new trait, generic, wrapper or file. Constants and helpers
  follow the F-X325 style of the file.
- **prose**: 0 violations in both HLD files.
