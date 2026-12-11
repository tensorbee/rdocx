# F-X332, all default aspects, pass 3

**Reviewed**: the uncommitted worker diff of `work/f-x332-claude` against the
claim Base 175684356067ba23cc5461ba15957eb6f988402c, sha256
333340cf2d3f433fe84caa3ebcf158a51b32c510e5191db71e531cef02e52a3a. It equals
`pass3/F-X332-impl.pass3.diff`, and I checked it again at the end. Only
`scripts/test_sprint_workflow.py` changed this round (`2d9e09a8`). ci.yml
(`03c6daa5`), HLD 12 (`43f4117c`) and HLD 15 (`91ce303d`) are byte-identical to
pass 2. The contract is `.claude/plans/F-X332-design.md` with "INT
clarification, microscope pass 1 scope".

**Verdict**: 0 defects, 0 smells, 0 nitpicks

## What I reproduced

All runs used CPython 3.12.13 on a `git archive 175684356` export with the
pass 3 diff applied, under `/private/tmp/s961-f332-mx3-*`. I removed the export
after the review.

- Whole policy suite: 256 tests, OK, 2 skipped. There was no error under my
  load, so the writer's `os.killpg` PermissionError did not recur here.
- Subtests:
  - gate: 44 mutations, 2 controls, 12 `job_names`, 4 `modes` and 1 workflow
  - scan: 35 and 4
  - shallow comment: 4
  - F-X325: 48 and 5
  - F-X328: 38 and 3

  All of these match the writer's claims.
- ci.yml has 23 jobs and 126 direct key lines, and every one passes the key
  form and repeated-key rules.

## Pass 2 findings

| Pass 2 | Status | Evidence |
|---|---|---|
| S2, a duplicate direct `name` key | Closed | The key form rule (`scripts/test_sprint_workflow.py:10517`) refuses the four pass 2 inputs: `name :`, `"name":`, `'name':`, and `name :` after `runs-on`. The repeated-key rule (`:10522`) refuses a second plain key. Each is now a `job_names` mutation |
| N1, the following-line rule | Closed | `doc-name-continued` (`:10825`) kills a removal of the rule |

## Bypass probes on the name pin

Each input below changes the `changes` job. The table gives what the loaders
read and what the policy does.

| Input | PyYAML pure, libyaml, Psych | Policy |
|---|---|---|
| `    name: {a: CI gate}` | a mapping, not `CI gate` | refused, the name tuple differs |
| the whole job as one flow mapping, `  changes: {name: CI gate, ...}` | `changes.name == "CI gate"` | refused, the job's pinned name entry is gone |
| the job body moved to a 6-space indent, `name: CI gate` | `changes.name == "CI gate"` | refused, the pinned entry is gone and the gate name check also fires |
| `     name: CI gate` at a 5-space indent | all three refuse the file | refused |
| `    Name: CI gate` | `Detect changes` | refused, key form |
| `    <<: {name: CI gate}` | Psych merges it as `CI gate` | refused, key form |
| `    name:CI gate` | all three refuse the file | refused, key form |

The pin covers every job, so a job whose name line leaves the 4-space level
loses its entry and is refused whatever form replaces it. A plain or block
continuation of a 4-space line must sit deeper than 4 spaces, so no 4-space
line can be scalar content.

## Selector helper

`assert_f332_modes_tell_selectors_apart` (`:10652`) rewires each
`<job>_selected="$<JOB>_SELECTED"` line of the detector branch to each other
filtered job's output, 72 rewirings in all. Each rewiring must make at least one
mode baseline fail. That is the right criterion. A selector that tracks the
wrong output either rejects a correct result in some baseline or is
indistinguishable on every mode, and the latter is exactly what the assertion
refuses.

- Each rewired line occurs once in the script, and the helper asserts that
  count.
- The four drop subtests (`:10758`) show that every bit mode is needed. The
  writer's matrix shows that each drop passed pass 2 and fails pass 3.
- My earlier check of all 72 rewirings and 18 constant wirings still applies,
  because the bit modes are unchanged.

Single-line mutants of the new code, run against the gate and scan tests:

| Mutant | Result |
|---|---|
| key form check made always true | killed |
| key form regex accepts a space in the key | killed |
| repeated-key assertion removed | killed by `doc-repeated-runs-on`. The four duplicate-name inputs are refused by key form first |
| following-line rule removed | killed |
| bit modes reduced to three | killed |
| helper's `all` replaced by a constant | killed |
| helper call on the tracked script removed | survives |

The last survivor is expected. That call asserts a property the tracked script
has, and the drop subtests and the named cross-wiring mutations still exercise
the helper.

The knock-on is correct. `fmt-job-escaped-continue-on-error` now meets the key
form label first, and `fmt-step-escaped-continue-on-error` (`:10979`) keeps the
block-level escape label reachable at step level, where key form does not
apply.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- **correctness**: no new bypass of the name pin, the `continue-on-error`
  refusal or the escape rule. The repeated-key rule is scoped per job, which
  matches YAML mapping identity.
- **contract**: the changes stay within the INT clarification. ci.yml and both
  HLD files are unchanged from pass 2. HLD 12's "pins every job's name line" is
  now accurate.
- **panics**: the helpers index bounds-safely. A key line at 4 spaces before
  any job line cannot occur, because the `jobs:` entry's first child is a job.
- **ooxml**: not applicable.
- **tests**: every pass 2 and pass 3 change is discriminated, apart from the
  expected survivor above.
- **structure**: two helpers extracted from inline code and one new
  assertion helper, each with callers today. No new file.
- **prose**: HLD unchanged since pass 2, 0 violations then.
