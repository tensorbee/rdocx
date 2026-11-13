# F-X332, all default aspects, pass 2

**Reviewed**: the uncommitted worker diff of `work/f-x332-claude` against the
claim Base 175684356067ba23cc5461ba15957eb6f988402c, sha256
f8c1d7ef1196923dcc782baeefdc96ff24416c8db753736a4d621d601c95639f, equal to
`pass2/F-X332-impl.pass2.diff` and checked again at the end. The same four
files as pass 1. ci.yml (`03c6daa5`) and HLD 15 (`91ce303d`) are unchanged. The
test file is `7d6afae6` and HLD 12 is `43f4117c`. The contract is
`.claude/plans/F-X332-design.md` with "INT clarification, microscope pass 1
scope" (canonical 0af573ac).

**Verdict**: 0 defects, 1 smell, 1 nitpick

## What I reproduced

All runs used CPython 3.12.13 on a `git archive 175684356` export with the
pass 2 diff applied, under `/private/tmp/s961-f332-mx2-*`, removed after the
review.

- Whole policy suite: 256 tests, OK, 2 skipped.
- Subtests: gate 37 mutations, 2 controls, 6 job-name subtests and 1 workflow,
  scan 35 and 4, shallow comment 4, F-X325 48 and 5, F-X328 38 and 3. All match
  the writer's claims.
- `yaml_block` call comparison against the Base test file: 256 tests, 168 calls
  on ci.yml and 58 on wheels.yml with 0 differences, 16 differences on synthetic
  or mutated sources only.
- `python3 scripts/prose_check.py` from the canonical tree on HLD 12 and HLD 15:
  0 violations.

## Pass 1 findings

| Pass 1 | Status | Evidence |
|---|---|---|
| S1, `continue-on-error` | Closed | The operative refusal (`scripts/test_sprint_workflow.py:10585-10589`) refuses job, step and workflow placements. A single-quoted `'continue-on-error': true` key is refused too, because its text stays on the line. An escaped double-quoted key is refused with "F-X332 workflow escape" at block level (`:11053`) and inside a flow collection (`:10987`, `:11000`). Single quotes have no escapes, so I found no other spelling of the key |
| S2, the `CI gate` name | Open on a new input, see S2 below | The four pass 1 spellings and `doc-renamed` are refused by `assert_f332_job_names` (`:10492-10515`) |
| S3, scan rules without a discriminating test | Closed | All seven pass 1 survivors are now killed by the five named tests. So are dropping the flow backslash, the block-key escape check, the workflow `continue-on-error` check and the name-pin call |
| N1, cross-wired selectors | Closed | The four bit modes give the nine filtered jobs distinct non-zero 4-bit codes, each with a zero bit somewhere. All 72 cross-wirings `X_selected="$Y_SELECTED"` and all 18 constant wirings make at least one baseline fail, and the real script passes all nine modes |
| N2, HLD 12 detector sentence | Closed | `docs/hld/12-testing-strategy.md:4563-4571` now matches the script for every route |
| N3, unlabelled refusals | Closed | Each of the four shallow-comment mutations checks its refusal text (`:11292`) |

The name pin's handling of a following deeper line is sound. A plain
continuation, `    name: CI` then `      gate`, is recorded and refused. A blank
line before the continuation (YAML renders `CI\ngate`) is refused the same way,
because `f325_workflow_entries` drops blank and comment lines first. With a
comment line in between, all three loaders refuse the file.

The extra HLD 12 sentence is accurate, except that "pins every job's name
line" overstates S2 below. The policy test pins each job's `name:` line,
refuses any operative `continue-on-error` line in ci.yml, and refuses a
backslash in a double-quoted key and anywhere in a flow collection. "Escaped
keys" is a fair summary of that last rule.

## Defects

None.

## Smells

### S2, a duplicate direct `name` key still gives a second job the `CI gate` name
`scripts/test_sprint_workflow.py:10510`, `:10568`

`assert_f332_job_names` records only lines that start with `    name:`. The
`F-X332 gate name` regex needs `name:` with no space and no quoted key. A second
direct `name` key spelled any other way is not seen by either check. Lenient
loaders keep the last duplicate. Each input below adds one line to the
`changes` job (`ci.yml:55`):

| Added line | PyYAML pure, libyaml, Psych | Scan, gate assertion, name pin |
|---|---|---|
| `    name : CI gate` after `ci.yml:55` | `changes.name == "CI gate"` | accepted |
| `    "name": CI gate` after `ci.yml:55` | `changes.name == "CI gate"` | accepted |
| `    'name': CI gate` after `ci.yml:55` | `changes.name == "CI gate"` | accepted |
| `    name : CI gate` after `ci.yml:57` (`runs-on`) | `changes.name == "CI gate"` | accepted |

The whole policy suite with the first line: 256 tests, OK, 2 skipped. That
breaks the clarification's rule that every job's direct name is pinned exactly,
so that no second job can carry the `CI gate` name.

GitHub's own parser is expected to reject a duplicate mapping key. That would
make this input an invalid workflow rather than a passing impostor, which I
could not check hosted. I raise it under the INT's standing ruling that these
policies fail closed whatever GitHub's loader does. This is the same invariant
as pass 1 S2 on a new input, so it keeps the ID.

Suggested fix, inside `assert_f332_job_names`: require every 4-space line in a
job to fullmatch `    [a-z][a-z0-9-]*:( .*)?`, a plain key with no space
before the colon, and refuse a repeated direct key in one job. On the tracked
ci.yml both rules hold today: no non-plain direct key, no repeat. Add the four
lines above as `job_names` mutations.

## Nitpicks

- `scripts/test_sprint_workflow.py:10512-10514`, the following-line rule of the
  name pin has no discriminating mutation. Without it, all five named tests
  still pass, because every plain two-line mutation also changes the first
  line. A pinned first line with a continuation, such as `    name: Docs` then
  `      and more`, which loads as `Docs and more`, would discriminate it. A
  continuation cannot render `CI gate`, so this matters only for the "a renamed
  job needs a deliberate test edit" rule.

## Not found

- **correctness**: the escape rule has no single-quoted counterpart to miss,
  because single quotes have no escapes. A flow-mapping job or a job body at
  another indent drops its pinned entry, so the pin refuses it. A new job,
  named or not, fails coverage first. The bit modes are derived from
  `F332_GATE_CHECKS`, so their order follows the checks.
- **contract**: the changes match the INT clarification. HLD 15 is unchanged
  and still accurate. No new file. Following the clarification, the writer
  used `doc-renamed` and recorded that `workflow-continue-on-error` and
  `job-added-with-name` were already refused on pass 1.
- **panics**: the name pin and the bit modes index bounds-safely.
- **ooxml**: not applicable.
- **tests**: besides the nitpick, removing one of the four bit modes also
  survives the named tests, because the two named cross-wirings do not hit the
  pair that would then collide. My 90-wiring check covers the full design, so
  this is recorded here rather than raised.
- **structure**: one new helper and one new constant, in the file's F-X325
  style.
- **prose**: 0 violations.
