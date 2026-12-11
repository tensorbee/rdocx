# F-X332, design contract, pass 2

**Reviewed**: draft revision 2,
`~/rdocx-temp-custody-20261112/s961-f332-design-1/F-X332-design.md`, sha256
8be476e774138b03d44e820998a4eedef57b3bd04deaf984e063be3bc9013c8d, 369 lines,
pinned at f0ada780. Also reviewed: the `logs/r2/` evidence, the probes
`f332r2_explicit_keys.py` and `f332r2_loaders.py`, and the prototype diff
`logs/r2/proto-gate.diff` (sha256 47a06b31). The contract shape is
`.claude/commands/design.md`.

**Verdict**: 1 defect, 0 smells, 1 nitpick. All pass 1 findings are closed. The
defect is new, in the same hazard class the revision uses to justify refusing
explicit keys.

## How this pass ran

- **Exports.** `git archive f0ada780` exports at
  `/private/tmp/s961-f332-cp2-base` and, with the r2 diff applied,
  `/private/tmp/s961-f332-cp2-proto`. The prototype ci.yml (03c6daa5) and test
  file (2372bfbb) equal `logs/r2/proto-files.sha256`.
- **Tools.** Each export had a throwaway `git init` index. Policy Python was
  cpython 3.12.13. Loader checks used PyYAML 6.0.3 (pure `SafeLoader` and
  `CSafeLoader` on libyaml) under the system Python 3.14, and Ruby Psych on
  libyaml.
- **No hosted calls this pass.**
- **Pin still valid.** Canonical has moved from f0ada780 to 159ecec5.
  `git diff --name-only f0ada780 159ecec5` lists only the F-X330 plan, the
  backlog and the tracker files. ci.yml, the test file and the F-X332 backlog
  text are unchanged, so the f0ada780 pin holds by content.
- All scratch was removed afterwards.

**Reproduced:**
- The whole prototype policy suite ran 256 tests, OK, 2 skipped.
- The per-test subtest counts match `logs/r2/subtest-counts.log`:
  - F-X325: 48 mutations and 5 controls
  - F-X328: 38 mutations and 3 controls
  - the gate test: 25 mutations and 2 controls
  - the scan: 13 mutations and 4 controls
  - the comment-line test: 4 mutations
- `f332_yaml_block_calls.py` on f0ada780 gives 253 tests, 5279 calls (160 on
  ci.yml, 58 on wheels.yml, 5061 other) and exactly the 2 expected differences.
  They are F-X328's `no-default-features` block (14 to 23 lines) and F-X325's
  `clippy` block (14 to 18).
- `f332r2_explicit_keys.py` on the prototype refuses all four explicit-key
  inputs through the scan, the gate assertion and the F-X325 assertion, as in
  `logs/r2/explicit-keys-green.log`.
- `f332r2_loaders.py` reproduces `logs/r2/explicit-keys-loaders.log`.

## Pass 1 closure

- **D1, closed.**
  - The scan refuses any line whose text, after sequence dashes, is `?` or
    starts with `? ` (prototype `scripts/test_sprint_workflow.py:10838-10842`).
  - The four explicit-key mutations discriminate for the scan rule. Revision 1's
    scan and all three assertions accepted them (`logs/r2/explicit-keys-red.log`),
    and revision 2 refuses each one at its opening line.
  - The loader evidence matches the claims: clippy dropped twice, the Pandoc
    gate step dropped (23 of 24 steps), and `if: false` loaded.
  - Refusing explicit keys outright, rather than stripping the indicator, is the
    right call. ci.yml has none, and the swallow class needs no exception.
- **D2, closed.**
  - The re-pin is to f0ada780, with F-X328 integrated at 7f8db145.
  - The scan sits at the tail of `assert_f325_pinned_job` (`:9651`), after the
    "<label> block" comparison. So every F-X325 and F-X328 mutation still meets
    its own label first.
  - The counts and the 2 `yaml_block` differences reproduce exactly.
- **N1, closed.** The dispatch input table matches ci.yml:
  - `source_sha`, `source_ref` and `workflow_sha` are bound in each native job's
    "Bind reviewed dispatch source" step (`ci.yml:1108-1117` and its two
    siblings), and in the owner and F283 pins (`:1068-1070`, `:1425-1426`).
  - `runner_label` and `config_sha` are read only by the owner and F283 jobs.
  - Q-F332-6 states the dispatch reading for the INT to confirm.
- **N2, closed.** Both limits are in Known limits.
- **N3, closed.** The forms are listed under Accepted strictness, each
  fail-closed.

## Defects

### D1, an alias can spell a key that a line policy refuses in plain form, and the scan does not refuse anchors or aliases
Plan `:13`, `:150`, `:217`, `:283` and the HLD 12 sentence at `:329`. Prototype
`assert_workflow_scalars_close_on_their_line` (`:10811-10860`). Existing policy
`assert_poppler_consumers_contract` (`:2591-2619`).

Revision 2 refuses explicit keys because "an explicit key can spell any key
across two lines" that "no line based check reads". Plan `:150` says "the exact
rule that matches them is no explicit keys at all". That rule is not exact. A
YAML alias used as a mapping key spells a key whose text never appears on the
key's line, and the scan strips anchors and tags without refusing them.

Observed on the prototype. I added two lines to the `test` job:
- `        env:` / `          NOTE: &k continue-on-error` on its checkout step
- `    *k : true` as a job-level key after its steps

Results:

| Check | Plain `continue-on-error: true` at the `test` job level | `*k : true` with the anchor above |
|---|---|---|
| `assert_poppler_consumers_contract`, which refuses any `continue-on-error:` line in the five Poppler jobs (`:2610-2615`) | refused | accepted. The text `continue-on-error:` occurs on no line of the job |
| The scan, the gate assertion | accepted | accepted |
| Whole prototype policy suite | 256 tests, FAILED (1, `test_every_poppler_consumer_uses_the_pinned_installer`) | 256 tests, OK, 2 skipped |
| PyYAML pure, PyYAML libyaml, Ruby Psych | `continue-on-error: true` on `test` | `continue-on-error: true` on `test` in all three |

With `continue-on-error: true`, a failing `test` job concludes `success`. The
F-X332 gate then accepts it, which is exactly the invariant this story adds.

Two further alias placements on `hash-harness` load the same way in all three
loaders, and the whole suite accepts them:
- a job-level `continue-on-error`
- a step `if: false` spelled `*k : false`

That job has no policy against either key in plain form, so these two show only
that aliases load as keys, not that they evade a policy.

A tagged key, `!!str if: false`, also loads as `if: false` and passes the suite.
It does not evade substring policies such as the Poppler one, because the key
text stays on the line.

GitHub added YAML anchor and alias support to workflows in 2025, as far as I
know. I did not verify alias keys against GitHub's loader. That is the same
evidence standard as D3 and pass 1 D1, which the plan accepts.

The fix fits the revision's own rule. ci.yml has no anchors, no aliases and no
explicit tags: PyYAML's event stream for the prototype ci.yml shows 0 of each.
So:
- Have the scan refuse an `&` anchor and a `*` alias wherever it already looks
  for a tag or anchor, at the start of a key, value or sequence entry, under a
  label such as "F-X332 workflow anchor or alias: line N".
- Optionally refuse `!` tags in the same place, which would make "no YAML node
  properties at all" the stated exact rule.
- Add a mutation `alias-key-job-continue-on-error` on the `test` job. Its plain
  form is refused by an existing policy, so it is discriminating.
- Restate the rationale at `:150` and `:283`, and the HLD 12 sentence, to
  "no explicit keys, anchors or aliases".

## Smells

None.

## Nitpicks

- **N1, `explicit-key-spells-step-if` sits on an unpoliced step.** Plan `:13`,
  `:150`, `:254`, prototype `:10913`.
  - The mutation adds `? if` / `: false` under "Run public DOCX authoring
    conformance". The only policy on that step is
    `ci.count("python3 scripts/docx_authoring_conformance.py --public") == 1`
    (`:12842-12846`).
  - Observed: a plain `if: false` on that step passes the whole prototype suite
    (256 tests, OK). So the mutation proves the scan rule but not the stated
    hazard, that an explicit key evades a line policy.
  - The hazard is real only where a policy matches the key by line prefix or
    exact line. A substring policy such as the Poppler one still sees
    `? continue-on-error`.
  - Keep the mutation as a scan control of the rule. Rest the rationale on the
    swallow cases and on D1's alias case, which do evade a policy.

## Not found

- **The gate script, the job table and the mode matrix.** Unchanged from
  revision 1, confirmed again by the reproduced suite.
- **Approach 5 edits.** They touch only the two `ci-shallow-comment-between-steps`
  entries, the new F-X325 swallow mutations and the scan call.
  `f325_job_steps` and `assert_f325_workflow_shape` are unchanged.
- **HLD text, consumer map, dependency readiness, checklist.** Consistent with
  f0ada780, apart from the explicit-key wording that D1 widens.
- **Q-F332-6.** Recorded as an open INT confirmation and correctly
  non-blocking. Q-F332-1 to Q-F332-5 carry the pass 1 rulings.
