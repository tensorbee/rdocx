# F-X295, CI policy alignment, pass 1

**Reviewed**: the uncommitted `git diff -- scripts/test_sprint_workflow.py` on
`sprint/s96.1` at HEAD 4f2eb0e6, one file, 14 insertions and 5 deletions, diff
sha256 0fed45300ea19f5ed6128160d8dd7a8433561ae09161485a790cb5cf36aa75a8. Read
against `git show fb62fc2f^:.github/workflows/ci.yml`, the same revision of
`scripts/test_sprint_workflow.py`, and the current `.github/workflows/ci.yml`.

**Reviewer**: claude independent microscope subagent

**Verdict**: 2 defects, 1 smell, 1 nitpick. D1 is inside the reviewed mutation
block. D2 is outside the reviewed lines but answers the separate Python 3.14
question.

## Defects

### D1, the test job's default-stack mutation now removes the wrong stack
`scripts/test_sprint_workflow.py:3951`

The mutation is `job.replace('          RUST_MIN_STACK: "8388608"\n', "", 1)`
over the whole `test:` job. Before fb62fc2f the first stack in that job was the
"Run full workspace suite" env (`fb62fc2f^:.github/workflows/ci.yml:400`), so
the mutation was rejected by the workspace env equality at
`scripts/test_sprint_workflow.py:2772`. F-X295 inserted the "Collect exact F295
Native LOCAL members" step ahead of it (`.github/workflows/ci.yml:399`), so the
first stack in the job now belongs to that step. A probe on Python 3.12.13
shows `test-default-stack` is rejected only by the count at
`scripts/test_sprint_workflow.py:2785` (`5 != 6`). The env equality for the
test job's workspace step is no longer exercised by any mutation in
`test_workspace_oracle_jobs_pin_uv_cache_and_stack`. The diff edits this loop,
adds `run_header` scoping to the exit-zero mutation at
`scripts/test_sprint_workflow.py:3958`, and leaves default-stack job scoped.
The pre-F295 intent is lost while the label still reads as preserved. Scoping
the replacement to `test_step`, as exit-zero already is, restores it. A direct
probe that removes the stack from the workspace step itself is still rejected
by the env equality, so the assertion works and only its mutation evidence is
retargeted.

### D2, the catalogue AST hash is computed over a version-unstable dump
`scripts/test_sprint_workflow.py:273`

`f295_catalogue_contract` hashes `ast.dump(tree, include_attributes=False)`.
Python 3.13 changed the `ast.dump` default to omit empty lists and `None`
fields. On 3.14.7 both families hash differently (word `4d1fbec7...`, ppt
`d5243ad4...`), so `test_f295_catalogue_manifest_preserves_original_rows`
errors with `F295 original recipe/helper/protocol AST changed`. This is a
defect rather than an environment constraint to record:

- CI does not pin 3.12 for the job that runs this test. `release-regressions`
  at `.github/workflows/ci.yml:676` runs `python3 -m unittest
  scripts.test_sprint_workflow` (`.github/workflows/ci.yml:682`) on
  `ubuntu-latest` with no `actions/setup-python` step. The 3.12.9 pins at
  `.github/workflows/ci.yml:212`, `:481` and `:961` belong to other jobs.
- The documented gate command is plain `python3 -m unittest
  scripts.test_sprint_workflow` (`.claude/commands/verify.md:154`). On this
  machine `python3` resolves to `/opt/homebrew/bin/python3`, 3.14.7, so the
  gate fails on the default interpreter.
- A version-stable form exists. Passing `show_empty=True` on 3.13 and later
  reproduces both pinned hashes on 3.14.7 (`3d2331ca...` word, `09b7d8c6...`
  ppt), matching 3.12.13 exactly. This was verified in a scratch script that
  did not touch the repository.

The defect predates this diff (F-X295 integration fb62fc2f). It does not block
the diff's own changes, but F-X295 remediation should own it.

## Smells

### S1, the count of 6 includes one stack that nothing pins and nothing consumes
`.github/workflows/ci.yml:399`, `scripts/test_sprint_workflow.py:2785`

The six entries are the test job's Collect step (`ci.yml:399`), workspace step
(`:405`) and animation step (`:422`), the python-bindings embedded Word step
(`:526`), the presentation-fidelity animation step (`:735`) and the msrv
workspace step (`:981`). That matches the file exactly. Before F-X295 all four
counted entries were pinned by location, so `count == 4` also proved that no
workflow-level stack existed. Now the Collect step's stack has no location
assertion anywhere. `assert_f295_provider_ci` checks the stack on the binding
step (`scripts/test_sprint_workflow.py:11166`) but not on the native step
(`scripts/test_sprint_workflow.py:11142` to `:11145`). A probe that deletes the
Collect step's env and adds `RUST_MIN_STACK` under the top-level `env:` passes
`assert_workspace_oracle_environment_contract`,
`assert_native_font_tool_routes` and `assert_f295_provider_ci`. The labelled
global-stack mutations still fail because they add a seventh entry, but the
combined move is accepted. That stack also has no runtime consumer. The
`native` lane builds with `--no-run` and only runs each binary with `--list`
(`scripts/test_sprint_workflow.py:167`, `:210`), so no test thread is spawned.
Either pin it in `assert_f295_provider_ci` or remove it and count 5. Choosing
between them changes `ci.yml` and is outside this diff.

## Nitpicks

- `scripts/test_sprint_workflow.py:5261`, `ci.replace(animation, ..., 1)`
  depends on the test job coming first, because the test and
  presentation-fidelity animation steps are byte-identical (two occurrences).
  It is harmless today since `assert_native_font_tool_routes` pins both. The
  presentation-fidelity stack has never had its own mutation, and that gap
  predates F-X295.

## Not found

- **Run style per job** (`scripts/test_sprint_workflow.py:2768`). The test job
  is `run: |` and msrv is `run: >-`, matching `.github/workflows/ci.yml:406` and
  the msrv step. Either job drifting to the other style is still rejected.
- **Short-circuit protection on the test job's workspace run.**
  `assert_no_success_short_circuit` still runs over the step
  (`scripts/test_sprint_workflow.py:2782`). The wrapper raises on a non-zero
  cargo exit (`scripts/test_sprint_workflow.py:165`) and refuses any argv other
  than the exact unfiltered workspace command (`:181` to `:184`).
  `assert_f295_provider_ci` pins the wrapper call. The `exit-zero` mutation
  changes the input for both jobs and is rejected for both. A literal-block
  `exit 0` line is caught by the same token rule as the folded form was. The
  purely textual check accepts an `echo ` prefix, but it did so before F-X295 as
  well, so that is not a regression.
- **No-op guard** (`scripts/test_sprint_workflow.py:3970`). Every mutation in
  the oracle test changes the input. The `run_header` presence assertion at
  `:3922` makes a header drift fail loudly rather than turn exit-zero into a
  no-op.
- **missing-stack retarget** (`scripts/test_sprint_workflow.py:5261`). The
  pre-F295 `replace(..., 2)` removed the test workspace and test animation
  stacks. Only the animation removal was load-bearing, rejected at
  `scripts/test_sprint_workflow.py:5245`. The new form removes exactly that one
  and is rejected by the same assertion. The intent is preserved and the
  mutation is now more precise.
- **Tests.** The two previously failing tests pass on 3.12.13. The full
  `python3.12 -m unittest scripts.test_sprint_workflow` run reports 251 tests,
  OK, skipped 2.
- **Structure.** No new helper, trait or file. The diff is the smallest
  alignment.

## Not completed

- The pre-diff failure of the two tests at HEAD was not independently
  reproduced. Doing that would have meant changing the working tree. The diff
  logic and the probes are consistent with the reported failure.
- The `python3` that `ubuntu-latest` provides was not checked live. D2 does not
  depend on that. It depends on the job not pinning one.
