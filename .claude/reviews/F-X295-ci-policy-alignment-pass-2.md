# F-X295, CI policy alignment, pass 2

**Reviewed**: revision 2 of the uncommitted `git diff --
scripts/test_sprint_workflow.py` on `sprint/s96.1` at HEAD 4f2eb0e6, one file,
22 insertions and 8 deletions, diff sha256
bb6c3e3e9532a5f91bc14b0621f4af2e9e7e2f4d9e2af432918e1007a063290a. It matches
the saved `f295-policy-align-v2.diff` byte for byte.

**Reviewer**: claude independent microscope subagent

**Verdict**: 0 defects, 0 smells, 2 nitpicks. All pass 1 defects and smells are
closed.

## Pass 1 status

- **D1, closed.** `scripts/test_sprint_workflow.py:3955` now scopes
  default-stack to `test_step`. A probe on 3.12.13 and on 3.14.7 shows that the
  `test` and `msrv` mutations are both rejected by the workspace env tuple
  check at `scripts/test_sprint_workflow.py:2779` (`Tuples differ`). They are
  not rejected by the count.
- **D2, closed.** `scripts/test_sprint_workflow.py:275` passes
  `show_empty=True` on 3.13 and later. Both families validate on 3.12.13 and on
  3.14.7 (252 and 248 keys). Inserting `pass` inside each catalogue envelope is
  still rejected with `F295 original recipe/helper/protocol AST changed` on
  both interpreters, so the guard still discriminates. The other `ast.dump`
  uses are version-stable. `scripts/benchmark_f283.py:230` compares two dumps
  from one interpreter. `crates/rdocx-py/tests/test_core.py:23244` is compared
  at `:23270` against a report produced in the same run.
- **S1, closed.** `scripts/test_sprint_workflow.py:11147` pins the Collect
  step's env to exactly `('RUST_MIN_STACK: "8388608"',)`. Moving that stack to
  the top-level `env:` is now rejected by `assert_f295_provider_ci`
  (`0 != 1 :         env:`). Removing it outright is rejected by both the count
  and the pin. All six counted entries are again pinned by location. The
  decision to keep a stack that the `native` lane does not consume at runtime
  is recorded by the coordinator. It is not a defect.
- **N1, open by choice.** `scripts/test_sprint_workflow.py:5265` still relies on
  the test job's animation step being first among two byte-identical steps. It
  is harmless because both are pinned at `scripts/test_sprint_workflow.py:5249`.

## Defects

None.

## Smells

None.

## Nitpicks

- `scripts/test_sprint_workflow.py:11224`, the new Collect env pin at `:11147`
  has no mutation in the `assert_f295_provider_ci` mutation list. The S1
  combination (Collect stack moved to the global env) is rejected today only
  because of that line, and no recorded mutation would fail if it were
  deleted. A probe outside the repository showed the rejection. Adding one
  entry to the list would make the suite prove it.
- `scripts/test_sprint_workflow.py:5265`, N1 above, carried forward unchanged.

## Not found

- **Correctness.** `sys` is imported at module level
  (`scripts/test_sprint_workflow.py:13`). The `show_empty` keyword is only
  passed where it exists, so 3.12 and earlier keep the original call.
- **Mutation integrity.** The no-op guard at
  `scripts/test_sprint_workflow.py:3974` holds for every oracle mutation. The
  exit-zero and missing-stack mutations are unchanged from pass 1 and still
  reject for the reasons recorded there.
- **Tests.** `python3.14 -m unittest scripts.test_sprint_workflow` reports 251
  tests, OK, skipped 2, matching the coordinator's 3.12.13 result. The two
  pass 1 probe scripts were rerun against revision 2.
- **Structure.** No new helper, trait or file. The change stays within one
  test module.

## Not completed

- The 3.12.13 full suite run was not repeated for revision 2. The targeted
  probes and the coordinator's run cover it.
