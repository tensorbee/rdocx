# F-X332, design contract, pass 5

**Reviewed**: draft revision 5,
`~/rdocx-temp-custody-20261112/s961-f332-design-1/F-X332-design.md`, sha256
fa9ad609a58b5a22655f179568b708ac699596e83c450d74b7268c480f7f9ca0, pinned at
f0ada780. It was compared against revision 4 (`F-X332-design.rev4.md`, sha256
6bbdef67). The prototype diff `logs/r5/proto-gate.diff` (sha256 e892c9ee) was
compared against `logs/r4/proto-gate.diff` (sha256 60ba9265). This is a narrow
confirmation pass.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass 4's S1 is closed. Nothing
else changed. From the contract side, the plan is ready for approval.

## How this pass ran

- **Export.** A `git archive f0ada780` export with the r5 diff applied, at
  `/private/tmp/s961-f332-cp5-proto`. Prototype ci.yml 03c6daa5 and test file
  7a01b8a9 equal `logs/r5/proto-files.sha256`.
- **Tools.** A throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14.
- **Not touched.** The `/private/tmp/s961-f320-329-*` directories were left
  alone. My scratch was removed afterwards.

**Reproduced:**
- The whole prototype policy suite ran 256 tests, OK, 2 skipped.
- The scan test has 26 mutations and 4 controls. The other counts are unchanged:
  - the gate test: 25 mutations and 2 controls
  - F-X325: 48 mutations and 5 controls
  - F-X328: 38 mutations and 3 controls
  - the comment-line test: 4 mutations

## What changed

**Plan diff, revision 4 to 5.** Only these change:
- the revision header and a new pass 4 table row
- the pass 3 S1-spanning row wording
- the evidence list
- the two Approach 3 bullets
- the scan count in Approach 4 and the count note
- the behavior contract row
- A5, A6 and T7
- the Accepted strictness bullet

The gate script, job list, `yaml_block` fix, F-X325 and F-X328 edits, Hosted CI
and the open questions are untouched.

**Prototype diff, r4 to r5.** Only these change:
- `F332_NODE_PROPERTIES` gains `"#": "flow comment"`
  (`scripts/test_sprint_workflow.py:10839-10845`)
- the flow pattern in `assert_f332_no_node_property` becomes `[&*!?#]`
  (`:10847`), with its docstring
- one label local
- the two mutations `flow-comment-hides-close-mapping` and
  `flow-comment-hides-close-sequence` (`:11016-11034`)

ci.yml is byte-identical (03c6daa5), and `f332_flow_end` is unchanged.

## Pass 4 closure

- **S1, closed.** Both of my pass 4 inputs are refused with "F-X332 workflow
  flow comment":
  - `env: {A: b, # }` spanning to a later `}`
  - `needs: [a, b, # ]` spanning to a later `]`

  `logs/r5/discriminate.log` shows each new mutation passes only with the
  flow-comment rule, or the whole flow-interior check, switched off.
  `logs/r5/comment-loaders.log` shows both PyYAML loaders read them as spanning
  collections.
- **The reworded claim is exact for single-line flow collections.** Plan `:170`
  and the pass 3 table row now say: a single-line flow collection may hold no
  quote except at a node start, and none of `&`, `*`, `!`, `?` and `#`, so its
  first unquoted close is YAML's close. I checked the remaining ways YAML's close
  could differ from the counted one:
  - Brackets and commas cannot occur in a plain scalar inside a flow collection,
    because they are flow indicators.
  - A quote that is not at a node start is refused.
  - Quote escapes are honoured. `["x\\", y]` closes where PyYAML closes it.
  - A comment needs `#`, which is now refused.
  - A bracket inside a quoted scalar is skipped. `{"k": "v]", w: z}` closes where
    PyYAML closes it.
- **The `[main] # note` allowance cannot reopen the hidden close.** The check
  runs on `text[:end]`, everything up to the counted close. By the rule above,
  that counted close is YAML's close, so any `#` that could hide a close lies
  inside the checked span. Observed:
  - `[main] # note` and `[main] # ]` are accepted, and PyYAML loads both as
    `['main']`, the same as the control.
  - The same spanning shape behind a quoted key (`"k": [x, # ]`), after a
    sequence dash (`- [x, # ]`) and after a nested close (`[[x], # ]`) is
    refused with the flow-comment label.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- **Pin.** Still valid by content at f0ada780.
- **Areas this revision does not touch.** All confirmed in passes 1 to 4:
  - the gate script, the job table and the mode matrix
  - the `yaml_block` fix and its 2 recorded differences
  - the scan placement in `assert_f325_pinned_job`
  - Hosted CI and Q-F332-6, which stays an open, non-blocking INT confirmation
