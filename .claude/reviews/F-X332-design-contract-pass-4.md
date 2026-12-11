# F-X332, design contract, pass 4

**Reviewed**: draft revision 4,
`~/rdocx-temp-custody-20261112/s961-f332-design-1/F-X332-design.md`, sha256
6bbdef67fd70df84c736ef542f21c4405cda8d340eb1c72775431273c3f4b79b, pinned at
f0ada780. Also reviewed: the `logs/r4/` evidence and the prototype diff
`logs/r4/proto-gate.diff` (sha256 60ba9265).

**Verdict**: 0 defects, 1 smell, 0 nitpicks. Pass 3's S1 and N1 are closed. One
gap remains in the stated rule for flow collections. Under the weighting asked
for on this fourth pass, it breaks the plan's own stated rule, though it evades
no policy today.

## How this pass ran

- **Export.** A `git archive f0ada780` export with the r4 diff applied, at
  `/private/tmp/s961-f332-cp4-proto`. Prototype ci.yml 03c6daa5 and test file
  52350cbf equal `logs/r4/proto-files.sha256`.
- **Tools.** A throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14.
- **Not touched.** The `/private/tmp/s961-f320-329-*` directories were left
  alone. My scratch was removed afterwards.

**Reproduced:**
- The whole prototype policy suite ran 256 tests, OK, 2 skipped.
- The scan test has 24 mutations and 4 controls, and every other count is
  unchanged (`logs/r4/subtest-counts.log`).

## Pass 3 closure

- **S1, closed.**
  - Inside a `[` or `{` collection, `assert_f332_no_node_property` (prototype
    `scripts/test_sprint_workflow.py:10841`) now refuses any `&`, `*`, `!` or
    `?`, quoted parts included. `F332_NODE_PROPERTIES` (`:10839`) gives each its
    own label.
  - All four shapes from my pass 3 table are now named mutations and are
    refused: the adjacent `{"x":*b}`, the apostrophe-hidden anchor and alias
    key, and both explicit-key-in-flow forms.
  - The one-rule-off probe (`logs/r4/discriminate.log`) ties each to its rule.
- **The extra gap the drafter found, closed.** `flow-apostrophe-hides-spanning-quote`
  is a real member of the swallow class. `f332_flow_end` (`:10785-10837`) now
  opens a quote only at a node start and refuses any other quote. I checked
  that pairing against YAML for single-line collections:
  - after `[`, `{` and `,`
  - after `:` plus a space
  - after a JSON-like quoted or bracketed key's adjacent `:`
  - doubled `''` and `\` escapes

  Where YAML would read a quote as plain text, for example in `{a:"b"}` or
  `[it 's']`, the function refuses, which fails closed. I found no case where it
  opens a quote that YAML does not.
- **N1, closed.** The plan records that `tagged-quote-swallows-clippy` rests on
  the tag rule alone, and that relaxing the tag rule must restore tag stripping.
  `discriminate.log` shows it.
- **The cron scope cut is correct.** Outside a collection, the only node starts
  on a line are the key start and the value start, after any `- `. Both are
  checked for `&`, `*` and `!` at their first character. A `*` inside a quoted
  scalar outside a collection, as in `"0 6 * * 1"`, is content and can never be
  a node property. The in-collection check covers quoted parts only because
  quote pairing was the ambiguity, and that is now settled.

## Defects

None.

## Smells

### S1, a comment inside a single-line flow collection hides its real close, so a spanning collection can still look closed
Prototype `f332_flow_end` (`:10785-10837`). Contract: plan `:14`, "its pairing
is YAML's and a spanning collection always fails closed", and `:164`, "That
keeps the pairing exactly YAML's, so a collection that spans lines can never look
closed".

In YAML, `#` preceded by white space starts a comment inside a flow collection
too. Everything after it on the line, a closing bracket included, is comment.
`f332_flow_end` treats `#` as an ordinary plain character, so it still counts a
`]` or `}` after the comment as the close.

Observed:
- `  env: {A: b, # }` followed by `    C: d,`, `    E: f` and `    }`
- `  needs: [a, b, # ]` followed by `    c` and `    ]`

Both are accepted by `assert_workflow_scalars_close_on_their_line`. PyYAML pure
and on libyaml load them as one mapping `{'A': 'b', 'C': 'd', 'E': 'f'}` and one
sequence `['a', 'b', 'c']` spanning four lines.

I found no policy this evades today:
- A block sequence entry (`- `) or a block scalar indicator inside the spanned
  region is a YAML error. So such a collection cannot swallow steps, or the
  `run: |` and `run: >-` content that policies pin.
- The policed headers (`    env:`, `needs:` in the gate) are pinned exactly.
- The plain `key: value` lines it can absorb remain visible to line checks.

So this is a smell, not a defect. It does falsify the plan's stated rule,
because a collection that spans lines can look closed.

The fix is one line. In `f332_flow_end`, return None (refused as "F-X332
workflow quoting") for a `#` outside a quoted scalar that follows a space or a
node start. The eight ci.yml collections (`logs/r4/ci-flow-collections.log`)
contain no `#`, so it costs nothing. Add a named mutation, for example
`flow-comment-hides-close`.

## Nitpicks

None.

## Not found

- **Explicit key at a value start.** `key: ? x` is accepted by the scan, but both
  PyYAML loaders refuse it ("mapping keys are not allowed"). It fails closed at
  load, so no finding.
- **Plain continuation lines.** Unchanged from pass 3: they cannot carry `: `,
  and a continuation starting with a property or quote is refused.
- **The gate script, job table, mode matrix, `yaml_block` fix, F-X325 and
  F-X328 edits, Hosted CI and Q-F332-6.** Unchanged since pass 2 and still
  confirmed.
- **Pin.** f0ada780 still holds by content.
