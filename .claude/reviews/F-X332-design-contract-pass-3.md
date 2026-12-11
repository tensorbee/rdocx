# F-X332, design contract, pass 3

**Reviewed**: draft revision 3,
`~/rdocx-temp-custody-20261112/s961-f332-design-1/F-X332-design.md`, sha256
ccc5a6d8d3d228a0e34ffa5a4bc075a8ff0f1cb7810fb1e1f6cd02cb04505214, pinned at
f0ada780. Also reviewed: the `logs/r3/` evidence, the probes `f332r3_alias.py`,
`f332r3_loaders.py` and `f332r3_discriminate.py`, and the prototype diff
`logs/r3/proto-gate.diff` (sha256 f8ff7ea7). The contract shape is
`.claude/commands/design.md`.

**Verdict**: 0 defects, 1 smell, 1 nitpick. Pass 2 D1 and N1 are closed. The
smell is new and sits inside the new flow-collection check.

## How this pass ran

- **Export.** A `git archive f0ada780` export with the r3 diff applied, at
  `/private/tmp/s961-f332-cp3-proto`. Prototype ci.yml 03c6daa5 (unchanged from
  revision 2) and test file cbfef115 equal `logs/r3/proto-files.sha256`.
- **Tools.** A throwaway `git init` index. Policy Python cpython 3.12.13.
  PyYAML 6.0.3 under the system Python 3.14.
- **Not touched.** The `/private/tmp/s961-f320-329-r3-*` directories were left
  alone. My scratch was removed afterwards.

**Reproduced:**
- The whole prototype policy suite ran 256 tests, OK, 2 skipped.
- The scan test has 18 mutations and 4 controls. The other per-test counts are
  unchanged from revision 2 (`logs/r3/subtest-counts.log`).
- The `yaml_block` hunk of the r3 diff is byte-identical to revision 2's. So the
  two recorded differences in `logs/r3/yaml-block-calls.log` still stand: the
  F-X328 `no-default-features` block and the F-X325 `clippy` block, both on
  mutated sources.

## Pass 2 closure

- **D1, closed.**
  - `F332_NODE_PROPERTIES` (prototype `scripts/test_sprint_workflow.py:10811`)
    and `assert_f332_no_node_property` (`:10813-10827`) refuse a node that
    starts with `&`, `*` or `!`. They do this at the key or sequence-entry start,
    at the value start, and inside single-line flow collections. Each kind has
    its own label.
  - My pass 2 input is refused with "F-X332 workflow anchor". That input is
    `NOTE: &k continue-on-error` on the `test` job's checkout step plus
    `*k : true`.
  - The five new mutations each meet their own label (`:10941-10960`).
  - The one-rule-off probe (`logs/r3/discriminate.log`) shows each rule is
    necessary for its own mutation:
    - `alias-without-anchor` passes only with the alias rule off.
    - `anchor-only` passes only with the anchor rule off.
    - `tag-key-step-if` passes only with the tag rule off.
    - `flow-sequence-anchor` passes only with the flow-interior check off.
    - `alias-key-job-continue-on-error` passes only with both the anchor and
      alias rules off.
  - The plain `continue-on-error` control is accepted by the scan, correctly. It
    is refused by the Poppler policy instead.
- **N1, closed.** Plan `:163` now says `explicit-key-spells-step-if` "shows only
  that the rule holds, not that a policy is evaded". The rationale rests on the
  swallow cases and the alias case.

## Defects

None.

## Smells

### S1, the flow-collection interior check misses three legal ways to start a node with a property
Prototype `assert_f332_no_node_property` (`:10813-10827`). Contract: plan `:154`,
"at every node start inside a single-line flow collection, after a bracket, a
comma or `: `, with quoted text blanked first", and `:230`.

The interior check blanks quoted text with a regex, then looks for `[&*!]` after
`^`, `[`, `{`, `,` or `: `. That lexical model does not match YAML flow syntax
in three ways. Each input below is accepted by
`assert_workflow_scalars_close_on_their_line`, and PyYAML loads it as shown:

| Input line | Why the check misses it | PyYAML result |
|---|---|---|
| `a: {"x":*b}` (with `p: &b q` above) | After a quoted key, a flow mapping allows an adjacent value with no space after `:`. The pattern requires `: ` | `{'x': 'q'}`, an alias value |
| `a: [it's, &a x, 'y', z's]` | The apostrophes in the plain scalars `it's` and `z's` are literal. The blanking regex pairs them as quote delimiters and blanks `&a` away. `f332_flow_end` pairs them the same way, so the line also passes the quoting check | an anchored `x` |
| `a: {it's: 1, *k : true, 'q': z's}` (with `p: &k continue-on-error` above) | The same apostrophe pairing hides an alias key inside a flow mapping | key `continue-on-error: true` |
| `a: {? *k : true}` and `a: [? *k : true]` | The explicit-key rule looks only at the line start, and the interior pattern does not see past `? ` | key `cont: true` from an alias |

I found no policy that any of these evades today. The policed mappings,
job-level keys and pinned steps are all written in block form, and their own
pins refuse a flow rewrite. So this is a smell, not a defect.

It does break the plan's statement that the rule is "no node properties at all".
It also leaves the alias case of pass 2 D1 open for any mapping written in flow
form, whatever GitHub's loader does. That runs against the INT ruling to fail
closed.

The ci.yml flow collections are:
- `branches: [main]`
- `needs: [semver-linux, semver-macos, semver-windows]`
- `runs-on: ["${{ inputs.runner_label }}"]`
- the five matrix entries

None of them contains `&`, `*`, `!` or `?`, and none has a plain scalar with a
quote. So an exact fail-closed rule costs nothing. Refuse any `&`, `*`, `!` or
`?` character anywhere in a single-line flow collection's text, quoted parts
included, instead of blanking and pattern-matching. Optionally, also refuse a
`'` or `"` that does not start a node. Add the four rows above as named
mutations.

## Nitpicks

- **N1.** `tagged-quote-swallows-clippy` now depends on the tag rule alone
  (`:10925`). Revision 2 stripped the tag and then found the open quote.
  Revision 3 refuses the tag first and never reaches the quote check, because
  the value starts with `!`. Observed: with the tag rule switched off, the
  tagged swallow (`      - run: !!str "echo` plus `  # "`) is accepted. That is
  fine while tags stay refused. The plan could note that the quoting rule no
  longer sees through tags, so a later relaxation of the tag rule must restore
  the stripping.

## Not found

- **Plain continuation lines.** The scan treats every line as a node start. A
  plain continuation line that begins with a property, a quote or a bracket is
  refused, which is fail-closed. A continuation cannot carry `: `, so it cannot
  smuggle a key. No gap was found.
- **The gate script, job table, mode matrix, `yaml_block` fix, placement in
  `assert_f325_pinned_job`, and Hosted CI.** Unchanged since pass 2 and still
  confirmed. Q-F332-6 stays an open, non-blocking INT confirmation.
- **Pin.** Still valid by content at f0ada780.
