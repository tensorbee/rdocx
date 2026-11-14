# F-X335, design contract, pass 4

**Reviewed**: `~/rdocx-temp-custody-20261112/s961-f335-design-1/F-X335-design.md`, revision 4, status draft, sha256 80237d84, confirmed before any run. Also reviewed:
- its full diff against `F-X335-design.rev3.md` (sha256 debcd487, also confirmed)
- the revision 4 test text `r4/probes/body-test-block.rs` (abe3cec8) and `r4/probes/f335-body-test.diff` (793885c1), both matching `r4/logs/artifact-sha256.txt`
- the backlog at canonical 24ad2986

This is a short pass on a plan-text revision with one new test leg and no product change.

**Verdict**: 0 defects, 0 smells, 1 nitpick

## How this pass ran

Two scratch exports of 24ad2986 were made with `git archive` under `/private/tmp/s961-f335-c4-*`, each with its own `CARGO_TARGET_DIR`. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`.

- **Fix export.** Revision 3's product and `lib.rs` diffs, then revision 4's body test diff, all applied with `patch`. The three sources hash to `markdown.rs` 07ccb427, `lib.rs` ca7f8bc9 and `regression_test.rs` d8429930, exactly `r4/logs/fix-sources.sha256`.
- **Predecessor export.** Revision 4's body test diff only, with the moved regression line set back to `**left****field****right**`. Its sources hash to cba56df8, e0a6c16c and 20f17a0f, exactly `r4/logs/pred-sources.sha256`.

Between 9eeeec64 and 24ad2986, no file under `crates` or `docs/hld/10-bindings-spec.md` changed. Only the backlog and sprint files did.

## Results

| Claim | Plan | This pass |
|---|---|---|
| `markdown.rs` | still 07ccb427, no product change | 07ccb427 |
| Fixed body test | 6 passed with A12's import pin | 6 passed |
| Predecessor body test | 5 passed, 1 failed, 2457 of 9284 lose emphasis | 5 passed, 1 failed, 2457 of 9284 lose emphasis, first `**x****b**` |

## The finding answers

**S1, the import trade.**
- The Semver sentence and the new Evidence method paragraph state the trade.
- They quote pass 3's space l measurement correctly:
  - 30,948 cases where revision 3 writes inline HTML and revision 2 wrote none
  - 13,404 of those that read correctly under pulldown-cmark
  - K15 avoiding HTML in 4,304 cases and adding it in 4,392
- The A12 row and the body test leg assert what they claim:
  - The paragraph (bold italic `a`, an empty hyperlink, bold `a`, plain `a`) is a case in the reading check, with marks both, bold and none.
  - `***a***<strong>a</strong>a` is in the exact-form list.
  - `Document::from_markdown` of that string is checked twice: the bold text must equal `a`, and exactly two `dropped raw Markdown HTML` diagnostics must be recorded.
- **How A12 behaves on the predecessor.** The predecessor reads this paragraph correctly, so its failure count stays 2457 while the case count rises from 9283 to 9284. The predecessor stays RED through the other cases, before the exact-form check is reached.
- **What A12's two halves pin.** The import half pins importer behaviour, which this story does not change. The exact-form half pins the writer. So a writer change to this shape fails A12 in any build that passes the reading check, which is how A12 is meant to work.
- **Q-F335-7.** It records the INT's acceptance. F-X344 exists at 24ad2986 as "Import the inline HTML emphasis that Markdown conversion writes", depends on F-X335, and names this exact shape.

**N1, the mutant row.** The Test plan row now reads "K14 to K16 RED, K15 on the exact forms", matching the Test matrix.

**N2, the out-of-scope findings.**
- F-X345, "Write ruby text in Markdown conversion", exists at 24ad2986 and depends on F-X337.
- The empty code-styled run is folded into F-X337 by that story's own design. Q-F337-1 is in `~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:50`, and that design's examples table, lines 27-28, has the empty-code cases. The Omitted axes sentence is accurate.

**N3, the pin.** The Pin now names F-X329's `document.rs`, `field.rs`, `template.rs` and `integration_test.rs` changes as off the Markdown path, and adds the revision 4 base 24ad2986.

**Nothing else moved.** Every hunk of the revision 3 to 4 diff is one of these:
- the header and finding table
- the four answers above
- the 9283 to 9284 case counts and their log paths
- the A7 and A12 rows
- the test file hashes
- the fmt and clippy rerun note
- the timing sentence
- the Q-F335-7 row

No approach rule, behaviour contract, mutant result or evidence count outside those changed.

## Defects

None.

## Smells

None.

## Nitpicks

- `docs/hld/14-development-backlog.md:9628` at 24ad2986, outside this plan. The F-X337 backlog entry still describes only adjacent code runs. The empty code run reached F-X337 through its design's Q-F337-1, not through the backlog text. The plan's Omitted axes sentence is correct, but the INT may want F-X337's entry widened at its approval, as was done for F-X330 and F-X335, so the backlog names everything the story fixes.
