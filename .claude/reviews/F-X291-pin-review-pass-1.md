# F-X291, stale pin repair, pass 1

**Reviewed**: the uncommitted working diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x291-claude`, branch `work/f-x291-claude`, HEAD and Base `3037ad04fbc5f3610dfffd31116c6cea383426ef`. One file, `crates/rdocx/tests/regression_test.rs`, +14 -7, inside `compare_producer_noise::the_space_flag_is_content_only_at_a_text_edge`. The live `git diff` is byte identical to the frozen copy `F-X291-stale-pin.diff`, sha256 `7fc67b1591aa806b516cb35fe04c87693db810e2493bf77d425b75a472ef1f19`. The live file hashes to `0077ab94af5eb19a1604589e7ac6e70db8f8b318716bef9e4b6ff6ee426ce0f6`, equal to `green_file_sha256` and `logs/restored-file.sha256`. `git status --porcelain --untracked-files=all` lists only that file. Nothing was built for this review.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Contract read

- `.claude/plans/F-X291-design.md:32`, compact Word lets adjacent Equal groups form maximal compatible text stretches when action, shell segment, physical owner, RPr and typed ordinal match and scalar ranges are adjacent.
- `.claude/plans/F-X291-design.md:33`, joined CT_Text preserve-space is the source Text flag OR `has_edge_whitespace(joined_text)`.
- `.claude/plans/F-X291-design.md:59`, compact false keeps Character at Unicode-scalar granularity.
- `.claude/plans/F-X291-design.md:106`, A291-1, one deletion and one insertion, each a whole selected text leaf, with surrounding compatible stretches compacted.
- `docs/sprints/CURRENT_SPRINT.md:302-304`, the repair updates only the Word granularity expectation, no product source, obligation or acceptance row.
- Bisect record `s961-fail19-1/RESULT.json`, first failure `d0420652`, last pass `eb980e94`, class a, Character unaffected per the Character-first probe in `logs/probe-78a3c9dc/4-regression.log:6-7`.

## Check 1, the Word expectation is what the plan requires

`crates/rdocx/tests/regression_test.rs:41476`

Derived from the plan independently of the code, for `<w:t>two words</w:t>` to `<w:t>two wordy</w:t>` under Word.

- `two` and the following space are both Equal, from the one input run and the one `w:t` slot, with adjacent scalar ranges and no RPr. Line 32 therefore joins them into one leaf `two `.
- The source `w:t` carries no flag, and `two ` ends in whitespace. Line 33 gives `xml:space="preserve"`. Dropping the flag would let the space collapse, which the original intent of the test forbids.
- The space is Equal, so it belongs to the compact leaf and not to the deletion. A deletion of ` words` would be wrong.
- `words` and `wordy` share the prefix `word`. Word granularity matches logical words, and A291-1 requires each changed word to be one whole selected leaf, exactly as `thirty` and `sixty` share the suffix `ty` there. So the expectation is `<w:delText>words</w:delText>` and `<w:t>wordy</w:t>`, neither flagged, since neither source flag is set and neither has edge whitespace.
- Equal and changed groups have different actions, so the `two ` run stays outside the `w:del` wrapper (line 32, "same action").
- Revision ids `0` and `1`, author `R` and `{TIMESTAMP}` follow the existing deterministic allocator. The same module already pins `w:id="0" w:author="R"` elsewhere, so this is not a new kind of pin.

The pinned paragraph equals the bisect actual and the RED actual byte for byte. I checked `logs/1-red.log` against `s961-fail19-1/logs/d0420652/4-regression.log` (panic bodies identical) and the expected needle, with `{TIMESTAMP}` expanded to `2026-09-27T12:00:00Z` from `regression_test.rs:40994`, occurs exactly once in that body. The expectation matches what the code produces, but it was confirmed against the plan clauses above and not taken from the code alone.

## Check 2, strictness and unchanged paths

`crates/rdocx/tests/regression_test.rs:41493-41495`

- `assert_eq!(kinds, changed, ...)` and `!tracked.contains("<w:t> </w:t>")` are unchanged and still run for both granularities.
- The Word needle starts with `<w:p>` and ends with `</w:p>`. Paragraphs do not nest here and `<w:p>` cannot match `<w:pPr>`, so a hit must be one entire paragraph. With only `Paragraph 1.` beside it, `contains` is effectively exact equality on the compared paragraph. That pins leaf partition, flag, run boundaries, wrapper order, ids and payloads. The old Word check pinned one leaf only. The lone-space property it encoded is retired by design (plan line 32), and its intent, that the split space still reads as a space, survives as the flag on `two `.
- The Character expectation at `regression_test.rs:41480-41481` is the old string `<w:t xml:space="preserve"> </w:t>`, iteration order Word then Character is kept, and the inputs and options at `regression_test.rs:41483-41490` are unchanged. A Character run that compacted by mistake would lose the lone leaf and fail, so the A291-5 guard is not weakened.
- The four-option case matrix above, `regression_test.rs:41441-41466`, is untouched.
- The only other textual change is the failure message, now `"{granularity:?}: {tracked}"`, which adds information.

## Check 3, the controls discriminate

- RED, unchanged Base, `logs/1-red.log`, exit 101 at the old assertion, Base line 41485. That is the genuine historical RED of the stale pin on the integrated F-X291 source, not a source counterfactual.
- GREEN, `logs/2-green.log`, exit 0.
- Probe `logs/control-probe.diff` overrides only the Word expectation from `F291_CONTROL` and prints the value used. c0 unset passes, so the probe itself is inert.
- c1 lone space, c2 flag dropped, c3 space moved into the deletion, c4 pre-compaction split leaves `two` plus lone space. Each log prints the exact control string and fails at line 41500, which is the redline assertion under the probe, not an earlier one. Each names a plausible wrong behaviour: the pre-F-X291 shape (c1, c4), a lost preserve flag (c2) and a wrong Equal-versus-changed partition (c3).
- Because the needle is a whole paragraph, mismatch is symmetric. An actual output in any of the c1 to c4 shapes against the real expectation would also fail, so mutating the expectation is a valid stand-in for mutating the output.
- c5 passes with the exact expectation through the probe path. The probe was removed and the file restored to the GREEN hash.

## Check 4, nothing else changed

The diff touches one file and one test. No product source, no fixture, no other test. Scoped suites pass: `logs/4-regression-scoped.log` 33 passed including all 9 `compare_producer_noise` tests, `logs/5-lib-scoped.log` 37 passed including the F-X291 issue446 tests and the plan's Character and whitespace-edge controls. `logs/6-fmt.log` and `logs/7-clippy.log` exit 0. These were read as recorded, not rerun.

## Defects

None.

## Smells

None.

## Nitpicks

- `RUNS.json:63-67`, c5 records no command line or control value, and a passing libtest run captures the probe's `eprintln`, so `logs/3-control-c5-exact-via-env.log` cannot show which string was supplied. GREEN already proves the exact expectation passes, so nothing rests on c5 alone.

## Not found

- correctness: no finding. The format string has no braces other than `{TIMESTAMP}`, both arms are `String` and `contains(&redline)` takes the needle by reference.
- contract: no finding. The Word expectation follows plan lines 32, 33 and 106 and the Character expectation follows line 59. The diff stays inside the CURRENT_SPRINT scope.
- panics: not applicable, test-only change with no new indexing or unwrap.
- ooxml: no finding. `xml:space="preserve"` is on the one leaf with edge whitespace and absent where the source has no flag and no edge whitespace. `w:del` precedes `w:ins` as before.
- tests: no finding beyond the nitpick. RED, GREEN and four failing controls discriminate the plan-required shape.
- structure: no finding. No new helper, module, file or binary.
- Out of scope and not weakened: the Character needle stays a single-leaf substring, as before this diff.
