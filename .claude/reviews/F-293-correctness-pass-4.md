# F-293, correctness, pass 4

**Reviewed**: `sprint/s99` working diff against `790ed214b741d09687c1a56e55901f0ae7bb55dd`. One test file, eight insertions and one deletion, SHA-256 `0317de45dd5debe0cb9775e5079d5e606bf8f8a7508c8d3e3401d1d32122eef5`.
**Reviewer**: Codex, independent review agent.
**Verdict**: PASS for the focused fixture reconciliation. Zero defects, zero smells, zero nitpicks.

## Fixture and historical contract

- F-293 now authors a modern comment graph by default. The old F-X314 fixture globally replaced the comment author's name, including its occurrence in `word/people.xml`. The integrated RED fails during the later addition of a comment with `invalid comment companion XML: ForbiddenLiteralCharacter`, before reaching the historical save assertion. I independently reproduced that failure on the same installed extension. `.claude/plans/F-293-design.md:154`, `crates/rdocx-py/tests/test_core.py:16014`, `/private/tmp/rdocx-s99-final.VTTDES/word-python-int25-focus.log:495`, `/private/tmp/rdocx-s99-final.VTTDES/word-python-artifact.log:1`.
- The fixture still injects the style control. Its subsequent comment-author replacement now uses the existing single-part ZIP helper. I independently compared the XML and relationship parts before and after that operation. Only `word/comments.xml` changed. `word/people.xml` remained byte-identical to the unmodified seed, parsed as XML and retained `SeedAuthor`. The untouched package still round-trips byte for byte, and the valid companion lets the second comment be added. `crates/rdocx-py/tests/test_core.py:12104`, `crates/rdocx-py/tests/test_core.py:16534`, `crates/rdocx-py/tests/test_core.py:16553`.
- I independently reproduced the same exact `PackageError` on two successive `to_bytes()` calls: `OPC package error: /word/comments.xml holds U+0001 at line 1, column 316, a character XML 1.0 cannot carry`. The original test assertions still require the exact error class and path, matching errors from `to_bytes()` and `save()`, and unchanged bytes at the existing destination on each attempt. The integrated GREEN exercised the entire parametrized leg, including those assertions. `crates/rdocx-py/tests/test_core.py:16554`, `crates/rdocx-py/tests/test_core.py:16566`, `/private/tmp/rdocx-s99-final.VTTDES/word-python-int25-fixed.log:2`.

## Scope

The patch passed the whitespace check and only changes the test fixture. The existing pytest-managed destination stays in place and the new helper call operates in memory. The focused pass leaves F-293's broader integrated evidence and any sprint review to their existing gates. No further findings in the fixture, assertion coverage or hygiene. `crates/rdocx-py/tests/test_core.py:12107`, `crates/rdocx-py/tests/test_core.py:16554`, `.claude/plans/F-293-design.md:88`.
