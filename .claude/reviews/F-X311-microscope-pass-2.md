# F-X311, microscope, pass 2

**Reviewed**: `git diff 882222d0` in worker `rdocx-s961-f-x311-claude` (branch `work/f-x311-claude`), uncommitted, sha256 e9dd734cbb19ef8fdd8b2c06d650d4367a7349a881ae35e94678d4cb517415e9, equal to `/private/tmp/s961-f311-impl-1/F-X311.patch`. Compared with the pass 1 patch `F-X311.patch.r1` (aecce4fa). Contract: the worker plan (sha256 6e0834a8) as amended by the canonical HLD 10 clarification 5173f2b2 (`git show 5173f2b2:.claude/plans/F-X311-design.md`, sha256 312f3681, a one-line change to the HLD impact bullet at line 287).
**Reviewer**: claude, independent of the author. No build or test was run.
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pass 1 findings

| ID | Status | Evidence |
|---|---|---|
| S1, literal U+FFFE, U+FFFF and U+FFFD in the Python samples | Closed | `crates/rdocx-py/tests/test_core.py:14819-14820` now read `"https://example.com/￾"` and `"...￿"`, `:14829` reads `"...�"`, and `:15013` reads `href="https://example.com/￿"`. `LC_ALL=C grep -n '[^ -~]'` finds no non-ASCII byte in `:14808-15030`, and no added line of the diff holds one |
| N1, HLD 10 "at checked publication" | Closed | `docs/hld/10-bindings-spec.md:1823-1827` now names each route's refusal point. See below |

## Scope of change since pass 1

`diff F-X311.patch.r1 F-X311.patch` shows only two changes:
- the four escaped sample lines in `test_core.py`
- the HLD 10 hunk, whose replacement sentence grows the hunk from 12 to 13 added lines

The blob ids change only for those two files. `crates/rdocx/src/document.rs` (8d8c423c), `crates/rdocx-py/src/paragraph.rs` (3afdb417), HLD 04 (a3f3d190), HLD 14 (12f847f1) and `Cargo.lock` (6628a538) equal the pass 1 hashes and the fixed-wheel key files in `RUNS.json`. `git status` lists the same six modified files.

## AST equivalence

I checked this myself rather than relying on `LITERAL_ESCAPE_EQUIVALENCE.json`. I parsed the recorded test file (`/private/tmp/s961-f311-impl-1/base-py/crates/rdocx-py/tests/test_core.py`, sha256 5a95444b, the bytes every RED, GREEN and mutant run used) and the current worker file (5c937208) with `ast.parse`. The `ast.dump` of the two whole modules is identical. Both files have 23929 lines. A line diff shows exactly the four expected pairs, each a literal character replaced by its `\uXXXX` escape. The Python values are therefore identical, so the recorded runs bind the current test without a rebuild. The JSON agrees: per-node dumps are equal for all ten F-X311 names.

## HLD 10 sentence against source

The new text at `docs/hld/10-bindings-spec.md:1823-1827` equals, after whitespace normalization, the quoted sentence of plan 5173f2b2 line 287. Each refusal point is true to source:
- **Table-cell links, inside their checked edit.** The binding stages the unchecked relationship (`crates/rdocx-py/src/paragraph.rs:614`), then `location.edit` (`:634-636`) reaches `edit_cell_paragraph`. The hyperlink fragment carries a relationship id, so local qualification returns false (`crates/rdocx/src/document.rs:38804-38809`). `replace_story_content` (`:38839`) then refuses through `prepare_and_reopen_staged` (`:36854`). This comes after the tooltip check in the edit callback, which matches the recorded order.
- **Related-story links, when their story relationship is staged.** `add_hyperlink_relationship_to_story` (`paragraph.rs:611`) refuses at `prepare_and_reopen_staged` (`document.rs:35959`), before `location.edit`.
- **`Document.add_hyperlink_to_story`, in its staged package check.** `prepare_staged_package` and `reopen_prepared_staged` (`document.rs:35916-35917`).
- **`Document.set_hyperlink_url`, in its staged package check.** `prepare_and_reopen_staged` in `edit_story_hyperlink` (`document.rs:39093`).
- **"Each before publication with `PackageError` naming the relationship part, line and column."** None of these reaches `prepare_word_revision`. The class and message family are what A4 and A5 pin.

The worker's progress record (`.claude/scratch/F-X311-progress.md`, "Nitpick, deviation for INT confirmation") cites these same points, and each citation checks out.

**Consistency with the F-X310 neighbour** at `:1819-1820` ("Table-cell and related-story appends already refuse inside their checked edit"). That sentence is about appended text, which on the Related route is refused by the edit's `replace_story_content`. The new sentence is about the URL, which on the Related route is refused earlier, at relationship staging. Both statements hold for their own value, and the Cell wording is now identical. The two sentences no longer contradict each other.

## Not found

- `correctness`, `contract`, `panics`, `ooxml`, `tests` and `structure`: nothing new. The product source, the Native tests and HLD 04 and 14 are byte-identical to pass 1, so the pass 1 conformance, discrimination, provenance and A9 findings stand unchanged.
- Final-sprint gates remain pending as recorded: the `/verify --full` packaging dry run, WASM, workspace docs, the full installed Python suite, workspace tests and the hash harness.
