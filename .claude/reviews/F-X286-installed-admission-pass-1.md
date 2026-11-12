# F-X286, installed-admission, pass 1

**Reviewed**: `/private/tmp/s961-f286-installed-preparation-1/`, every member hashed by this reviewer.

| File | SHA256 | Bytes |
|---|---|---|
| run-installed.py | `811c8804795677d666d8dc3d842f7d38204d8c7464c94f3bc0233e51abf707fb` | 49443 |
| installed_child.py | `6269709673a46b98c7f13e9003302bc292ff54816b83d58066ceea916681b2b0` | 8889 |
| MANIFEST.json | `5c25a858eb0c5a048d47b83addbfb9311b58666ef3ea71882e533f1864d71bbd` | 1706 |
| SOURCE.json | `fd975a92faa46079bd14c72890a263365701fc6d46e00b3bd09bf745c506015c` | 736018 |
| RED_SOURCE.json | `f9f01a2c3c35c278e123210b7eed69efa35d212b3bfbbcf7f804f2efac089da2` | 736018 |
| RED_paragraph.rs | `6c3d87fe7482c9a1de35146aa6bffac21b06d1fd99993b3d95f76cbd336bb4f1` | 45766 |
| TEST_DEPENDENCY_POLICY.json | `79c7e00ee23e08bccb31ff88d26d7468a73e978ccdd982ceb5742166c845165b` | 63513 |
| PYTEST_TOOL_POLICY.json | `d0791749ad14a84fe519d430a04e7e814b0a75b314de60e787876c627548560e` | 69288 |
| INPUTS.json | `6444d1af9254d0ecf14848e2f7ac0aa40a171e89367635ecd80edc68777ffc0b` | 16866 |
| HANDOFF.md | `00fe05f89f82eb139b1f2e5682e94ce8ef93fdc4c226920a1b2014630cf6bda6` | 12814 |
| CONTROLLER_FROM_F289_PREP5.diff | `8f6df9f92ecab78683a2de96bbe7d52a576e4197b987c208ce0ab8afab5d5061` | 77745 |
| CHILD_FROM_F289_PREP5.diff | `8727413c99ad2a0c8369dcc22b16562d76a36f82629828052e3b27669f745827` | 18008 |
| prepare_packet.py | `378c0e809f0f867c10dac21520af4e3c19a1206b25e6627e520e4496a7e275fe` | 15350 |

Baseline is the reviewed F-X289 preparation 5: run-public.py `8269d425...` and installed_child.py `884660d9...`. Also read: the worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x286-claude` carrier (`crates/rdocx-py/tests/test_core.py`, `d10bb61f...`) and `crates/rdocx-py/pyproject.toml` (`3d490403...`), the slice review `/private/tmp/s961-f286-slice-review-1/.claude/reviews/F-X286-related-slice-pass-1.md`, the canonical plan `.claude/plans/F-X286-design.md` `f40836f2...` (lines 612-640), the F295 inventory `INSTALLED_AUTHENTICATION-reference-word.json` `599f473a...`, and the four uv cache archives.
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Defects

0 found.

## Smells

0 found.

## Nitpicks

### N1, the HANDOFF cites the wrong lines for the StaleElementError check

`/private/tmp/s961-f286-installed-preparation-1/HANDOFF.md:89`
`/private/tmp/s961-f286-installed-preparation-1/HANDOFF.md:152`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x286-claude/crates/rdocx-py/tests/test_core.py:23408`

The HANDOFF places the StaleElementError check at 23403 to 23404. In the bound carrier, 23403 is `assert document.tables[0].cell(0, 1).text == "second cell"` and 23404 is the `paragraph.text = ...` setter. The `pytest.raises(rdocx.StaleElementError, match="Paragraph.text")` block is at 23408-23409. That agrees with the slice review's 23409 shifted down one line by the same blank-line fix the HANDOFF uses to explain 23420 becoming 23419. Only the prose is wrong. The predicate binds line 23419 and its text, not 23403.

### N2, the provenance stdlib prefix also admits the base interpreter's site-packages

`/private/tmp/s961-f286-installed-preparation-1/installed_child.py:51`
`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:652`

`stdlib` is `<uv cpython>/lib/python3.12`, and line 51 accepts any module file under it. That includes `lib/python3.12/site-packages`, which today holds `pip` and `pip-26.1.2.dist-info`. Under `-S` that directory is not on `sys.path`, so nothing can load from it now. But the check does not itself refuse it, despite the claim at installed_child.py:36-37. Excluding `site-packages` beneath the stdlib root would make the provenance rule hold by itself.

### N3, the GREEN live tree has no closure check, unlike the RED tree

`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:192`
`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:219`
`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:670`

`red_tree_exact` requires `tree_files(red) == set(red_map)`. `green_source` checks only the 4722 tracked rows. The GREEN wheel build and the GREEN pytest session both use the live worker as cwd. An untracked file appearing there, during a build or from a concurrent agent, would go unnoticed. Today `git status --ignored` shows only the seven tracked modifications and an ignored `.claude/scratch/`. Wheel membership, conftest refusal plus `--noconftest`, and child provenance each fail closed on the plausible routes (an extra package file, a conftest, a shadowing module). So this is an evidence-hygiene asymmetry, not a false-success path.

### N4, carried: the wheel's native member is not tied to a cdylib in its owned target

`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:513`
`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:561`

Unchanged from F-X289 N4, and the HANDOFF admits it. Freshness rests on each target being absent, then created, then empty before its own build, on the six refused hashes, and on the cross-role refusal.

### N5, carried in part: children have no timeout

`/private/tmp/s961-f286-installed-preparation-1/run-installed.py:257`

SIGHUP is now mapped (line 98), so that half of F-X289 N5 is closed. A hung child, for example a stalled pytest session, still waits forever. That cannot write COMPLETE `outer_exit` 0.

## Not found

1. **RED export and the inverse proof.** The worker HEAD file points to `work/f-x286-claude` at `68517c2c44fee8d97cb85bca1bf7708ec647ffe3`, which equals canonical `sprint/s96.1`. All 4722 SOURCE.json rows re-hash with zero mismatches and equal `git ls-files`. RED_SOURCE.json has the same key set and differs only at `crates/rdocx-py/src/paragraph.rs`. RED_paragraph.rs is byte-identical to `git show HEAD:crates/rdocx-py/src/paragraph.rs`: blob `4b6b5e83`, SHA256 `6c3d87fe`, 45766 bytes. The worker blob is `e4cf9164`, SHA256 `105f32d1`, 45928 bytes. The three proof points are each fail-closed asserts:
   - **Static:** the key set matches and exactly one row differs, the overlay. The SHA256, git blob and size are checked on both sides (lines 418-425).
   - **Dynamic:** after the export both trees are re-read byte by byte, and exactly one path differs (lines 475-477).
   - **Closure:** the RED tree is exact and closed, `tree_files == RED_SOURCE`, at line 478 and in every guard (lines 192-195, 220).

   Each GREEN file is hash-checked as it is copied (line 468), and modes are preserved. No tracked symlinks exist, since `map_exact` refuses them. The workspace has no build.rs and no out-of-tree Cargo path dependencies, so the RED build reads only the RED tree. Config pins cover every `.cargo/config(.toml)` ancestor of both trees.
2. **Separate producers.** Each role has its own absent-then-created target held by device and inode, its empty-before-build check (line 513), its own `wheels-<role>`, `venv-<role>`, `CONTEXT-<role>`, receipts, basetemp and JUnit file. The GREEN build refuses the six F-X289 hashes plus the RED wheel and extension (line 523), and lines 791-792 require the two roles to differ. Both targets and `attempt-1` are absent today.
3. **Test dependencies.**
   - **Policy match:** all 438 `stable_site_files` match the pinned F295 inventory by hash. The inventory hashes to `599f473a`, equal to the policy's `origin_authentication_sha256`, and the inventory is an external pin. All 438 also match the four uv archives, each present exactly once, and each `wheels-v6` link still resolves to its recorded archive. The four `simple-v*` index entries are present.
   - **Records:** RECORD sets equal stable files plus three dynamic files per package. There is no overlap with the tool policy, and Names are as METADATA spells them (`pillow`).
   - **Install checks:** `admit_packages` (lines 358-369) plus the exact union site tree (line 608), the unchanged tool subtree (line 609) and the exact `bin` listing (lines 610-613) leave no room for an extra or altered file.
   - **Whole carrier:** loading the unchanged test_core.py is sound. The fx286 cases sit after module-level `import docx` and `from PIL import ...`, and a prefix cannot reach them. An AST scan of the carrier's module-level code (the 42 assignments, 3 `for` loops and 1 expression, plus every decorator expression) finds no file, environment or subprocess access. There is no autouse fixture, `pytestmark` or `pytest_*` hook in the module. None of the ten selected tests has a skip, xfail or importorskip marker, or writes files. The only environment read, `RDOCX_FX286_NATIVE_REFERENCE_DIR` at 23420, is refused at lines 387-391, popped from the child environment, and asserted absent at child line 133.
4. **pytest invocation.** `-c` binds the hashed pyproject, whose only pytest setting is a `markers` list. There are no addopts, filterwarnings or strict options. `--rootdir`, `--noconftest` and the explicit absence of all four conftest paths (lines 438-441), `-p no:cacheprovider`, `-B` and plugin autoload off (asserted in the child) mean no `.pytest_cache`, no pyc and no third-party plugin.
   - **Recorder:** the `tryfirst` makereport impl returns None, so pytest's own report builder still runs and nothing in pytest's core can see a difference.
   - **Assertion rewriting** keeps the assert's line number and raises `builtins.AssertionError` in the test frame.
   - **Provenance** after the session refuses any module from the tree other than the carrier, subject to N2.
   - **Fail-closed:** the only way the recorder can affect the session is its duplicate-phase assert, which would cause an INTERNALERROR and fails closed.
5. **Genuine RED predicate.** The bound line 23419 is exactly `    assert _fx286_related_members(saved) == expected`. That literal member comparison is the one S1 requires. All nine checks (lines 762-775) must hold: pytest exit 1, a JUnit `failure` (not `error`), setup passed, call failed, teardown passed, `builtins.AssertionError`, innermost frame `[red carrier, 23419, function]`, last carrier frame equal to it, and the line text re-checked against the RED tree.
   - **Premature failures stay not genuine.** A different exception at 23409 propagates through `pytest.raises` as its own type. No raise at all gives `_pytest.outcomes.Failed`. A message mismatch gives an AssertionError whose innermost frame is in `_pytest`. An earlier assert fails at another line. An AssertionError inside `_fx286_related_members` puts the innermost frame at the helper. Each of these fails a named check, and line 784 reports the first failed one.
   - **Ordering:** companion outcomes are journaled before the stop and do not gate. A RED that is not genuine stops before any GREEN producer.
6. **GREEN membership.** The ten node ids exist at the bound function lines (lines 431-437). Membership requires collected ids equal to the selection with no duplicates, no deselections and no collection errors, the same set of JUnit cases, suite `tests` equal to 10, zero skips, and phases recorded for exactly those ids (lines 715-720). Each case needs a JUnit pass, no recorded call exception, and `{setup, call, teardown}` all passed. The pytest exit must be 0 (lines 813-824).
7. **Completion and the rest.** COMPLETE `outer_exit` 0 is written only at line 842. It needs the 17 labels in order with every exit 0, both wheels built, the RED genuine, 10 GREEN passes, all 19 outcomes passing in the exact kind order, and the final guards (lines 826-841).
   - **Carried from F-X289:** interpreter admission, `-O` refusal (lines 143 and child 169), SIGTERM and SIGHUP handling, raw journaling before enrichment, wrapper, child and semantic outcomes as separate fields, and before and after guards on every child.
   - **Oracle PATH:** the oracle directory holds exactly the four guarded links, with targets and resolved hashes matching today. It shadows nothing used by the build.
   - **Writes:** writes go to `attempt-1`, the two owned targets and the uv and cargo caches, with TMPDIR confined. All 15 tools and 20 external pins match, and all 61 configs are absent as pinned.
   - **Diffs and closure:** both diffs regenerate exactly from the F-X289 preparation 5 scripts, and the packet closure holds.
   - **No false success:** I found no path by which a failing RED, failing GREEN, skipped or deselected case, or guard break reaches `outer_exit` 0.

Nothing was executed. Only this file was written.
