# F-X289, public-original4-admission, pass 1 (preparation 5)

**Reviewed**: `/private/tmp/s961-f289-public-original4-preparation-5/`, every member hashed by this reviewer.

| File | SHA256 | Bytes |
|---|---|---|
| run-public.py | `8269d425dba24835d0beb929ba2998cf6ef9ff942249c4ad86598ddfdfa55b1e` | 46870 |
| installed_child.py | `884660d952aa559e01b9c0a5a34e779c64a47db2740caf6eebdba6f1ad13304c` | 10334 |
| MANIFEST.json | `8d5c0a8829367b03aa5172cc769003a8ac2397c5d2ad4542d517b0bea721809a` | 1266 |
| SOURCE.json | `a56153c3a250aafc9ac8de8dc13ca271f9b197e68dae68d325630f14897db7c8` | 731829 |
| INPUTS.json | `a99ee024a38ddeef25dc3dd0d92ee110484845ebe0149ff91d1927af5162f372` | 19757 |
| HANDOFF.md | `b790147837143c28c5b1f1467a10e92b95a3db25bcb7dbcc4d70ca242f210034` | 7944 |
| CONTROLLER_FROM_PREP4.diff | `1c3328963cd71ac43425575752bfaabf437773ab26604bb31c7de151d18efbb2` | 14144 |
| CHILD_FROM_PREP4.diff | `dda1274e16d82be0c41598675f47a8c068ba3691aafcbff05e05c001d6c13ce7` | 5282 |
| PYTEST_TOOL_POLICY.json | `d0791749ad14a84fe519d430a04e7e814b0a75b314de60e787876c627548560e` | 69288 |
| prepare_packet.py | `7d2897f33037f33a37a2f0ff6cc2dc126769bc3cef208ed2a68045e25c9d5e02` | 7369 |

Baseline is the reviewed preparation 4: run-public.py `12d26002...`, installed_child.py `0b1dd9cc...`, MANIFEST.json `6511b681...`. Other inputs read: the canonical plan `.claude/plans/F-X289-design.md` `07e826dd...` (final two amendment sections, A13 to A18), REFERENCES.json `f56803bd...`, preparation 4 attempt-1 WHEEL.json, CLI_ARTIFACT.json and COMPLETE.json.
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 0 smells, 7 nitpicks

## Defects

0 found.

## Smells

0 found.

## Nitpicks

### N6, the checkpoint callback can still raise into the helper, against its stated contract

`/private/tmp/s961-f289-public-original4-preparation-5/installed_child.py:147`
`/private/tmp/s961-f289-public-original4-preparation-5/installed_child.py:154`
`/private/tmp/s961-f289-public-original4-preparation-5/installed_child.py:155`
`/private/tmp/s961-f289-public-original4-preparation-5/installed_child.py:160`

The comment at line 147 and HANDOFF.md section 5 both say the callback "never raises into the helper". Only `observe_first_rebuild` sits inside the `try` (lines 149-153). `row['reference'].update(facts)` at line 154 and the receipt `store` at line 155 are outside it. A sys.monitoring callback that raises passes its exception into the monitored frame. So an OSError while writing the receipt, for example a full disk, would surface as an exception at helper line 19257. The result is a failed case with no reference equality, so it cannot produce a false pass. It does falsify the stated contract and attributes a receipt I/O failure to the helper. Separately, `use_tool_id`, `register_callback` and `set_local_events` (lines 160-162) run after the stage has been stored as `public-call-before` (line 159). A setup failure, such as tool id 4 already taken, would therefore be journaled as if the public call had started. The traceback disambiguates both cases. Moving lines 154-155 inside a broad `try`, and the setup before the stage store, would make both statements exact.

### N7, an earlier helper failure is reported under the reference reason

`/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:625`
`/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:626`

When the helper fails before line 19257, for example in the strict outside-owned comparison at 19195, the reference is "not reached". Line 626 then stops with `first-rebuild reference comparison failure` before the case's own semantic stop at line 629. Both OUTCOMES entries are written first, at lines 612 and 624, and HANDOFF.md documents the precedence. The FAILURE.json `stopped` reason still names a comparison that never ran rather than the actual earlier assertion. Preferring the case reason when the observation reads `reached is False` would make the top-line reason accurate. No gating effect.

### N1 to N5, carried from the preparation 4 review, still applicable

- **N1**: admission and freshness checks are asserts and `-O` is not refused. See `/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:135`, `:139`, `:429`, `:491`. The new static reference checks at lines 381-392 are asserts too. The reference outcome gates at lines 772-780 and the final accounting at lines 733-741 are explicit expressions.
- **N2**: the child takes the whole-file carrier hash and the executed prefix from separate reads. See `/private/tmp/s961-f289-public-original4-preparation-5/installed_child.py:112`, `:119`. REFERENCES.json follows the same pattern, hashed at line 135 and read again at line 136. It is also a context pin, so it is checked at child start and end.
- **N3**: `UV_*` variables, uv config files, `/usr/bin/cc` and `/opt/homebrew/bin/cc` are not admitted or pinned. See `/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:330`, `:336`.
- **N4**: the wheel's native member is not tied to a cdylib in the owned target. See `/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:422`, `:468`, `:480`.
- **N5**: SIGHUP is not handled and children have no timeout. See `/private/tmp/s961-f289-public-original4-preparation-5/run-public.py:88`, `:215`.

## Not found

1. **Source binding.** The worker HEAD file is `ref: refs/heads/work/f-x289-codex`, and that branch ref points to `03384b052374bf834a2067f0b325e38fe8d860e2`. I re-hashed all 4697 SOURCE.json rows by size and SHA256 with zero mismatches. The map equals `git ls-files` exactly, with no extra or missing paths. There are no untracked files, and only `.claude/scratch/` is ignored. Against preparation 4 there are 31 changed and 23 added rows and none removed, matching HANDOFF.md. `Cargo.lock` and the carrier `test_core.py` (`faee3736...`) are unchanged, so the 911162-byte prefix is still the reviewed `after-test_core.py`. `docs/hld/04-opc-and-packaging.md` is bound at `5b3b532f...`, 214269 bytes. Its lines 2211-2216 carry the scope-aware declaration rule. The worker's own `.claude/plans/F-X289-design.md` is in SOURCE.json at `07e826dd...`, equal to the canonical plan and to `contract_read_not_pinned`. So the plan text the packet was prepared against is in fact enforced at run time by the source guard on the worker copy. Only a canonical-only edit cannot stop the run, which is the intended behavior.
2. **Refused set.** `old_artifact_sha256` holds six distinct values, and line 164 asserts six. The three preparation 4 values equal its attempt-1 WHEEL.json `sha256` (`f9c4de08...`), its `payloads['rdocx/_rdocx.abi3.so']` (`7eab976a...`) and CLI_ARTIFACT.json `sha256` (`9f174cba...`). They are enforced at lines 429, 468 and 491. The new target `/private/tmp/rdocx-s961-f289-public-target-5` and `attempt-1` are absent. All 14 tools and all 64 external pins match today, and all 28 configs are absent.
3. **References and static checks.** The canonical scratch REFERENCES.json and the `/private/tmp/s961-f289-overlay-reference-1` copy both hash to `f56803bd...`. It is an external pin, so it is in `runtime` and guarded throughout. Lines 381-385 check its hash, the four ids, input hashes and digests against INPUTS.json, and the four digests equal the plan's A18 list. Every line of `reference_checkpoint_window` (19255 to 19263) matches the prefix exactly. Line 19255 writes `first-rebuild.docx`, 19256 records `saved-full-target-graph`, 19257 is `fresh = document.paragraphs[0]`, 19259-19261 run the repeat, and 19263 is the repeat assertion. Lines 388-392 tie the checkpoint inside that window and require 19263 to be its last line.
4. **The sys.monitoring checkpoint.**
   - It observes only. Local LINE events are set on the helper's code object alone, so the nested `record`, `report_tuple` and lambda code objects produce no events. The callback reads `first-rebuild.docx`, `PHASES.json` and `operation.docx` and never touches frame locals. Line events are bytecode instrumentation with no semantic effect on the helper. The single exception is the N6 path.
   - It fires at the right line. Line 19257 is a separate statement after the single-line call at 19256, so CPython 3.12 emits a LINE event when execution moves to its first instruction. The helper is straight-line there, so the line runs once and is not disabled before it is reached. Returning DISABLE turns off only the location just reported. The guard `line == checkpoint and not reached` prevents a wrong-line or double observation.
   - The case child is the venv's uv Python 3.12.13 (`py` at run-public.py:588), where `use_tool_id`, `register_callback`, `set_local_events`, `events.LINE`, `DISABLE` and `free_tool_id` all exist.
   - A missed event cannot pass. If the event never fires, `reached` stays False, the child's line 173 assertion fails the case, and `python_reference` fails the reference outcome.
   - Tool id 4 is not predefined (0, 1, 2 and 5 are). Nothing in the sealed child uses monitoring, since pytest is only imported. A collision would make `use_tool_id` raise ValueError before the call, which fails closed.
   - Nothing leaks. The `finally` at lines 165-168 clears the local events, unregisters the callback and frees the id, and the child process ends after its one case anyway.
5. **The recorded comparison is correct.** At 19257 the destination `operation.docx` holds `saved` (helper line 19250-19251), `first-rebuild.docx` holds `saved` (19255), and the last phase records `sha256(saved)` (19256). So the three equalities in `observe_first_rebuild` (child lines 47-49) hold exactly when the helper is at that point. The extracted `word/document.xml` refuses duplicate member names and is compared with the pinned digest. The controller then re-derives the digest from the retained file, requires the same package hash as the observation, and requires every observation field, the matching PID and no `observe_error` (lines 772-780). The helper never rewrites `first-rebuild.docx` after 19255, so the in-child and post-hoc readings necessarily agree.
6. **CLI reference.** After each literal CLI case, `document_xml_sha256` (lines 111-116) extracts `word/document.xml` from the fresh CLI output, refuses duplicate members, and compares it with the same pinned digest. A mismatch or exception records its own `cli-first-rebuild-reference` outcome and stops at line 693, after the CLI semantic stop. The join still requires all members of the Python first rebuild and the CLI output to be byte-equal.
7. **Completion.** `outer_exit` 0 is written only at line 743. That requires the 18 child labels unchanged and in order, every exit 0, 4 Python and 4 CLI cases, the join, 4 and 4 reference passes, 18 outcomes all with `semantic_pass`, the exact kind order (admission, then reference and case four times, then CLI case and CLI reference four times, then the join), and the final guards (lines 733-741). Append order matches that kind list (lines 612, 624, 649, 687 and 722). Every stage still stops at its first failure, and raw journaling, guards, interpreter admission, signals and the two confined TMPDIRs are byte-carried from preparation 4.
8. **Packet integrity.** `diff -u` of preparation 4 against the live files hashes to exactly CONTROLLER_FROM_PREP4.diff and CHILD_FROM_PREP4.diff. All nine MANIFEST rows match by hash and size, and the directory holds exactly those files plus MANIFEST.json.

Nothing was executed. Only this file was written.
