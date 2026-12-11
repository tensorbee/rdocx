# F-X289, public-original4-admission, pass 1

**Reviewed**: `/private/tmp/s961-f289-public-original4-preparation-4/`, every packet member hashed by this reviewer.

| File | SHA256 | Bytes |
|---|---|---|
| run-public.py | `05585d44322086301cf5ae5f10475d7c908062dbb95d1e9fcae188f5ab83b62d` | 39919 |
| installed_child.py | `0b1dd9cc0941425761acb6fe92753b840da14236aca1e4ec1bb634e9b0920317` | 6642 |
| MANIFEST.json | `8d4260ff43f28c897b2c5a8e2963dd84c889879ec609454bbef5ebfd32498329` | 1265 |
| SOURCE.json | `a69122c00d88360f46125c7b4d4ab8a967b6157c6430d1d0d40a624e72c22288` | 727969 |
| INPUTS.json | `e5aefafc882193debf714fb17a161756f7fff671a81ee99e8840c2deff675707` | 13051 |
| HANDOFF.md | `1ca2929360826d587b063a9d8791a73a7d5f4acc4bbae54639ee2f60c88e06fe` | 7164 |
| CHILD_FROM_PREP3.diff | `3ca6368f1d2ec2febd415d14baa41bc34e02a5838bb3be45f02559f072b28c3c` | 2070 |
| CONTROLLER_FROM_PREP2.diff | `aa9d471a595df7d5547dfa8647d43e3b508094f356ca25c13862417216d28977` | 55421 |
| PYTEST_TOOL_POLICY.json | `d0791749ad14a84fe519d430a04e7e814b0a75b314de60e787876c627548560e` | 69288 |
| prepare_packet.py | `d50289ec2f9a714451b9e3e4037707d8e6e0af67c539702fb8f53942c3776cfe` | 6821 |

All nine MANIFEST rows match, and the directory holds exactly those nine plus MANIFEST.json, so the closure check at run-public.py:118 passes today. Predecessors read: preparation-2 run-public.py `5f1017c0...`, preparation-3 run-public.py `15bd55fc...`, preparation-3 installed_child.py `0811cfbd...`, preparation-3 attempt-1 RED receipt and FAILURE.json, review-1 pass 1, review-3 pass 3, sibling `/private/tmp/s961-f297-current-green-1/run-green.py` `2141e4ad...` and CLI-1 `/private/tmp/s961-f289-original4-cli-1/run.py`. Worker plan `.claude/plans/F-X289-design.md` `e7d164ff...` at worker HEAD `4979305e0db7742b38ba3dabe08e76857ab85314`.
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 1 smell, 5 nitpicks

## Defects

0 found.

## Smells

### S1, the wheel, venv and tool-install producers write temporary files outside the confined areas

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:319`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:321`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:329`

`python_env` is a copy of the caller environment (line 319). Line 321 overrides HOME, PATH and the Cargo target but never TMPDIR. The maturin build at line 383, which drives cargo, rustc and the `/usr/bin/cc` link, plus `uv venv` and both `uv pip install` children therefore use the caller's system temporary directory, usually `/var/folders/.../T/`. That is outside the attempt directory, the owned target and the tool caches. The CLI environment at line 329 already pins `TMPDIR` to `attempt-1/cli-tmp/`, and the sibling run-green.py:60 does the same. So the two producers of the joined pair run under different confinement rules. This cannot cause a false success, because every product and tool output is checked by hash and inventory. It does break the "writes only to the attempt directory, the new target and tool caches" property the run is meant to have. Setting `TMPDIR` in `python_env` to a fresh directory under `attempt-1` would close it.

## Nitpicks

### N1, admission and freshness checks are asserts and `-O` is not refused

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:119`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:123`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:390`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:452`

Interpreter admission, the `-I` requirement, the stale wheel, extension and CLI refusals, and all wheel and site identity checks are bare `assert` statements. Under `-I -O` every one of them disappears, including the `sys.flags.isolated` check itself. `-I` ignores PYTHONOPTIMIZE, and the exact command at HANDOFF.md:68 has no `-O`, so a runner that follows the reviewed command cannot reach this. The semantic gates at lines 566-571, 618-621 and 645-648 are explicit expressions, and the child runs without `-O`, so the semantic outcome would survive anyway. Adding `sys.flags.optimize == 0` next to line 119 would make the HANDOFF claim at HANDOFF.md:56-58 hold whatever flags are passed.

### N2, the child checks the whole-file hash and builds the executed prefix from separate reads

`/private/tmp/s961-f289-public-original4-preparation-4/installed_child.py:86`
`/private/tmp/s961-f289-public-original4-preparation-4/installed_child.py:93`

Line 86 hashes one read of the carrier. Lines 93-97 cut the prefix from a second read. The executed bytes are always authenticated by the prefix hash at line 96, and the controller's after-guard re-hashes the tracked carrier through `source_exact` (run-public.py:149-153, 165). So a swap between the two reads could only fail the run, never change what is executed. Hashing the same `carrier_bytes` once would remove the gap.

### N3, some build and install environment surfaces are not admitted

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:313`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:319`
`/private/tmp/s961-f289-public-original4-preparation-4/INPUTS.json:1`

The denied-key admission at lines 313-316 does not cover `UV_*` variables, and uv configuration files such as `~/.config/uv/uv.toml` or a `uv.toml` above `attempt-1` are not pinned as absent, the way the 28 Cargo and rustfmt paths are. All three are absent today. The rustc linker `/usr/bin/cc` is not in the 14 hashed tools, although `/usr/bin/clang` and `/usr/bin/ld` are. Nothing pins `/opt/homebrew/bin/cc`, which would come first on `child_path`, as absent. It is absent today. For uv the exact 493 plus 15 inventory, RECORD and payload checks at lines 473-517 fail closed on any deviation. An unpinned linker can only change the native bytes, and those are recorded by hash. Both gaps were inherited from preparation 2 and CLI-1.

### N4, the wheel's native member is not tied to a cdylib in the owned target

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:383`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:429`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:441`

The CLI side parses Cargo's JSON and requires `fresh is False`, opt level 0, the source path, and an emitted path inside the owned target (lines 440-449). The wheel side relies only on the empty-target check at line 380 and on refusing the preparation 2 hashes (lines 390, 429). Freshness is still established, because nothing can supply a prebuilt extension to maturin. The ignored worker tree has no `.so` or `.dylib`, and any extra wheel member would fail line 402. Comparing `rdocx/_rdocx.abi3.so` with the dylib under the target would give the wheel the same direct artifact-to-target link the CLI has.

### N5, SIGHUP is not handled and children have no timeout

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:80`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:198`

Only SIGTERM is mapped, along with the default SIGINT. A SIGHUP ends the controller with no FAILURE.json, and the child keeps running because it was started with `start_new_session=True`. A hung child waits forever at line 198. Neither path can produce COMPLETE `outer_exit` 0, which is written only at line 672 after full accounting. The sibling run-green.py has the same shape.

## Not found

1. **Carrier prefix.** The current worker carrier `crates/rdocx-py/tests/test_core.py` is 1198784 bytes, SHA256 `faee3736...`, equal to its SOURCE.json row. Its first 911162 bytes hash to `0e79988d...`, byte-identical to preparation-3 `after-test_core.py`. The prefix ends exactly after line 19300, `return result`, and line 19198 is `def _fx289_original_selected_toc_public_case(`. AST closure of the helper reaches only `_fx289_members` (19052), `_fx289_toc_graph` (19061), `_fx289_outside_owned_bytes` (19123, strict `outside_styles == old_styles` at 19195) and the helper (19198-19300). All are inside the prefix. Every other free name is a local import, a nested def, or a top-level prefix import (`io`, `re`, `zipfile`, `pytest`). The tail defines only `_f295_*` names and `_F295_*` catalogue constants, reassigns no closure name, and patches no `rdocx` attribute, so whole-file and prefix execution bind the same helper globals. The tail begins with `carrier_tail_head`. compile under the carrier path keeps `co_filename` and line numbers (installed_child.py:102-105). The whole-file hash is bound in the child (installed_child.py:86), in the controller (run-public.py:352), and before and after every child through `source_exact`. CHILD_FROM_PREP3.diff and CONTROLLER_FROM_PREP2.diff each reproduce the live delta exactly. The prefix's top-level code is the same bytes preparation 3 executed up to the public call.
2. **Freshness.** The target `/private/tmp/rdocx-s961-f289-public-target-4` is absent today. Lines 359-363 require it to be absent, create it, and record device and inode, which every guard re-checks (line 170). Line 380 requires it to be empty before the wheel build. The venv is new under `attempt-1`, and attempt-1 itself is created with `exist_ok=False` (line 126). The preparation 2 wheel and native and the CLI-1 binary are refused at lines 390, 429 and 452, and preparation 3 reused the preparation 2 venv, so no prior artifact is missing from the set. The wheel members, RECORD hashes and sizes, METADATA and WHEEL, source-identical Python payloads, installed RECORD, installed payload hashes, direct_url, exact site tree and retained installed native are carried over from preparation 2 at lines 400-523. The child checks the imported native path and the loaded module payloads before and after the carrier load (installed_child.py:73-83, 115-118).
3. **Semantic outcomes.** A Python case passes only on exit 0, a complete receipt, matching PID, mode, argv, case id and index, and a returned result equal to the helper-written RESULT.json (lines 566-571). The helper's own strict asserts are the comparators. A CLI case requires exit 0, the output present, `entry_count == bookmark_count == len(expected)`, zero diagnostics, exact ordered bookmark titles, and anchors and link text matching CLI-1 run.py:108-124 (lines 618-621). The join requires literal member-byte equality per case (installed_child.py:56) and the ordered ids (lines 645-648). Each stage stops at its first failure, at lines 576-577, 625-626 and 656-657. COMPLETE `outer_exit` 0 needs all 18 labels in order, every exit 0, 4, 4 and the join passed, all 10 outcomes semantic, and the final guards (lines 666-672). The intent row is stored before Popen, the PID after spawn, and the raw exit and stream paths in `finally` before hashes and guards (lines 185-234). Wrapper, child and semantic outcomes are separate fields. Every child has full before and after guards. Installing children defer only the site inventory, which `admit_tree` then closes.
4. **Environment, interpreter and signals.** Before its first write the controller checks the manifest, the packet and its closure, `-I`, the resolved interpreter among two hashed pins, and that SDKROOT is unset (lines 114-126). `failure_record` is a no-op until `attempt-1` exists. HOME is fixed, CARGO_HOME is refused, and the preparation 2 and CLI-1 deny rules are combined (lines 305-317). `__PYVENV_LAUNCHER__` is removed and recorded. A SIGTERM during a wait sends SIGTERM to the group, waits 30 s, then sends SIGKILL (lines 199-221). Exceptions reach both the outer handler and the excepthook, and both write the idempotent FAILURE.json and a failing COMPLETE.json. The child runs with `-I -S -B`. Apart from S1, writes go to `attempt-1`, the owned target, `~/.cargo/registry` and the uv cache.
5. **HANDOFF claims and cold build.** Every claim in HANDOFF.md:15-100 maps to code, including the 18 children, 4674 source rows (all match today, with no untracked files and only `.claude/scratch/` ignored), 14 tools, 28 absent configs, 34 external pins (all match today), the 493 plus 15 policy byte-identical to preparation 2 and 3, Python before CLI, and raw streams pinned. Cold offline build: all 280 registry packages in the worker Cargo.lock have both a `.crate` and an extracted source under `~/.cargo/registry`, and the uv cache holds the five pinned tool wheels. A missing cache would make maturin, cargo or uv exit nonzero. `require` (lines 248-252) then writes FAILURE.json and COMPLETE `outer_exit` 1 naming the child and keeping its stderr, with no fallthrough to older artifacts. It is a clean stop, not a misleading result. It does consume the target path and `attempt-1`, so a retry needs a new packet.

Nothing was executed. Only this file was written.
