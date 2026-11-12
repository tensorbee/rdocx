# F-X289, public-original4-admission, pass 2

**Reviewed**: the affected delta in `/private/tmp/s961-f289-public-original4-preparation-4/` against my pass 1 inputs. Hashes I computed myself:

| File | SHA256 | Bytes | Change from pass 1 |
|---|---|---|---|
| run-public.py | `12d2600285c3803e13355c4f076e904c6ecd0d6a57e6ca4b10fff8d54f152b0c` | 40009 | two added lines |
| MANIFEST.json | `6511b68140dbda6073163a792554c060dd9293c702426ea3c22bf5201e0daeb4` | 1265 | rows for the three changed files |
| CONTROLLER_FROM_PREP2.diff | `1645525b681fc87ce79957bb790f409f4c8c4efca13aaf73304bf01dbc124007` | 55513 | regenerated |
| HANDOFF.md | `d3c86af3ee41fa2a6ee82ed07a50a0125709b4c5ab1d770e658c2c35cd697003` | 7392 | pure append |
| installed_child.py | `0b1dd9cc0941425761acb6fe92753b840da14236aca1e4ec1bb634e9b0920317` | 6642 | unchanged |
| SOURCE.json | `a69122c00d88360f46125c7b4d4ab8a967b6157c6430d1d0d40a624e72c22288` | 727969 | unchanged |
| INPUTS.json | `e5aefafc882193debf714fb17a161756f7fff671a81ee99e8840c2deff675707` | 13051 | unchanged |
| CHILD_FROM_PREP3.diff | `3ca6368f1d2ec2febd415d14baa41bc34e02a5838bb3be45f02559f072b28c3c` | 2070 | unchanged |
| PYTEST_TOOL_POLICY.json | `d0791749ad14a84fe519d430a04e7e814b0a75b314de60e787876c627548560e` | 69288 | unchanged |
| prepare_packet.py | `d50289ec2f9a714451b9e3e4037707d8e6e0af67c539702fb8f53942c3776cfe` | 6821 | unchanged |

The pass 1 controller copy in the scratchpad, `f289-run-public.pass1.py`, hashes to `05585d44...`, which is my pass 1 input.
**Reviewer**: claude independent admission reviewer subagent
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Defects

0 found.

## Smells

0 found. S1 is closed.

### S1, closed

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:325`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:326`

A plain `diff` of the pass 1 copy against the live controller shows exactly the two lines in `f289-public-PASS1_TO_PASS2.diff`. Line 325 creates `attempt-1/python-tmp`. Line 326 sets `python_env['TMPDIR']` to that directory with a trailing slash, matching the `cli-tmp` form at line 331. The change comes after the environment admission at lines 313-317. It comes before `__kind__` is added and before any child spawns, so all eleven `python_env` children get the confined TMPDIR: the three version probes, wheel-build, venv, both installs, admission, the four cases and the join. `attempt-1` already exists at that point (line 126) and is created with `exist_ok=False`, so the mkdir cannot follow a stale tree. The new directory is not in the venv site tree, not in the owned target, and not a runtime pin. So it cannot disturb the empty-target check at line 382, the site inventory guards or the runtime guards.

## Nitpicks

The pass 1 nitpicks all still apply. Line citations after line 324 move down by two.

### N1, admission and freshness checks are asserts and `-O` is not refused

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:119`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:123`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:392`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:454`

Unchanged from pass 1. The reviewed command at HANDOFF.md:68 has no `-O`, and the semantic gates do not depend on asserts.

### N2, the child checks the whole-file hash and builds the executed prefix from separate reads

`/private/tmp/s961-f289-public-original4-preparation-4/installed_child.py:86`
`/private/tmp/s961-f289-public-original4-preparation-4/installed_child.py:93`

Unchanged. The executed bytes are still authenticated by the prefix hash at installed_child.py:96.

### N3, some build and install environment surfaces are not admitted

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:313`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:319`

Unchanged. `UV_*` variables, uv configuration files, `/usr/bin/cc` and a possible `/opt/homebrew/bin/cc` are not admitted or pinned. For uv, the inventory checks at lines 475-519 fail closed.

### N4, the wheel's native member is not tied to a cdylib in the owned target

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:385`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:431`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:443`

Unchanged. Freshness rests on the empty-target check at line 382 and the stale-hash refusals.

### N5, SIGHUP is not handled and children have no timeout

`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:80`
`/private/tmp/s961-f289-public-original4-preparation-4/run-public.py:198`

Unchanged. Neither path can write COMPLETE `outer_exit` 0, which is written only at line 674.

## Not found

1. **Regenerated controller diff.** Running `diff -u` of preparation-2 run-public.py against the live controller to stdout hashes to `1645525b...`, byte for byte the packet's CONTROLLER_FROM_PREP2.diff, headers included. That matches `diffs()` at prepare_packet.py:97-102. The child diff, regenerated the same way, still hashes to `3ca6368f...`.
2. **Manifest and closure.** All nine MANIFEST rows match by SHA256 and size. The directory holds exactly those nine plus MANIFEST.json, so the check at run-public.py:118 still passes. `attempt-1` and `/private/tmp/rdocx-s961-f289-public-target-4` are both absent. The manifest a runner should pass is `6511b68140dbda6073163a792554c060dd9293c702426ea3c22bf5201e0daeb4`.
3. **HANDOFF.md.** Its first 7164 bytes still hash to the pass 1 value `1ca29293...`. The change is only the appended "Pass 1 remediation" section at HANDOFF.md:114-116, and that note is accurate.
4. **Nothing else changed.** The controller change is the two lines above. installed_child.py, SOURCE.json, INPUTS.json, PYTEST_TOOL_POLICY.json, prepare_packet.py and CHILD_FROM_PREP3.diff are byte-identical to pass 1. The pass 1 findings on the carrier prefix, freshness, semantic gates, journaling, guards, interpreter admission, signals and the cold offline build carry over unchanged.

Nothing was executed. Only this file was written.
