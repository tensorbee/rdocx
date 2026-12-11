# F-X377, all, pass 1

**Reviewed**: working tree diff against Base `79e4b9f2a4db6a9138041f1a5a42dc46d64d3c2f`, 4 files changed, 1747 insertions, 1 deletion (`.claude/commands/verify.md`, `.agents/skills/verify/SKILL.md`, `docs/hld/15-build-and-toolchain.md`, `scripts/test_sprint_workflow.py`). `scripts/sprint_workflow.py` unchanged (SHA-256 `1cab1b839cc9ec07a5cf30c15f65c76bdd62b08ff3ac59c6e292d3e7f05a734f`).
**Verdict**: 2 defects, 1 smell, 0 nitpicks

## Defects

### D1, Final primary persistence failure leaves stale succeeded phase and disposition in fallback receipt
`.claude/commands/verify.md:929-948`

When `child.wait`, stream close and output parsing all succeed, lines 827 to 829 set `receipt["phase"] = "finished"`, `receipt["disposition"] = "succeeded"` and `receipt["observation_success"] = True`. If final `persist_primary()` at line 931 then fails with `OSError`, lines 932 to 935 clear `observation_success` and record the error, but do not update `receipt["phase"]` or `receipt["disposition"]` because the normalization block at lines 900 to 928 already ran before line 931. When `persist_fallback()` executes at line 991, the durable fallback failure receipt contradicts itself by recording `"phase": "finished"` and `"disposition": "succeeded"` alongside `"observation_success": false` and `"primary_receipt_durable": false`. Furthermore, if a late `SIGTERM` also arrives during that failed final persistence, lines 941 to 942 can relabel `disposition` as `"interrupted"` even though the persistence failure was primary. Add a regression case in `scripts/test_sprint_workflow.py` covering final primary persistence failure after a valid wait and output parse.

### D2, Finally stream hashing can read an output file whose descriptor failed to close
`.claude/commands/verify.md:865-896`

At lines 782 to 787 and 865 to 878, `stdout_fd` and `stderr_fd` are set to `None` before calling `os.close(fd_to_close)` so a failed close is not retried. However, lines 879 and 888 check only `if waited and receipt["stdout_bytes"] is None:` and `if waited and receipt["stderr_bytes"] is None:`. If `os.close(stdout_fd)` or `os.close(stderr_fd)` raises `OSError`, the `finally` block still opens and reads that output file for hashing instead of treating its close as failed and keeping stream hashes unset. Track explicit `stdout_closed` and `stderr_closed` flags set only after `os.close` succeeds, and guard lines 879 and 888 with those flags.

## Smells

### S1, Executable pinning stats the path separately from opening the file descriptor, and row dicts in absence helper lack defensive validation
`.claude/commands/verify.md:575-580` and `.claude/commands/verify.md:1053-1061`

`readonly_process_snapshot` calls `os.stat(resolved_exe)` at line 575 and then opens `resolved_exe` again inside `_hash_regular_file` at line 578. Returning `os.fstat(fd)` directly from `_hash_regular_file` reads mode, owner, size and SHA-256 from one descriptor without a path re-lookup. In `check_workload_primary_absence` at lines 1053 to 1061, validating each row in `snapshot["rows"]` as a dict carrying non-bool integer `pid > 0` and `pgid >= 0` prevents uncaught `KeyError` or `TypeError` on malformed caller-supplied snapshot dicts.

## Nitpicks

0 nitpicks.

## Not found

- `contract`: All A377-1 through A377-7 and C1 through C8 requirements, signature, Darwin guard, fixed argv/env, prelaunch TERM deferral, live_observers retention, 5s/20s no-signal waits, 8 MiB/64 KiB/32768 caps, distinct EUID/RUID, `self_row_unavailable`, conservative PID/PGID absence, unchanged `scripts/sprint_workflow.py` and HLD15 coverage match `.claude/plans/F-X377-design.md` apart from D1 and D2 above.
- `panics`: No unhandled indexing, slicing or overflow paths found in `_parse_ps_snapshot` or stream readers.
- `ooxml`: Not applicable (no XML or OOXML crates modified).
- `tests`: Existing `test_actual_case_timeout_reaps_its_owned_process_group` extended with subtests only (260 test methods, 2 skips unchanged), genuine Base RED observed, C1 through C8 and actual Darwin A377-3 verified. Add final-persist-failure and close-failure subtests plus handler-after-Popen mutation probe when remediating D1 and D2.
- `structure`: No new shipping script, module, API, trait, generic or test method introduced.
- `hygiene`: Checked `git status --ignored`, worktree files, `.claude/scratch/` (absent) and every temp path in new test subtests. All test directories live under `self.root` (`tempfile.TemporaryDirectory` with `addCleanup`), and zero ad hoc or leftover files exist on disk.
