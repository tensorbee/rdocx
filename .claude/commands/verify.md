---
description: The gate. Runs formatting, lints, tests, the hash harness and the prose rules.
---

# /verify [--fast | --scoped F-XXX | --full]

There are three verification scopes:

- `--fast` runs formatting, changed-crate linting and the unique affected local
  regression tests. It does not run whole-crate or complete installed suites.
- `--scoped F-XXX` is the feature-completion gate for local evidence. It binds
  the fast checks and the approved plan's named local RED/GREEN regressions to
  the claimed Base and actual source. Independent `/microscope` remains required.
- `--full` is the final integrated sprint gate. It runs the workspace suites
  and the union of every approved plan's final oracle and risk checks once.

Whole-crate suites, ordinary complete installed suites, external oracle
comparisons, native Office controls, hash/pixel corpora, whole-package typing
and stub checks, WASM, documentation, publication dry runs and supply-chain
checks belong to the final union. A small affected typing or compile check can
be a local regression when the change needs it. Do not promote it to another
whole-suite run. Keep distinct configurations and artifact identities separate.

The caller consumes an applicable successful observation instead of running
it again. Record exact source, command/configuration, tools, inputs and results.
A later failed attempt invalidates an older green result for the same check.
After a source fix rerun affected checks, preserving earlier failures. Never
call an unperformed final oracle a passed local gate.
Record in-flight evidence and pending checks in the feature's existing
`.claude/scratch/<F-ID>-progress.md` before handing over.

## Acceptance applicability

### Build, artifact and semantic outcome

Dependent batches stop after a failed prerequisite. Use `set -e` in a shell
build/test batch or check the actual child status before the next stage. A
failed extension build must not fall through to tests or timings on an older
installed module. Preserve the failed attempt and authenticate the replacement
artifact after a successful build.

Keep the wrapper/transport exit, checked child exit and semantic acceptance
outcome separate. A wrapper that successfully records Cargo exit 101 has
recorded a failed build. Exit zero with a reported target of false is successful
measurement execution, not a satisfied target. Classify an approved trend as a
trend and a required threshold miss as a failed criterion.

Do not measure or test a leftover binary after a failed rebuild. Record the
successful build command, actual child exit, source identity, profile/features,
artifact path and content hash. Link the observation to that artifact and
source, including the actual imported extension path for Python. A diagnostic
such as enum size or body_content_bytes alone does not identify a binary.
Retain failed attempts separately. A later successful build and run can
supersede their applicable result, but must not relabel them as successful or
claim to qualify newer source without an applicability check.

For benchmarks, retain every required operation, small/large workload sizes,
raw sample values and units, aggregation, ratios, threshold and pass/fail.
Preserve relevant runtime/load observations. Near-threshold success remains
success under the approved protocol. Do not retry to select a favorable result,
change the denominator or relax the threshold after seeing it. Repeat only for
an explicit invalidation or a predeclared sampling rule. Keep structural work
bounds, timing, functional correctness and final native evidence distinct.
Measure the acceptance consumer itself. Native timing does not qualify a
Python API workload: retain the imported release extension path and hash, and
include binding lookup, validation and publication in the timed call. Trace
work counters through the actual loops they claim to bound. A constant marker
beside an uncounted inventory scan is not a structural work-bound control.

### Selecting applicable checks

Apply the scope and stop rule in `.claude/WORKFLOW.md` before choosing tests.
For mixed suites, record the identified cybersecurity-specific cases as
skipped and select commands that run the remaining applicable cases.
Report the exact selection and skipped cases with the results.
An actual risk alert stops the affected task under the workflow rule.
Record the isolated flagged check as skipped when its identity is known.
Continue only checks independent of the flagged task. Leave affected
acceptance pending if its required evidence remains unavailable.

For scoped Python checks, select the A-ID tests and their affected controls
before launching a broad file. Preflight only their required dependencies,
oracle pins, installed extension identity and environment configuration. Avoid
running a large known-unready suite to rediscover missing imports or settings.
Final installed-product and oracle suites remain mandatory at their scheduled
boundary. If a selected run fails for an environment reason, retain its failure
and repair the environment or leave that check pending. Do not turn a required
case into a skip. A broader failed command is still failed even when selected
cases passed inside it. Cite those cases individually, and do not infer
correctness from the absence of AssertionError or a particular error class.

Before choosing commands, map each A-ID to the observation that proves it.
Check selected test membership and discriminators, not just exit status. Cases
that promise consumer agreement compare the same input across those paths.
Keep internal agreement, round-trip correctness and native/oracle parity as
separate claims. Preserve expected output, actual output and the failing
assertion for semantic RED. A compile failure or self-catching reporter exit
cannot replace that observation.

After completion/status/capability edits, run only the metadata-dependent checks
whose inputs changed, even when the earlier full product gate remains valid.
At minimum run the existing live-capability-owner policy after status changes,
plus classification checks when capability rows change. The metadata-adoption
helper enforces the owner invariant but does not cover every possible delivery
policy. Record exact post-edit applicability. Do not repeat unrelated product
suites, native UI or corpora for metadata alone.

## Steps

1. **Format.** `cargo fmt --all --check`.

2. **Lint.** For `--fast` and `--scoped`, run `cargo clippy -p <crate>
   --all-targets --all-features -- -D warnings` for each changed crate. For
   `--full`, run `cargo clippy --workspace --all-targets --all-features
   -- -D warnings`. Include both PyO3 binding crates in this single workspace
   lint. Only cargo test excludes their un-linkable extension test binaries.
   Under `--full`, and under `--fast` or `--scoped` when `rpptx` or
   `rpptx-cli` changed, also run `cargo clippy -p rpptx --no-default-features
   -- -D warnings`, `cargo clippy -p rpptx-cli -- -D warnings` and `cargo
   clippy -p rpptx --no-default-features --features default-template --test
   integration -- -D warnings`. The all-features lint turns
   `default-template` and `render` on, so it cannot see code that is dead or
   broken without them.

3. **Run the affected local tests.** Under `--fast` and `--scoped`, use the
   approved plan's unique regression cases against the F-ID Base, not the sprint
   base. Retain actual old-source RED and fixed-source GREEN evidence. Reuse
   applicable observations already produced during implementation. Bindings
   use focused fresh installed tests when needed, never a PyO3 Rust test binary.
   Under `--full`, skip this category when the workspace or complete installed
   suite already covers the same tests and configuration. Retain a distinct
   focused configuration only when the broader suite does not cover it.

   Batch related local cases sharing a test binary when practical, using exact
   libtest filters or a bounded named group. Retain per-case outcomes and check
   the selected membership. A successful batch does not cover filtered-out
   cases. Reuse unaffected observations without another binary invocation.

   For the `rdocx` regression binary, select a case with
   `cargo test -p rdocx --test regression_test -- <full-test-name> --exact`.
   Check that the named test actually ran. Select a bounded group when the
   story affects several cases. An unfiltered run during implementation is
   a diagnostic for a cross-cutting failure that focused checks cannot
   isolate. Record which failure prompted it and which cases it found.
   During remediation rerun those cases and the affected story checks.

4. **Test the workspace.**
   `RUST_MIN_STACK=8388608 cargo test --workspace --all-features --exclude rdocx-py --exclude rpptx-py`.
   Use the native test-thread budget documented in HLD15 and CI. It does not
   change product runtime or input-depth limits. `--full` only.
   This workspace command includes the complete, unfiltered `rdocx`
   `regression_test` binary. Count it once on the integrated sprint source.
   A diagnostic result on a worker belongs to that worker source.

5. **The hash harness.** `python3 scripts/hash_harness.py --check`. Run once under
   `--full`, not under `--fast` or `--scoped`.

   **Mandatory for every story in M1 through M6.** An unexplained delta fails
   the gate. An expected delta must be declared in the design plan's
   `## Hash harness` section, and the reported delta must match what was
   declared. A delta that is real but undeclared is a failure, not a prompt to
   update the baseline.

6. **The repository-policy checks.** Run once under `--full`. A workflow-only
   change runs its unique affected policy tests locally, without product gates.
   Newly written completion/review Markdown and commit messages receive their
   cheap prose check after the full gate. Also rerun affected completion-policy
   assertions against final metadata, including live capability ownership.
   Metadata adoption enforces prose and owner consistency without repeating
   product verification.
   Do not run the entire policy suite after each product story.

   Run `python3 scripts/prose_check.py` over tracked Markdown and the commit
   message. No em-dash, no en-dash, no prose semicolon.

   Then `python3 scripts/sync_agent_skills.py --check`. The `.agents/skills/`
   adapters are generated from `.claude/commands/` and `.claude/skills/`, and
   drift means Codex and Claude are following different rules while believing
   they agree. Regenerate with the same script and commit the result.

   Then `python3 -m unittest scripts.test_sprint_workflow`. This holds the
   release family preflights that `.github/workflows/wheels.yml` invokes by
   name as the publication gate, and the assertions over the pinned CI
   toolchains. A failure means a version carrier moved without its assertion
   moving with it. The fix is the carrier or the assertion, never deleting the
   test.

   Without this step the preflights run for the first time on a tag, after the
   sprint is closed. S42 is the demonstration: F-X022 moved every version
   carrier under `crates/`, passed the entire local gate, and left the
   incubating preflight and the `ci.yml` WASM literal asserting the old
   version. The standalone README gate in step9 owns actual README compilation
   and archive inventory checks. Policy tests retain their unique mutation and
   contract assertions without replaying that full integration gate.

7. **The no-default-features path.**
   `cargo test -p oxml-layout --no-default-features`. This is the only thing
   that exercises system font discovery being off while bundled fonts remain
   available. Then run the presentation integration suite without `render`:
   `RUST_MIN_STACK=8388608 cargo test -p rpptx --no-default-features --features default-template --test integration`.
   It reads the presentation corpus and runs the pinned python-pptx oracle
   through uv, as the workspace suite does. Run once under `--full`. The plan
   records its applicability there. Skip it under `--fast` and `--scoped`.

8. **The wasm targets.**
   `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm`.
   Run once under `--full`, not under `--fast` or `--scoped`.

9. **Docs.** `cargo doc --workspace --no-deps` with `RUSTDOCFLAGS=-D warnings`,
   then `python3 scripts/readme_doctests.py`. Run once under `--full`, not under `--fast` or `--scoped`.

10. **Packaging.** Run the workspace dry run with every publishable internal
    crate patched to its reviewed local source:

    ```bash
    cargo publish --workspace --dry-run \
      --config 'patch.crates-io.oxml-core.path="crates/oxml-core"' \
      --config 'patch.crates-io.oxml-drawing.path="crates/oxml-drawing"' \
      --config 'patch.crates-io.oxml-layout.path="crates/oxml-layout"' \
      --config 'patch.crates-io.oxml-media.path="crates/oxml-media"' \
      --config 'patch.crates-io.oxml-opc.path="crates/oxml-opc"' \
      --config 'patch.crates-io.oxml-pdf.path="crates/oxml-pdf"' \
      --config 'patch.crates-io.oxml-sml.path="crates/oxml-sml"' \
      --config 'patch.crates-io.oxml-cli-support.path="crates/oxml-cli-support"' \
      --config 'patch.crates-io.oxml-chart.path="crates/oxml-chart"' \
      --config 'patch.crates-io.rdocx.path="crates/rdocx"' \
      --config 'patch.crates-io.rdocx-cli.path="crates/rdocx-cli"' \
      --config 'patch.crates-io.rdocx-html.path="crates/rdocx-html"' \
      --config 'patch.crates-io.rdocx-layout.path="crates/rdocx-layout"' \
      --config 'patch.crates-io.rdocx-opc.path="crates/rdocx-opc"' \
      --config 'patch.crates-io.rdocx-oxml.path="crates/rdocx-oxml"' \
      --config 'patch.crates-io.rdocx-pdf.path="crates/rdocx-pdf"' \
      --config 'patch.crates-io.rpptx.path="crates/rpptx"' \
      --config 'patch.crates-io.rpptx-cli.path="crates/rpptx-cli"' \
      --config 'patch.crates-io.rpptx-chart.path="crates/rpptx-chart"' \
      --config 'patch.crates-io.rpptx-layout.path="crates/rpptx-layout"' \
      --config 'patch.crates-io.rpptx-oxml.path="crates/rpptx-oxml"' \
      --config 'patch.crates-io.rpptx-render.path="crates/rpptx-render"'
    ```

    Cargo rewrites packaged path dependencies to the registry. The local
    patches keep archive verification on this exact reviewed source graph,
    including versions that have not yet been published. They do not enter
    any generated archive. Then assert every generated archive is below the
    crates.io 10 MiB limit:

    ```bash
    oversized=$(find target/package -name '*.crate' -size +10485760c -print)
    if [ -n "$oversized" ]; then
      echo "package exceeds 10 MiB: $oversized" >&2
      exit 1
    fi
    ```

    Run once under `--full` on the clean integrated tree without
    `--allow-dirty`. Do not run publication dry runs under `--fast` or `--scoped`.
    Its retained verified archives also supply the release preflight packaging
    evidence at the same source. No second publication dry run in that preflight.

11. **Supply chain.** `cargo deny check`. Run once under `--full`, not under
    `--fast` or `--scoped`.

## Reporting

Report each step as pass or fail with its command. On failure, show the actual
output rather than summarising it, and stop at the first failing step unless
the failures are independent.

**Never report a pass you did not observe.** If a step was skipped, say it was
skipped and why.

## Refused situations

- **`--fast` as the gate for `/complete-feature`.** Run `/verify --scoped
  F-XXX` instead.
- **Dropping a declared final rider or oracle.** Local scoped readiness does
  not waive final acceptance. Preserve named pending checks in the handoff.
- **Updating the hash baseline to make step 5 pass.** The baseline changes only
  through a declared, reviewed delta.

## Strict native compatibility evidence

`--full` consumes the three-host strict SemVer union once at the integrated
source. First use the reviewed private `_prepare_release_semver_evidence('all',
owned_directory)` controller in `scripts/sprint_workflow.py`. It collects the
complete current public CI run, attempt, job and artifact catalog into the
canonical current sprint state, outside every supplied evidence tree, and
returns fixed proof directories. Then run:

```bash
python3 scripts/sprint_workflow.py release-semver all --check-evidence DIR [DIR ...] --refresh-registry
```

Each deciding caller acquires its own authority context. A saved catalog, packet
label, caller-supplied digest or an absent context cannot substitute. Frozen
`--check-evidence` without refresh uses only that independently acquired cutoff,
local pinned gh, unchanged bundles and the embedded approved root. It performs
no API, TUF or Cargo acquisition. Newer relevant failed or incomplete attempts
block older success. The running CI gate consumes completed native and signing
jobs, while external full verification also requires completed successful CI.
Owner-only dispatch, forks without signing permission and scheduled jobs do not
qualify this union. Missing real hosted proof remains pending.

If the required source is still local, return to the existing integrated
sprint gate route in the `/run-sprint` source availability checkpoint. A
source availability push or a queued job leaves the evidence check pending.

Execution is the separate native acquisition interface:

```bash
python3 scripts/sprint_workflow.py release-semver all --target HOST_TRIPLE --tool VERIFIED_TOOL_PATH --output NEW_DIR [--reuse-evidence DIR ...]
```

Use the tracked official archive and executable pins for the genuine native
host. Repeated reuse options each take one directory. Only authenticated rows
with unchanged applicable source, baseline, features, compiler, tool and Cargo
configuration are reused. Missing original provenance or invalidated rows are
acquired again. Each baseline still undergoes fresh registry applicability and
checksum authentication. Default and all-feature library views, binary-only
applicability and exact compiler witnesses remain distinct. First unpublished
minor lines have explicit empty-line applicability, which is not old-line API
compatibility. Existing behavioral, CLI, Python, WASM, hash and native gates
remain required.

## Read-only process snapshots

Do not route read-only `/bin/ps` absence queries through
`compatibility_process`. That workload helper requires observed effective UID
to equal launcher real UID so workload signal authority stays strict. On Darwin,
`/bin/ps` is a root-owned setuid executable whose self-row can report effective
UID 0 alongside launcher real UID, and a read-only observer holds no signal
authority.

For Darwin controller-local read-only snapshots, copy the marked example below
literally into the reviewed controller, pin `READONLY_REPO_ROOT` to the
canonical repository root and `READONLY_EXAMPLE_SHA256` to the exact SHA-256 of
the copied block, and assess the controller independently before execution.
This example is not an importable workflow or product API. It accepts no
caller-supplied executable, argv, environment, PID selection or command string.

Key protocol boundaries:

- Support only the Darwin controller host (`sys.platform == "darwin"`). Check
  platform applicability, pinned inputs, launcher real and effective UID and
  executable admission pins (resolved path, stat mode, owner, size and SHA-256)
  before launch. These pins are informational admission evidence, never signal
  authority.
- Inspect the original parent signal mask and `SIGTERM` handler before launch
  and refuse a caller with `SIGTERM` already blocked. Enter the enclosing
  `try/finally` wait and signal-restoration scope before opening files or
  spawning. Open exclusive no-follow `0600` receipt, stdout and stderr
  descriptors and persist `not-started` with full-write and `fsync` before
  launch without truncating an older file.
- Install parent `SIGTERM` deferral before `subprocess.Popen` while keeping
  `SIGTERM` unblocked in both parent and child. Launch with `shell=False` and
  `start_new_session=True` in its own session, excluded from enclosing workload
  group cleanup. Retain the actual returned child object and PID in caller-owned
  `live_observers` and attempt actual launch receipt persistence before ending
  deferral or honoring any pending stop. Earlier persistence failure stays
  primary while a captured stop remains supplemental evidence.
- Perform one checked `child.wait` against a 5-second monotonic deadline
  measured immediately before `Popen`, plus one 20-second `finally` wait
  allowance if no successful wait occurred. Never call `terminate`, `kill`,
  `os.kill`, `os.killpg`, `subprocess.run`, `communicate` or signal 0. Reserve
  at least 25 seconds plus receipt and guard margin separately from workload
  bounds.
- Retain unreaped observers in `live_observers` with `unresolved: true` and
  never parse or seal mutable output without an actual successful wait. After
  actual wait and final output close, bound stdout at 8 MiB, stderr at 64 KiB
  and rows at 32768 without truncating oversized raw files into a valid
  snapshot. Reject nonzero exit, unexpected stderr, malformed lines, duplicate
  PIDs and invalid C-locale `lstart` dates. Preserve distinct `uid` and `ruid`,
  and preserve an absent self-row as `self_row_unavailable`.
- Consume finite authenticated workload primary receipts only through
  `check_workload_primary_absence`. Check both PID and PGID conservatively so a
  reused PID or surviving group member means absence is not proved. Absence
  establishes snapshot-time observation only and never proves target idle,
  file-lock absence, descendant termination, lifecycle identity, previous waits
  or source/output validity. Never append the observer PID to the workload
  primary roster or attempt denominator.

<!-- F-X377:readonly-process-snapshot:start -->
```python
import datetime
import hashlib
import json
import os
import re
import signal
import stat
import subprocess
import sys
import time
from pathlib import Path

READONLY_PS_ARGV = (
    "/bin/ps",
    "-axo",
    "pid=,ppid=,uid=,ruid=,pgid=,lstart=",
)
READONLY_PS_ENV = {
    "PATH": "/usr/bin:/bin",
    "LC_ALL": "C",
    "LANG": "C",
    "TZ": "UTC",
}
READONLY_INITIAL_WAIT_SECONDS = 5.0
READONLY_FINALLY_WAIT_SECONDS = 20.0
READONLY_MAX_STDOUT_BYTES = 8 * 1024 * 1024
READONLY_MAX_STDERR_BYTES = 64 * 1024
READONLY_MAX_ROWS = 32768
READONLY_REPO_ROOT = (
    Path(__file__).resolve().parent
    if "__file__" in globals()
    else Path.cwd().resolve()
)
READONLY_EXAMPLE_SHA256 = ""

_C_WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
_C_MONTHS = {
    "Jan": 1,
    "Feb": 2,
    "Mar": 3,
    "Apr": 4,
    "May": 5,
    "Jun": 6,
    "Jul": 7,
    "Aug": 8,
    "Sep": 9,
    "Oct": 10,
    "Nov": 11,
    "Dec": 12,
}
_LABEL_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$")
_SHA256_RE = re.compile(r"^[0-9a-f]{64}$")
_HMS_RE = re.compile(r"^[0-9]{2}:[0-9]{2}:[0-9]{2}$")


def _write_all_fsync(fd: int, payload: bytes) -> None:
    os.lseek(fd, 0, os.SEEK_SET)
    offset = 0
    while offset < len(payload):
        written = os.write(fd, payload[offset:])
        if written <= 0:
            raise OSError("read-only observer receipt write made no progress")
        offset += written
    os.ftruncate(fd, len(payload))
    os.fsync(fd)


def _hash_regular_file(path: Path) -> tuple[os.stat_result, int, str]:
    fd = os.open(path, os.O_RDONLY | os.O_NOFOLLOW)
    try:
        st = os.fstat(fd)
        if not stat.S_ISREG(st.st_mode):
            raise ValueError("pinned file is not a regular file")
        digest = hashlib.sha256()
        total = 0
        while True:
            chunk = os.read(fd, 65536)
            if not chunk:
                break
            digest.update(chunk)
            total += len(chunk)
        return st, total, digest.hexdigest()
    finally:
        os.close(fd)


def _read_bounded_stream(path: Path, max_bytes: int) -> tuple[int, str, bytes | None]:
    fd = os.open(path, os.O_RDONLY | os.O_NOFOLLOW)
    try:
        st = os.fstat(fd)
        if not stat.S_ISREG(st.st_mode):
            raise ValueError("observer stream path is not a regular file")
        digest = hashlib.sha256()
        total = 0
        buf: bytearray | None = bytearray() if st.st_size <= max_bytes else None
        while True:
            chunk = os.read(fd, 65536)
            if not chunk:
                break
            digest.update(chunk)
            total += len(chunk)
            if buf is not None:
                if total <= max_bytes:
                    buf.extend(chunk)
                else:
                    buf = None
        return total, digest.hexdigest(), (bytes(buf) if buf is not None else None)
    finally:
        os.close(fd)


def _parse_ps_snapshot(raw_stdout: bytes) -> list[dict]:
    try:
        text = raw_stdout.decode("ascii")
    except UnicodeDecodeError as err:
        raise ValueError("read-only observer stdout is not ASCII C-locale output") from err
    rows: list[dict] = []
    seen_pids: set[int] = set()
    for raw_line in text.split("\n"):
        if not raw_line.strip():
            continue
        if any(ord(ch) < 32 for ch in raw_line):
            raise ValueError("read-only observer row contains unexpected control character")
        if len(rows) >= READONLY_MAX_ROWS:
            raise ValueError("read-only observer exceeded row cap")
        parts = raw_line.split()
        if len(parts) != 10:
            raise ValueError("read-only observer row has unexpected column count")
        if not all(token.isascii() and token.isdecimal() for token in parts[:5]):
            raise ValueError("read-only observer row has non-decimal identifier")
        pid, ppid, uid, ruid, pgid = (int(token) for token in parts[:5])
        if pid <= 0 or ppid < 0 or uid < 0 or ruid < 0 or pgid < 0:
            raise ValueError("read-only observer row has out-of-range identifier")
        if pid in seen_pids:
            raise ValueError(f"read-only observer saw duplicate PID {pid}")
        weekday, month_name, day_token, hms, year_token = parts[5:10]
        if weekday not in _C_WEEKDAYS or month_name not in _C_MONTHS:
            raise ValueError("read-only observer row has invalid C-locale date token")
        if not (
            day_token.isascii()
            and day_token.isdecimal()
            and 1 <= len(day_token) <= 2
            and not day_token.startswith("0")
            and year_token.isascii()
            and year_token.isdecimal()
            and len(year_token) == 4
            and _HMS_RE.fullmatch(hms) is not None
        ):
            raise ValueError("read-only observer row has malformed lstart field")
        year = int(year_token)
        if year < 1970 or year > 9999:
            raise ValueError("read-only observer row has out-of-range lstart year")
        hour, minute, second = (int(part) for part in hms.split(":"))
        try:
            parsed_dt = datetime.datetime(
                year,
                _C_MONTHS[month_name],
                int(day_token),
                hour,
                minute,
                second,
                tzinfo=datetime.timezone.utc,
            )
        except ValueError as err:
            raise ValueError("read-only observer row has invalid calendar lstart") from err
        if _C_WEEKDAYS[parsed_dt.weekday()] != weekday:
            raise ValueError("read-only observer row weekday disagrees with lstart date")
        seen_pids.add(pid)
        rows.append(
            {
                "pid": pid,
                "ppid": ppid,
                "uid": uid,
                "ruid": ruid,
                "pgid": pgid,
                "lstart": " ".join(parts[5:10]),
                "lstart_iso_utc": parsed_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "raw_line": raw_line,
            }
        )
    if not rows:
        raise ValueError("read-only observer produced no process rows")
    return rows


def readonly_process_snapshot(
    output_dir: Path,
    label: str,
    live_observers: dict[int, subprocess.Popen],
) -> dict:
    """Capture one fixed Darwin read-only /bin/ps snapshot with no signal authority."""
    if sys.platform != "darwin":
        raise ValueError("read-only process snapshot is supported only on darwin")
    if not isinstance(output_dir, Path) or not output_dir.is_absolute():
        raise ValueError("output_dir must be an absolute Path")
    if os.path.islink(output_dir) or not output_dir.is_dir():
        raise ValueError("output_dir must be an existing non-symlink directory")
    resolved_output_dir = output_dir.resolve(strict=True)
    if not isinstance(label, str) or _LABEL_RE.fullmatch(label) is None or ".." in label:
        raise ValueError("label must be a simple predeclared basename")
    if not isinstance(live_observers, dict):
        raise ValueError("live_observers must be a dict")
    if not isinstance(READONLY_REPO_ROOT, Path) or not READONLY_REPO_ROOT.is_absolute():
        raise ValueError("READONLY_REPO_ROOT must be an absolute pinned Path")
    repo_root = READONLY_REPO_ROOT.resolve(strict=True)
    if repo_root != READONLY_REPO_ROOT or not repo_root.is_dir():
        raise ValueError("READONLY_REPO_ROOT must be a canonical existing directory")
    if (
        not isinstance(READONLY_EXAMPLE_SHA256, str)
        or _SHA256_RE.fullmatch(READONLY_EXAMPLE_SHA256) is None
    ):
        raise ValueError("READONLY_EXAMPLE_SHA256 must be pinned before execution")

    exe_path = Path(READONLY_PS_ARGV[0])
    resolved_exe = exe_path.resolve(strict=True)
    exe_stat, exe_hashed_size, exe_sha256 = _hash_regular_file(resolved_exe)
    if exe_hashed_size != exe_stat.st_size:
        raise ValueError("fixed observer executable size changed during pinning")

    launcher_ruid = os.getuid()
    launcher_euid = os.geteuid()
    old_mask = signal.pthread_sigmask(signal.SIG_BLOCK, set())
    if signal.SIGTERM in old_mask:
        raise ValueError("read-only observer requires SIGTERM unblocked")
    old_handler = signal.getsignal(signal.SIGTERM)

    receipt_path = output_dir / f"{label}.receipt.json"
    fallback_path = output_dir / f"{label}.fallback-failure.receipt.json"
    stdout_path = output_dir / f"{label}.stdout.txt"
    stderr_path = output_dir / f"{label}.stderr.txt"

    pins = {
        "platform": sys.platform,
        "argv": list(READONLY_PS_ARGV),
        "argv_sha256": hashlib.sha256(
            json.dumps(list(READONLY_PS_ARGV)).encode("utf-8")
        ).hexdigest(),
        "env_keys": sorted(READONLY_PS_ENV),
        "cwd": str(repo_root),
        "output_dir_resolved": str(resolved_output_dir),
        "example_sha256": READONLY_EXAMPLE_SHA256,
        "launcher_ruid": launcher_ruid,
        "launcher_euid": launcher_euid,
        "executable_path": READONLY_PS_ARGV[0],
        "executable_resolved_path": str(resolved_exe),
        "executable_mode": oct(exe_stat.st_mode),
        "executable_uid": exe_stat.st_uid,
        "executable_gid": exe_stat.st_gid,
        "executable_size": exe_stat.st_size,
        "executable_sha256": exe_sha256,
    }
    receipt: dict = {
        "authority": "read-only",
        "signals": [],
        "label": label,
        "phase": "not-started",
        "request": pins,
        "receipt_path": str(receipt_path),
        "fallback_receipt_path": str(fallback_path),
        "stdout_path": str(stdout_path),
        "stderr_path": str(stderr_path),
        "pid": None,
        "requested_pgid": None,
        "launch_recorded": False,
        "actually_waited": False,
        "actual_exit": None,
        "timed_out": False,
        "timeout_boundary": None,
        "output_valid": False,
        "observation_success": False,
        "observer_reaped": False,
        "unresolved": False,
        "stdout_bytes": None,
        "stdout_sha256": None,
        "stderr_bytes": None,
        "stderr_sha256": None,
        "row_count": None,
        "self_row": None,
        "self_row_state": None,
        "primary_receipt_durable": False,
        "fallback_receipt_durable": False,
        "primary_error": None,
        "supplemental_errors": [],
        "disposition": "not-started",
    }

    receipt_fd: int | None = None
    stdout_fd: int | None = None
    stderr_fd: int | None = None
    stdout_closed = False
    stderr_closed = False
    child: subprocess.Popen | None = None
    parsed_rows: list[dict] | None = None
    waited = False
    first_error: BaseException | None = None
    primary_persist_failed = False
    primary_persisted_success = False
    handler_installed = False
    defer_term = True
    term_pending = False

    def record_error(err: BaseException) -> None:
        nonlocal first_error
        bounded = {"type": type(err).__name__, "message": str(err)[:1000]}
        if first_error is None:
            first_error = err
            receipt["primary_error"] = bounded
        else:
            receipt["supplemental_errors"].append(bounded)

    def handle_term(signum, frame) -> None:
        nonlocal term_pending
        if defer_term:
            term_pending = True
        else:
            raise InterruptedError("read-only observer interrupted by SIGTERM")

    def persist_primary() -> None:
        receipt["primary_receipt_durable"] = True
        payload = (json.dumps(receipt, indent=2) + "\n").encode("utf-8")
        try:
            _write_all_fsync(receipt_fd, payload)
        except BaseException:
            receipt["primary_receipt_durable"] = False
            raise

    def persist_fallback() -> None:
        fallback_fd: int | None = None
        receipt["fallback_receipt_durable"] = True
        payload = (json.dumps(receipt, indent=2) + "\n").encode("utf-8")
        try:
            fallback_fd = os.open(
                fallback_path,
                os.O_RDWR | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW,
                0o600,
            )
            _write_all_fsync(fallback_fd, payload)
        except BaseException as err:
            receipt["fallback_receipt_durable"] = False
            receipt["unresolved"] = True
            receipt["phase"] = "unresolved"
            receipt["disposition"] = "durability-failed"
            record_error(err)
        finally:
            if fallback_fd is not None:
                try:
                    os.close(fallback_fd)
                except BaseException as err:
                    receipt["fallback_receipt_durable"] = False
                    receipt["unresolved"] = True
                    receipt["phase"] = "unresolved"
                    receipt["disposition"] = "durability-failed"
                    record_error(err)

    try:
        receipt_fd = os.open(
            receipt_path,
            os.O_RDWR | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW,
            0o600,
        )
        stdout_fd = os.open(
            stdout_path,
            os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW,
            0o600,
        )
        stderr_fd = os.open(
            stderr_path,
            os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW,
            0o600,
        )
        try:
            persist_primary()
        except BaseException:
            primary_persist_failed = True
            raise

        signal.signal(signal.SIGTERM, handle_term)
        handler_installed = True
        child_deadline = time.monotonic() + READONLY_INITIAL_WAIT_SECONDS
        if term_pending:
            term_pending = False
            raise InterruptedError("read-only observer interrupted before launch")

        child = subprocess.Popen(
            list(READONLY_PS_ARGV),
            cwd=str(repo_root),
            env=dict(READONLY_PS_ENV),
            stdout=stdout_fd,
            stderr=stderr_fd,
            shell=False,
            start_new_session=True,
        )
        actual_pid = child.pid
        live_observers[actual_pid] = child
        receipt["pid"] = actual_pid
        receipt["requested_pgid"] = actual_pid
        receipt["phase"] = "launched"
        receipt["launch_recorded"] = True
        try:
            persist_primary()
        except BaseException:
            receipt["launch_recorded"] = False
            primary_persist_failed = True
            raise

        defer_term = False
        if term_pending:
            term_pending = False
            raise InterruptedError("read-only observer interrupted by SIGTERM")

        try:
            wait_exit = child.wait(timeout=max(0.0, child_deadline - time.monotonic()))
            waited = True
        except subprocess.TimeoutExpired:
            receipt["timed_out"] = True
            receipt["timeout_boundary"] = "initial-wait-5s"
            raise

        live_observers.pop(actual_pid, None)
        actual_exit = child.returncode if child.returncode is not None else wait_exit
        receipt["actually_waited"] = True
        receipt["actual_exit"] = actual_exit
        receipt["observer_reaped"] = actual_exit is not None
        receipt["unresolved"] = False

        fd_to_close = stdout_fd
        stdout_fd = None
        os.close(fd_to_close)
        stdout_closed = True
        fd_to_close = stderr_fd
        stderr_fd = None
        os.close(fd_to_close)
        stderr_closed = True

        stdout_size, stdout_sha256, raw_stdout = _read_bounded_stream(
            stdout_path, READONLY_MAX_STDOUT_BYTES
        )
        stderr_size, stderr_sha256, raw_stderr = _read_bounded_stream(
            stderr_path, READONLY_MAX_STDERR_BYTES
        )
        receipt["stdout_bytes"] = stdout_size
        receipt["stdout_sha256"] = stdout_sha256
        receipt["stderr_bytes"] = stderr_size
        receipt["stderr_sha256"] = stderr_sha256

        if actual_exit != 0:
            receipt["disposition"] = "nonzero-exit"
            raise ValueError(f"read-only observer exited nonzero: {actual_exit}")
        if raw_stdout is None:
            receipt["disposition"] = "stdout-oversize"
            raise ValueError(
                f"read-only observer stdout exceeded {READONLY_MAX_STDOUT_BYTES} bytes"
            )
        if raw_stderr is None:
            receipt["disposition"] = "stderr-oversize"
            raise ValueError(
                f"read-only observer stderr exceeded {READONLY_MAX_STDERR_BYTES} bytes"
            )
        if stderr_size > 0:
            receipt["disposition"] = "unexpected-stderr"
            raise ValueError("read-only observer produced unexpected stderr")

        parsed_rows = _parse_ps_snapshot(raw_stdout)
        receipt["output_valid"] = True
        receipt["row_count"] = len(parsed_rows)
        matched_self = next((row for row in parsed_rows if row["pid"] == actual_pid), None)
        if matched_self is not None:
            receipt["self_row"] = matched_self
            receipt["self_row_state"] = "observed"
        else:
            receipt["self_row"] = None
            receipt["self_row_state"] = "self_row_unavailable"
        receipt["phase"] = "finished"
        receipt["disposition"] = "succeeded"
        receipt["observation_success"] = True
    except BaseException as err:
        record_error(err)
    finally:
        defer_term = True
        if term_pending and first_error is not None:
            term_pending = False
            record_error(InterruptedError("read-only observer interrupted by SIGTERM"))
        if child is not None and not waited:
            wait_exit = None
            try:
                wait_exit = child.wait(timeout=READONLY_FINALLY_WAIT_SECONDS)
                waited = True
            except subprocess.TimeoutExpired as err:
                receipt["timed_out"] = True
                receipt["timeout_boundary"] = (
                    "initial-and-finally-wait"
                    if receipt["timeout_boundary"] == "initial-wait-5s"
                    else "finally-wait-20s"
                )
                record_error(err)
            except BaseException as err:
                record_error(err)
            if waited:
                live_observers.pop(child.pid, None)
                actual_exit = child.returncode if child.returncode is not None else wait_exit
                receipt["actually_waited"] = True
                receipt["actual_exit"] = actual_exit
                receipt["observer_reaped"] = actual_exit is not None
                receipt["unresolved"] = False
            else:
                live_observers[child.pid] = child
                receipt["actually_waited"] = False
                receipt["actual_exit"] = None
                receipt["observer_reaped"] = False
                receipt["unresolved"] = True
        if stdout_fd is not None:
            fd_to_close = stdout_fd
            stdout_fd = None
            try:
                os.close(fd_to_close)
                stdout_closed = True
            except BaseException as err:
                record_error(err)
        if stderr_fd is not None:
            fd_to_close = stderr_fd
            stderr_fd = None
            try:
                os.close(fd_to_close)
                stderr_closed = True
            except BaseException as err:
                record_error(err)
        if waited and stdout_closed and receipt["stdout_bytes"] is None:
            try:
                s_bytes, s_sha, _ = _read_bounded_stream(
                    stdout_path, READONLY_MAX_STDOUT_BYTES
                )
                receipt["stdout_bytes"] = s_bytes
                receipt["stdout_sha256"] = s_sha
            except BaseException as err:
                record_error(err)
        if waited and stderr_closed and receipt["stderr_bytes"] is None:
            try:
                e_bytes, e_sha, _ = _read_bounded_stream(
                    stderr_path, READONLY_MAX_STDERR_BYTES
                )
                receipt["stderr_bytes"] = e_bytes
                receipt["stderr_sha256"] = e_sha
            except BaseException as err:
                record_error(err)
        if term_pending:
            term_pending = False
            record_error(InterruptedError("read-only observer interrupted by SIGTERM"))
        if (
            first_error is not None
            or receipt["supplemental_errors"]
            or not waited
            or receipt["actual_exit"] != 0
            or not receipt["output_valid"]
            or receipt["unresolved"]
            or primary_persist_failed
        ):
            receipt["observation_success"] = False
            if receipt["unresolved"]:
                receipt["phase"] = "unresolved"
                receipt["disposition"] = "unresolved"
            elif child is None:
                receipt["phase"] = "not-started"
                if receipt["disposition"] in ("not-started", "succeeded"):
                    receipt["disposition"] = (
                        "interrupted"
                        if isinstance(first_error, InterruptedError)
                        else "prelaunch-failed"
                    )
            else:
                receipt["phase"] = "failed"
                if receipt["disposition"] in ("not-started", "succeeded"):
                    receipt["disposition"] = (
                        "interrupted"
                        if isinstance(first_error, InterruptedError)
                        else "failed"
                    )
        if receipt_fd is not None and not primary_persist_failed:
            try:
                persist_primary()
            except BaseException as err:
                primary_persist_failed = True
                receipt["observation_success"] = False
                receipt["phase"] = "unresolved" if receipt["unresolved"] else "failed"
                if receipt["disposition"] == "succeeded":
                    receipt["disposition"] = "failed"
                record_error(err)
            if term_pending:
                term_pending = False
                record_error(InterruptedError("read-only observer interrupted by SIGTERM"))
                receipt["observation_success"] = False
                receipt["phase"] = "unresolved" if receipt["unresolved"] else "failed"
                if receipt["disposition"] == "succeeded":
                    receipt["disposition"] = "interrupted"
                if not primary_persist_failed:
                    try:
                        persist_primary()
                    except BaseException as err:
                        primary_persist_failed = True
                        record_error(err)
            primary_persisted_success = (
                receipt["observation_success"] and receipt["primary_receipt_durable"]
            )
        if receipt_fd is not None:
            fd_to_close = receipt_fd
            receipt_fd = None
            try:
                os.close(fd_to_close)
            except BaseException as err:
                receipt["observation_success"] = False
                record_error(err)
        if handler_installed:
            try:
                signal.signal(signal.SIGTERM, old_handler)
            except BaseException as err:
                receipt["observation_success"] = False
                record_error(err)
        try:
            signal.pthread_sigmask(signal.SIG_SETMASK, old_mask)
        except BaseException as err:
            receipt["observation_success"] = False
            record_error(err)
        if term_pending:
            term_pending = False
            record_error(InterruptedError("read-only observer interrupted by SIGTERM"))
            receipt["observation_success"] = False
            receipt["phase"] = "unresolved" if receipt["unresolved"] else "failed"
            if receipt["disposition"] == "succeeded":
                receipt["disposition"] = "interrupted"
        late_fault_after_primary = primary_persisted_success and (
            first_error is not None or bool(receipt["supplemental_errors"])
        )
        if late_fault_after_primary:
            receipt["observation_success"] = False
            receipt["phase"] = "unresolved" if receipt["unresolved"] else "failed"
            if receipt["disposition"] == "succeeded":
                receipt["disposition"] = (
                    "interrupted"
                    if isinstance(first_error, InterruptedError)
                    else "failed"
                )
        if primary_persist_failed or late_fault_after_primary:
            persist_fallback()

    if first_error is not None:
        try:
            setattr(first_error, "observer_receipt", dict(receipt))
        except Exception:
            pass
        raise first_error
    return dict(receipt, rows=parsed_rows)


def check_workload_primary_absence(
    snapshot: dict,
    authenticated_primaries: list[dict],
) -> dict:
    """Conservatively check finite authenticated workload PID and PGID absence."""
    if not isinstance(snapshot, dict):
        raise ValueError("snapshot must be a dict")
    if "process_identity" in snapshot or "leaseReleaseSafe" in snapshot:
        raise ValueError("workload lease keys are invalid in a read-only snapshot")
    if (
        snapshot.get("authority") != "read-only"
        or snapshot.get("signals") != []
        or snapshot.get("observation_success") is not True
        or snapshot.get("output_valid") is not True
        or snapshot.get("actually_waited") is not True
        or snapshot.get("actual_exit") != 0
        or snapshot.get("observer_reaped") is not True
        or snapshot.get("unresolved") is not False
        or snapshot.get("primary_receipt_durable") is not True
    ):
        raise ValueError("workload absence requires a valid successful read-only snapshot")
    rows = snapshot.get("rows")
    if not isinstance(rows, list) or not rows:
        raise ValueError("valid read-only snapshot must contain parsed rows")
    if not isinstance(authenticated_primaries, (list, tuple)):
        raise ValueError("authenticated_primaries must be a finite list of receipts")

    observer_pid = snapshot.get("pid")
    target_pids: set[int] = set()
    target_pgids: set[int] = set()
    for entry in authenticated_primaries:
        if not isinstance(entry, dict):
            raise ValueError("each authenticated primary must be a dict")
        pid = entry.get("pid")
        pgid = entry.get("pgid")
        if (
            isinstance(pid, bool)
            or not isinstance(pid, int)
            or pid <= 0
            or isinstance(pgid, bool)
            or not isinstance(pgid, int)
            or pgid <= 0
        ):
            raise ValueError("authenticated primary must carry positive integer pid and pgid")
        if observer_pid is not None and (pid == observer_pid or pgid == observer_pid):
            raise ValueError("observer PID must not be included in workload primary roster")
        target_pids.add(pid)
        target_pgids.add(pgid)

    matched_pids: set[int] = set()
    matched_pgids: set[int] = set()
    for row in rows:
        if not isinstance(row, dict):
            raise ValueError("snapshot row must be a dict")
        row_pid = row.get("pid")
        row_pgid = row.get("pgid")
        if (
            isinstance(row_pid, bool)
            or not isinstance(row_pid, int)
            or row_pid <= 0
            or isinstance(row_pgid, bool)
            or not isinstance(row_pgid, int)
            or row_pgid < 0
        ):
            raise ValueError("snapshot row must carry integer pid and pgid")
        if row_pid in target_pids:
            matched_pids.add(row_pid)
        if row_pgid in target_pgids:
            matched_pgids.add(row_pgid)
        if row_pid in target_pgids:
            matched_pgids.add(row_pid)
        if row_pgid in target_pids:
            matched_pids.add(row_pgid)

    return {
        "authority": "read-only",
        "signals": [],
        "snapshot_pid": observer_pid,
        "self_row_state": snapshot.get("self_row_state"),
        "self_row": snapshot.get("self_row"),
        "checked_primary_count": len(authenticated_primaries),
        "matched_pids": sorted(matched_pids),
        "matched_pgids": sorted(matched_pgids),
        "primary_absence_observed": not matched_pids and not matched_pgids,
        "proves_target_idle": False,
        "proves_lock_absence": False,
        "proves_descendant_termination": False,
        "proves_lifecycle_identity": False,
        "proves_previous_waits": False,
        "proves_source_or_output_validity": False,
    }
```
<!-- F-X377:readonly-process-snapshot:end -->
