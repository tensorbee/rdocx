# F-X356, Make closed-stdout CLI checks wait for a pipe with no reader

**Status**: approved
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

## Problem

The signature I/O regressions spawn a CLI with piped stdout, then close its reader in the parent (`crates/rdocx-cli/tests/integration.rs:7752-7768`, `crates/rpptx-cli/tests/integration.rs:4118-4134`). Scheduling can let the child finish its short report first. Unsigned verification then returns its ordinary verdict1 with empty stderr, failing the Error prefix assertion. F-X337's frozen first CLI run has actual128passed1failed, followed by isolated1passed and whole129passed on identical sources. Both observations are retained, not called an unchanged first-pass gate.

Pin: canonical822b88a6, with the F-X356 registration and no CLI product changes. A separate actual40-call probe on F-X337's authenticated executable observed30early-close Broken pipe errors and10late-close empty-stderr verdicts. This is the existing test's scheduling defect. The diagnostic's100ms delay demonstrates the assumption, and will not become shipping synchronization. Evidence is `~/rdocx-temp-custody-20261112/s961-f337-impl-1/codex-final-1/s961-f337-cli-stdout-race.json`.

## Spec reference

- `docs/hld/10-bindings-spec.md`, signature CLI paragraph5511-5523: sign and verify propagate output errors as exit1, sign publishes before reporting, and input remains unchanged.
- Rust standard library `std::io::pipe`, https://doc.rust-lang.org/std/io/fn.pipe.html, inspected2026-11-14. The documented stable version is1.87.0, below this workspace's1.93 MSRV. It returns concrete `Result<(PipeReader, PipeWriter)>`, corresponding to anonymous pipes on Unix and Windows. A private Rust1.97.1 smoke probe compiled the exact API and observed a child unable to write after the reader was dropped. This smoke probe is API feasibility evidence, not a product gate or a three-host claim.

## Approach

Change only the two existing integration entrypoints. In each signature test iteration, create `let (reader, writer) = std::io::pipe().unwrap()`, drop the reader before spawning, move the writer into `Command::stdout`, and use `output()` with stderr piped. There is no reader for the child to race. Keep all assertions and fixtures, including Error prefix, exit1, absence of panic, unchanged input, signature cryptographic/coverage validity and no verify output package. Explicitly remove the unnecessary mutable Child and post-spawn reader drop.

Apply the same already-closed pipe setup to the PowerPoint short valid-report test `validate_keeps_its_verdict_when_the_reader_closes_stdout`, whose current comment incorrectly assumes the parent always runs first (`crates/rpptx-cli/tests/integration.rs:653-671`). Its exit0 and empty-stderr assertions remain unchanged. This is the same test-precondition repair, with no validation policy change.

Retain each `cli_with_closed_stdout` helper. Those helpers deliberately read64bytes before closing and their callers use large reports, testing a reader that departs during streaming. Word validation uses a3000-part corrupt report through that helper. They serve a distinct existing coverage case and are not the short-report spawn/drop assumption. No general helper, abstraction, new test binary, new dependency or new module is needed.

No product source, public Rust/Python/WASM signature, XML output, numeric behavior, resource budget or binding contract changes. SemVer has no public API or behavior delta. No blanket change to BrokenPipe handling is authorized.

## Consumer map

| Rule | Entry points and outputs | Provider and caller policy | Lifecycle compared |
|---|---|---|---|
| Signature output errors | Word and PowerPoint `fx240_text_and_json_io_failures_exit_one_without_panicking` | Existing CLI sign and verify commands, existing Error and exit1 contract | Input save, child report, error, signed output reopen and verification |
| Validation verdict survives output failure | PowerPoint `validate_keeps_its_verdict_when_the_reader_closes_stdout` | Existing CLI validate dispatch preserves valid verdict | Valid deck creation, closed pipe report, exit0 and empty stderr |
| Reader departs after prefix | Both existing `cli_with_closed_stdout` helpers and their existing streaming callers | Retained behavior and current assertions | Actual64byte read, close, child exit |

## Behavior contracts and evidence

| Surface | Exact boundary | Primary source | Discriminator |
|---|---|---|---|
| Signature reports | Four cases per CLI: sign/verify crossed with text/JSON, all report I/O errors exit1 and start stderr with Error, no panic | HLD10 signature CLI paragraph, current tests and CLI dispatch | Reader is dropped before any child exists. Existing saved-output checks remain |
| Valid PowerPoint report | No-reader pipe still returns exit0 with empty stderr | Existing validation test and dispatch | No post-spawn scheduling assumption |
| Ordinary output | Captured report with a live reader is unaffected | Product source unchanged | Control runs ordinary verification on the same unsigned package, exit1 with unsigned report rather than I/O error |

## Dependency readiness

No dependency. Confirm current branch/status, source hashes and current tests at claim. F-X337 is a separate Markdown worker and does not edit either test file. Only one writer will own this claimed worktree. Independent design approval and the two-writer limit still apply before implementation.

## Acceptance criteria

| ID | Input | Expected observation | Consumers and local evidence | Final debt |
|---|---|---|---|---|
| A1 | Signature text and JSON, sign and unsigned verify | Pre-existing eight cases keep all error, input and signed-package assertions, with no scheduling dependency | Both existing named tests on claimed Base/fix, actual initial historical RED retained, fixed GREEN and bounded repeats | Integrated CLI and three-host gate |
| A2 | Valid PowerPoint validate report to already-closed pipe | exit0, empty stderr | Existing named validation test | Integrated CLI and three-host gate |
| A3 | Reader available or unavailable before spawn | Actual unsigned verdict/report with reader, versus Error and exit1 without reader | Bounded concrete command probe, no sleep in fixed path | No native application claim |
| A4 | stdout wrongly changed to a sink | Signature regression fails its existing assertions | One precise negative control replacing the closed pipe with `Stdio::null()` in each signature test, actual assertion failure, then exact restore | None |
| A5 | Existing streaming helpers | Same prefix-reading setup and callers retained | Diff review and scoped affected CLI tests, no weakening of assertions | Full CLI union |

## Test matrix

| Case | Expected | Wrong behavior rejected |
|---|---|---|
| Word and PowerPoint sign, text/JSON | Valid package published, report fails clearly | Dropped signing assertions or swallowed error |
| Word and PowerPoint unsigned verify, text/JSON | Input unchanged, no package emitted, report fails clearly | Mistaking ordinary unsigned verdict for BrokenPipe proof |
| Valid deck validate | Verdict succeeds despite closed report | Applying signature-command error policy to validation |
| Null sink negative control | Actual signature assertions fail | A writable sink substituted for a broken pipe |
| Existing prefix consumers | Retained64byte read and output/error policy | Removing reader-departs-during-write coverage |

## Rejected alternatives

- Sleeps after spawn preserve the race and slow the suite.
- Relaxing stderr or exit assertions loses the signature output-error contract.
- Closing a parent-created reader after spawn repeats the defect.
- `Stdio::null()` accepts writes and cannot test BrokenPipe.
- New OS-specific unsafe pipe code or another dependency is unnecessary with the workspace MSRV.

## Test plan

Test gate: regression. Preserve actual historical failing invocation, exact frozen executable/source and successful reruns as separate evidence. At claim, run the existing affected tests on the predecessor for applicability, retaining their actual outcome, without falsely requiring this intermittent defect to fail every run. The first full F-X337 failure is the actual predecessor assertion RED. The controlled early/late diagnostic proves the cause. The fixed no-reader setup must pass every affected named test and10sequential focused repeats. Use one existing binary per CLI, Cargo locked/offline/jobs2, pinned toolchain, stack8MiB and exclusive targets. No timing/RSS claim.

Run the precise null-sink negative control once per CLI signature test, expect assertion exit101, restore exact sources and re-run fixed focused tests. Cargo check while iterating, fmt, changed-crate all-target strict Clippy, prose and adapters are scoped gates. Full CLI suites and the unchanged49-entry harness belong to the integrated union, consuming applicable frozen current hash evidence locally where exact inputs remain unchanged. No baseline write. No external oracle, Word session or Python binding claim is earned by these test-only changes.

## HLD impact

None. Existing HLD10 signature/validation contracts remain unchanged, the diff repairs test preconditions only. HLD14 already registers the story.

## Risk routing

None for the product diff, which changes existing test setup only. No public API, serializer, grammar or feature flag changes. The normal scoped regression/microscope and final integrated union remain mandatory. Status and completion metadata must run the pinned256-test policy suite with2skipped after each transaction under WORKFLOW.

## Hash harness

Expected unchanged. No product or sample source changes. Preserve the49-entry baseline. Applicable F-X337 frozen-source49-match evidence is separate from F-X356 final integrated verification.

## Implementation checklist

- [ ] Independent contract review and INT approval, then claim and start.
- [ ] Confirm current test locations, source identities and no conflicting writer.
- [ ] Repair the two signature tests and one validation test, preserving all assertions.
- [ ] Actual affected-test GREEN, bounded repeats, null-sink RED and exact restored GREEN.
- [ ] Scoped checks and independent microscope until0defects0smells0nitpicks.
- [ ] Prepare and integrate under the workflow, no push or final acceptance shortcut.

## Open questions

No unresolved product decision. Q-S961-INT-72 is answered by the standing instruction to adopt the INT recommendation and fix every finding. Independent contract review remains pending, so this draft cannot be claimed.


## INT approval

The INT approves this bounded contract after independent design pass1 reports0defects0smells0nitpicks, report SHA-256 `59eba315b26dae5150e0b360117e2ec84c4fd784cf689cf150b4b9e2b12799c8`. The standing Q-S961-INT-72 ruling supplies the product decision. Actual claim-Base applicability, implementation, negative controls, scoped checks and microscope remain required. Approval policy must pass before claim. No final integrated gate, three-host or publication result is implied.
