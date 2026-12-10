# F-X356, Make closed-stdout CLI checks wait for a pipe with no reader

**Status**: completed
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

- [x] Independent contract review and INT approval, then claim and start.
- [x] Confirm current test locations, source identities and no conflicting writer.
- [x] Repair the two signature tests and one validation test, preserving all assertions.
- [x] Actual affected-test GREEN, bounded repeats, null-sink RED and exact restored GREEN.
- [x] Scoped checks and independent microscope until0defects0smells0nitpicks.
- [ ] INT integration and final qualification under the workflow, no push or final acceptance shortcut.

## Open questions

No unresolved product decision. Q-S961-INT-72 is answered by the standing instruction to adopt the INT recommendation and fix every finding. Independent contract review passed with 0 defects, 0 smells and 0 nitpicks, followed by INT approval and the actual claimed Base recorded below.


## INT approval

The INT approves this bounded contract after independent design pass1 reports0defects0smells0nitpicks, report SHA-256 `59eba315b26dae5150e0b360117e2ec84c4fd784cf689cf150b4b9e2b12799c8`. The standing Q-S961-INT-72 ruling supplies the product decision. Actual claim-Base applicability, implementation, negative controls, scoped checks and microscope remain required. Approval policy must pass before claim. No final integrated gate, three-host or publication result is implied.

## Actual claim and implementation start

Codex claims work/f-x356-codex from de1e675c54218581ff2bc7e5c08a9c036fcf5fd0 after the actual claim and running-state policy gates. The original approved test sources remain Word b6d024b5 and PowerPoint 74085632. START-PREFLIGHT.json and claim-inputs.json preserve the actual 383-input source/config closure and fresh exclusive target. The current predecessor focused batch is retained with its actual outcomes, separate from the historical intermittent F337 assertion failure. The existing assertions remain the regressions, with no new test binary. No final acceptance or product output delta is implied.

## Actual local evidence and review freeze

The actual claim-Base batch passes six selected tests, three per CLI. This successful intermittent predecessor observation is not called RED. The historical F337 first full CLI failure remains actual assertion RED at 128 passed and 1 failed, with isolated 1 passed and later full 129 passed retained separately. HISTORICAL-RACE-AUTHENTICATED.json rehashes those logs and the archived executable 059a935d. The original 40-call diagnostic retains 30 Broken pipe errors and 10 ordinary empty-stderr unsigned verdicts. Its frozen Word test source equals claim Base b6d024b5. HISTORICAL-RACE-CONTINUATION.json corrects one bookkeeping label: a live hash read after the authorized setup fix was initially named predecessor. It is the fixed 0cdbc54a hash. The authentic predecessor b6d024b5 is bound by START-PREFLIGHT and the actual base RESULT. The original receipt remains unchanged, and no outcome or execution is relabelled.

The implementation changes exactly the two existing integration entrypoints and three short-report setups. Word test source is 0cdbc54ae90cef32e4a354a96ad71df165f1c0897d515e2935441c889adc42b8 and PowerPoint e733b4c9a3dd2a5d4a9c07c49c2f099fc632925cac6ee895e5b5cfd4fa1666ff. All other 381 captured source/config/sample/script inputs remain byte-identical to claim. Both 64-byte streaming helpers and their large-report tests are unchanged. No assertion, fixture, product source, HLD, API, dependency, feature or test binary was added or weakened.

Actual changed-CLI all-target cargo check passes. Fixed focused GREEN passes all six selected tests, preserving all eight sign/verify text/JSON cases and existing publication, validity, input and error assertions. Ten public command controls compare the same unsigned inputs with live readers and pipes whose reader is closed before spawn. Ordinary verification returns exit 1 with its unsigned report and empty stderr. No-reader verification returns exit 1 with Error-prefixed stderr. Valid presentation validation retains exit 0 and empty stderr in both conditions. Closed stdout has no captured reader, so those probe rows record stdout as unavailable rather than inventing captured bytes. No sleeps or timing assertion are used.

One precise negative per CLI substitutes a writable null sink only in its signature test. Both actually fail the unchanged Error-prefix assertion, Cargo child 101, with no compilation failure. The negative binaries and source variants are retained. Both fixed files are restored exactly, followed by a fresh six-test GREEN. Ten sequential focused repeats then pass all three affected tests: 20 identified test-binary processes and 30 named outcomes, all source guards true. The Word and PowerPoint product CLI executables remain unchanged from baseline at 024b85c9 and 7420c503. Baseline, fixed-before-negative and negative artifacts remain preserved separately, along with the final restored artifacts.

Fmt and strict changed-CLI all-target Clippy pass. These are source-bound scoped semantic observations under pinned Rust 1.97.1, pinned oracle/Python 3.12 PATH, locked/offline/jobs 2, stack 8388608 and consistent TEST/DEV opt-level 1. The original physical worker exclusively owns its target and runtime TMPDIR. No timing, RSS, full CLI, full hash, native application or three-host execution is claimed. Receipt/log/artifact hashes and the 383-input manifests remain under /private/tmp/s961-f356-codex-implementation.

The product-source lease has returned to INT for F343. No further product, test or HLD edit is permitted without a renewed lease and affected evidence. Independent microscope until 0 defects, 0 smells and 0 nitpicks remains pending. Preparation and integration remain pending. The plan stays approved, and final integrated CLI union, 49-entry hash harness and three-host qualification remain due. The baseline is unchanged at a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. Historical F337 hash observations retain their own full-source identity, without supplying an unperformed final hash result on this claim. No commit, push, canonical status or delivery-ledger change occurred.

## Final sprint acceptance preparation

INT fully read authentic independent code microscope pass1,384a1053be5d1219eed4b9fcc14c8e2d49aa1d49b24b28712ee466044470cba0, actual0defects0smells0nitpicks. All scoped local implementation items pass as recorded above, including the distinct historical assertionRED, actual claimBase applicability, fixed/restored six-test batches, ten public controls, two null-sink semanticREDs,20repeat processes/30named outcomes, changed-CLI all-target check/strictclippy, fmt, prose and adapters. Current383source inputs still match the reviewed frozen manifest. Preparation changes only this factual checklist/evidence note and progress, not tests or product. HLD impact is none.

The structured handoff uses sprint-final-acceptance. The plan stays approved. Full integrated CLI union,49entry hash harness and three-host qualification remain pending at final acceptance. Applicable oldF337hash observations stay attributed, not a new execution on this source. The baseline remains a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. No AS_BUILT, SPRINT_TRACKER, sprint status, source or API change is part of worker preparation. Integration records reviewed status and does not claim a formal LOCAL provider completion. No push.

Root temporarily retained this worker/target for a separate read-only canonicalUNC investigation, whose actual388pre/post identities match and explicit release is recorded before preparation. Its16wrong public observations are separately registered as Q82/F360. They do not change this test-only repair or its unchanged product producer identity. This preparation does not claim that unrelated finding fixed.
