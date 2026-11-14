# F-X356, design contract, pass 1

**Reviewer**: Codex agent `/root/contract_337`, independent of the INT designer.

**Reviewed**: Draft `.claude/plans/F-X356-design.md`, SHA256 `5390a76a7a060991912de075aac3c906373c057e17fae17657cd58b4462f36b3`, against the registered S96.1 story, current affected tests, CLI dispatch, HLD10 signature contract and canonical design/risk guidance. Canonical source was observed at `2a663f88`. The plan's earlier pin is historical and implementation must re-authenticate its claimed Base.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Suitable for INT design approval. This review does not approve or claim the story and does not mark any implementation test complete.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Contract closure

The registered size S, dependency none and regression gate match the draft. Source inspection finds exactly the three short-report post-spawn reader drops covered by the plan: Word and PowerPoint signature tests and PowerPoint's valid validation report. Both existing `cli_with_closed_stdout` helpers read exactly 64 bytes before closing, and the separate large-report callers remain in scope as preserved controls. The draft distinguishes their streaming coverage from the faulty short-report precondition.

The proposed reader is dropped before spawning any child, so child scheduling cannot turn the setup into a writable pipe. The writer is moved into the existing Command's stdout, stderr remains captured and `output()` waits for the child. No new abstraction, dependency, shipping file or public API is needed. The [official Rust pipe documentation](https://doc.rust-lang.org/std/io/fn.pipe.html), independently inspected on 2026-11-14, confirms the concrete `Result<(PipeReader, PipeWriter)>` signature, stabilization in 1.87.0 and Unix/Windows anonymous pipe mapping. This is below the workspace's 1.93 MSRV. The designer's separately reported smoke compile is feasibility evidence, not independently rerun implementation evidence.

The actual command dispatch distinguishes signing/verification output errors from ordinary commands' BrokenPipe handling. HLD10's signature paragraph and the existing assertions agree: exit 1, Error prefix, no panic, unchanged input and valid published signed package despite report failure. The valid presentation validation test retains exit 0 and empty stderr. The draft preserves all eight signature combinations across both CLIs and their publication/readback assertions.

A1 through A5 map the complete intake promise. Their discriminators retain the historical intermittent assertion failure, require fixed affected-test GREEN and ten sequential repeats, compare live-reader output with no-reader behavior, and require one actual null-sink assertion RED per signature test followed by exact restoration and GREEN. The null sink is correctly rejected as a replacement for a broken pipe. No sleep is used as fixed synchronization. The plan does not require an intermittent predecessor to fail on demand or promote a diagnostic delay into the product test.

The retained 40-call receipt has 30 early-close Error results and ten delayed-close empty-stderr unsigned verdicts. The initial F337 failure and later passing runs remain separate observations. Current test file hashes are `b6d024b5` for Word and `74085632` for PowerPoint. Actual F356 predecessor applicability checks, fixed runs, negative controls, repeats, formatting, Clippy, prose, adapter checks and independent implementation microscope remain due. No Cargo, native oracle, timing or whole-suite gate was run for this contract review.

## Scope and remaining gates

Public signatures, units, XML placement, bindings, serialized output and SemVer behavior are unchanged, so those additional design obligations are inapplicable. Risk routing none is appropriate for the bounded test setup change. HLD impact none preserves the existing product contract. The 49-entry baseline remains unchanged, with final integrated CLI and three-host qualification explicitly pending. No new outside finding was confirmed. Canonical write ownership returns to the INT when this report is written.
