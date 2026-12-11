# F-X356, code microscope, pass 1

**Reviewed**: work/f-x356-codex working diff against immutable HEAD/Base de1e675c54218581ff2bc7e5c08a9c036fcf5fd0. Three tracked files,40insertions and23deletions. Exact diff SHA-256400de6f07a285ed020c7ded5413a46d5de6b3ab7ae251375067becaa4cd4bed5. The two existing CLI integration entrypoints contain three setup changes,17insertions and18deletions. Remaining diff is factual plan reconciliation. Ignored progress is part of the frozen handoff, not an additional tracked delivery change.

**Reviewer**: Codex independent agent /root/contract_337. Implementer was the separate agent /root/contract_334. This pass changes only this review file. No source fixes, Cargo executions, target writes, commits or status changes.

**Verdict**: 0 defects,0 smells,0 nitpicks. The scoped implementation satisfies its approved test-only contract. Final integrated acceptance remains pending.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## Scope and source authentication

Read approved worker plan, cited HLD10 signature/report-output contract, progress, canonical microscope command and its generated adapter. The adapter source SHA2e131f65 matches the actual command. CURRENT_SPRINT and BACKLOG both say in-progress with codex ownership. Worker HEAD/branch match the frozen receipt. No held worktree was read.

Evidence root is /private/tmp/s961-f356-codex-implementation. Independently authenticated FROZEN-SOURCE.json SHA4a91579873f7a888ec5d94030660ceeca3482aacfcd04668fd263f1853de3ce5, STATIC-RESULT.json SHAe1c1dc2205a1b8292aadad55686f8dfbc273924d14e840872bb8251d558e81c1, live git diff and review-source.diff. All383fixed-input hashes match the worker. Comparing claim and fixed manifests finds exactly the two integration test sources changed, with381other captured inputs unchanged.

Word source0cdbc54ae90cef32e4a354a96ad71df165f1c0897d515e2935441c889adc42b8, PowerPoint e733b4c9a3dd2a5d4a9c07c49c2f099fc632925cac6ee895e5b5cfd4fa1666ff, plan79e06eff895175139cdea29e025883e87e26f20833ed0a4a79d57e1744370d82 and progress4a76cc5ff80476faec08d50a827fe6f569bea4c4a925d319910227aeabc31806 match both frozen snapshot and worker. All six retained final artifact hashes match. The Word and PowerPoint product CLI executables match their preserved baseline artifacts byte-for-byte at024b85c9 and7420c503. No product change is inferred from newly linked test binaries.

## Acceptance challenge

At crates/rdocx-cli/tests/integration.rs:7755 and crates/rpptx-cli/tests/integration.rs:4120, the reader is dropped before output can spawn a child. Moving only the writer into stdout cannot introduce a new reader. A parent-retained writer cannot restore reader availability. This removes the actual scheduling dependency without delaying the process or relaxing the BrokenPipe policy.

Inspected the complete nested signing/JSON cases and assertions, including exit1, Error prefix, no panic, unchanged original input, no verification output package, and reopened signing output with cryptographically_valid and coverage_complete. Every assertion line in both entire integration files is byte-identical to Base. Eight sign/verify text/JSON legs remain exercised by the two named signature tests.

At crates/rpptx-cli/tests/integration.rs:659, the short valid-validation report uses the same no-reader precondition while retaining exit0/empty-stderr assertions. This preserves the distinction between validation and signature reporting. The Word validation route was not unnecessarily rewritten.

The separate streaming helpers at crates/rdocx-cli/tests/integration.rs:43 and crates/rpptx-cli/tests/integration.rs:47 still read exactly64bytes before closing. Independently compared complete helper sections and their large-report caller tests against Base and authenticated the FIXED-SOURCES helper/test hashes. They are unchanged, including the Word long corrupt report and PowerPoint text/outline cases. No regression was replaced by a smaller fixture.

The existing public command probe keeps its writer open in the parent while the child runs, so it also discriminates the relevant retained-writer case. Its ten rows assert ordinary unsigned text/JSON reports with a live reader versus Error-prefixed report failure without a reader for both CLIs, plus valid presentation validation in both states. Inspected actual fixture and driver assertions, not only the claimed row count. No-reader stdout is honestly unavailable, not invented as captured empty bytes.

The official [pipe documentation](https://doc.rust-lang.org/std/io/fn.pipe.html) and [PipeWriter documentation](https://doc.rust-lang.org/std/io/struct.PipeWriter.html) identify stabilization in1.87, below the workspace1.93MSRV. The [Command documentation](https://doc.rust-lang.org/std/process/struct.Command.html#method.output) supports the selected configured-stdout/output lifecycle. Local toolchain rustdoc/source files were unavailable, so these primary web docs were checked. Their current std1.100 label is distinct from the actual pinned1.97.1 compiler evidence and does not constitute three-host execution.

## Audited execution evidence

Recorded executions were consumed after authenticating source, artifacts, assertions and actual outcomes. This reviewer did not impersonate them as independent reruns or repeat broad suites.

- Claim-Base six focused tests pass. This intermittent predecessor success is not RED.
- Fixed six tests pass and all original signature/publication assertions remain. Changed-CLI all-target check passes.
- The two precise null-sink source variants and retained negative binaries hash-match their receipts. Cargo exits101 after both unchanged Error-prefix assertions actually fail. There is no compilation-error kill. Exact fixed restoration follows, then six fresh focused tests pass.
- Twenty identified repeat processes contain30named successful outcomes, ten repeats of each affected short-report test. Verified every repeat log hash and zero child exit. These are semantic repeats, not timing/RSS evidence.
- Fmt and strict changed-CLI all-target Clippy actual0. Verified their log hashes. Final prose0,26adapters in sync and diff-check0 log hashes match STATIC-RESULT and frozen source guard.

The actual F337 historical first CLI log hashes to d9abb430 and contains128passed/1failed. Its isolated recheck is1passed and subsequent full recheck129passed, authenticated separately. The archived CLI artifact059a935d and original40-call diagnostic match their hashes. The diagnostic retains30early-close errors and10late ordinary unsigned verdicts, not a deterministic Base assertion failure at this new claim. Its Word test source b6d024b5 equals the actual current claim Base.

HISTORICAL-RACE-AUTHENTICATED.json initially labelled one post-fix live hash as predecessor. The preserved HISTORICAL-RACE-CONTINUATION.json explicitly corrects that label to the original preflight/Base source b6d024b5, with fixed0cdbc54a identified separately. The final plan discloses the correction. No original receipt, actual result or historical product boundary was silently rewritten.

## Not found

Correctness: zero additional defects in reader lifetime, Command ownership or process output collection. Contract: A1-A5 covered with actual source-bound outcomes and retained limits. Panics: no new untrusted-input panic, the existing test setup unwraps do not change product failure behavior. OOXML: no serializer, schema order, preservation or XML placement change. Tests: no weakened assertion or fixture, semantic negative controls fail as required. Structure: no new helper abstraction, dependency, feature, public API or test binary. Outside scope: zero newly confirmed product/resource findings.

## Remaining qualification

Full integrated CLI union,49-entry hash harness and three-host qualification remain due. No hash baseline was rerecorded. Existing historical F337 hash observations retain their own source boundary and do not supply a new final F356 full gate. No native application, Python/WASM binding or timing/RSS claim is added by these test-only edits. Preparation/integration are the caller's next workflow phase, not work performed inside this review.

The pass ends with this report. Worker write ownership returns to INT.
