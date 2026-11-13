# F-X304, microscope, pass 2

**Reviewed**: the uncommitted working diff in worker `rdocx-s961-f-x304-claude`, branch `work/f-x304-claude`, Base `7f4181d8`. 17 files, +2545/-729. The live `git diff` and `remediation-1/F-X304-final-r1.diff` both hash to `d2d166a57198e24881e143e88f8a65b543b349ec5bcef31c35567722d2147885`, checked at the start and at the end of this pass. `FROZEN_IDENTITY.json` hashes to `5640b673...0686b`, as `RUNS.json` records.
**Verdict**: 0 defects, 0 smells, 3 nitpicks

Independent reviewer, same rules as pass 1. I changed no code and no tracked file, and I ran no cargo build. The only scratch work was one source reconstruction under `/private/tmp/s961-f304-mic2-src`. It used `git archive 7f4181d8` with the pass 1 diff, the remediation diff and `predecessor-instrumentation-3.diff` each applied by `git apply`. I removed it afterwards.

## Scope of the remediation

I applied the pass 1 diff and the r1 diff to separate Base exports and compared the resulting trees. Six files differ: `rdocx-py` `document.rs`, `test_core.py` and `test_rendering_threads.py`, `rpptx-py` `presentation.rs` and `test_documented_examples.py`, and `docs/hld/12-testing-strategy.md`. Every Rust hunk sits inside `#[cfg(test)]` code. That is the admission function and the fx304 tests in `document.rs` from line 23131, and `mod fx260_visit_tests` in `presentation.rs` from line 5899. No product code changed since pass 1, so the pass 1 product conclusions carry forward unchanged.

The predecessor product hunks in `predecessor-instrumentation-3.diff` are byte-identical to `-2` after dropping the test hunks. With `-3` applied to Base, the fx304 Rust test sections in both crates equal the candidate's after whitespace normalisation.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx-py/src/document.rs:23162` and `crates/rpptx-py/src/presentation.rs:6143`. The in-process `pyo3 link library` check compares the library named by the frozen record with the library actually loaded. It does not read the test binary's own build configuration. The binary-level PyO3 configuration and `otool` linkage are compared by `tools/pyo3_identity.py check` at `tools/rust_arm2.sh:13`. That step records `identity exit` and does not stop the arm on failure. Both arms recorded `pyo3_equal_frozen True libpython_linked True`. The GIL premise rests on the loaded runtime, which the in-process check enforces, so this is a wording point. `docs/hld/12-testing-strategy.md:3844` reads as if admission itself refuses a differing effective PyO3 link library. Either make the arm stop on a nonzero identity exit, or say the build-configuration join is a recorded pre-run check.
- `crates/rdocx-py/src/document.rs:23528` and `crates/rpptx-py/src/presentation.rs:6464`. The `RuntimeError` pin depends on `rdocx` and `rpptx` not being importable in the embedded interpreter. It fails closed if either package becomes importable, for example through `PYTHONPATH` or an install into the uv base. An explicit `importlib.util.find_spec` premise would turn that into a clear admission message.
- `crates/rdocx-py/src/document.rs:23141` and `crates/rpptx-py/src/presentation.rs:6122`. The admission script is now a second verbatim duplication across the two crates, 1590 characters each. This extends pass 1's helper-duplication nitpick, which stays accepted.

## Pass 1 findings, closure

### S1, per-branch Python RED: closed
`crates/rdocx-py/tests/test_rendering_threads.py:2439`, `crates/rpptx-py/tests/test_documented_examples.py:14247`

There is one parametrized case per branch: 6 Word (path, `open(str)`, stream, bytes, default, stream save) and 8 PPT (path, bytes, default, save, `to_bytes`, `add_slide`, `add_slide_at`, `remove`). Each case calls the helper, which now returns the result and progress without asserting. It then checks the public result, prints the branch record and only then asserts progress.

- On the predecessor wheels (`d1030964`, `92797d51`, the pass 1 Base wheels), all 14 cases fail with `Python worker made no progress during <branch>`. Every one fails at that final assertion, so each branch's result checks passed first.
- On the candidate wheels (`594d8e67`, `86b8d9df`), all 14 pass with `progressed=True`. `pipeline.log` shows both crates compiled from the final source before the Python arms ran. The installed `.so` hashes match the wheel members.
- The PPT default gets exactly one call (`attempts=1`). The predecessor records show `calls=1` for default and `calls=64` for the others, and the candidate records show `calls=1` everywhere.

### S2, late graph refusal: closed
`crates/rdocx-py/tests/test_core.py:25682`, `crates/rpptx-py/tests/test_documented_examples.py:14343`

Each family builds a structurally valid archive (`testzip() is None`) whose main part is truncated. Word refuses on all four open routes with `rdocx.XmlError`. PPT refuses on both routes with `rpptx.XmlError`. Each check asserts the exact `type(...) is` class and the full message, and `FX304_LATE_REFUSAL` lines are identical in both Python arms. The missing path, `not a package`, out-of-range `add_slide_at` and stale-sibling refusals are now pinned by class and message, at `test_core.py:25542` and `test_documented_examples.py:14323` and `:14334`. The probes `baseline-refusal-probe-pred.txt` and `-final.txt` agree line for line.

### S3, admission against the frozen identity: closed
`crates/rdocx-py/src/document.rs:23140`, `crates/rpptx-py/src/presentation.rs:6121`

- Admission now reads `FX304_FROZEN_IDENTITY`. It resolves the loaded libpython by `dladdr` on `Py_IsInitialized`, hashes that file and compares every key of `frozen['runtime']` with the in-process values. Those keys are implementation, full `sys.version`, `base_prefix`, the GIL flags, the library path and the library sha256.
- It refuses when the variable is unset, on any key mismatch, on a frozen PyO3 library path that is not the loaded library, and on a PyO3 version that differs from the runtime `major.minor`.
- A different CPython build cannot pass, because its version string or library hash differs from the frozen record, and both are measured in the running process. A free-threaded build fails the GIL flags as before.
- The four refusal runs exit 101 with `interpreter admission refused` and the actual identity: unset and mismatched, for both crates. The mismatched record changes only `version`. Every other key goes through the same comparison loop, which I read. Both crates' scripts are identical.
- All 13 candidate Rust records report `mismatch: []` against the frozen file.

### Nitpicks from pass 1: closed or accepted

- The PPT `pytest.raises(Exception)` checks are now exact classes and messages.
- The table iterator is now exercised. The probe `next(tit).cell(0, 0).text` runs under the exclusive guard and `(first_table, next(tit)...)` after release, at `crates/rdocx-py/src/document.rs:23356` and `:23395`. The new mutant M8 (advance before count) is killed by `["ok:'beta'", "StopIteration:"]` against the expected `('cell', 'second')`.
- The helper duplication is accepted, and see the third nitpick above.
- `hash-harness-applicability.txt` now records the final diff sha and diffstat.
- `clippy.log` now records `cargo clippy -p rdocx-py -p rpptx-py --all-targets --all-features --locked --offline --jobs 2 -- -D warnings` against diff sha `d2d166a5`, exit 0, no warnings.
- PPT cross-arm records `FX304_PPT_SIGNATURES` and `FX304_PPT_OUTPUT_SHA256` are identical in both arms.

## Specific checks requested

### Can a branch pass that did no work?

No. Every case asserts a result that needs the native call to have run.

- **Word.** Open routes need 20000 paragraphs, the last paragraph's text and bytes equal to a fresh `from_bytes`. Default needs the same paragraph count as `Document(None)` and a `PK` package. Stream save needs `stream.getvalue() == document.to_bytes()` and an intact held paragraph.
- **PPT.** Path and bytes need 150 slides and bytes equal to the source package. Default needs 0 slides and bytes equal to `Presentation(None)`. Save needs the written file equal to the package, and `to_bytes` needs the result equal to the package. Each structural case needs the slide count shifted by exactly `calls`, the result index, the held slide's position and text, and the neighbour's text.

Progress cannot come from attached code outside the native call. The helpers set the switch interval to 60 seconds, and the operation lambdas run no other GIL-releasing call. `slides[2]`, `slide_layouts[6]` and `os.fspath` are all attached. The predecessor arm confirms this: every branch, including the 64-call PPT loops, shows `progressed=False`.

### Rust `RuntimeError` fallback reasoning

It holds. `public_error` in `crates/rdocx-py/src/lib.rs:81` and `crates/rpptx-py/src/lib.rs:39` imports the public package for the class and falls back to `PyRuntimeError` with the same message when the import fails. The admitted base interpreter has no `rdocx` or `rpptx` (`find_spec` returns `None` for both under `-I`). The libtest therefore gets `RuntimeError` in both arms. The red Rust bytes-open logs fail only at the progress assertion (`document.rs:23230` and `presentation.rs:6232` in the predecessor tree), so the class and message assertions passed on the predecessor too. Public class identity across arms is carried by the Python late graph and refusal tests above. The remaining environment sensitivity is the second nitpick.

### Rust observer and mutants

- **Rust observer.** It is 15 of 15 RED on the predecessor and 15 of 15 GREEN on the candidate. All 13 native intervals show `before` and `after` at `(1, 3)` on the predecessor and at `(1, 2)` on the candidate. Held-child outcomes are the expected `RuntimeError` for mutable guards and read-yes, write-refused for the PPT shared guards. Both root guard controls fail on the predecessor with `PanicException` only after the premise and shared-read assertions passed.
- **Mutants.** M1 to M8 each compiled and were killed by a semantic assertion. Every restore matches its fixed sha256. `tools/mutants.py:133` now calls `os.utime` after each restore, which removes the pass 1 stale-binary hazard. The mutants ran after every green arm, and `post-mutant-diff.sha256` equals the final diff hash.

## Not found

- **correctness**, **panics**, **ooxml**, **structure**: no product code changed since pass 1, so nothing new. Pass 1's findings in these aspects stand.
- **contract**: the HLD 12 update matches the new carriers, apart from the first nitpick's wording.
- **tests**: the remediated tests would fail if the detaches or the borrow migration were reverted, as the predecessor arms and M1 to M8 show.
- **Still open as declared final debt**: installed stubtest and strict mypy for the 83 return-type changes, the ordinary release-profile wheels, WASM and the consolidated qualification. None is claimed here.
