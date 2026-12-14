# F-X336, all working aspects, pass 3

**Verdict** 0 defects, 0 smells, 0 nitpicks.

Reviewed the official worker at `54855c31a` against `candidate-14-worker.patch`, SHA-256 `9644b540ff578d4f14c2b0670d65b6eca37d4fd6359418fbbbc6ba9d10765b4a`. Independent reconstruction matches all nine working files byte for byte. The diff contains 1,542 additions and 276 removals. It reverse-applies in check mode and passes `git diff --check`. The only change from pass 2 is in the existing public test. Candidate 12 also differs in the Lower test, and both earlier candidates have the same production bytes as candidate 14.

## Pass 2 findings

D4 closes. `crates/rdocx/tests/integration_test.rs:37051` creates the default and both First/Even flag states for each physical owner. It sets the flags independently of the checked relationship at `:37078`. The rebuilt Even relationship points at the actual custom part at `:37099`. All ten cases run the same formatter assertions at `:37184`. The saved and reopened sections preserve the flag, keep the exact physical part and section, and retain the scalar results and PAGE instruction and cache at `:37205` through `:37266`. This follows the predecessor's relationship admission at `crates/rdocx/src/document.rs:67833`, which is shared by the actual related story inventory at `:44516`. The layout-only filter at `:67866` remains separate. Pass 2's source and coverage findings otherwise remain closed. Lower exact accounting and confinement, malformed producer paths, complex cache properties, and nested/local/copy comparisons are covered by the same source and restored assertions.

D5 closes. Both pre-claim standalone paths in `/private/tmp/s962-f336-regression.cfnkbSKP` are gone. The causal script and exited candidate 12 executable hardlink are gone. The executable and exact historical bank logs are pinned in `candidate-14-scope-artifacts.sha256`. The official worker has no untracked files. The checked scope and historical evidence remain in scratch. The current diff adds no persistent test output.

## Qualification

The exact candidate 14 public tests, Lower local accounting test and F-X333 Lower provider control passed. The product-identical F-X333 126-case bank, independent underived Header refusal with a real copied Footer and genuine retry, and F-X329 70-case bank passed. The five compiled sensitivity runs failed their intended public or Lower assertions. I read the two restored focused logs and both historical results. Scoped strict Clippy finished successfully, and the integrator recorded passing format, prose and adapter checks. The final workspace, installed binding and rendering gates remain sprint-level checks.

No further correctness, contract, panic, OOXML, test, structure or hygiene finding was established. This review made no product edits and ran no builds or tests.
