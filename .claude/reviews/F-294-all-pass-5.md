# F-294, all aspects, pass 5

**Reviewed**: Working diff on `work/f-294-codex` at `6cd12e4ab2c95d3349de9a3f8e20c22409b9cb40`. Twelve files, 1,588 insertions and 107 deletions. Diff SHA-256 `ebf0a3c25a2ccea64c098b2cebc1d0c9d689ca1ceb04b6404f869fd28b6fc9e0`.

**Implementer**: Codex, F-294 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

Zero findings. D1 and D2 are resolved within the reviewed contract.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- The check at `crates/rdocx/src/comments.rs:491` compares the full sequence and count of qualified endpoints using the same start/end and identity predicates as the checked inventory. The actual emitted replacement is checked at `crates/rdocx/src/paragraph.rs:1173` before assigning paragraph contents. The check applies only when admitted permission endpoints participate. It retains ordinary permission-free behavior and continues to ignore opaque permission lookalikes.
- The new cases at `crates/rdocx/tests/regression_test.rs:437823` include a compatible comment/bookmark order and the incompatible same-side peer order with far ends in a neighboring paragraph. Both test empty and nonempty replacements. They establish atomic refusal, unchanged checked inventory and subsequent successful unrelated authoring. The earlier controls for disjoint permission pairs, mixed annotations and proofing, qualified nested permission pairs, malformed owners, opaque siblings and valid column geometry still pass. I independently replayed the cross-paragraph discriminator on the exact installed wheel. Both incompatible replacements refused. Both compatible replacements saved, reopened with their original checked order, and accepted the unrelated operation.
- The precise named Rust receipt `/private/tmp/rdocx-s99-f294/pass5-named-green.log` records three passes. Five adjacent Rust checks, affected strict Clippy, installed Python runtime and installed typing also passed. The exact wheel used for the independent probe has SHA-256 `83d32684d95dc70615215b9086ff900b2f3cdb85af5bebe0e5e71bd53a8b359f`.
- Recomputed the three exact regenerated native inputs and the original Word output digests. All match the retained A294-2 receipt. The recorded read-only group, forms and nonmatching named-editor observations remain applicable. Integrated acceptance and capability-row closure remain separate.

## Not found

- **Correctness and contract.** No remaining ordering discrepancy identified in the reviewed qualified or opaque scope. The check leaves the established permission-free route intact.
- **Panics and OOXML.** No additional reachable panic or namespace and child-order issue identified in the bounded remediation.
- **Tests and structure.** Current coverage discriminates the prior D1 and D2 inputs and demonstrates the normal compatible and permission-free routes. The rule uses the existing checked marker scan and identity logic.
- **Hygiene.** Only prior required review records were untracked before this report. The inspected receipts remain active sprint evidence.
