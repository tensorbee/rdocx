# F-X383, affected microscope pass 2

Verdict: 0 defects, 0 smells and 0 nitpicks.

Reviewed the frozen Q799/Q800/Q801/Q802 test corrections against ended pass1, the current approved contract and final factual textbox disposition. This is affected independent implementation review, not another design pass or confirmation rerun of unchanged zero-finding aspects. Worker-relative citations mean /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x383-codex/.

Authenticated all six entries in .claude/scratch/F-X383-review-pass2-source.json before and after review. comparison.rs is5e0bab68134dc1b58d59cfb433cfd0d3b083107690ec3bacd0fb4552b3bb915e. Reconstructed the exact preceding pass1 afterimages from its frozen diff and actual Base, authenticated them against the old freeze hashes, and compared them with current files. Only comparison tests and the existing Python test changed. The production helper, CLI test and three HLD additions remain unchanged from pass1. The actual diff file is F-X383-review-pass2.diff, distinct from the source identity JSON.

## Pass1 findings

D1/Q800 is addressed in source. At worker crates/rdocx/src/comparison.rs:25533 the fixture now contains two independently parsed runs with equal decoded reference values and different actual owner addresses. The second owner produces a genuine qualified alias leaf, rather than an assigned pointer or an equal string masquerading as issuance. Its refused association goes through the existing action-ledger attachment at :25673, while the first owner's genuine positive succeeds. The complete leaf diagnostic remains exact on refusal. An actual q rebinding to a foreign URI then fails the real emitted-leaf qualification with the destination bytes unchanged. Existing wrong ordinal, changed payload and duplicate-range controls remain. No new authority API or changed production predicate was introduced.

D2/Q801 is addressed in the installed recipe source. At worker crates/rdocx-py/tests/test_python_docx_parity.py:1862 actual paragraph and run handles are retained across unchanged comparison and invalid-mode refusal, with exact bytes and live text preserved. Successful reference comparison requires their current Document.compare stale behavior and checks a fresh sentinel. Both real resolution directions likewise retain handles before mutation, require the existing operation-named stale behavior and inspect fresh output. The final no-op comparison retains both handles and exact bytes. Literal saved/reopened destinations and zero actual revisions remain. These expectations align with the unchanged staged wrapper and its changed-only install path. Actual execution of these twelve installed cases remains pending, so source closure is not recorded as an installed pass.

D3/Q802 is addressed in source. At worker crates/rdocx/src/comparison.rs:25379 a compound unknown reference and opaque comment, with both ordinary and reversed scalar bounds, must return actual Error::Oxml. A valid opaque-only case must return the exact shape Error::Other. This now distinguishes checked parsing after shape, while preserving the prior valid-reference range and malformed-only controls. The required compiled validation-order mutant remains a later qualification obligation.

## Q799 final owner proof

The factual current contract is whole-drawing replacement owned by the actual Body story, not two inner scalar revisions owned by a separately selected TextBox ID. The revised test at worker crates/rdocx/src/comparison.rs:25893 requires the fresh actual Body StoryId with full equality, both expected kinds and exactly two real records. It does not compare only kind/part/index or manufacture a fingerprint.

The fixture first proves exactly one original qualified physical textbox and literal original payload. Saved tracked output then has exactly two boxes total. Each actual revision wrapper contains exactly one of those boxes, with the literal original or edited payload, its sentinel and exactly one opaque x:kept child. Both resolutions save/reopen to exactly one box with the corresponding literal destination. The existing public story view and zero actual revisions after recompare remain additional checks. This implements the final canonical Q799 whole-drawing ruling without weakening physical containment or changing revision projection policy.

## Actual evidence and pending gates

Read the affected successful Native log tails. The real issued-owner/alias/rebound test passes, the compound checked-error test passes, and the final owner/complex aggregate passes. The latter exercises the seven finite owner subjects and both complex body/header destinations under its actual sourceflow. These are actual recorded test outcomes, not executions by this reviewer.

The unchanged CLI aggregate actually passes its one existing test with twelve configurations: two owners, two simple/complex pairs and three granularities. Its body includes real comparison, both CLI resolution commands, reopening, literal destinations and zero actual second-comparison revisions. The source-bound native/CLI artifact descriptor is retained separately. No executable was opened or run in this pass.

The freeze JSON's earlier installed/CLI-pending wording remains preparation-time state. Root's subsequent actual CLI result supersedes only that pending CLI observation. Python twelve-case collection passed, but the actual installed test execution remains PENDING while its wheel builds. This review does not substitute static assertions or CLI success for that gate.

Compiled semantic mutants with exact restoration, applicable scoped checks, installed Python execution and all original-input/final native/schema/Word/hash49/Source/Field/F286/CI/SemVer/full-verification/review/close riders remain explicit. The original unavailable Issue453 pair remains named debt. No status, completion, integration or final acceptance follows this static zero-finding review.

Defects: 0.

Smells: 0.

Nitpicks: 0.

Review ended. Only this report was written. No source or test edit, compiler/test execution, controller, process probe, target or held-tree access occurred. Root owns the remaining qualification leases.
