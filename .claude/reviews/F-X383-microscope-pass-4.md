# F-X383, Q807/Q808 affected microscope pass 4

Verdict: 0 defects, 0 smells and 0 nitpicks.

Reviewed only the frozen two-site test lint correction against ended pass3 and the canonical Q807/Q808 registration. Unchanged product/HLD/consumer aspects were not re-reviewed or executed for confirmation. Canonical report creation waited until Root completed the serialized F382 claim. Worker-relative citations mean /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x383-codex/.

Authenticated .claude/scratch/F-X383-q807-q808-manifest.json SHA256691e57f16cfd2696f3e617974b7f9750fa99e5cdcc76eae04e7b533a5555ea97 and all five members. Reproduced each unique literal edit and full-file hash-chain step, checked both complete diffs against their before/fixed snapshots and applied the complete inverse in memory. It recovers predecessor da5cc96d9072d77e368efc78e711350b742a8f0c39cdc98d9a0063de056cca78 exactly. Fixed current source is54703ca488b5914bbdfd847e72bee5bb6f3d643e28ccd1d715cd18fdf491b54c. The production prefix, total line count and other five frozen implementation files remain exact.

## Q807 deliberate reversed range

At worker crates/rdocx/src/comparison.rs:25394, Range { start: 9, end: 1 } constructs the same std::ops::Range<usize> operand as the previous9..1 expression. The helper's unchanged parameter fixes the type. Both endpoints, malformed XML operand, context, unwrap_err and subsequent assertion remain unchanged. This avoids the lint without making the invalid range valid, iterating it, reordering validation or dropping the test.

The stronger Q802 compound malformed-reference/opaque Error::Oxml controls precede this legacy lexical/range assertion and remain byte-identical. Their checked-before-shape discriminator is not weakened by spelling the later Range explicitly.

## Q808 constant XML ownership

At worker crates/rdocx/src/comparison.rs:25779, the constant raw XML literal followed by to_owned produces the same owned String as the previous argument-free format invocation. Independently compared the complete literal payload: it is byte-identical and contains no format placeholders or escaped formatting braces. Comment IDs, range/reference placement, Anchor text, fixture owner selection and every later assertion are unchanged. No parser, public API or product behavior changes.

## Applicability and pending gates

Root reports all six actual compiled semantic mutants killed with source restoration before these edits. The exact confinement preserves all helper-only mutant operators and named kill predicates. Q802's deciding compound assertion is before the rewritten legacy range, and the fixture construction change retains identical actual input bytes. Those observations retain their historical source/artifact identities and applicability without a freshness replay. The unchanged Native/CLI/installed consumer recipes likewise retain prior separately attributed evidence. No old executable is relabeled as built from the new test source.

The required corrected Clippy and two affected test-body results remain separate actual gates. Their pending state at this freeze is not replaced by static equivalence or by removal of the original diagnostics. Applicable scoped checks, structured preparation/integration and all original-input/final schema/Word/hash49/Source/Field/F286/CI/SemVer/full-verification/review/close obligations remain explicit. No feature completion or final acceptance follows this review alone.

Defects: 0.

Smells: 0.

Nitpicks: 0.

Review ended. Only this canonical report was written. No source/test edit, compiler or test execution, controller, process probe, target or held-tree access occurred. Root owns the remaining qualification leases.
