# F-X387 Source112B applied microscope pass 48

**Reviewed:** one frozen comparison.rs remediation diff, 265 added and 42 removed lines across 14 hunks, plus its frozen evidence packet.
**Verdict:** 0 defects, 0 smells, 0 nitpicks.

## Basis

This is an independent applied source review. I did not implement Source112B. I reread AGENTS.md, CLAUDE.md, WORKFLOW.md and the microscope command, confirmed sprint/s96.1 and the actual dirty Root status, and confirmed F-X387 is in-progress in both delivery records. I read the operative plan amendment and frozen progress. Existing unrelated Root changes were left alone.

The governing plan is .claude/plans/F-X387-design.md, 1492645 bytes, SHA256 fc9ef0213aadf6a825cbcd9ac20568630ca9697c58ce5908c6c45935beeab989. Its Source112 accounting continuation adopts Q2207 and Q2208 while preserving the Source112 semantic and old-caller boundaries.

The reviewed packet is .claude/scratch/F-X387-Source112-work-remediation1-20261203/:

- HANDOVER.md, 7560 bytes, SHA256 63ef27d4d093b13c557dfc34143b0b400d6aea2bfedd50815549a2a48f7f4af3.
- MANIFEST.json, an actual top-level array of 23 entries, 3232 bytes, SHA256 3f05fb35199068142a9896d3472c998ccb0eda6c0e1da4944191e6c3890a8b13.
- comparison.FINAL.rs, 4477111 bytes, SHA256 a1abbb52f045e73b6910e31aaff0e1a45f7848ca46787c59b963b8ae093c54c2.
- progress.FINAL.md, 401857 bytes, SHA256 c3c5fdb58e09ad3c5839c7160971ded18560e328828c363aedaadae1996cc07f.

All 23 manifest member sizes and hashes were checked. All four external PINS.json records match their specified files. The beforeimage is frozen Source112 comparison.FINAL.rs from pass 47. No moving worker source, other inflight artifact, prohibited held worktree, compiler, formatter, target, runtime controller or process probe was inspected or executed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Remediation assessment

The previous D1 is addressed in the reviewed source:

- The concrete work holder now precedes optional-channel decisions. Both core decisions and every actually reached control entry use checked emit accounting inside the result closure. The no-channel return passes through the existing single capture epilogue. A present current core still short-circuits the second core decision and both scans. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13007 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13193.
- Four concrete comparisons traverse real source paths, ancestor ranges, string vectors and ordered source budgets. They compare lengths before entries, preserve entry and scalar order, and stop at the actual differing prefix. Strings reuse the existing bytewise comparator. The origin and required budget checks retain the previous semantic success/refusal conditions and order. Missing required budgets still decline through the normal epilogue. No input expected value is inferred from current output, and existing readonly custom equality is not charged a second time. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:12970, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13040 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13058.
- Actual new metadata adjacency entries, removal and replacement count entries, metadata/child collision entries, binary-search comparators and successful selected-entry lookups receive checked binding visits at their executing seats. Empty searches invent no entry visits. Existing child-search work and coordinate-loop work remain separate. The binary comparator remains the same ordered usize comparison as the former by-key form. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13187, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13365, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13419, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13427, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13455 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13574.
- Existing checked work macros preserve sticky invalid state without selecting a new semantic result. Existing constructor/payload work and its publication are not duplicated by these changes. The None payload method is byte-exact. No source qualification, atom ownership or rollback algorithm was rewritten.

The previous N1 is addressed by indenting the two Some-work fact-copy loops. The entire qualified_channels method has identical nonwhitespace content, and the old None branches retain their actual extension paths. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:18510 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:18524.

No additional correctness, panic, source-binding, OOXML-preservation, error-order or structural finding was established in the bounded remediation diff. This source assessment does not substitute for the unrun current gates.

## New test assessment

The additive body is comparison::tests::f387_nested_conversion_source_channel_work_keeps_no_channel_and_late_prefixes at .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:78579.

Its fixtures use actual parsed Simple and literal Complex fields and real normalized observations. For one, two and three physical controls, the no-channel assertion requires exactly two reached core decisions plus both actual scans, with zero copy and binding work. Its present-core/missing-source case independently asserts the one-decision short circuit and zero copies.

Real deeper observations supply owner and ancestor vectors. Equal and first-versus-last unequal operands distinguish reached scalar visits from a success-only size estimate. Source story, carrier and result mutations compare first versus last ASCII endpoint changes at valid UTF-8 boundaries and require the source-derived byte-prefix delta with zero payload copies. The fixture includes non-ASCII metadata. These negative private operand changes exercise refusal and do not manufacture a positive source record.

For real child conversions, the test obtains child data from map_field_conversion_role. It measures the source-only prefix separately from full staging, requires equal emit work, isolates added stage binding visits, and requires those visits to grow with actual metadata indices. Strict parent equality and exact guard restoration are asserted after staging.

These assertions distinguish the repaired omissions from existing positive payload work. They remain source-derived assertions that have not compiled or run. No measured passing count is claimed.

## Preservation proof

I applied all 14 frozen INVERSE.diff hunks in memory with exact context/deletion checks. They recover comparison.BEFORE.rs byte-exact.

After removing only the new additive body, the complete Source112 test module remains byte-exact at 2296193 bytes, SHA256 3415cc9c3b67bb208b2cf37e51283721fa5e0d06074dc2235493dbc05e09bce6. No prior fixture, assertion or private caller argument changes.

Independent byte comparisons also confirm:

- Global GuardField PartialEq, 4779 bytes, SHA256 13a6f8d2a710754486bded4de7f2891df1b35cf164fec0c2681356da2ade5132.
- The complete control_payload method, 10793 bytes, SHA256 c6fee3e344f9d66dfd55b7fb375cf16d582eae7e1ef00af303fd7c38fcfac3af.
- The complete original issue425 matrix body, 23653 bytes, SHA256 4e19c16df8ba3847d32b9ac1a0e91eabf8c2df5d451c58c37984352da7496051.

The before/final tracked dictionaries both contain 7109 entries and differ only at crates/rdocx/src/comparison.rs. Frozen index bytes are exact, and the progress beforeimage remains a complete prefix. These checkpoint observations do not certify a later moving tree.

## Remaining qualification

This review clears the bounded Source112B applied source review with 0 defects, 0 smells and 0 nitpicks. It does not claim a passing compiler or body run.

Source112 check63329 applies only to the prior Source112 beforeimage. Source112B remains UNCOMPILED, its new body remains UNRUN, and the affected current qualification still belongs to Root. The original whole matrix, earlier new bodies, private-caller and coordinate regressions, lower Source113, Q2179 host and all provider/final debts retain their actual state. No source, scratch, progress, canonical or status file was changed in this review.

