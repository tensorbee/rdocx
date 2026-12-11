# F-X389 Q1127 one-assertion affected review, pass 1

Independent reviewer: Codex agent `/root/f378_none_origin_review`, 2026-11-27. The reviewer authored neither the corrected test nor its production guard. Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and authentication

Read the worker packet `.claude/scratch/F-X389-Q1127-one-assertion-source1-20261127/HANDOVER.md` first. Its manifest SHA256 is `c41a29cdb98b1bfcaea7568abaf21f6a787e1c7cbd9a30940f2f108da50e2984`. Independently authenticated all9 members against actual byte counts and hashes. Read the adopted classification `.claude/reviews/F-X389-observer-first-error-classification-pass-1.md`, SHA256 `01f2dbc1fec2bc5cea384abad5e45a48052c250228293bfc5422f930c8d539b3`, and the current canonical Q1127 disposition.

Actual worker is `../rdocx-s961-f-x389-codex`. The full immutable comparison beforeimage is SHA256 `72838896aaceea3ba2e5d1b56171a78dd480aaaefd19118121c6119b51c066c4`. Actual current comparison is `85bd8e80842812cb7a177ba4f33d85ac6d9959cb0cdeabe84f4ded8bfe40718c`. Actual revision source remains `57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2`.

Independently reproduced the full source replacement and inverse byte equations. Separately parsed and applied both complete unified patches in memory against their real beforeimages. Forward produces exact85bd and inverse restores exact728. The unique change replaces one expected error literal in the existing test. All fixtures, full-run range arguments, other test assertions and product bytes are exact.

Authenticated all35 current source/config guard entries. Only comparison and the sole worker plan differ from their recorded before roles. All33 other roles are exact. The plan equation is its exact prior prefix plus two newline separators and the exact supplied canonical Q1127 append, producing recorded plan SHA256 `b63fb2283b2546c14922b5d7b217112edec008b21c2ba4ffc881be1ebb30c44d`. The extra separators are ordinary append formatting, not an unrecorded semantic edit.

## Affected assessment

At `../rdocx-s961-f-x389-codex/crates/rdocx/src/comparison.rs:46614`, the unchanged test locates the actual qualified preceding run containing the retained text leaf. It passes that complete run range to the real leaf-observation resolver at `:46618`. The corrected assertion at `:46624` requires the existing `comparison range has no qualified text-leaf owner` error. It retains the negative input rather than replacing it with a qualified leaf to reach a later guard.

The production resolver first identifies the complete source element, then requires qualified t/delText without element children under a qualified run at `../rdocx-s961-f-x389-codex/crates/rdocx/src/revision.rs:843`. It returns this exact error at `:851`. Rendering occurs only after successful qualification at `:857`. Therefore the corrected expected first error matches this input and the existing guard order. The actual failed run10 raw assertion independently records the same first error at `.claude/scratch/F-X389-remaining-three-body-run10-20261127/BODY1.stderr:814` in the worker evidence directory, as authenticated by the adopted classification. No production ordering or admission change is needed.

The genuine qualified-leaf merge negatives at `comparison.rs:46612` remain unchanged. The later matching-author scope check at `:46625` is also unchanged. Its presence in source is not an executed result. This correction does not broaden observer eligibility, change Source authority or establish document atomicity predicates absent from the body.

## Disposition

The bounded Q1127 remediation is source-consistent and has zero findings. Corrected observer runtime remains pending on its newly source-bound artifact. Run10 remains failed at its actual728 epoch, while separate run11 alias/carrier observations retain their own evidence. No old result is relabelled as a corrected body pass.

No Cargo, formatter, native test, fixture, helper, target or artifact execution occurred in this review. Only this assigned report was written and prose-checked. Whole-feature microscope, remaining LOCAL controls, meaningful mutations, strict scoped checks, HLD, integration and all final gates remain due. END releases the canonical report-only lease and returns control to INT.
