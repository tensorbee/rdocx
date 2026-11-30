# F-X387, Q1682 and opaque applied source, pass 2

**Reviewed**: Source24 affected repair for pass1 D1 and Root Q1684. Complete `OWNED.patch`, one source file, 84 added and 8 removed lines against Source23. This includes added partners inside one existing new test.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 D1 is resolved in the reviewed source.

## Custody and applicability

Governing plan remains `6d0c58a3121eb886c1646f1148d80232671d23f288c0467ce98cd33375fd6e27`. Canonical Root is `c268196fa1d0070af45a56a1d9e2de51e4aad7e2`. F-X387 remains in-progress.

Authenticated all 18 packet members by byte length and SHA-256. Manifest is `f91ab074a6fff58d099d782538e827032e1f2559ad1a39068a7a710f7f284e73`, handover `d6241672ae162bb5776650c00e8ff57bc6502b61da0fc1d156dc4ff1891d9d5e`. Frozen and yielded worker comparison match `89ac06c1c4738f0350666cb3cb6879c68c56caecb5363814c41ddc190804600a`. Worker progress matches `12f65c6b760ea8327e284285cab2aa3d08cb7e2ff7418c141b4169899c0ee6c5`.

Independently replayed the supplied inverse operations in memory, checking every old line. They recover byte-exact Source23 `28867ae3fccba350ada7d29a4891eef088a5b9fbb451048883a76eb2624c596f`. Compared both 7109-member maps, with only comparison.rs changed. Read the caller/initializer census, preservation record and progress addition. No source, plan or scratch was changed. No Cargo, product runtime, target probe or held-worktree access occurred.

Source citations below bind the yielded F387 worker's `crates/rdocx/src/comparison.rs` at the authenticated Source24 hash. The same lines are available in `.claude/scratch/F-X387-Q1684-scalar-eligibility-source24-20261130/comparison.AFTER.rs`.

## Defects

None found. Prior D1 is closed at the applied-source level.

## Smells

None found.

## Nitpicks

None.

## D1 resolution

The actual `ignored_run_content` eligibility iterator at comparison.rs:29467 now increments `classifier_text_scalar_visits` inside the existing `.chars().all` closure, before applying the same `character.is_whitespace()` predicate. This observes exactly the scalars that the eligibility scan reaches. Its OR order, first-nonwhite stop, all-whitespace width-zero return and later normalized-width filter remain unchanged. No inferred full length or additional traversal is introduced.

`normalized_content_width` at comparison.rs:13552 passes the existing classifier context. Its sole caller still passes `self.classifier_work`. The two other actual ignored-content callers, attributed unit construction at comparison.rs:29033 and `run_is_ignored` at comparison.rs:29486, explicitly pass false under cfg(test). The three-call census is complete. Non-test parameter removal leaves the same operation and whitespace predicate.

The counter uses checked usize addition and preserves the sticky `part_work_invalid` flag on overflow. There is no signed conversion, wrapping addition, new panic or product Result change. The predicate still executes after observation failure. No counter or initializer field was added. Independently compared all 103 work fields with the sole explicit TLS literal, with no missing or extra initializer. Existing Default reset and work-read behavior remain applicable.

## Discriminating partners

Read every added assertion at comparison.rs:42463. The parsed Text must equal the literal fixture before classification, preventing XML/model normalization from silently changing the discriminator.

- Space, U+2003 and tab are three whitespace scalars. With ignore_whitespace enabled, eligibility visits all three and the later width filter is skipped. Expected visits3 and width0 are source-derived.
- Space, U+2003 and `Xrest` contain seven scalars. Eligibility visits the first two whitespace scalars and X, then stops. The existing full filter visits all seven, totaling10, with normalized width5.
- Default options skip whitespace eligibility and visit only the full filter, producing7 or3 visits and widths7 or3.
- Each partner resets the work owner and runs ordinary SourceMetadata with its classifier context inactive. The expected cursor is literal normalized width plus one paragraph boundary. Zero classifier calls and scalar visits prove the inactive context does not acquire classifier accounting.

These inputs discriminate the previous missing-eligibility observation, an inferred full eligibility length, a second unnecessary full scan and accidental ordinary-context observation. Removing only the partner block independently recovers the exact Source23 classifier test, including its original assertions and literals. No selector or separate test function was added. The four new control functions and existing eleven-selector scope remain.

## Retained Source23 assessment

Pass1's clean functional assessment remains applicable to the complete Source23 Q1682 coverage move and opaque shared-publisher repair. The reviewed Source24 patch changes only passive classifier eligibility observation, the three cfg(test) call operands and added partners. It does not change actual coverage ownership, map collision or one-use behavior, role/story/association checks, source receipts, borrowed fact decisions, paragraph eligibility, raw-carrier selection, Field policy, rollback, mandatory old Results, None/None behavior, ignored Fields or fully qualified body/bookmark/textbox shortcuts.

The complete Source23 production caller and initializer assessment is therefore retained rather than replaced by a claim based only on the new fixture. The packet retains all 277 older test-module functions and all other Source23 test-module functions. The actual full inverse and narrowly bounded diff support continued applicability. No additional source defect was found in correctness, work observation, Source authority, Result order, lifecycle, OOXML, panics or structure.

## Evidence limits

Source24 remains uncompiled and unrun. This is the required affected applied review after a real finding, not the final full-working microscope, runtime GREEN or an execution grant. Original Mixed and opaque inputs, all new and old affected controls, sensitivities, actual work/resource qualification, whole27/original14/2134/A1-A12/44/Q195/later11, scoped/LOCAL, installed, HLD, union and final gates remain due. The Source23 preparation remains historical preparation and supplies no Source24 execution result.
