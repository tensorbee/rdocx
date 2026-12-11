# F-X357 Q1223 typed-leaf contract pass 1

## Verdict and scope

Defects: 1. Smells: 0. Nitpicks: 0. The raw-copy proof below needs explicit closure before this proposal authorizes implementation.

Independent first review of the concrete Q1223 section at worker357 sole plan line1678, full SHA `1002ad445850590d606a0839d9861897ae00ce2463760db1570a9c2bcdf0ffdf`. The final slot type is the actual existing u8. No non-tab writer source edit or runtime outcome is assessed. Existing independent producer component reviews are retained, not repeated.

## D1. The raw-copy branch lacks the actual value and completed-root facts its callback requires

Plan `.claude/plans/F-X357-design.md:1690` proposes retaining decoded root/val/namespace facts from the already-required num_pr_leaf_is_plain probe and committing matching raw-copy ownership after context.write_raw. Actual `crates/rdocx-oxml/src/paragraph_properties.rs:689` returns immediately on its first Empty or Start event. The called `crates/rdocx-oxml/src/numbering.rs:773` counts qualified val names and unmodeled attributes but never decodes the val value. A Start root forces nonplain and no matching End is consumed. These are not already-existing decoded-value or complete-root operands.

Furthermore `PropertyReplayContext::write_raw` at `crates/rdocx-oxml/src/text.rs:755` prepares/checks and copies the entire supplied allocation. Successful copy alone cannot identify the first completed typed leaf range when trailing siblings or an incomplete/unsupported envelope are present. The typed writer's real Start-to-matching-End completion rule at plan line1688 does not automatically cover this bypassing raw-copy path.

Specify the exact raw-copy fact production before implementation. One bounded option is metadata-only fact capture in the same existing root-probe/attribute iteration, with explicit optional continuation of that same Reader only as needed to determine the first root's complete actual range. Distinguish new observed-only value decoding/work from already-required old decoding. A failed new metadata decode or tail observation must not replace the old immediate plain/nonplain decision or preempt the later real copy/check Result. Record pending/unproved observation through the existing channel and continue the old operation. None must retain its old work and errors.

For Start and Empty, define which exact original bytes may be marked after successful outer transport, excluding prefixes, trailing siblings and unknown payloads from separate eligibility. Retain complete first-root scope, current typed numeric value and actual writer-context qualification. If raw transport can rewrite the opening, use actual selected producer facts and proved coordinate transport, not original-byte equality by assumption. On the actual observed PPr path, foreign_word_namespace None gives borrowed exact transport through `text.rs:30910`, which is a source-supported branch discriminator worth making explicit.

Add source/value and first-root boundary controls to distinguish this from merely counting a val attribute, using original Option equality or marking the full copied allocation. This is one raw-copy proof-contract gap, not multiple new story IDs or an executed product fault.

## Assessed concrete remainder

The transformed path is concrete: PPr write_num_pr_leaf772 calls write_num_pr_transformed_leaf709, then numbering write_typed_leaf_raw_in966. The latter performs validate_typed_leaf_prefixes before its existing real Reader and typed_leaf_start_in decoder. That decoder owns the actual selected emitted attributes and returned FieldXmlStart. A private observed counterpart can retain actual root/selection/scope facts without a second decoder or post-output parse, then stage only after real successful writes. Empty and matching-End completion, local counted produced-buffer ranges and successful outer-copy commit are appropriate substantive seams.

The actual two PPr consumers supply slot0/slot1 and current Option u32 under their real Numbering parent. The proposal correctly excludes None, foreign/unbound/wrong-local roots, old prefix hints and missing actual current values from ownership. Ordinary/Source/unrelated FieldXmlEmission and other numbering callers remain None. Existing public entry signatures and nine-file ownership stay intact.

The proposal retains old validator/decoder/writer errors over pending metadata, rejects early metadata Err and introduces no row Vec, model cache, generic, public API or Source credit. Real optional decoding/scanning/coordinate work must remain disclosed. Missing-close, sibling confinement, outer-copy failure and metadata-versus-old-error controls remain mandatory after D1 is closed. Full165/23, unit/Native, sensitivity, independent implementation microscope, scoped and final evidence remain pending. Only this report was written. No source, plan, tracker, target, compiler or runtime operation occurred.
