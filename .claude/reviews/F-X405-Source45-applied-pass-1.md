# F405 Source45, applied microscope, pass 1

Independent full applied-production review of the frozen Native header/footer increment. The reviewer did not author Source42 or Source45. Read HANDOVER first and authenticated all32 flat members under manifest `5941f80c0b90af06ed91adf28fda1d943ac97bb43eec133d0b05f6b8bdac314c`. Reviewed against adopted canonical1749166B `cec1dda213b83058e63a2de9a5c39cff65638fe4a445dcb20b73cbb6724484e0`, including Q1827 direction2/shared create/Q1836/Q1837 and actual Source42 comment cores.

Scope is one changed Native document.rs, frozen5743127B `6540907322f026deb481b58ed67dabf8aea8ca0c5013410f646d5b4a68ad609a`. OWNED has25 hunks,270 added/37 removed lines. The production-only image has24 hunks,70 added/37 removed lines, including the required old-test None operand. Four new test families plus one shared fixture account for the separate200-line addition. The complete forward/inverse hunks recover the exact before/after images in memory. Removing that addition and reversing the one required old-test operand restores the complete old Native test module byte for byte.

Actual355 worker source hashes/modes authenticate, with document.rs the sole source delta. The other354 source entries and other7562 tracked metadata records are exact, with all recorded index/filesystem modes unchanged. The30 configuration and5 HLD pins authenticate. No compiler, product runtime, executable, target, controller, process probe or held worktree was accessed. No product, plan, progress or status file was changed.

**Verdict: 1 defect, 0 smells, 0 nitpicks.** The defect is the new literal test oracle. No additional production defect was established.

## Defects

### D1. Retired-target oracle removes a run that the preserved omission algorithm retains

`.claude/scratch/F-X405-Source45-native-header-footer-20261201/document.AFTER.rs:110936`

The new imported-header fixture contains `<w:r><w:commentReference w:id="7"/></w:r>`, but its independent expected literal removes that entire run. The equality assertion at the same frozen file's line110948 therefore contradicts the actual unchanged marker-only operation.

The reached prune path at `.claude/scratch/F-X405-Source45-native-header-footer-20261201/document.AFTER.rs:52590` calls omit_comment_markers, then passes those exact bytes to the generic contextual setter. For this fixture's ordinary imported header path, that setter reaches its literal package publication branch in the same frozen file's set_story_source_xml_with_body_work at line19491, with no typed header reserialization that could remove a carrier.

The authenticated unchanged callee is `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x405-codex/crates/rdocx/src/comments.rs:4413`. Its omit_comment_marker_edits uses marker.span.start/end at line4443. comment_source_markers records the reference's span separately from empty_run at that file's line4006. The omission helper deliberately drains only the marker span, not empty_run. Thus the healthy literal retains `<w:r></w:r>` between the text run and paragraph end. The existing mixed-carrier preservation control at comments.rs:9633 is consistent with marker-only omission.

Correct the new expected literal to retain that exact original run wrapper. Keep production omission and generic-setter dispatch unchanged, along with opaque sibling bytes, imported-part retention, source custody and refusal assertions. This is a source-established oracle contradiction, not an observed BODY failure or a request to run a new campaign during review.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Examined without additional findings

The four text roots acquire from original Staging before clone/generated text/First flag and carry the same parent through mandatory setpart, actual whole header/footer writer, Source42 comment reconciliation and the discarded validation-clone reopen. Owned finish remains after the complete old successful Result and before the original candidate commit. Scalar text and emitted output supply no new input.

The shared create core retains one old lookup, enabled no-op, disabled reenable and missing/inherited branches. None owns only a mutating root. Some checks without acquisition or finish. First/Even settings, old relationship/lookup/comment/reopen results and actual reopened commit selection remain. The new expects follow the exhaustive parent-or-owned construction, rather than an input-dependent missing-owner path.

The actual serializer/empty-install/prune caller closure is reconciled. Both unconditional relationship inventory/proof calls receive capture even for empty removed. Canonical/frame/typed-reference/masked-writer fallbacks retain their actual Some transport, including the real32-byte host frame producer underlying the directed paid-prefix test. Conditional retired-target publication preserves the generic setter, scopedNone, alias/error dispatch and literal omission. Final successful prune checks refusal without finish/reset/refund. Existing ordinary None callers and Q1828 watermark ownership remain named debt.

The literal host premises support namespace28 plus the original main slot, baseline0/K124 and32-byte frame declarations through the actual held forest and Staging slot selection. This is static source algebra only. The new tests remain UNCOMPILED/UNRUN. No test success, RED/GREEN, per-caller sensitivity, finalizer kill, public late-prune/conditional-setter refusal, whole F405, LOCAL/provider or final integrated credit follows. P1/P2 and broader owner/alias/resource/Word/Source/API8/HLD/final obligations remain explicitly pending. Missing later acceptance alone is not classified as a finding.

Review ENDED after this report. Return to Root for registration and separate remediation authority.
