# F-X378 Q118 first two implementation chunks, pass 1

Independent reviewer: Codex agent `/root/f378_none_origin_review`, 2026-11-27. Bounded early implementation audit of immutable map-factoring and original-owner-roster chunks. This is not the whole-feature microscope, final acceptance, a confirmation pass or an assessment of the concurrently evolving B continuation. Defects: 1 under existing Q118. Smells: 0. Nitpicks: 0.

## Authentication and source boundary

Read the approved Q118 revision2 and INT adoption in the sole plan, with retained different-author assessment SHA256 `5d2d44b87529b78726257179bb4f14fb6faf73ccad3991749fe5150f513df073` and approval commit1d9c9a3f. Read worker impl1 HANDOVER before impl2 HANDOVER.

Worker prefix W is `../rdocx-s961-f-x378-codex/.claude/scratch/`. I1 means W`F-X378-Q118-impl1-20261127/`. I2 means W`F-X378-Q118-impl2-20261127/`. All snapshot citations below address these immutable paths, not evolving live field/document/comments source.

Authenticated all20 I1 members against manifest SHA256 `bb896f5dbaacf738abe1f6487565ba3849d56adfa7d55a76b10aeb0c2f4880fe`, and all22 I2 members against `0b4fc53e73cb4c2601264b2463b84a473d33516a8e42b1ecb29a638d2a106a8d`. Independently parsed and applied complete forward and real inverse unified patches in memory for both I1 files and all three I2 files. Every result equals the exact full snapshot, every inverse restores the exact beforeimage, and I1 field/document outputs equal the I2 beforeimages.

| Frozen output | SHA256 |
|---|---|
| I1 field.rs.map-factoring | `2211929e0a523d449e30dbbfc216502c39eecbcfef599707cea558eff49a74c7` |
| I1 document.rs.map-factoring | `f205fcfba9c2a5b3dcec03532360ace353f77553305d200de4ef864bce7545e0` |
| I2 field.rs.owner-roster | `7328fb29d003f1e1fc7f01bcb7b9fedabe67a6c43e13c398fa1b02db9a97e694` |
| I2 document.rs.owner-roster | `bd45c963b6099a8d09cb11b6055708bf48757cb03d087a74d65156793ae5940e` |
| I2 comments.rs.owner-roster | `0e136af83c994eb8f7e8848166f0528c8d3949937677555b442443886549db79` |

Root reports actual routine checks70671 and59480 returning0 with355 source and17 configuration guards exact. Those are compile observations only. This review ran no Cargo, native body, helper, formatter, product diagnostic, resource witness or Source operation and supplies no semantic pass for either chunk.

## Supported defect

### D1, existing Q118, new closure bypasses the Native body-only caller policy

Citation: I2 `field.rs.owner-roster:7223`, expanded as `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-Q118-impl2-20261127/field.rs.owner-roster:7223`.

The new selected-owner closure is called unconditionally after phase A. Its four operands have original inputs, selected relationship ids, completed note models and optional operation, with no caller-policy operand or surrounding body-only guard. The helper always inventories the original main owner at I2 `field.rs.owner-roster:8374`, resolves selected header/footer parts at `:8395`, then queues note/comment closure from every owner at `:8440`. New note relationship/owner checks and readers are reached at `:8462` and `:8486`. Comments also require and resolve their original definition owner in that same unconditional closure.

This is a real existing consumer, not a hypothetical future caller. I2 `document.rs.owner-roster:1454` sets native_body_only=true for the Native insert policy. Public `Document::insert_document` passes that policy into actual import at `:53746` through `:53750`.

The preserved old importer deliberately suppresses companion traversal under this policy: prune include_companions at I2 `field.rs.owner-roster:6097`, companion inventory at `:6100`, companion comment selection at `:6112`, selected relationship imports at `:6156`, pending notes at `:6283` and comment import at `:6968`. The new helper ignores all those decisions and revisits excluded companions after an otherwise successful old prefix. For a body-only input with note references, its completed_note_models is empty because the old note loop was suppressed, yet the appended closure now resolves the note relationship and reads the part. Selected header/footer references similarly enter new inventory despite the old import policy excluding them. Missing, ambiguous or unsupported companions have new fallible paths here rather than the preserved body-only behavior.

The source establishes the unconditional new traversal and potential new first-result boundary. No public fixture has been executed to characterize which malformed or unsupported setup reaches that boundary before other source checks. This report does not claim an observed public panic, a fabricated native RED or that every such input was formerly admitted. The supported defect is the actual bypass of the existing caller exclusion, expressly retained by `.claude/plans/F-X378-design.md:28` and the Generic/body-only consumer row at `:82`. It is the same Q118 caller/selection invariant, not a new Q1128.

Recommendation: keep the appended discovery within the actual caller's selected companion policy. Body-only Native must retain its old excluded-companion path and original results without new companion parsing or Source work. Preserve the approved General and actual template discovery. Add a discriminating existing-carrier control binding the real public Native insert policy and relevant companion exclusion/first-result behavior, alongside the General/template positive. Do not use a Generic None test as a substitute for a real caller-policy observation or broaden F374's unimplemented Native policy inside F378.

## Other assessed chunk properties

I1's style planner retains identity mappings for processed unrenamed definitions, distinguishes nonidentity replacements and leaves the original mutation/Source sequence in its old caller. Its fresh map starts empty. The changed equivalent-numbering lookup receives the actual numbering model. The numbering factor retains separate actual abstract and instance results and skips previously processed identities for an appended consumer. The fresh phase-A wrapper still reserves bundles, invalidates layout, merges styles, inserts body content and performs numbering in the original order. See I1 `field.rs.map-factoring:7444`, `:7515` and I1 `document.rs.map-factoring:53753`, `:53936`, `:54079`. No second style/numbering implementation or invented Document is introduced by this factor.

I2 retention clones existing model/storage/Source handles and root relationship metadata before pruning at `field.rs.owner-roster:6092`. The optional handles are not minted Source authority or selected-owner certificates. New physical owner lookup occurs in the late helper, after the complete old prefix. The helper returns actual StoryId, source part, physical range/scope and optional original Source alongside separately closed XML. Header aliases deduplicate by physical source identity/owner index. Notes resolve a kind-specific root relationship and unique normal owner. Ordinary selected comments use the existing selected-id/reply closure and actual comments-definition owner. Source-backed new note parsing uses the actual retained Source, while existing completed A note reader models are retained at `:6388` and reused at `:8480` without replaying those old reader calls.

These bounded facts identify no second supported defect in the frozen chunks. They do not certify the unfinished appended map delta, marker/comment continuation, safe-reuse repoint, final Source publication or direct deciding observations. A compile pass or an actual roster struct cannot supply those future semantics. In particular old-prefix maps, suffix/cascade discrimination, actual no-new-work Source calls, full32 LOCAL and the final caller union still need their required runtime and review evidence.

An initial eight-argument concern was retracted after checking the actual inherited crate policy. `crates/rdocx/src/lib.rs:22` has an existing crate-wide allow for clippy::too_many_arguments. Its worker byte identity is SHA256 `1fe0d7a90777ed4622b3275fc90654565a712eb105b35dacec045a33c865bfff`. Thus the8-operand style helper alone does not support a new strict-lint finding. No Q1128 registration or lint-failure claim is warranted from that concern.

## Verdict and remaining boundary

One source-supported caller-policy defect under existing Q118, zero smells and zero nitpicks. Retain actual partial epochs and fix this separately from the ended review. The later full independent microscope remains required after the complete implementation, affected controls and meaningful mutations. T0/F341, S-NONE, direct Q118/Q120 observations, HLD, scoped/integration, immutable49 baselines and every final sprint gate stay pending.

Only this assigned report was written and prose-checked. No remediation or other file change occurred. END releases the canonical report-only lease and returns control to INT.
