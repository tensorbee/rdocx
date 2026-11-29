# F-X387, seven-control source preflight, pass 1

**Reviewed**: One file, comparison.rs, b98aa8 to 4703a14e6af0b4ce434a9f4e6af7da8567b2e9584175bf31441ec20596ef8b98. The bounded diff adds1325 and removes9 lines, comprising seven tests and actual-site test observers.
**Verdict**: 1 defect, 0 smells, 0 nitpicks. This is a bounded source preflight, not the full microscope, compilation, runtime qualification or completion.

## Defects

### D1, the first-error body omits two expressly required discriminators

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:33899`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:33933`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:33958`
`.claude/plans/F-X387-design.md:562`
`.claude/plans/F-X387-design.md:574`

The approved first-error row requires actual malformed property/namespace input to preserve the reached old reader's exact cause, and missing occurrence or unsupported geometry to retain strict legacy segment comparison. The new body instead tests a PAGE-to-DATE source mismatch, optionally followed by a malformed control attribute, then a mismatched closing element. The later malformed attribute is intentionally never reached. The closing-element test exercises structural XML failure, not the required property/namespace reader failure. No case removes a captured occurrence or makes display geometry unsupported and then compares unequal legacy segments. The existing separately selected drawing failure-order body supplies source-versus-graph priority, but does not supply these missing cases.

Consequently this seven-body set can pass even if the new interpretation swallows an admitted property/namespace error or incorrectly accepts unequal segments after missing proof. Add the discriminators through the real captured objects and old callable causes before declaring the approved seven-control contract covered. This is a test-contract defect, not an assertion of an observed shipping failure. No body was compiled or run in this review.

## Smells

0.

## Nitpicks

0.

## Not found

No additional defect was identified in test placement, callable API availability, observer evaluation order, source-authority handling, opaque/QName negative construction, positive namespace carrier construction, input partition roots/origins/paths/budget-hole assertions, or clone association install and normal/error reverse restoration.

The seven functions are direct items inside comparison::tests at the actual module opening. The carrier test includes first-marker local q shadow versus later sibling properties and a foreign-property inverse. The fragment test uses actual parsed Field/control structures and includes plain/control, separate Field, nested Field, gap, empty-run, property-presence and nontext distinctions. Positive Source facts are captured from real package input. Negative geometry mutates only local proof facts.

Observers are cfg(test) and increment at actual qualification, dispatch, property-residual, namespace retention, input-window, endpoint, association capture/rebind/alias/restore and existing checked-read sites. The eight checked getter expressions retain their operands and evaluation. The work test has literal0/1/4/16 fixtures, actual captured-window byte sums including nested overlap, and actual lifecycle assertions. None of these source-authored assertions is a measured work result. Broader A1-A12, equality/resource qualification and sensitivity obligations remain pending.

## Source and evidence limits

Authenticated all32 manifest payloads, all29 worker source/configuration pins, the actual worker comparison.rs hash and the canonical approved plan hash fe1e8603873ce007ba7ad51c7d10d716c61d7444dd087a1f9de0c6a92c47709d. Read the complete new controls, observer changes, current affected qualification/partition and clone lifecycle, prior fixed4 source report, preserved old drawing failure-order body and fixed4 Root disposition. The preserved old test tail is recorded as affca8ac1413aff4968ee2e8ac405305cdd4e28193069ab7f10ea0449cc1ed60. Forward/inverse and old-tail restoration guards remain documentary static evidence, not execution.

Whole-worker diff checking is recorded as exit2 from seven inherited raw-literal trailing-whitespace lines, current37609 to37613 and37617 to37618, present in the b98 beforeimage. Bounded b98-to-current diff checking is recorded as exit0. No literal was repaired. The prior fixed4 LIB plus8 catalogues plus8 bodies, all17 exit0, remains evidence for b98 and its original bodies. It is not evidence that these seven new bodies compile or pass.

All original A1-A12,44 cells, Q1305/Q195/N194, genuine nonempty publication leaves, sensitivities/restoration, scoped/HLD/full microscope/integration and installed/Word/schema/hash49/resource/SemVer/full riders remain required. Earlier failed epochs and their unvisited limits remain intact. No Cargo, runtime, target inspection, process sweep, status command, source edit, cleanup, commit or push occurred. Only this review file was written. END.
