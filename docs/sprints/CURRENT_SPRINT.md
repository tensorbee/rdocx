# Current Sprint, S98

**Milestone**: X cross-cutting work, deferred native and bibliography recovery.

**Goal**: Reassess the deferred watermark, bibliography and PowerPoint paint contracts. Qualify the three Word cases carried from S97 using their exact document inputs and the Word build installed on the implementing machine.

## Spec references

- `docs/hld/03-architecture.md`, for bibliography ownership, normal footnote custody and the comparison contract.
- `docs/hld/08-rendering-spec.md`, for Word watermark and ordinary frame geometry, and PowerPoint shadow and wipe paint.
- `docs/hld/10-bindings-spec.md`, for the text-watermark opacity restriction, bibliography authoring and caller-visible behavior.
- `docs/hld/12-testing-strategy.md`, for native editor and SDK checks, deterministic output and exact fixture custody.
- `docs/hld/14-development-backlog.md`, for each story's scope, prerequisites and gate.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X219 | Qualify full-range text watermark interoperability | M | pending | - |
| F-X192 | Complete the remaining Word bibliography catalogue | L | pending | - |
| F-X269 | Qualify PowerPoint shadow falloff and wipe paint domains | L | in-progress | codex |
| F-X423 | Qualify seven header and footer frame cases in Word | M | in-progress | codex |
| F-X424 | Qualify shared footnote references across a Word save | M | pending | - |
| F-X426 | Verify comparison on the original reported document pair | S | pending | - |
| F-X427 | Correct Word document-grid character pitch units | S | in-progress | codex |
| F-X428 | Render Chinese counting numbering formats | M | in-progress | codex |

## Sequencing note

The stories have no in-sprint implementation dependencies. The user approved starting independent approved designs while unrelated native evidence remains open. F-X269 and F-X423 have approved bounded designs from new native controls. Preserve historical worker state and failed evidence. The user added PRs #460 and #461 as distinct stories. Stage affected layout test binaries and the shared hash harness in separate waves where their changes overlap.

## Carried to S113

The user carried F-X192, F-X219, F-X424 and F-X426 to S113. The four pending rows remain above as the original S98 wave record. Carry reasons and entry conditions are in the [sprint plan](SPRINT_PLAN.md#sprint-s113-deferred-word-interoperability-and-bibliography-recovery).

## Definition of done for this sprint

- F-X269 verifies native static shadow geometry and falloff, the wipe paint domain and held entrance-wipe composition on the regenerated controls. F-X429 in S113 retains original-file qualification with the same thresholds.
- F-X423 verifies legacy footer flow on the reconstructed cases and the mode-only Word controls. F-X430 in S113 retains the original seven inputs, 0.5 pt frame-edge and following-flow limits, and physical font verification. Keep the tall-header control.
- F-X427 applies the signed 1/4096 pt character pitch delta to eligible character-grid runs. A synthetic negative-pitch source retains its text and horizontal flow after the fix. Run opt-out and direct paragraph controls distinguish their observed horizontal behavior.
- F-X428 renders both Chinese counting markers through the existing numbering consumers and qualifies Word-specific value boundaries, legal numbering overrides, and heading/navigation agreement.
- Use the Word build installed on the implementing machine and record its version and build with the exact test inputs. Finish the applicable scoped checks, deterministic hash verification and independent review.
