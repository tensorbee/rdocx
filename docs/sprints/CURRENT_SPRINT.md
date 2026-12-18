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
| F-X269 | Qualify PowerPoint shadow falloff and wipe paint domains | M | pending | - |
| F-X423 | Qualify seven header and footer frame cases in Word | M | in-progress | codex |
| F-X424 | Qualify shared footnote references across a Word save | M | pending | - |
| F-X426 | Verify comparison on the original reported document pair | S | pending | - |
| F-X427 | Correct Word document-grid character pitch units | S | in-progress | codex |
| F-X428 | Render Chinese counting numbering formats | M | in-progress | codex |

## Sequencing note

The stories have no in-sprint implementation dependencies. Reset F-X219 and F-X192 designs and establish the evidence-supported F-X269 design before implementation. Reassess their estimates once the native evidence is available. Input intake and generated diagnostic evidence for F-X423, F-X424 and F-X426 can proceed independently. Preserve historical worker state and failed evidence. The user added PRs #460 and #461 at intake as distinct stories. Eight pending stories exceed the normal sprint count, so reassess capacity and stage changes to the shared layout and hash-harness files in separate waves before launch.

## Definition of done for this sprint

- F-X219 establishes faithful zero, intermediate and full-opacity text watermarks in native Word and the pinned LibreOffice version, with own-renderer and API agreement and atomic refusal controls.
- F-X192 qualifies the remaining Word bibliography catalogue with the pinned styles, selectors, collation, rich source behavior and exact reopened outputs.
- F-X269 separately qualifies native static shadow geometry and falloff, the wipe paint domain and held entrance-wipe composition using the retained controls and thresholds.
- F-X423 uses the original seven frame inputs. The six frame-edge comparisons meet 0.5 pt, and the explicit-text footer fits its page with matching following text flow. Keep the tall-header control.
- F-X424 starts from a Word-saved document with two physical references to one normal footnote. Verify the graph and qualify pending and resolved comparison outputs in Word and the SDK under Q-A430-28.
- F-X426 verifies the original comparison pair, a sanitized equivalent or an equivalent reporter run. Word opens the redline without repair, and accepting and rejecting recover the intended edited and original stories after save and reopen.
- F-X427 applies the signed 1/4096 pt character pitch delta to eligible character-grid runs. A synthetic negative-pitch source retains its text and horizontal flow after the fix. Run opt-out and direct paragraph controls distinguish their observed horizontal behavior.
- F-X428 renders both Chinese counting markers through the existing numbering consumers and qualifies Word-specific value boundaries, legal numbering overrides, and heading/navigation agreement.
- Use the Word build installed on the implementing machine and record its version and build with the exact test inputs. Finish the applicable scoped checks, deterministic hash verification and independent review.
