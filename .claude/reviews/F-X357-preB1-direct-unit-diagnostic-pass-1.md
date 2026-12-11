# F-X357 pre-B1 direct-unit diagnostic, pass 1

**Reviewed:** Actual Native30 BODY1 and the frozen combined source `9f15966c8a17ac0640560e40a5c8437290b8562ea594c1e69db82d1011c2caad`. All 54 runtime members authenticated under manifest `15a96751c9ce1c31d6c21fb6ef75675b483181c0abae11b2597adc30dc181738`. Source packet remains `a36addf5584ab7d8c489d6571ea7856125bce6feb32dfe23b4f6963b27bc5bb4`.

**Verdict:** 1 product metadata defect, 0 smells, 0 nitpicks. This is the newly reached failed-capture geometry boundary. The ended authored-fixture assessment is preserved.

## Actual frontier

Worker357 `.claude/scratch/F-X357-preB1-native30-results-20261128/BODY1.stdout:3` through line 8 records all three actual emitted priority-error schedules passing, with the chosen failed owner unqualified, every unit attempted, later owners qualified and retry unable to resurrect the failure. The first direct Style case then independently proves both ordinary and observed readers returned the intended size `InvalidValue` at line 9. `BODY1.stderr:65` records the failure at styles line 15990, and line 66 identifies `premise_layer.pending.is_none()`.

The direct receipt records started and waited true, actual Rust exit 101 and exact guards. Its actual linked artifact is `a50532c0e05f0f445f4451271a2b7dbf036342971cc9c95de3b7274229610967`, 58,464,760 bytes. No target was accessed by this review. This first direct case stops before the projection-matcher call or recovery assertions. The other three direct schedules remain unvisited. There is no seven-case completion credit.

## D1, failed captured parse transports an incomplete root as complete geometry

All following styles citations refer to immutable worker357 `.claude/scratch/F-X357-Q1268-Q1269-fixed1-20261128/styles.rs.after`.

`styles_read_captured_rpr` calls the real semantic parser and then invokes `finish_captured_property` even when its Result is Err (`styles.rs.after:5074`). That is necessary cleanup, but its current geometry transport is not conditioned on successful completion.

The real scoped reader enters the nested Run layer at the actual projected root start. The immutable product freeze `.claude/scratch/F-X357-fullfield-audit-freeze-20261128/crates/rdocx-oxml/src/numbering.rs:1817` passes the same actual reader to the RPr parser, and line 1833 finishes that layer using the current cursor and `model.is_ok()`. The size error happens before the RPr closing tag. Therefore the Run row starts at zero but ends at the cursor after the offending size leaf, not at the complete captured RPr length. `finish_layer` preserves this partial span while marking the failed row Unproved and declining the layer (`styles.rs.after:1483`, `styles.rs.after:1498`). The projection rebase correctly skips non-Selected rows at line 1623.

However, `finish_captured_property` subsequently visits every descendant row regardless of failed parse or Unproved selection (`styles.rs.after:2299`). Its complete-root special case requires the row to span the entire captured buffer at line 2334. This incomplete root does not. The alternative subtracts the captured opening length from its zero start at line 2338, which fails, and sets pending Coordinates at line 2348 through `invalid_coordinates` at line 2406. Thus a normal typed semantic refusal manufactures an optimization coordinate failure from a range that was never complete or eligible for publication.

The runtime did not print the pending enum or internal row vector. The Coordinates explanation is source-derived from the failed typed-reader path, not a claimed printed observation. The runtime independently establishes the expected decoder error and unexpected nonempty pending state. No missing namespace or fabricated malformed-input premise is needed to explain this frontier.

This is not fixed by clearing pending or weakening the test. The real matcher correctly preserves pending-error priority after a semantic refusal (`styles.rs.after:726`). That behavior must remain. The defect is the earlier attempt to transport incomplete failed-subtree geometry as if it were proved complete.

## Bounded correction

On unsuccessful captured semantic parse, quarantine or retire the failed captured subtree's ownership rows and restore its previous parent/displacement without rebasing incomplete descendants. Preserve any genuine existing pending failure, allocation failure, checked-coordinate failure and IO error. Do not clear sticky state or change the old parser Result. No row from the failed subtree may become selected, copied, published or reusable by a later sibling.

Keep successful complete-capture transport unchanged. Preserve genuine source-only and matched rows outside the failed subtree, current-generation checks, physical parent/range proof and existing wrapper error priority. No new reader, parser, Source allowance, error conversion or generic raw exemption is needed.

Requalify the same direct first/late Style/default controls, including exact typed-error premises, read counts and fresh-sibling recovery, and retain the three already-observed owner schedules. This review does not supply that future result. Public API repair, B1 omission, mutation, full feature and final gates are not assessed here.

Only this report was written. No source, plan, scratch, compiler, product, executable or target operation occurred.

END. Review-only lease released.
