# F-X358, Q557 selector wording correction, pass 1

**Reviewed**: One paragraph replacement at plan line424 and the separately appended Q557 registrations.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Scope and independence

Root authored this wording correction. I previously identified the older selector sentence during planning triage, but did not author this replacement or the selected Q444 contract. This finite review checks the correction against that already selected contract. It does not requalify Ruby prototypes, source, runtime observations or the whole design.

Read `.claude/scratch/F-X358-q557-selector-wording-correction-20261122/HND.md` first, then captured before/after images, EDIT and MANIFEST, current governing Q444 text and Q557 registrations. Only this report was written. No source, scripts, tests, runtime, status, held tree or stopped alias work was accessed or changed.

## Literal correction

All four declared member hashes and byte lengths match MANIFEST. Captured before is `601b78494112574c50e42555f6f889bde0e347ca81b836a15eba3ea70c4bfd80`, after is `105559f8782370651dd3a0887feb6c0729dd1f31c0313fff998aa8b33fd10e28`. The complete image diff has one changed paragraph, with identical surrounding content. Its removed and inserted strings match EDIT.old and EDIT.new. Reversing that sole substitution reconstructs the captured before image, with no other inverse delta. Sources: `.claude/scratch/F-X358-q557-selector-wording-correction-20261122/EDIT.json:3`, `.claude/scratch/F-X358-q557-selector-wording-correction-20261122/MANIFEST.json:3`, `.claude/plans/F-X358-design.md:424`.

Current canonical content differs from captured after only by the separately disclosed appended Q557 registration. Its disposition agrees with the current sprint, backlog and existing progress registrations. Sources: `.claude/plans/F-X358-design.md:2250`, `docs/sprints/CURRENT_SPRINT.md:3713`, `docs/sprints/BACKLOG.md:3766`, `.claude/scratch/F-X358-progress.md:538`.

## Semantic preservation

The replacement removes the superseded unresolved three-method selector assertion and points to Q444's actual selected shared lower-private physical policy and two CT_P coordination methods. It preserves the requirement for one selection policy and expressly forbids duplicated Native/lower traversal or an additional public selection API. Sources: `.claude/plans/F-X358-design.md:424`, `.claude/plans/F-X358-design.md:1355`, `.claude/plans/F-X358-design.md:1378`.

Seven remains the B2/B4 callable subset, rather than the complete public-model or SemVer inventory. The two prospective methods, three lifecycle methods and two completion/resolution functions retain their existing inventory and signatures. No method becomes available by this correction. Sources: `.claude/plans/F-X358-design.md:1327`, `.claude/plans/F-X358-design.md:1347`.

Actual source, borrow, order, cost and representative mapping obligations remain explicit in the replacement and unchanged governing contract. Effectful prepare-and-borrow, ready-only installation, detached caller atomicity, real context, allocation/copy costs and mandatory Simple/Complex/noncontiguous/nested/held/reopen/refusal representatives remain intact. The retained distinction between algorithm coherence and implementation qualification is unchanged. Sources: `.claude/plans/F-X358-design.md:1351`, `.claude/plans/F-X358-design.md:1359`, `.claude/plans/F-X358-design.md:1361`, `.claude/plans/F-X358-design.md:1371`, `.claude/plans/F-X358-design.md:1373`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found

No literal inverse mismatch, inventory expansion, weakened source/borrow/order/cost gate, lost representative obligation or unsupported availability/status claim was found in this finite correction. Draft status and wider B1-B4/provider/formal/final obligations remain unchanged.
