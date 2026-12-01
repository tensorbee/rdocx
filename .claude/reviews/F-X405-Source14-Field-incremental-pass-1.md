# F405 Source14 Field incremental pass1

**2 defects, 0 smells, 0 nitpicks.** This is the bounded lower Field and Native fallback increment review. It is not a full feature microscope or completion decision.

## Binding, scope and independence

Read HANDOVER first and authenticated all42 members of `.claude/scratch/F-X405-implementation-checkpoint14-20261201/MANIFEST.json`, SHA-256 `046fa20fd4f7e031566a72427b236c8bafbe602753336681275b7c3567a9ea64`. Current worker source355 matches map `ec8bcb03cc1b5d9f211ceb5772e995a86eb89d60e1334b5c45e6960942ceaf2c`. All355 modes, config30 and HLD5 match. Actual progress is `ac1a90ce6558c4507570a113218b633908c0262d93a999958e9d5ec2b5997758`. Canonical Root plan remains `89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1`, distinct from historical worker plan9e356853.

Read the complete103450-byte OWNED.diff, all changed production contexts, callers and the two new controls. The five replay images equal their beforeimages. The delta changes lower text/content_control/revision, Native field and exactly three Native document test calls. Other350 sources, comparison/properties, existing regression suffix, four Q1719 gates and Q1757 shipping bodies remain unchanged. The recorded1368 old test names/order and literal/numeric sequences are preserved. That static preservation is not compiler or runtime qualification.

All source citations below use the authenticated frozen Source14 `after/` images in this packet. Lower text is SHA-256 `185c21d728e54fd2e18d73f0083889e4041210a1b8760151c742aa75bebbb18e`. I authored none of this Rust or these two controls. My earlier upper30-row material is excluded except for byte preservation. Only this report was written. No compiler, Native run or target inspection was performed.

## Defects

### D1. The new Field transport has concrete name and ownership compile blockers

At `crates/rdocx-oxml/src/text.rs:24679`, write_mixed_field_run creates template_capture. Its next line constructs RunCaptureContext with `word: template_&capture`. That expression refers to no declared template_ operand and to capture while that binding is being initialized. It does not supply the optional borrowed template capture required by the changed segment writer. The standalone syntax parse can accept the expression grammar and does not resolve its names or types.

There is also a moved-borrow failure in set_nth_legacy_form_value_with_work. The method derives capture from `owned.as_ref()` at8494. After the staged Result, line8566 moves the Some owner out of owned, then line8567 uses capture, which can still borrow that owner. The owned standalone branch therefore cannot satisfy Rust's ownership rules.

Close the actual operand and owner lifetime through the last acceptance check, preserving the existing Word capture alongside the separate Body parent and preserving the old Result before finalization. These are grouped introduced Field caller/ownership compile closure failures, not two semantic runtime witnesses. No new issue ID is allocated here. Source13's historical failed CHECK and the corrected Q1756 test calls do not qualify this new source.

### D2. Paragraph Field dispatch drops its available inherited Body parent

The changed paragraph core already receives the actual PropertyReplayContext at `crates/rdocx-oxml/src/text.rs:23600` and checks replay.capture at23622. However, all five newly migrated Field dispatch sites explicitly pass None as the Body operand:

- Untouched physical Field span to write_field_raw_output at23943.
- Published and Source span writers at23963 and23971.
- Single synthetic Field writer at24012.
- Mixed Field run writer at24050.

These are selected contextual paragraph branches, not independent public entry points. Downstream run_field_for_write acquires a fresh Field owner when that operand is None at24441. write_field_with_result_properties similarly acquires at25193. The raw-output path instead retains no Body parent for its sticky check and namespace closure at24620 and24648. Thus an active paragraph operation can either renew from a child Field or omit the actual parent debit/check on the preserved-span route. The initial paragraph zero-byte check does not account for later Field namespace insertions or make the child owner identical to the parent.

This violates the approved mandatory-parent rule in `.claude/plans/F-X405-design.md:655` and the contextual Paragraph/Run route at667. It also contradicts this increment's claim that actual paragraph callers forward the new parent. It is an introduced migration error in these changed calls, not a finding against declared unfinished ordered/removal/layout work.

Forward the actual replay parent through every affected Field branch while keeping WordOperationWork separate. Preserve independent None callers only at their genuine standalone frontiers. Add an affected paragraph dispatch control that distinguishes genuine inherited exhaustion from a fresh child allowance, including the untouched physical span and mixed/single Field paths. The current new direct Field and replacement-array controls do not traverse these paragraph writer dispatches.

## Other affected requirements assessed

No additional defect was established in the following changed regions, subject to D1/D2 and unrun controls:

- Field/Instruction construction acquires from actual supplied argument/switch Fields and cached runs before nested attachment validation. The scalar-only legacy constructor uses its selected empty forest and carries it through generated candidates. It does not enroll generated XML as another input.
- Cached validation returns its owned root beside the source-byte result. Setter root acquisition includes the original Field and supplied runs. Inherited calls reuse the supplied parent. Locked/range checks and existing Word work retain their selected order. Both annotated candidate install routes finish/check before replacing self, and their writer/reparse chain receives the same capture.
- Parsed source replacement and detached/span bodies retain their no-source/no-span distinctions and whole original owner acquisition. Inherited no-span success checks the sticky state. Existing map/emission/Source selection remains separate from the numerical Body parent.
- Raw closure carries the parent into actual mapped emitters. Allocating closure charges inserted bytes before allocation, while final transport charges actual generated/escaped pieces before each write. Borrowed/no-insertion paths check zero-byte sticky acceptance. Arbitrary external Writer failure retains the approved partial-output behavior, not a new rollback promise.
- Control projection/setter acquisition uses the actual held Control. Its private projection, real parse and child writers use the supplied parent. Candidate-only mutations and old false/None outcomes retain the final success check. Revision's changed raw writer forwards replay.capture.
- Native preflight_current_field at `crates/rdocx/src/field.rs:22932` selects source_replacement_with_body_work only for an actual Some parent and preserves the independent None adapter. Existing raw-byte equality fallback and its existing Result propagation remain. No equality of bytes grants Source authority.
- Q1756 changes only the three direct independent reopen test calls to the renamed core with explicit None. Q1757's known debug comparison remains byteexact and pending. It is not relabeled as a new defect in this increment.

The two new controls establish supported source/cache and nonempty annotation premises before their refusal checks. Their depletion helper invokes the real same-input namespace closure, checks its first added declaration length and eventual sticky refusal, and does not assign counters or learn a depletion constant. They check no-span refusal, replacement-array append custody, Field install custody, fresh independent health and locked-error priority. All such premises and tails remain UNCOMPILED/UNRUN in this review. The finite loop is a runaway guard, not an expected spending count. No passing constructor or syntax-only result is semantic evidence.

## Limits and disposition

Source13's CHECK failure remains historical. Any concurrent Root Source14 CHECK must be assessed from its actual ended capsule separately. No fresh compile or runtime result was supplied or claimed here.

The declared remaining deep ordered-slot/removal/Revision/placeholder/generated/property work, Native/evaluator/layout/REF/TOC roots, save/comment transport, observation, HLD and full LOCAL/scoped/final obligations remain pending. They are not manufactured incremental findings. Repair D1/D2 under a separate normal phase and review their actual affected closure before qualifying this source's semantics.

Defects: **2**. Smells: **0**. Nitpicks: **0**. End of review pass.
