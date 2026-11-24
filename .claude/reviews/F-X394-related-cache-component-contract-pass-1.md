# F394 related-cache component contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and inputs

Independent bounded assessment of the new final section, B3 finite related-cache refresh accounting proposal, at `.claude/plans/F-X394-design.md:2734`. I did not author this proposal. Earlier F394 UV source corrections and source/runtime assessments are adjacent work, not independently recertified here. This report evaluates the new component counts, error/state schedule and receipt exclusion only.

Read the ordinary-resumption HANDOVER and current progress first, then the new section, preceding B3 context and its cited ordinary Rust definitions. Inputs at read: sole plan SHA-256 `60a04d719e3996a41793121e1503fa86aa423fc7da5bcd17e76572b9e0790ab9`, 223505 bytes, progress `7292de76f5365b25862633986baf13be68cab375dbaf8929c430674c71a02596`, and canonical Native document.rs `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87`, 4621396 bytes. The historical resumption HANDOVER supplies custody context, not current runtime availability or a reversal of later finite qualifications.

The report path was absent and untracked before writing. Only this file was written. No source, plan, progress, shared record or status changed. No runtime, Cargo, target, held tree, script, controller, process record, probe or stopped alias preparation was accessed.

## Reached counts and ownership

The primary saves_as expression prepares self before other. In its read-package branch, failure in self.saved_package or its reread prevents evaluation of the other preparation. In the ZIP branch, the first saved package must also finish write_to_buffer before other preparation. Both branches contain at most two primary saved_package calls. Source: `crates/rdocx/src/document.rs:30761`.

Each saved_package calls staged_current_output once. That validates the model, creates a staging clone and calls prepare_staged_output once before signature persistence. Therefore receiver and candidate in the proposal denote the two compared document preparations. Refresh mutation happens on their staged clones, not directly on either borrowed saves_as receiver. Sources: `crates/rdocx/src/document.rs:30968`, `:30982` and `.claude/plans/F-X394-design.md:2744`.

The helper chain reaches one refresh per completed preparation prefix, after current Field preparation, preflight, typed identifier work, related-story flush and drawing canonicalization, and before final flush_to_package. Earlier errors retain their opportunity to stop the refresh. Sources: `crates/rdocx/src/document.rs:31139`, `:31157`, `:31207`, `:31225`, `:31241` and `:31255`.

Consequently the proposed primary-component maxima of two footnotes attempts and two mandatory comments attempts are coherent. They are bounds on reached calls, not guaranteed counts or complete transaction totals. The R formulation correctly retains actual prefix truncation and repeated payload lengths. Source: `.claude/plans/F-X394-design.md:2738` and `:2744`.

## Optional reconciliation versus mandatory refresh

prepare_staged_output performs at most one optional comments parse when both a model and part name exist and the payload lookup succeeds. It uses from_xml(...).ok() and compares the optional parsed result to the current model when updating comments_dirty. Its swallowed parse error is not the mandatory refresh error. It can mark dirty before later related-story publication. Source: `crates/rdocx/src/document.rs:31270`.

The two primary output preparations therefore contribute at most two additional optional comments attempts. Preserving this separate count avoids crediting an earlier optional parse against a later reader or assuming both read the same package epoch. The proposal explicitly retains that distinction at `.claude/plans/F-X394-design.md:2742` and `:2744`.

For ordinary refresh, the actual helper first checks footnotes name and package payload, parses with the existing lower reader, installs its fresh Arc and then clears footnotes_dirty. Comments is attempted afterward under its independent name/payload checks. Its actual parser must succeed before installing the comments Arc and clearing comments_dirty. A comments error can therefore leave the staged footnotes replacement and dirty transition completed. Missing pairs leave that corresponding model and flag unchanged. Source: `crates/rdocx/src/document.rs:33272` through `:33311`. The proposal preserves this partial state rather than inventing an atomic refresh at `.claude/plans/F-X394-design.md:2740`.

The Source/template branches in that helper are not converted into ordinary read reuse. Their take_related_source and source_notes/source_comments behavior remains outside the proposed ordinary component. Existing signatures and reader behavior are retained.

## Receipt and wider-work limits

Zero SaveBlockFactReceipts entries and lookups is a prospective exclusion rule for this component, not a statement that its reads or allocations are zero. The helper takes only its existing optional TemplateMainWriter and has no block-fact receipt parameter. Retaining mandatory rereads without a completed-read receipt is consistent with the proposed exclusion. Sources: `crates/rdocx/src/document.rs:33272` and `.claude/plans/F-X394-design.md:2740`, `:2748`.

The broader receipt Vec search remains explicitly L*K complete-key comparisons, with an acceptable bound or alternative still requiring disposition. This component does not solve that cost. Sources: `.claude/plans/F-X394-design.md:1030` and `:1079`.

Debug saves_as additionally invokes actual reference to_bytes calls under without_staging_work. Suppression of observations does not eliminate that execution. Direct add_footnote and create_footnote_at also flush and refresh before their later publication. These are expressly separate from the two primary preparations. Sources: `crates/rdocx/src/document.rs:30788`, `:41203`, `:41301` and `.claude/plans/F-X394-design.md:2746`.

Presented byte lengths remain an extent measure rather than parser, allocator or latency ceilings. No equal-byte deduplication, missing-payload fallback parse, skipped unchanged reader, prepared-model carry or error reclassification is introduced by the proposal.

## Disposition

No new defect, smell or nitpick is established for this finite refinement. It supplies a coherent source-derived related-cache component bound while preserving optional reconciliation, mandatory reader order and actual staged partial effects. It does not establish complete transaction fan-out, a full B3 work bound, runtime qualification, a selected public latency threshold, provider availability or formal acceptance. The broader B3 and B1/B2/B4 obligations remain explicit at `.claude/plans/F-X394-design.md:1079` and `:2748`.

End review without remediation.
