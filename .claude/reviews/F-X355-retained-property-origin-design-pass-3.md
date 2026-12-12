# F-X355 retained property origin design review, pass 3

0 defects, 0 smells, 0 nitpicks. D1 through D4 are closed in the design.

Reviewed the canonical plan with whole-file SHA-256 ee666392271ef5bb23d168cb0269dc2568995e20e9d267180fe53d3da8b16915. The source paths below refer to the F-X355 worker. The design declares ten methods on the owned reader at .claude/plans/F-X355-design.md:5563 and accounts for 59 lower methods and twelve types at :5728.

## D4. Border and tab edits through the actual public callback

The border assignment at crates/rdocx/src/paragraph.rs:1982 needs only the modeled borders. The bounded loan at .claude/plans/F-X355-design.md:5668 retires all observations on descendants reachable through that option before lending. Replacing an entire CT_PBdr cannot invalidate the disjoint paragraph property's revision_xml allocation or its tab carrier. Border clearing must preserve its existing absence behavior before obtaining a loan, as required at :5677.

The tab operation at .claude/plans/F-X355-design.md:5679 receives the staged typed tabs at the old refresh point. Native still checks signed position at crates/rdocx/src/paragraph.rs:2582, presence at :2587 and index at :2591. The checked add at :2518, missing removal at :2623 and absent clear at :2642 retain their distinct results. Lower refresh at crates/rdocx-oxml/src/paragraph_properties.rs:2117 uses the selected raw carrier, merges it and reparses the typed tabs before installing. Unchanged output can carry proof through the actual copy at crates/rdocx-oxml/src/numbering.rs:2749. Changed direct output can carry its verified opening through the selected source event at :3116 and :3134. The proposed operation installs only on successful completion. The original receiver can keep the allocations of unrelated raw children throughout. Neither the caller's candidate nor the forced occurrence supplies proof for a new attribute. This resolves the gap between the checked public edit and the final writer.

The predecessor's actual callback, f355-border-tabs-edit.rs:21, exercised both setters and then added a run. The successor still needs to assert both mixed root declarations, the changed child values, repeated and reopened output, and absence and error controls. These are implementation gates under .claude/plans/F-X355-design.md:5700 and :5740.

## Earlier findings, failure priority and hygiene

- D1 remains closed. The span starts before the leading space and ends after the closing quote in the substantive builder at crates/rdocx-oxml/src/text.rs:37272. The separate opening-end pair retains its existing contract under .claude/plans/F-X355-design.md:5597.
- D2 remains closed. The final border and tab merge writes in crates/rdocx-oxml/src/paragraph_properties.rs:4043 receive the producer-specific copy decisions required by .claude/plans/F-X355-design.md:5648, including later handling of the Word declaration.
- D3 remains closed. The run loan retires all reachable records before yielding. Whole-content replacement transfers only the original physically moved paragraph properties. The public matching-candidate and in-place-rewrite controls remain at .claude/plans/F-X355-design.md:5707.

The complete-document and singular finishers retain their old output shapes and work at .claude/plans/F-X355-design.md:5583. Metadata failure stays subordinate to the real placement, relationship, reconciliation and reopen results at :5711. The canonical amendment occupies the existing design. This review adds one report. No further correctness, coverage, API, structure, performance or hygiene finding.
