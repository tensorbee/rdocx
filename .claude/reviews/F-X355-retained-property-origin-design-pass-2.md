# F-X355 retained property origin design review, pass 2

1 defect, 0 smells, 0 nitpicks.

Reviewed the amended canonical plan on cc58f5fb5, whole-file SHA-256 1b3a7e83bae03ae83dfc4501d571d3becf8b207d597ebf3fbdcf73f21278774c. Source citations below refer to the F-X355 worker.

## D4. The changed border and tab callback retires the records before the writer

The public case required at .claude/plans/F-X355-design.md:5664 changes a border and an original tab through the same detached rich callback. The published client f355-border-tabs-edit.rs:21 actually calls set_border_bottom, try_set_tab_stop and add_run. Its check at :37 verifies the changed color and tab position and a retained producer attribute. The recorded checked1 output loses the sole authored root declaration in both mixed cases and both orders.

The required chain cannot obtain the two original occurrence proofs through the eight methods at .claude/plans/F-X355-design.md:5563. Native set_border_bottom delegates at crates/rdocx/src/paragraph.rs:1963 and takes a mutable property loan at :1983 through ensure_ppr at :2863. The plan at .claude/plans/F-X355-design.md:5625 correctly retires detached proof before an unrestricted loan. Native try_set_tab_stop separately validates the requested position, reads the selected properties, deep-clones them at crates/rdocx/src/paragraph.rs:2590 and installs the candidate only after its successful refresh at :2602. The lower refresh at crates/rdocx-oxml/src/paragraph_properties.rs:2077 merges the old tab carrier, reparses it and replaces that raw buffer at :2083. This happens before the final positioned writer, even when the eventual final merge can copy its whole input. The prospective public owner has neither a bounded border update nor a controlled clone, refresh and installation for the tab mutation. The new rules for the final writer at .claude/plans/F-X355-design.md:5648 can transport only a record still held at that point.

Specify a bounded handback for the reached border field mutation and the real tab clone and refresh. A missing tab, rejected position or refresh error must keep the old eligible owner through the original successful return or error. An accepted tab update must rebind surviving records at the real candidate clone, observe the selected raw opening copy at refresh, and install the resulting records with the candidate. Preserve unrelated sibling origins and retire any genuinely replaced member. If a different existing operation supplies the handback, name it and show how both original physical occurrences survive the callback. Qualify both setters separately and together through the real public edit, repeat save and reopen. The two mixed cases must assert their exact asymmetric pair of openings. The predecessor client currently prints that pair at f355-border-tabs-edit.rs:42.

## Prior findings and hygiene

D1 is closed at .claude/plans/F-X355-design.md:5593. The proposed writer captures the output length before the leading space and after the closing quote of each actual generated attribute at crates/rdocx-oxml/src/text.rs:37332. It preserves the old suffix coordinates after the delimiter at :37347.

D2's final-writer finding is closed at .claude/plans/F-X355-design.md:5644. The changed border path consumes its actual source root at crates/rdocx-oxml/src/styles.rs:6300. For direct tabs the source opening is selected at crates/rdocx-oxml/src/numbering.rs:3116 and emitted at :3134. The separate rebuilt-root rule protects an unproved replacement. The two direct writes preserve the checks and transport at crates/rdocx-oxml/src/paragraph_properties.rs:4068 and :4115. D4 concerns the earlier callback and real tab refresh.

D3 is closed at .claude/plans/F-X355-design.md:5616. The revised loan retires all reachable run and inline observations before exposing the vector. Replacing the content preserves only the physically moved paragraph properties. The same-length in-place and foreign-candidate controls at :5671 cover the prior public mutation gap.

The empty-own complete-document and nonempty-own singular routes remain separate at .claude/plans/F-X355-design.md:5579. Optional metadata remains deferred past mandatory placement, reconciliation and reopen at :5675. The canonical change is confined to the existing design. The compact predecessor evidence is outside the tree. No additional correctness, API, work, structure or hygiene finding.
