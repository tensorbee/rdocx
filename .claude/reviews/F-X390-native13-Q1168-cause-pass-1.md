# F-X390 native13 Q1168 actual alias cause review

Verdict: Q1168 has a supported product cause in the complete physical bookmark inventory. An explicitly closed empty marker is checked with a fresh XML reader starting at its closing tag. That reader lacks the opening-tag context and rejects the valid marker. This is not an invalid alias namespace, entity-valued ID, opaque attribute or child-content fixture. One existing defect is confirmed, with zero additional smells and zero nitpicks.

## Actual facts and independence

Read the frozen Q1172 source HANDOVER first. Root's actual native13 runtime manifest is `0bcde17a942f5b874271d50cf6669209376b8f05f32296ec8f765fa141e9407b`,62 members. Independently authenticated the relevant BODY3 receipt, diagnostics, qualification, raw stderr and PRE/POST guard payloads against it. BODY3 actually returns101 with exact guards. Its first failure is the source-alias public lifecycle, not missing diagnostic capture. I authored the controller, not the product/diagnostic source. This review does not assess my controller or duplicate the other agent's whole-runtime authentication.

Raw BODY3.stderr:2551 records F390_heading_boundary_inputs at position1 with alignment0/0,1/1,2/2. At2552 the immediately ensuing same-position decline is gate05. Actual markers are an empty original side and edited start(true,77,Alias,0,false), end(false,77,None,1,false). Models contain those markers. Actual roots and captured paragraph source preserve z:p, the Word URI, entity-valued z:id='&#55;7', explicit empty start/end syntax and x:proof='keep'. Inventories are `[Some(({}, {})), None]`, so edited inventory is absent, not an empty valid inventory.

An independent ordinary XML-data read of the captured raw paragraph confirms Word-qualified paragraph/start/end, decoded ID77, nameAlias, the preserved foreign proof attribute and zero children for each marker. No product helper, parser API, Source operation or native test was executed by this review.

## Reached predicate and static mechanism

Worker `crates/rdocx/src/comparison.rs:25947` zips the two optional frame inventories. gate05 at25952 declines because the edited inventory is None. Mandatory model/source capture and candidate alignment have already succeeded. No later marker-placement, source-equivalence or opposing-inventory predicate is reached for this Alias attempt.

The frame inventory is built at comparison.rs:12573 by story_wrapper followed by document::comparison_bookmark_keys. Errors are intentionally converted to None there and at worker `crates/rdocx/src/document.rs:23961`. The physical scanner resolves actual namespaces and owned attributes, decodes the ID and name, and obtains the full marker extent with story_element_end. Its nonempty-element branch at23894 then constructs a new quick_xml::Reader from xml[after..end]. For the actual explicitly empty start marker, that slice begins directly with `</z:bookmarkStart>`.

The locked dependency is quick-xml0.41.0, selected by Cargo.lock:1453. Its reader/mod.rs:242 defaults allow_unmatched_ends to false, and reader/state.rs:241 returns UnmatchedEndTag when emit_end has no opened start. This fresh child reader has no opened start. Therefore the branch at document.rs:23897 cannot return the expected End event for this otherwise valid empty paired marker. Its Err propagates through the inventory closure and becomes None. This statically determined context failure explains the observed gate05. The internal error string was not logged by native13, so it is not represented here as a directly observed runtime message.

Word aliases are already resolved by story_namespace at document.rs:15102 and the modeled Word parent/child dispatch at15247. Marker child names are admitted under the paragraph at15140. The typed markers and ordinary XML-data facts agree. Renaming z to w, self-closing the fixture or dropping x:proof would conceal the product defect and fail the source-preservation purpose.

## Narrow repair boundary

Repair the marker-content validation using the already bounded actual full marker extent and its opening/closing context. Preserve exact physical source, namespace aliases, decoded ID/name, pairing/order, uniqueness, marker-position and no-child/no-extra-content requirements. A local complete-element read or equally exact owned boundary proof is a concrete direction. Do not globally enable unmatched end tags, weaken XML validation, change the optional-inventory refusal, manufacture a complete inventory or widen modeled child grammar.

The accepted-view marker scanner at document.rs:23763 uses the same fresh-reader-on-closing-suffix pattern. Record its shared supported scope in the remediation rather than silently leaving the context defect there or treating it as an unrelated speculative audit. Its exact callers and affected controls remain subject to the approved source phase. The heading-pair admission at comparison.rs:26072 already distinguishes empty paired markers from real child/content through actual parsed owner extents, which is consistent with the intended invariant.

Keep the original Alias fixture, entity spelling, explicit closing tags, opaque proof attribute, public success requirement, both saved/reopened destinations and real second comparison. Add or reuse focused positive self-closing versus explicit-empty partners, plus actual child/text/comment/PI and malformed closing negatives within the existing test module. Ordinary repaired execution must establish later predicates and full lifecycle success. Removing gate05 or replacing None with empty sets is not a repair.

This is the Q1168 inventory-context cause, separate from Q1167's repeated DrawingML comparison and Q1162's earlier signature mismatch. The flagged namespace BODY1 pass is not ordinary GREEN, and this still-failed BODY3 supplies no mutation credit. No later gate or final acceptance is claimed.

END. Only this canonical review report was written and prose-checked. No source/driver/worker/target/Cargo/native/helper/Source operation or rerun occurred. Review lease released.
