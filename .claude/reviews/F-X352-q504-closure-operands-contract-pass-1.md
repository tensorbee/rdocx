# F352 Q504 closure operands contract pass 1

Independent finite assessment of Model's operand/phase refinement. **Defects: 1. Smells: 0. Nitpicks: 0.** Full scheduler availability is outside this pass and remains explicitly stopped.

I authored the older Q504 overlap proposal and preceding Body/capture analysis. I did not author this refinement. This pass checks Model's actual seven-site partition, dependent staging and named remaining stop against the frozen producers. It does not independently approve my earlier proposal or certify a complete schedule.

## Authentication

Read HND first and complete CONTRACT/PINS. Authenticated all17 directly read current reference pins and both output pins. Verified the remaining canonical raw_xml content pin through its matching ordinary frozen CP112 source image, without reading the live canonical source. Historical metadata pins are correctly identified as historical, rather than asserted to match current files. All61 stopped-source members authenticate unchanged.

Refinement CONTRACT SHA-256 is `1d26e248a49254bbff1f9ed9f53742c5ad2c29cbf21ccb13dc3b548e62443e02`. PINS SHA-256 is `b39442a3bc6ec5fa88b0ae87437ab701628773954938943f7792726cce42ece5`. Current pinned sole F352 is `3ebd7ee22dfff3a70164fc4aabb7374de5d10d4af2bee3cff13695a8705474ac`.

For citations below, C is `.claude/scratch/F-X352-q504-closure-operands-refinement-20261121/CONTRACT.md`. D is `.claude/scratch/F-X352-q493-q497-namespace-source-revision3-20261121/references/crates/rdocx-oxml/src/drawing.rs`, SHAacc5a69b. CC is that packet's `references/crates/rdocx-oxml/src/content_control.rs`, SHA0e46878f. LD/LT are its `before/crates/rdocx-oxml/src/document.rs` and `text.rs`, SHA0e1af9ac/5d96e658.

## Defect D1, outer AlternateContent closure is missing from the finite producer partition

C:18 lists only the selected Choice drawing's resolver-based closure as the AlternateContent site. C:47 defines three operand families, C:55 describes AlternateContent contexts as resolver-enumerated, and C:65 provides only AlternateDrawingScoped in the proposed discriminator. The same actual function has an earlier distinct closure at D:518: parse_alternate_content_admitted calls raw_with_external_bindings over the ENTIRE AlternateContent raw with namespace_bindings(inherited_prefixes), before constructing its NsReader, selecting a Choice or checking any drawing inventory. The actual run reaches this function at LT:10496.

That earlier call uses encoded inherited bindings, with no drawing helper's extra bare-w fallback. Its temporary binding vector also has a different lifetime from the drawing constructor's retained full/ancestor/lost vectors. An Err is converted directly to None through .ok()?, before any listed selected-drawing producer can run. On success it allocates its own whole-block temporary Vec even when no Choice drawing is selected, including a VML-only fallback path. It cannot be merged with the D:584 selected-drawing closure or omitted because no typed Body is ultimately projected.

This is also relevant to the selected default-absence delta. A new outer sdt reset can reach the encoded inherited prefixes of this call. The whole AlternateContent block can then require its own reset for an unprefixed descendant, before any resolver-enumerated Choice context exists. Thus the omitted site can introduce an independent copy and prerequisite under the exact mechanism being refined. No resolver undeclaration assumption or new executed fixture is needed to identify this producer.

Required correction: add the outer AlternateContent scope closure as a separate actual site, with its exact encoded/no-extra-fallback operand, temporary owner, success/None boundary and prerequisite relation to Choice enumeration and the selected-drawing closure. Amend the operand-family/discriminator/next-factoring table accordingly. Keep its successful temporary work when later selection rejects a candidate. This is a concrete missing current producer within the finite partition, not a demand to finish the deliberately unavailable full scheduler in this review.

## Other bounded assessment

The seven listed sites themselves have substantive source support. Scoped Inline/Anchor use full drawing bindings, their stores use the actual lost-binding difference, and Anchor stored closure uses raw rather than scoped_raw. Mapped WordFieldInput versus ordinary closure are alternatives at the same call site. LD:3421 preserves actual map-length validation, initial_delivery and registry while the common helper classifies inserted bytes as Generated. The packet correctly avoids doubling those alternatives or inferring authority from a span.

The dependent staging requirement is sound within the stated scope: an outer mandatory closure can prevent a later typed constructor entirely, while a later constructor/postscan failure cannot erase successful earlier temporary copies. The packet correctly retains default absence as demand without Original namespace allowance and leaves resolver undeclaration behavior unproved.

The remaining postscan/control-entry stop is honest. D:2503 completes the typed anchor before non_visual_drawing_id, image_relationship_ids and chart_relationship_id, then reaches the stored closure. The selected relation-value decoder at D:1859 can fail after earlier typed text-box work. DrawingChildAction alone does not encode that postscan selection. CC:2509 separately consults projected parent facts or property-measurement refusal before entering typed content, with a different later child-error fallback. The refinement does not claim these unavailable shared schedule predicates already exist. D1 requires adding the earlier AlternateContent prerequisite to this next finite work scope.

## Categories and disposition

- Defects: 1, D1 above.
- Smells: 0.
- Nitpicks: 0.

Correct the finite site/operand partition before selecting its next factoring scope. Full Q504 remains STOPPED, and no source lease, scheduler certification, SourceReady, repair, funding/provider/formal or final credit follows. No Rust or new execution occurred. Only this report was written, with no product/shared/live/target/controller/process/probe or held-tree access. End of pass.
