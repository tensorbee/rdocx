# F-X357 retained PPr source pass 1

## Verdict and scope

Defects: 0. Smells: 0. Nitpicks: 0.

Independent first bounded review of the new retained PPr tab and pBdr component against M1 and Q1213. Reviewed only the four immutable afterimages, beforeimages and forward/inverse diffs in worker357 `.claude/scratch/F-X357-retained-ppr1-20261128/`. Manifest `c1242814e893ccff60af2d16a2b300b1f68a7f0e24161ac6964b8f1207392952` and all 22 members independently authenticate. Citations below identify those afterimages, not evolving live author files. Unchanged canonical components are not recertified.

## Source assessment

The tab producer at `crates/rdocx-oxml/src/numbering.rs:2400` forwards the optional observation to its existing mandatory CT_Tabs reader. The actual unchanged copy becomes an emission only after its existing copy succeeds. Changed output forwards through the existing occurrence merger and records the successful current item bytes, with real item indices. Empty current tabs retire membership, including when opaque container bytes survive. Ordinary and FieldXmlEmission callers continue to pass None and retain their original reservation, writer and error sequence.

The pBdr producer at `crates/rdocx-oxml/src/borders.rs:662` similarly reuses the actual existing reader. Only the real selected owner with a nonempty current typed border receives an observer. Earlier duplicate owners and cleared fields cannot create membership. The merge at `crates/rdocx-oxml/src/styles.rs:3609` reuses the existing semantic key and selected physical index. Its callbacks distinguish copied retained children, changed selected children and genuinely generated children. The explicit border-slot mapping at `styles.rs:3768` follows the actual typed family, rather than extending XML name eligibility.

Retained PPr replay at `crates/rdocx-oxml/src/paragraph_properties.rs:3316` resumes the genuine current-generation parent before forwarding nested work. The actual successful outer copy precedes coordinate staging at `paragraph_properties.rs:3593`. `styles.rs:785` requires a selected whole reader root with exact allocation extent before declaring copy emission. `styles.rs:841` validates the resumed generation. `styles.rs:866` maps only the entire rewritten root and its independently exact suffix, with checked output arithmetic. The new guard at `styles.rs:946` preserves an already staged inner piece instead of overwriting it with an enclosing mapping. Existing enclosing writer completion commits those candidate ranges, retaining pending coordinate/phase failures rather than inventing source authority.

The two new tests at `styles.rs:7168` and `styles.rs:7250` visit actual copy, edit, growth and clear paths. Their expected counts are independent fixture literals. They require exact ordinary-fragment equality, concrete selected family/parent geometry, opaque KEEP preservation and nonmembership, and genuine new tab insertion without a fabricated source occurrence. The border control requires the last left alias and excludes the earlier start alias from selected leaf geometry.

## Actual evidence and limits

Native7 runtime manifest `36dabf6735e49bc41b0b06ba8c7e3259a0c117a097ddeae048fab17b2674d1e7` and all 41 members independently authenticate. All five actual children started, directly waited and exited zero: LIB32730, CAT32862/32880 and BODY32886/32892. All receipts record exact guards, fatal and final errors are null. The recorded current artifact is `952e04406956f8bc46a2e0e0777e8e14dcb69a28ceb94a388219314b45b5473f`, 55,640,520 bytes. Both raw bodies contain the exact selected test, four-case completion marker and a one-pass, zero-failure footer.

These are eight actual mechanism-positive cases. They do not prove every retained occurrence, invalid input or metadata-allocation failure dynamically. Reader reuse, None and FieldXmlEmission preservation above are source assessments, not new runtime claims for those modes. Main-style/default/conditional/section closure, whole-unit qualification, B1, full 165/23 coverage, meaningful mutants, strict/scoped/full verification, HLD completion and final integrated riders remain pending. No full feature verdict follows from this component report. No source edits, compiler execution, target access or probes occurred during review.
