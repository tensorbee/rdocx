# F-X387 original control span pass 1

Defects: 1, confirming registered Q1542. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent focused source assessment of the direct physical control-span join in immutable CORE-CHECKPOINT2. Authenticated manifest04e340777147bd76477a827dc9db15258f072cb2900960adef70466f707d2b8d and all15 payloads. The comparison afterimage is d48e6c8ea77697b016a87cc1255436a8bb79fbc4edc86aed8be3260c29770633. The consulted lower text source matches its AFTER-7109 pin8ca74f89. Actual CHECK2 END records qualified compile-only0 and semantic_RED=false. No product runtime failure is inferred from that check or this source finding.

Read only the affected original-control projection, token capture, observed-control join and actual originating callers. This is not a review of the full upper bridge or Native acceptance. No source/helper execution, Cargo, compiler, target or UI action occurred. Only this review is written.

## D1, direct physical originals carry an opening extent into a whole-control join

`.claude/scratch/F-X387-upper-implementation1-20261129/CORE-CHECKPOINT2/comparison.after.rs:10830`

`.claude/scratch/F-X387-upper-implementation1-20261129/CORE-CHECKPOINT2/comparison.after.rs:10862`

`.claude/scratch/F-X387-upper-implementation1-20261129/CORE-CHECKPOINT2/comparison.after.rs:12511`

The reported mismatch is confirmed. control_original maps token.opening through the actual view. In the producer=None branch, both returned source and opening_sources are then assigned that opening-only range. The later qualification translates observed.source to the same parser owner and requires original.source.end equal its end. For an ordinary nonempty control, these are different physical extents.

The display observation initially starts at the real sdt opening at afterimage13377, then its actual matching End updates source.end at13561. Therefore the compared observed end includes the control content and closing tag. It is not an opening-only observation. An ordinary nonempty selected control cannot satisfy this equality using the current direct original range, even when its path, input owner and all other qualification prerequisites are correct. The attempt returns None before creating the qualified metadata site. This conclusion concerns this reached join, not a claim that every comparison follows this branch or a fabricated Native RED.

## Actual routes and existing evidence for the correction

The direct branch is selected by real source capture. At afterimage17155-17176 the existing PhysicalFallback choice passes producer=None and retains actual_field_source with its field_parser coordinates. Lower `crates/rdocx-oxml/src/text.rs:12889` supplies that real fallback for fields without a selected retained producer source. Separately, the actual control-contained Field path explicitly passes None to field_metadata_origin at afterimage17829 and constructs the metadata projection from its selected physical source. These are existing source/parser routes, not a proposed equal-byte association. The afterimage's fixed MX operand at73159 contains a real nonempty result control, illustrating the physical shape independently of any claim about which producer branch its future run takes.

The full control extent already exists in the same metadata token. FieldMetadataToken declares separate source and opening ranges at afterimage10074-10075. The executing source_without_text_properties traversal initializes both from the actual Start at11416, retains the open token's depth and updates only source.end at the actual matching End at11454. Thus token.source has the full extent while token.opening retains the opening. No additional parser or guessed delimiter is needed.

The smallest supported correction direction is to retain the current opening projection for opening_sources and producer-opening keys, but independently project token.source for the direct physical original's source. Use the existing executing view/raw-segment relation, checked coordinate translation and parser owner/arena bounds. Require the selected full interval's physical correspondence and start/end validity. Unproved or generated relations remain unavailable, rather than receiving Source credit from equality or endpoint guessing. Keep the producer-backed original extent and existing path logic intact. Do not weaken the whole-span equality to opening-only equality, since downstream original-control indexing at afterimage8548 also consumes the original full extent.

An affected source correction needs a direct physical nonempty-control discriminator that first proves this actual producer=None/parser-bound route and then reaches full-span qualification. Check opening-only sources separately from the complete source extent, with the fixed actual input/owner/path. Retain malformed/unproved bounds and producer-backed controls as their existing separate cases. Compile failure or an earlier unsupported setup is not a semantic kill.

No additional defect is established within this focused scope. Registered Q1542 is confirmed as one source-derived product defect, with its correction and runtime qualification still due. Defects: 1. Smells: 0. Nitpicks: 0. END.
