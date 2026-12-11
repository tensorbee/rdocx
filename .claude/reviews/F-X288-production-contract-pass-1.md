# F-X288 production contract, pass 1

Reviewed: the complete102-line source-only candidate2, its canonical-relative plan patch, all8 packet members, all13 source/fact pins, the complete current approved F288 plan, relevant HLD intent and cited current source consumers. The author is independent of this reviewer. No production implementation exists for these proposed rules and none was audited as implemented.

Verdict: 1 contract defect, 0 smells, 0 nitpicks. Correct D1 before adopting this finite production amendment. No code, plan, runtime, source generation, SDK or native action changed or ran in this pass.

## Defects

### D1. Resolved anchor_lock cannot distinguish the promised unknown-token fallback

`/private/tmp/rdocx-s961-f288-production-amendment-candidate-2/PROPOSAL.md:19` places the classifier over actual resolved CT_FramePr and shaped facts. At `:21`, D allows anchor_lock absent or false and promises unknown tokens retain old policy. Those two requirements are not implementable from the proposed facts for an imported unknown anchorLock value.

`crates/rdocx-oxml/src/paragraph_properties.rs:217` parses actual Word anchorLock through ST_OnOff::from_str_or_default and stores only the boolean. `crates/rdocx-oxml/src/shared.rs:57` maps false/0/off to Off and every other unrecognized nonempty token to Off at `:62`. The stored CT_FramePr field is only Option<bool> at `crates/rdocx-oxml/src/paragraph_properties.rs:178`, and that recognized attribute is not retained in extra_attributes by the branch at `:217`.

Thus an otherwise qualifying frame with anchorLock="future" and the same frame with anchorLock="false" supply indistinguishable Some(false) to this classifier. A complete CT_FramePr destructure does not recover the original token. The proposed additional scalar carries exact line height, not this lost distinction, at `/private/tmp/rdocx-s961-f288-production-amendment-candidate-2/PROPOSAL.md:36`. The new baseline/clamp/wrap branch can therefore activate for an unknown-token source despite the stated fallback. This is a source-derived contract counterexample, not an executed parser/render or observed product regression.

Close the admission rule with facts the real consumer can prove. For example, conservatively excluding every present anchor_lock would retain all seven original sources, whose recorded frame attributes omit it, without adding a parser/source read. Alternatively an explicitly reviewed factual carrier or an explicitly stated typed-value policy would need to replace the raw-token fallback promise. Do not silently broaden the parser or claim that the current boolean proves the original lexical value. Include the actual unknown-token versus explicit-false discriminator under the chosen policy and retain ordinary old fallback/source behavior. No repair is made in this review.

## Smells

Zero.

## Nitpicks

Zero.

## Assessed without additional findings

- Correctness/contract: whole-group D, style-resolved per-paragraph Exact(H), fixed-height content fit, explicit unknown/future item fallback, authored0.8H contribution and unchanged raw shape metrics are concretely specified. The scalar can be captured before properties.frame moves at `crates/rdocx-layout/src/engine.rs:15454`. Grouping remains actual CT_FramePr equality at `:15534`. Mixed/nonexact/overflow content declines the entire group. Aside from D1, no additional missing callable fact was found.
- Geometry/lifecycle: the proposed R2 min is openly identified as a new finite containment policy at candidate `:40`, with actual footer/text/positive-overflow and physical-page restrictions at `:42`. It is not represented as an established Word-origin law. The common Rect is computed in locate_furniture, retained in placements and used for paint/body/selected own-story wrap at candidate `:53` through `:57`. Actual existing prepare_furniture has the required footer Boolean at paginator.rs611 and all three locate calls at `:623`, `:644` and `:691`. Its exact stable/repeated/32-state checks are at `:695` through `:704`. The candidate does not waive them or allow frame content to become ordinary story flow height.
- Paint authority/structure: OrdinaryFrameExact and RotatedExact separate actual authorities, replacing the private tuple in `crates/rdocx-layout/src/block.rs:1645`. The existing rotated arithmetic and real metric reader at `crates/rdocx-layout/src/paginator.rs:5667` remain explicitly unchanged. A private concrete enum and derived scalar in existing files have actual consumers and introduce no public API, trait, module or cache family. No additional structural defect was found.
- Panic/numeric boundaries: the candidate requires finite positive authored heights, finite metrics/page geometry and complete group/item checks before the new path. Existing trusted group counts/slices are unchanged in contract. No new untrusted-index or unsupported arithmetic permission is proposed. Actual implementation safety remains to be reviewed when code exists.
- OOXML/source: no parser/serializer/attribute rewrite is selected. Namespace-declaration extra attributes are deliberately preserved rather than used as authority. No source credit or skipped required reader is introduced. Original authored offsets, sizes and field/owner facts remain. Unknown lexical anchorLock is the concrete observability exception recorded in D1.
- Cache/accounting: the existing actual context/font/notes gate, not the header/footer key alone, remains required. Same-owner style/frame/text/variant edits, cold/reused/reopen and held-result obligations are named at candidate `:72`. HeaderFooterBlockSemantics retained_bytes includes inline size at `crates/rdocx-layout/src/paginator.rs:329`, so the new scalar's accounting has a concrete existing owner. No RSS or composed-memory success is inferred.
- Tests/evidence: successful old-source layout then meaningful position/band assertions are required, separately from new enum/classifier assertions. All original seven need real positive D activation and unchanged absolute0.5pt acceptance at candidate `:80` and `:86`. Width, line-height/declared-height, full-band reflow, fallback, repeated-state and rotated numeric controls are named. No new native Cartesian campaign or favorable retry is authorized. Actual semantic RED/GREEN and final acceptance remain unperformed for this proposed repair.

## Evidence authentication and limits

Authenticated the supplied manifest and every listed member, plus all13 declared source/fact hashes. Independently authenticated all7 original input ZIP hashes, ordered member inventories, selected-part hashes and retained native PDF hashes from ORIGINAL_SEVEN_SOURCE_BINDINGS.json. The canonical patch changes only HLD impact and appends the proposed amendment, leaving original A1-A6 and seven-case requirements unchanged. Its exact HLD worklist is03/08/12. No public binding/CLI/API or feature change is proposed.

- `MANIFEST.json`: `b92fccf3fdd8a894da318858785f01b6f429f1d9b7a7c6d6fe5477b4c1d3cb85`
- `PROPOSAL.md`: `67455562c6ae1f08fd9f49b604e527d0d1a9baf79d4e25e7b943d0fa3c7084ec`
- `PROPOSED_PLAN.patch`: `9a6b1aa6926ca745d2deb76bc629c8f8ca264ca1b0f9a5d16e52979ecebafc28`
- `SOURCE_AND_FACT_PINS.json`: `2166838261577f36d5b3587a47b3a798b581ec550a94d739ad7dd5cd00fbd312`
- `ORIGINAL_SEVEN_SOURCE_BINDINGS.json`: `ef2796e2ee97d37a98231531cb7d85f4cd52c9e0d3b2292c4366289e0d8455c3`

These names are under `/private/tmp/rdocx-s961-f288-production-amendment-candidate-2`. The canonical plan SHA is `2c50c6e159f48fced6cf8c0467f30c0b23d0f67e2a8e14d471fb238d252ef930`. Current canonical rendering sources match the worker pins consumed by this candidate.

Actual line360 facts retain+4.8pt header/footer baseline changes. Actual H600 facts retain header0 and footer-10.08, not exact-10, plus changed clips and unchanged body/flow/physical Regular face/em11.04. The H600 report at `/private/tmp/rdocx-s961-f288-h600-native-inspection-1/REPORT.md` explicitly leaves frame origin, relative alignment and containment law unproved. Those known uncertainties are not hidden or new product findings. The candidate makes a falsifiable intended policy needing Root adoption and final original metrics, not proof that existing observations uniquely determine it. Clip operands and text bboxes do not establish true frame origins.

## Remaining obligations

Retain all seven original failures and0.5pt bounds, rejected/corrected fact attempts, clipped-record disclosures and the H600-0.08 residual. The proposal is not adopted in this pass. After contract correction/adoption, actual implementation, scoped artifact-bound functional proof and independent microscope remain required. Final original-source native/public lifecycle, SDK/schema where applicable, installed/typing, deterministic hash/pixels, resource/memory/performance composition and sprint acceptance remain pending. Passing this contract review would not itself complete F288 or retire its carry.

Additional source identity for D1:

- `crates/rdocx-oxml/src/paragraph_properties.rs`: `3de57a04c4d60471485ad960598528af020ff9dd46e9170548cffe69f86f2f08`
- `crates/rdocx-oxml/src/shared.rs`: `8a484433a0135f2bb62c84c34582c26b3e3cd3cd4f309b6f56e2059b7be0b903`
