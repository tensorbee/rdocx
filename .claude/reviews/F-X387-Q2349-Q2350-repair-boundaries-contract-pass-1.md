# F-X387 Q2349 and Q2350 repair boundaries, contract pass 1

Independent read-only assessment of the frozen readiness/staged repairs, including direct factual coordination with writer18. No source, canonical plan or progress changed. No Cargo, helper, target or executable was run or inspected. Only this review file was written.

## Evidence and actual state

Read each applicable HANDOVER first. Authenticated the Q2349 readiness, staged five-file before/after packet, its operative EVIDENCE2 erratum, original Q2350 readiness, BOM partner controls3 and the fresh NEW-PROTECTION-BOUNDARY-READINESS2 packet. The staged patch is NOT applied. Current control additions are UNRUN and the original Root42338 failures remain failures.

The new boundary packet's five members authenticate against manifest SHA256 `42c9bf10ef63326ad984116719e991e7551969188754134779b1958e9b058f6b`. Its proposal is3756 bytes SHA256 `522b15eb0b2524a957e774d28bb2c4d1448eb3e0ba4c82cb7e2e0ca2b67afca9`. Its whole text is3033260 bytes SHA256 `815bb382f17f7c3684ae5db5715d0a6d39e9e361cca9f3c66403bd3dd878ab4c`, Native comparison4865251 bytes SHA256 `efdf123576cd7125220a77a7e3844ed612278880b93efcbdd66c9914df4e6fe5`, and core raw_xml32783 bytes SHA256 `cb02f378bd4aa3140a295d8cb65102f99277ba343b1ee07cf307c07fbb3a085e`.

Q2349 staged manifest is `353beac7d0feeb67738dceda53b687b664345dd501b8b72847b80040273d604d`. Its EVIDENCE2 manifest is `87d0e56cf762f00a77bbc3d61bc44a2075ad62ca26810899d8a50bba53396382`. The erratum truthfully withdraws the original accounting claim. No credit is taken for that withdrawn claim.

## Defects

### D1, the staged new transcript has no actual allocation/prefix handback

The Q2349 staged observer-only/no-registry path newly asks the sole core for source ranges at `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/Q2349-CURSOR-TRANSCRIPT-STAGED1-20261204/document.rs.AFTER:3607` through`:3615`. Its new work is not fully billed by the existing consumer.

In the fresh frozen core, CaptureSourceRanges::begin records the opening at `Q2350-NEW-PROTECTION-BOUNDARY-READINESS2-20261204/raw_xml.rs:75`, and its push grows the actual pieces Vec at `:93`, potentially before the first inner-read callback. The core can subsequently discard that allocation at `:249` or return the original reader error at `:328`, without handing a Vec to the caller. The current enter_capture consumer at `Q2350-NEW-PROTECTION-BOUNDARY-READINESS2-20261204/text.rs:4236` bills actual piece visits and the newly created FieldInputContextPiece capacity, not the incoming core Vec's actual capacity. Charging copies.capacity only after a successful return would still omit unsupported/error prefixes and any earlier allocation discarded by the core.

The existing callback cannot supply that missing fact: its exact signature and event/attempt calls carry only event, reader range and output prefix, at frozen `raw_xml.rs:213`, `:237` and`:253`. Event counts cannot establish actual Vec capacity because real push/coalescing differs, and hidden callback sentinels would contradict the exact adopted protocol at `.claude/plans/F-X387-design.md:14331`. This is the already disclosed unresolved accounting defect in the unapplied staged mechanism, not a new runtime failure.

Smallest honest repair boundary: keep the same substantive core and old semantic read/write/error order, but reconcile an explicit optional borrowed numeric work handback at the actual core allocation/growth/discard/error lifetime, with inactive None for old callers. Alternatively supply an equally concrete lifetime-safe producer-side accounting route. It must charge actual capacity growth using the real element type, attempted events and failed prefixes exactly once, independently of whether a transcript or endpoint ultimately returns. Preserve actual original Results and None behavior. Do not add a parser, clone/replay transcript bytes, guess allocation from events or encode extra meanings into the existing callback. Any change to the existing public neutral core signature/protocol needs explicit reconciliation of its actual callers and approved API inventory before application. This review does not select or implement a new signature.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q2349 remaining compatible source boundary

The staged private tuple handback is otherwise a concrete same-reader route. It qualifies actual input and reader_input_origin only when the existing observer is selected, leaves WordFieldInput absent when no registry exists and moves the original numeric transcript without cloning it. The mapped branch keeps its actual WordSourceMap and context_copy route, while old fixedpoint fallback stays independent. See staged `document.rs.AFTER:3604`, `:3628`, `:3633` and`:3679`. The two selected text call sites consume the added handback. The16 other true calls discard it without changing their old pair or error propagation, as the frozen five-file patch shows. It creates no field registry, source owner, Source allowance or inferred coverage. D1 must still be resolved before calling this complete or ready.

## Q2350 compatibility and equality decision

The old global receipt projection is incompatible and must remain withdrawn. Actual Native enrollment converts real physical copy ranges through parser_span and stores logical input_to_part at `Q2350-NEW-PROTECTION-BOUNDARY-READINESS2-20261204/comparison.rs:15769`. The real retained-child join then adds the legacy receipt input base to its relative piece and passes that LOGICAL range to raw_selection at `:6686`. Converting the shared legacy receipt to root-physical positions would apply the displacement inconsistently with that actual join.

The existing old endpoint selects retained_input_projection(false), while the new endpoint selects true, at frozen `text.rs:6686` and`:6696`. Constructor initial-paragraph input descriptors remain logical at `:6920`. completed_constructor already records independently qualified actual root placements through checked displacement at `:3275`. The shared validation checks the exact owner Arc and logical-plus-displacement relationship at `:6757`. Thus there is a real private placement operand, with no source search or guessed BOM constant needed.

The new-only candidate is narrowly feasible at the existing protection_requested branch after old ready/holder/Weak/source/slot/recipe validation and completed recorder work, at frozen `text.rs:6799`. It can iterate the recorder's actual input_descriptors and returned receipt inputs in their existing ordinal association, authenticate every corresponding state.inputs owner/placement, count visits and change only the new returned descriptors. It must preserve input-relative recipes/pieces, controls, source Arcs, constructors and all old recorder/intern behavior. The original endpoint and model remain unchanged. Unknown or incompatible placements decline only the new optional endpoint with real work retained. No new public type/field or source capability is needed for this candidate. Source implementation and current outcomes have not been assessed because none is applied.

**Whole-receipt equality is not silently preserved by this candidate on BOM.** Its new absolute input descriptors would differ from legacy logical descriptors. The operative canonical endpoint section explicitly preserves the old API's meaning at `.claude/plans/F-X387-design.md:12917`, defines the new pieces relative to returned admitted input ranges at `:12950`, and requires the same authenticated membership facts at `:12952`. Those same-facts clauses do not establish numerical identity between logical and physical coordinate systems. I did not find an express universal whole-receipt-equality sentence in that operative endpoint section. The actual existing provider control DOES compare descriptor path/physical/slot values at frozen `text.rs:70023` through`:70028`, on its existing plain inputs. That entire passing assertion stays intact. Its plain-input result must not be generalized to BOM without establishing the coordinate contract.

If a canonical whole-receipt-equality requirement is intended to include BOM, then it conflicts with simultaneously returning unchanged legacy logical descriptors and directly root-indexable new physical descriptors. The candidate cannot satisfy all three promises. It must not be adopted as an unchanged-contract implementation or declared fixed by editing an equality/geometry assertion.

Recommended smallest truthful resolution is an explicit canonical coordinate clarification before source application: retain legacy logical receipt behavior and all old model/receipt assertions, require identical input-relative recipes, controls, paths, slots and membership, and define the NEW protection endpoint's returned descriptors as actual same-read root placements. On plain inputs absolute descriptors agree. On BOM require the actual read.parser_span(new placement) to equal each corresponding legacy logical range, plus equality of unchanged relative recipes and independent root-byte verification of empty anchors AND nonempty scalars. The conversion derives from the retained exact owner/placement, never constant3. Do not weaken the old endpoint or its genuine model/identity/source assertions.

If Root instead retains universal literal whole-receipt equality on BOM, keep BOTH receipts logical and explicitly resolve protection-to-original-root addressing at the genuine consumer/enrollment boundary. That alternative cannot claim the current new public tuple is directly root-indexable and cannot repair the failing original quote assertion merely by adjusting its expected bytes. A selected unambiguous contract is required, not both alternatives at once.

Future Native B remains ungranted. A new-only consumer of root-physical descriptors must use its actual same-read copy/enrollment relation exactly once. It cannot pass those descriptors unchanged into the old logical join. Reusing that old join would require the genuine parser_span conversion while keeping protection's physical view separately associated. No Native acquisition permission follows from this review.

## Controls and actual conclusion

Retain the original Root42338 failed quote assertion and all16 original controls. The added plain/BOM/nonempty partners remain unrun. The removal in BOM-PARTNER-CONTROLS3 was only of a newly added never-run global-geometry premise, not a repair of an old passing assertion or a successful new receipt. Existing source-copy, two-sided zero anchor, virtual-root, slot/foreign/sibling, deferred holder, COW, drop and failed-prefix checks remain mandatory. Actual error/model agreement precedes work assertions. Later unvisited tails remain unvisited.

There is1 unresolved staged accounting defect, with the withdrawn global geometry boundary rejected and the new-only candidate conditionally feasible subject to explicit coordinate-contract reconciliation. Neither production fix is endorsed as applied or complete. No current test pass, clean implementation review, full A/B, provider, API/client/HLD/resource or final acceptance follows. END independent bounded review.
