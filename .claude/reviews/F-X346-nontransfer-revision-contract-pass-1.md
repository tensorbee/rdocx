# F346 non-transfer revision contract, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed only the invariant proposal at .claude/plans/F-X346-design.md:780 and its matching progress appendix, including the finite after-PAGE adoption and Q598 scope distinction. I authored the adjacent after-PAGE source and reviewed earlier contracts. I authored neither this Ruby/Root invariant proposal nor its new mutation analysis. This pass does not independently recertify my base implementation or its40-pass runtime.

T below is .claude/scratch/F-X346-parser-positions-feasibility-20261122/after-page-source/text.fixed.rs. Its direct hash matches d09a9374b9bb280cecbed7eab3a1f504a6ed65630c07cb046d52aaee9c0bfd43. Existing source custody remains unchanged. No moving or live source was inspected.

## Actual mutation and exit census

T:16223 exposes the separate mutable revision vector in ComplexFieldProjection. The mismatched-length return at16276 precedes the proposed initialization and final publisher. Field scanning/completion/grouping has no mutable consumer of that vector before the group loop. The group loop passes it through owner_projection to an immutable prepare_complete_complex_result query at17082. That query's signature at14319 takes a shared projection and establishes geometry, not an owner move.

The inline-only declines at17022/17042 and17101 and the actual typed-boundary decline at17147 do not drain or replace revisions. Their old Results and continued fallback behavior remain. field_span_runs at18266 accepts Fields and their source/publication operands, with no revision-vector operand. Its registration and replacement at17211 onward therefore do not themselves move owners out of that vector.

The sole actual transfer call in this projector is T:17111 under owns_current_result at17103. transfer_complete_complex_result at14426 can return None or Err before completing its publisher. Its actual publisher call at14489 reaches the drain at14716, moves result revisions to the Field-owned paragraph at14722 and replaces the outside vector at14731. The related inline ownership code at14933 also takes and rehomes actual revision owners. Conservatively setting the proposed local bool false BEFORE entering this transfer path covers partial work and every helper outcome, without needing optional map or observer flags.

The non-transfer boundary remapper at18507 mutates only at for revisions in its18562 loop. It preserves vector count/order, before and the CT_Revision owner. No additional projector revision mutation was found. Thus a no-transfer invocation retains the exact slot relation required by the existing batch count check, even across reverse-processed groups and semantic index shifts. Those shifts are not XML-coordinate transforms.

## Proposed guard and error custody

Initializing true only at the existing post-early-return grouped-loop frontier, clearing before actual transfer and never restoring it is coherent with that mutation census. Final retained_revisions remains after all old projector Results at17342. No early Ok, decline, qualification query or partial transfer adds a new finalizer. Existing zero-group publication is included naturally.

The independent local bool is necessary: the top-level observed reader supplies only legacy_forms with other output fields defaulted at22606, and owner_projection sets legacy_revision_domain None at17061. The proposal correctly preserves the optional inner domain flag for its actual consumer while not depending on its presence for root retention.

revision_batch/revision_slot at15518/15573 and retained_revisions at15601 retain actual accepted-slot alignment and first Pending. Unsupported batches remain None. The factory selects Pending only after actual paragraph construction at22623. Production retained_revision_slots initialization at23732 is conditional on nested maps, and its existing transfer filtering remains separate and unchanged. No Source authority or guessed observation remapping follows from that map.

## Controls and limits

The proposed multiple-group/non-PAGE before-between-after control requires actual parsed Fields, caches, retained owner order and genuine FORMTEXT children before physical row assertions. The declined-group source shapes at34262 and34405 already establish actual final no-Field and retained marker premises. Adding a separate retained insertion is explicitly an unexecuted premise, not credited as a reached positive.

The transfer negative must prove the real Field stored_ordered_result owner and distinguish it from the outside revision before expecting conservative withholding. Merely containing insertion XML or passing qualification is expressly insufficient. Failure to reach that owner is a fixture STOP. Mixed transferred/retained partitioning and transferred-row transport remain open.

All395 current tests,40 selected controls and after-PAGE geometry remain protected, with any actual conflict requiring a stop rather than weakening. New positives, allocator/Pending production, source/lint/borrow and runtime outcomes remain unproved. Broader successful publication has real row reserve/movement and storage costs, without funding or performance credit.

Only this report was written. No source/shared edit, Cargo, binary, target, helper/controller/process, held-tree or remote work occurred. The review ends with zero findings in all categories and grants no source lease or full B2/provider/formal/final approval.
