# F-X353 Q694 prepared-producer contract pass 1

**Scope**: Independent bounded assessment of the sealed NORMAL producer, same-row measure and pre-copy transaction contracts. Source feasibility and authority remain withheld.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1. Supply the actual Source-operation identity to consuming completion

The proposed PreparedComposedSource::complete receives only &mut WordOperationWork yet owns actual ScopedWordSource construction. The pre-copy packet is described as owning assembly descriptors, constructors/admission, reservation outcome and frame borrow, without an explicit source-operation identity field or borrowed-owner handback. See .claude/scratch/F-X353-q694-prepared-producer-design-20261123/CALLABLES.md:15 and :19.

The supplied real materializer constructs ScopedWordSource.operation by cloning self.identity from ScopedWordOperation, after filling the Vec and constructing the publication field. SourceAssembly holds chunks/coverage/maps/events/length, not that enclosing operation identity. A ProducerCallFrame's registry Weak/serial is a different identity and cannot supply it. See .claude/scratch/F-X353-q739-materialize-inputs-20261123/MATERIALIZE-SOURCE.txt:20, .claude/scratch/F-X353-q694-reader-source-inputs-20261123/D-SourceAssembly.txt:1 and .claude/scratch/F-X353-scalar-lock-transaction-contract-20261121/CONTRACT.md:18.

The new declaration therefore lacks the exact handoff needed for an actual returned Source, independently of the disclosed G4 capacity/generation proof. An implementation must not synthesize a new identity, substitute frame/registry identity, recover it from equal chunks or add an undeclared ambient owner. Carrying the existing identity in the packet could work, but its exact ownership/timing has not been selected. This matters especially for OldAlreadyReserved, whose original Source-field construction order and standalone-Pending no-materialization boundary remain required. See .claude/scratch/F-X353-q694-prepared-producer-design-20261123/TRANSACTION.md:17.

Recommendation: explicitly select the completion owner/identity channel and full private signature or packet field. For example, consuming completion can receive the actual ScopedWordOperation owner instead of only its work field, use that owner's work for reservation and its identity at the original Source construction frontier. Alternatively specify an actual existing identity handback, its lifetime/clone/drop timing for both reservation outcomes and why it preserves old-only ordering and the Pending boundary. Preserve one real destination and frame, no new token/identity, no second copy/check replay or public operand. Close this contract before dependent source authority.

## Smells

None.

## Nitpicks

None.

## Other contract observations

Q739's completed measurement lives in the same genuine derived image row and is bound to its actual owner, operation, collector, frame and entire window. Final measure carries actual form/raw length/current/completed summary, with no old-current substitution or provisional-cell credit. Exact by-value move preserves readiness only under live immutable ownership. Clone/slice/append/clipping clears transient readiness rather than issuing another eligible row. New transport failure remains Pending, not healthy absence. Clearing before public Source escape prevents old-frame replay.

Q744/Q745 explicitly separate assembly/preparation from consuming materialization. Actual callers select their standalone versus joined continuation without a mode flag or ambient-frame inference. OldAlreadyReserved commits the real old-only spend once with G/C zero. Standalone Pending drops before its semantic Vec/publication allocation, while joined Pending can create the actual old temporary for the full owner's later errors. QualifiedPrepared remains uncommitted and owns the one reserved destination and staged new transaction. No repeated admission/reservation or second materialization is selected.

The complete-image and G4 equations preserve old demand, original facts and entitlement distinctions. Unknown/base work remains first and per-key credit stays owner-specific. Only actual fresh completed qualifying destinations earn once. Preparation, readiness clone, request replay, drop and zero insertion earn zero. Full private/protected caller inventory remains required rather than guessed from the frozen ordinary caller alone.

The new narrowing of G4 CONTRACT37 is explicit: every newly fallible metadata/capacity action must finish before caller choice. Completion can revalidate real live owners/balances through its selected old classified Result, but cannot newly produce metadata Pending after copy choice. A mutable outer operation alone proves no Arc-backed isolation. Capacity/generation/locking stability, changed totals and actual source feasibility remain mandatory UNPROVED gates. Any post-choice need for new staging is a STOP, not permission to suppress failure, relabel it old or drop positives. These honest open gates are not independently counted as findings.

Old assembly/sticky/admission/coverage/representability/reservation ordering and partial old spend remain binding. Actual parser Result placement, typed normalized-refusal classification, metadata Size dominance and full joined old-result precedence still need exact source/caller proof. Native propagation, mandatory Simple/isolated Complex measurement and real complete-image producer implementation remain open.

## Authentication and read account

Authenticated manifest SHA-256 `02f4e6db8664705820bf14006a036854944e9a143b345545e583aa305e34d12d`, all11 members and all13 direct finite pins before and after assessment. Read all normal handover/proposal/callable/transaction/custody/amendment/work/proof/read/governing records. Read only expressly supplied frozen Source141 assembly/caller/materialization extents. Compared the relevant direct documentary G3/G4, complete-image, explicit-frame and scalar-lock ownership/error clauses. No predecessor graph was expanded.

An initial handoff lookup expected HND.md, but this packet correctly uses HANDOVER.md. It was then read fully. Initial combined displays truncated, and bounded follow-ups supplied actual materialization and exact governing declarations. No truncated middle is credited as semantic evidence. Source141 is historical frozen authority, not current canonical behavior. No moving Complex sibling, full image, actual tree/path, target, artifact, executable, Native/archive, held tree, controller/helper/process, network, compiler, parser, formatter or runtime was accessed.

Only this report is written. No remediation, source/shared/status/ID/baseline action occurred. Root owns finding registration, adoption and future authority. Review END.
