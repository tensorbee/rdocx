# F-X346 Q734 and Q735 acceptance payload composition pass 2

**Scope**: Independent affected follow-up on the exact repeated acceptance payload declaration before Q734 adoption. Prior ended reports remain unchanged.
**Verdict**: 0 defects, 0 smells, 1 nitpick.

## Defects

None. Q734 explicitly owns the acceptance payload layout, while Q735 owns the joint finisher. That division gives a coherent intended source contract and does not require two acceptance objects, a new stage, changed arity or extra custody.

## Smells

None.

## Nitpicks

### N1. Reconcile Q735's stale tuple-payload names with Q734's exact enum

Q735 explicitly spells StandaloneRead(LegacyStandaloneSimpleAcceptance) and OperationRegistered(LegacyOperationSimpleAcceptance), naming two tuple payload types. Q734 instead selects struct variants StandaloneRead { read_input, accepted_run } and OperationRegistered { accepted_run }, without those wrapper types. See .claude/scratch/F-X346-q735-joint-captured-finisher-design-20261123/PROPOSAL.md:25 and .claude/scratch/F-X346-q734-standalone-read-ingress-design-20261123/PROPOSAL.md:98.

The intended ownership is clear: Q734 says Q735 does not select that payload layout, and its coordination record assigns acceptance payload/consume ownership to Q734. See .claude/scratch/F-X346-q734-standalone-read-ingress-design-20261123/PROPOSAL.md:112 and INTERFACE-COORDINATION.json:7. Q735's generic callable record agrees on one acceptance Option and genuine distinct receipts. Thus this is a stale repeated exact spelling, rather than evidence of an additional semantic or ownership defect. It nevertheless leaves contradictory Rust-shaped declarations for a source author reading both selected contracts.

Recommendation: before dependent source authorization, bind a narrow documentary correction to the adopted Q735 packet replacing its tuple-wrapper spelling with the exact Q734 struct-variant declaration, or explicitly defer all variant/payload spelling to Q734. Preserve both sealed packets and prior ended reviews. No wrapper types, source fix, new operation or semantic change is needed. The correction should be independently checked as affected evidence before being used as the exact repeated source contract.

## Read account and limits

Compared the exact Q735 PROPOSAL25 and Q734 PROPOSAL98-112 declarations, Q734 interface coordination and its callable/branch matrix. Reused the previously authenticated sealed packets only at those documentary extents. The prior reviews checked the single-finisher ownership and ingress provenance but did not flag this repeated payload spelling. This follow-up records that newly examined mismatch without rewriting them.

Q735 is now adopted according to Root's supplied state, while Q734 is not yet adopted and no dependent source authority has issued. This report does not change either status or approve an implementation. No product source, actual tree/path, unsealed afterimage, artifact, executable, target, Native, imported callee, compiler/parser/formatter/runtime or network was accessed. Only this new report is written. No repairs/shared/ID/source actions occurred. Review END.
