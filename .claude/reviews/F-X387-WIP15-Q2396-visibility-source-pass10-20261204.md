# F-X387 WIP15 Q2396 visibility source pass10

Independent affected REVIEW TASK of a different author's applied visibility repair. The reviewer authored earlier unchanged C/R work and does not award a new independent verdict on that work. Only this review file was written. No worker, source, scratch, state, helper, tool, environment, target, binary, compiler or runtime was accessed or changed.

Defects: 0. Smells: 0. Nits: 1.

## Frozen scope

P = .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A17-WIP15-Q2396-CAPTURE-INTERFACE-20261204. Read its HANDOVER.md first. Actual PROJECT-relative dictionary manifest has66 members and every member's byte/hash pin matched. Whole final text is3086260 bytes, SHA-2561f7343f511076228794e3b664572011310a61b0ccc7c3fb998bfe0a12ba89fbd. Before text is3086249 bytes, SHA-25612d17b9fa39e9a81a2108f03daeac0301e71e1b4a043b4ed6e765becb9b8e9cc. Canonical Root snapshot remains1852529 bytes/3119b43b. The captured Root HEAD is historical metadata, with subsequent metadata-only advancement explicitly reported. No worker Base or source baseline reset is inferred.

Independent byte comparison confirms that replacing the single existing `struct FieldInputContextPiece {` declaration with `pub(crate) struct FieldInputContextPiece {` exactly produces the final whole text. Added bytes11. All other16 whole source images and the entire text test-module tail remain exact, so all23 whole controls and assertions remain unchanged. No actual compiler or body result is supplied by this static comparison.

## Source assessment

At P/SOURCE/crates/rdocx-oxml/src/text.rs:3606 the existing nominal type becomes crate-visible. Its input/source/output fields at3607-3609 remain module-private. The existing enter_capture and leave_capture signatures at4286 and4331 already expose the owned Vec in their crate-local return/restore tuple. The change permits sibling modules to transport or discard the existing opaque tuple without granting field construction or access, changing storage/layout, or adding a new API/type/allowance.

The actual revision caller retains that opaque previous tuple, drops the reader closure borrow, restores it through leave_capture and then propagates the original Result or panic at P/SOURCE/crates/rdocx-oxml/src/revision.rs:2565-2617. No caller or restore-body byte changes in this repair. The proposal's complete20-method and fourteen-type interface census provides bounded context for the diagnosed nominal visibility layer. The current byte diff does not change signatures, tuple arity, branch selection, None behavior, counters, metadata loss, source membership or error order.

No source defect or smell was found in this affected increment. This is not a new full C/R, grouped-parent, full A, Native B or provider assessment, and it does not promise that the next real compiler has no later diagnostic layer.

## N1. Current caller-applicability record retains the previous tuple-repair description

Citation: .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A17-WIP15-Q2396-CAPTURE-INTERFACE-20261204/CALLER-APPLICABILITY.json:6.

The current applicability record says `only_two_private_tuple_expression_arities_corrected` is true. That describes the preceding WIP14 repair. The current before/after pair changes only type visibility and corrects no tuple expression. The same current record correctly says no definition/call arity changed at5, only existing type visibility changed at13 and all method signatures/call arities remain unchanged at14. The inherited flag is unqualified, leaving the current machine-readable phase summary internally misleading.

Recommendation: preserve this original sealed packet, then qualify the flag explicitly as historical WIP14 context or remove it in a separately sealed corrected applicability record with an operative corrected manifest. Keep the exact source, progress, all23 controls and all other original members unchanged. This is documentary provenance only, with no runtime or source failure asserted.

## Boundary

Review pass ended. Root must dispose of the metadata nit separately. Fresh method/source authentication, compiler/catalogue/body execution and actual postauthentication remain pending. Earlier BUILD46615 privacy errors are preserved historical compiler feedback, not a semantic RED or a new successful executable epoch.
