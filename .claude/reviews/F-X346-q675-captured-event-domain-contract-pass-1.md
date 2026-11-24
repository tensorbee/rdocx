# F346 captured-event domain contract pass 1

Independent bounded design assessment of the q655-authored normal packet. This pass did not author or change the proposal, product source, tests or shared delivery records.

Result: 0 defects, 0 smells, 1 nitpick. The evidence wording finding below needs correction. This is not whole-story approval, source authorization or implementation verification.

## Authority and inspection

The normal packet is `.claude/scratch/F-X346-q675-captured-event-domain-design-20261123`. Its MANIFEST.json SHA-256 is `2400700dd6c77098417a032456bdbcb7b63e9eff18eea86eb238ebb0826d4825`. All 10 members and all 51 finite direct PINS.json entries matched their exact byte counts and hashes before and after assessment.

Read the complete normal handoff, proposal, predicate mapping, caller and cost contract, test matrix, protection, read account, source authority and static proof. Primary inspection used only the supplied marker-shell, raw-position flag, getter, empty-child/scope and explicitly pinned Source189 excerpts. Direct adopted documentary contracts informed the boundary assessment. No original source path, imported callee, predecessor pin expansion, actual worktree, target, executable, compiler, product parser, runtime or network was accessed in this pass. No prospective test was executed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

### N1. Distinguish eager helper evaluation from the selected empty cache result

Citation: `.claude/scratch/F-X346-q675-captured-event-domain-design-20261123/PROPOSAL.md:19` says the getter returns no cached fields "without consulting parsed_cached_child_runs". The supplied getter actually evaluates `.or(self.parsed_cached_child_runs())` at `.claude/scratch/F-X346-q675-child-free-getter-inputs-20261123/T7714-7756.txt:18`, original T7731. That argument is evaluated eagerly even when the previous option is `Some(empty)`.

The conditional child-free conclusion still follows. The same paragraph requires the real constructor state with `parsed_cached_runs=None`, and the actual helper starts from that option at `.claude/scratch/F-X346-q675-child-free-getter-inputs-20261123/T7693-7710.txt:11`, original T7703. Its run-filter traversal is therefore unvisited. The earlier `Some(empty)` remains the selected result. This does not show a missing child, an observer getter invocation or a new resource request.

Recommendation: state that the hypothetical old getter evaluates the helper, whose actual constructor `None` avoids its traversal, while the preceding actual `Some(empty)` wins selection. Preserve the existing conditional constructor requirements and the statement that the new observer calls no getter. This is an evidence wording correction only.

## Bounded assessment

The paired-Start-only shell argument is appropriately conditional. It uses the actual action/leaf/raw insertion and root-attribute masking rules, then the supplied event extraction. It does not manufacture a CT_R, selected completion, raw slot or canonical target. Empty fldChar remains outside this reduced proof rather than being declared invalid. The actual simple parser searches throughout its input, and the proposal requires a complete absence of fldSimple events rather than relying on root-name inequality.

The flat child-free reduction requires actual empty arguments, switches and nested order, actual cache constructor inputs, and an actually reached flat branch. The literal single-entry `[w]` scope supplies no encoded carried binding. It does not synthesize an implicit canonical namespace binding. Actual Word qualification and accepted semantic metadata remain independent prerequisites.

BeforeRun and AfterRun are explicitly proposed event-domain positions. Their external/internal distinction and augmented captured-only union are disclosed semantic changes, not parity with an unexecuted canonical selector. Canonical Q675 remains separate. Event identity, same-read birth, actual constructor/register/push and the whole-batch survivor remain necessary before any query can contribute. Equality, IDs and interval checks remain guards.

The proposed three-input callables have substantive intended work and cohesive owned handbacks. They are prospective names, not assertions that baseline functions or a compiler proof exist. The paid local event and resolution policy preserves the one Q669 balance and first Pending owner. Parent transport is explicitly outside that local funding claim. Old semantic errors remain first, metadata Pending follows old success, and refusal remains unavailable. Ordinary None is specified to perform none of the new observation work.

## Remaining gates

The actual new union membership, acceptance and transport producer is open. Real leading-fldData admission to the required flat-empty constructor is unverified. Internal projected/tracked cases, nonempty children, encoded bookmark metadata, other scopes, rebinding, Empty boundary markers and incomplete sources retain their denominator. Source/caller/borrow/export/inverse proofs, meaningful admitted fixtures, measured funding, runtime, provider, full B2 and final gates remain open. The packet states these limits explicitly at `.claude/scratch/F-X346-q675-captured-event-domain-design-20261123/PROPOSAL.md:73` and `.claude/scratch/F-X346-q675-captured-event-domain-design-20261123/PROPOSAL.md:81`. They are not implementation evidence and were not treated as completed work.

END. Only this review report was written.
