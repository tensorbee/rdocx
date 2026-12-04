# F-X387 paired invariant contract pass 1

## Result

2 defects, 0 smells and 0 nitpicks. Q2273 is missing Complex/Complex consumer coverage. Q2274 is a payload/context equivalence rule that would protect editable scalar shape. Both require a bounded contract revision before implementation. No remediation occurred in this pass.

This is a contract review for existing Q2227/Q2230/Q2231 repair. It is not an applied microscope, runtime result, new source grant or acceptance of the two original failed gates.

## Frozen inputs

Read first `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-INVARIANT-HANDOVER.md`, 1124 bytes, SHA-256 `fb7b4e16a995f8224b7f086aa0c9b41c2655f118ed440c2afea84316b0b1bd39`. All3 actual dictionary-manifest members were authenticated. Manifest SHA-256 is `e458354d30c4938da682f23c269eac608786f66ff80bd22aa35618903fb623d4`.

The proposal is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-INVARIANT-PROPOSAL.md`, 13122 bytes, SHA-256 `b79d7279b1a5445b782c92a07f81c17ba6a0e4a6f0ef99fd940331cd67c49ed5`. P citations below expand to that exact path.

C citations expand to `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/APPLIED/comparison.FINAL.rs`, 4673925 bytes, SHA-256 `ef2436fe7bc7e37e92d2ca7e0c1ac4b38645ac73977f089afab64665eba6bb54`.

L citations expand to `.claude/scratch/F-X387-Source117B-terminal-transport-proposal-20261203/lower-text.FROZEN.rs`, 2825901 bytes, SHA-256 `064e03fcbd2d32dee65de7c8f98015abad21d40a10f6cd68c7a0d09e7ad72ae7`. This is the existing legal frozen lower snapshot. Its hash was independently matched to the original Source118 Native35 source inventory before targeted reads. No moving lower source or stopped task was read.

## Q-S961-INT-2273: the existing witness slice cannot supply all four form pairings

Primary contract citation: `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-INVARIANT-PROPOSAL.md:35`. The consumer receives the existing witness slice and P:37 iterates each actual witness, while P:9 and P:53 explicitly require Complex/Complex as well as the three pairings involving Simple.

The actual selected whole-field producer does not record Complex/Complex in that slice. `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/APPLIED/comparison.FINAL.rs:46496` guards the entire original occurrence acquisition and FieldConversionWitness append with `!original_complex_form || !edited_complex_form`. The append is at C:46525. Both Complex values make that guard false.

This is a real production branch, not an absent hypothetical parser mode. For an ordinary instruction change, the same-instruction branch is skipped. After the separate paired-host early return, C:46443 keeps an actual complex input as its current publication source. Both complete-field payload producers execute, and the two real revision IDs are allocated at C:46477 and C:46478. Actual del/ins wrappers are produced at C:46482 and C:46489. The Complex/Complex operation then skips the witness and returns its output. The new protection record could be perfectly acquired on each input and still never be consumed by P:35-39 for this case.

Existing complex source geometry and real parser ownership are also exercised by the independently authored complex reference in C:81748 onwards and the explicit complex assertion at C:81930. This review does not claim a newly run public Complex/Complex negative. The missing consumer follows directly from the producer's current boolean guard and the proposed iteration domain.

Recommendation: specify a concrete successful comparison handback that registers every actual selected paired protection obligation, including ordinary Complex/Complex instruction changes, with its exact two original occurrences and real publication association. Keep this protection-consumer domain distinct from the old encoding-exception witness domain. Do not fabricate simple-to-complex facts, fake IDs or an encoding witness merely to make the loop run. Do not send new Complex/Complex entries through the old narrow conversion inventory or expand the old resolver/parent-journal exceptions without proving that independent scope. Preserve their old own-role validation and error order. The complete all-form pairing and late consumer path must be explicit in the revised contract and tested through actual selected production calls.

The existing paired-host early return at C:46417-46441 deliberately says it has no ordinary conversion witness. Preserve its actual source/owner policy while specifying the selected pairing scope, rather than assuming that changing the ordinary witness guard alone covers every caller.

## Q-S961-INT-2274: scalar-kind and modeled attributes recreate editable payload shape

Primary contract citation: `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-INVARIANT-PROPOSAL.md:23`, combined with P:29 and P:39. The proposed context is ordered scalar kind plus every non-namespace attribute. It only collapses adjacent records when kind, domain and attribute map are equal. P:23 excludes glyph payload and rPr, but does not exclude the already modeled scalar kind and scalar-owned attributes that encode editable cached text.

Those are concrete editable payload in the existing legal writer:

- `.claude/scratch/F-X387-Source117B-terminal-transport-proposal-20261203/lower-text.FROZEN.rs:11906` accepts the cached result as a Field value. The actual FieldResultPart enum at L:36042 contains Text, Tab and typed Break. Its iterator at L:36088 maps tab, line, page and column characters to those model variants.
- The substantive writer at L:36110 emits those parts as w:t, w:tab or w:br, and emits w:type for page and column at L:36154. A legitimate editable cached value change can therefore add or remove a scalar kind, or change a modeled w:type, without changing any independent readonly source attribute.
- The genuine existing source-preserving control at L:50778 invokes that same writer with an attributed source text opening. Its literal expected output preserves an empty text shell carrying producer metadata while separately emitting generated tab/text/break payload. It demonstrates why readonly source residue and modeled payload shape cannot be one equality key.
- The Native qualifier already consumes those actual special scalar events as editable displayed values at C:23095 through C:23179. The whole-field publication path at C:47240 accepts the real run payload, and C:47416 onwards preserves its actual children. No pure-complex parsing requirement or newly modeled type is needed to encounter these values.

Thus text-to-tab/break changes, inserting or deleting a tab/break in otherwise editable cached text, and changing a modeled break kind can fail the proposed context equality even when all independent protected context is unchanged. The rule would become a new payload-shape admission guard. The existing positive instruction/text/property matrix at C:81741 onwards establishes that a selected instruction exception may independently change the cached result. This finding does not claim an unrun end-to-end public tab/break case passed a body in this review. It identifies a concrete old constructor and emitted model operation that the proposed equality cannot represent without contradiction.

Empty and absent scalar handling belongs to this same defect. P:29 retains every empty scalar event, but does not distinguish a neutral attribute-free editable empty-text carrier from an attributed empty shell that must retain readonly context. Native C:24603 explicitly supports a completed run-free result with the getter's empty row, while L:36075 and L:36110 also support an explicit empty text part. Merely preserving or comparing an ordered empty kind record is not a complete equivalence rule for legitimate cached-value deletion or neutral empty-carrier normalization. Conversely, dropping every empty row would lose the real attributed source shell demonstrated by L:50778. No blanket empty-event waiver is appropriate.

Recommendation: define a selective readonly projection at the actual admitted scalar/owner association. Mask already editable scalar kinds and scalar-owned modeled attributes using their existing typed ownership and producer rules, while preserving independent qualified source attributes, explicit protected attribute presence/absence, actual domains and incompatible readonly boundaries. Retain the Q2231 space invariant without changing global text_signature or using a literal-only XML-space special case. Define neutral empty/absent equivalence separately from an attributed empty shell. Add genuine positive text/tab/break insertion/deletion and break-kind changes, neutral empty/run-free cases, and retained attributed-shell counterparts. Pair them with negative readonly attribute changes. Do not compare entire result bytes or drop arbitrary unknown source attributes to make those positives pass.

## Other bounded assessment

Using the already reached qualify_display reader is a concrete way to avoid a new general complex parser. The current reader has actual Field stack, phase, original event positions and nested source domains. Its own fldData read-to-end seat at C:24224 already retains an exact owned raw interval, and the marker attribute walk at C:23590 can distinguish the actual outer begin. The proposal correctly keeps acquisition independent of the empty-boundary eligibility shortcut and requires pending for incomplete source. It does not authorize converting missing facts into a successful empty record or imposing the narrow pure-carrier inventory on every legacy shape.

The proposed late placement uses the two already normalized input packages after their existing role validation, avoiding reordered normalization or a third package. Its immutable original protection record is kept outside global GuardField equality and expected-policy display rewriting. The stated occurrence/role/story/ancestor/part/projection binding, exact cardinality, old own-role priority, checked cumulative work, fallible storage, clone/layout disclosure and all-exit pending behavior are appropriate requirements. The two findings above concern the concrete selected pair domain and the comparison projection, not an inferred need for a new API or source capability.

All291 comparison and41 facade controls remain required unchanged. The two original failures and all unvisited tails remain obligations. Required new controls must show actual selected acquisition and pairing, not helper-only fabricated records or forced activation. Source/context, normalizer, F358 reconciliation, provider/client, resource and sprint final duties remain pending.

## Counts and execution boundary

- Defects: 2, Q-S961-INT-2273 and Q-S961-INT-2274.
- Smells: 0.
- Nitpicks: 0.

No source, candidate, progress, canonical, Cargo, runtime, formatter, target, process, controller, held-tree or stopped-task action was performed. Only this review report was written. END.
