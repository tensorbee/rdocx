# F-X358 private root coowned constructor contract pass 1

Independent bounded contract review by Codex of the proposal authored by another agent. This is a design assessment, not an implementation microscope or Root adoption. No product or proposal was changed.

## Scope and authenticated evidence

Read first: `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PRIVATE-ROOT-COOWNED-CONSTRUCTOR-PROPOSAL1-20261204/HANDOVER.md`, followed by the whole PROPOSAL.md and its six-member manifest. All six actual members match their recorded sizes and hashes. PROPOSAL is20253 bytes, SHA256 `b5813c0ba29ba985eaa4d833c195449729364915cf619d80d28d00d339413844`. Manifest SHA256 is `119a76f900fd24901b709ba5015ce677c12bc05a2fc7b0463a65d013bc6d4b5e`.

The assessment also reads the relevant original/current/source/Unknown provisions of the sole `.claude/plans/F-X358-design.md`, the frozen FULL2-Q2333 HANDOVER and cited text.CURRENT.rs, and the frozen FULL1 Drawing acquisition seats. No moving worker source, held tree, target or runtime was inspected. Frozen source is evidence of existing seats, not implementation of this proposal.

## Findings

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

### D1, original-owner binding is required in prose but missing from the concrete callable contract

Citation: `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PRIVATE-ROOT-COOWNED-CONSTRUCTOR-PROPOSAL1-20261204/PROPOSAL.md:7`, `:11`, `:35`, `:54` and `:59` to `:60`. The promised wrong-carrier negative and consumed-root Unobserved boundary are at the same file `:31` and `:68`.

The carrier field is public and the opaque carrier is cloneable. Private carrier fields prevent authoring new internals but do not prevent assigning an observed capsule from another root to root_construction. The concrete matching methods receive self, the public current CT_R or CT_P, the independent returned read row, its XML and work. Their first discriminator authenticates only the current filtered metadata sequence against the capsule's own snapshot. Their next discriminator compares that capsule's saved attrs/frame with the returned read. Neither discriminator independently binds the capsule's original frame or original knownness to this actual old owner.

Consider a root with the same filtered metadata bytes as a genuinely observed donor but an Unobserved legacy construction or different original physical knownness. Assigning the donor's public clone leaves the public metadata integrity check unchanged. The specified comparison then takes its expected knownness from the assigned capsule. If that matches the returned read, this mechanism contains no concrete test that rejects the transplant. This is a missing design discriminator, not an observed runtime outcome. A different unused frame entry alone need not be rejected, and a genuine same-owner clone must remain accepted.

The proposal repeatedly requires independent genuine Source/map/fact/context predicates. That requirement does not yet identify an actual operand or predicate that establishes THIS capsule's original-root/frame relation. Existing Field source predicates are still necessary, but a statement that they remain mandatory does not show how they authenticate this additional P/R constructor datum. In particular the proposal deliberately covers ordinary None construction and movement into New Ruby without a RubySourceFact baseline. Its assertion that copying DATA cannot upgrade Unknown therefore needs a concrete same-original-owner criterion for that case. The independent returned read cannot supply the missing old-side witness.

Frozen evidence supports the distinction: FULL2 text.CURRENT.rs:3061 to 3081 constructs semantic aliases for surrogate root records, while the canonical boundary at `.claude/plans/F-X358-design.md:10803` to `10811` and `10903` to `10905` forbids promoting missing original physical context. Exact surrogate bytes are not independently that context. The proposal itself correctly acknowledges this distinction but its named callables do not close it.

Required refinement: specify the actual existing-owner datum, callable operands and checked relation that discriminate a foreign observed capsule or knownness transplant from genuine same-owner movement/clone, without inventing Source permission or using fresh-read data as old expectation. Trace that relation through ordinary None, New Ruby, observed-empty, Unobserved and the late whole-prior installation. Include the advertised same-metadata transplant negative with differing required knownness and the genuine same-owner clone positive. If no such independent relation is available under this representation, retain strict unavailability and reconcile the representation/contract before granting implementation. Public field privacy is not the missing proof.

## Other assessed boundaries

The proposal explicitly exposes its material API change: two public CT_P/CT_R fields plus one opaque public type. It requires literal/client migration, preserved old PartialEq semantics, HLD03/04/10/12/14 and actual SemVer consequences. These are correctly pending rather than claimed source compatibility. The194 literal/1658 constructor/195 mutation candidates and191-file path coverage are clearly lexical evidence. Actual type-disambiguated caller closure and external-client coverage remain required before any expanded source lease.

Initial None retention, actual root handback after successful old decisions, fallible metadata copying, known versus Unknown frames, actual public metadata mutation detection, no new parser/bank, old error order and failed work prefixes are stated explicitly. Clone/layout/persistent metadata/frame costs and ordinary None resource costs are acknowledged. Those declarations still require implementation evidence and do not resolve D1. No additional defect is manufactured from this unimplemented status.

## Disposition

One contract refinement remains before this proposal can support an implementation grant. This pass supplies no Root adoption, source lease, compiler result, runtime result, provider completion or final acceptance. No Rust, process, network, target or cleanup action occurred.

END. Returned to the integrator without remediation.
