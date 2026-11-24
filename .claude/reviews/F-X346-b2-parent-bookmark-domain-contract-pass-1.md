# F-X346 copied-parent bookmark-domain contract pass 1

REVIEW TASK. Independent bounded assessment of this 36-member parent-domain proposal. The reviewer did not author it. The reviewer authored the separately adopted NAME33 handback and Q669 admission prerequisite, which are treated as adopted inputs and are not independently re-reviewed here.

## Evidence and scope

Read the complete HND/proposal, API, static proof and protection records and the finite exact source excerpts. Authenticated all 36 members against manifest SHA-256 `fb168dc6c42454f470aa28e35ce9cdab2951799af6c73435c96270c0c8b79978`, all four frozen source identities, all 28 numbered excerpts and all 15 direct prerequisite pins. No predecessor manifest was recursively expanded as source authority. The same 36 members were authenticated again after assessment.

This is static contract assessment, not a source implementation, compiler result or executed counterexample. No actual tree, executable, target, Native/archive, held tree, process/controller record or remote was accessed. Only this review report was written.

## Defects

### D1. The wrapper-gap shortcut does not establish monotonicity for a locally repairable internal-start rejection

The proposal says adding outside markers cannot turn local Ambiguous into Owned, including when an outside endpoint was missing locally. It relies on the fldSimple opening/closing syntax making the old external whitespace gaps fail. See `.claude/scratch/F-X346-b2-parent-bookmark-domain-design-20261123/PROPOSAL.md:97` and `:99`. That argument does not cover the selector's internal-start branch.

The actual internal-start helper itself depends on the marker domain: after selecting a unique start at start+1, it requires exactly two ID markers and an eligible end before it can return that start's index. A missing local end therefore makes internal None even when the shell/start prerequisites already passed. See `.claude/scratch/F-X346-b2-changed-api-caller-census-20261123/crates__rdocx-oxml__src__text.rs:17639` and `:17654`. The outer selector applies the whitespace-gap checks only when internal differs from the selected start index. See the same frozen file at `:17766` and `:17786`.

A concrete contract case is a copied child whose field ends at the child's final run. Its real local named start is at start+1 with positive projected/tracked positions, but its local marker domain contains no matching end. The local result is Ambiguous because the ID count is one. A genuine parent end at the accepted child's endpoint can supply the missing second marker: the proposal maps child boundary n to parent i+1, making that end a candidate for the same end+1 target. With the remaining actual predicates satisfied, the widened domain can change the internal-start predicate as well as the ID/end predicates. An internal start does not execute the external whitespace-gap branch. The wrapper syntax alone therefore does not prove that this rejection is irreversible. This is a static case analysis, not a claim that a runtime fixture was run.

Freezing the old local internal=None decision is also not an adequate proof of the widened-domain result. The proposal preserves the original selector distinctions and requires the complete domain's actual Owned predicates at `PROPOSAL.md:95`, while its same-completion witness at `:89` preserves early returns. In this case an early local ID rejection can leave later scope/internal prerequisites unobserved. The wider result may therefore need additional proved intrinsic witnesses, or be unavailable. It cannot be forced to Ambiguous merely from the recorded local classification and wrapper barrier.

Recommendation: distinguish irreparable local failures from repairable domain-dependent ID/end/internal failures in the owned query witness and resolver. Only use the monotonic shortcut when its actual witness proves that the internal exception cannot apply. For missing local ends or insufficient local ID counts, either resolve the pure metadata predicates from genuine same-completion intrinsic witnesses plus the complete parent domain, without another semantic parse, or return None when those witnesses are unavailable. Add an explicit discriminator with a local start, missing local end and actual parent endpoint. Do not re-run a parser, infer an unvisited predicate or silently change the original internal-start selector.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other assessed boundaries

The actual canonical Some, mapped.register success and parent push are appropriately required before committing an accepted edge. Boundary 0/n, interior and empty alternatives are explicit. The full ID census includes sibling child scopes and does not use equality-based suppression. Selected unclassified projections remain unavailable rather than being counted as zero. These bounded requirements are consistent with the finite source evidence.

The same-event marker collector, owned pending queries and survivor transaction preserve the distinction between semantic-domain evidence and row retention. Old complete paragraph errors remain ahead of final metadata decisions, including later old work after local projection. The proposed shared-ledger routing and first Pending/None ordering do not grant new child quota. Historical geometry/layout and ordinary None requirements remain protection obligations, not a runtime claim.

Those useful boundaries do not repair D1's relation-resolution proof. Full B2, unclassified marker birth, instruction-side lineage, borrowing/source preparation, runtime and final gates remain open as stated.

## Disposition

1 defect, 0 smells, 0 nitpicks. Changes required before this parent-domain contract can be adopted for source selection. No source lease, acceptance credit or new finding ID is allocated by this review.

END
