# F-X352 ordinary shared part selectors contract pass 1

Independent contract assessment of Ruby's packet. I authored adjacent dirty-footnote/indirect-consumer facts and earlier numeric/storage work, not this shared-selector proposal. Those adjacent artifacts and the complete forest are not independently certified here.

Read HND first, the complete CONTRACT/PINS/MANIFEST and directly cited ordinary definitions. Authenticated all three members and nine direct pins. CONTRACT is9f3cd23dda2dfbbd48d5a8ae2b9dbfdbc05ee2fc4662dd58036a011d9894bd7f. Mutable authority observations remain historical context. No predecessor membership recursion or execution was performed.

## Findings

Defects: 1.

Smells: 0.

Nitpicks: 0.

### D1. Returned choice shapes drop existing owned metadata before the old materialization frontier

Citations: .claude/scratch/F-X352-q504-ordinary-shared-part-selectors-contract-20261122/CONTRACT.md:31, CONTRACT.md:45, CONTRACT.md:49, CONTRACT.md:75, CONTRACT.md:90 and CONTRACT.md:134. Actual old source: /private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/field.rs:19621 and /private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/document.rs:33928.

The contract explicitly preserves old String evaluation/drop order, including both existing relationship_parts clones. Its proposed select_relationship_part returns only the returned name clone and a borrowed payload. The independently owned resolved local part_name therefore cannot survive that function's return. In the actual old NF19621-19629 closure, part_name remains owned until AFTER the tuple's part_name.clone(), payload lookup and xml.to_vec() finish. Under the proposed immediate-copy caller, the helper drops that original resolved String BEFORE xml.to_vec(). Keeping both clones in the helper does not keep the original allocation alive through the old copy.

The strict furniture shape has the same ownership gap. It consumes relationship_id:String at CONTRACT.md:75, but a successful Present choice contains only kind/part/entry. That relationship_id drops before the outer sources.push prescribed at CONTRACT.md:90. In the actual old ND33928-33947 loop, the relationship_id local survives the payload check AND sources.push, dropping only when the iteration ends. The proposed return cannot preserve that old lifetime without a further actual ownership handoff or a changed operand boundary.

These are concrete old deallocation/work-frontier changes, potentially changing allocation overlap during the payload copy or output-Vec growth. They are separate from the honestly disclosed NEW forest producer-allocation limitation at CONTRACT.md:138-140. Successful names/bytes and Error strings can remain identical while this explicit old-order contract is violated. Revise the concrete interfaces/caller ownership so the real old owning operands remain alive through the actual old copy/push, then reassess that finite revision. No implementation or policy relaxation is selected by this finding.

## Otherwise supported bounds

The substantive policy separation matches actual code. NF19541-19631 permissively checks actual family/internal relationships, resolves names, inserts seen before lookup and copies each successful payload at its occurrence. field_story_parts NF1004-1038 preserves separate batch materialization. ND33923-33979 seeds Body, treats repeated furniture as skip, and returns the first actual invalid/missing/duplicate failure for strict story consumers. Later related_story_sources ND33892-33920 retains its post-guard lookup and comment copy versus noncomment borrow. Existing Relationship/Relationships export is real at OPC lib.rs:26 and relationship.rs:136/145.

get_part and get_part_shared use the same deterministic lookup at package.rs:1175-1183. A same immutable receiver-map Arc-value-slot loan can identify the entry being replaced, while Arc payload identity remains the separate shared-storage union. The proposal keeps these distinctions and does not compare clone-map slots or globally delete an allocation for one retired role.

The proposed strict potential-domain continuation at CONTRACT.md:100-108 is explicitly NEW and unselected. It does not claim that an entry failure was validated, cache an old Error or change the actual old Result consumer's stopping point. Conditional earlier repair and later unvisited potential inputs are honestly disclosed. Additional existing infallible section/path/key/String producers versus checked new acquisition metadata are likewise an explicit source/policy STOP at CONTRACT.md:138-140, not a false recoverable-allocation guarantee. Those disclosures do not resolve D1's existing-consumer owning-local schedule.

The named current production call inventory matches the pinned direct function-spelling search. No broad unrelated optional-definition assessment was performed. Shared primitives remain proposals requiring actual materializer plus forest consumers in one source increment. No available helper, public API, complete initializer, provider, Source/Original grant or whole-forest readiness is established.

Only this review report was written. No source/shared/live/target, Cargo, helper/script/controller/generator/process or held-tree work was performed. Review pass ends here and returns D1 to INT.
