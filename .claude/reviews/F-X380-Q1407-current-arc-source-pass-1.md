# F-X380 Q1407 current Arc successor, source pass 1

Verdict: **0 defects, 0 smells, 0 nitpicks**. The successor closes the contradictory post-copy assertion identified in the separate Q1406 review. This is affected source closure, not runtime qualification.

## Authentication and scope

I authenticated HANDOVER `1d59b497aec1445e2c996dea993e9463d6f1c8f384108b45878e27148345b588` and all14 payloads against manifest `d737e5a5cfd8b204c747555851b2eef17dc7a48bb6910d88d846c4a1deb78a38` in `.claude/scratch/F-X380-Q1407-current-arc-candidate2-20261129`. All API pins match exact actual bytes, including the canonical contract and prior review `2ad8bb31de7ee26bfddf5a3a059949554d6a255e82422582f717e430e473516b`.

In memory, AFFECTED.diff maps the entire8505e0b1 beforeimage to candidate `834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6`. INVERSE.diff recovers that entire beforeimage. Independently, APPLY-FROM-LIVE.diff maps the entire5cbb5c52 beforeimage to the same candidate, and LIVE-INVERSE.diff restores it exactly. All hunk contexts and lengths match. The7188-entry current/proposed maps have identical membership and differ only for template.rs. The proposal does not apply candidate1 implicitly or misidentify its inverse base.

I did not author this successor or the separate reviewer's Q1406 finding. I carry forward that review's valid registration-only producer assessment and this agent's prior independent part-identity assessment. No source or scratch file was changed, and no runtime or target operation occurred. Only this review is written.

## Corrected custody predicates

The snapshot at `.claude/scratch/F-X380-Q1407-current-arc-candidate2-20261129/template.candidate.rs:8475` copies the actual held input bytes before the real import call. It constructs no Source and changes no package or cache entry. Pass2 already qualifies the held Arc through the unchanged actual case-alias lookup, current-source association and original-lineage rejection at `:8419`.

The new post-copy assertions at `:8654` require a distinct actual current old-path Arc and exact byte preservation of both held and replacement frames against that pre-call snapshot. This matches the admitted copy route: `.claude/scratch/F-X380-product1-20261129/field.rs.controls10:12662` supplies bytes.to_vec to set_part, and `crates/oxml-opc/src/package.rs:1197` retains the stored key while replacing its Arc value. Keeping the held Arc alive excludes allocator-address reuse as an explanation for pointer equality.

The Source check is independently Arc-qualified. At candidate `:8665`, related_source receives the actual replacement Arc. The existing implementation at `.claude/scratch/F-X380-product1-20261129/document.rs.controls10:12259` canonicalizes the key and returns a Source only when Arc::ptr_eq matches the registered frame. Product completion registers transport.current and its genuine current Source at field.rs.controls10 `:8693`. The fixture separately checks matching Source bytes and requires stale held-Arc lookup to fail at candidate `:8668`. Equal bytes therefore supply no Source origin or cache authority. There is no insertion, synthetic Source, lineage reset or product/helper modification.

Explicit qualified old-owner custody now additionally requires MailMerge2, ordered REF MailMerge2 then MailMerge1, and HeaderOnly at candidate `:8675`. The independent byte snapshot also covers the complete old payload. These checks complement the unchanged new-owner MailMerge3/HeaderOnlyMerge1, relationship and old-user checks. The cumulative patch preserves the real pre-call cache predicate, selected input, original-lineage negative, nonidentity late S publication and source-derived physical part paths.

## Preserved coverage and limits

The valid Q1406 registration-only block is byte-identical, including completion1, cache-hit0, batch0, attempts[0,0,0,1,0], actual registration input size, alias-to-stored reuse and empty late-owner updates at candidate `:8596`. The exact affected patch adds only the pre-call snapshot and replaces the previously contradictory later assertion. Factory/error functions, all-empty and real publisher-cache-hit controls, DATA driver and production doc/field remain unchanged.

Later original-owner bytes, save/reopen and old-user checks at candidate `:8723` and `:8755`, independent all-empty control at `:8779`, and real publisher-cache-hit control at `:8871` remain hard requirements. Their execution remains pending. The candidate has not been applied to the5cbb worker and has not compiled or executed. Prior producer/runtime frontiers remain historical, with no invented downstream success. Root must separately apply the cumulative patch and grant actual qualification. No current-source runtime, installed strict identity, LOCAL or final acceptance is earned here. Review ends here.
