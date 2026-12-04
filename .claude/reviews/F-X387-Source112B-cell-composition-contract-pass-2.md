# F-X387 Source112B cell-composition contract pass 2

**Verdict:** 0 defects, 0 smells, 0 nitpicks.

## Basis and scope

This independently assesses the original cell-composition proposal plus revision 2. It is a contract assessment, not an applied implementation review or source grant. I did not author either proposal.

The unchanged original handover is .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md, 17957 bytes, SHA256 fd44466ef109cfd6bd3224114b7ce982c1c6c819887d659ce0a3808b62a91e4b.

The addendum is .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md, 9024 bytes, SHA256 016807485d2a14ee7d5f65ef5d85e6dca135639098f469bd77118e38c9de8a92. Its separate actual array-two REVISION2-MANIFEST.json is 283 bytes, SHA256 967e3b4290c4569005813cd3e15d97fd0299d0a9af6be16e78b2236b87e3e974. Both members and all five revision external pins match their stated byte lengths and hashes. The original flat-three manifest is not overwritten or relabeled.

Governing canonical .claude/plans/F-X387-design.md remains 1492645 bytes, SHA256 fc9ef0213aadf6a825cbcd9ac20568630ca9697c58ce5908c6c45935beeab989. Frozen Native source remains comparison.FINAL.rs in the Source112 work-remediation packet, 4477111 bytes, SHA256 a1abbb52f045e73b6910e31aaff0e1a45f7848ca46787c59b963b8ae093c54c2.

Repository review restrictions and the prior branch/status/in-progress checks remain the working context. Only frozen source, proposal text and pins were read for this pass. No product source, scratch, plan, progress or status was changed. No compiler, formatter, runtime/controller, target query or process probe was used. No lower Source113 candidate was inspected or credited.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## D1 closure

Revision 2 closes the specific stale-root operand defect from contract pass 1:

- It replaces the cloned-root collection with stable observation-slot iteration and explains why those slots remain stable. Neither the old coarse operation nor the proposed cell operation changes the observation/field arrays. The slot selects an existing live record and is not new source identity. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:9.
- Only the immutable occurrence may be cloned for existing identity matching. Mutable coarse indices, control pair vectors and canonical cell positions may not be retained in a whole observation snapshot. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:11.
- The actual current coarse tuple is read immediately before the old coarse mapper. Its undo is journaled before cell work, preserving existing missing-record and owning-coverage error priority. Cell pairs and canonical positions are then read again from the live root slot after the coarse operation. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:16 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:17.
- Each removal requires the same validated live owner/row immediately before mutation. Descending indices preserve smaller planned indices within a root, and later roots must resolve rebased positions afresh. Surviving pairs and canonical references remain part of the real journal. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:19.

This addresses both cell positions and the adjacent coarse tuple lifetime without introducing another registry or a broader source rule.

## Concrete private-call closure

The proposed tuple operand is supported by the actual selected helper. map_field_metadata_record reads observation.metadata_record at entry and uses no other observation member. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:12816 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:12822.

I checked all six actual call sites. Two are production calls at source lines 12604 and 14017. Four existing direct test calls are at 77389, 77847, 78245 and 78250. Revision 2 names this exact set. The role-local call and four tests retain their same selected tuple. Only the ordinary-root production call requires the fresh live tuple after earlier edits. This is a concrete private argument migration with unchanged assertions and old None work behavior, not a public signature or new helper framework. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:25 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:27.

## Discriminator and transaction assessment

The new same-item recipe directly exercises D1. One authored paragraph contains two changed ordinary roots and an unrelated unchanged qualified Complex root. It requires actual compare_body witnesses and resolved captures before any fault, exactly one GuardItem, two genuine changed-child witnesses, three source-bound current cells and independently established input publication premises. Equal control payloads cannot select an owner. A failed producer premise must be reported rather than manufactured. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:33 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:35.

The healthy baseline must prove both retirements, live binding of the second shifted cell and exact preservation of the unrelated survivor's payload, coverage, source/part identity and numeric references. Only then does the second-root missing-input-coarse-record fault exercise reverse restoration after real first-root changes. The original exact error, bucket presence, pair vectors, retired canonical values, surviving positions and display indices must restore. Semantic/Debug equality is supplemented by actual source/part identity checks. The old two-item case remains unchanged. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:37 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:39.

The original proposal's complete independent source discharge, canonical alias proof, strict both-present case, genuine input absence, protected other rows, descending removal, moved undo and all-call reverse journal still bind the addendum. The revision accounts for new stable-slot and fresh numeric lookup work at actual executing seats, with all failed prefixes observable and no new source holds or depth-path copies. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/REVISION2.md:43.

No material new contract gap was established in these additions. Their actual source implementation and genuine producer premises remain to be tested.

## Retained limits and disposition

The prospective Q2209 coordinate law remains derived from actual producer identities and independently absent input channels. The Q2210 helper-level both-qualified construction does not prove an unobserved full Simple-to-Complex route. Source113 remains separate and is not predicted to cure lone Empty-property fixtures automatically.

Actual Native12 remains build 0, catalogue 12, seven passing and five failing whole bodies with zero ignored. The original matrix and public lifecycle failures remain failures, with their unvisited tails retained. Their complete public operands remain unprinted, so the direct cell mismatch does not prove the exact public cause or sufficiency of this proposed repair.

The bounded revised contract is clean for Root's disposition and adoption. Implementation, applied review and actual affected gates remain necessary. No source lease, runtime acceptance, provider completion or sprint closure follows from this review. This pass ends with this report.

