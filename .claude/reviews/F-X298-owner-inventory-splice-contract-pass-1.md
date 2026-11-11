# F-X298 owner inventory/splice contract review, pass 1

Independent reviewer: s96_parallel_readiness. Packet author: scope_successor_design_review.

Verdict: 1 defect, 0 smells, 0 nits. The defect is a missing qualified-reuse owner disposition, not an executed runtime failure. Existing vector, occurrence and related-owner reviews remain limited to their original scopes. F297's design/LOCAL approval is not actual provider completion.

## Custody

Read complete /private/tmp/s961-f298-owner-inventory-splice-closure-1/REPORT.md, call/index rosters and source pins, and checked the relevant actual complete helpers/callers. All five members authenticated. Manifest839193b60d20989c58099fc0047ca4bf658d97b5c5a1e05de0e1b2356b4b4d16, REPORT845539da4451fc946927367ad1314fa4670b54625d8eee66b4379bfdbc86c9ed. All23 actual_current_source_and_metadata pins matched. All31 call-roster and27 index-roster literal source lines matched their current paths/lines. These are authenticated navigation counts, not a semantic graph or observed work result.

## Defects

### D298-I1, current-slot ownership is unclosed on qualified prefix/suffix reuse

Citations: packet REPORT.md:44, current crates/rdocx-py/src/document.rs:5631-5632 and :5684-5685. Supporting actual predicate and context: :5556-5572 and Native crates/rdocx/src/document.rs:1898/:36449.

The proposal requires WordBlockPiece.block to own the actual current body slot, explicitly forbids selecting an old/detached equal root, and specifies replacing every existing assemble constructor's payload with Arc::clone(current_slot). That does not cover these two existing NON-constructor branches. When qualified_block succeeds they clone the whole old Arc<WordBlockPiece>, retaining its old block allocation.

A concrete source-level discriminator is an old qualified piece holding allocation A and a current same-position slot holding equal-value NEW allocation B under compatible body context. Pointer-first alignment misses, but the required old payload Eq fallback can return true. For a qualified plain paragraph, both owner-facts guards can remain true. BodyItemContext contains root/declaration/part facts, not body allocation identity, so it does not rule out this state. The unchanged qualified branches then return the old piece with A, despite the selected current-slot invariant requiring B. No product execution or fabricated Source fixture is claimed by this reasoning.

Required closure: explicitly state when the whole old piece may be reused and the exact rebind/reconstruction result when current_slot and piece.block have different allocations but the OLD complete qualification succeeds. Preserve the old fact/source admission and greedy physical placement, account actual owner-facts copying/sharing/allocation/error/lifetime effects, and do not introduce an older-root chain or use Eq as Source identity. Current WordBlockPiece.owners is owned Option<WordBlockOwners> at binding document.rs:5536, not already an independently shareable Arc field. The design must name that actual owner transfer/copy rather than silently assume it exists. Cover prefix and suffix and a separate equal-new root case in the existing carrier. No fix or representation choice was applied here.

## Smells

Zero.

## Nits

Zero.

## Checked without additional findings

- The six actual shipping splice families correspond to the current calls: add_table17580, remove_content17648, remove_content_range17700, insert_paragraph17784, insert_table17866 and append_paragraph_candidate19989. The20557 diagnostic is test-only. Their original detached/actual construction, returned-child allocation, successful Native edit and prepared commit order remain explicitly preserved. There is no new universal interval/move admission or recredit of an existing optimization.
- plan_body_splice6453 and prepare_body_splice6854 keep the actual scope/family/parent/contiguous range/table/cell membership work and all reservations before Native mutation. commit_body_splice7038 preserves moved routes/parents/scopes/projections, full index_owners_again7145 and existing debug references. The proposal does not pretend unchanged payload roots eliminate mandatory whole-owner relocation/index work.
- In new constructors and splice insertion, sharing the actual current root rather than Arc::new(block.clone()) is concrete under the separately selected vector API. Inserted block selection is AFTER actual Native insertion. The F297 whole-slot replacement/table_mut memo ordering and real after-reader/index work remain. The qualified-reuse branch exception above still needs closure.
- The pointer-fast domain is deliberately strict. CT_P has all ten current fields at OXML text.rs:17196, CT_R all five at :9642 and CT_Text String/bool at :1671. The admitted unformatted empty-companion graph contains only Text/Tab/Break/Symbol/SpecialCharacter primitive content, and RawXml owns byte Vec data. Exhaustive destructuring/matching makes future fields/variants require review. Unsupported formatted/table/control/Field/private cases retain actual underlying payload Eq in its original order, followed by the old qualified_block conditions/readers. No transitive Field read or Source authority may disappear from a pointer shortcut. A pure graph guard still costs real node visits, and actual work reduction remains unobserved.
- The selected-owner index relation is source-real. route_hash4528 hashes every same_route4922 discriminant/component, including story kind, part-name length, owner index, item/path and variant indices. Equal full spelling implies equal length, while unequal same-length spelling remains a deliberate collision. Querying ALL matching members and taking minimum current owner index preserves the old linear first position at11321. Bucket order cannot replace that minimum. The old linear fallback on no match and independent debug comparison remain. Actual complete membership and updates in prepare/prepare_addresses/index_location/index_owners_again and all27 indexed sites are retained, rather than inferred from a successful hash lookup.
- Duplicate body-slot aliases remain separate physical piece positions. Related-part sources, changed-context inventory None, source/relationship/Field checks, underlying equality fallback, current omission/reset/dormant policy and complete full-inventory publication remain explicit. No pointer-based occurrence coalescing, Source receipt, reconstructed prior alignment or new stable-ID API is selected.

## Retained gates and boundary

D298-I1 blocks the current actual-owner sharing closure. Canonical approval needs this exact disposition/cost resolved in a successor, not a test-only assertion that A==B by value. The proposed splice/index/pointer rules still need actual implementation, all-target/public compatibility and versioned client migration, old semantic-before-work sensitivity, real shared/equal-new/Field/collision/reordered-bucket controls, all declared callers, scoped checks and independent microscope. The new Rust version tail and HLD/Root-only child registration are metadata, not proof of implementation or providers.

F297/F295 actual provider execution and integrated ancestry, F300 owner/charge, all Source/Field/resource/private/raw/30-ID/error/held/drop/absence/history/F286 obligations, known302-byte/28-ID failures, and original numerical/native/schema/hash/typing/WASM/package/full union remain pending. No new whole-call cap or predesign measurement is imposed. No canonical/source file or original packet was modified and no compiler, parser, product import, runtime, controller, native action or measurement occurred. Only this private review file was written. Review pass ended.
