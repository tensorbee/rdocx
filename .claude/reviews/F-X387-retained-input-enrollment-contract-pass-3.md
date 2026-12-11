# F-X387 retained-input enrollment contract pass3

Verdict: 0 defects, 0 smells, 0 nitpicks. Amendment2 closes pass2 D1 at the prospective storage-contract level. This affected review is not source implementation, runtime qualification or a product grant.

## Scope and independence

I authored the original COMPLETE3 proposal. I authored none of amendment1, amendment2 or their new storage definitions. This pass reviews only the new Q1748 BTree/storage correction in its preserved composition. It does not independently reapprove my original mechanism. The broader contract and Q1747 timing retain the separately authored pass1/pass2 assessments and their applicability limits.

Read the complete ended pass2 D1, amendment2, complete WORK2 schema, preservation and handover. Authenticated all four Q1748-MANIFEST2 members, manifest SHA25646f3f3adacbdf2ce0c75f10e1709c15c3830cf5e5fd955ea2f6473e49df04ad0. Amendment2 is12846 bytes, SHA256befc6957f566d7dcc15c11790298a1aee1697ecfed088506480efda8b52cfdd8.

The frozen lower reference is .claude/scratch/F-X387-Source41-lower-text-reference-20261201/text.rs,2720138 bytes, SHA2569cd339f3badc44d62d4f1f673718b2a5e9bf724547d5b7426a01ddcc60b28674. Source citations below refer to that immutable image. The moving Root lower code was not substituted. Source42 comparisoncb4551 and progress870a remained frozen during this pass.

Mechanically compared WORK2 with COMPLETE-WORK3 and WORK1. All original31 numeric definitions and invalid are exact. All nine amendment1 numeric names remain. Only receipt_temporary_capacity_bytes changes its existing definition, with the other eight definitions exact. The three added usize units produce the stated43 numeric members plus one sticky bool.

## Storage closure assessed

Q1748-AMENDMENT2.md:7 explicitly removes the unobservable B-tree backing-capacity prescription. Its :9 limits the corrected capacity unit to observable actual Vec/HashMap capacity and excludes B-tree storage, standalone descriptor objects, final receipt storage and already billed headers. Its :15 separates installed logical entries, concrete pair payload and standalone object payload. These units no longer claim B-tree node allocation, spare slots or allocator totals.

The actual input_slots BTreeMap is declared at text.rs:2551. Its original bulk collect at :2568 installs the constructed map during FieldProducerRecorder::new. Amendment2:27 selects the immediate construction handback, recording the returned len before a subsequent recorder operation or metadata decline. That Self construction has no remaining fallible Result or observation-dependent decline after the collect. Remaining maps and vectors are empty initializers. Observing the returned map length is a scalar bulk-construction observation, not a second keys traversal or a final successful-receipt invoice. Duplicate collected keys do not become fictitious retained logical entries.

The actual individual insertion is text.rs:2588. Amendment2:29 consumes that existing insert's replaced-value status. It adds no contains_key/get probe and preserves the old lookup/replacement/drop behavior. A new entry records one logical pair, while replacement records no extra entry. The same rule covers completed_observations, whose actual BTreeMap type is text.rs:2543 and insertion is :3724. The two concrete pair types and their nominal padding-inclusive payload sizes are pinned, without labeling them heap capacity.

The actual cache object is constructed by Arc::new at text.rs:3726, after the preceding completed-frame validation at :3695. Amendment2:31 requires its concrete object payload immediately after that actual allocation, before insertion or a later decline. Exposing the existing allocation through a local temporary does not replay construction or reorder the old validations. Its nested interval/control vectors retain their separate observable capacity units. Inline Vec headers belong to the object payload, and the Arc handle belongs to its tree pair. A hit at text.rs:3521 skips that allocation, while the final clone at :3734 remains an actual Arc-copy operation. No hit is charged another descriptor object.

Amendment2:33 applies the same partition to other selected standalone descriptors and excludes inline objects already covered by frame/vector/tree payload. Its :35 explicitly leaves tree-node capacity, allocator/control-block overhead and RSS unknown. This also preserves the nominal-entry meaning of the observation's separate HashMap units. No collection or producer algorithm is replaced to make a measurement available.

## Prefix, migration and discriminator closure

Amendment2:39 keeps the selected optional same-read numeric handle and ordinary None inactivity. Updates remain leaf checked-number operations outside allocation, recursion and old producer calls. Its :41 requires incurred storage before the next possible refusal, retains early-zero branches and explicitly excludes a fabricated post-allocation-panic snapshot. There is no new old-error replacement, quota or Source authority.

The original layout-clone and candidate-search work remains distinct. Actual complete_selected clones its layout at text.rs:3258 before calling completed_observation at :3265, so a later decline must retain that clone's entries/capacity. Actual unselected/superseded candidates and observed-control searches at :3270 and :3283 are not replaced by the new logical-entry measure. Amendment2:49 through :54 preserve these controls alongside index growth, cache hit/new insertion, post-object-construction refusal and earlier-zero partners. Replacement is required only where genuinely reachable, without inventing a production route to force it.

The full43-member default/initializer/reset/read/delta migration is explicit at amendment2:43. Live observation membership is not reset. Checked per-member subtraction and sticky invalid retain cumulative failed prefixes without rebilling a previous snapshot. Existing old94 and independently adopted metadata11 retain their separate meanings and size equations. Complete claims must inspect all43 labels plus invalid=false, with the original G/P obligations and genuine source epoch. No historical31/40-only vector is relabeled complete.

## Defects

0.

## Smells

0.

## Nitpicks

0.

The original seven pairing sites, Q1747 exclusive-access timing, same-reader/account/custody obligations and broader mechanism tests retain their prior independent assessments. This narrow pass adds no self-review credit for COMPLETE3. Canonical adoption, exact applied caller/work census, implementation, independent applied review and all LOCAL/lifecycle/HLD/scoped/final gates remain pending. No Rust, scratch candidate, source, progress, helper, plan, HLD, compiler or Native action occurred in this review. Only this report was written, and the pass returns control to Root.
