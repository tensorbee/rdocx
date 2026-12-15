# F-X355 Native paragraph COW bridge design review, pass 2

0 defects, 0 smells, 0 nitpicks.

The revised plan amendment adds 158 lines. Its unstaged patch SHA-256 is 688f94ec03ac8b2fc22f1f93c271e19b97504accecac8d43ff7b6b68f7fa73ba. This pass covers both pass-1 findings, the additional fallible lower method, the short pending-error borrow and the affected producer and consumer boundaries.

## D1 closed in design

At .claude/plans/F-X355-design.md:5442 the whole original paragraph replay now requires both the input package instance and unchanged birth owner. The test changes a same-slot paragraph and requires both the public snapshot text and XML to show the edit. This catches reusing the old range at worker crates/rdocx/src/document.rs:45418 and :45428 when only the structure still matches. The ordinary declaration join at :40048 is expressly distinct from full-fragment replay. At .claude/plans/F-X355-design.md:5447 onward the changed design identifies the authentic receiver for ordinary born rows, an authorized current COW successor, scoped read and Source, and target requests issued for the same conservative attempt. The final writer must bind the current emitted paragraph and its rebased members. This covers the weak-only case where the old worker writer at crates/rdocx-oxml/src/document.rs:26001 can no longer upgrade the birth owner. Every affected locate consumer must still be verified in implementation.

## D2 closed in design

At .claude/plans/F-X355-design.md:5343 the initial retention can report the actual error to its receiver before the edit escapes. The new pending argument's lifetime is independent of the returned guard. The fallible copy method at :5346 reports the staging copy result to the staged Document directly. The lower group has no infallible Clone that could hide its own failed transport. The revised rules at :5418 and :5431 retain the first cause after removal, staleness, unsupported edits, forgetting and intermediate reopen. They preserve the original receiver and defer selection until the actual consumer's need and prior work, including I/O and reopen errors, are known. The test requires both initial and existing-group failure, subsequent root loss, another genuine surviving consumer, a competing old error and an independent healthy document. This meets the Q567 document-wide requirement at :763 and its actual boundary at :765.

## Other affected obligations

The six new lower methods total 45 with the previous 39. The two new types bring the lower inventory to 11. The list at .claude/plans/F-X355-design.md:5462 keeps the core capture inventory separate and records the Rust borrow and compatibility consequences. Rejected public inputs and failed metadata transport confer no authority. The single selected COW, original birth/current distinction, successful and absent descendant loan, ordinary Drop and forget retain the previous design constraints at :5383 and :5404. The qualifying writer uses its real capture account, and all extra metadata retention, copying and group traversal remain subject to the prior funding requirements at :5474. The amendment adds no executable or temporary output. External borrow checks, compatibility, actual failure controls, resource measurements and whole-story implementation qualification remain due.
