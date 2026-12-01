# F358 G1/G2 whole-amendment contract pass 1

Independent prospective contract review. The reviewer did not author this amendment. Reviewed the seven-member packet with manifest `3053ffdce4db8f0ec86ed8724617909062c8e3f08a473d6c3ecb88e431047b71` against sole plan `a64524d8e022126d74ef753ecae3cf999721379e5c5b58616122baa4a28abbc7`, its retained B1-B4 contract, the prior reconciliation and the pinned ordinary source. All seven packet members, sixteen source pins and forty-four textual evidence pins authenticated. The material manifest's 282 frozen source images authenticated. No executable, controller, target, compiler or runtime was accessed.

Result: 1 defect, 0 smells, 1 nitpick. Whole-amendment adoption is not yet ready.

## D1. Field address is not a unique current-occurrence join under shared Ruby storage

The selected join in `.claude/scratch/F-X358-G1-G2-whole-amendment1-20261201/PROPOSAL.md:29` pairs actual Field consumers to context rows by same-allocation Field pointer and makes duplicate membership an error. The actual REF consumer repeats that rule at `.claude/scratch/F-X358-G1-G2-whole-amendment1-20261201/CALLABLES-COSTS.md:88`. This cannot distinguish two current occurrences sharing one Ruby state.

The frozen implementation explicitly derives `Clone` for CT_Ruby while storing `Arc<RubyState>` at `.claude/scratch/F-X358-q731-shrinking-text-test-material1-20261201/frozen-dependencies/crates/rdocx-oxml/src/ruby.rs:450`. That state contains the real annotation/base run vectors at the same file's line 436. Immutable traversal descends those shared vectors through `ruby_text()` and `base_runs()` at `.claude/scratch/F-X358-q731-shrinking-text-test-material1-20261201/frozen-dependencies/crates/rdocx-oxml/src/text.rs:2428`. COW occurs only on actual mutable descent, for example `ruby_text_mut` at the frozen ruby.rs line 505.

Consequently, two cloned Ruby values retained in two current runs of one paragraph can expose the same nested Field address while having different containing run properties and therefore different destination contexts. Both are actual current occurrences. They are not duplicate malformed inventory. The tenth immutable method deliberately avoids mutable descent, and G2 deliberately preserves sharing when normalization is unnecessary. Neither policy can make these addresses unique. Rejecting duplicate pointer matches refuses this valid graph, while choosing either row would use the wrong context for one occurrence. The zero-Ruby nested Field can later receive copied Ruby, so this affects the promised REF completion path as well as enumeration.

Close the join using an explicit current-occurrence coordinate from the same selected traversal, preserving the actual held Field borrow as a membership check rather than the unique key. Specify how the actual Native collector retains that coordinate through pruned domains and repeated aliases. Do not detach shared state solely to obtain distinct addresses. Add a discriminator with two shared Ruby occurrences, the same nested Field allocation, distinct enclosing rPr and distinct actual copied-result destination contexts, including an unchanged/no-detach partner. Any changed return shape must enter the exact public inventory and SemVer disclosure.

## N1. The exact table helper declaration has parameter visibility qualifiers

`.claude/scratch/F-X358-G1-G2-whole-amendment1-20261201/PROPOSAL.md:60` and line 61 put `pub(crate)` on function parameters. Rust function parameters have no such visibility syntax. Remove those qualifiers from the exact proposed signature. The function remains public and doc-hidden as selected. This is a documentary signature correction with no additional API decision.

## Remaining assessment and limits

The owned publication carrier avoids a self-reference and retains one actual model/bytes/cache generation. The original Core template ingress and clone ancestry are separated explicitly from later completed current publication. The selected table context companion, REF pre-attachment completion, ordinary model-clone/OOM policy, immutable normalization decision and pending-clear distinction are substantive proposals rather than claims of available providers. No additional defect or smell was established in those choices.

The call-token census is navigation evidence, not an executed callgraph. Q731's actual four-mode result remains its bounded witness. This review performs no new acceptance and does not close B1-B4, prototype/representative evidence, provider ancestry, first-source/funding, full microscope, LOCAL, HLD implementation or final gates. The pointer-occurrence conflict is a mechanism gap, separate from those unrun obligations. End of review.
