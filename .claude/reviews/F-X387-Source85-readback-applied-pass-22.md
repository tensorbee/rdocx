# F-X387 Source85 readback applied review, pass 22

Independent applied review of Root-authored Source85. Read its HANDOVER first and checked the sole adopted Q2053 contract. This is a bounded test-only readback review, not a diagnosis or repair of the retained failure.

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Authentication

Authenticated all 20 flat packet members against manifest SHA-256 7e784150c7c88adca1e94c390b468e9596705f4f5ddcf3e01134561d2dd3f025. The independent adopted contract authenticates at fdaafe11b19cea0496a52afe83cb78c97ab789e6792b182e8de3e897fbc74a92. The sole plan is 1143234 bytes at 8e2a13a2788c6edc4bdbcd6f138ed3e1a26c902e1af4b3a0d990aca6804f62ad.

Current comparison is 4130233 bytes at 318eb5c7c379c9a101d07b220cf4400a876279cfe00792c36b5259953a7c9506. Current progress is 340664 bytes at e65dc13560f7f865ece6e7a3bca5d044a71e06dece4fe2738812cd48d777d60a. Verified work/f-x387-codex HEAD bef4ff6611bfc0061a78ea66673a30f44b55496e and actual registered Base50ffcf4fb237ab8f41f3adb6d9367340e859169e ancestry.

Replayed both full diff directions. Removing the one inserted block restores the complete Source84 image at 8024d2a9bf17d7208cc547b696316bcaa27c810d5f79b2207c2b2f283d153a77. The insertion matches the approved literal plan block. Full current tracked7109 content/filesystem modes, source355 hashes, config30, HLD5 and original/post index modes authenticate. Only comparison.rs differs between the tracked before and after maps. All tests, fixtures, Source84 production and unapplied Q2052 scope remain unchanged.

## Source assessment

Citations refer to ../rdocx-s961-f-x387-codex.

At crates/rdocx/src/comparison.rs:3317, the original accepted_body inequality still executes once. The new cfg(test) block runs only inside that existing failed acceptance branch, before the identical comparison_postcondition_error return. Shipping compilation excludes the block. Later rejection/acceptance logic and the existing environment-gated diagnostics are unchanged.

The actual and wanted values borrow their respective real first body items. Each tuple contains exactly content, property_markers, hosts, fields and content_metadata, in the same order as GuardItem PartialEq at crates/rdocx/src/comparison.rs:21089. field_observations is omitted. The code creates no additional equality, clone, getter, parser, writer, source receipt, metadata model or counter update. References remain within the block and do not escape. Missing first items print the genuine Option None.

GuardItem, GuardHost and GuardField have existing Debug implementations or derives at crates/rdocx/src/comparison.rs:21079, :21100 and :18639. Checked the reachable custom Native metadata Debug implementations at :13120, :13977, :13986 and :16575. They format stored values or lengths and do not invoke equality, preparation, source acquisition or observation macros. Diagnostic formatting and output have ordinary cost and are not a resource measurement.

The marker is accurately limited to first-item/body0 readback. Extra observational Field members or pointer values appearing in existing Debug output are not automatically a compared mismatch, and non-exhaustive Debug output is not a complete equality proof. This block does not identify an arbitrary other body item or related story and does not assert a root cause.

## Limits

No source, progress, plan, formatter, Cargo, compiler or runtime work was performed. No target, held worktree or stopped F405 work was inspected. Actual Root31153/wait7c50fe is the source utility completion, not Rust evidence. Source85 remains uncompiled and unrun. The separately granted finite three-child qualification must retain the original whole-body outcome, actual marker/error and unvisited tails, without a forced result or automatic retry. No repaired behavior, GREEN, LOCAL, feature completion or gate waiver follows from this review.
