# F-X387, Q1598 applied source, pass 1

**Reviewed**: frozen Q1598 implementation1, comparison.rs1642 additions/88 removals and lower text.rs443 additions/36 removals against their exact carried beforeimages.
**Verdict**: 3 defects, 0 smells, 0 nitpicks.
**Recommendation**: remediate the compile blocker, complete actual work accounting and repair the inconsistent evidence checkpoint before compiler scheduling.

I authored none of this implementation or capture. This is an independent applied-source preflight under the approved canonical contract `6d0c58a3121eb886c1646f1148d80232671d23f288c0467ce98cd33375fd6e27`, including its adopted complete Q1598 handoff. I read the implementation HANDOVER, actual before/after diff, caller census, controls and relevant existing producer/consumer code. Product citations refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex`. No compiler, helper import or product runtime was executed.

## Defects

### D1, test-only accounting calls an unavailable BTreeMap method

`crates/rdocx-oxml/src/text.rs:28729`

The added observed-companion accounting calls `record.input_slots.capacity()`. Its actual declared type at `crates/rdocx-oxml/src/text.rs:2549` is `std::collections::BTreeMap<usize, usize>`, which has no capacity method. This code is enabled under cfg(test), so the required lower library-test build cannot compile. The claimed unit is also not a HashMap capacity unit for this actual collection. Preserve the actual existing collection and report supported factual units. A prospective compiler result is not required to establish this source-level type contradiction.

### D2, new map storage and Arc copies bypass required actual work observation

`crates/rdocx/src/comparison.rs:18414`

The contract requires actual nested-frame, materialization and paired-host copy/storage work, including attempted work before failure. Several newly introduced operations have no corresponding observation at their execution owner:

- `crates/rdocx/src/comparison.rs:18414` clones the actual part Arc for a nested result and `:18419` clones its full replacement Vec. Neither copy nor the Vec's actual capacity is recorded before the later fallible paragraph capture. Existing descendant observations cannot account for this separate frame allocation or its failure prefix.
- `crates/rdocx/src/comparison.rs:19197` pushes mapped pairs into a second composition Vec. The earlier child_pieces call observes its own distinct temporary allocation, and the later child_pieces call observes another output allocation. Neither observes this intervening Vec's growth or the pair-copy loop. A later checked-add or cursor failure can also discard this actual storage without any measurement.
- `crates/rdocx/src/comparison.rs:39219` clones the actual part into each paired preflight snapshot without recording those Arc copies. The host-capture copies at `:39046` and `:39093` are likewise separate newly added Arc operations. These are additional copies even when the derived projection Vec is empty.
- `crates/rdocx/src/comparison.rs:35391` clones the new projection Arc into the publication record without adding its actual reference-copy observation. The surrounding old record-size observation includes storage, but does not count this new Arc copy.
- `crates/rdocx/src/comparison.rs:11112` scans replacement entries in raw_pieces, while part_raw_piece_visits is increased only by the number of output pieces at `:11134`. Replacements excluded by the early continue still cost visits, so actual scanned entries and emitted pieces are conflated. The selected_range calls measure their own separate scans and do not cover this loop.
- `crates/rdocx-oxml/src/text.rs:28781` and `:28792` grow the new outer observation.fragments Vec, but its capacity is observed only at the success epilogue `:28808`. An intervening materialization error or later old None return at `:28795` bypasses that epilogue. The copy-pair Vec has its own push-site accounting, which does not measure this outer container.

These are measurement defects under the adopted work contract, rather than demonstrated output corruption. Count each actual operation in its proper units and retain failed-prefix observations. Do not substitute logical pair counts for actual Vec capacity, infer allocator overhead or add a larger allowance. Directed controls should discriminate these actual paths, rather than only assert that an aggregate counter is nonzero. The six unexecuted controls cannot yet establish complete work coverage.

### D3, the supplied sealed preservation member no longer matches its manifest

`.claude/scratch/F-X387-Q1598-implementation1-20261130/MANIFEST.json:44`

The manifest binds LITERAL-PRESERVATION.json to311bytes and SHA-256 `f494a16390b71d8005d56904e24537e91c4de2db2877952790c736b9301fd58d`. The actual supplied member is409bytes and SHA-256 `28f79e036e7cf20f2f7ca2c0b4c169e54bf0bf3d0aab912302cde43eade7dc7e`. At `.claude/scratch/F-X387-Q1598-implementation1-20261130/LITERAL-PRESERVATION.json:11` it reports false for lower old-token preservation, contradicting the packet's asserted clean preservation result. Its first missing value appears to be malformed lexical-scanner output, so this finding does not assert an actual removed Rust literal.

All42 other listed packet members authenticate, and actual source matches its sealed afterimages. The evidence checkpoint itself is nevertheless inconsistent and cannot support the claimed all-member preservation authentication. Preserve this observed mismatch and establish a correctly identified successor or restored authoritative member before using the preservation claim. Do not silently relabel the inconsistent packet as a fully authenticated clean seal.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Scope and source assessment

Worker HEAD remains `bef4ff6611bfc0061a78ea66673a30f44b55496e`, branch `work/f-x387-codex`. Full carried dirty scope is12files,77830 insertions/39827 removals against HEAD, including the historical worker plan and lower/upper work. This pass assesses the actual bounded Q1598 delta while retaining the previous full contract and original G/P obligations. It does not describe the whole carried diff as a fresh two-file story.

Actual comparison source `503a2f97297b4bb157d91b6510182d64f0c3081f81d303520b86fc4290c71088` and lower text `c5427c8869eab26721b8719f0f9e1983bc765aeec672d7952bf26166dad0346b` match their saved afterimages. All7109 current worker member hashes, source355 and config30 independently match the supplied after maps. Source/config authentication does not repair D3's separate evidence mismatch. The original opaque/QName test, including the public success and later diagnostic/save/reopen/accept body, is independently byte-identical between the actual before/after images,7010bytes with SHA-256 `75ad8f96f76443f5a46902ee5176730cb094fecd2225bcc79984a68fb102e7af`.

The two main/provider compare_body calls, five story-inner routes, both mask recursions, related-owner dispatch, common normal-footnote path and independent paired Raw/Typed publisher have actual new operands. Main and related providers use real shared package parts and the existing qualified range readers. Per-role setup in compare_body clears absent state before the original-then-edited body captures. Existing shell checks and old fallible source operations remain the deciding Results. Missing metadata remains unavailable instead of becoming an empty-map positive.

The lower old getter uses the shared substantive producer with observation None. The observed companion selects its actual Field within that same parsed span, obtains the constructor-bound raw-group source frame, and records copy ranges in the executing assembler. The old None path introduces no receipt recorder or observation Vec. All existing producer_source_frame callers retain their actual optional recorder operand. One-walk selection and unchanged byte/error paths are source-supported, with typecheck and runtime equality still pending D1 remediation.

Upper materialized_group_part_source uses the current captured Field, its associated parser arena and the actual constructor receipt. It composes raw-group pieces through the parent physical projection and the lower fragment copy partition. Repeated run shells remain ordered repeated pieces. Namespace insertion leaves a generated gap. Paired Raw and Typed paths retain their own source_child-produced pieces, require contiguous physical selected-body coverage and seed both preflight frames plus the recursive caller from that same role's witness. Matching XML, an ordinal, a guard frame or equal coordinate values do not supply origin in this implementation.

FieldPartProjection distinguishes whole-owner envelope from selected raw fragments. Checked selected conversion refuses generated/replaced overlap and physical discontinuity. Both guard and publication converters require that projection. Full raw validation retains the resolved whole physical extent and part digest, compares actual physical source bytes and requires complete executing-view integrity plus raw-gap agreement. Existing residual/scalar policy remains outside that coordinate check. Prepared/clone bindings carry the complete occurrence, map and actual part, and rollback restores the previous complete value. No additional functional contradiction was established by this source pass. That statement is not end-to-end acceptance.

The six new controls are real bodies in existing modules: two lower materialization controls and four upper geometry/mask/main/related-nested controls. Their authored literals distinguish repeated copy partitions, old None behavior, malformed ranges, unequal mask geometry, real part/parser roles and clone rollback. Geometry-only controls are explicitly scoped as such. Actual paired materialized textbox publication, all stale-role/slot/part combinations, first-error/held matrices, nested mask/result and second-comparison acceptance remain pending rather than credited by these source controls.

## Remaining qualification

The actual old probe2 remains its original five-child0/0/0/0/101 epoch, establishing missing part_span at the original selected-part frontier only. No current companion, conversion or public success result has executed. Existing focused tests retain their previous source identities. D1 blocks the proposed test compilation, D2 blocks complete work qualification and D3 blocks the supplied all-member preservation claim.

After remediation and independent reassessment, Root still owns a separate exact-source compiler/artifact/catalogue/body grant. The unchanged opaque public oracle, all27/14/2134/A1-A12/44/Q195 and later11 bodies, meaningful sensitivities, full working microscope, strict/scoped gates, HLD/API/SemVer disclosure, installed consumers and every original final Word/schema/hash/resource/package/CI rider remain due. No policy, progress, source, helper, target, custody or cleanup write was performed in this review. Review ended without remediation.
