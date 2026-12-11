# F-X374, Source9 retirement applied, pass 1

**Reviewed**: Independent source-only audit of the Source8 to Source7 to Source6 retirement. One product file, `crates/rdocx/src/document.rs`, changes by 9 added and 188 removed lines in 8 combined hunks. The existing ignored progress record has append-only acknowledgment and result entries.

**Verdict**: 0 defects, 0 smells, 0 nitpicks within this retirement scope.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Exact restoration and custody

Authenticated all 25 Source9 packet members against manifest `e85494a2263bcaf67a541b72c82783e97579fae30724cbe5716fdca4c7eca37e`, including handover `9771e7781835a9ec7c24ba5865792016d61ffda0713c1d97869c3760ee02d7f6`. Independently authenticated every PINS entry, including the canonical plan, original inverse packets and independent material reviews.

Replayed both reviewed inverse texts in memory, checking every old/context line. Source8 `ff53bf40e29a232bd898f13d919b9775bdd1be9d4b1fb25fa00f0c1438f0d277`, 5,557,596 bytes, becomes Source7 `1785164127774c192ead188c68429a3465527d7b347da04093da4e78fdac2498`, 5,553,710 bytes, through exactly five hunks. The second five-hunk inverse produces permanent Source6 `b2a11a59462ace664103ecbd60a1ef6aeae959142fbc593c9b71a771844af396`, 5,549,726 bytes. Both intermediate and final full images match exactly. The combined forward and restoration diffs independently replay to their exact opposite images.

Compared all 7,333 current tracked worker files and modes directly with the after inventory. Every member matches. Before and after inventories differ only in upper `document.rs`. All 7,332 other tracked files and every mode are preserved. Current source355 equals permanent Source6's entire source map, retaining the other 354 entries. Configuration30, Native24 and HLD5 match their full recorded maps. This includes field `88ce81c04b3dffc18f061f1ccc6b3cf067beed50dcc69f9ba13d80418e31d9d5`, integration `1c452f9108394d02c10f89de096339b26416cb81f599a641a85268b4fc7764e9` and regression `58e3b0e7588c275da7e1bd623fdd6a9a8ae48ab50bfa455ab53393380d073bd0`. Tests, A7 to A12, fixtures, goldens and configuration gain no edits from this retirement.

Actual worker branch remains `work/f-x374-codex` at HEAD/Base `dd8df2fe28acc1286d916edd363aa2841e6f97f0`, with the exact recorded 18 modified paths. F378 integration `0b79dc04480bf7919bfd0290cc531d7f16d4796a` and F380 integration `3f68df3ead07f0fb8ca10bb0c9709b1bcb979e7a` are actual ancestors. CURRENT_SPRINT retains F374 in-progress. No provider history was changed.

The separate ACK image preserves the entire before progress prefix and distinguishes current Root plan `75358ca45113a8d2378cc3bb8a13acf0b42a4b87b5c7bc713a880fb01f13c49f` from historical worker plan `8e3174da92dfe2b1eb54a179c8a56aa9eac887531400bf5b5c80eed3bf967174`. Final progress preserves the full ACK prefix and matches the current worker record. Packet records place the ACK before the source writes. Static after-state inspection does not independently observe historical write timing.

## Not found

No restoration correctness, inverse coverage, contract-scope, unrelated-source preservation, structural or evidence-attribution finding was found. Exact whole-source recovery restores the pre-observation error and evaluation order, including strict stale-owner validation, without modifying tests or adding another behavior claim.

## Qualification boundary

This is retirement of temporary observation layers, not a stale-location repair or a whole-feature microscope. Historical Source6 finite10 actual PASS remains solely its producer-bound affected closure. Its execution handover explicitly retains the separate stale regression and all remaining full working, scoped, LOCAL, installed, sensitivity, resource and final duties. This review supplies no new runtime or semantic qualification.

The unchanged `fragment_import_rejects_incomplete_graph_atomically` at worker `crates/rdocx/tests/regression_test.rs:40736` retains the fresh picture capture at lines 40848 to 40860 and the later exhaustion and atomicity tail. The known historical Stale frontier remains unresolved. Exact restoration does not make that case pass or establish that its tail was visited.

Only ordinary source, inverse text, review and custody material was inspected. No Cargo, compiler, test executable, target, environment, process inspection, private controller or held worktree was accessed. Only this review report was written. Review END.
