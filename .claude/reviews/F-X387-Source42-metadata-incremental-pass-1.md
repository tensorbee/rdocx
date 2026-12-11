# F387 Source42 metadata incremental pass1

**2 defects, 0 smells, 0 nitpicks.** The partial implementation retains the intended separation from physical permission, but its current-model route normalization drops real block placement and its new work accounting omits selected operations. No fix was made.

## Independence, source and scope

I authored earlier Q1724 prose design, but none of this Rust or its tests. This pass assesses the implementation against the adopted contract, not independent approval of my prose or my retained-input amendments. No input-enrollment mechanism is assessed or approved here.

Authenticated all28 members of `.claude/scratch/F-X387-Q1724-source42-20261201/MANIFEST.json`, SHA-256 `dccb7a1d20e80a0716a0a01334470e6e20d32cb094c84e87cf324e4cfb469c76`, and both members of the literal/function recheck supplement, SHA-256 `e3c03209513ccb36823beb7f894333133aa8a659e905341e5d07c7141d382b94`. Read FREEZE-NOTES, IDENTITY, HANDOVER, both complete diffs and the affected implementation/test contexts and caller/work material. The complete changed shipping scope is properties.rs and comparison.rs, relative to Source41. Their diffs are21529B and86566B respectively. No test function was added.

At the closing custody check, all7109 tracked-content entries, all7109 modes, source355, configuration30 and HLD5 matched the frozen worker packet. Comparison is3765946B/cb4551461a1366487e9da5082f89a93bdf51840e3e152aad6ba8f53d9736289a. Properties is255035B/f3b3b76fbf15ee0ad8a04e097ffd6f27e0a45393e295d7b13ef3093b1071e11b. Progress matches870a87c03b4304521f1fcb4b45aed948cc83c8ad08b685c643a1a3dbb09829bd. Root canonical contract remains356404af080f6fd69ef221371f391758379a797d18d2b01158c1c42fc689a91c. Historical worker plan679d and Source41 comparison43d8 remain distinct epochs.

Citations below use Source42 worker-relative line numbers. Immutable changed-file images are packet AFTER-comparison.rs and AFTER-properties.rs. The cited unchanged table.rs matched the authenticated source355 map.

## Defects

### D1. MetadataOnly row/table routes discard actual control boundary placement

At `crates/rdocx/src/comparison.rs:20524`, graph_table visits every row and its cells, then visits row controls as `(_, _, control)` at line20531. Table-level controls are similarly visited only after every row at line20538. The direct SdtContent::Row arm repeats the same loss at lines20367 and20375. The actual `(cell or row boundary, raw children before)` coordinates are never inspected by this new model channel.

Those coordinates are not incidental storage. The existing typed declarations identify them at `crates/rdocx-oxml/src/table.rs:4189` and line4761. The existing writer uses both operands to select the actual boundary at `table.rs:245`, with cells and rows emitted between their corresponding boundary calls at lines4655 and5293.

Consequently, keeping the same held cells/rows and controls but changing a control's boundary from before a cell/row to after it produces identical new current-model control values and routes: traversal still emits all cells/rows before the separate controls vector. FieldReadonlyModelMetadata::finish marks this observation complete at `crates/rdocx/src/comparison.rs:10847`, and its equality has no remaining placement operand. In particular, the current typed channel cannot detect that change when SOURCE is unavailable, or when captured raw SOURCE is unchanged while the held typed placement changes. Availability of a different channel must not be used to erase this channel's known model ordering duty.

This is a source-proven lost coordinate in the newly selected finite missing-edge implementation, independent of the deferred Q1749 publisher expectation. The approved contract requires normalized control order and real container identity at `.claude/plans/F-X387-design.md:4905`, preserves unexpected position/order changes at line4941 and requires actual container-order discrimination at line5242.

Preserve old graph/getter/Result order and physical coverage. Normalize the new read-only row/table route ordinals from the existing actual boundary/raw-position operands, with an explicit ambiguity/completeness rule. Add a directed current-model-only partner moving an existing row/table control across a real cell/row boundary while keeping its values and other vectors fixed. The new test at `comparison.rs:46493` establishes nested Table/Row/Cell descent and physical-list exclusion, but contains only one cell child and no boundary-placed row/table control, so it cannot discriminate this omission. No runtime result for that prospective partner is claimed.

### D2. New route and node-comparison operations are absent from the complete-work units

The new Native composition writes every rebased route link in the loop at `crates/rdocx/src/comparison.rs:13011`, but records only capacity growth there. The added whole-forest root-selection scan at line13035 likewise executes parent tests for all nodes without observing any source-route step. Counts from the earlier node-composition loop or lower source emitter do not measure these distinct later executions. Root selection can return None at line13047 after this unobserved scan, so this also affects genuine failed-prefix observation.

The new node comparison has the same issue. FieldReadonlyMetadataNode derives PartialEq at `comparison.rs:12682`. FieldReadonlySourceControl::eq increments policy_visits once at line12700, then performs entire piece and node-vector comparisons at lines12702 and12703 without per-node/value visit observation. Growing a metadata subtree adds actual selected node/value comparisons without adding their required semantic visit count. This is not a request to count Rust string comparison bytes, HashMap internals or CPU instructions.

The selected units require actual association writes/visits and metadata node/value comparison/staging visits at `.claude/plans/F-X387-design.md:5094`, line5096 and line5097, with actual Native source-batch/parent/child/order/link steps specifically required at line5231. The implementation currently cannot claim that complete vector for these operations.

Observe these actual operations where reached, preserving comparison short-circuiting, old Results and measurement-only overflow behavior. Do not replay comparisons, scans or qualification to measure them. Extend the existing work discriminator with source-derived route-link/root-scan and metadata-node comparison partners, including an early mismatch/refusal prefix. The current independent G+P sum assertions at `comparison.rs:47557` check additivity of the instrumented totals, which is useful, but both baselines omit the same operations and cannot prove this unit coverage by themselves. Preserve those sum assertions and original old94 meanings.

## Other affected requirements assessed

No additional defect or smell was established in the inspected partial scope:

- The lower public sidecar and same-walk forest are separate from Piece, ModeledValue and old permission lists. The lower additions occur after the old parser/decode Results, retain opaque handling and emit metadata-node association during the existing alternate emitter. Actual source-node names, ancestry and control links are owned alongside the original facts. The17-node/two-link/opaque-boundary assertions exercise real same-walk input rather than fabricated Source.
- The three successful lower batch calls immediately transfer new observation work before later old reads. Simple shell and copied Run batches retain explicit actual copy/insertion/deletion operands. Canonical source routes derive from that source forest, not a borrowed typed route or physical qualifier. Missing/duplicate composition declines availability rather than installing an empty channel or inventing a Source receipt.
- MetadataOnly bypasses accepted-run probes, graph_runs, Field getters and relationship production. The old ExistingGraph paths retain their substantive old consumers and order. The new read-only values do not populate physical controls, runs or run_paths. The new model-only test explicitly checks this exclusion. D1 limits its normalization completeness.
- The independent source and current-model channels attach through actual Field keys and prepared-child alias correspondence. Guard cloning observes new Arc copies, alias moves are moves, and equality preserves the old guard checks before comparing corresponding available channels. One missing channel does not automatically compare unequal or suppress another complete channel's contradiction.
- Checked new numeric updates release the TLS borrow before recursion and substantive comparison. New lower invalid and measurement overflow remain observation flags rather than product budget/permission changes. Old94 fields remain present and their actual containing-size expressions are retained, with new work separately represented. D2 limits claims of complete new-operation measurement.
- Existing c0/c1 literals and original strict guard inequalities remain. New source-only assertions distinguish transparent Run fragmentation from hyperlink ancestry and known attribute-free metadata identity, including normalized paired/empty syntax. These are source-backed static discriminators, not qualified public Field success. Existing work tests retain independent G/P acquisition and separately identified channel-attachment Arc copies.

## Qualification and explicit debt

The known Q1749 source-lineage/publisher expectation, both-None/equal-piece/nested transport and combined rollback are unapplied and excluded from new incremental defects. This partial epoch does not close public metadata-retention acceptance. HLD implementation, complete changed-contract tests, strict LOCAL/lifecycle, full working, scoped and final gates remain due. Neither the unchanged historical Source41 results nor static rustfmt checks qualify this source's compiler or runtime behavior. No current Source42 execution outcome was supplied before this report ended.

Defects: **2**. Smells: **0**. Nitpicks: **0**.

Only this review was written. The pass ends and returns control to Root.
