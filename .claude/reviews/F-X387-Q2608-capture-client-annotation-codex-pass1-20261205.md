# F-X387 Q2608 maintained capture client, codex pass 1

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Read current repository review guidance, workflow, Root-local progress and the SOURCE3 HANDOVER before assessment. Reviewed immutable Q2608 SOURCE3 against exact SOURCE2, including all seven authenticated manifest members, full forward and inverse, preservation and API input pins. No held or moving source was read.

The sole delta is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2608-CAPTURE-CLIENT-SOURCE3-20261205/positive.rs:221`, adding the explicit usize annotation to the authored opening offset. Removing that exact one annotation independently recovers all21499 SOURCE2 bytes and SHA25634d0a539e60acca8041a38cb567e32de0ed59a69da35c8c44c0c8ee148b32367. SOURCE3 is21506 bytes SHA256e6552a2c52587d76a313588d05554b9dfc7f8a93ea7c6d3bb417be53d48c6795.

The receiver at line222 now has the concrete type required by checked_add with the usize literal opening length. Actual same-reader physical end, authored BOM/plain offsets3/0, literal opening assertion and Range<usize> passed to the existing source-range API are unchanged. The correction supplies type inference only. It does not change coordinate discovery, source authority, reader configuration, callback or work behavior.

Every other source byte is exact, including all original independent readers, semantic/error/position/transcript assertions, callback prefixes, endpoint calls, exhaustive public carrier patterns and all66 work fields. The prior independent SOURCE2 assessment25eda7d0 remains applicable to that unchanged content and current lower/core API. No assertion was weakened and no extra client scenario or runtime child was introduced.

Actual SOURCE2 compile E0689 is a setup failure with BODY unvisited, not semantic evidence. This source assessment does not predict compilation or BODY success and does not qualify current libraries, runtime custody or the controller. Those remain Root-owned separate gates. No product, client, HLD, progress, state or runtime was modified. Only this new review file was written. Review phase ENDED.
