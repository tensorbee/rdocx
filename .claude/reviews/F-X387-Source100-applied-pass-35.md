# F-X387 Source100 applied microscope pass 35

Disposition: 4 defects, 0 smells, 0 nitpicks. Source100 is not clean. This is an independent source audit, not compilation, runtime acceptance, LOCAL qualification or review of the later mutable Source101 candidate.

## Scope and authentication

Reviewed the immutable Source100 packet, its complete repair diff and frozen comparison source against adopted parent repair revisions 1 through 3. HANDOVER is 8803 bytes, SHA-256 `2b77cf898a0c9b75e18433eb7e18680ef60913de19e65a7ace4dcde6a7fd258d`. The members-array manifest has 35 authenticated members and SHA-256 `b7ad19f8083a072ab53361f15348d0728803ac404e309888b2615c45b8a33004`. The frozen final comparison is 4276879 bytes, SHA-256 `80f3bf9f0f2386423a5f6154bbb4215c759401034ec338e583dfdf29354a10a2`. Its operative canonical contract is the entry adopted at `a8dae7e0142aecca996e7770fe5365d63a35553c4c15463e116dd9cee110064f`.

The diagnostic inverse is a separate recorded epoch. The subsequent repair changes only comparison among the 7109 tracked members. The other 7108 source/configuration/HLD paths, index and mode closure remain recorded unchanged. I independently compared the complete original issue425 function and GuardField PartialEq between the diagnostic-removed and final frozen sources. They remain byte-exact, respectively 23502 bytes with SHA-256 `2b370ea2af694784f8e4af883b47f0a2b953a5e6b8adbaa0907fee8d24a20e1b`, and 1403 bytes with SHA-256 `092ac2603c50329afcd874b3497c249214a183236a0d0211b321d27cdeb10f54`.

All source line citations below refer to `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs`. I did not read the concurrently changing product source or treat announced Source101 fixes as closure.

## Defects

### D1. Both new tests omit the import required by their unqualified private helper names

The new test at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:75978` calls `normalized_package` and `TextBoxMarkers` at lines 75982 and 75986, then uses the private map and preparation helpers. The second test at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:76081` repeats the same unqualified names at lines 76087 and 76091. Neither function imports its parent module. The test module's explicit parent import list at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:68074` does not import those names. Sibling functions' local `use super::*` statements do not put them in scope here. `destination_diagnostic_document` itself is a test-module function and is in scope, so that name is not part of this defect.

Add the same test-local import used by the existing neighboring controls, or equivalent explicit imports, to both functions. These are source-level name-resolution defects. No compiler invocation or observed diagnostic is claimed. Root has reserved Q2139 for this finding.

### D2. The new positive Simple and Complex fixtures have different instruction bytes

The Simple fixture uses `w:instr="TIME"`, while the independent Complex fixture uses preserved instrText ` TIME ` at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:75998` and `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:76001`. This test expects a successful leaf inventory handback at lines 76024 through 76036. The existing inventory reads the Simple instruction value without trimming at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:44112` and preserves the Complex instrText content at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:44190`. The leaf mapper requires full independent inventory equality at lines 12495 and 12529. Semantic instruction normalization does not waive that source contract.

Use exactly matching instruction text in this newly authored independent Complex fixture. Keep the inventory and original whole issue425 test unchanged. This is not a reported executed failure. Root has reserved Q2140 for this finding.

### D3. The absent-data positive fixture constructs a paired-empty Complex begin that the inventory refuses

The first data case is the empty string at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:75991`. The unconditional Complex literal at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:76001` therefore produces `<w:fldChar ...></w:fldChar>` with zero direct children. `destination_diagnostic_document` places that authored source into the package at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:75446`. The existing marker inventory permits an empty/self-closing begin, but a paired begin requires exactly one owned data child at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:44001`. The zero-child variant returns the existing unconsumed-source refusal at line 44012. It cannot be the positive absent-data input that the subsequent leaf handback unwrap requires.

Select a self-closing begin for absent data. Retain the paired begin with its one real fldData child for present data, including the self-closing and paired-empty fldData variants. Preserve the current inventory refusal. This is a distinct source-geometry defect from the instruction mismatch and is not an observed runtime failure. Root has reserved Q2141 for this finding.

### D4. The reached Insert undo path does not observe its actual owned map-key allocation

The new `Some` undo path records original bucket presence at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:12838`, then creates an owned `String` with `entry("field".into())` at line 12839. Its nearby accounting observes moved record storage, saved observation indices and record Vec capacity growth at lines 12841 through 12863. It never observes the actual key's payload/capacity. On the absent-bucket branch that key becomes owned map state and may later be dropped by creation undo. The owned candidate is also allocated before entry lookup on the present-bucket branch and is then discarded when the existing key is retained. The new undo record's `present` boolean does not account for that ownership.

The adopted revision 3 explicitly requires newly created key/vector allocation and lifetime work to remain counted even after logical undo at `.claude/plans/F-X387-design.md:11694`. The vector portion is measured, but the key portion is absent. This finding concerns caller-visible actual String ownership, not hidden BTree node allocation or an inferred allocator size. Existing old-path work does not expose this actual key through another operand.

In the selected undo/accounting branch, retain a named actual owned candidate at the same entry seat and observe its real length and capacity whenever undo is Some, before moving it into entry lookup. Count both the absent bucket's retained key and the occupied bucket's temporary candidate. Preserve the ordinary None caller's behavior and the existing metadata Result/error order. Add source-derived missing/present-bucket work and later-refusal contrasts. Do not substitute a flat constant credit or claim logical undo erases reached allocation work.

## Other audited obligations and applicability

The same qualified scan captures private child/parent physical binding and matching start/close coordinates. The successful leaf mapper transports only the actual produced inventory data after its existing metadata Result succeeds. Ancestor projections are prepared together before unchanged root recursive Eq. The shared journal spans roots and host recursion, moves actual old atoms and metadata values, retains original Vec ownership and numerical coordinate plans, and reverses the journal before returning an old refusal. Numerical coordinate commit remains after the fallible walk. Original bucket absence versus present-empty is represented explicitly. I found no additional defect in those mechanisms in this pass. D4 prevents acceptance of their complete work-accounting claim.

Readonly coverage has a concrete availability boundary. `qualify_display` first clears the old facts at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:20957`. Every nested begin while active sets `boundary_capture.valid = false` at line 21944. The new parent-projection boundary row is captured only on that active branch at line 21994. Publication of readonly facts and atom positions requires validity at line 22651. Consequently a genuinely qualified cached-result parent row used by this projection has unavailable readonly facts, for both Simple-parent/Complex-child and Complex nested-result routes. An instruction child before an active result does not supply such a row. A fabricated Some map must not be used to claim parent-projection coverage.

The separate existing direct Complex empty-run control at `.claude/scratch/F-X387-Source100-parent-projection-20261202/comparison.FINAL.rs:75736` remains the genuine populated readonly-position versus fact-value prepend control. That direct route is distinct from active nested-parent projection. The generic staging coordinate law still preserves fact values, and this availability observation grants no relaxation of that law.

The packet openly records unfinished directed coverage at `.claude/scratch/F-X387-Source100-parent-projection-20261202/HANDOVER.md:97`. Later-root/host rollback, all metadata undo branches, disjoint/control cases and reached work/overflow contrasts remain qualification obligations. I have not manufactured a separate finding merely because those tests are assigned to the following coverage batch. The three concrete authored-test defects above are independent of that honest pending coverage.

No Cargo, compiler, runtime, target or executable action was performed. The pinned formatter receipt is source provenance only. Historical lower pass applicability does not replace current affected Native qualification. This review ends with the report and returns remediation and execution authority to the integrator.

## Counts

- Defects: 4.
- Smells: 0.
- Nitpicks: 0.
