# F-X387 Source101 tests-only applied microscope pass 36

Disposition: 0 new defects, 0 smells, 0 nitpicks in the bounded Source101 test change. This is not a clean production disposition. Source100 applied35 D4, registered by INT as Q2142, persists unchanged and is the explicit intended RED target of the new key-work test.

## Scope and authentication

Read the sealed Source101 HANDOVER and authenticated all 24 manifest members. HANDOVER is 10086 bytes, SHA-256 `ae0fa97d3a80e3a758072f845c1c05c5b5a0852df47cfaab172525c1342f2ea7`. Manifest SHA-256 is `c24ce9cba2055c34df6de31770defed93bc1dbd13c30963fe469db8187b2c4ee`. Frozen comparison.FINAL.rs is 4308355 bytes, SHA-256 `ca577eaa2cdb9eb223e8d293618c649eb06077de6e824e8ac58476f67e12328a`.

I independently compared the complete 2055259-byte production prefix against the packet's Source100 comparison.BEFORE. It is byte-exact, SHA-256 `05e05291e4f48efe3f054a8b9615d17447805174b63c1ee09be2b3597581aeb8`. The two tracked inventories each contain 7109 paths and differ only at crates/rdocx/src/comparison.rs. Independently removing the two explicitly corrected Source100 functions and the four new Source101 functions leaves byte-exact complete remainders. Thus the whole original issue425, all other old tests and global Eq remain unchanged. The scratch formatter's incidental production reflow is not present in FINAL.

Audit source below is only `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs`. I read no mutable product source, target or execution/controller outputs. Compiler, runtime, actual RED and GREEN are not observed or inferred.

## Corrected Source100 tests

The deep/reversible test now imports its actual parent helpers at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:75979`. Its independent Complex fixture uses exactly TIME and selects a self-closing begin for absent data, retaining the one-child paired begin for real present data at line 76001. The metadata bucket-presence test imports its parent helpers at line 76088. These changes address the source defects recorded as applied35 D1 through D3, Q2139 through Q2141. They preserve the old assertions and strict inventory contract. Source inspection closes these specific authored-source issues, while compilation and outcomes remain pending.

## Four directed selectors

The journal test at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:76146` obtains witnesses through actual compare_body and Metadata publication, requires two real child changes and four actual revision IDs, resolves the actual candidate, and requires successful whole validate_field_conversion_role equality before testing refusals. It does not construct a successful witness or Source authority by hand. The later owner is either a separate actual body root or an actual VML textbox host.

Its independent refusal contrasts exercise a later parent budget, an unclaimed child's changed opaque source, missing later input metadata and earlier Eq priority over a later budget. They assert exact old error text, semantic/coarse-record restoration and complete debug field/observation restoration. Missing, present-empty and retained-nonempty bucket states are clearly private bookkeeping variants after a genuine baseline. They do not purport to be independently produced public Source states. This distinguishes concrete inverse coverage from an admission waiver.

The Replace/Remove selector at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:76413` starts with a real owning metadata record, selects the existing helper's actual successful branch, then requires exact map and observation-index restoration after owned undo. It includes removal of the last record and restoration of its bucket. Together with the corrected existing Insert test, this covers the three substantive undo alternatives without replacing the real journal failure controls.

The projection selector at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:76461` independently parses Simple and Complex children under a real SDT. Both disjoint child payloads come from actual successful leaf mapping. It requires real provenance, control and paired-empty-run property atoms and nonempty captured control domains. Projection is compared with the independently parsed Simple baseline using full Eq. Test snapshots are assertion material, not production rollback storage. The expected atom arithmetic is expressed from independently retained original cuts/end positions rather than the returned stage's coordinate receipt.

The same selector asserts the old coordinate epoch before commit and the updated provenance/control/property positions after commit, preserving slots, scalars, source/model facts and unavailable readonly capture. Its absent, duplicate, stale part/stamp/owner, incorrect end, incomplete and overflowed record controls decline atomically with reached failed-prefix checks. The corrupted-domain contrast must fail independent full Eq and restore exact entry state. Missing qualified data cannot stage. The work contrasts require reached check/copy/capacity work and commit visits, while checked-counter overflow invalidates the measurement without changing the semantic projection or inverse result.

Readonly availability is represented truthfully. Active nested begin invalidates the parent's capture, so these genuine nested-parent fixtures require None and an empty atom map. The unchanged direct Complex populated-map prepend control remains the separate positive for map positions versus preserved Some fact indices. No fabricated Some, copied wanted facts or generic coordinate-law waiver was introduced.

## Intended RED and the still-open production defect

The key-work selector at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:76764` reaches the real Insert helper with absent indices and absent versus occupied-empty bucket states. None and Some must produce the same actual semantic output. None retains zero new accounting. The fixture has no saved observation indices or nonempty record payload that could supply unrelated copied-byte credit.

At `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:76813`, an independent same-constructor actual owned key supplies its real length and capacity. The assertions at lines 76817 and 76822 separate candidate-key exposure from actual record Vec capacity growth. Occupied lookup still constructs its candidate before selecting the retained map key. There is no BTree node-size estimate, consumed-byte credit, flat charge or new work unit.

The frozen production remains exactly Source100 at `.claude/scratch/F-X387-Source101-parent-coverage-20261202/comparison.FINAL.rs:12839`: entry("field".into()) does not measure that owned candidate's payload/capacity. The newly authored first copied-byte assertion therefore targets the known missing accounting, not an accidental newly introduced test failure. This report does not claim it has run or that the following occupied case has executed. Genuine RED must be retained before any bounded production fix, followed by actual GREEN across the complete selector. Q2142 is not closed by this tests-only pass.

## Qualification boundary and counts

The six selected test functions have been source-reviewed. Actual type readiness, execution of the directed tests, current affected Native controls and the complete original issue425 body remain required. No historical PASS is promoted into a fresh Source101 outcome. No compiler, runtime, executable or target action was performed. No production, plan, scratch or progress file was changed by this audit.

- New defects in Source101 test changes: 0.
- Smells: 0.
- Nitpicks: 0.
- Existing known production defect still open: applied35 D4, Q2142.

The review ends here and returns execution and remediation authority to INT.
