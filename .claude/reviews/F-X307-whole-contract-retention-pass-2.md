# F-X307 affected retention contract review, pass 2

Verdict: 0 defects, 0 smells, 0 nits in the D307-T1/O1 successor and its introduced effects. Both prior findings are closed at source-contract level. This is not implementation approval or runtime qualification.

## Independence and custody

Root authored this successor. I reviewed only its additions against Scope's actual pass 1. I authored an inherited core proposal, so I give that core no fresh independent review credit here. Its prior review remains separately scoped.

Packet: `/private/tmp/s961-f307-whole-contract-retention-closure-2`.

- REPORT SHA-256: `7df58ccc38cd935920772984ee0ddf62cc956855e44064fda5ebf51af1472554`.
- MANIFEST SHA-256: `33e75743255ba34eff169896a032bf045ed99ee32c5c34232071adbe41b75c04`.
- DELTA SHA-256: `3e8acd8d5f5eef0b0409a3bf155c155383cbc4ac48786845ee4a2d2618323595`.
- Preserved pass-1 review SHA-256: `fe0ab5dfa20eac2bb43d5339f0c057eadae5c486a2c00feee5681b3ee02fe364`.

All 11 manifest members and 27 current source pins matched their recorded hashes and lengths during this review. The retained DELTA is exactly the unified difference between preserved predecessor REPORT and current REPORT. No source execution, package parsing, runtime control or compilation occurred.

## D307-T1 closed

The new private helper has an actual source package loan and obtains that package's immutable bound fact before the new reader can capture optional state. It retains the ordinary unbounded reader policy and the same `from_read_package` admission, rather than calling a selector or applying late clearing. See successor `REPORT.md:176-188`, current `crates/oxml-opc/src/package.rs:95-96` and `crates/rpptx/src/lib.rs:4067-4068`.

The actual Shape refresh first writes the complete staged package, then opens its emitted bytes, then runs the second owner inventory. The successor passes the actual staged package at precisely that read and keeps the following geometry and owner validation. See `REPORT.md:190-194` and `crates/rpptx/src/lib.rs:4932-4937`.

The template read inherits the receiver package's fact at the old first read point, ahead of missing-master and theme errors. The actual template remains the existing DEFAULT_TEMPLATE. This covers the common notes creation/import helper without changing later resource copying. See `REPORT.md:196-201` and `crates/rpptx/src/lib.rs:10161-10175`.

Both remaining inherited sites are explicit: no-Parsed reopen uses its actual emitted package after its old writer succeeds, and readback's fallback takes the local saved package fact after write and rewind, returning the same lower package type. Parsed reread remains unchanged. See `REPORT.md:203-211`, `crates/rpptx/src/lib.rs:4317-4326` and `crates/rpptx/src/lib.rs:8145-8155`. Initial public constructors and stored validation remain expressly unqualified, so their unchanged calls are not claimed as omission coverage.

## D307-O1 closed

The lower observer now has a concrete cross-crate tuple. It distinguishes bound/unbound state, row count and capacity, actual inline sizes, checked backing charge and actual per-row borrowed name, capacities, backing identity and strong/weak counts. Unknown charge stays None. Its addresses are census-local allocation joins, not mandatory semantic identity. See `REPORT.md:122-144`.

The lifetime is tied to the actual package. Constructing the diagnostic vector adds only borrowed references and scalars, with no observing Arc or Weak. Native serializes into its existing owned diagnostic record while the actual package borrow is valid, then releases it. The named Document, Parsed, staged, held and clone roots retain separate root-edge attribution. Standalone/PPT observers use the same lower interface. See `REPORT.md:146-167`. This closes the earlier missing result and consumer transport without inventing an owning payload accessor.

The immutable-fact accessor is substantive transport from the actual constructor state. Unbound setup fails qualification. It cannot select a mode, initialize retention, rebind or clear a cache. See `REPORT.md:169-172`. Diagnostic allocation occurs outside deciding intervals, and its costs remain separately identified. There is no new mandatory comparator field or cross-process pointer comparison.

## Boundaries and pending evidence

Actual activation, absence, inherited-read, shared-allocation, lifetime and output controls in `REPORT.md:213` and following remain implementation obligations. No observed outcome is asserted. Full output equivalence, physical allocation/RSS qualification, existing F286 modes and original numerical gates remain pending as required. This review adds no portable allocator-size theorem or approval of inherited cache mechanics.

Review pass ended after this report was written.
