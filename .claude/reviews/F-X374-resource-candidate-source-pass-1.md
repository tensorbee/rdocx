# F-X374 resource candidate source pass 1

Review END. Defects: 2. Smells: 0. Nits: 0.

## Scope and independence

This is the complete unapplied ten-file candidate preflight against canonical plan SHA-256 `75358ca45113a8d2378cc3bb8a13acf0b42a4b87b5c7bc713a880fb01f13c49f`. I authored earlier prose and marker preparation, but none of this Rust candidate. This pass does not approve my earlier test designs or confer microscope, compilation, Native or LOCAL credit.

Authenticated all 44 members of `.claude/scratch/F-X374-resource-candidate1-20261130/MANIFEST.json`, SHA-256 `bdf958e05a1270cbc75434399bf1bc935af583f33b79d3dc135b10e61ada7b20`, and HANDOVER SHA-256 `a56770f4f937ad5aefa3ed8d04b10d3601df299875aa3394eb49f0864902589a`. Independently reconstructed all ten reverse deltas to their exact beforeimages and checked the live ten files still match those beforeimages. The candidate contains 5893 added and 1770 removed lines. Its projected source355 identity is `669b2373cdb9f0f204e05ff2e0fcc638f9ee0dabc210803e8642316e6fbcc54f`. The packet's full membership maps were authenticated as payloads, not independently rehashed across every live tracked file in this review.

All candidate citations below refer to immutable packet afterimages. The 28 added controls are prospective, uncompiled and unrun. Pinned rustfmt success is not type or semantic qualification.

## Defects

### D1. Drawing geometry is charged against the existing capture-byte allowance

`.claude/scratch/F-X374-resource-candidate1-20261130/AFTER/document.rs:4834` computes the memory size of an event tuple and line 4835 passes that size to `work.capture`. The transformed piece vector similarly passes range-tuple storage bytes to `work.capture` at `AFTER/document.rs:4867`. These are geometry allocations, not captured XML or binding/record bytes. They are reached by the actual drawing reader at `AFTER/drawing.rs:2003`.

This changes enforcement, not merely observation. `AFTER/document.rs:3552` subtracts `capture` demand from `capture_remaining` and latches the old capture cause on exhaustion. The approved contract explicitly separates link/region geometry and storage capacities from XML-byte quota enforcement at `.claude/plans/F-X374-design.md:857`. An otherwise old-successful owner can therefore acquire a new refusal based on tuple cardinality and Rust representation size.

Keep checked geometry planning, reservation and actual capacity observation, while charging only real demand belonging to the old capture domain. Add a discriminating drawing partner with genuine bounded ownership and many small events, preserving the old error ordering. No actual exhaustion or runtime failure is claimed by this source finding.

### D2. Admission capacities are missing on real allocations and disappear on old-error exits

The new admission pass allocates namespace keys, prior-value undo entries and binding-map entries at `.claude/scratch/F-X374-resource-candidate1-20261130/AFTER/document.rs:4266`, creates regions at `AFTER/document.rs:11462`, and pushes the scope/undo stack at `AFTER/document.rs:11496`. Its checked `capacity` helper at `AFTER/document.rs:3526` only computes requested bytes. It does not measure the resulting allocations. The admission never updates `binding_capacity_bytes`, whose only other document references are its declaration at `AFTER/document.rs:3425` and child forwarding at `AFTER/document.rs:3793`. Namespace map, undo and stack actual capacities consequently remain unobserved.

URI, link and region capacity observations are also deferred until the successful admission tail at `AFTER/document.rs:12124`. Actual URI/link growth occurs earlier at `AFTER/document.rs:4346` and `AFTER/document.rs:4372`. An old error such as the reserved namespace rejection at `AFTER/document.rs:11542` returns after the new RAW event handling at `AFTER/document.rs:11433`, bypassing that tail. Allocations already made for an earlier valid grant or namespace event are then absent from the retained receipt's capacity observations. Preserving and forwarding the receipt does not restore observations never recorded.

The contract requires actual capacities, simultaneous storage and failed-attempt observations, separately from requested sizes, at `.claude/plans/F-X374-design.md:861` and `.claude/plans/F-X374-design.md:863`. Record growth and actual capacity at the allocation sites, or provide complete old-error-preserving snapshots on every exit. Include a real earlier RAW allocation followed by an independently established later old error. Assert the exact old cause and retained capacity observations, without a new quota, fabricated Source or completion-only measurement.

## Remaining examined closure

The complete review included document, text, placeholder, content_control, revision, drawing, table, comments, footnotes and header_footer afterimages, their product/test deltas, caller/owner census and all 28 prospective controls. No further defect was established in these areas:

- Coupled remaining-work ownership through full paragraph, template, formatting, note, header/footer, row, replacement and recursive optional-textbox Result boundaries. Pending new failure is published only after the reached old Result, while actual scoped debit survives either outcome.
- Borrowed reader receipts, cached admission, explicit policy-only versus retained delivery, named ordinary unbounded operations, child forwarding and post-verdict publication. No Drop settlement or global registry is introduced.
- Physical RAW facts remain distinct from Field authority and Source correspondence. Reader mismatch and unavailable transform remain explicit. Output copied/generated segments, caller map None and compatible borrowed paths remain separate.
- Exact reserved metadata tag and position discrimination, prior payload allowance, collapsed carriers, private clone detail and unchanged public eight-row protocol. Own lexical MC values, effective URI grants, alias collisions and namespace shadow checks remain represented.
- Original Native/Python obligations are not replaced by lower controls. The candidate keeps public C3 foreign-reference intent rather than manufacturing a definition for 991.

These are source assessments, not demonstrated runtime results. D1 and D2 block clean source preflight. Actual application, compilation, the 28 controls, public Native cards, same-input Python, sensitivities, provider union and final riders remain unqualified where not already separately evidenced. No code, candidate, progress or protocol was changed in this pass.
