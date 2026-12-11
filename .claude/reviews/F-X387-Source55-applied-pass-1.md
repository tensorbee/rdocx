# F-X387 Source55 applied review, pass 1

Verdict: 2 defects, 0 smells, 0 nitpicks. Q1807 and Q1809 remain open. This is an independent affected implementation review, not full working or LOCAL qualification. I authored earlier metadata design prose, but none of the Q1795 Rust or tests reviewed here.

## Bound source and evidence

The reviewed immutable image is `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs`, SHA-256 `a6b2387c628c3765a2b0521a8b389ec5033fcb2e5831b468de0923731ae9ff77`, 3969230 bytes. All 30 packet members authenticate against manifest `27a3933d69a3cd8306a5c09979a4c8f525e210b8f29ddf64b3b0e488971c598a`. Current worker source, progress, all 7109 tracked hashes and modes match the frozen packet. Only comparison changes from Source54. The other 7108 files, lower source, configuration 30 and HLD 5 are preserved. All 286 unaffected whole test functions authenticate byte for byte. The original fragment and work assertions remain present around their added controls.

The operative canonical plan is `bf42839acb1be91830c4b8955a212f7daabd353398bd225e643ba24701b4d31d`. The historical worker plan is not substituted for that contract. All implementation citations below refer to that immutable image.

Both compiler receipt manifests authenticate. CHECK1 actually ended 101. CHECK2 actually ended 0 with unchanged guards and the exact reviewed source. Its stderr retains the existing unused `key` warning. CHECK2 explicitly records `semantic_tests: false` at `.claude/scratch/F-X387-Source55-CHECK2-20261201/END.json:7`. No Source55 body outcome or runtime RED is claimed.

## Defects

### D1. Q1807: the root end marker discards a supported packed zero-width Run

At `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:16830`, `root_end` invalidates the entire new observation whenever the current Run already has a zero-width text observation or properties, then clears its Run state. The root Field end event calls this at `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:18913`, before the enclosing physical Run closes. Consequently a single physical Run containing begin, instruction, separator, empty text, rPr and end cannot retain the pending cached-window fact through its actual Run close.

This is the exact authored `packed_zero` geometry at `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:50538`. Its empty text and properties set the state rejected by `root_end`, so the later `readonly_boundaries.as_ref().unwrap()` at `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:50546` cannot obtain the promised observation from that state transition. This is a static contradiction in the implementation and its new positive control, not an executed failure. The supported same-Run overlap requires preserving cached observations until their actual physical Run closes. Dedicated marker-only Runs must remain excluded without discarding a Run that also contains genuine cached zero-width source events.

### D2. Q1809: an unrelated instruction Run can disable a known cached-window observation

The reused attribute loop sends every Word Run's attributes to the new capture, even while the result phase is inactive: `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:18200` restricts text attributes with `active`, but does not restrict Run attributes. `attribute` at `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:16761` permanently invalidates the entire capture for an unsupported Run attribute. Thus an opaque attribute on a separate begin or instruction-only Run before the cached window disables the channel for later ordinary, independently known empty result Runs.

The approved eligibility domain is the actual cached window, specified at `.claude/plans/F-X387-design.md:9187`. An identical preserved instruction prefix on both inputs must not erase the known absence/presence distinction of their otherwise supported result windows. Losing both optional observations restores the old legacy fallback that this channel is intended to supplement. No new Source permission follows from retaining that distinction.

The repair must preserve pre-separator attributes of a physical Run that later overlaps the cached window. The packed unknown-attribute negative at `.claude/scratch/F-X387-Q1795-source55-20261201/AFTER-comparison.rs:50553` requires that behavior. It must distinguish that same-Run case from an unrelated instruction-only Run, rather than ignoring all early attributes or globally poisoning later Runs. No runtime witness for this separate case has been executed in this pass.

## Remaining affected review

The complete changed functions and both changed test carriers were examined. The source stamp is captured at the actual occurrence creator and copied through existing clone paths. A matching stamp does not replace ownership, role, story, interval or current-model qualification. Stale or foreign evidence does not acquire editing authority. Raw display None/incomplete, genuine typed completion, the existing legacy fallback, and independent source/model control channels remain separate.

The new facts and dense atom association are non-value observations. Expected facts are staged alongside existing display state and installed after the old policy checks. The staged mapping checks uniqueness and correspondence without admitting raw physical targets. No new parser, Field getter, Source lease, allowance or production receipt is introduced by this increment. The affected fallible paths retain the old reader and policy Result order.

Actual allocation capacities, retained string payloads, stamp hashing and fixed copies, clone paths, failure-prefix observations, reset/read sites and the existing 108-field schema were reviewed. The original 15 acquisition and 13 readonly vector controls remain, with added independent G/P and retained-capacity terms. These are authored assertions, not current runtime proof of the complete work contract. No additional concrete work, borrow, alias, atomic-install or caller defect was established in this affected review.

The original strict inequalities, reverse direction and public tails remain unchanged. Source55 semantic controls, full lifecycle/resource qualification, INPUT, Q1709, HLD implementation, sensitivities, scoped verification, full working review and provider LOCAL completion remain pending. Historical Source54 outcomes do not qualify the changed Source55 state machine.

Smells: 0. Nitpicks: 0. End of review. No remediation was performed.
