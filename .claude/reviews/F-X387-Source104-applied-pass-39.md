# F-X387 Source104 applied microscope pass 39

Disposition: 0 defects, 0 smells, 0 nitpicks. The bounded source change closes applied38 D1, Q2158. Actual compilation and affected parent qualification remain required. This is not a parent GREEN or LOCAL verdict.

## Authentication and exact preservation

Read sealed HANDOVER first, 2902 bytes, SHA-256 `2caf602da54118811c4a17ea0c9dc42169bb074a12a2749341015527a1c1a5b4`. All 24 members of its members-array manifest authenticate. Manifest SHA-256 is `1eb211189ff19a8edfbc1ef1ebccaba047b661b798d293a22b1a0f8d218bf8b1`.

Frozen final comparison is 4337930 bytes, SHA-256 `10a42692bbaa00760255590c59cdf1d271125b098c4f1d30990a5fa5f058b1bc`. Progress is 376279 bytes, SHA-256 `98fe797586f1595e629a18739a5c8e2891d814740613c4792e1729141e5be2b4`. Canonical remains the adopted Source103 entry `d380d004a6fc9e18a1f0bb95d26c499195dee48748c169a68140064186b90c16`.

Independently replacing the one exact NEW block with OLD recovers the COMPLETE Source103 file, 4337814 bytes, SHA-256 `2b881219b5440615b218f44fd0230be048e06a762b32ac2728df35b655a52eaa`. Forward replacement also reproduces complete Source104. The net source delta is 116 bytes. Both 7109-path maps differ only at crates/rdocx/src/comparison.rs. Production, every other function, fixture, assertion, literal, expected2 count and the ten-selector roster remain exact. Config/HLD/source inventory and index closure are retained.

## Borrow repair

At `.claude/scratch/F-X387-Source104-test-borrow-20261202/comparison.FINAL.rs:77096`, the existing coordinate test wraps its one call in a local block and binds `actual_item = &mut actual.0[0]` once. The call then takes the mutable Field from actual_item.fields and immutable observations from actual_item.field_observations, which are distinct members of that already selected GuardItem. This removes the repeated Vec IndexMut/Index conflict identified in applied38.

The stage is owned and carries no borrowed observation/source lifetime out of the call. It leaves the local block before later actual accesses. No observation, Field, Source or Arc clone was added. The helper receives exactly the same real observation slice, and all arguments, fixture identities and assertions retain their meaning. There is no new Some policy, relaxed source proof or test-expectation change.

## Applicability and counts

Applied38's bounded production lineage assessment remains applicable by the complete inverse proof. This pass does not broaden it into whole-feature acceptance or assert that another positive conjunct succeeds at runtime. Source102's six complete passes and four complete failures keep their actual epoch. No Source103/104 parent GREEN has been observed by this reviewer. All ten whole affected bodies and the original complete issue425 remain qualification obligations.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

No mutable worker, target, controller output, compiler or binary was read or invoked. Only the frozen packet and this review were used. No source, plan, progress or scratch file was changed. Runtime, LOCAL and final obligations remain with INT. END.
