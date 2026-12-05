# F408 WIP2 producer-chain microscope pass 1

Defects: 3. Smells: 0. Nitpicks: 0.

Independent source audit of the ended WIP2 Q2454/Q2478 epoch. Read HANDOVER first and authenticated all 73 PROJECT manifest members against manifest SHA-256 `3ba9cb35caf202fcf40678b18c4002d58ec1ebd4171a56afb1fff7138eef35e7`. Reviewed the complete changed namespace, section, border and inactive-caller chain, the added controls and HLD04. Prior clean namespace-allocation and border-prefix contract assessments supply unchanged intent, not implementation qualification.

All source citations below refer to immutable files beneath `.claude/scratch/F-X408-CHECKPOINT-WIP2-Q2454-Q2478-20261205/SOURCE/`. Plan citations refer to that packet's `ROOT-OPERATIVE-PLAN.md`. No moving worker, target, binary or runtime was inspected. Only this review file was written.

## D1. Baseline section-leaf pass refers to an unbound required vector

At `crates/rdocx-oxml/src/document.rs:12523`, the successful decoded tuple discards its last member with `_`. The immediately following statements call `required.capacity()`, `required.try_reserve(...)` and `required.capacity()` at `document.rs:12525`, `document.rs:12526` and `document.rs:12527`. There is no `required` binding in this scope. The output pass's later `mut required` binding is in a separate loop and cannot supply it.

This is a source-level compile blocker. Bind the actual decoded requirement vector at its real owner, or place the checked reserve at its actual producer if that is the intended operation. Preserve successful capacity accounting, sticky invalid and existing error order. A dummy replacement vector would not close the ownership obligation.

## D2. Three ordinary Styles consumers still call the former five-argument helper

`crates/rdocx-oxml/src/text.rs:31835` now defines `record_external_bindings_used` with six arguments, including the optional section-owned work loan at `text.rs:31841`. The actual ordinary Styles validation calls at `crates/rdocx-oxml/src/properties.rs:1241`, `properties.rs:1263` and `properties.rs:1276` still pass only the former five arguments. Their neighboring namespace-declaration calls were migrated, but these three calls were not.

This is another source-level compile blocker and a concrete gap in the changed helper's caller closure. These consumers are outside selected section work and require the inactive argument while preserving their existing semantic validation, Reader order and Result behavior. Include them in the actual caller census rather than treating the two text and three document calls as complete.

## D3. Successful namespace temporary ownership remains outside section accounting

`crates/rdocx-oxml/src/document.rs:12208` calls `property_scalar_prefixes`, then accounts only the returned Vec and its returned String buffers at `document.rs:12217` onward. The actual producer at `crates/rdocx-oxml/src/numbering.rs:657` first builds a separate Vec of owned encoded bindings and Word aliases at `numbering.rs:659` and `numbering.rs:661`. At `numbering.rs:664`, `word_prefixes_at(...).into_owned()` creates the returned owned collection. With nonempty supplied bindings and no local declarations, the borrowed Cow is cloned into the return value, and the initial Vec and Strings are dropped before the caller can observe them. Only the second collection is billed.

This omission is reachable on valid selected retained leaves with a nonempty namespace frame. It does not depend on an allocator failure or a malformed decoder suffix. The initial successful application-owned allocations are neither reported nor marked unavailable. With local declarations, `word_prefixes_at` also clones inherited storage at `numbering.rs:693` and owns declaration strings at `numbering.rs:699`. The selected descendant calls at `document.rs:12543`, `document.rs:12635` and `document.rs:12659` do not account their Cow-owned buffers at all. A valid retained column child with a local Word alias reaches those paths.

The adopted contract explicitly includes successful namespace and scope table ownership before later failure in `ROOT-OPERATIVE-PLAN.md:329`. Its dependency-internal failed-temporary exception does not qualify these completed application-owned allocations as zero. A healthy section can therefore retain an incomplete initialized/capacity receipt even after the declaration helper itself has been observed correctly.

Close this at the actual allocation producers and selected consumers, with real completed-capacity and failed-prefix handback, while keeping ordinary None allocations, grammar, Results and Source authority unchanged. Charging a guessed multiple of the returned capacity would not measure the dropped intermediate buffers. Reconcile any additional substantive producer scope explicitly before implementation. The existing tests of declaration-vector capacities do not exercise or establish complete scalar-prefix and descendant Cow accounting.

## Remaining assessment and evidence limits

The changed raw declaration helper observes completed owned value, prefix and descriptor allocation at their actual seats. The selected external-binding helper distinguishes semantic failure from optional allocation failure. The section failed-table ticket retains actual decoded placement when available and refuses unrepresented output without emitting its private envelope. The border change uses a real selected Publication prefix, with ordinary callers inactive and owned started-edge snapshots separated from opaque source XML. These mechanisms were inspected as source and do not erase D1 through D3.

The six added controls cover declaration successful-prefix failure, scalar overflow, read-pair retention failure, section failure placement and alias-qualified descendant publication. The prior roster and mechanical private caller adjustments were inspected. All 21 current selectors remain uncompiled and unrun for this epoch. No compiler outcome, runtime success, resource acceptance, full F408 approval or final input/harness qualification is awarded.

Remediation must preserve the full frozen source and all whole controls, fix the actual private caller and allocation owners, and return for affected independent assessment before Root's scoped compilation and whole-case gate. Review phase ENDED.
