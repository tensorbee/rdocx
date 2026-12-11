# F394 sorted numeric lookup contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

The finite sorted-Vec proposal is coherent with revision10's successful scalar-fact contract. It does not close broader receipt lookup, B3, latency or memory qualification.

## Scope and independence

Root authored this proposal. I did not author it. My adjacent F394 fixture/metadata work and F352/F355 design work are not independently certified here. I read the ordinary-resumption HANDOVER, current progress continuation, revision10's relevant selected contracts and the new sole-plan section at `.claude/plans/F-X394-design.md:2783`. Ordinary scalar parser source was read statically. No source, plan, scratch, status or runtime changed. No script, controller, process record, target, held tree or stopped alias experiment was accessed. Only this report was written.

## Assessment

Strictly increasing unique raw UTF-8 keys make direct binary search appropriate for both the immutable offered bag and the invocation-local pending bag. Distinct lexemes remain distinct even when they compute the same i32. The proposal changes neither the numeric grammar nor the key domain. Sources: `.claude/plans/F-X394-design.md:1418`, `.claude/plans/F-X394-design.md:2787` and `.claude/plans/F-X394-design.md:2791`.

The lookup remains at the actual qualified tab-position decode expression. Existing namespace selection, attribute iteration and UTF-8 conversion occur first. A hit replaces only a previously successful calculation. A miss invokes the original helper once at that reached expression, preserving later attributes and errors. This is not tab acceptance or source-occurrence memoization. Sources: `crates/rdocx-oxml/src/borders.rs:644`, `crates/rdocx-oxml/src/borders.rs:650`, `crates/rdocx-oxml/src/borders.rs:661`, `.claude/plans/F-X394-design.md:1432` and `.claude/plans/F-X394-design.md:2789`.

The private empty initializer and successful whole-document return remain unchanged. Pending receives only actual reached successful results, and failed parses do not return it. Keeping offered immutable and replacing it with the returned pending bag preserves the selected loss of unused prior keys. Sorted uniqueness is an obligation on every populated producer, not a property retroactively established by historical unsorted prototypes. Sources: `.claude/plans/F-X394-design.md:1452`, `.claude/plans/F-X394-design.md:1493` and `.claude/plans/F-X394-design.md:2791`.

Fallible Vec/String growth before copying a new key is consistent with optional metadata decline. Decline omits that cache entry and preserves the current successful numeric result, without introducing an input error, retry or parser replay. Inserting into sufficient Vec capacity shifts owned String/i32 entries without cloning their key buffers. Actual growth, key copies, shifts, capacities and declined insertions remain implementation costs. Source: `.claude/plans/F-X394-design.md:2789`.

The stated lookup bound counts key comparisons and explicitly retains their compared-byte cost. The descending-key insertion bound J*(J-1)/2 correctly describes existing-entry shifts for J successful new insertions. It is not a bound on all allocator movement or complete parse work. The proposal acknowledges potentially quadratic insertion, simultaneous offered/pending storage and long raw keys, rather than claiming a performance result. Long zero-prefixed accepted keys are a real consideration because the numeric parser validates digits and trims leading zeroes before its significant-digit range check. Sources: `.claude/plans/F-X394-design.md:2793` and `crates/rdocx-oxml/src/properties.rs:562` through line573.

Public signatures, Native forwarding, nested-reader exclusions, complete transaction/emitter obligations and original consumer qualification remain unchanged. This does not solve SaveBlockFactReceipts full-key search or establish an executed latency/RSS improvement. Sources: `.claude/plans/F-X394-design.md:2785` and `.claude/plans/F-X394-design.md:2795`.

## Findings

No defects, smells or nitpicks found in this finite contract. Source/type/strict/runtime qualification and full acceptance remain pending.
