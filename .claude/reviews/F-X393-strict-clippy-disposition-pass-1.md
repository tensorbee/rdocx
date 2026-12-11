# F-X393 strict Clippy disposition pass 1

Independent bounded source/design review of the failed strict gate. No compiler, test, helper, controller, historical artifact or measurement was executed. No source, test, lint attribute or plan was changed.

Verdict: 3 gate-blocking defects, 0 structural smells, 0 nitpicks. These correspond to reserved Q873/Q874/Q875. No additional product logic defect is established. The smallest recommended correction retains the approved inline carrier and reconciles its one size lint explicitly, with mechanical test-scope and initializer corrections.

## Authenticated failure

Authenticated all nine ordinary members of worker `.claude/scratch/F-X393-final-scoped1`, manifest `81ac0fb4a476862ca7048396122fb10f6230fea3dae817fd4012c36d6adbdecd`. Actual command is scoped rdocx Clippy with all-targets, all-features, locked/offline/jobs2 and -D warnings. It exits101 after72.53 seconds. Five compiler-message emissions represent four unique primary locations: large_enum_variant1670 twice, drop_non_drop6297/7090 and field_reassign_with_default7304. Stderr separately records one library error and four library-test errors.

The ended source guard retains all seven baseline pins, including template4157272b and Document096b4f31. Subsequent format/prose/adapter/diff, fresh baseline library and restoration-control stages did not run. This is a failed lint gate, not semantic RED or a qualified baseline executable.

## D1, reconcile the intentional inline carrier with its specific size lint

Frozen worker `crates/rdocx/src/template.rs:1670`, `:1671`, `:1672`. Approved ownership contract `.claude/plans/F-X393-design.md:44` through `:70`. Existing Native precedent `crates/rdocx/src/document.rs:9804` through `:9812`.

Clippy reports the Scoped variant contains at least504 bytes, Unscoped at least24 bytes and the enum at least504 bytes. Those are the actual supplied diagnostic facts. No old-versus-new measured layout comparison, stack bound, allocation bound or timing result is supplied by this packet.

The claim-Base carrier at template1670 was a struct with both raw Vec and Option<ScopedWordSource>. It already stored a Source inline when present. The repair deliberately replaces simultaneous carriers with two real ownership alternatives. The current Source is a concrete operation-produced value, containing bytes, correspondence and associated state at lower `crates/rdocx-oxml/src/document.rs:5749`. This review does not infer exact historical struct size from that source shape.

Boxing the Scoped field would preserve a Source value but add heap allocation and indirection at its carrier construction. A new infallible allocation or a separately fallible allocation/error path is outside this approved no-extra-carrier-allocation mechanism. Making that choice requires its own representation, construction/order/error and performance rationale. The size lint alone is not such evidence. No Box, new allocation, checked-allocation API, producer change or quota adjustment should be introduced automatically to silence it.

Other syntactic evasions are worse: restoring raw plus optional Source weakens the exclusive representation, wrapping an unrelated standard enum hides its meaning, and padding the raw variant wastes storage. A forwarding wrapper or unrelated abstraction adds no policy. None is the smallest correction.

Recommend retaining exactly the current two inline variants and placing one justified `#[expect(clippy::large_enum_variant, reason = "...")]` on this enum alone. The reason should state that the operation-produced Source stays inline to avoid adding per-replay heap allocation while its bytes and correspondence move together. Keep the attribute attached to this concrete enum, with no crate/module allowance, warnings suppression or unrelated lint exception. Actual strict Clippy on the pinned toolchain must validate the expectation and the rest of the gate. An unsupported or unfulfilled expectation remains a failed result for Root disposition, not permission for automatic broader suppression.

The closest existing precedent is CommentParagraphStorage: its local large-enum allowance explicitly retains the actual parsed value inline rather than adding a wrapper allocation. The repository also has local model/CLI precedents, but a CLI value parsed once is not a cost model for repeated replay values. Large inline values can still have real movement/vector-storage costs. This recommendation preserves the selected representation contract and avoids a new allocation, without claiming those costs are zero or that one layout is measured faster.

Root should record this specific representation/lint decision in the sole plan before remediation. It is a justified choice of inline storage, not a waiver of strict Clippy or evidence that the gate passes. No public type, signature, Source identity, method behavior or producer position changes.

## D2, end borrowed parser tuples with lexical scope

Frozen worker `crates/rdocx/src/template.rs:6297` and `:7090`.

Both tests explicitly drop an Option containing borrowed operation/source references. The tuple has no Drop implementation. These calls intend to delimit the temporary parser borrow, rather than run cleanup. They therefore trigger drop_non_drop under the required strict test lint.

Recommend lexical blocks that create the same scoped tuple, call the same parser and return the same parsed value. In R1, keep the parse_ok log and existing expect inside that block in their current order. In the overlap test, keep its existing parser unwrap. End the block before the same evaluation call. Preserve current-source pointer/byte snapshots, all observation-window boundaries, program fixtures, negative corruption, error assertions and caller-state checks. Do not add a helper, closure, explicit cleanup mechanism, new Source, lifetime extension or lint exception.

This expresses the existing intended borrow boundary directly. Compilation still has to prove the returned parsed value and later mutable evaluation borrow remain valid. No successful compilation or runtime outcome is inferred from this source recommendation.

## D3, construct the glossary body with its intended section state

Frozen worker `crates/rdocx/src/template.rs:7303` through `:7304`.

The glossary test constructs CT_Body::default and immediately changes sect_pr to None. Recommend the same mutable CT_Body value with sect_pr: None in the struct initializer and the remaining fields taken from CT_Body::default. Retain the later paragraph/opaque-child insertion, glossary name/category/gallery, public routes, formatter exclusions, exact byte comparisons and reopen predicates. Do not remove the None requirement or change the fixture to avoid the lint.

This is an initializer correction, not a new publication or section policy. The existing default constructor remains the source for every other field. Actual resulting bytes and behavior still require the affected test run.

## Required normal remediation and checks

Freeze the exact attribute/comment and two lexical-scope plus initializer edits with complete inverses. An affected independent source assessment should confirm that production behavior and all producer/observer calls are unchanged, and that test assertions, inputs, logs and windows are preserved. Existing mutation results retain only their true source applicability. No broad mutation rerun is required solely by an identical-behavior lint annotation, but changed semantic code would invalidate affected evidence.

Rerun the required strict all-targets/all-features Clippy and the dependent noncompiling checks after Root adopts the decision. A fresh default-profile baseline artifact remains necessary after mutant builds. Include the actual affected R1, `replay_actual_child_overlap_refuses_before_publication` and `replay_glossary_entry_keeps_actual_part_and_opaque_body` bodies. The latter two are changed tests and are additions to the previously proposed five restoration controls. Keep the chosen R2, namespace-failure, related callback and final-reopen controls as applicable. Do not rerun an unaffected long whole control merely for metadata.

The failed nine-member packet remains immutable. Passing lint, test or full microscope outcomes are not granted here. Q865 historical final debt, four held mutation classes, survivor limits, scoped completion and all integrated final gates remain explicit. No boxing, suppression, code edit, runtime grant or LOCAL acceptance was performed by this review. End of disposition.
