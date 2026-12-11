# F-X395 post-lint source and mutant runner, independent pass 2

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

**Reviewed**: runner3 Q1110 repair, Source1 Q1111-Q1114 corrections and final Source2 Q1115/Q1116 amendment. Runner3 manifest is d8da30025a1b4822cb868efcc9124c932130e27c99683250aa90903a8c935905,25 members. Source1 manifest is11e36b8da91eac745876ca6171c45461d23089b434042cd834913c2b1ee35766,42 members. Source2 manifest is94154d60f43f5b9cc5edad004a3563b37e18b6c1109b61093f94212c4412ccaa,16 members. All83 declared ordinary members independently authenticate by bytes and SHA256.

## Independence and limits

I did not author the F395 product fixes, runner logic or bounded Q1110 fixture. I authored earlier recipe3 metadata and source applicability records. That authorship is disclosed, and this review does not independently recertify the original fault choices or grant mutation credit from those records. Root separately checks the eventual literal/variant bindings.

Read the three exact HANDOVERs first, prior independent pass1, complete runner delta and relevant remaining paths, the actual fixture code/results/raws, both source capsules and current complete26/config7 guards. The earlier Q1109 source closure is consumed at its exact22b90 beforeimage, not reclassified as fresh runtime. Only this report is written. No remediation, source/plan/progress/canonical/status change, Cargo, controller/fixture replay, target/executable access, process query or cleanup occurred.

## Defect D1, Q1117: Source2 moves the joined receiver before its parts borrow ends

`crates/rdocx-layout/src/engine.rs:12582`,:12920,:14480 and:14484, as frozen in `.claude/scratch/F-X395-Q1115-Q1116-engine-source2-20261127/fixed-engine.rs`.

Source2 changes the final branch from a nonmoving is_some check to if let Some(joined) = joined at14480. The actual parts slice was borrowed from joined.as_deref at12920 and is still consumed by the collection loop at14484. Binding Some there moves the contained mutable reference before that borrow's final use. Byte-identical collection bodies do not prove equivalent ownership timing.

This is an actual compile defect. Root's affected strict4 session44125 launched and waited, exiting101. Its retained diagnostic at canonical `.claude/scratch/F-X395-affected-clippy4-20261127/stderr:3` reports E0505 and cites exactly that borrow, move and later use. Both the lib and lib-test fail to compile. No semantic result, final lint pass or native mutation eligibility follows from Source2's formatter/check observations.

### Concrete borrow-safe design recommendation

Keep the current parts borrow through its actual last use. Declare the same existing ranges Vec outside the final conditional, retain the unchanged joined.is_some selection and collection loop, then bind the actual receiver only after the entire conditional:

```rust
let mut ranges = Vec::new();
let (anchored, anchors) = if joined.is_some() {
    // Existing anchored/paint collection and parts loop, unchanged.
    // Push each actual range into the outer ranges Vec.
    (anchored, anchors)
} else {
    // Existing collect_anchored_drawings call and ? unchanged.
};
if let Some(receiver) = joined {
    receiver.anchor_ranges = ranges;
}
```

This sketch names placement only, not a new helper or replacement implementation.

The concrete flow supports that placement. The last parts use is the loop at14484. After the conditional, the function installs result.anchored, paint.anchors and reflow, then returns. None uses the same existing ordinary collect call and performs no receiver assignment. Some retains the same encounter order, source/owner arguments, drawing/paint results and exact ranges payload, moved into the same actual mutable JoinedParagraphLayout. All collection question-mark failures return before assigning anchor_ranges, as before. Tuple movement/destructuring between successful collection and the delayed assignment introduces no fallible operation.

Vec::new creates the empty descriptor without a heap allocation. Moving that existing declaration outside the conditional adds no clone, second collection, helper, allowance or extra heap allocation. It makes the receiver move occur after the parts borrow's last use, matching the earlier post-loop consume seam rather than guessing that an earlier pattern binding is harmless. No new public or Source authority follows.

This is the independent design recommendation after two failed local lint approaches. A distinct Source3 must implement it and obtain an actual affected strict gate plus a fresh independent review. This report implements nothing and does not predict a passed compiler result.

## Q1110 owned-child recovery is closed within its bounded evidence

Runner3 SHA256 is509ec23758507c5d5aac4c5ef0f829b06f0c630abacfd5faa493da19cf24c9b1. Its only logic delta from reviewed runner2 distinguishes child is None from a returned handle, retains the known handle and preserves an earlier first cause if wait also fails. See `.claude/scratch/F-X395-ten-mutant-runner3-20261127/RUNNER.py:112-138`.

A genuine no-handle OSError remains a refused launch. A no-return interruption remains unknown and fail-closed. When Popen returned a child before bookkeeping failed, the handler now falls through to the actual wait on that same handle. An unresolved wait continues to block restoration and lane release. The repair does not discover processes globally or fabricate completion.

The bounded fixture executes the exact existing nested run function and unchanged small helpers with one mock child, not main, Cargo or product source. Its pid observation raises the same KeyboardInterrupt before the metadata update. Actual OLD RED exits1 with zero waits and unknown launch. Actual FIXED GREEN exits0 with exactly one wait on the identical handle, preserved exception identity/detail, final raw facts and POST guard after the wait. Outer and inner raw identities match their actual receipts. These are bounded mock observations only.

The rest of the runner retains authenticated request/recipe inputs, finite10 IDs, actual pinned cleared environment, exclusive intent/raw outputs, pre/post26/config7 guards, build-before-catalogue-before-sole-body order and known-image inverse restoration. It grants no automatic kill. Sole-test success remains a survivor, including the disclosed M10 possibility. Failed bodies await manual INT semantic classification. Compile, catalogue, guard or unqualified outcomes stop after restoration. No further supported runner defect is established.

## Other Source1 corrections

The two engine call sites pass the same existing field_indices HashMap reference without an immediately dereferenced extra borrow. Source1's final joined consume was after the parts loop, unlike Source2's earlier binding. The already registered unused-mut and unnecessary-unwrap findings remain their own failed strict epoch, not new findings here.

The document test's expect_err consumes the same Result and Err, retaining the same refusal message and following duplicate/error assertions. AdmittedWordSource already supplies Debug, so no trait/API change is introduced. The text fixture changes allocation syntax from a placeholder-free format literal to the identical raw literal's to_owned. Its XML bytes and assertions remain unchanged. Formatter deltas are expression layout only.

Source1 fixed-engine0586 is byte-identical to Source2's before image. The final frozen engine is1d0310f9ff357d6f270f0e7c9539b7311263db1c60d3c9f07fc7ce8edce6cd6e. Current26/config7 match the Source2 map25d684f054a037fe649e118ef4cf0c91fc477b8e51998bf927a9eecaefcd8edc. These are source identities, not successful compilation or semantic qualification.

## Empty categories and required next boundary

Smells: 0.
Nitpicks: 0.

No additional supported finding arose in runner sequencing, source/Field authority, OOXML preservation, expected-error/fixture semantics or scope/structure. The genuine Source2 compile failure remains blocking.

Runner3 REQUEST deliberately retains historical recipe4 and is not a current native binding. No recipe5 or full current variant refresh was assessed. After Source3, Root needs actual strict success, fresh independent source closure, exact new recipe/guard/request binding and its independent assessment before any native grant. All actual mutants, scoped completion, integration and final sprint acceptance remain separate.

END. Return to INT for distinct remediation. Report-only worker395 lease released.
