# F-X358 Q645 publication root handoff contract pass 1

Result: 1 defect, 0 smells, 0 nitpicks.

Disposition: contract revision required before source preparation. The product direction is bounded, but the four required genuine controls do not yet have a selected Rust-real provider/access route.

## D1. Required controls cross private module boundaries without a selected bridge

The test contract in `.claude/scratch/F-X358-q645-publication-root-handoff-design-20261123/PROPOSAL.md:113` requires four controls in the existing test module, using the real read facts, operation registry, model-origin registration and returned-input lease. Lines117-121 additionally require the no-op batch's original sink/ranges and both retained-root helper consumers, including direct final transport and a real failing sink. The proposal selects no module split or test-only access mechanism to connect those requirements.

The frozen actual source has incompatible access boundaries for that unspecified placement:

- `.claude/scratch/F-X358-b3-lower-q641-q644-source-20261123/fixed/document.rs:6403` makes source read_facts private. The required operation field_work and field_origins are also private at :6715 and :6718. The model-origin methods needed by the selected setup are private at :7226 and :7252. Document's child test module can use them, while text's sibling test module cannot.
- `.claude/scratch/F-X358-b3-lower-q641-q644-source-20261123/fixed/text.rs:35996` makes the direct final retained-root helper private. The batch sink/length fields needed by the no-op receipt assertion are private at :3503-3504. Text's child tests can access these, while document's sibling tests cannot.

The actual `returned_block_inputs` callable at document.rs:6308 and `write_final_word_block` at text.rs:4820 are pub(crate). That is useful for the high-level two-writer control, but it does not expose the private source provider state or the direct helper/receipt inspection needed by the other controls. Calling the public source-model operation instead would return after the provider lease and would not satisfy the specified live-provider no-op/direct-helper premises.

This is a contract closure issue, not a compiled failure or permission to fabricate provider state. Select exact existing-module placement and the smallest explicit test-only callable access contract, including its real arguments, ownership/lifetimes, lease duration and allowed assertions. Alternatively select an already-accessible genuine production route that satisfies each required premise. State any necessary private helper/access amendment in the approved scope. Do not silently add fixture APIs during source preparation or substitute a synthetic Root/map/span, weakened test, expired batch or manual writer-target assignment. Preserve the four actual obligations and all old controls. The current STOP wording correctly prevents fabricated setup, but does not resolve this known access decision before the proposed contract gate.

## Authentication and bounded assessment

All33 direct manifest members match their complete sizes and hashes. Manifest SHA-256 is `4c7fa1c41aaf9b8647ddd9a40d5fd96b38f9eddb3283c50ee06c5605eb86a8ed`. HND SHA-256 is `e44781c828da1e2e3d27bdf9e97e0eda8685237c73d9ab9dca320c4e7c85a735`. The25768-byte proposal SHA-256 is `0422e34b06bc7bf42e0c63f54a1e24c4ed913a64b516950452ccc8519ba49dd2`, and its exact bytes occur once in each sole F358 mirror. All24 source excerpt ranges and ten caller contexts match the frozen ordinary images. The five emitter, two final-transport and two visitor invocations are correctly distinguished from definitions.

I independently reproduced complete recovery of clean193 from all twelve TRACE194 images using the corrected65-entry Unicode-text ledger and, separately, from all twelve HANDOFF195 images using its one-entry ledger. No predecessor manifests were recursively authenticated, and no source image was changed. Neither logging layer is selected for the permanent product base.

The product contract correctly targets both actual publication root-plan consumers while leaving run8's final-validation mode unknown. Whole rows may travel only through actual Transport slices of the shared recipe. Generated/escaped namespace bytes create no row/source authority. Existing selected performs complete containment and checked/fallible selection, refusing a row split by an insertion. Its existing Root and destination-domain checks, successful old copy/completion checks, complete coverage and final healthy Root are required before input-slot retirement. Unresolved input stays owned for the unchanged refusal. The no-op preserves the original batch/sink instead of minting a copied receipt. None consumers retain their original work and receive no new batch authority.

The materialized observer/selected-piece receipt and final real mapped-copy lease directions are compatible with the actual existing types. The final path must complete the actual lease around its same write before returning that old write error. Metadata failures remain stored, and later old map/resource/write/admission Results keep priority. No helper may convert the new failure early, clear unresolved input after an old Err, skip an old producer because metadata failed, or overwrite a nonempty output slot.

The cost statement honestly identifies O(R*P) row scans, at most R successful selected row clones across disjoint pieces, checked/fallible selection and aggregation, and O(R) simultaneous row storage apart from allocator slack. It does not claim a new linear/funded performance result or allowance. Both independent mutable slot lifetimes remain distinct from raw/Cow lifetime and from each other. No new public carrier, trait, module or type parameter is selected. Existing C/R/Y and wrapper adaptations remain None-only, with one explicitly reversible old-test None operand.

No additional defect, smell or nitpick is established. These observations do not approve not-yet-written implementation, fixture premises or diagnostic differences. In particular a diagnostic no-op cannot duplicate ownership or manufacture a failure to retain an input obligation. Different source assessment must check the exact eventual ownership split and inverses.

## Scope and limits

I did not author this design. I authored the adjacent run8 evidence handover, so this contract pass does not independently recertify that runtime campaign. Run8's one actual boolean combination and original correspondence failure remain finite observations. No final-validation branch, future control outcome, cached PASS, provider, funding, performance, full B3, formal or final qualification is inferred.

Only this review file was written. No source application, actual-tree access, Cargo, target, binary inspection/execution, Native, stopped/held tree, controller/process, status or remote action occurred. Findings are returned to Root for registration and a separate normal revision. Review END.
