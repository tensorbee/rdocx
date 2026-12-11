# F355 nested fixture context contract, pass 1

New proposal findings: 0 defects, 0 smells, 0 nitpicks. Existing demonstrated qualifier defect: 1, registered Q400. Product defects established here: 0. Evidence defects: 0.

Disposition: the smallest input-root context correction is supported for separate revised source preparation and review. Preserve the original failure and every assertion. No corrected source or runtime outcome is approved by this contract assessment.

## Actual first stage

Read the current sole F355 plan/progress Q400 selection and original source preparation. In the following citations, runtime means `.claude/scratch/F-X355-staged-arc-nested-before-run-20261121/` and prep means `.claude/scratch/F-X355-staged-arc-nested-source-prep-20261121/`.

Authenticated all14 runtime members against `runtime/MANIFEST.json:1`, SHA-256 1a37cd1f38d6b90e5f586c3fa24e64b1131a8a125f88b023d294670a1a97eb12. Reauthenticated all23 original preparation members. The runtime5567-path inventory equals the original prepared Before inventory, including Native e99c195438b844101969e18f8f403e1b99e251434bc0e855dce13b602dcfd303. Raw Cargo JSON confirms successful build completion, zero compiler-message diagnostics and the nonfresh selected Native LIB artifact. Its saved executable hashes to6487f541ed14f6bf97406301913dea14bdbb57d416ca2117cba7d20f2ca13822 and matches the compile-result pin. The exact selector occurs once in the catalogue. Evidence: `runtime/INPUTS.json:1`, `compile-result.json:1`, `compile.jsonl:1` and `discovery.stdout`.

The recorded compiler77832/0eecdc exits0, discovery43843e positively finds the body, and actual body5eea86 exits101 with one failed test. The table row completes its common assertions, reporting unique initial/current roots, no input-root retention, no selected movement, one mutation, frozen saved bytes, old re-emission and current reopen. Evidence: `runtime/RESULTS.json:1`, `body.stdout:2-9` and `body.stderr:1`.

## Existing qualifier defect Q400

`prep/COMMON-NESTED-ADDITION.rs:13` gives the imported document only the Word binding. The full control-property equality at :98 is called on the saved full-XML reopen at :178. Actual failure is Native59127, where the reopened CT_SdtPr has source_prefixes for w/r/mc/wp and the original snapshot has only w. All other displayed control-property fields agree. Evidence: `runtime/body.stderr:3-6` and `prep/before-document.rs:59127`.

This is an invalid stable-context premise in the qualifier, not evidence of damaged control content or an Arc-retention failure. Control mutation has not happened. Drawing and the final aggregate retention gate have not been visited. Candidate remains unrun. The original failure must not be credited as the intended structural Before RED, nor as a new product namespace defect. These limits are correctly retained at `runtime/HANDOVER.md:3` and the current plan's Q400 section.

## Concrete input-only correction

Declare these four bindings on the common fixture's original document root, in this order:

1. w = http://schemas.openxmlformats.org/wordprocessingml/2006/main
2. r = http://schemas.openxmlformats.org/officeDocument/2006/relationships
3. mc = http://schemas.openxmlformats.org/markup-compatibility/2006
4. wp = http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing

This order is material to the private vector equality. `crates/rdocx-oxml/src/numbering.rs:658` processes namespace attributes in physical attribute order, stores each binding and adds the plain Word prefix after its binding. `crates/rdocx-oxml/src/document.rs:14337` computes this context from the actual input root, then retains it for descendant parsing at :14362 and passes the actual context into the body parser at :14390. The body control path uses that context at :13976. `crates/rdocx-oxml/src/content_control.rs:748-751` stores the actual inherited/start context in CT_SdtPr.source_prefixes. Derived PartialEq includes that private vector at :177-187.

The normal document writer emits w, r and mc first at `crates/rdocx-oxml/src/document.rs:14801-14813`. Its wp branch emits wp only when no captured wp binding exists. The input parser excludes known w/r/mc declarations from extra_namespaces but retains wp at :14329-14356. Therefore the proposed input's captured wp is replayed once after the normal w/r/mc declarations at :14817-14833. For this exact root without other declarations or attributes, the input and emitted root supply the same ordered context. This does not require a raw-model normalization, metadata deletion or writer change.

The selected change should touch only that common input root literal. Keep the exact row payloads, property snapshots and full equality, mutation/ownership/byte/reopen assertions and final retention gate. Preserve every original25 control and three prior common bodies, along with the sole existing production assignment difference. Prepare the same corrected addition on both complete Before/Candidate images and prove full inverses and derived inventories before another execution decision. No corrective source bytes were supplied or executed in this assessment, so those preservation proofs and the actual corrected first stage remain future obligations.

Adding authentic input declarations changes the fixture's real parse context from construction onward. It does not invent source facts, edit a retained property after parsing, suppress an assertion or normalize generated XML. It also does not establish namespace replay optimization, allocation bounds, scoped Field funding, Batch C, B1/B2 or full Arc equivalence.

Only this fresh review report was written. No source edit, compiler, test execution, process probe or remote action occurred. Review ends here.
