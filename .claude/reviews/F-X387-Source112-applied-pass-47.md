# F-X387 Source112 applied microscope pass 47

Result: **1 defect, 0 smells, 1 nitpick. Changes required.**

## Basis and limits

This is an independent source-only audit of the ended Source112 writer checkpoint. I did not author the proposal or implementation. I read repository review-mode guidance and the frozen handover before inspecting the candidate. No Rust compiler, formatter, executable, target query, controller import, process probe or runtime validation was used. No moving worker source or other inflight work was inspected.

The basis is `.claude/scratch/F-X387-Source112-qualified-parent-20261203/`:

- HANDOVER.md, 10947 bytes, SHA256 039afa7c0dc434390b7789468562e5086b2282e25dacc8f9de3bf1e571326137.
- MANIFEST.json, an actual top-level array of 33 entries, 4774 bytes, SHA256 6f40d119fead791885bb6ee0da19ec328b472ca12ee89ec0b7a177c893c762b3. All 33 member byte lengths and hashes were checked.
- comparison.FINAL.rs, 4462033 bytes, SHA256 df6a98b8e6415a0548937c51ae9e53668e23870c9b72ddaacb472cd78c39243b.
- progress.FINAL.md, 398387 bytes, SHA256 acad25e1ca657119f759249c875276c505e63d81aa8f6b254ffe288d89c2e4a2.
- Governing canonical .claude/plans/F-X387-design.md, 1490178 bytes, SHA256 2b141f0479975a7d8c842c026edf262f3b9d4f76bdd182794950b5dfd334a8e5. All four PINS.json external byte/hash records match their specified files.

Source citations below use the frozen comparison.FINAL.rs. The contract is the Source112 amendment and private-call clarification at .claude/plans/F-X387-design.md:12607 and .claude/plans/F-X387-design.md:12644. Source113 lower work is outside this review.

## Defects

### D1. New source discharge and metadata-index paths omit reached work

The contract requires actual reached source comparisons, index maps and failed prefixes in existing checked units, including stage index shifts. See .claude/plans/F-X387-design.md:12630.

The new helper starts by scanning both display-control vectors for qualified indices before creating its work holder. A complete no-channel scan returns without recording those new visits. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:12976 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:12983.

The holder does not close the other newly reached variable-length checks. The origin guard directly compares story, owner_path and result_ancestors after one fixed pending-check charge for the whole side. The parent carrier and result budgets use direct Option<Vec<...>> equality without operand-entry accounting. These can traverse growing source-derived strings and nested vectors and return None at a differing suffix while retaining no corresponding checked work. This observation does not include the readonly-source/model custom equality, which already has its own instrumentation. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:12997, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13004 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13018.

The new stage integration also searches metadata_edits without metering comparisons. Its removed_index metadata binary search is adjacent to an existing child search that explicitly charges each comparator. More new unobserved work includes the metadata removal count, metadata/child collision walk, coordinate-loop metadata lookup, and projected-atom metadata lookup. The existing one charge per outer coordinate iteration cannot observe the variable number of new search comparisons within that iteration. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13313, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13364, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13369, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13391 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13502. The new adjacent-index validation at .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13138 has the same omission.

Consequently the implementation does not yet satisfy the claimed complete new-consumer work boundary. Its positive test only requires several work totals to be nonzero, so already instrumented payload work can satisfy that assertion while these seats remain missing. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:78207.

Recommendation: instrument these actual reached new operands and entry/search visits using the existing checked unit conventions. Preserve all old None caller accounting, semantic Option results, original error frontiers and sticky overflow behavior. Ensure the no-channel early return and differing-late source/budget/index prefixes retain their actual work. Do not substitute a success-only total or a size-based estimate for the operations executed.

## Smells

0 smells.

## Nitpicks

### N1. Two new Some-work loop bodies are not indented inside their branches

Both fact-copy loops begin at the same indentation as their enclosing if work.is_some() branch, and their closing braces have the same indentation as the branch close. This obscures the distinction between the new accounted copy path and the preserved old None extension path. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:18434 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:18448.

Recommendation: indent the two new loop bodies consistently with the surrounding Rust. No formatter was run during this review.

## Other source observations

No additional functional defect was established in the reviewed source. These observations are not runtime acceptance:

- Producer identity is explicit. The actual Control insertion sets qualified_atom, the core Boundary push sets qualified_core_atom, and scalar clone/constructor paths preserve actual identity or absence. Reverse insertions, expected-policy projection, leading data insertion and final staged coordinate commits carry the indices. Genuine absent readonly fact maps remain absent. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:21511, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:21585, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:11849 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13567.
- Source discharge borrows the two actual observation records and independently retained readonly channels. Each side is bound to its own occurrence and part projection. The physical record, unique readonly row and unique model pair must agree before actual control_physical_proof and control_payload. Payloads are then compared across the independently captured input and current sides. This does not require pointer equality between different publications or infer expected facts from the current output. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:12989, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13041 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13090.
- The optional core is reconstructed from each actual retained source record and checked against its producer-identified Boundary. Removal when the input channel is unavailable follows source discharge and retained parent/child proofs. The old strict full equality remains responsible for refusal. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13115 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13158.
- Moved optional atoms use the existing owned removal/insertion journal. Original scalar indices remain unchanged until successful commit, so restore returns original atoms without having to undo committed coordinates. The new late-record test requires complete two-root restoration after the genuine later missing-input-record error. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13467, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:13534 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:78420.
- The optional control_payload and qualified_channels work operands are private. New Some callers receive the shared holder. Old callers pass None, retaining the original old-path allocation and constructor publication branches. This does not cure D1 in their new consumer. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:18210 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:18376.
- The three added bodies construct real parsed inputs. Their written assertions cover both-qualified and input-unavailable/output-qualified channels, repeated controls, strict independently authored Complex lifecycle references, protected-source refusals and the late journal case. Existing genuine source/coordinate tests remain separate. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:78207, .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:78323 and .claude/scratch/F-X387-Source112-qualified-parent-20261203/comparison.FINAL.rs:78420.

## Preservation and gate state

I independently applied the frozen 57-hunk INVERSE.diff in memory, validating every old/context line against comparison.FINAL.rs. It recovers comparison.BEFORE.rs byte-exact. The full original issue425 body remains exact at 23653 bytes with SHA256 4e19c16df8ba3847d32b9ac1a0e91eabf8c2df5d451c58c37984352da7496051. Global GuardField PartialEq remains exact at 4779 bytes with SHA256 13a6f8d2a710754486bded4de7f2891df1b35cf164fec0c2681356da2ade5132.

After removing only the three contiguous added test bodies, the actual remaining test-module diff consists of explicit None private work operands and the four adopted genuine input-observation arguments. ORIGINAL-TEST-MODULE-INVERSE.rs equals the actual original module including its leading newline, 2272988 bytes, SHA256 d61ac24b5975b75fec68945505f04734ecb65643d1a2c006640aa4ab7b63e5f0. The packet retains the first inverse-checker whitespace failure and explicitly distinguishes it from the corrected anchored proof. It is not an executed product-test failure or a source fix. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/HANDOVER.md:51.

Frozen before/final tracked dictionaries contain 7109 entries and differ only at crates/rdocx/src/comparison.rs. Frozen index bytes are exact. The final progress retains the full old prefix. The source, configuration and HLD inventories contain 355, 30 and 5 records respectively. These are checkpoint-scope observations and do not certify any later moving tree. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/HANDOVER.md:55.

Source112 remains UNCOMPILED and UNRUN. The original whole matrix, all three new whole bodies, old private-caller and coordinate regressions and actual current gates still require Root-owned qualification after remediation and independent review. Historical Source111 failure and lower/host debts are not replaced by this source audit. See .claude/scratch/F-X387-Source112-qualified-parent-20261203/HANDOVER.md:49. No source, scratch, progress, canonical or status file was changed by this pass.

