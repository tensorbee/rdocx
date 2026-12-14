# F-X339 worker microscope pass 2

Reviewed the working diff on `work/f-x339-codex` at Base `113ed678a30f3c9d7ad3409877e27269637e0b96`. The full tracked diff is `9169ef8e08bed7b276485a4c6f3b0e8a7bc41a0e692d5534068e44353c825367`, with 6,879 additions and 775 deletions across eight files. The reviewed source and HLD projection is recorded in the worker receipt with patch digest `cffbdf2ec4480b8eafa9ae6abeab275761902ab2eca107708579ec172b2ba3e1`. The full diff includes the G10c plan clarification. The adopted review from pass 1 remains an untracked evidence file in the worker.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Prior findings

- D1 resolved. The redundant assembly copy at `/private/tmp/s962-f339-claimed-scope/template.rs` was removed. The worker diff, exact patches and applicable receipts are retained. The worker contains no untracked product files or generated samples. The whitespace check passed.
- D2 resolved. `docs/hld/10-bindings-spec.md:3330` now states the retained original's independent choice by lexical depth and physical order, the outside-reference root rule, and the copied note's selection within its own import. The G10c table entry at `.claude/plans/F-X339-design.md:461` retains the historical Main failure, records the integrated F-X405 behavior, and preserves F-X352 ownership of the later generated related case.
- S1 resolved. `crates/rdocx/src/document.rs:28089` retains the existing checked pairing. At `:28101` a stable sort orders the resulting alias slots by exact primary range. The lookup at `crates/rdocx/src/template.rs:5051` lower-bounds that key and requires exact equality, preserving the previous first match for equal keys and the recorded order of aliases within each match. Empty rosters and missing keys use the primary range. The separate lookup at `:5061` continues to use ascending raw reference positions and half-open physical ranges. No repeated full alias inventory scan remains at these consumers.

## Review scope and evidence

Rechecked correctness, contract, panic boundaries, OOXML, test discrimination, structure and hygiene. The alias refinement changes the way the existing checked ranges are found. It leaves the qualified reference and owner checks in their existing paths. The strict reached importer, original metadata observer, normal note filtering, operation-local route resolution and formatter preflight retain their reviewed boundaries. No new finding in these aspects.

The exact worker source hashes match the live working files. All 208 selected tests passed, including paired DrawingML/VML aliases and same-ID cases, qualified note IDs, earlier-error precedence, covered original and generated companion cases, and retained original and intermediate callbacks. The worker test manifest `96c404aa3d686f3c79e06780b04f4aba95c40b64d9d08147eaf1b339a5601d3a` and strict all-targets and all-features Clippy manifest `b38b20ae336869f181b1c24471bab17c784dad032aa357d12f1268d0026387bc` both independently verify. The separate reversed-earliest control reproduced eight expected failures, preserved three expected outcomes and verified exact restoration, under manifest `fc237e89805244ff37821e521766d6acc09b0e238db882fb28e2582a61dc348d`.

The pending exact claim-Base comparison, K1 through K7 outcomes and restoration, and any applicable remaining source-restored controls remain local qualification prerequisites under `.claude/plans/F-X339-design.md:481`. The installed bindings, whole workspace, hash and document oracles remain integrated gates. This review did not change product source, run Cargo or claim completion of those gates.
