# F355 fresh closure fixtures supporting contract review, pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

Disposition: revise the positive row's Before/Fixed assertion contract before test-source selection. These fresh fixtures do not recover historical V4-V9 or establish whole A1/Q2 closure. No fixture was compiled or executed in this review.

## Defect

### D1. The positive requires the same saved declaration both present and absent

`.claude/scratch/F-X355-fresh-closure-fixtures-contract-20261121/CONTRACT.md:52` directs the inherited row first to verify that the actual affected saved run contains exactly the identified generated closure, then requires that run attribute absent in the final assertion. The preceding steps inspect the actual saved/reopened output from that row, and no separate conservative-output receiver or Before-only qualification phase is defined. Applied literally as one unchanged qualification body, successful Fixed deletion would fail the presence gate before reaching its intended final assertion. Leaving the declaration present would instead fail the absence assertion. Thus this is not yet a satisfiable common-before/fixed oracle.

Make the actual conservative presence/origin receipt explicitly a Before-only qualification, separately retained with its source epoch. Define the unchanged common semantic/held/producer/neighbor checks and the intended final Fixed absence expectation against a concrete receiver/reference. A corrected Fixed output must not be required to retain the attribute it is meant to delete. Preserve exact producer-origin qualification and the single-attribute difference rather than weakening either to semantic equivalence. The independent convergence observation at `CONTRACT.md:54` does not resolve this same-output contradiction.

## Authenticated facts and bounded feasibility

Read HANDOVER first, full CONTRACT/PINS and relevant pinned source. The output was absent and Git-untracked. Manifest `1100f533e525ed81d36d37ce2c8981078ff44aec62fc39bf0e596b8f4e3cc23c` authenticates all three members. All seven input pins match actual hashes and lengths, including the sole plan, promised-domain custody manifest and canonical Native/lower/package sources.

The public construction and mutation route is concrete. OpcPackage exposes from_reader, set_part and write_to_buffer. Document exposes from_bytes and to_bytes. paragraph_mut reaches the actual body paragraph after layout invalidation, and set_alignment_value changes direct jc rather than deleting run content (`crates/oxml-opc/src/package.rs:524`, `:873`, `:1197`, `crates/rdocx/src/document.rs:29915`, `:30991`, `:42547`, `crates/rdocx/src/paragraph.rs:1356`). Holding input/main byte buffers and using an independently opened no-op document avoids manufacturing a model owner. These callable facts do not establish actual fixture admission or successful save/reopen.

The proposed locators require qualified paragraph/paraId association, uniqueness and exact text, and the reopened checks observe actual alignment and retained payload rather than substring-only text (`.claude/scratch/F-X355-fresh-closure-fixtures-contract-20261121/CONTRACT.md:17`, `:47` through `:51`). The opaque and pBdr controls are distinct from historical V7. The latter preserves the existing Source producer example while disclosing the separate Publication/F342 policy (`crates/rdocx-oxml/src/text.rs:51385`, `CONTRACT.md:31`).

The producer mechanisms are real but still conditional. The parser captures root attribute records separately from inherited raw dependencies and local-binding records. The run writer merges producer attributes before its lexical-declaration branch and can already skip declarations satisfied by actual held bindings (`crates/rdocx-oxml/src/text.rs:10543`, `:10547`, `:10625`, `:10640`, `:10666`, `:11276`, `:11322`). Therefore a literal's intended inheritance alone does not prove that its saved declaration was emitted by the selected append branch, or that a duplicate exists. The contract correctly demands an actual producer premise and stops if the parser/writer behaves differently (`CONTRACT.md:39`). No output RED follows from this static trace.

CT_R exposes actual extra_xml and encoded extra_xml_positions, but the named RAW_* flag constants themselves are lower-private. Native source preparation must use the actual available representation for observations without inventing an observer or manually installing flags (`crates/rdocx-oxml/src/text.rs:9715`, `:9744`, `:9746`, `CONTRACT.md:47`). This is a feasibility constraint, not evidence of a runtime failure. Any future tape must originate at the actual producer and survive copies/replay/cache association; RootPlan-only observations cannot qualify the separate lexical append path (`CONTRACT.md:58`, `:60`).

The proposal preserves no-op, held-buffer, qualified producer/neighbor and repeated reopen/save observations before interpreting closure behavior. Actual branch reachability, output origin, convergence, one-attribute delta and resource/error funding remain unexecuted. Necessary rebindings and producer declarations remain preservation controls. Legacy cache, untouched/reused/related/fallback coverage, Source/scoped work, original V7 provenance, all A1-A8 and formal/final gates remain explicitly open (`CONTRACT.md:60`, `:62`). No waiver or source grant is inferred.
