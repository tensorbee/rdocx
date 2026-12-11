# F-X380, Controls10 affected source, pass 2

**Reviewed**: Independent affected preflight of the three Q1393/Q1394/Q1395 compile corrections against immutable Controls9. One existing test-source file, no product change. The complete unchanged Source9 semantic recipe assessment is retained from pass1, with its three compiler findings explicit.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The three defects are corrected at source level. Successful compilation, discovery and body outcomes remain unqualified by this review.

## Authentication and source boundary

HANDOVER-CONTROLS10 independently hashes to `b8fd634679b6a71efa0a4f36e58a4259a11daaa31d6e9b181c3097fce92160aa`. Independently authenticated all11 `payloads` by exact size and SHA-256 under manifest `b6133c914ef6291fc9ea942020b949bdc1e555878d4edefee08d5a3ecc515fa4`.

Template afterimage is `10608300662cfbebcf56a4ccb18c986960f5ccc365e1a76d3695a1ad393862eb`,339323 bytes. Document remains `a74bf29489f12c1427bbd4591ded76182cfd491cd8be19a8e4672f08304f792a` and field remains `2b0e3b87970c436e19cb498276006f6ec80172a9412b1b6764c7c6bc71c56cdd`. Independently compared both to their exact phase8 images. The full295048-byte phase8 template prefix is exact. All7188 sealed tracked entries are present, with only template.rs changed versus Controls9.

Independently replayed the forward patch against the complete frozen Controls9 template and inverse patch against Controls10 in memory. Both reproduce their declared complete images. The actual diff contains only the ZIP name collection/comparison, the two paragraph field names and held-model identity access. No expected error, name, graph, counter, selected operand, phase assertion, visibility, helper or product statement changes.

The canonical plan independently hashes to acknowledged `b78dc339aa47438ebd39020d5d26fa5928e58fd490a12164f1e430d2596ead00`. It retains the complete approved contract and the three compiler findings. The frozen Source9 report `.claude/reviews/F-X380-controls9-source-pass-1.md` ends with Q1393/Q1394/Q1395, SHA `73d30e8e730815f955d0b1359ce3e0d1cabe7d890a848aa336d11eaab3319314`. Its first optimistic static assessment is superseded by those actual compile findings, not reused as a clean callable assessment.

## Q1393, fallible ZIP member names

`.claude/scratch/F-X380-product1-20261129/template.rs.controls10:7838` now maps each actual fallible filename to an owned String and collects Result<Vec<String>, _>. Any decoding error fails the prerequisite through expect. There is no filter_map, skipped error or successful partial name inventory.

The exact stored member spelling is checked against String content using any, and the independent unique case-equivalent member count remains. Cow lifetime and Result item types no longer reach string comparisons. This directly addresses all three Source9 E0277/E0308/E0599 diagnostics while preserving the physical member admission premise. It does not normalize package names or alter product alias policy.

## Q1394, actual typed paragraph properties

`.claude/scratch/F-X380-product1-20261129/template.rs.controls10:7865` and :8063 use properties instead of nonexistent ppr. The actual CT_P.properties declaration is at `crates/rdocx-oxml/src/text.rs:17634`, and the existing section member is CT_PPr.sect_pr at `crates/rdocx-oxml/src/paragraph_properties.rs:444`.

Both complete original chains and PriorSectionProperties assertions remain. The original admitted source prior header count and actual projected main relationship checks are still typed model checks. Neither is reduced to raw string presence, inferred output or a changed fixture. The sibling module uses existing public struct members and no visibility extension.

## Q1395, held allocation identity through existing APIs

The test now retains `document.document.clone()` at `.claude/scratch/F-X380-product1-20261129/template.rs.controls10:6870` and compares the actual Deref payload pointers at :8729. It no longer touches the private value field.

The frozen DocumentModel clone implementation at `.claude/scratch/F-X380-product1-20261129/document.rs.controls10:9415` clones its inner Arc. Non-debug Clone is derived over the same Arc field. Deref at :9456 returns value.as_ref without reconstructing or comparing a model. The held clone therefore keeps the original CT_Document allocation alive. std::ptr::eq on the current and held Deref targets compares allocation identity, and a separately allocated equal replacement cannot reuse the still-live original address.

This retains the intended backing-payload atomicity discriminator. It is not PartialEq or an Arc reconstructed from equal data. Existing package-parts equality and identifier Arc identity assertions remain. No new helper, private field exposure, Source authority or product behavior is introduced. A passed future pointer assertion still requires the actual failure path to have run, which is not established here.

## Preserved coverage and execution limits

The three tests remain root cfg(test) functions in existing template.rs with the same exact selectors in REQUEST-CONTROLS10. Their actual Some operation/factory operands, prior/current/mixed-case/nonmain wires, foreign and stale Arc negatives, linked empty-S producer/current-factory/nonidentity-S graph, all-empty raw copy and real first-error controls are byte-identical outside these API corrections. The unchanged Source9 semantic assessment remains applicable to that recipe, not to successful execution.

Actual Source9 check68224 remains exit101 with seven errors and LIB/CAT/BODY unvisited. These corrections do not relabel it semantic RED or establish Source10 build success. Inherited phase8 original24/slot GREEN remains its own source-bound evidence. This review consumes no new compiler or Native result.

The conditional constrained-resource disposition remains bounded. No supported quota setter or valid default-limit post-P failure is invented. Malformed and priority counterparts still require actual expected phases and errors. All unconditional deciding, installed SAME-INPUT Python LOCAL, sensitivity/restoration and final requirements remain.

## Defects

0 found in the affected correction. Q1393/Q1394/Q1395 are addressed at source level. No Q1396 finding is manufactured.

## Smells

0 found.

## Nitpicks

0 found.

## Not found and pending

No ignored ZIP error, weakened typed prior check, value-equality replacement, private visibility expansion, lost assertion or new product change was found. Full source9/10 controls remain prospective. Root must separately bind actual fresh build success, manifest/lib/test/features/executable and copied hash, then complete/validate each sole exact catalogue before its body. Unexpected frontiers remain failures with later stages unvisited.

Full deciding runtime, meaningful sensitivities/restoration, scoped strict/HLD, independent full working microscope, installed Python LOCAL before F374, integration and all original final riders remain pending. No Cargo, native application, Word, Docker, GitHub, target or live/held worker-tree action occurred. Only this report was written. END.
