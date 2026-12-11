# F-X357 complete-unit runtime pass 2

## Verdict and scope

Defects: 0. Smells: 0. Nitpicks: 0. Q1232 and Q1233 close within this changed complete-unit component. This is not a full feature microscope, B1 approval or qualification of all165 fields and all23 families.

Consumed the prior complete-unit source14 and mechanical source9 assessment in pass1, SHA `bced0091e1bbed7492646d9fc923fabaca41f46f6f54d477fed27f8fa640d1fc`. Reviewed the new source9 handover before its members. Independently authenticated every member size/hash in source manifest `cf1cbe684eee4ce7d0e1a50cc7ff4f3e7836e49bd5c8e91d53f55f2f8e40f1e4` and Native12 runtime54 manifest `1558d48eaca11f44d73f8314cd9ab3097fdcce44bf5f3a5152e54afb22a1638c`. Immutable styles.rs.after is `b55eefbfd5063e860d52b8ced09b098036f3d02ee417bc2603a7a249843e7c7d`. All source citations refer to that image, not the author's evolving working tree.

## Changed machinery and controls

`crates/rdocx-oxml/src/styles.rs:1465` preserves ordinary scalar callers through the existing begin_property entrypoint with item None. Its shared item-aware implementation at line1477 passes the actual item to assignment and uses the same item in frame lookup at line1496. Existing assignment at line983 continues to replace matching scalar assignments and retire their old-generation descendants. Distinct vector items now retain distinct rows without changing genuine scalar LAST semantics.

The actual conditional reader at `styles.rs:3150` supplies the current collection index as both occurrence and Some(item). The retained producer at `styles.rs:5844` uses the corresponding actual item. The unknown-region early return at `styles.rs:5836` remains before publication-owner creation. Reader visibility therefore does not promote unknown preserved regions into producer eligibility. Parsing, captured-source transport, successful copy boundaries and existing error propagation remain on their prior paths. No second decoder, Source authority or new namespace policy is introduced.

The three italic expectations at `styles.rs:9040`, `styles.rs:9050` and `styles.rs:9055` now use actual slot4. Other retained-default predicates remain, including last-wrapper/property selection, foreign and opaque peers, clear behavior and ordinary-fragment parity.

The expanded retained-conditional test at `styles.rs:8876` covers known-before-unknown, unknown-before-known and multiple-known cohorts. It independently asserts model membership, four known item roots, twenty real child-family layers, ordinary copied bytes, containment and actual parent ownership. Its mandatory complete-unit reader checks both actual vector item rows and source ranges, including the unknown peer. Unknown and opaque content remain excluded from initial publication roots. Full-unit qualification and duplicate-attempt refusal remain asserted. The generated two-item/ten-layer control remains applicable and also executes in this epoch.

## Actual runtime qualification

Seven actual children started, were directly waited and exited zero: LIB16603, CAT16774/16791/16794 and BODY16797/16801/16807. Independently joined each receipt and its full stdout/stderr hashes to RESULTS. Every child records exact guards. The source/config record remains the frozen229-role epoch. Recorded compiler-artifact identity is `fc8026488ed7d18009e7e0cf6697965afe4ad3bd80ab5297ae63bf0366ab4a88`, 56,241,384 bytes. No target or executable was inspected during review.

All three catalogues select one exact test. All three raw bodies have one-pass/zero-failure footers. BODY1 completes four retained-default cases. BODY2 completes three retained-conditional cohorts, four known items and twenty layers, including actual vector-row and retry assertions. BODY3 completes two generated items and ten layers. These observations replace the two failed retained positives from Native11 without erasing that failed epoch.

The unchanged direct qualifier and source-view functions retain the bounded applicability documented in APPLICABILITY.json. Their previous view-count observations are not represented as fresh Native12 executions. This review carries the prior complete-unit assessment for unchanged machinery and audits the changed item-frame implementation and its actual controls.

Full165/23 coverage, remaining publication branches, B1, Native consumers, meaningful mutants, strict/scoped gates, full feature microscope, HLD completion and final integrated riders remain pending. No source, plan, scratch, Git, runtime, compiler, target or process operation occurred during review. Only this report was written.
