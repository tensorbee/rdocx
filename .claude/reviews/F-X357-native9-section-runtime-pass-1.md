# F-X357 Native9 section runtime pass 1

## Verdict and frozen scope

Defects: 0. Smells: 0. Nitpicks: 0.

Bounded independent closure assessment of Q1216's generated-producer premise and Q1217's three new metadata slots. Source14 manifest `37c28d22b50d0910419b4b5891d0c661d3431e7c44531fe84e4e2e2d4dfe8ba9` and Native9 runtime28 manifest `9b368e9dc1ae3355b310fb6f2d56d4a685c6f2024530d6e3ad88bf96dc989652` independently authenticate with every recorded member size and hash. Source citations identify the immutable afterimages in worker357 `.claude/scratch/F-X357-Q1216-Q1217-source1-20261128/`, not subsequent author changes.

## Actual correction and assertions

At `crates/rdocx-oxml/src/styles.rs:7549`, the unchanged valid imported input now explicitly demonstrates its real empty header/footer vectors. The test then authors one actual public HdrFtrRef for each kind with literal rId1/rId2, preserving the distinction between imported-reader behavior and generated writer coverage. It also authors actual title_pg, text_direction and doc_grid model values. No reference parser, namespace admission or ordinary writer behavior is changed.

The complete lower document diff changes only the three observer slot operands: titlePg15 at `crates/rdocx-oxml/src/document.rs:13383`, textDirection13 at `document.rs:13411`, and docGrid14 at `document.rs:13470`. These now match the established reader identities. Writer order remains intact. The new independent QName-to-slot assertions at `styles.rs:7602` require exactly one actual Section root for each expected slot, then inspect its emitted QName. They do not copy expected identities from the observation.

The previous reference, column, note, border, nested-parent, ordinary-fragment parity and main-property assertions remain in the same control. Every styles byte outside this test and every document byte outside the three operands is preserved by the frozen diff. Q1218 is neither modified nor relabeled as supported imported behavior. Its separate F399 repair remains subject to its own source lease, regression and acceptance.

## Actual runtime qualification and limits

LIB83995, CAT84444 and BODY84504 all started, were directly waited and exited zero, with exact recorded guards. The body raw output names the exact selected test, reaches its generated-section marker and completes one passed, zero failed. Consequently the real authored reference1/1, two columns, two border leaves, two note children, two main properties, prior parity/parent predicates and all three new slot assertions executed successfully in this source epoch.

This closes the two affected producer findings at component scope. It does not replay or upgrade the unchanged Native8 conditional success, prove imported references, cover the complete 165/23 inventory or enable B1. Remaining mechanism implementation, full feature microscope, meaningful mutants, strict/scoped verification, HLD completion and final integrated riders remain pending. No source, target, compiler, runtime, plan or scratch operation was performed during review.
