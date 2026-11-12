# F-X296 L, affected source review pass2

Independent reviewer: cell_picture_review. Correction author: scope_successor_design_review. Scope is D296-L1's one-line callable correction and exact custody/applicability. The unchanged mechanisms inherit the completed pass1 assessment. This is not a second whole-L confirmation or an execution admission.

**Verdict: 0 defects, 0 smells, 0 nitpicks in the affected scope. D296-L1 is source-resolved.** No compiler, parser, prototype, product import or runtime ran.

## D296-L1 resolution

`/private/tmp/s961-f296-l-implementation-preparation-3/candidate/crates/rdocx/src/document.rs:40485`
`/private/tmp/s961-f296-l-implementation-preparation-3/candidate/crates/rdocx/src/document.rs:40487`
`/Users/atulsharma/Documents/projects/tensorbee/rdocx/crates/rdocx/src/table.rs:3531`

The sole source correction replaces the unavailable opaque-iterator len call with the existing CellRef::paragraph_count. Its declared return is usize and its actual body is `self.inner.paragraphs().len()`. The underlying CT_Tc::paragraphs still returns the actual Vec at OXML table.rs:2467. The correction therefore retains the actual selected paragraph-reference collection and length operation rather than introducing an iterator count, paragraph-model clone or additional Source reader.

The same selected physical pointer comparison and metadata drops still precede facade reacquisition at candidate:40482. Its same missing-cell error precedes the count. Story construction/range inventory, physical sort, correspondence refusal, nth and final checked snapshot remain after it at:40488/:40494/:40500/:40501/:40506/:40510. No first-error, publication, mutation, opening-proof or work boundary moved. This resolves the declared callable mismatch. It is not an observed typecheck, GREEN or count result.

## Custody and unchanged applicability

Authenticated all42 packet members against manifest4ac8c70865bb4adc18739639f08bc2a37a4e41bd3579c5fdb1baef20d18f4aff and all16 source/provenance pins. D296_L1_ONLY.patch e72038e97ac8edce66ed24f84b58dbe4397ce14f6c380e2091e3a727d1e43e71 is exactly the single candidate-line replacement. Its inverse recovers candidate2. Corrected candidate hash is ad99791ff8e3903c054854785f82b307d0f64b49764f600ac4dd3332814afc26. Active L_SOURCE.patch5b17b37ef5b8aa48823ead6bb74357a7de158288570647e17ff12c74e626824e is the separately recomputed source proposal.

Verified every original23 member under original-members against the immutable packet2. All three before files, both sibling candidates, CALLERS.json, OLD_TESTS.rs/patch and NEW_TEST_STUBS.rs are unchanged. The217 lexical scanner call sites and comparison3/revision1 None/include_special changes remain unchanged. INDEPENDENT_REVIEW_1.md retains exact actual report d43c09943a0a473c04f185d736375b62015689564b6f7cd75eddbdf35f696292 and its1D verdict. It is not rewritten as a historical zero.

Correctness/contract, panics, OOXML/source, test-source and structure checks found no additional affected defect or smell. No unrelated source mechanism is reapproved. Complete initial/first-route, dispatch-before-four-family, first real DerefMut, fallible physical preorder and exact fallback/suffix assessment remains the pass1 scope.

## Remaining proving frontier and end

Actual OLD W3 RED and new-source counts remain unobserved. Field/live IDs, false/Err admission history, remaining nested variants, early/late reader/callback/refusal, imported opening-clone retirement, real reserve decline and actual metadata capacities remain pending. No numerical or allocation claim follows. The packet still lacks the complete executable qualification controller and complete proving roster. Root must reconcile current K/R and F302 test-tail source before adoption. Full F296/F295/risk/union gates and original F286/source/error/ownership obligations remain unchanged.

Only this private review file was written. No worker, canonical file, candidate, source, test, controller, target or previous report changed. The affected review ends here and returns control to Root for the separately authorized next phase.
