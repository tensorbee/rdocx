# F-X402 working microscope, pass 1

Defects: 0. Smells: 0. Nitpicks: 0. Independent full working review END.

## Frozen scope

Reviewed the complete three-file working diff against Base8cdfa7cbc25ceabc59c3c4b7e62ea21598b545c4, including all existing test context and both HLD changes. The diff is 52 insertions and one deletion. Its SHA is 701e4ac861091915fa88d317a168f2ae6adfddcdf15b23138d1240d9a304cc3c. comparison.rs is 31c31b7401800e40278c8be80a4a65840cde048f600703f47a2676f0df46ecc4, HLD04 is 7f6156c74f69d05351e5c722a3501a8b342190136bce1dda3df278f18f084fa8 and HLD12 is af221a320b91fa98b67b44c76d972eed617c1d4f2b57321424430c146829292f. The branch is work/f-x402-codex and both sprint records identify F402 as in-progress. No shipping function, signature, parser, dependency or fixture input changes.

## Correctness and contract

A1 and A4 retain all five original input rows, actual inline-control admission, Word/Character modes and independent Accept/Reject instances reconstructed from pending bytes. The inspections preserve property absence, Empty versus paired form, modeled value, one controlled run and unchanged sentinel/opaque payload. Each resolution still requires exactly one resolved revision, a real save/reopen, zero pending revisions, a successful repeated comparison with empty diagnostics and another zero-revision assertion. See `crates/rdocx/src/comparison.rs:37009`, `:37027`, `:37094`, `:37129` and `:37148`.

The only corrected positive destination is opaque Accept, at `crates/rdocx/src/comparison.rs:37165`. Its constant retains the original left attribute and opaque child while independently supplying the canonical declaration on the newly inserted italic child. Reject and the other four rows retain their original literals. This matches the actual publisher's extraction of the inserted child through source_child at `:14497` and its namespace closure at `:4103`. Expected XML is not copied from the result. Initial A2 expectations, RunPropertyChange cardinality and original opaque custody remain unchanged at `:37140` and `:37161`.

A3's two negative controls independently construct equal supported italic values with different retained namespace carriers. They require the complete single diagnostic tuple, its concrete control location, zero revisions and byte-exact current publication on both sides at `crates/rdocx/src/comparison.rs:37185` through `:37215`. In particular the before/after main_part_with_body_spans calls observe current publication, rather than relying on the unchanged cached package member inspected by the older helper. The predicate at `:25922` compares complete properties after supported-value equality, so these controls discriminate suppression or blanket stripping of the retained carrier.

## Panic, OOXML and structure aspects

The new code uses fixed literals and existing fallible public operations with asserting unwraps. It adds no production panic, unchecked indexing, numeric conversion, arbitrary normalization or new allocation policy. It preserves the existing real Word inline-control owner and property schema placement. Both negative inputs are admitted under the same real Word namespace scope. Retained x attributes and opaque children remain distinct from the modeled italic value. The implementation stays in the existing test without a forwarding helper, module, trait or additional test binary. No supported-value equality waiver is introduced.

## Evidence and sensitivity

Authenticated all 38 FINAL-PAYLOADS entries, all nine current source/config pins and the exact working diff. The actual Cargo JSON contains the recorded exact claimed manifest/lib test artifact and successful build-finished. The copied artifact hashes to 006936102fc1682cb7dff59326a87a430b616949d6ffbc77ec06d39fd267c0ea. The exact catalogue names this test, and the actual body footer reports one passed, zero failed, 1512 filtered out. See `.claude/scratch/F-X402-implementation1-20261128/ARTIFACT.json:1`, `catalogue.stdout:1`, `body.stdout:3`, `BODY-RESULTS.json:1` and `BUILD-EXIT.json:1`.

Twenty positive branches and two negatives follow from the five-row/two-mode/two-resolution loops and the final two-mode loop. There is no early return or caught assertion failure. These are control-flow-derived completed assertions, not twenty-two independently printed case receipts. Opaque Reject and Character now receive actual current-body coverage.

Sensitivity consumes the retained incomplete-literal failure through the approved exact source/test/predicate bridge, rather than inventing a fresh mutation run or calling the old oracle failure a product RED. The original function is preserved apart from the reviewed destination and added controls. The source bridge and its historical frontier remain in `.claude/reviews/F-X402-cloned-run-diagnostics-source-pass-1.md:33` and `.claude/plans/F-X402-design.md:111`. Current successful execution does not relabel historical unvisited branches as previously passed.

Strict all-target/all-feature rdocx Clippy and fmt/prose/adapters/diff have recorded exit0, with the Clippy completion in the actual retained stderr. See `.claude/scratch/F-X402-implementation1-20261128/CLIPPY-EXIT.json:1`, `CLIPPY-COMMAND.json:1` and `STATIC-RESULTS.json:1`. No build or test was repeated by this review.

## HLD and limits

HLD04's added source-sensitive property-carrier rule at `docs/hld/04-opc-and-packaging.md:2370` matches the unchanged predicate and does not extend drawing-only namespace equivalence. HLD12's independent literal/current-publication rule starts below the existing document title at `docs/hld/12-testing-strategy.md:3`. Both approved HLD impact files are implemented and A5's test-only boundary holds.

No remaining local source finding was established across the six microscope aspects. This report does not complete F386 or unblock F387 by itself. Final integrated installed consumers, Word, schema, hash harness and full sprint verification remain due. Preparation, status changes and integration belong to Root's separate workflow phase.
