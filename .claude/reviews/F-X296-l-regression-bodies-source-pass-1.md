# F-X296 L regression-body source review, pass 1

Actual independent reviewer Root. Author is cell_picture_review. Scope is the seven new private regression drafts and copied old scalar reference, not a new review of the L production mechanism. Root did not author these bodies. Source-only review, no compiler, formatter, parser/product import, prototype, test or runtime. Only this report is written.

Verdict: 1 defect, 0 smells, 0 nitpicks. End review.

## D296-LT1, the ordering fixture hides its supposed second owner

Locations: /private/tmp/s961-f296-l-regression-preparation-1/L_REGRESSION_APPEND.rs:370 and :383. The fixture places its raw table directly under w:p, then requires two actual modeled TableCell owners and a routing error from the raw paragraph's cell. This contradicts the actual selected reader grammar. In /private/tmp/s961-f296-l-implementation-preparation-3/candidate/crates/rdocx/src/document.rs:13540, modeled_word_child's paragraph arm does not admit tbl. modeled_story_child at13660 delegates that exact parent/child pair, modeled_story_event at17897 returns false, opaque_story_event at19001 propagates the opaque state, and scan_story_owners at19466 excludes opaque descendants from candidate owners. The raw inner cell therefore cannot supply the test's required second modeled owner or reach its later/earlier unrouteable-container assertions.

The mandatory setup assertion makes this fail closed rather than create false GREEN, but it also makes the proposed ordering test unusable. Correct the fixture in a separate author phase using an actually admitted nested physical owner that still lacks a modeled main-document table/control container. Retain the two-owner setup, actual old successful-before-later-defect prelude, opposite ordering refusal and immutable model/package/source checks. Do not weaken owner count, bypass grammar, change production scope or turn unsupported lexical XML into accepted Source authority. An actual grammar-supported text-box chain is a source area to investigate, not a proved replacement in this review. This is a source-proven fixture contradiction, not a fabricated observed test failure or semantic RED.

## Remaining categories

Correctness and callability: zero additional findings. The reference retains the full old scalar traversal/writer/snapshot and differs only in receiver/name and the explicitly required None plumbing. Its modeled.paragraphs().len() operates on CT_Tc, unlike the previously corrected opaque CellRef iterator. The seven controls preserve semantic setup before comparison, and the actual typed nth/count pointer oracle operates on the same live owned tree without dereferencing or retaining unsafe addresses. Duplicate boundary vector order and whole optional-view decline remain discriminators.

Imported opening proof uses the actual seeded OnceLock model and real DocumentModel::DerefMut gateway. Original/held opening tokens, model, package and source checks remain distinct from the staged token retirement. The public locator result and final saved clone are separate visible controls, without pretending to observe the internal candidate or prove allocation death. Actual later type/fixture/runtime validation remains required.

Writer/selector, late paragraph and existing controlled correspondence/callback controls use actual current APIs and explicit real premises, and preserve first errors plus immediate state. Live Field false/Err, real reserve/overflow/capacity, complete L work and final consumers remain explicitly pending. No static observation is promoted to a test pass, fallback allocation proof or universal linearity claim.

Structure, privacy, coverage claims and custody: zero additional findings. All fifteen packet members and all declared source pins authenticate. MANIFEST d81212f662343f8fd5499f354265effbe670b79c09ce8bd30d6e8bf75ae9c79a. APPEND87997dd2dee2c101bdd011e81149bb8defc8d2aaa28b1ee7df9e008e68edfae7. The existing module-only patch retains the original W3/two stubs/history and proposes no new shipping module/API/observer/cap. Candidate source3 is an old insertion base, not a current integrated tree to overwrite. Actual F295/F302/F296 reconciliation, source freeze, collection, execution and scoped qualification are pending.

Return control to the orchestrator. No remediation occurs inside this review.
