# F-X392 pending note getter contract pass 1

Defects: 1 verification defect. Established product defects: 0. Smells: 0. Nitpicks: 0.

## D1. Pending note text was given an accepted-destination oracle

The new characterization requires footnotes() to expose the literal inserted B text before any resolution. Actual public opening succeeds, then this assertion fails with normal1 containing A and normal2 containing empty text. Listing and both independent resolutions remain unvisited. Sources: `.claude/scratch/F-X392-current-consumer-protocol1-20261128/CARRIER-ADDED.rs:56` and `NATIVE1/BODY.stderr:3` under that same packet.

The current getter explicitly lists every normal note ID, then joins each lower paragraph's text(). It does not use the accepted-view ParagraphRef text traversal. Lower CT_P::text calls runs(), whose collect_runs visits direct runs and content-control runs, not the paragraph revisions vector. The reader stores an actual Word insertion as a revision and retained raw XML, separately from those direct runs. Sources: `crates/rdocx/src/document.rs:43222`, `:43227`, `crates/rdocx-oxml/src/text.rs:18988`, `:19024`, `:23756`, `:22485` and `:22533`.

The frozen Word normal2 paragraph has only pPr and an ins child. Its full B text is inside that insertion. Independent ordinary XML inspection of authenticated FROZEN/word-output.docx confirms this placement and the retained text. Thus the observed (2, empty text) is a real existing pending getter projection, not an absent definition or a demonstrated loss of B's XML. The retained input hash remains980b3b69d94869e4d16a08b3560ab065477e8f837a86af5cf08d400ff813982b. Physical input associations and insertion placement are already independently recorded in `.claude/reviews/F-X392-word-first-branch-facts-pass-1.md:29` and `:47`.

There is also an existing explicit regression contract for this distinction: the pending note getter yields an empty string while the actual note XML still contains B note and its revision IDs. See `crates/rdocx/tests/integration_test.rs:51561`. This is source evidence, not a new execution of that test.

Do not transfer the separate accepted paragraph-view promise to this getter. Native ParagraphRef::text calls accepted_text at `crates/rdocx/src/paragraph.rs:2778`. The binding specification's accepted-view paragraph/run statement is at `docs/hld/10-bindings-spec.md:156`. Neither makes Document::footnotes call that alternate traversal. No external python-docx equivalence or universal exclusion of all nested insertion text is claimed here. The proved distinction is this actual paragraph-level insertion under the existing getter implementation and regression.

### Narrow correction recommendation

Change only the pending public note expectation before resolution to normal1 with exact A text and normal2 with empty text. Preserve exact current IDs1/2, the immutable Word input hash, its independently verified full literal B XML, paired B/current-reference facts and absent N. This is a verification-oracle correction, not a product or ownership change.

Keep the paragraph accepted-view expectations separate and unchanged. Keep post-Accept normal1 A plus normal2 full B text, post-Reject normal1 A only, exact reference/definition/relationship/sentinel/offset graphs, required Ok(4), zero revisions and both save/reopen expectations unchanged. Immediate Err atomicity still compares the actual before/after pending getter values and selected projection Results. No arbitrary Err becomes successful resolution and no existing guard or custody rule is waived.

## Evidence limits and disposition

Read the sealed actual NATIVE1 streams and exact source-bound carrier, traced only this getter, lower paragraph reader/traversal, existing regression and relevant API contract. No source, test, protocol or product change was made. No build, test, Word action, target query or additional product call ran in this pass.

The original preflight remains an ended source-only assessment. This new actual failure establishes its missed pending-versus-resolved getter oracle distinction. Preserve the failed attempt and do not relabel it product RED or consumer GREEN. Actual list/Accept/Reject/save/reopen qualification remains pending after Root's separate disposition and authorization. F392 draft/Q144, remaining consumers and final integrated riders are unaffected.

END. Review lease released.
