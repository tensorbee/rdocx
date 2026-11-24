# F-X393 first fixed fixture contract pass 1

Bounded source and actual first-fixed2 qualification assessment. No execution, fixes or resource investigation performed.

Verdict: 3 test qualification defects, 0 structural smells, 0 nitpicks. No new product cause established.

The executed snapshot authenticates to template3175fa96 and the assessed 233450-byte prefix890c2995. Recorded CHECK and library build exit0, catalogue membership is exactly one for each of nine selectors, and actual body results are six passing and three failing. This is compiled case qualification, not full LOCAL. Source and outcomes are retained in worker `.claude/scratch/F-X393-fixed2`.

## D1, R2 expects the unwrapped internal message

Worker `crates/rdocx/src/template.rs:6847`, existing constructor at `:4499`, actual `F-X393-fixed2/body2.stderr:2`.

The first raw/raw positive reaches its exact result, parent and consuming assertions. Its negative bounds check then compares Error::Other against a message without the existing invalid template prefix. template_error adds that prefix. The actual failed assertion does not print the error value, so its runtime identity is not independently observed. The other three storage combinations are unvisited because this failure stops the loop.

Correct only the exact expected existing Error::Other message to include `invalid template: paired template child source is stale`, retaining an actual-error diagnostic and all bounds/parent assertions. Do not change the helper, bounds, Source or error constructor. Preserve this first failure. All four combinations require actual qualification after the correction.

## D2, R6 assigns a copied note the wrong evaluation scope

Worker `template.rs:6686`, `:6689` and `:6703`, actual `F-X393-fixed2/body6.stderr:38`. Existing contract control: canonical `crates/rdocx/src/document.rs:92096` and `:92153`.

The new note contains row, but its data defines row only inside the body range. Existing copied-note behavior evaluates note text in root scope. The first legacy render therefore returns the actual missing-path error before save/reopen and note/reference assertions. This is not evidence of storage-copy failure or permission to add per-row note evaluation.

Use a genuine root note value with the existing body row inputs. Preserve two actual imported note copies and their distinct references, plus the retained original note according to the current policy demonstrated by the three-note root-scope control. Distinguish original note IDs from referenced copied IDs. The current expected two note values and equality of references to every normal note ID must not falsely require removal of the retained original. Qualify actual root values, copy/reference uniqueness and saved/reopened graph together. Do not waive references or relabel original notes as copies. Retain the original failed input and missing-path result.

## D3, row fixture fails owner correspondence before replay

Worker `template.rs:6859` and `:6880`, actual `F-X393-fixed2/body7.stderr:184`, existing guard/caller at `template.rs:2473` and `:2776`.

The first legacy render returns source-normalization owner-correspondence refusal. from_package has already succeeded. The guard compares actual original/prepared owner part, kind, ranges, row shape and item count after preparation and inventory, before replay or TemplateReplay construction. This refusal supplies no row replay, alias restoration, opaque preservation or output-order credit. The guard and this preparation correspondence boundary predate the storage repair. The log does not identify which compared fact differs, so no missing-sectPr or other specific structural cause is established.

Prepare the positive from a genuinely authored four-row table and its existing serialized source shape, using the actual current Document/table constructors and a complete input save/reopen. Retain that actual owner structure while adding the intended qualified alias and exact opaque row/sentinel payload through existing input facilities. Keep all modeled wrappers, properties and unrelated members from that real history. Do not transplant range coordinates, loosen the guard or normalize compared output. A changed fixture must actually pass the unchanged original/prepared correspondence and real render before row/order assertions receive credit.

Keep the literal escaped values, two opaque row occurrences, one opaque sentinel, three public routes, callback assertions, unrelated custom member and exact cross-route saved output checks. Preserve the old literal input and refusal. If an authored/qualified variant still refuses, retain its exact first boundary and resolve the actual discrepancy rather than claiming a successful storage discriminator. This recommendation selects an input history, not an unproved structural cause or production repair.

## Limits and handback

The six passing bodies retain their actual source-bound outcomes: R1, R3, body/cell R4, ordinary formatter/foreign-operation R5 and both existing controls. They do not discharge the three failed domains or the previously explicit broader owner, overlap, real-producer, final-reopen, F331, HLD, mutant, scoped and full-review obligations.

The three recommendations are test-only corrections within the approved contract. No helper/parser/preflight/namespace/Source policy change, broader note scope or new API is recommended. Corrected cases remain unperformed. No full LOCAL, provider, performance or final acceptance follows. End of bounded assessment.
