# F-X399 fixed4 preservation and style frontiers, pass 1

Reviewer: codex, independent of the F399 implementer. This is a read-only source and completed-runtime assessment, not full feature approval.

## Scope and actual results

Read the sole canonical F399 plan, worker progress, completed `F-X399-fixed4-independent-lower-results.json`, and actual body stdout/stderr. Source citations below are relative to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex/`.

The six independently selected catalogues exit 0. Bodies 2 and 3 exit 101 with exact failed-test footers. Bodies 4 through 7 each have an actual one-test, zero-failure footer. These are six selected lower bodies, not a complete lower or feature gate. No compiler, target, source, or test was changed by this review.

## Findings

### D1. The preservation oracle expects an unclosed revision fragment

`crates/rdocx-oxml/src/paragraph_properties.rs:4641` requires the original `change` substring verbatim in serialized output. The fixture puts the `q` Word binding on the document ancestor, outside that fragment. Actual body 2 stderr, line 3, shows the same retained `q:sectPrChange` body and authored attributes with an additional local `xmlns:q` Word declaration. The header and footer IDs each passed their actual 1/1 assertions at lines 4634 through 4637, and the opaque literal assertion at line 4640 passed before this failure.

This is existing retained-subtree closure behavior. `crates/rdocx-oxml/src/document.rs:11895` captures `sectPrChange` through `raw_with_external_bindings` using the actual owner bindings before constructing the retained revision. `crates/rdocx-oxml/src/text.rs:31551` selects external bindings actually used by the fragment and line 31558 installs them on its root. The unclosed input substring is consequently the wrong complete output oracle. This frontier does not establish an F399 shipping defect or justify removing the retained closure.

Narrow recommendation: independently construct the expected retained revision from the literal input plus the one required `q` declaration on its actual revision root, checking the inherited prefix and Word URI. Require every other revision byte, attribute value, quote, child and order to remain literal. Preserve the separate opaque literal and typed reference assertions. Do not replace this with namespace stripping or generic XML equivalence.

The failure occurs in the imported epoch. The subsequent entity assertions at lines 4642 and 4643, ordinary serialization reopen at line 4644, second epoch and all three later reader-error controls are unvisited. Their expectations still need actual qualification. In particular, this assessment does not assert that the later global encoded-URI substring check will pass or that every source declaration belongs in ordinary canonical output.

### D2. Generated main-property geometry expects the inner role after intentional coalescing

`crates/rdocx-oxml/src/styles.rs:11155` demands literal parent family `Paragraph` or `Run` with slot `u8::MAX`. This is in a separate generated main-property subcase beginning at line 11123, after imported reference checks and authored section-child geometry. The actual failure is this parent assertion, not a missing imported relationship.

The real style producer opens outer `StyleProperty` frames at slot 20 for paragraph properties (`styles.rs:4784`) and slot 21 for run properties (`styles.rs:4867`). When an inner root has exactly its parent's physical range, `styles.rs:443` aliases its published index to that parent instead of emitting a duplicate root. The existing ownership correspondence explicitly maps these outer roles to `Paragraph/MAX` and `Run/MAX` at lines 615 and 616. The generated fixture therefore cannot demand an independently published literal inner parent. This is a stale geometry oracle against the existing producer and coalescing contract, not evidence that F399 must alter publication roles.

Narrow recommendation: for this concrete generated Style producer, independently require the expected outer `StyleProperty` slot 20 or 21, actual Word `pPr` or `rPr` QName, correct unit, child identity and strict physical containment. If testing role equivalence separately, retain the explicit outer-to-inner correspondence rather than accepting arbitrary parents or relying only on the production mapping helper. Keep exact ordinary publication bytes and pending-error assertions. Do not create duplicate roots or change shipping role selection to satisfy the test.

Actual body 3 reached the generated plan's `pending.is_none()`, exact unit-versus-ordinary bytes, first selected leaf count and parent presence before failing. Its following containment assertion, later run-property iteration and final completion marker are not established. The raw failure does not print the parent's numeric family or slot, so that value is explained by the producer source, not claimed as a logged measurement.

## Classification and limits

Defects: 2 test-oracle defects described above. Smells: 0. Nits: 0. No new shipping product defect is established by these two frontiers. Issue registration belongs to Root.

The four actual passing document controls retain their bounded evidence: explicit Word alias and retained metadata, foreign relationship shadow with safe alias, expanded modeled section children, and opaque unsupported attributes on paired section leaves. Their success does not complete the stopped assertions in bodies 2 and 3. Earlier OLD failures, matrix-domain evidence and independent Native lifecycle evidence remain separate epochs. No repair, full matrix, installed suite, native Word, or final acceptance credit is inferred here.
