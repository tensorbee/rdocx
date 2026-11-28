# F-X399 preservation error frontier, pass 1

Defects: 1 continuing cross-entry error-oracle mismatch. Smells: 0. Nitpicks: 0. No production regression is established.

## Actual epoch and earned preservation

Worker-relative paths below are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex`. Read completed `F-X399-entity2-preservation-*` records and the current unchanged test source. PPr authenticates to `65f2ed7b5a25c0fb143cc9e04191e5ee01711695cc555f708bf4c162553439c2`, styles remains f8ff259a, and the assigned completed build artifact is `272f7408ac5e89eee1ec0115f596492244f019b5a0e5841b6425a67c9cb3c67f`. No target executable was queried.

The exact preservation body reaches its third error schedule and exits101. `F-X399-entity2-preservation-body.stderr:2` through `:6` records the actual numeric comparison failure at worker `crates/rdocx-oxml/src/paragraph_properties.rs:4748`. The preceding imported and ordinary_reopen epochs completed their literal typed ID/count checks, exact opaque payload, independently closed revision, protected attribute entity, actual scoped published reference tuples and successful reparses. These are genuine preservation observations, not future expectations. The new independently fixed URI tuple assertions at PPr4702 through4716 and both output reparses at4718 were reached.

The first declaration_before_numeric and duplicate_declaration comparisons also passed. The final complete preservation marker at PPr4750 is unprinted because the numeric comparison fails before leaving the loop. Thus this is not yet a passing complete body or a completed three-error-control marker.

## D1: strict admission and ordinary numeric decoding have distinct established errors

The numeric input at worker PPr4732 through4734 is unchanged: foreign rel namespace with actual `<q:pgSz q:w='not-a-number'/>`. The test obtains errors from both public entry routes, converts each to a string at PPr4739 through4747, then asserts the strings equal at4748. Actual ordinary error is `invalid value: q:pgSz/@q:w "not-a-number" is not an integer measurement`. Actual checked error is `invalid value: element XML section property has an invalid modeled value`.

These are source-supported existing policies. `crates/rdocx-oxml/src/document.rs:11233` first performs strict admission and validate_word_owner_fragment before the checked adapter. That validation invokes validate_checked_section_child through `crates/rdocx-oxml/src/text.rs:178`. For a Word pgSz width/height, `document.rs:14354` calls the measurement decoder only to test is_err, then deliberately returns its own InvalidValue message at14359 through14360. This is strict section admission, before typed construction or the root-binding adapter.

The ordinary section reader instead calls parse_page_size_attributes at `document.rs:11328`. Its measurement closure and width assignment at `document.rs:11981` through11983 propagate the actual decoder error. `crates/rdocx-oxml/src/properties.rs:661` constructs a detailed InvalidValue with original element, attribute and value, and line679 emits the integer-measurement cause. Neither path accepts this numeric spelling. They refuse at different existing layers with different specificity. Equality of their entire diagnostic strings is not an existing public contract and is not earned by F399's unchanged mandatory-error obligation.

The approved PPr namespace enrichment does not select or alter either error message. This failure therefore continues the consumer/error-oracle distinction rather than establishing a new shipping bug or authorizing admission broadening.

## Narrow disposition

Retain the exact original numeric input and require both actual Results to be InvalidValue with independently stated per-entry causes. For the checked route require the precise established invalid-modeled-value admission message. For ordinary document/PPr require the precise q:pgSz/@q:w, literal not-a-number and integer-measurement error. Preserve the existing declaration-before-numeric and duplicate-declaration priority controls and their actual expected causes. Do not reduce any schedule to arbitrary Err, erase the element/value, skip the numeric partner or change reader/writer policy to force message equality.

The two earlier priority comparisons are actual passes, not authority to clear or substitute a different pending error. After only the narrow oracle correction, the affected body must earn an actual complete result and marker. No new product run or corrected-source success is inferred here. The F400-blocked matrix, other independent controls, Native evidence, HLD, sensitivity, scoped checks, full microscope and final riders remain separate.

Only this assigned report was written. No fixture/source edit, compiler, target, executable, rerun, held-tree or stopped-work operation occurred.

END. Review lease released.
