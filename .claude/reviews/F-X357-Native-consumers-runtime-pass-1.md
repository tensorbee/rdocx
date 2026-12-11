# F-X357 Native consumers runtime pass 1

Defects: 1 test compilation defect. Smells: 0. Nitpicks: 0. Native35 is compile-only failure, not Native behavioral RED or GREEN. The prior source-only assessment missed the receiver type error below. Its valid caller and oracle analysis does not establish compilability or execution.

## Authentication and actual frontier

Worker-relative paths below are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x357-codex`. Read source and prep HANDOVERs before members. Authenticated source packet `.claude/scratch/F-X357-Native-consumers-source1-20261128`, all eight members, manifest `52dd50d43492771f95507058266b66341f88a465beb95abcf36669e298f6442b`, and prep `.claude/scratch/F-X357-Native-consumers-native35-prep1-20261128`, all seven members, manifest `35da41d5b576645c6699dc1a26e21db8c2307e48c33f32494e0a4f0df5596c34`.

Authenticated all 13 runtime members in `.claude/scratch/F-X357-Native-consumers-native35-results-20261128`, manifest `9de30852b5e8278f00f487262c9fcae169de0277d6585f30aa991530978b2422`. RESULTS records expected15 but actual waited_children=1. The sole actual child is LIB, started and waited, exit101. Its receipt joins exactly to RESULTS. Recorded raw streams and immutable manifest are retained. LIB PRE, POST and FINAL guards equal INITIAL-GUARD: 229 source/contract paths, 14 external configuration entries, 6,907 membership entries and 11 retained environment entries. POST error is null, guards_exact=true and guard_error=null. No final guard error occurred.

The runner stops at its explicit `Actual LIB compiler failure` prerequisite assertion at prep `RUNNER.py:163`. This is an honest dependent-work stop, not a successful wrapper or semantic assessment. UNVISITED explicitly lists CAT1 through CAT7 and BODY1 through BODY7. FINAL-ARTIFACTS is empty. No actual rdocx test executable was selected, no exact catalogue qualified and no test body executed. The prior lower Native34 artifact provides no Native fallback or behavioral credit.

## D1, constructor fixture uses an unsupported Option receiver

The actual JSON compiler diagnostic is sole E0599 at `crates/rdocx/src/document.rs:106531`, pinned current Native c9905e06. The immutable corresponding source is canonical `.claude/scratch/F-X357-Native-test-review-freeze2-20261128/document.rs.after:106531`: `seed.application_properties.as_deref().unwrap()`. The field is `Option<AppProperties>`, whose contained type does not implement Deref. `as_deref` therefore cannot produce the required borrow.

The actual private constructor expects `application_properties: &AppProperties` at that frozen source's `:10537`. Existing production `new_with_profile` supplies `application_properties.as_ref().expect(...)` at `:29414`. The minimal supported fixture correction is the same ordinary `as_ref()` borrow. It changes neither the intended constructor call nor its actual writer-error/panic oracle. Do not add Deref, clone, change production or weaken the assertion to repair a test receiver typo. No correction was made during this review. The source-only pass2 missed this type mismatch and cannot receive compilation credit on its behalf.

## Completeness and exclusions

There are zero reached Native inner cases: full/default custody, both suffix/cache cases, both construction-profile proof cases, both real retry cases, constructor checked panic, both existing full/append cases and the untouched literal append body are all unvisited. No phase-specific Native read/proof counts, error identity, Arc identity, exact source custody or nonempty omission result is qualified in this epoch. An absent marker on the untouched body is irrelevant because that body never ran. Source/test intent and actual lower Native34 results remain preserved separately.

Return control to Root for the narrow test-only repair and a fresh authorized Native batch. No source, preparation, compiler, target, executable or runtime action was performed by this review. Meaningful faults, remaining Native qualification, HLD/full microscope/scoped and final acceptance remain pending.
