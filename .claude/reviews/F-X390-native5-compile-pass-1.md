# F-X390 native5 compilation, independent pass 1

Verdict: 1 grouped test-scope defect, Q1147. 0 smells and 0 nitpicks. No semantic RED or product failure is established.

## Actual authenticated failure

Independently authenticated all 15 payloads in canonical `.claude/scratch/F-X390-Q1145-Q1146-native5-results-20261127`, direct-map manifest SHA-256 `ff5e43d526e7d01eef347a78768a42baf33015b3185fc77d99aeff8c7de6b30b`. All 234 source/build/contract roles match actual current worker bytes. SOURCE-PRE/POST and LIB PRE/POST are exact, including membership, external configuration and null artifact. The sole direct LIB receipt independently joins both actual raw streams and records started, waited and exit 101. The locked/offline/jobs2 compilation ended at 2026-11-27T18:01:37.414805+00:00. No executable was qualified.

RESULTS records one of five planned children and the actual compile-stop fatal assertion. UNVISITED contains both catalogues and both selected bodies. There is no current test admission, runtime predicate result or deciding failure from the Q1145/Q1146 controls.

## D1, Q1147: new helpers and tests assume parent names are imported

`crates/rdocx/src/comparison.rs:35189-35195` has an explicit finite test-module import list. It does not import every private parent name. Existing tests use their own local imports where necessary. New F390 functions refer to additional parent types, functions and capture state without importing or qualifying them in their actual scopes. A `use super::*` in a neighboring helper such as line 50893 does not extend to another function or to an external helper signature.

Representative actual diagnostic/source sites are:

- `comparison.rs:51682`: unimported HashSet in the nested lifecycle helper.
- `comparison.rs:51755` and line 51841: unimported body_signature_with_options and story_wrapper.
- `comparison.rs:51926`: unimported F388_PAIRED_PROJECTION_CAPTURE in the nested Capture implementation.
- `comparison.rs:52193-52218`: unimported SourceSnapshots, Metadata, IdAllocator and heading_boundary_pair in the new source-witness test.
- `comparison.rs:52658`: heading_boundary_source_frame exposes an unqualified SourceSnapshots return type. A function-body import alone cannot fix this signature.
- `comparison.rs:52785` and lines 52961-52992: the two new controls similarly lack existing cell/source selection and run-publication names.

Actual LIB.stdout compiler-message records contain exactly 64 errors: 38 E0425, 23 E0433 and three E0422. All are unresolved name/type scope diagnostics in these new helpers and test bodies. There is also one unused super import warning at comparison.rs:50893. There are no distinct reported type-conversion, borrow or product code errors in this compilation. That last statement describes this actual compiler output, not a claim that fixing imports will necessarily make later compilation clean.

The actual test module begins at comparison.rs:29268 and its new functions are normal module items. This is not the earlier inner-test placement failure and there are no cannot-test-inner-items warnings here. It is one underlying scope/import finding, not 64 independent stories or absent-API semantic REDs.

## Minimal remediation and remaining boundaries

Add the existing parent imports or explicit qualifications in each new helper/test's actual lexical scope. Qualify the helper signature type as needed. Resolve the now-unused local import without suppression. Preserve exact product bytes, fixture values, assertions, public options, selected control meaning and the full eleven original plus two new selector roster. Do not make private implementation names public or weaken predicates to avoid name resolution. A fresh affected review and actual compilation still precede any runtime claim.

Earlier production-only CHECK success did not compile these cfg(test) bodies. The earlier preflight recorded source intent without compilation and missed these missing imports. Preserve that report and this actual failure separately. Q1145 and Q1146 remain unrepaired product findings and their new controls remain unexecuted. No source or contract completion follows from this compile classification.

END. Only this assigned worker report was written and prose-checked. No source, test, plan, scratch, status, progress or Git edit, target query, native/Cargo/helper/Source operation, rerun or remediation occurred. Worker report lease released to INT.
