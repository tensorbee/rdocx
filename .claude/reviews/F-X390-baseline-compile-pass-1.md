# F-X390 baseline compile, independent pass 1

**Verdict: 2 test-compilation defects, 0 smells, 0 nitpicks.** The actual baseline stops at its one library-build child. All catalogues, bodies, case setup, public Results and cardinality assertions are unvisited. No semantic RED or product failure is established.

## Actual evidence and scope correction

Reviewed frozen comparison `89f49fb792f04f5b2e4a45c2fe7bcab80a5d4c0266c5410ef1b70db1fc5206c7`, source packet3039e20a and the actual `.claude/scratch/F-X390-baseline-native1-results-20261127/` record, abbreviated R. Independently authenticated all 14 runtime payloads against manifest SHA-256 `46c59a9309d744f3c70533d70f4508566211c0567437ee06e91092269a514778`. The direct receipt records started/waited LIB child13370, exit101, ending2026-11-27T16:31:51.926155+00:00. Both complete raw streams match their receipt sizes/hashes.

SOURCE-PRE, LIB PRE/POST and SOURCE-POST each retain all 221 source/build plus eight governing role records and exact tracked membership. No test artifact was selected. RESULTS records one of seven intended deciding children and a compile-failure fatal state, with no failed semantic-body classification. FIXTURE-EXPORTS is empty. This reviewer ran no compiler, helper, fixture or target operation.

The earlier baseline preflight incorrectly described the append as inside the existing test module. Actual source and compiler evidence below correct that location assumption. The prior report remains immutable and supplies no successful compilation or catalogue. Its finite predicate review does not resolve these actual blockers.

## Defects

### D1, baseline additions are inner items in the last preexisting test function

`crates/rdocx/src/comparison.rs:50400`
`crates/rdocx/src/comparison.rs:50810`
`crates/rdocx/src/comparison.rs:50969`
`crates/rdocx/src/comparison.rs:51170`

The existing `mod tests` ends at50400. Several preexisting cfg-test functions follow at file scope. The final one, `issue446_compaction_uses_source_space_ranges_and_segments`, starts at50810. The 515-line F390 addition was inserted before that function's final closing brace, rather than before the actual module close. The new helpers and three attributed test functions are therefore inner items in this existing function. The final brace at51484 still closes that outer function.

R`LIB.stdout:235-239` contains five E0425 diagnostics at51032,51033,51156,51454 and51455. The referenced `crate::comparison::tests::cell_alignment_document` exists at41759 but is private to a different scope. R`LIB.stdout:242-244` additionally reports `cannot test inner items` for the new attributes at51170,51302 and51390. Fixing only helper visibility/imports would leave all three requested catalogue names undiscoverable. The unused-super warnings are symptoms of the same mistaken scope, not separate product findings.

Move exactly the added three helpers/three bodies into the existing cfg-test module before its actual close. Preserve the complete preexisting trailing issue446 function and all original bytes/semantics. Keep the actual private fixture helper private and reuse it through normal same-module scope. Do not add a module, wrapper, public visibility change or alternate selector merely to bypass this placement error. Re-freeze complete before/after evidence and require the existing fresh build plus exact three positive catalogues before interpreting any body outcome.

### D2, the two input hash expressions require an unsupported digest formatting trait

`crates/rdocx/src/comparison.rs:51070`
`crates/rdocx/src/comparison.rs:51071`

Both input-observation expressions use `format!("{:x}", Sha256::digest(...))`. The actual pinned sha2 digest returns an Array that does not implement LowerHex. R`LIB.stdout:246-247` contains the two E0277 diagnostics. This fails type checking independently of the test-block scope defect.

Use bytewise two-digit hexadecimal formatting through the existing digest byte iterator, matching the concrete existing hash idiom around `crates/rdocx/src/comparison.rs:50005`. Preserve the actual original/edited bytes and deterministic complete digest string. Add no trait, generic, dependency, public utility or logging substitute. The output is evidence metadata, not a reason to change fixture content or comparison behavior.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Disposition and limits

Register both supported findings under F390 with the next INT IDs. Remediate the bounded source placement and digest formatting in a separate normal phase. Preserve this failed source, all compiler diagnostics, actual raw/receipts/guards and prior preparation records. Do not rewrite the actual failure as a planned-private-API RED or a completed baseline.

No normal input admission, neighbor baseline, main comparison, refusal control, literal destination, resolution, second comparison or cardinality count ran. There is no actual case membership to classify. All original F390 acceptance, first semantic baseline, fixed qualification, meaningful mutations, HLD/microscope/scoped/integration and public/native/Word/hash/resource/final gates remain pending. The guarded runner correctly stopped before catalogues after the compile failure.

END. Only this assigned worker report was written and prose-checked. No source, test, plan, scratch, status, Git, compiler, fixture, Source or native state was changed by the reviewer. The report lease and control return to INT.
