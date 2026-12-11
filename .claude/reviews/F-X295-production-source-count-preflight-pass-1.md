# F-X295, production source and count admission, pass 1

**Reviewed**: independent working-source audit of21 paths, +7862/-26, and the newly frozen LOCAL31 controller. Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x295-codex`, HEADcfc3b52407ddc9287157cf2e026ec79313e49521, immutable claim Base3072c2881806a54e2662d08bdbd76d12c731744d.

**Verdict**: 3 defects, 0 smells, 0 nitpicks. Source findings only. No compiler, product import, collection, runtime, prototype, oracle, timing or RSS execution by this reviewer.

## Defects

### D295-R1, new debug-observer tests are compiled with their APIs absent

`crates/rdocx/src/document.rs:78261`, `crates/rdocx/src/document.rs:78263`, `crates/rdocx/src/document.rs:78289`, `crates/rdocx-oxml/src/document.rs:37`, `crates/rdocx-oxml/src/document.rs:33385`, `crates/oxml-opc/src/package.rs:3852`, `crates/oxml-opc/src/package.rs:3857`, `crates/rpptx/src/lib.rs:42630`.

The new primitive bodies are under ordinary cfg(test), or only default-template plus test. They unconditionally import/call the new observer APIs, while those APIs are present only under debug_assertions. Release-profile libtests therefore compile bodies against missing names, even when a filter would select an unrelated test. For example, the new OPC clone test calls begin_clone_work_observation in a release libtest where that associated method is absent. The new Native clone, scalar, registry and parser tests, the OOXML writer test and PPT primitive tests have the same mismatch.

Keep the observers debug-only as approved and align the debug-only test/helper compilation domains. Do not expose shipping observers in release to make the tests compile. This is a source-level configuration error, not an observed release compilation failure. The existing thousand-page CI command uses `--release --test regression_test`, which does not itself compile these libtest bodies. This finding does not claim that lane actually failed.

### D295-R2, CI Native selection accepts an ignored required member

`scripts/test_sprint_workflow.py:185`, `scripts/test_sprint_workflow.py:189`, `scripts/test_sprint_workflow.py:200`, `.github/workflows/ci.yml:397`, `.github/workflows/ci.yml:401`, `.claude/plans/F-X295-design.md:163`.

The Native lane validates only that each expected name occurs in `--list`. Actual selected outcomes and the no-ignore predicate are collected only inside `if lane == "binding"`. Native OUTCOMES is consequently empty. The following ordinary workspace test has no selected-member outcome join. Marking a required Native test ignored still leaves its list membership present, and a workspace run with that ignored member can exit0. The required Native selected-skip refusal is therefore not enforced by the shipping CI route.

The new synthetic outcome-validator test does reject a synthetic skipped row, but the Native CI path never calls that validator on its actual selected outcomes. Preserve the intended one-execution schedule and connect the real workspace outcomes or an equivalent actual ignored-member rejection to this lane. Do not turn collection into execution evidence or add a new whole-suite prefix prerequisite. The private LOCAL controller does execute exact cases and rejects ignored outcomes, so this finding is specific to tracked CI routing, not a claim that its unexecuted private31 batch already failed.

### D295-R3, failed-reader telemetry adds a position query forbidden by the contract

`crates/rdocx/src/document.rs:19530`, `crates/rdocx/src/document.rs:19536`, `.claude/plans/F-X295-design.md:322`, `docs/hld/03-architecture.md:3790`.

The new debug failed-read arm calls reader.buffer_position to measure its diagnostic extent. The preexisting cfg(test) A9 observation then queries the position again. The successful-read arm correctly consumes the namespace result and reuses the existing after value, but the failure arm adds a new query solely for instrumentation. The approved contract explicitly says to add no position query to measure product work, and the new HLD repeats the no-query claim.

Reconcile the failed-prefix observation with the actual allowed existing-position boundary. Keep incomplete/unknown extents explicit if that is the selected contract. Do not normalize failures, skip the original A9 observation or claim zero for an unobserved extent. This is a narrow contract/source discrepancy. NsReader.buffer_position is not alleged to be a Source callback or to produce a new product error, and no runtime failure is inferred.

## Authenticated source and admission identity

- Complete4626 tracked membership and every current file hash match source2 map8a0244da115e8f4c7954af0491b4a06a618d1abf27587cfba0d7ab8fbb70ad87. The Git working diff has exactly the21 declared paths. No source or tracked metadata was changed by this review.
- Approved plan43e1cec7a32780a38c3b27a9f4c2388501404d3f9f41d0ddbd17dece93cca244 was read in full, including the original16, five literal and ten primitive requirements, exact debug APIs, full original numerical protocols and rejected-allocation companion. Current CLAUDE, WORKFLOW, microscope and relevant HLD03/12/15 were consulted. Previously authored design material receives no new independent authorship credit from this implementation audit.
- Actual coherent CHECK3 receipt records child23301 exit0, true before/after source/tool/config/preserved-F286 guards and its retained stdout/stderr hashes. That is iteration typechecking only. Failed CHECK2 and the Source2 test-only field-comparison correction remain separate and preserved.
- Frozen LOCAL packet `/private/tmp/rdocx-s961-f295-local-preparation-1`: MANIFESTcdf8dd07c5c852b92fd90e2bfa3d74ef7977b0b19c66a37d8ea150a6d029fb9f,30 members, all exact. Controllerf3580eb77548192a7c0b0a2496b750f1c24d34c89cfc46636d945d9961e73729 and INPUTSc4f3092b55cca0ca6f669e31f7528981cc2e1ef50f3df8e193181b6b744123bd authenticate. Its source map equals the actual CHECK3 source map. All27 external pins, all selected tool hashes and the fresh-output absence authenticate at review time. Future artifact digests, PIDs and exits remain unknown.

## Reviewed scope without additional findings

**Instrumentation and ordinary behavior**: examined all twelve changed Rust owners. Eight explicit debug Clone bodies retain the declaration-order fields/variants and the release derives. Native model opening_clone, package private baseline/content-types source and Presentation25 fields remain copied in their original order. No extra copied-payload claim is assigned to Arc handles. Text/raw copied bytes are completed payload lengths, not allocation/RSS observations. The parser and writer closure instrumentation preserves existing read/validation/I/O order and first returned errors, subject to D295-R3's extra query.

The actual-site rows distinguish entered/Ok/Err-or-None/unfinished as appropriate. Fixed counter additions, extent additions and generations use checked arithmetic with invalidity on overflow. Inactive windows do not count, nested begins refuse without resetting, and ends deactivate before inspection. Infallible Clone entered/completed differences expose unfinished work. Writer Whole/Frame, outer/core and caller-paused classifications remain separate and nonadditive. The pause context uses a Drop restoration for the new writer context. Native cfg(test) meters, dependency-visible debug APIs, binding-local meters and installed PPT exports are not conflated. A missing consumer observer is not zero work.

**Control source**: inspected the31 literal definitions/selection names and their actual existing carriers. New primitive controls end observation before correctness inspection and distinguish real extra clones/scans/writers/parses from labelled synthetic incomplete states. The same count predicate rejects the actual extra operation after semantic assertions, and the final ordinary iteration restores it. Plain/property/nonempty RawXml inputs, Source core-only emission, required-child parser errors, malformed/duplicate metadata, preflight-before-ZipWriter refusal, scalar early/late selector/correspondence/resource prefixes and complete span-field comparisons remain concrete. These are source checks, not actual activation, work RED/GREEN, collection or execution claims. The old16 and inherited five literal bodies remain existing current requirements, not newly executed proof here.

**Catalogue and issue custody**: both old Python carrier prefixes are byte-exact. Original driver/builders authenticate to their retained source hashes. Under the explicitly selected CPython3.12 AST authority, the promoted complete recipe/helper AST hashes equal Word3d2331caae03dcb267a07405417f71b5b468b16f16c8cccf722032349cb16119 and PPT09b7d8c6a5be5ee7378f9a8176a5d4da43b9deb23dbea57aa6e0f19d2b0d61bd. Reviewed the identifier-only transformation/fixture alias proof and final-growth-only decorator, rather than treating the large source promotion as executed recipes. The two families retain252/248 keys plus audits. All eight issue authorities and13 embedded raw source members authenticate to their literal source hashes. Issue389 keeps five PPT/two Word logical destinations, and original378 fill exception, strict predicates/sampling, F407 average and F291/F294 timing authorities remain separate. Source mapping, collection, function and numerical acceptance are not interchangeable.

AST dumps differ when read with this host's unrelated Python3.14 AST shape. Rechecking source AST identity with the actual selected3.12 authority matches both expected hashes. No recipe changes or product results are inferred from that tooling-version difference.

**Private controller**: read the complete controller, helper, handoff, inputs and reference-only Word collection applicability. Fresh output ownership precedes journal writes. Actual PID/wait exit and raw paths are retained before fallible enrichment/postguards. First failure stops and interrupted processes are restricted to owned process groups. Full source, tools/config/HOME, explicit profile override rejection, FX237_PROFILE_INPUT absence, retained/current artifact hashing and exact listing/single-pass summaries are present. Native25/default non-extension binding4/fresh ordinary DEV PPT2 are separate actual producers. Historical execution paths become nonlive only before later legitimate producers, while retained binaries stay guarded. Wheel/RECORD/product/full-site custody and same-process import identity are concrete. The old F302 Word wheel is explicitly collection-only with unchanged binding/export payloads and different current Native/OXML instrumentation, without current function/count/ABI credit. The formatter has an explicit bounded twelve-owner update/receipt path. No actual formatter/Cargo/collection/installed invocation was performed by this reviewer.

**Structure, OOXML, lifecycle and final scope**: zero additional source defects found in public signatures, source preservation, schema ordering, retained owner/Field publication order or release Clone value behavior. No new trait/module/cache, generic interface or shipping policy is introduced by this diff. All three declared HLD files are updated. The HLD description of no position query is covered by D295-R3. Actual fmt, Clippy and all runtime remain pending, rather than presumed successful.

## Pending gates and pass boundary

The source is not clear for completion or provider unblocking while these findings remain. Actual LOCAL31, complete500+2 collection, eight source-custody nodes, seven policy methods, scoped verification, clean affected independent review and integrated provider ancestry remain required. Full original functional/numerical/native/schema/public/typing/package/WASM/hash/pixel/F286/memory and consolidated timing obligations remain pending. This audit adds no hosted prefix gate, new cap or numerical threshold.

Review pass ends with this file. No remediation or author work occurred inside the pass.
