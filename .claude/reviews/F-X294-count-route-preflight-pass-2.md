# F-X294 count-route affected preflight pass 2

Independent reviewer: cell_picture_review. Preparation author: scope_successor_design_review.

Verdict: **0 defects, 0 smells, 0 nits** in this affected source-only review. The loaded-module admission correction is consistent with the declared route and identity contract. This verdict supplies no execution lease, actual admission, functional count result or timing qualification.

## Scope and authenticated identity

Reviewed the complete successor handoff, report, driver delta, applicability, pending commands and bindings, both route/context/adoption sets, and the affected full driver/outer-controller association. The unchanged prior mechanisms reuse `.claude/reviews/F-X294-count-route-preflight-pass-1.md`. This pass does not repeat the earlier review of the P3 Rust instrumentation or infer a new result for it.

Packet root: `/private/tmp/rdocx-s961-f294-count-route-preparation-2`.

- MANIFEST.json: `a72d255c6a61c0e2efd6382ee90054fa218c858495002f7505d675b8d52f07e2`.
- All 22 manifest members matched their declared SHA-256 and byte length.
- INPUTS.json: `bb074b4aa466b536605dc52271da7b5f8bf69c135f71af3235dfcfb279e4589a`.
- runtime/count_driver.py: `6d5c6c5e169a3794a2cfd31e838d3cb459d8fa5990129bfb92386e95e6c86a39`.
- DRIVER_ONLY.patch: `39eb6ed4118c601fac4d06265ebee483ec584df70b1b60850c3695e27959848e`.

Independently parsed both driver sources and compared their AST after removing `admit`. They are equal. Compared actual predecessor bytes for the outer controller `fe25b124c336818543271c1c4b9e337bee04f4c455bad02817784bd7c1aa387c`, launcher `773725b438ace974523e39eb609dea0c895d19b1519f98aa01c3992c6fbfce1b`, collector `9ea077931dc0c97a0b365b58ac26aa29f32787383206a9b08e7553bc3f965e5b`, and original issue factory source `20f8d5417ee5f937af792bcfbc3add61ad9ee371f36dc97cdf414260a5913370`. All remain equal. This supports the narrow applicability statement at `APPLICABILITY.json:18` and `REPORT.md:24` under the packet root.

## Affected assessment

1. **Payload and loaded-module guards: 0 defects.** `runtime/count_driver.py:54-65` first requires route/context module-map equality and hashes every permitted module payload. The loaded branch then requires both core modules, enumerates every actual `rdocx` namespace entry, rejects unadmitted names, and requires a string file path resolving to the authorized path for that exact name. Missing core modules, `None` entries, unexpected names, redirected paths and changed payload bytes fail. Permitted lazy modules can remain unloaded. No import was added to manufacture inventory membership. The initial fresh-process namespace check remains at `runtime/count_driver.py:175`, the immediate post-import check at `:176`, and the final loaded-state check at `:238`.

2. **Request, role, source and actual-child association: 0 defects.** The unchanged `runtime/count_driver.py:26-53` binds the external context, actual producer/install exits, count-only role, interpreter, source/provenance, artifact adoption and ordinary reference identities. `:73-95` binds the exact row, role, admission, driver, source-map digest, output, fixture, controlled launcher prefix and actual argv. The outer controller creates the pinned request before launch at `run_count_cohort.py:149-159`, records the actual PID and completed exit before post-observation at `:89-101`, and checks the driver's actual PID, completion and one target call at `:160-164`. The correction changes none of these mechanisms.

3. **Whole-subject custody and successor route data: 0 defects.** Both 4,505-file source maps are exactly the predecessor maps. Independently hashed all listed files, checked complete physical source membership and absence of symlinks, and verified all 90 provenance pins plus runtime/template pins. Each unchanged subject site has the exact 19-file physical inventory. Each installed RECORD has 18 rows with valid encoded SHA-256 and size values for its hashed entries. Each wheel has 14 unique members and its 10 product payloads equal the installed bytes. Both context/route module maps agree, both new route private-script maps name the actual four successor runtime files with their exact hashes, and the executable-candidate hashes match their files. This is bounded static authentication of the actual data consumed by `run_count_cohort.py:48-66`, not a new artifact build or install claim.

4. **Fresh admission and adoption boundary: 0 defects.** At review time neither `route-admission-2` nor `public-counts-2` exists. Both adoption templates retain `count_functional_admitted=false` and `timing_admitted=false`. Both pending contexts retain null artifact-adoption path/hash. The pending external bindings also lack actual context/adoption authority. The unchanged controller requires the exact new admission paths, current script/input identities, two successful actual children and raw/guard joins at `run_count_cohort.py:121-145`. It cannot reuse the old completed admission as the successor admission. The original ordinary timing route remains byte-exact at SHA-256 `4433059f46b86fb0d7754a68d319761fd667811146074ba5cce8c5a9e06c7de7`.

5. **Failure retention and classification: 0 defects.** Independently authenticated the original COMPLETE, CHILD and report hashes recorded in `ACTUAL_FAILURE_CLASSIFICATION.json`. They retain outer exit 1, actual child PID 40565/exit 1, `active_phase=product_import`, `recording_complete=false` and `target_compare_calls=0`. The actual generic failure does not identify which lazy module was absent. The successor correctly labels the `enum.dml`/`enum.section` explanation as source-derived at `REPORT.md:7-9`, rather than inventing a per-module runtime observation or functional RED. No product factory, comparison or collector result follows from that prefix.

## Limits and handback

All source reads, hashes, ZIP/RECORD inspection and AST comparisons in this review used filesystem or Python standard-library analysis. No prepared driver, launcher, controller, admission, collector, product import, factory, comparison, test, build, install, native app, clock or RSS measurement was executed.

Fresh two-child admission, explicit Root adoption/context bindings and the separately authorized count-only cohort remain pending. The ordinary reference and private instrumented artifact retain their original producer/source identities. This pass does not relabel them as final integrated artifacts. The original 48+24 numerical protocols and all final Source, resource, held-owner, schema, native, hash, typing, package, WASM and RSS obligations remain unchanged, as retained at `REPORT.md:44`.

The affected review ends here. No remediation or additional confirmation pass was performed.
