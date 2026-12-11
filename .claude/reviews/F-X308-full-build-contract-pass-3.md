# F308 O1 affected source-contract review, pass3

Actual author: Codex, s96_parallel_readiness. Independent reviewer: Codex, scope_successor_design_review. Review only of Source4's O1 remediation and introduced effects. No own inherited preparation receives new independent credit.

Input REPORT SHA256 36bfefb264046dc9e7c14a35125cc9db8211680ec4f0dc247b9cb8a2bde86d80. MANIFEST SHA256 898e33c3435d7ff1b12dbebee061dd250a9fc2c73d41fdb42b7dbdab0bc3855e. DELTA SHA256 3dcd8856a7a16d8987e35f6d5180418334e522c49678339ae7332bddb664b056. All12 members,110 current pins and9 preserved contexts authenticate. The report delta exactly equals DELTA.patch. Original D308-F1 and D308-O1 reports, Source3 and the explicit two later canonical metadata drifts remain separate preserved identities.

## Verdict

D308-O1's observation mechanism is closed at the source-contract level. One introduced narrow defect D308-P1 remains in the installed registrar visibility. 1 defect,0 smells,0 nits. No product compilation, imported endpoint or memory result is claimed.

## D308-P1: the exact Python diagnostic function is private to the child module

Locations: /private/tmp/s961-f308-full-build-contract-4/REPORT.md:140. Actual registration route: retained Source16 crates/rdocx-py/src/lib.rs:138 and :139, pinned by this packet. Existing same-route functions: retained Source16 crates/rdocx-py/src/document.rs:8474 and :8479, and current crates/rdocx-py/src/document.rs:78. Locked macro behavior: pyo3-macros-backend-0.29.0/src/pyfunction.rs:401 and :451.

The new proposal requires adding a module-level diagnostic in rdocx-py/document.rs and ONE wrap_pyfunction registration in its parent lib.rs. It gives the EXACT Rust signature as bare `fn memory_bundled_font_sources(py: Python<'_>, documents: &Bound<'_, PyTuple>) -> PyResult<String>`.

That signature is module-private. The parent registrar cannot access the child function's generated PyO3 companion module through `document::memory_bundled_font_sources`. The locked macro takes `vis` from the original function at401 and emits `#vis mod #name` at451. The pyfunction attribute therefore does not implicitly make this private function accessible to lib.rs. Existing same-route helpers explicitly use pub(crate).

Close this exact visibility in the private artifact's selected signature so the promised installed endpoint can be registered. It does not require a second Python function, new shipping API, new module or wider retention authority. The rest of the return/schema/loan transport need not be redesigned. This is an actual callable-contract issue, not an observed compiler error or a reason to repeat old source/runtime tests in review.

The independently read locked macro source is15,986 bytes, SHA256 6869674c22ffd5c34f770bf88ab2d6cecaa04c71a8e00ddd25725de512ea0de2, under /Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/pyo3-macros-backend-0.29.0/src/pyfunction.rs. This supplemental source read does not change the frozen110-row input map.

## D308-O1, resolved in the finite proposed mechanism

The exact lower API and public-private-artifact records at REPORT:87 to :109 now cross the actual font.rs/bundled_fonts.rs privacy boundary. They use outer get only and actual borrowed state. Registry/base/manager/output records distinguish compiled, uninitialized, bound, preexisting and actually supplied roots. Typed and erased wrapper edges join one backing without being added as two allocations. Actual selected slices, String/Vec capacities and database metadata are observed without AsRef, Debug, font getter clones, Arc/Weak ownership or parser demand. Opaque fontdb/allocator/source costs remain unknown rather than invented zero.

The real event arrays at REPORT:112 to :116 distinguish calls, initializer entry/completion and actual allocation/decoder/selected-slot completion. These events do not purport to measure byte allocation or prove output. Checked overflow makes qualification invalid without introducing a new product error. Counters/fixed storage remain private overhead and calibration debt. Observation follows joined owned work, not a concurrent timing window. Omission guards precede actual constructors and no cache clear manufactures absence.

The exact Engine method at REPORT:134 crosses the actual private Engine::font_manager field boundary, current engine.rs:3078. Native's concrete JSON aggregate at REPORT:124 to :138 obtains only actual already-present roots and supplied held results. It uses the same lower schema, preserves lock/loan ownership and labels incomplete supplied roots rather than treating an empty slice as absence. Temporary/live staging observations remain real host/producer observations, not reconstructible dropped state. Old reusable-context buffers keep their separate census obligations.

The proposed installed function, apart from D308-P1, takes real tuple members as held PyRef loans, borrows actual PyDocument.inner and invokes Native with no fabricated held-layout owners. It does not call from_document, clone products, detach a callback or construct a Document for an empty tuple. Existing Native cfg(test) census and installed Source16 exports are correctly distinguished. Current PyDocument.inner is actually crate-visible and holds a real rdocx::Document at crates/rdocx-py/src/document.rs:8413/:8414. Native WordLayoutResult.layout is public at crates/rdocx-layout/src/lib.rs:341, so real output font slices are available without a FontData getter clone. Lower unit tests are not relabelled Native/installed evidence.

## Other affected categories

0 additional defects in return/schema lifetime, noninitializing access, real-counter placement, sole Native-derived policy, original static eager fallback, preexisting NORMAL_FONT_DATABASE exception, F300 standalone/composed ownership or preserved final gates. Actual target allocations, opaque backing/RSS, constructor source inverse, artifact/installed registration, positive/absence/history/cold/partial/all demand and ordinary/private qualification remain implementation/final evidence. No universal physical-byte theorem, numeric cap, deciding subject or allocator proof was added by this review.

The unchanged feature/export/profile/allocator/decoder clauses retain only their prior review scope. Their original promotion/target/error/output gates are not called passed here. Both earlier1D findings and review1's real final metadata guard failure stay retained. The current Source4 two metadata advances do not rewrite that historical refusal.

## Custody and end

An initial stdlib audit helper mistakenly treated a metadata-drift list as source-pin rows and raised KeyError before completing authentication. The corrected helper read only the two actual pin groups and authenticated all110+9 plus all12 members. This is a disclosed source-reading utility error, not a product result or changed input.

No code, canonical file, candidate, fixture, prior report or source pin was changed. No product import, decoder/font/ZIP/XML operation, compiler, test/prototype, native/render, controller, timing or memory run occurred. Only this private review file was written. End the affected pass and return to Root for a separate author signature correction. No remediation or whole F308 approval is performed here.
