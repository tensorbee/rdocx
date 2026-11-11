# F-X304 manual root borrow contract review, pass 1

Independent reviewer: cell_picture_review. New preparation author: scope_successor_design_review.

Result: 0 defects, 0 smells, 0 nits in the new finite PPT source-contract closure. This reviewer authored the original batch B draft, which receives no new independent credit. This is not an implementation microscope, whole F304 approval or runtime safety result. No code, parser, product, import, compiler, thread, test, native application or canonical artifact was changed or executed. Only this private review file was written.

## Authenticated input and inventory

Read the complete `/private/tmp/s961-f304-manual-borrow-closure-1` packet, its structured inventories and the actual affected source and locked primary PyO3 paths.

- MANIFEST.json: `9da2b9621f55b28ae9def99a675c733bacd846150f6bff22dabb161f44b349d5`. All 6 member hashes and lengths match.
- REPORT.md: `5ee2c0ea026b69c580af5e382ed19f51ede266314e8fff79aa474b7abe80be16`.
- SOURCE_PINS.json: `466666cb3a8d26ed728059fc79869c41ba88f9d34b071e548a5df6998f64cbf4`. All 24 current source/primary inputs match. The packet does not assert a clean canonical tree. Assessment binds these exact bytes rather than treating its HEAD label as whole-tree or implementation evidence.

Independently reconciled every recorded production acquisition to its actual source line and the callable grouping: 326 sites in 258 functions, comprising 226 shared and 100 mutable acquisitions. The per-file totals are 24 DML, 19 presentation, 81 shape, 91 slide, 54 table and 57 text. CALLABLE_ROSTER's sites partition the 326 records without omissions or duplicates.

The complete lexical list has 347 acquisitions: those 326 roots, 17 cfg(test) acquisitions and 4 non-root production objects. A raw textual search additionally sees the commented proposal at `crates/rpptx-py/src/presentation.rs:5372`, which is not executable code. The four excluded production borrowers match the license and shape-value objects at `presentation.rs:2078` and `shape.rs:1707`, `:1728`, `:2191`. The finite current roster is source navigation evidence, not a Rust compiler, future-alias proof or count of observed conflicts.

## Assessed categories

### Root acquisition and error channel: 0 findings

Locked `pyo3-0.29.0/src/instance.rs:1618` and `:1655` expose the current panicking borrow methods. Its `:1672` and `:1684` provide the proposed fallible alternatives. `src/pycell.rs:729` and `:760` convert the actual borrow errors to RuntimeError with the proposed distinct shared/mutable conflict messages. The proposal retains acquisition kind and each site's original error phase. It does not add a core Mutex, waiting policy or unsafe Send assertion.

Generated root receivers already use fallible guards through `pyo3-0.29.0/src/impl_/extract_argument.rs:207` and `src/pyclass/guard.rs:104`, `:644`. Explicit Py<Self> and child-owner acquisitions still require their real manual changes. A PyResult return alone is correctly not treated as evidence that an existing borrow is fallible.

### Scalar propagation and successful API values: 0 findings

Verified all 40 RETURN_PROPAGATION entries against their named source functions. The only direct production root borrowers without PyResult today are AppProperties::read at `crates/rpptx-py/src/presentation.rs:335`, CustomProperties::__len__ at `:596` and CoreProperties::read at `:695`.

The proposed closure includes the 21 App getters, 15 Core getters, Custom length and 3 private helpers. It retains successful Python values and absence/default behavior while propagating a real acquisition error. In particular Core text's default at `presentation.rs:719` and revision's parse/default/clamp at `:827` occur only after successful read. Setter validation at `:834` remains before the original write phase. The proposal does not silently convert a new PyErr into None, an empty string or zero. Actual macro/type/stub compatibility remains to be compiled and tested.

### Index remapping and first cause: 0 findings

The actual `SlideCollection.index` at `crates/rpptx-py/src/slide.rs:1529` maps extraction and validation failures to its existing membership ValueError. The proposed real shared root acquisition immediately before the validation mapper lets an actual mutable-root conflict propagate before that mapper. Retaining that guard makes the nested shared validation compatible, while preserving extraction, foreign-owner and stale/collection behavior. This is an explicit additional shared acquisition, not error classification by exception text or suppression of existing data refusals.

### Detached capture, guard lifetime and publication: 0 findings

The three structural source routes at `crates/rpptx-py/src/slide.rs:1355`, `:1390` and `:1545` have concrete staging/prepare/publication boundaries. The proposal retains the actual mutable root guard continuously across native detach and attached publication. It captures only native references and owned indices/arguments in the detached work, with Python extraction, error conversion, survivor proof, path capture and result allocation remaining attached. It does not drop/reacquire the guard between proof and publication.

The real result-before-publication order at `slide.rs:1384` and `:1424` stays required. Save's PDF rejection at `presentation.rs:1002` remains before native work. New/from_bytes publish no root until success. Locked `pyo3-0.29.0/src/conversions/std/slice.rs:32` admits immutable PyBytes for the existing byte-slice input. The proposal correctly distinguishes the broader Cow extraction at `:48`, rather than silently changing accepted Python inputs. Exact closure captures and Send/Sync/Ungil acceptance remain an unperformed build obligation.

### Existing intervals and callbacks: 0 findings

Actual signing already detaches at `crates/rpptx-py/src/presentation.rs:974`, and signature verification at `:991` uses a shared interval. Their existence is treated as source context, not a newly observed panic or an F304-created hazard. Property-view creation at `presentation.rs:1028` need not access native state merely to retain the Python owner. Actual later child-state acquisition remains checked.

Locked `pyo3-0.29.0/src/marker.rs:561` requires Ungil and reacquires attachment after the closure. This alone does not prove callbacks stayed out or that conflicting operations overlapped. The proposal preserves that distinction and does not move Python callbacks, conversions or error-object construction into the native closure.

### Decisive controls and remaining evidence: 0 findings

The existing helper at `crates/rpptx-py/tests/test_documented_examples.py:1080` exercises Python progress, with actual iteration and cleanup behavior. The proposal does not equate progress with a root-conflict witness. It separately requires actual guard overlap, shared-read success during shared intervals, checked read/mutation conflicts during exclusive intervals, scalar propagation and the index discriminator. It retains held/fresh/stale state, atomic refusal, native first causes and saved/reopened equivalence before qualification.

These are future obligations. No panic, deadlock, overlap, GIL release, generated-wrapper acceptance or preserved package result was observed in this review. The Word constructor/stream and borrower obligations remain outside this finite PPT closure and are not discharged. HLD03/10/12, installed API/typing, both-family runtime, hash/pixel/source/resource/publication and consolidated final gates remain pending. No user decision, threshold, source allowance, public success API or implementation permission follows. Review ends here.
