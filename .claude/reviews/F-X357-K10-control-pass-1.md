# F-X357 K10 pristine control, pass 1

**Reviewed:** Canonical `.claude/scratch/F-X357-K10-pristine-control-review1-20261128`, manifest `6c729a868378769413f68d153250360ab2710ca12c7a0102c4933a5e7b5df563`, all three members authenticated. Native before `b2285de703043692b6ddcf509dee1e6d12f9874c445e2df27336ba8520938926`, after `57c4602a8e59d1d8d0f9db24791124b4b9ed5cf07046056c65d6bb9705e9aefe`. Citations refer to the immutable after-image.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. The safe deciding K10 control is supported at source level. Pristine runtime and fault sensitivity remain unqualified.

The only functional change is inside existing `styles_append_declines_results_longer_than_the_generated_part`. It obtains the actual conservative full-publication bytes and applies the existing actual source-root replay (`document.rs.after:67657`). The temporary plan is dropped before the observed flush. It extracts the real generated new-style suffix and requires a checked `source.len() + conservative_suffix.len() > conservative.len()` at line 67663. This closes the earlier ambiguity between normalized public-helper length and the actual classifier's conservative bound.

It parses actual source and conservative models through existing CT_Styles::from_xml and supplies those models, the real authored model and the exact actual byte operands to the existing private classifier (`document.rs.after:67670`). The Result must be Ok before the independent None assertion at line 67680. No phase flag, fake model, new hook or returned product range is used to invent this premise.

The classifier itself only scans/proves and returns an optional range pair. This direct control precedes Native publication and suffix copying. If the isolated K10 fit-removal fault admits the otherwise qualifying oversized input, its actual Some result can fail this assertion before the unsafe publisher path is entered. That is a real predicate assertion, rather than relying on an out-of-bounds panic. The source does not establish which gate will decide an unexecuted variant. Pristine and variant actual first results still require inspection.

All old normalized full-fallback, outside-normalized-length, output-equality, actual observed decline and no-copy assertions remain at lines 67684 through 67698. The new conservative premise complements rather than replaces them. The global normalized full-writer helper, append classifier, public/shipping code, current source semantics and every other test body remain unchanged, apart from adjacent blank-line removal.

The separate full working microscope may carry its original frozen product scope forward through this strictly additive test delta. Previously qualified Native36/37 functions are not changed. This review does not claim the newly affected negative selector has run or that K10 is killed. Actual current pristine qualification is still required before its fault, with compile/setup/guard failures and earlier masked outcomes kept honest.

Only this review was written. No source, compiler, product, target, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
