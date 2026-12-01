# F-X405 Q1816 original C9 error-wrapper causal review, pass 1

Verdict: one test-oracle defect, Q-S961-INT-1816. Defects: 1. Smells: 0. Nitpicks: 0. The actual failure does not establish a product refusal or wrapper defect. The test compares a Native Error display against a lower OxmlError display while the existing Native wrapper is behaving as defined.

This is an independent causal classification of a frozen source/runtime result, not remediation. Only this report was written. No source, progress, canonical plan, Cargo, runtime, target, probe or controller action was performed.

## Bound evidence and actual result

Read Source29 HANDOVER and the focused runtime HANDOVER before logs/source. Authenticated all33 Source29 members against manifest `31e066564a02e94fdb541ebde11b920bd0a2648c5cfa3c7ce2c039f0469181ed`. Authenticated all111 actual execution members at `.claude/scratch/F-X405-Source29-directed-native-preparation2-20261201/EXECUTION1/MANIFEST.json`, SHA-256 `9d6d002c793a042c7ffa0758993f89c89c39e2d57bbc1e3c2a414e53b1df61c5`. Read actual body stdout/stderr and END, including guarded source identity and actual independent outcomes.

Root owned66366 actually waited1 after all12 children ended. Two fresh default artifact builds and five exact catalogues qualified. Four complete controls passed: source-order Field setter, inline Control setter, lower C9b held storage, and Native fixed409/1389 C9b. Original344/1084 C9 BODY-04 ended101. No retry or new runtime was performed by this review.

BODY-04 stderr identifies the assertion at frozen `crates/rdocx/src/document.rs:89662`. The exact observed left value is `OXML parsing error: invalid value: Body raw namespace output exceeds admitted source work`. The expected right value is `invalid value: Body raw namespace output exceeds admitted source work`. This is the actual first failing assertion, not an inferred later tail.

## D1, Q1816: assertion uses the wrong error layer

At `crates/rdocx/src/document.rs:89661`, staged.to_bytes_in(Some(&capture)).unwrap_err succeeds and returns the Native Result error. The next assertion at `crates/rdocx/src/document.rs:89662` compares that error's to_string against the lower-only spelling.

The immutable Native enum at `crates/rdocx/src/error.rs:10` declares the display prefix `OXML parsing error: {0}`, with its Oxml from-conversion at line11 wrapping rdocx_oxml::OxmlError. The lower shared error enum at `crates/oxml-core/src/error.rs:22` declares `invalid value: {0}` for InvalidValue(String). Lower lib reexports that same error module/type at `crates/rdocx-oxml/src/lib.rs:33` and line35. These immutable definitions independently match Source29's roster.

The actual Native to_bytes_in at `crates/rdocx/src/document.rs:33750` returns the crate's Native Result. Its real inherited preparation and terminal refusal checks propagate lower errors through the existing from-conversion. The observed wrapped message therefore agrees with the defined API layer and lower cause. No source evidence supports stripping the wrapper, changing the product enum, selecting Error::Other, relabeling refusal, or changing namespace/source/account policy to satisfy this assertion.

Recommendation for the bounded normal remediation phase: correct this one oracle to assert the nested typed shape `Error::Oxml(rdocx_oxml::OxmlError::InvalidValue(...))`, then assert the exact existing Body refusal cause inside that established variant. Keep a separate full Native display check only if useful, with the existing prefix. Do not strip strings, classify failure by matching a message alone, accept arbitrary Err, suppress this assertion or turn it into an early return. Preserve the product conversion and public error contract.

This is a fixture/oracle classification defect, not a new product semantic RED. It was missed by the prior static affected assessment and is now established by the actual qualified BODY-04 frontier. A source-only repair must receive its own genuine affected review and actual bounded rerun before qualification.

## Fixed input, reached premises and unvisited tails

The original test at `crates/rdocx/src/document.rs:89636` retains its actual344-byte source and calls the exact1084 complete-reader prefix helper. The actual run reached and passed the fixed source length, memo-state setup, contextual prefix, primary false assertion and sticky-parent assertion before this failure. That supports the intended original primary-refusal classification. It does not turn this original case into a successful kept-primary/fresh-reference-only witness.

The actual outer save rejects: unwrap_err completed before the bad display assertion. However the following original-case capture.finish assertion, model/package/source-byte and memo custody assertions, and `fx405_c9_healthy_kept_paths(false)` were not reached in BODY-04. They remain unqualified for this exact original case. No later old-tail success is inferred from the earlier rejection.

Native C9b BODY-05 passed its entire distinct409/1389 control, including its own manual primary/fresh-reference qualification, actual opaque selector, final refusal and healthy Some/None/custody/save-reopen partners. Lower C9b held storage and both new setter controls also passed in their independent bodies. Those outcomes retain their actual scope. C9b's larger original literal/account and separate healthy input are not substitutes for the original344 tails, and its PASS does not justify adjusting either fixed profile.

Keep344/1084,409/1389, all literals, held-input selection, actual primary/reference schedule, accounts and error order unchanged. No learned count, new allowance, Source permission, namespace parser/writer repair or baseline change is indicated. After a reviewed oracle-only correction, execute the exact original test to qualify its remaining tails. Reuse unrelated already applicable product evidence only through unchanged closure, without claiming whole feature or provider readiness.

Defects: 1, Q-S961-INT-1816, typed error-layer oracle. Smells: 0. Nitpicks: 0.

END. Return to Root for a distinct bounded normal test remediation phase. No correction performed.
