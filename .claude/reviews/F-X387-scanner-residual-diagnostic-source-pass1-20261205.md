# F387 residual scanner diagnostic source review

Defects: 0. Smells: 0. Nitpicks: 0.

Independent complete temporary-delta assessment after author END. All 47 local manifest members and modes authenticate. Diagnostic Text SHA256 4997a710731eb9c66cd80ebcee7308d76f45e468dda5749231672ea83c49d2a9. No source, progress, runtime or state action occurred.

All source citations below refer to `.claude/scratch/F-X387-SCANNER-RESIDUAL-DIAGNOSTIC1-20261205/text.DIAGNOSTIC.rs`.

The cfg(test) gate selects exactly the single complete scanner thread name (:3225-3228), matching SCANNER1-SELECTORS.json. The 17 fixed print sites comprise nine reached complete=false writes, existing constructor entry/initialized-state/finish observations, two Revision caller observations and one shared-helper gate marker. They disclose fixed labels and booleans only. No XML, attribute/text value, address, Source handle, model walk, parser, extra product getter or explicit lock is added.

Constructor observations leave all original initializers intact, including the existing initial_paragraph complete=true and for_output observation.is_some assignments (:7358-7590). They observe those assignments rather than setting or healing flags. All nine loss prints precede the unchanged original false write in its existing branch (:8472-8503, :23518, :23616, :25090, :25669, :25706, :34517). Conditions, checked operations, counters, continuation behavior and return/error order remain exact.

The Revision-before observation is inside the existing producer.as_mut().and_then loan, before its existing input_range and child_reader operations (:34218-34231). It does not add a parent borrow across the child. The Revision-after observation occurs after the existing from_raw_with_read_output_observed(...)? returns, reading only the already-held producer flag and parsed Option presence (:34232-34241). The original error still returns before that later observation. The after complete=false value can also mean producer absence through the disclosed unwrap_or(false), so it is not by itself proof that a present constructor changed state.

The shared helper adds only its disclosed positive scanner gate marker (:74636-74640). The whole test module is correctly not described as byteexact. All 33 Text functions in the 39-case roster retain their complete spans, and the other 16 leased source-map entries remain exact. No assertion, source recipe or negative domain changes.

Both complete forward/inverse patches apply exactly in memory. Reversing all18 recorded replacement pairs, including the thread helper insertion, independently reconstructs the exact normal source SHA256 f17323dc02fa255db5c176cfe4aae6567b71655c8b63f686934127b3b1922547. Saved normal progress d09bdccf4349fa46f8cc465fbbe5b1e953e9dfd2176459b80eb5979391ff6d11 is authenticated. No normal-role, full39, provider or runtime credit is awarded. The scanner1 method is outside this source pass.

END. No remediation started.
