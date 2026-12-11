# F-X383, all aspects, microscope pass 1

Reviewed: frozen working diff against Base4925e30e43d5987905951920f56498c59f52f756, six files, 702 insertions and 4 deletions. Verdict: 3 defects, 0 smells and 0 nitpicks. The defects are missing approved discriminators, not established production failures.

Worker-relative citations refer to /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x383-codex/. Canonical plan citations refer to the sprint worktree. Read the canonical microscope command and generated adapter, approved plan including Q798/Q799, worker acknowledgment/progress, freeze record, complete diff, affected HLD sections and both actual helper callers. Authenticated all six frozen file identities before and after review. comparison.rs remains1a5bfefa1446f8ce0c6aee799267b6f5465bb6bcddc5f50bfd09e0a4ae3ca6c7. I authored none of the implementation. Only this report was written. No compiler, tests, formatter, project/controller import, process probe, target or held-tree access occurred.

## Defects

### D1. Strict-source regression never supplies an equal-text distinct physical owner or rebound context

Worker crates/rdocx/src/comparison.rs:25535 creates exactly one RunSource from one actual run. The positive publication at :25544 supplies that same source twice. Its negatives at :25574, :25593 and :25607 change ordinal, change payload, or repeat the same returned physical range. Those are useful controls, but they do not exercise the equal-text different-owner or alias/rebound-context refusal promised by canonical .claude/plans/F-X383-design.md:95, C6 at :108 and the physical-publication consumer map at :62.

A source association reduced to matching decoded text can pass every new case because the only actual owner supplied is the expected one, while the changed-text negative differs semantically. Comparing the positive leaf owner pointer with the same original run at :25572 does not introduce a foreign owner. The current case therefore cannot establish A383-5's cross-owner/context boundary.

Recommendation: extend the existing carrier with independently issued distinct physical owners having equal decoded reference text and with an actual alias/rebound namespace context. Drive the existing real publisher/transaction validation boundary that owns those associations, preserve a qualified positive, and assert the real wrong-owner/context refusal and unchanged destination state. Do not require a helper to invent authority it does not own, add a public API or use an assigned pointer as issuance. Existing wrong-ordinal, changed-payload and duplicate-range controls must remain.

### D2. Public installed recipe does not observe any held handle across reference comparison

Worker crates/rdocx-py/tests/test_python_docx_parity.py:1859 opens the original and snapshots only strings. It calls compare at :1862, then uses newly opened resolution documents at :1867. No supported handle is retained across successful comparison, resolution or a refusal. The Native public test at worker crates/rdocx/src/comparison.rs:25387 similarly compares and reopens owned documents without supplying a binding held-handle witness.

Canonical .claude/plans/F-X383-design.md:96 explicitly requires supported preexisting handles and held/fresh observations for these valid reference pairs, while :65 names installed wrapper staging/commit/install and :109 retains lifecycle parity. The added recipe can still pass if comparison publishes correct bytes but breaks the existing handle invalidation or failure-retention behavior. Correct destination strings from freshly opened copies do not observe that contract.

Recommendation: in the existing installed Python carrier, acquire supported real handles before the reference-containing public comparison and check their existing post-success stale/live behavior against fresh handles. Add an applicable ordinary refused call/no-op control retaining the proper actual owner and bytes. Follow the current wrapper contract rather than choosing a new invalidation rule. Preserve the literal two destinations, saved/reopened results and zero actual revisions on recompare. Run the affected installed cases later with real installed provenance.

### D3. First-error test does not distinguish checked admission before opaque shape

Worker crates/rdocx/src/comparison.rs:25354 tests malformed references and opaque payloads separately, checking only is_err at :25367. The joint fault at :25379 combines an unknown reference with a bad range and merely asserts that the result is not the range message. It contains no opaque event. With GeneralRef now admitted by the shape gate, moving checked model parsing after shape but before range can satisfy every one of these assertions. An opaque-shape error also satisfies the current not-range assertion.

The approved contract requires checked parsing before shape and range, including simultaneous lexical/shape/range faults, at canonical .claude/plans/F-X383-design.md:34 and :94. Its semantic mutation schedule at :131 explicitly includes reordering checked validation. The current test does not discriminate that planned wrong implementation.

Recommendation: add a compound malformed-reference plus independently opaque selected-leaf payload, optionally also an invalid scalar range, and require the actual checked-admission Error::Oxml outcome before the shape Error::Other. Retain a valid opaque-only control with its actual shape outcome and the current valid-reference range controls. Do not accept any error or only not-range as proof of the first cause. Later compiled mutation must establish the discriminator is reached, then restore the exact fixed source.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Aspects without a production finding

The production diff removes the unused single-Text counter and admits only depth-one Text or GeneralRef events at worker crates/rdocx/src/comparison.rs:14070. Checked source_content_model still runs first at :14047. Actual lower checked run parsing retains Word/XML validation before decoding, and core reference validation accepts only the existing XML1.0 numeric and five predefined references. Selected decoded text remains the scalar authority, bounds are checked before chars slicing, selected values are escaped once, and existing qualified shell/xml:space rewriting remains. No public signature, trait, generic, module or new Source read is introduced.

Both actual source_text_fragment callers were inspected: emitted_fragment_leaves at :13519 and preserve_run_source at :14228. The change does not replace their physical slot/context selection, typed role validation or final publication checks. No new panic, arithmetic or OOXML placement defect was found in this bounded production delta. Existing empty leaf handling and opaque-event refusal remain intact.

The Q799 textbox correction stays test-only. It requires exactly two actual revisions of the expected kinds, the actual TextBox StoryId, exactly one qualified physical txbxContent, both saved revision wrappers strictly inside that owner, decoded ampersand/plus payloads and both literal saved/reopened textbox destinations. It preserves the opaque sentinel and zero actual revisions after recompare. It does not alter revision projection or use package-wide substring presence as selected-owner proof. The corrected test has not yet run.

All three listed HLD files describe the current selected-leaf mechanism and separate Native/installed/CLI qualification without claiming runtime completion. The Python and CLI test additions include simple and complex body/header pairs across Run, Word and Character, real public resolution, reopening and actual revision-count checks. Their remaining execution is not inferred from static inspection.

## Evidence boundaries

Read the three actual old regression failure logs. The public case reached admitted comparison and failed the old opaque-mixed-events gate. The private scalar matrix failed that gate, and the valid reference with bad range failed shape instead of reaching range. These remain distinct semantic old-source observations, not compile failures. Root reports four initial focused fixed-source passes. Those do not qualify the subsequently corrected owner test or other unrun rows.

Corrected owner/complex execution, installed Python and CLI, meaningful compiled mutants/restoration, scoped checks, affected independent re-review and final sprint riders remain pending. The original unavailable Issue453 pair remains named evidence debt. No schema/Word/hash49/Source/Field/F286/CI/SemVer/full-verification/review/close gate is waived. No feature completion or final microscope exit is granted while these three defects remain.

Review ended. Root owns separate registration and remediation. No fix was authored in this pass.
