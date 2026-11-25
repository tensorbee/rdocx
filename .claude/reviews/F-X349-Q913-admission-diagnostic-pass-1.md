# F349 Q913 admission diagnostic, pass 1

**Verdict: 1 test-source defect, 0 smells, 0 nitpicks.** The same-attempt observation design preserves the selected parser decisions, but the new test's Text comparisons use the wrong payload type. No compile or observation credit is available before correction and actual execution.

## Authentication and independence

Read the author HANDOVER first, governing continued Q913 disposition, ended storage assessment and complete four affected source replacements. This is independent affected diagnostic-source review. Only this review file is written.

Worker packet `.claude/scratch/F-X349-Q913-admission-diagnostic-source-20261125` has MANIFEST SHA256 `cf1413cb34d0c4614bb48f6157970b7259e1e1bb7f801cea495db65f1d4902ab`. All12 ordinary members authenticate. No executable contents are declared or accessed.

Temporary fixed lower image and actual current source are `a1da6e4079fa6d0fd80fa2914956be32506ae69854b9abfd1a9fc5385b360e76`, against baseline `4a685d04444751a0e655fad022b4e71831618edc5dba8e55c477184b6c97a5e4`. Independently verified all four literal forward replacements and the whole inverse. All seven current source/test/HLD pins match. The Q905 updater/helper and strict Field identity function are byte exact. The831-byte INPUT.xml equals the exact previously printed original input and the new unit literal.

## D1, Text payloads are compared directly with strings

Worker `crates/rdocx-oxml/src/text.rs:32020`, with CT_Text definition at `:1679`.

The final run7 premise matches RunContent::Text(a) and RunContent::Text(b) from a borrowed slice, then tests a == "a" and b == "b". Those payloads are references to CT_Text, not strings. CT_Text derives PartialEq for its own type and exposes its actual String as text. Its existing implementations provide no string PartialEq or string Deref. The new test therefore has a concrete source-level typing contradiction before it can qualify any parser frontier.

Use only a.text.as_str() and b.text.as_str() in these two literal comparisons. Preserve the three-element shape, actual NoBreakHyphen, literal a/b, all other frame premises, exact input and all diagnostic code. This is a minimal observer correction, not parser behavior, source authority or expected-state policy. Do not add a trait or conversion wrapper. Actual compilation remains required after correction.

## Remaining complete affected assessment

The normal callable is one actual CT_Document::from_xml over the exact831-byte input in the existing text::tests body at worker `crates/rdocx-oxml/src/text.rs:31996`. No Field constructor, raw fragment attachment, alternate parser, publication or source flag is added. The body retains the final stored eleven runs with no Field, actual hyperlink4..9, one deletion and run7's typed payload as diagnostic qualification premises. Its stored Debug belongs to this lower parse and is not described as another HTML execution.

The lower own-libtest compiles its cfg(test) receipts, avoiding the earlier dependency cfg limitation. No new API, feature, module, file or framework is introduced. The candidate remains UNCOMPILED and UNRUN, including the literal premises and the promised final-frame correspondence.

At worker `crates/rdocx-oxml/src/text.rs:14241`, the existing bare-span call is bound once and its actual outcome/source data logged only in tests. The separator lookup retains the existing find and selected reference. At `:14255`, cached_field_source runs once, its real Result can be logged before the unchanged ok conversion, and the same Complex variant pattern controls continuation. The pure-marker closure similarly retains the existing source access, one reader call and ok conversion, without evaluating a missing-source branch further.

The ordinary geometry predicate remains its original short-circuit expression under cfg(not(test)). The test expression at worker `crates/rdocx-oxml/src/text.rs:14334` wraps those same predicates in an identity Boolean recorder. It preserves the order of marker, range/gap, hyperlink, ruby, bookmark, control, revision and comment checks, including their internal any short circuit. The recorder prints only a reached true rejection and returns that same Boolean. No later predicate is forced after a prior rejection. Actual raw/prefix/range values come from the existing frame, not another parse or getter.

At worker `crates/rdocx-oxml/src/text.rs:14444`, the existing geometry call's Result is bound, inspected by reference for logging and then propagated through the same question-mark and Some/None branches. Child slot/span checks and is_parsed_complex evaluation retain their actual order and one evaluation, while logging the reached association. No missing child is fabricated to force a later geometry check.

The ordinary completed-span validity expression is retained under cfg(not(test)). The test branch at worker `crates/rdocx-oxml/src/text.rs:15868` preserves marker validity, nonempty instruction and actual run-source all checks in that order. Its source index only labels the actual evaluated first missing source. It does not inspect later sources after failure. Grouped need/ownership facts at `:16105` are printed from the existing completed result. All existing error and raw-preservation continuations remain.

These receipts can distinguish actual earlier validity failure from outer or recursive-child geometry decline without a second selector. The assessment establishes source correspondence, not that any particular diagnostic will be reached or that a new product defect exists. Existing cfg(test) assertions and the actual parser may expose a different earlier failure, which must remain unqualified evidence rather than an invented causal explanation.

## Restoration and handback

After a separately granted qualified observation, remove all temporary receipts and the diagnostic body by exact baseline4a685 restoration, preserving every other peer and unrelated change. The authenticated whole inverse supports that requirement. The observed output must retain the exact lower attempt, input, reached decision and final stored-frame join.

Defects: 1. Smells: 0. Nitpicks: 0. Full HTML120 and the24 Complex-inner-hyperlink obligations remain pending and distinct from F395. Nothing here waives F349/LOCAL349, F396 or final gates. No Cargo, parser/test execution, product/plan/shared-state edit, helper/controller, process, target, binary or held/retired access occurred. End of review.
