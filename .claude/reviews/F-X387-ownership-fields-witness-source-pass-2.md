# F-X387 ownership and field witness successor2, narrow source pass2

Defects:0. Smells:0. Nitpicks:0.

I authored the earlier boundary repair, not this Root-authored witness successor. This assessment covers only the four OWNED.diff hunks against679a879d. It does not review, approve or recertify that earlier algorithm, the whole feature or runtime outcomes.

Authenticated all12 actual manifest members under5ac7c62b68a6c47fabc33455c5a0a616632cf989dd62b873d3c784d87dd174e4 and handover31e32372. Current comparisonf9c58ea0/progressfc8f38e6, full7109/source355/config30 and the exact forward/inverse diffs match. The complete test/fixture tail and both GuardField PartialEq and field_guard_display_eq implementations remain byteexact.

At worker `crates/rdocx/src/comparison.rs:9889`, the first paired display atom observation is inside the existing cfg(test) unequal-field branch. It borrows at most the first atom on each side and prints owner/properties/residual/text equality booleans, or only a same-variant boolean. Empty or absent display vectors are not asserted to contain an atom. No text, XML, property value, source pointer or generated output is printed or installed. Existing equality still decides the result.

At `crates/rdocx/src/comparison.rs:19056`, the extra ambiguous/unproved membership reads are cfg(test), use the same owner already tested by the guard and preserve its existing returned error. At `crates/rdocx/src/comparison.rs:34694`, route1/route2 observations are cfg(test) and leave the original fast-return predicate, returned original XML and subsequent dispatch intact.

At `crates/rdocx/src/comparison.rs:36095`, the existing actual_field_result_range call is evaluated once, with the same source/scope/placement arguments in the same position. The test-only borrowed match reports Err versus Ok and the same pre-existing slice equality. The original consuming match then receives that identical Result and keeps its guard, fallback, count and error behavior. There is no second parser/getter/constructor call, relaxed interval, equality change or Source permission.

Read the prior actual63464 handover and authenticated its manifest identityf4b04e1d. Its combined ownership-site and display-failure observations do not distinguish the new requested bits. This source successor has not executed, and no cause, new PASS, semantic RED/GREEN or LOCAL follows from the additional instrumentation. Both witness epochs still require removal before strict completion as their handover states.

Only this review was written. No author/helper import, formatter, compiler, runtime, source/progress edit or unrelated algorithm review occurred.

END
