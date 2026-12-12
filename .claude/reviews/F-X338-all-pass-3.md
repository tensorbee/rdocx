# F-X338 corrective text-box paragraph placement, all aspects, pass 3

Reviewed the current working correction against 0e248eb85. The four scoped hunks add 43 lines in the placement helper, 11 in replay, 32 in the public regression and three in HLD 10 in place of one.

**Verdict** 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1. Paired fallback can omit a declaration using the wrong parent scope

The alternate-copy replay at `crates/rdocx/src/template.rs:2058` slices the physical text-box child out of its containing item. The wrapper for that isolated source receives the containing item's scope at `crates/rdocx/src/template.rs:2066`. A declaration on an intervening Choice, Fallback or shape ancestor lies outside that slice and below the supplied scope. The new predicate at `crates/rdocx/src/document.rs:20538` treats this synthetic scope as the actual destination parent and removes a local declaration when they appear equal. At `crates/rdocx/src/template.rs:2650` restoring the alias opening does not replace the scopes inside its formatted paragraph.

A fallback may use an alternate Word prefix for its original paragraph while an intervening physical ancestor shadows the usual Word prefix. A standalone writer's newly emitted canonical Word name then needs its local binding there. The enclosing item's scope can incorrectly authorize removing it. Compute the effective scope at the exact selected physical child offset before slicing the alternate branch, or retain the generated binding when that scope is unavailable. Exercise a paired input with an intervening local shadow and check expanded names and retained attributes in both branches. This is a source-traced path. The reported public bank covers the shared-ancestor case.

### D2. The authored-binding assertions can all be skipped

At `crates/rdocx/tests/regression_test.rs:22672`, the loop begins only after an exact literal unadorned `<w:txbxContent>`. Changing a wrapper's prefix or adding an attribute can leave zero or one matching opening. The two rendered text occurrences at `crates/rdocx/tests/regression_test.rs:22681` still satisfy the last assertion. Require two physically identified Word text boxes and check the direct paragraph in each.

## Other aspects

The original root is checked separately from the formatted root at `crates/rdocx/src/document.rs:20525`. The mutation retains the original borrowed Source slices in the continuing scoped operation at `crates/rdocx/src/document.rs:20551`. Correctness, contract, panics, OOXML, structure, tests and hygiene were examined. The four hunks introduce no on-disk test helper or temporary file. The integrator reported 14 affected public controls passing before review.
