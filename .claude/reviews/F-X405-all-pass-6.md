# F-X405, corrective shared Body provider, all aspects, pass 6

Reviewed the S96.2 working diff against c4b0a4262, with 16048 insertions and 3407 deletions in 28 product and HLD files.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, the warm note lookup performs an uncharged debug reference write

The main writer and the span fallback used by note lookup now receive the render's original capture at `crates/rdocx/src/document.rs:41048`. When the main writer returns a real block record, debug builds also serialize the entire public document at `crates/rdocx/src/document.rs:38629`. This call uses the ordinary writer and the function returns the successful span tuple at `crates/rdocx/src/document.rs:38646`. The enclosing observation pause at `crates/rdocx/src/document.rs:11151` controls metrics only.

A warm note lookup can consequently reuse its marked primary blocks, materialize a conditional namespace declaration in the whole-document reference write, and retain that declaration's capacity for a later operation step. The approved reference policy keeps every reached debit on the shared owner at `.claude/plans/F-X405-design.md:8467`. The lower contextual writer at `crates/rdocx-oxml/src/document.rs:22600` preserves the public writer's span semantics.

Exercise the block-record branch with a valid public serialization that requires a namespace declaration. Check exact remaining allowance and the first refusal with the allowance just below that declaration. Preserve the existing treatment of ordinary reference errors and the healthy byte comparisons.

## Rechecked

- Recursive note discovery carries the parent into the actual selected note lookup at `crates/rdocx/src/field.rs:14022`. The endnote parser and story enumeration now use the inherited account in `crates/rdocx/src/document.rs:50296`. The cold main writer, earlier missing footnote, healthy retry and endnote read on an already refused parent are covered at `crates/rdocx/src/document.rs:91030`. The test does not assume an extra charge for a retained endnote that needs no new namespace bytes.
- The Source companion wrapper, selected comments, authored drawing publication and additive note tests passed in the accumulated Native qualification. The final run recorded 107 passed and zero failed. The prior lower suite recorded 1591 passed and the preceding 49-entry hash check matched. Those results cover the corrected production note path and the previously identified writer fallbacks.

## Other aspects

The remaining finding concerns correctness, the shared-account contract and its debug test coverage. The inspected note, glossary, style and drawing changes yielded no further OOXML child-order, panic or structural finding. The previously flagged editing script and generated samples are absent. Retained baseline and qualification evidence are still in use. Zero hygiene findings, zero smells and zero nitpicks.
