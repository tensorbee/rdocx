# F-X354 retained-Field affected source review, pass 2

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

This pass reviews only the actual Q879 test correction after the ended one-defect qualification assessment. It does not repeat or replace the earlier full microscope, original failed runtime or qualification report. Canonical Q879 at `.claude/plans/F-X354-design.md:239`, its committed decision and the ended qualification report govern. Only this review is written. No compiler, test, helper/controller, executable, target, held or retired worker was accessed or run.

## Authenticated change

The worker packet `.claude/scratch/F-X354-Q879-field-preparation-source` has manifest SHA256 `337f08864bc38e349962f7f5fa7e3a631ff9392b5a3bf3681dc8893051ae400e`. All8 members were identified as ordinary source/documentary data before authentication. All8 size/hash equations and5 direct documentary pins match.

The sole change is the34-line,1364-byte insertion at `crates/rdocx/src/document.rs:114808`. Independently inserting those exact bytes after the unique existing returned-note ID assignment reconstructs the complete fixed file. Removing them recovers the complete reviewed predecessor `c2ed12fa45215443252d83cc4702f56acaf6ac7b874b249bad4f23b5328dcd60`. The fixed document is `7e1abb0b5e5fd250d092a284e19a244c293e92741e30489574ec04d7c959f8a8`.

Consequently every production byte, preceding five Native bodies, original Native6 input/setup and every old downstream assertion remain exact. Field, public regression and HLD04 were also independently checked against their unchanged prior fixed identities. The earlier eight passes retain only their original source/case scope, not a newly executed result.

## Protocol and ownership assessment

At `crates/rdocx/src/document.rs:114809`, the correction borrows the actual paragraph from the notes returned by this operation's successful `source_notes` call. Its accepted-run path is obtained from that paragraph, selected for an actual Field, then used again to identify the actual Field content slot. No text/value equality, guessed ordinal, fabricated path, replacement Field or separate model supplies this relation.

At `:114834`, `prepare_template_field_from_read` receives that exact returned Field and the same actual parent Source with normalize true. At `:114838`, the resulting operation-prepared Field is installed into the same paragraph/path/slot, with None for the absent frozen paragraph override. Both real preparation and installation must succeed. These are the existing substantive APIs at `crates/rdocx-oxml/src/document.rs:6763` and `:6644`, matching the current notes-family preparation/install precedent at `:33316`.

The immutable accepted-run/Field borrow is needed only through preparation, whose result owns the prepared Field. The subsequent installer borrows the actual paragraph mutably. The local block ends before the existing lineage/context construction and serialization. It retains no self-reference, escaped model loan or mutable Source borrow. Actual Rust type/borrow compilation remains an execution gate, not a result inferred from this source assessment.

The operation, parent Source, DATE instruction, cache text and original input are unchanged. The ID2-to7 assignment remains before the new block. The correction does not turn the derived Field into frozen input or add an operation, Source factory, padding, input credit, allowance adjustment, raw fallback or authority bypass. Existing semantic Field and final append/read/repeat/finish assertions are retained verbatim. This remains a direct selected-read fixture, not an observed public caller reproduction.

## Disposition

Q879's missing checked preparation/install relation is addressed in this source correction. Defects: 0. Smells: 0. Nitpicks: 0.

Corrected Native6 remains UNCOMPILED/UNRUN at this review. No claim is made that the prior error's exact inner leaf or sole cause is known, or that the entire corrected chain will succeed. Root's fresh identified build/discovery/body must retain any first new preparation, installation or downstream failure as unresolved. No changed expectation, weaker assertion or workaround follows from a refusal.

The original Native6 failure and its unvisited final composition/read/repeat/finish frontier remain preserved. The full implementation's mutation, scoped, independent later review, normal lifecycle and final sprint obligations remain due. This report supplies no runtime GREEN, LOCAL completion or final acceptance. Review ended.
