# F-X362 Q496 read-input lifetime contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite assessment of Ruby's caller-retained container proposal. I did not author this proposal or the active source factors. I authored adjacent F362 continuity/design work and assessed other finite contracts. Those roles supply comparison context, not independent reapproval of their own source. Other clean factors and paragraph-context contracts are outside this pass.

Read HND first, complete CONTRACT/PINS, current sole Q496 selection and the actual pinned returned-input, origin, writer and capture/lease types. All four input and two output pins authenticate. CONTRACT SHA-256 is1c008aeb0a68d2d7e26cab912aa3187e79104e5805605541f58a6270ad300642. PINS authenticates191c81470df5f5221c553b1576eb1bafbf1f9ad51db1b8e87ac1e3bcb41e3d3f. Current sole F362 SHA-256 is f1cd47e61773b4abb5901fcb491732cde7f53e70d6e5e64b660118a9a6466afe. The fresh output path was absent and untracked.

## Assessment

The proposed six-input helper preserves independent lifetime owners. Returned current text/raw borrows match returned_block_inputs, current/frozen Field pairs match template_model_field_origins, and the returned lease has only the mutable operation/work loan. Its signature does not bind short mutable Vec loans or reads to that operation lifetime, or impose the frozen lifetime on current document references. The actual template_read_source_output copies owned/numeric companion records and returns no input-slice borrow. See .claude/scratch/F-X362-q496-read-input-lifetime-contract-20261121/CONTRACT.md:10 through :25, pinned ff402 document.rs:5675 through :5681 and :6591 through :6595, and b50 text.rs:4562 through :4596.

The ordinary caller retains its source membership/resource checks and successful-read mutex guard before the same population. texts and raws remain its original owners. The new empty fields declaration allocates nothing and performs no origin traversal. At the original origin point, replacement assignment moves the genuine produced Vec into that caller-owned slot, with no clone, extra traversal, capacity reservation or fallible preparation added. The helper contains actual owner resolution, returned-input population and Field registration, rather than forwarding through a new wrapper. See CONTRACT.md:27 through :56 and pinned ff402 document.rs:6969 through :6996.

Keeping all three containers in the ordinary caller preserves their lexical storage overlap through actual writer construction, body writes, extraction, explicit lease drop, Source construction, w14 continuation and final admission. fields/raws/texts retain their reverse local drop order. Earlier body-resolution failures only add an empty fields local to destroy, while old reached text/raw contents and child-vector temporary drops remain. Registration/capture errors propagate through the same real effect owner and caller cleanup, without a retry or refund. The unchanged lease Drop restores its prior capture through its actual work borrow. See CONTRACT.md:60 through :64, ff402 document.rs:6997 through :7023 and b50 text.rs:3279 through :3286.

The proposed signature is concrete and within the seven-input threshold, with existing element types and only lifetime names for actual borrows. No new public surface, owner carrier, type/const generic, trait, module, method-only forwarding record or inferred Source authority is introduced. No source availability, compiled borrow proof, exact allocator/peak equality or funding is claimed. Actual source must still preserve the old tail and caller-owned lifetimes, and establish the exact new call/drop correspondence under compiler and earned behavior feedback. See CONTRACT.md:68 through :70.

## Disposition

Defects: 0. Smells: 0. Nitpicks: 0. No blocking contradiction identified in this finite lifetime repair. Root selection and independent assessment of the eventual source remain required. Factor1 is not implemented or qualified by this report. Future terminal use, actual metadata errors, Source/funding, Native, provider/formal and final gates remain open. Only this report was written, with no source/scratch/shared/live/target/Rust/formatter/controller/process/probe or new execution. End of pass.
