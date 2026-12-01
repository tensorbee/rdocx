# F-X405 Q1738 Ruby context contract pass 1

Independent changed-contract assessment. Defects0, smells0, nitpicks0.
Only this review report was written. No product, scratch candidate, plan,
progress, HLD, Cargo or runtime change was made. The reviewer did not author
F405 product or design.

## Identity and scope

The sole plan is582935 bytes, SHA256
89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1.
Its entire579759-byte prefix hashes to approved
64b0044a2cc5f47041fd57e3e154fff529b5f27ebf6bbc87e160b57b90e43fe3.
Only the Q1738 appendix at .claude/plans/F-X405-design.md:8418 is assessed.

Read-only worker observations use crates/rdocx-oxml/src in the F405 tree.
Ruby source is36043 bytes, SHA256
5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21.
Text source observed is2331006 bytes, SHA256
455b92d217c7aeb3cf22329edd05f355288551d8002b916620ef11af08bf4e1e.
Other approved text implementation may move independently. This is review of
the new private contract, not whole moving-source approval or execution credit.

## Actual caller and lifetime closure

The actual private CT_RubyPr writer at ruby.rs:226 receives writer plus
role/source_context/emission, with its actual sole properties caller at
ruby.rs:562. The existing crate-private CT_Ruby start at ruby.rs:540 carries the
same tuple and returns RootBindingScope. Its annotation Run call at ruby.rs:566
is a real current consumer of the existing Run interface. End at ruby.rs:579
carries the tuple through closing and retained raw emission.

The paragraph's three actual Ruby calls are its transition end at text.rs:23476,
start at text.rs:23737 and tail end at text.rs:23768. Current ruby_scope is held
across the paragraph-owned base Runs, then cleared after the transition close
(text.rs:23462). Replacing only these tuple operands with the existing borrowed
PropertyReplayContext preserves that actual returned scope and ownership split
(.claude/plans/F-X405-design.md:8426). The paragraph's prepared declarations,
emission and genuine account already outlive these synchronous calls under
the operative context contract (.claude/plans/F-X405-design.md:1201).
No persistent context storage or lifetime extension is selected.

The annotation Run's old final template-capture operand is None at ruby.rs:566.
The approved Run grouping already separates that operand from the Body parent
(.claude/plans/F-X405-design.md:667). Q1738 preserves the old None and forwards
the actual surrounding parent, rather than starting another account or clearing
an active one (.claude/plans/F-X405-design.md:8428). No eighth argument or new
public Ruby method is needed. Base Runs remain the actual paragraph's Runs,
not annotation-owned copies.

## Namespaces, retained content and work

The current start qualifies Source names, restores the emitted Publication Word
binding and installs its actual emitted scope at ruby.rs:548. Its current child
context is Source-only at ruby.rs:559. Current raw property and Ruby loops have
Source contextual versus Publication raw-write branches at ruby.rs:275 and
ruby.rs:611. These are the real context transport seams, not evidence that
Publication raw is independently self-contained.

Q1738 selects the already approved contextual retained-raw route with actual
original declarations, emitted destination and the same capture
(.claude/plans/F-X405-design.md:8428). It preserves canonical retained-vector
scope and local shadows, actual nondeclaration payload and only genuine available
map operands. This is consistent with the complete recursive paragraph/Run/raw
transport rule (.claude/plans/F-X405-design.md:1182), without a Source-role
switch, generated-output authority, new parse/getter or extra allowance.
Dynamic Source opening and matching closing policy, generated Word names,
schema property/annotation/base order and old Result order remain explicit
preservation obligations (.claude/plans/F-X405-design.md:8430).

The new existing-file scope is ruby.rs only, extending lower17 to18
(.claude/plans/F-X405-design.md:8424). The earlier statement at
.claude/plans/F-X405-design.md:617 concerns central held-storage observation of
public Ruby fields. Q1738 expressly leaves that fold unchanged and adds no
collector or traversal. It closes current publication callability and work
transport, not a second storage accounting path.

## Pending qualification

The inspected Ruby signatures still use the old tuple. Q1738 is explicitly
unimplemented/uncompiled/unrun (.claude/plans/F-X405-design.md:8420). All actual
callers and ordinary None adapters must migrate together. Same-parent namespace,
raw-map and sticky-refusal controls, Vec and tracked writers, both end paths,
actual lower/upper typechecks and original complete LOCAL remain mandatory
(.claude/plans/F-X405-design.md:8430). Existing public fields/base_range, API8,
five HLD files and full final/provider obligations remain unchanged.
No semantic, resource, provider or completion credit is awarded here.
