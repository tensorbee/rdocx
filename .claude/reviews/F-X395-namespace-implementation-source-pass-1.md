# F-X395 namespace implementation source, pass 1

Verdict: 1 new defect, 1 smell and 0 nitpicks. The candidate remains a precompile checkpoint. Existing Q1003/Q1004 language representation issues remain separately held and are not counted again here.

## Independence and frozen scope

I authored the integrated F397 property-order donor and F396 RTF donor, but no F395 product implementation. This review covers the new F395 namespace changes and their caller handoffs. It does not independently re-review my donor behavior.

Read HANDOVER first, governing canonical693c3aa1, revision2 ec6dabce and the corrected ended contract pass 2. Authenticated all29 ordinary members of active395 `.claude/scratch/F-X395-Q989-Q995-implementation-source1-20261125`, manifest `b5f94e4d437a72b1d045d699c9b2a55b02ee7f72cd49c6a50a2afa7b8ddc53c3`. Reviewed all ten before/fixed file deltas and the immutable fixed images, source guards, proof and proposed BATCH. Fixed text is bb6d4de3, PPr 488c52e6, RPr 6bd9fde5, properties 0ab30b6f and document 4d18f8d1. No Cargo was run and no semantic result is inferred from formatting.

All source citations below denote the packet's immutable `fixed/` image, with the normal repository-relative path and its actual line number. The entire packet is retained in the active395 worker.

## D1, numbering-property retained XML bypasses the new namespace gate

Citations: `crates/rdocx-oxml/src/paragraph_properties.rs:707-743,766-789,1229-1238,1319-1327,1671-1694,1724-1733`, `crates/rdocx-oxml/src/text.rs:22538,22837-22864,23035-23085,23140-23150`. Governing revision2:71-77 and its retained-property caller roster in the original proposal:21,30.

The new PPr root and top-level positioned raw paths carry PropertyReplayContext, but the existing nested numPr paths do not. write_num_pr_leaf can directly write an unchanged retained leaf, or write a transformed retained leaf through write_typed_leaf_raw_in. write_num_pr_extras directly writes its ordinary raw members and has a separate transformed/scrubbed-leaf path. The tail loop directly writes both Tail::Raw and Tail::Extra. These helpers receive neither the original current namespace nor a replay context. The new check on num_pr_extra_attributes checks only the root's retained attributes, not these child buffers.

A concrete source-supported discriminator uses an actual complete paragraph whose only Word binding is the default namespace and whose original w binding is absent. The existing admitted smartTag wrapper can earn that complete frame without changing the property input. Put a retained child such as `<x:opaque xmlns:x="urn:opaque" w:flag="kept"/>` under numPr. This uses the already supported absent-prefix preservation domain, not a request to admit it as a modeled Word attribute. Its actual input w:flag dependency is absent. parse_num_pr stores it as raw and closes only actual available external bindings, so it cannot acquire a genuine source w declaration from that input.

The complete paragraph publisher then generates a nonempty Word prefix. With default Word and absent w, generated_word_name selects w and the actual paragraph start introduces its Word declaration. The raw numPr child is copied by write_num_pr_extras without check_raw_namespace_meaning, so its formerly absent w:flag dependency becomes Word-qualified in the emitted destination. The same unchecked invariant reaches retained leaf copies, transformed leaves and raw numbering-revision/extra tails. Complete paragraph staging supplies an atomic error boundary only if a guard actually returns an error. It does not detect this bypass by itself.

This is a source-derived counterexample, not an executed new output. The existing eight-case RED remains its historical actual result. No new runtime or earliest failure is claimed here.

Route every retained numPr consumer through the same earned original-current plus actual destination invariant, including ordinary boundary copies, tail copies and exact final images produced by leaf replacement/scrubbing. Preserve actual numPr-local retained declarations in the original operand, current value/removal behavior, multiplicity and order. Check the final image that is actually written, rather than the pre-transformation raw input. Keep Source and no-frame legacy behavior separate. A real complete-frame absent-prefix contrast must reject atomically, with a compatible bound/local-shadow control preserving the same retained child. Do not add a global declaration or relax the namespace guard.

## S1, repeated scope predicates and an identical branch obscure the section path

Citations: `crates/rdocx-oxml/src/document.rs:12331-12339,12845-12855,12909-12912,12957-12964`.

The section relationship selector repeats scoped_property_names(role) and the already computed equivalent scoped value. Page-border naming, declaration capture and edge dispatch each repeat the same scoped predicate twice. Note-property naming also repeats it, then its local-name if/else has identical expressions in both arms. These are actual new redundant branches, not separate policy decisions. Consolidate each decision to the single existing scoped fact and remove the identical local-name branch, preserving role distinctions and output. No compiler or Clippy failure is asserted by this source review.

## Assessed handoffs and finite limits

The primary Q994 mechanism is present: close_property_attribute_scope uses actual start/read/retained-consumer maps, recognizes MC/XSI dependencies, keeps unprefixed attributes independent of default namespace and stores needed escaped declaration pairs in existing lexical attribute bags. Scoped PPr/RPr ingress transports a separate consumer map, and paragraph-mark RPr keeps the PPr consumer instead of inventing retained PPr-root storage. Section structured containers and page-border edges receive explicit closure calls. The known decoded language bag is a different representation and remains held under Q1003/Q1004. It is not justified by the lexical-bag utility.

The main Q995 replay mechanism is also present. PPr/RPr replay owns root_scope outside the event loop and keeps it until after End. The borrowed context carries role, original map, foreign-word override and emission, with mode separate. Main PPr raw merges are stripped before their final-image check. RPr override preparation returns the same Cow/prepaid pair subsequently checked and emitted. Retained toggle attributes are staged before replanning the known Word name and val. Actual final-start declarations are separated from retained original declarations in the attribute guard. These assessed paths do not close D1's omitted nested numPr consumers.

Section, note and page paths have explicit scope lifetimes and raw context consumers. Relationship references preserve actual typed IDs and use a namespace selector rather than switching to Source. The current paragraph/run handoffs distinguish complete Publication frames from Source operands. These source observations do not prove compilation, changed Source byte equivalence or all runtime contracts. Candidate verification must still check the exact complete-frame, legacy and Source modes against their promised controls.

The three new test bodies contain real parsed inputs, stored-closure premises, namespace-aware output checks, no-model-mutation assertions and reopen controls. Their ancestor-local x shadow, positioned toggle shadow, default/empty/foreign Word cases and section reference axes are meaningful prospective discriminators. They are uncompiled and unrun. They do not cover D1's nested numbering raw bypass. Existing eight-case and20-view bodies are recorded byte-exact, with HTML unchanged. No existing GREEN is relabeled at this new source epoch.

The candidate is not ready for a completed namespace implementation claim. Q1003/Q1004 and D1 remain open, with S1 also to correct. Full implementation microscope, actual focused GREEN, mutation campaign, scoped gates and every named final union/Native/Word/schema/hash49/CI/SemVer obligation remain pending. All ten mutants stay HOLD.

Nitpicks: 0. End of this source pass. Only this canonical report was written. No product/test/HLD/progress changes, Cargo, runtime, process inquiry, network action or cleanup occurred.
