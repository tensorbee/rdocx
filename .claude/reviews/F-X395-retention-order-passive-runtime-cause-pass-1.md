# F-X395 retained ordering passive runtime cause, pass 1

Verdict: 1 continuing defect, 0 smells and 0 nitpicks. The remaining failure is a mismatch between modeled Publication naming eligibility and replay's choice of namespace view. This continues the existing ordering finding. It does not create a new finding ID or invalidate the twelve finite Source3 passing bodies.

## Evidence and independence

Read HANDOVER first and authenticated all37 ordinary members of active395 `F-X395-retention-order-passive-run1-20261125`, manifest `5d2c7a1901b7d6dda15c7587b31019a65842fff687b6ea57d3b36047eee99be0`. All three command PRE/POST records agree exactly for Source26, config5, controlled clear14/other-story absence, PATH, target and stack. Fresh LIB and exact positive LIST exit0, followed by the single existing BODY101. Artifact and compiler JSON identify only this fresh epoch. No executable or target was queried.

Independently decoded all four decimal byte-list operands in actual BODY.stderr:1-4 and matched each complete byte sequence to OBSERVED-OUTPUT1.xml through OBSERVED-OUTPUT4.xml. These are actual final-output observations, not another serializer's reconstruction. Each output is340 bytes. The deciding failure remains the original ordering assertion, now at run_properties.rs4644 after the passive insertion.

I authored integrated F396/F397 donors, but no F395 product or these tests. This reviews the F395 replay consumer and its new namespace policy mismatch. It is not an independent re-review of my donor implementation. Code citations refer to the Source26-pinned active395 code, whose only difference from immutable Source3 is the approved passive test block.

## D1, original-frame presence is mistaken for scoped modeled Publication naming

Citations: `crates/rdocx-oxml/src/text.rs:739-750,773-775`, `crates/rdocx-oxml/src/run_properties.rs:1803-1828,1832-1847,3033-3048,3058-3077,3087-3110,3191-3233`.

The observed failing counterpart is now specifically Publication paragraph-mark. Its qualified name sequence is p,rPr,b,ins,del,b, inserted index3 and first-bold index2. The first bold is the retained paired raw b carrying the real x:child. It precedes ins41/del42 and the final selected false bold carrier. Source ordinary, Source paragraph-mark and Publication ordinary actually passed their preceding assertions, with respective inserted/bold indices4/2,2/4 and4/2. This replaces the previous uncertain role attribution with actual evidence.

The producer and replay use two different predicates. The modeled RPr writer chooses scoped property names using scoped_property_names(role), which requires an actual paragraph_frame. Without that frame it follows the existing modeled Publication w convention, even when the caller supplies a real original context. The direct existing test supplies Some(w=Word) but establishes no paragraph frame. Its Publication modeled root is therefore w:rPr without a local w declaration, under the existing modeled naming guarantee. See run_properties.rs:1832-1847 and the actual root bytes.

PropertyReplayContext::scoped_publication instead means Publication plus original.is_some(). That predicate is appropriate to its original-versus-destination raw-meaning obligation. It does not establish the writer's complete paragraph frame or scoped naming path. RPr replay nevertheless uses it to choose genuine_bindings_for over the ordinary modeled binding view. The empty-declaration generated root adds no actual w binding. genuine_bindings_for has no conventional fallback, unlike bindings. See text.rs:543-560,648-666 and run_properties.rs:3033-3048.

Consequently this actual direct Publication path supplies an empty bare Word-alias view to marker recognition. The generated w:ins is not recognized as the early typed paragraph marker. Replay executes ordinary write_rpr_raw_before at marker slot39. The retained paired b is pending raw anchored before the later marker by the real reader's record_rpr_modeled mechanism, so it is drained before ins. Source instead derives w from the actual supplied Source context and recognizes the markers, explaining its observed correct order. The observed outputs and this deterministic source flow jointly establish the cause. No new runtime internal-scope trace is claimed.

The concrete raw carriage comes from the actual parser, not invented test positions: record_rpr_modeled flushes pending raw at the next modeled slot at run_properties.rs:230-244. The paired b with a child remains captured raw, while the later actual deletion marker flushes that pending record at the marker fence. Replay's raw-order/effective-position logic then consumes that same record at3191-3233. Preserve its bytes, owner and position. Deleting it or moving the expected marker order would hide the defect.

## Smallest correction and shared consumer

Make replay's scalar namespace-view selection correspond to the actual modeled writer's naming policy. Source must continue using only its actual supplied Source context. Publication with an actual complete paragraph frame uses genuine bindings. The ordinary modeled Publication path must use its existing conventional binding view, with physical generated-root and event-local declarations overriding it through the current helper. This permission is only for generated typed events. It is not evidence of a physical parent declaration or permission to reinterpret opaque raw.

Do not globally redefine PropertyReplayContext::scoped_publication or weaken check_raw. Its original Some context still requires the existing original-versus-genuine-destination raw namespace check. No Source flag, generic binding union, implicit Source alias, marker-local-name shortcut, unconditional raw-flush bypass or public API is needed. The scalar-view predicate and the raw preservation guard are distinct obligations.

The same copied naming-view selection exists in PPr replay at `crates/rdocx-oxml/src/paragraph_properties.rs:2570-2595,2672-2682`. There a generated false rich toggle can lose qualified val recognition under the same direct Publication Some-original/no-paragraph-frame condition. That is a source-supported shared consumer consequence, not an executed additional failure. Apply the same producer-policy equation to both replay sites rather than fixing only ins/del.

A structurally different local discriminator should use a real parsed PPr rich false toggle, retaining its actual foreign attributes, and call its ordinary Publication writer with Some actual original bindings but no paragraph frame. Assert the precondition that the frame is absent, actual qualified output false, retained attribute meaning, reopen and input nonmutation. Pair it with Source and real complete-frame Publication contrasts. Keep the existing four-role retained RPr body unchanged, including the opaque paired child, IDs/author, clear and duplicate assertions. A foreign/empty actual local declaration must still override the modeled fallback, and a genuinely incompatible retained raw meaning must still refuse. These tests discriminate naming policy from raw authority without manufacturing an ambient frame.

## Preserved scope and remaining work

All twelve actual Source3 passes retain their finite applicability, including the eight complete namespace contrasts, valid unstable Source admission and foreign-shadow mark counterpart, actual jc identity/clear/refusal, finite twenty-toggle family, rich false Source/scoped Publication, local/default namespace consumers, borrowed errors and original Ruby late-None. This passive run does not replay or extend those bodies. The failing body still stops before its later clear/duplicate checks.

Actual repair, affected source review and focused qualification remain due. All ten mutants, full microscope closure, strict gates and final integrated union, Native/Word/schema/full/hash49/CI/public-surface/compatibility and SemVer obligations remain pending. Only this report was written. No source, test, plan, progress or status edit, Cargo execution, process inquiry, network action or cleanup occurred. End of this cause pass.
