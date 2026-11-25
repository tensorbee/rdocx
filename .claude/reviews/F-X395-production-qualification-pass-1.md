# F-X395, production qualification, pass 1

**Reviewed**: Production1's actual first frontiers, frozen lower implementation/test source and existing wrapper/revision reader boundaries. This is not a full implementation microscope or acceptance gate.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. D1 is an unresolved projection-context gap within the promised wrapper coverage. D2 is an unqualified error-control fixture. No all-GREEN result is established.

## D1, wrapper projection drops the actual inherited relationship namespace

`crates/rdocx-oxml/src/text.rs:18822`, in the frozen production1 fixed source.

The actual nested input at `text.rs:48121` declares the relationship namespace on its document ancestor. Its smartTag/customXml and insertion-wrapper descendants use qualified r:id inside an unchanged simple Field. The input is not missing that declaration. The observed six fixed wrapper-mode rows return the correct P!xZ characters and link interval but have rel_id None and the original r:id in extra_attributes. Direct, inline-control, insertion and move-to rows retain the real rId1 descriptor.

The changed common append policy cannot recover metadata that was already misclassified by the wrapper reparse. The selected branch at `:18822` calls `run_wrapper_paragraph(raw, &["w"])`, discarding the actual ancestor relationship bindings. That reader at `:17575` applies declarations on the wrapper to only its supplied inherited scope, constructs a synthetic paragraph and passes those prefixes into its actual paragraph reader at `:17616`. The wrapper itself does not redeclare r in this exact input. `parse_hyperlink_attributes` at canonical text.rs:29799 requires actual relationship namespace qualification, and its `attribute_in_namespace` at `:29827` correctly refuses to invent a relationship binding for a bare prefix. It therefore preserves r:id as an unknown attribute rather than recognizing rel_id. This source interpretation matches the actual raw descriptors, without attributing the error to child-span rebasing.

### Bounded recommendation

Preserve these exact imported inputs and both mode expectations. Do not add xmlns:r to a fixture, infer a relationship namespace from the spelling r, promote an unknown extra attribute to rel_id, or change the attribute parser's namespace rule.

The existing wrapper reader already accepts an inherited prefix/binding operand. The missing contract is the real original read-frame handoff to that operand. Select and document bounded retention of each actually captured wrapper's original namespace scope, including local shadows, then pass that actual scope to `run_wrapper_paragraph` or its existing `_in` route when the accepted view selects the same raw owner. Raw wrapper bytes must remain verbatim. The relation must survive ordinary cloning and invalidate or conservatively decline after actual raw-owner replacement, without correlating by displayed text or output ordinal.

This needs an affected design amendment before a parser-adjacent source repair. The current CT_P declaration at canonical text.rs:17355 retains raw extra_xml and physical owner members but no established inherited wrapper-scope operand for this getter. A1's direct Field source context or the materialized revision context cannot simply be reused as unrelated wrapper authority. This review has not established an existing private companion that supplies the missing top-level ancestor binding. If no bounded existing companion can carry it, name the concrete representation and all read/clone/query/write consumers for independent contract review rather than introduce a speculative global cache or public provenance model.

Qualify the exact ancestor-bound case, a self-declared wrapper, an actual relationship alias and an incompatible local shadow. Unknown/foreign id attributes remain opaque. Require both returned modes to preserve actual rel_id/tooltip/doc-location, exact raw bytes, source model and physical paths. Existing XML admission and refusal behavior remain unchanged. This closes promised A2 wrapper projection and its actual exporter relation, not a new parser domain.

## D2, unknown entity text does not establish unavailable semantic materialization

`crates/rdocx-oxml/src/text.rs:48314`, in the same fixed test source. The identical test module in the old epoch reaches its expect_err at actual line48190.

The fixture assumes the current semantic reader rejects `&unavailable;`. Actual OLD-LOWER3 instead returns Some paragraph with a real simple Field whose cache text is the literal ampersand sequence. The fixture fails before the getter/fallback assertions. It supplies no fallback credit and no product defect in the materializer. Do not change the reader's entity policy merely to manufacture this error.

Use a source-backed ordinary typed-reader failure candidate and qualify its prerequisites first. The existing lower unit `simple_field_header_preserves_early_missing_and_late_empty_error_order` at canonical text.rs:50337 uses valid XML run properties with `<w:sz w:val="q"/>` to reach a real cache-construction error when the Field header is present. The revision source-facts branch at text.rs:21880 defers actual fldSimple content without constructing those typed runs. A deferred insertion containing that ordinary invalid typed cache is therefore a concrete source-feasible candidate, without a new API, forced Source, artificial work limit or injected Err. This is not an assertion that initial revision admission has actually succeeded for it.

Before any fallback credit, require actual original revision construction to succeed and the existing clone materializer to return an actual Err on that same captured source/context. If initial admission rejects it or semantic materialization succeeds, it is unqualified and its true frontier must remain explicit. Then test both infallible getter modes against the actual original nonmaterialized fallback, exact source/model/paths and no invented links. A genuine available materialization remains a separate positive. No new refusal or parser broadening is recommended.

## Evidence and actual limits

Read both HANDOVER records first. Authenticated all eight ordinary members of active F395 `.claude/scratch/F-X395-production1-20261125`, manifest `e01e51b5d31e0e8095fa27a168cfe712eea6dbd19f38da52a043c87698df5d52`, and all 61 ordinary members of `F-X395-production1-run1-20261125`, manifest `12eafadbb767e689e04616fa90272a403ee81a7497f941ab4518a01d451a24cf`. Artifact JSON files are inert current-compiler descriptors, not binaries queried or executed. The old and fixed complete test modules are identified together in the source packet. Fixed source `2b5871e287757ebd30f61b42422efa3821324109c1fc5c6da06c217b2d53cb76` is recorded restored with its six peers after the old-source stages.

Actual OLD CHECK/build/catalogues succeed. All14 nested mode observations reach a semantic RED collector. The already materialized current scalar/clear/typed control passes its twelve states on OLD. The unavailable-reader premise fails separately and earns no fallback RED. Actual FIXED CHECK/build succeed, and direct two-mode metadata passes. FIXED nested reaches all14 rows with correct returned characters, but six wrapper descriptors fail as described above. Its other eight rows retain rId1. Fixed current/unavailable and HTML remain unrun after that frontier. OLD current-state success is not credited as fixed current-state execution.

All prior failed premises, source epochs and remaining A1-A9 obligations remain retained. No fixture priming, all14 metadata GREEN, exporter GREEN, layout result, mutation acceptance, scoped completion or final qualification is inferred. No product, plan or status was changed by this reviewer. No Cargo, runtime, helper, controller or retired/held tree was accessed.

## Smells

None found.

## Nitpicks

None found.

Return to INT for the bounded namespace-handoff contract and normal error-control correction. This review is ended.
