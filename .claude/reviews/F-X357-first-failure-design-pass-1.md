# F-X357, first-failure design, pass 1

**Reviewer:** Actual Codex agent `/root/contract_362_fresh`, independent nonauthor of F357 and its first-failure readiness recipe. Prior reports are reviews, not implementation authorship.

**Scope:** Independent D1 design escalation before a second production repair. Current styles0af31b3f and all41 tests remain unchanged. This report does not close implementation, reopen bounded D2/S1 closure or approve the full story.

**Verdict:** D1 remains1open defect, with0smells and0nitpicks. Recommend the concrete unit policy and shared-reader direction below. The ten-leaf cell proposal is not sufficient for complete existing witness qualification.

## Authenticated inputs

Supplied clean canonical prefix is6ae59efa3fcf8ab133ea7a6640a27610548be03a. Frozen INPUTS is `/private/tmp/s961-f357-first-failure-design-input1/INPUTS.json`, SHA-256 10a0071b3e25106f18cd2fa5e3a6d029aaaad3e58138c6d6ed4470a1181b697f. All10290 pinned path hashes independently matched before inspection and immediately before this report.

Read pass2report609fd083, canonical plan's original byte/API contracts and latest first-failure facts, and the complete author readiness packet. Its actual files-object manifest has3members, independently authenticated by hash and size, SHA-256 70f00bd0eb442f8f2e0bf7b5420c7c630bc754d91505b73c0330fdabaafb61be. HANDOVER48117ac5 and RECIPE30ce9343 correctly distinguish their recommendation from available implementation and acknowledge the coverage/boundary decisions.

Source references below are under `/private/tmp/s961-f357-current-tests1/tree`, unless a different path is stated. The current styles SHA-256 remains0af31b3fc477f7add1cfa112dae5a00a338629802921f38f309033db5ba5256e. Archived artifact bytes were read for authentication. No executable was run and no target output was modified. Active private353/362 work and their excluded outputs were not accessed.

## Defect

### D1, real first-reader failure must invalidate the complete dependent proof unit

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:1222`

Pass2's static continuation remains: temporary LAST retirement is followed by eligibility restoration at1224/1233, permitting retarget at1192. The real CT_TcPr reader propagates its first width error at table.rs:2183/2221/622 and cannot reach that later sibling. The readiness recipe recognizes this defect. No new runtime RED or repaired implementation is supplied by this design review.

A permanent width-slot flag alone still misses actual errors before width. The same owner reader decodes gridSpan with a fallible positive-span operation at table.rs:2222, enters all table-border edges at2167 and margins at2179, and returns their errors before completing the owner. Table-border bottom/left/right/inside edges at table.rs:327 through345 can fail without any corresponding omission witness. Margin edge width is fallible at table.rs:465. Absence of a certificate for those fields is not proof that the existing width certificate survives their errors.

The ten-leaf helper proposed in `/private/tmp/s961-f357-first-failure-readiness1/RECIPE.md:37` could share cell assignment policy, but cannot cover the already witnessed style/default domains by itself. Existing RPr decoding has fallible numeric fields at run_properties.rs:1056 through1062. PPr spacing/indent decoding is fallible at paragraph_properties.rs:1039 through1054. Whole style header/scalar reading can fail at styles.rs:1957/2035. Those readers are actual dependencies of existing bold, paragraph, border and table certificates, not merely deferred future families. Full165 deferral does not waive these failures.

The error edges are concrete: CT_TcPr enters ConditionalStyleLayers at styles.rs:4587, conditional serialization propagates at4640, and CT_Style publication propagates that result before append at2643. PPr/RPr readers propagate through direct style content at2131/2134 and defaults at2743/2753. Repair must reject the successful qualification outcome on these dependent paths, including failures in newly qualified owners with no original record. A later valid sibling must never revive that same unit's authority.

## Recommended explicit proof-unit decision

Adopt one independently emitted CT_Style or one independently emitted CT_DocDefaults as the normalization qualification unit. On a semantic-reader failure, retire that complete unit's original root and every descendant certificate, including earlier siblings, later conditionals and any proposed closed-bold retarget. Keep the failure outcome monotonic until that exact unit closes. Do not stop at tcW, tcPr, a property layer or a conditional region.

The source supports this boundary for optional lexical normalization. Full publication independently calls defaults.write_publication_in at styles.rs:4039 and each style.write_publication_in at4050. Style roots are producer-minted at2255 through2259. Defaults roots and wrappers are minted under their actual producer at574 through584. Those records and their exact parent/range tree establish disjoint emitted units. Derive the boundary from those actual records and writer spans, never from styleId equality, nearest containment or Word-looking root extras.

This is an explicit qualification-policy choice. It is not a claim that the whole CT_Styles reader can continue after an error. That reader propagates globally through defaults at3940 and styles at3943 through3948. Its current public error and the Native mandatory read remain exact. Independent unit success means only that an optional namespace omission in that independently emitted unit retains its own proof. It does not establish successful whole-part parsing, graph validity, application acceptance or Source permission. Parsing the styles collection here stores styles/defaults rather than resolving style inheritance, so no lexical omission authority is derived from a different style's values.

A failed style must not suppress a separately emitted successful style or defaults unit. Conversely, two conditionals or property layers inside one style are not independent units for this purpose. Add safe siblings both before and after the failing style to discriminate unit qualification from a global fail flag. Literal CT_Styles.extra_xml remains excluded, even when a root-only namespace change makes a raw lookalike recognizable. No authority is minted in it.

Defaults also retain their separate cross-wrapper selection obligation. D2's outer LAST logic must continue retiring the earlier modeled defaults when a later raw wrapper becomes Word. A failed defaults outcome cannot become successful through a later wrapper or property in that same unit. A later opaque root-level replacement remains a reason to retire old proof, never a new independently certified defaults unit. No global styles-root sticky flag is needed to disable unrelated styles.

I do not recommend whole-part ordinary-reader success as the new low-level qualifier. It would replace the existing affected-subtree decline contract with global suppression and entangle unrelated raw root extras. Such a different contract would require its own preservation/positive reconciliation. Native already retains its mandatory whole-part read at its existing stage. This review adopts no narrower boundary silently and changes no Native error policy.

## Recommended mechanism: one actual semantic read per disjoint unit

Prefer a bounded actual-reader qualification pass over independently emitted proof units, using borrowed final bytes and actual selected namespace context. A successful read is an additional veto check only. It must not replace producer roots, compare a later mutable model, mint records, broaden closed-bold eligibility or authorize raw descendants. Existing dual-frame value/selection checks and final header/namespace validation remain necessary after success.

Invoke the unit reader once for each eligible disjoint producer unit, not once for every root, leaf, layer or ancestor. Use its checked complete writer span and exact original/final coordinate conversion. The qualifier can run when that unit's full selected slice is known, with the actual unit scope still available. Retain only a finite success/rejected outcome in the actual unit state. A reader Err makes all certificates in that exact recorded subtree ineligible. The outer scan may continue namespace/geometry unwind and process a later independent unit, but cannot restore a rejected unit or create a successful group result inside it.

This performs extra real work. It is a proposed new private qualification route, not an already available helper or a free reuse of a previously executed read. Internal ordinary capture/projection scans remain real even though the top-level unit ranges are disjoint. Do not claim a universally linear total from disjointness alone.

The alternative shared-leaf approach would need the complete cell dispatcher, nested margin/border Start and Empty behavior, skip/capture rules and all other current style/default reader dependencies. A ten-leaf enum plus a mirrored nested event machine still leaves other families uncovered and creates more places where parser policy can diverge. Sharing a concrete assignment primitive is reasonable where independently useful, but I do not recommend that expanding parallel grammar as this D1 repair. No table/borders visibility extraction is needed merely to reuse the actual complete existing readers.

An incomplete-domain decline strategy is acceptable only if it independently preserves every existing positive. Blanket Some refusal, skipping every changed frame or suppressing an entire style merely because a newly qualified field lacks an omission record fails that condition. For example, existing closed-layer extra-field/opaque cases intentionally retain the conditional-root omission while declining layer promotion at styles.rs:8074 through8081. A general unknown-field decline would lose that positive. Complete ordinary reader reuse distinguishes actual valid content from an actual reader error without granting new omission membership.

## Required private shared-reader separation

The full current CT_Style facade is not callable qualification under lower Some(r=Word). CT_Style::from_xml_with_prefixes rejects fixed writer conflicts before content at styles.rs:1945 through1946, and repeats those guards for conditional children at2168 through2169. Calling it unchanged would reproduce the already documented wrong facade premise. Removing or weakening those public-path guards is also unacceptable.

Recommend a private shared CT_Style reader core in existing styles.rs with two concrete purposes: existing fixed-writer admission and metadata semantic qualification. A concrete private enum or equivalent explicit private policy argument is sufficient. Both paths must execute the same header, content, decoder, capture/skip and return logic. The ordinary existing entrypoint selects fixed-writer admission and preserves both root and conditional guards at their exact current positions. The qualification entrypoint skips only these fixed-publication namespace-policy checks. It still decodes attributes and content with the actual supplied frame, including local rebinding, and propagates real content errors. It is not a permissive replacement public reader.

The implementation must factor the actual existing body, not copy it into a second validator. A possible private shape is a reader-core method taking the existing reader, opening header, word-prefix list and namespace-binding list plus a two-case private purpose. It returns the existing Result<CT_Style>. This is a proposal, not a claim that this callable exists today. The actual second consumers would be the unchanged ordinary wrapper and the unit qualifier. No new public parameter, borrowed-current-model API, trait, generic, module or file is justified.

CT_DocDefaults::from_source_xml_in already supplies the complete actual defaults semantic reader at styles.rs:2696. Reuse it for the certified defaults unit, without new source/public API or a handwritten wrapper grammar. Preserve actual source-copy, LAST wrapper/property and RPr projection behavior. The qualifier's temporary model is discarded, not used to substitute a live current model or create eligibility.

Build the reader context from the actual selected namespace frame. Do not use a requested-binding assumption, synthetic canonical wrapper or just an arbitrary set of Word prefixes. styles imports numbering::word_prefixes_at, whose implementation at numbering.rs:658 retains encoded namespace bindings as well as Word membership. parse_scoped_ppr_with_style_observation uses that retained foreign-w binding at numbering.rs:1470. Preserve this exact context representation, default namespace and local overrides. Ordinary trim/capture configuration must also match the real caller. Normalized temporary capture bytes may belong to the ordinary reader, but must never overwrite the selected publication or become its coordinate authority.

Initial product scope can therefore remain styles.rs: private core extraction/purpose, complete-unit qualification and result transport, plus tests/observations in its existing test module. Table/RPr/PPr/border bodies and their public or pub(crate) signatures stay exact. If a concrete additional caller prevents that scope, return the exact dependency before expanding it. This report grants no Source lease.

## Error priority, resources and lifetime contract

A semantic parse failure declines omission authority for its unit and preserves that unit's complete conservative selected bytes. It is not a new public InvalidValue/XML error, an eager raw-state validator or a synthetic Unserializable proof. Existing namespace/coordinate inability remains conservative or its existing metadata error as currently specified.

Keep metadata/backend failures distinct from semantic rejection. New context copies, unit bookkeeping and owned scratch must reserve fallibly before growth and retain the existing pending Allocation/result seam. Do not turn every reader Err into false if it can represent an actual resource or transport failure. Inventory the concrete reader error variants. Borrowed-slice syntax/value/attribute/UTF8/numeric failures are semantic rejection. An actual recoverable allocation or I/O/transport failure must retain error identity/result behavior, not become successful optimization decline. Explicitly classify typed variants at the reader boundary, not message text.

If preserving a nonsemantic reader error requires private result transport to existing OxmlError rather than the two-case StylesPlanFailure, that private signature/transport extension is justified. Convert known metadata Coordinates/Allocation failures at their own boundary. Do not pass a metadata Coordinates InvalidValue through a semantic-error classifier. No new public error enum is required, and no catch_unwind or recoverable environmental OOM promise is selected.

The existing writer must finish before optional qualification. Its real conditional errors at2643 and defaults read/merge errors at2870 remain first. Native root replay, conservative read/proof and append classification retain their original mandatory ordering before optional errors are consumed. The low-level consuming seam at styles.rs:1621 through1655 must retain selected-buffer ownership and pending-error precedence. Do not move a new semantic reader into ordinary fragment/source publication or ahead of those stages.

Account for the added parser traversal, context strings/vectors, temporary CT_Style/CT_DocDefaults, raw captures, projections, decoder strings, destruction and simultaneous storage. Defaults explicitly copies source at styles.rs:2703, captures children at3054/3062, and RPr constructs a projection at3005. CT_Style collects modeled/extra raw buffers at1982/1983. These are fresh materializations despite borrowing the outer unit slice. They are not a model clone, but they are not zero-copy or prepaid work.

Adopt only one live temporary qualified-unit model at a time, dropped before reading the next unit and before mandatory final cache/reference growth. Original emission, possible replacement buffer, namespace maps, current owner stack and records can coexist with it. No whole-part clone, retained model cache, per-leaf reparse, all-roots search per event or new index catalog is selected. New real observations must measure unit calls/actual input spans, transient context/storage and real refusal seams. S1's compact geometry/owner distinction stays intact, with a bounded unit outcome rather than dense state on opaque depth. No invented quota, increased allowance, Source/Field permission or silent disabled meter can fund these reads. Full backend/finite-phase admission still requires its named evidence before formal acceptance.

## Minimum next tests and staged scope

First append an independently collecting tests-only aggregate to the existing module on unchanged0af. Use existing admitted conditional/cell readers and actual final bindings for the primary bad Start followed by valid equal Empty, proving the numeric Err and cursor before the last sibling, then comparing complete expected bytes for the entire affected style unit. Preserve every old41 body/vector. Missing proposed reader APIs and facade-prefix refusals earn no semantic RED.

Include these discriminators with independent full-byte expectations and actual physical producer/certificate premises:

- Bad width, then a valid different-slot child and valid equal late width. Valid-late success cannot clear the failed unit.
- Newly Word invalid gridSpan, nested margin width and a non-top border-edge measurement before later certified width. Their successful/local-foreign partners distinguish real errors from names or opaque text.
- A currently witnessed RPr unit with a newly qualified invalid size/spacing measurement before later bold, and PPr spacing/indent failure before later paragraph witnesses. Reuse the actual existing projection/scoped readers, not a new test grammar.
- A style-level scalar/header error affecting a later property, and a later conditional in the same style. Both test whole-style dependency coverage rather than cell-only propagation.
- Independently emitted safe styles before and after the bad style, plus safe defaults. Their existing qualified omissions survive. A failed defaults unit and later wrapper cannot revive each other, while a separate style remains independent.
- None, unchanged Some, nonWord, local rebinding only on the bad node and local rebinding on both nodes. A valid late equal Empty still retargets when the formerly bad node is actually foreign or valid. Existing closed-bold, outer-defaults, header guards, raw boundaries and opaque positive vectors remain exact.

Cell/conditional cursor/error evidence can use available current readers immediately. Whole-style semantic qualification under the new private purpose is not currently callable. After a genuine current-producer RED is sealed, grant the mechanical shared-core extraction separately, prove unchanged fixed-publication guard/error behavior and actual qualification-mode context, then wire unit veto in a distinct production step. Do not relabel a helper compilation result as old-source RED or change an expected vector to match output.

After each authorized Source phase freezes, use the scoped existing-lib batch with actual membership, source/artifact, child identity/wait and semantic row evidence. Check that each certified disjoint unit invokes at most one top-level qualification read, while honestly retaining internal reader scans/copies. Exercise actual new reserve-failure seams and old mandatory writer priority. Return any new premise, positive-vector, allocation or ordering failure before further repair. A new independent implementation review is still required after actual repair.

## Smells and nitpicks

0 smells.0nitpicks. The reader-coverage gaps above retain D1. Disclosed full165/general-layer/finite-phase/API/current Native/15mutant/strict/formal/final debt is not a separate manufactured finding.

## Handback

This is the recommended bounded design decision for INT to adopt after reading, not a second production repair or full-story approval. Current0af/41tests and bounded D2/S1 closure remain unchanged. Native/Word/application/schema/performance evidence was not inferred from internal source. All full resource, API, Native, Source, baseline49, bindings, Word, CI, SemVer, strict, formal LOCAL and final sprint riders remain pending.

Only this sole report was written. No Source, helper, temporary file, scratch, runtime, target output, Git state, plan, status or evidence was changed. The pass ends here. All canonical/private review ownership returns to INT for its separate tests-first, refactor and repair decisions.
