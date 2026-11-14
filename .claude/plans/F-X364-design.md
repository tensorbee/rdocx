# F-X364, Use physical modeled namespace-owner spans in BOM parts

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

This is the sole private candidate for INT adoption. This phase is read-only design, with original-function reproduction in new private tool files. No product, Source, target-sharing, canonical plan/status, claim, commit or push change. No fixed F364 prototype or source lease is claimed. Independent different-agent contract review and INT approval remain required.

## Problem

Canonical document.rs modeled_owner_piece_spans:3660 records logical quick-xml start/end positions and compares them to physical child intervals. Its modeled_owner_spans wrapper:3646 and namespace_owners_from_spans:4511 consume those positions as original byte slices. A leading EFBBBF signature is omitted from quick-xml counts. The downstream namespace_owner_markers:4253 receives a truncated owner fragment. Correcting only the slicing consumer would leave child eligibility and shared span caches in the wrong coordinate domain.

The actual composed Native observer uses real plain public-render output772bytes, accepted by the unchanged namespace reader. Adding ONLY the leading signature puts the first table at94..418 while the producer reports91..415. Its fragment ends in </w:t and the marker reader reports tag-not-closed. Five producer/caller/marker bodies exactly match canonical source. Root authenticated artifact91297f2e/source5d451910 and registered Q90 at8822d7dd. No canonical Native rebuild or fixed GREEN is inferred.

## Spec reference

- HLD14 F-X364/Q-S961-INT-90, exact-input physical spans, child entry/exit and retained namespace/Source semantics.
- docs/hld/04-opc-and-packaging.md:3, exact-input physical BOM displacement and original byte preservation. Its current-model/body-frame proof paragraph and Producer read and writer authority paragraph retain complete source/context and paid output requirements.
- HLD10 Native template contract around2912-2948, checked physical owners, original callback location, staged mutation and save/reopen.
- F331 actual integrated provider71b2cb7d and LOCALcheckpoint891151da.
- F309 integrated ordinary source displacement policy and separately retained final debt. F343 keeps its distinct approved field/generated/styles inventory. This successor changes neither historical completion nor scope.

## Approach

Change ONLY existing modeled_owner_piece_spans in Native document.rs. Compute story_xml_source_displacement(xml) once for the exact complete input. Add it to the existing start before child entry/exit comparisons and to end immediately after successful event read. Those same physical values feed Start/Empty spans and End updates. No consumer-side compensation or stripped buffer.

The existing helper returns usize0for plain input, declaration input without a leading signature and meaningful interior FEFF,3only for the initial EFBBBF bytes. Reader positions are bytes, not characters. For an allocated input of length N, the translated positions remain within its physical bytes. No conversion, rounding, unit or public API changes.

Keep the exact parser, namespace decoder, inherited/rebinding vector policy, six modeled local names p/tbl/tc/sdt/hyperlink/r, inside-body and child eligibility state. Preserve the existing distinction among Ok(Some(spans)), Ok(None) and Err. Some(empty) is not an ineligible or failed proof. Keep all child/body boundary and namespace-stack restoration checks. Do not add schema admission, general raw XML validation, Source input, allowance, trait, generic, module, file, crate or flag.

Leave namespace_owner_markers, candidate/marker/logical snapshot readers and story_element_end fragment-relative. Their actual owner slice starts at the physical tag and does not contain the part's leading signature. Child proofs still subtract physical child_start exactly once. Full-part composition still adds the physical child cursor exactly once. Head spans remain part-relative and tail spans tail-relative. No fresh ingress or matching by text/part name.

## Consumer map

The accompanying caller-inventory.json enumerates70 direct references, including tests, with exact source lines. All production families below must retain their existing guards.

| Family | Actual callers/consumers | Required ownership and coordinate behavior |
| --- | --- | --- |
| Whole input | modeled_owner_spans:3646, nested_modeled_namespace_owners:4502 | Physical whole-input positions, unchanged declaration/marker/snapshot policy |
| Slice consumer | namespace_owners_from_spans:4511 | Exact original byte slice for every recorded owner, no compensation |
| Replay | replay_nested_namespace_declarations_in:4823 fallback modeled scan | Exact candidate bytes or complete independently proved list, ambiguity checks and actual paid writer remain |
| Per-child empty proof | BodyBlockScan::empty_namespace_owner:10307 | Exact head/child/tail, closed_word_body and scope match, failure/nonempty declines rather than publishing empty |
| Per-child span proof | BodyBlockScan::namespace_span_proof:10375 | Physical Some(child_start..child_end), entry/exit qualification, contained spans then subtract child_start once |
| Frame empty policy | MainPartBlocks::frame_namespace_policy:12231 | Actual empty body gap, exact shell/context, only successful empty owner list qualifies |
| Frame spans | MainPartBlocks::frame_namespace_spans:12309 | Actual shell and empty gap, head/tail split using physical head length, no across-gap owner |
| Part composition | MainPartBlocks::proved_namespace_spans:12400 | Exact part partition and frame/child contexts, contained relative pieces rebased with physical cursor, no partial success |
| Masked staging | masked_query_namespace_spans:12508 and store_proved_namespace_owners:12617 | Actual old/new partitions and contexts, freshly qualified changed pieces, positive complete list only |
| Local edits/save | plain_local_edit_facts:4646, replay_unsavable_body_edit:4677, Parsed retained facts:8574, flush and unsavable guards | Same current package/model and namespace safety policy, failed proof remains fallback/refusal |
| Comment publishers | comment_move_source_with_namespaces:34907, namespace_restored_main_source:35671 | Source/candidate complete physical spans, actual matching markers/logical snapshots and selected comment pair, no value-based origin recovery |
| Table/local edit query | plain_removable_paragraph:38814, compute_unsavable_body_edit:42881 | Existing resource/model/local-edit gate remains, corrected source facts are not writer authority |
| Public template consumers | Existing body/header/footer/row legacy/versioned/formatter routes via actual F363 composition | Counts/content/original callbacks/atomicity/save-reopen, distinct from private span proof |

closed_word_body:13407 already delegates to the physical scan_story_owners and single_frame_body with the actual covered interval. It is not a second fix target. The producer is the inconsistent piece after that existing body guard. document_namespace_scopes and exact byte/context comparisons stay unchanged.

## Behavior contracts

The registered whole-input Native witness is actual and attributed to composed private F353/F362 plus the three-line F363 fix. F363 body48calls currently produce24plain successes,6marked successes and18marked downstream failures. Related admitted row-loop paired Base is12plainPASS/12markedREFUSE and fixed24PASS. Whole-table-loop failures on unmarked Base are explicitly nonadmitted attempted fixtures, not evidence of promised acceptance.

Additional read-only reproduction copies the UNMODIFIED producer and six actual free-function callees plus exact ModeledOwnerSpan shape into a standalone rustc program. The existing Error/Oxml/quick-xml libraries are identified by complete hashes. Instrumentation-only thread-local counters have the original default state. Compile0/run0 at Rust1.97.1 opt1/debugasserts, source and executed binary hashes, commands and before/after seven product guards are in original-probe-receipt.json. This is original-helper execution, not a fixed prototype or canonical Native consumer build. An earlier missing-import compilation failure is retained and is not semantic RED.

Actual head/child/tail observations:

| Case | Plain physical child and result | Marked physical child and unchanged result |
| --- | --- | --- |
| Empty region |112..112, Some(empty) |115..115, None |
| Empty owner |112..148, Some(p112..148) |115..151, whole p112..148 but Some(child) None |
| One paragraph with run |112..187, p112..187/r136..172 |115..190, whole unchanged logical spans and Some(child) None |
| Many owners |112..154,3spans |115..157, same3logical spans and Some(child) None |
| Opaque inner Word body | Whole reader's existing p130..136, child None | Existing whole p130..136, child None |

The last row preserves the existing difference between whole-reader discovery and strict child eligibility. Do not impose story-parser opacity semantics on this distinct namespace reader or make its two policies agree by broadening the child. The required fixed expectation is physical +3 for marked whole spans and the same valid child eligibility as the plain partner, while truly ineligible opaque/body/scope/error cases keep their policy. No fixed execution is claimed yet.

## Dependency readiness

F331 is actually done locally and integrated. F364 must not depend on F363 or F362. Its actual canonical direct span/child proof can be built on current F331 alone. Prospective public composition with unapproved F363 is separate. F364 must be independently reviewed, implemented in a freshly claimed canonical worker with its own target and integrated at an approved genuine LOCAL checkpoint before F363's actual full public gate. F362 then consumes the completed F363 ancestor. No reverse dependency or prototype completion shortcut.

## Acceptance criteria

| ID | Setup | Required observation | Design evidence/current debt |
| --- | --- | --- | --- |
| A1 | Registered actual772byteplain output plus only signature | Physical whole spans and complete exact tag slices, marker discovery/replay no truncation | Original actual Native RED authenticated, fixed proof pending |
| A2 | Start/Empty/End, zero/one/many owners, nested eligible owners | All starts/ends physical and ordered, empty list distinct from None/error | Original read-only matrix actual, fixed pending |
| A3 | Head-child-tail None/Some physical interval | Valid plain/marked child entry/exit agree, relative subtract/rebase once | Original plainSome/markedNone actual, fixed and actual BodyBlockScan consumer proof pending |
| A4 | Child contains another body or scope does not restore, malformed input | Existing ineligible/error behavior, never successful empty proof or new admission | Existing opaque child original controls actual, expanded fixed negative matrix pending |
| A5 | Declaration/w/q/default namespace aliases, multibyte text, interior FEFF and duplicate/redundant/shadow declarations | Exact input0or3, current namespace/error/opaque/snapshot semantics | Full exact-case fixed matrix pending, no new validation claim |
| A6 | Frame/part/masked/staging spans | Closed guard, exact contexts/part partition and current actual bytes, complete all-or-none list and physical rebasing | Consumer map/source proof complete, actual fixed controls pending |
| A7 | Existing template/public ordinary mutation, comment move/projection and save/reopen | Actual public F363 body48 and related24 GREEN with promised counts/content/original callback and atomic refusal, current ordinary Source controls intact |18marked public failures retained, fixed/canonical evidence pending |
| A8 | Source/Field and paid output | No added Original/current/Field input or quota, no read fact becomes writer permission, actual selected output/copy remains charged | Proposed production change only arithmetic, actual canonical scoped/source proof pending |
| A9 | Final provider lifecycle | Independent contract/microscope, reviewed bytes integrated as ancestor of consumer, approved LOCAL gate and policy | Not done or waived by draft/probe |

## Test matrix

- Independently find exact tag starts/ends and source slices in the original buffer. Do not compare two equally shifted producers or trust the legacy logical oracle for BOM.
- Combine plain/marked and declaration/no-declaration with existing w/q/default bindings, multibyte preceding/inside text and interior FEFF. Include Start/Empty/End and multiple/nested owners with exact lexical preservation.
- Use empty child interval, empty owner, one and many owners, a legitimate closed wrapped child and the existing opaque inner-body rejection. Include body entry/exit inside the child, namespace state that does not close, parser failure and unavailable bounds through existing actual callers. Keep exact existing fallback semantics rather than inventing a general bounds API.
- Test actual BodyBlockScan namespace_span_proof and MainPartBlocks frame/proved/masked consumers on marked head-child-tail and full source. Compare complete physical list to independent offsets and actual whole scan, then relative child coordinates to literal child slices. Positive context must be complete before reuse. Changed head/tail, namespace root/body bindings, part bytes or invalid child leave the proof unavailable.
- Exercise actual public legacy/versioned/formatter body and row routes plus related header/footer accepted row fixtures. Preserve counts2or0, exact original callback part/owner/path/occurrence/order, lexical unknown bytes and saved/reopened topology. Keep callback failure, invalid marker, source/foreign/sticky refusal and held/current package atomicity.
- Retain comments/source namespace preservation paths and ordinary marked save/edit controls from current F309/F329/F331 obligations. Do not replace actual public output with a helper comparison.

## Rejected alternatives

- Strip/reinsert BOM or adjust only namespace_owners_from_spans. The former changes source bytes, the latter leaves child eligibility/caches wrong.
- Add3onallinputs or use character counts. Plain/interior/multibyte independent controls reject these.
- Shift only emitted spans. Physical child state transitions remain wrong, demonstrated by empty-child eligibility.
- Re-record the legacy oracle's logical BOM values. Existing plain semantic oracle remains unchanged, new marked tests use independent physical bytes.
- New Source API, cache/history, wrapper, module, trait or quota. None is needed for exact-input offset translation.

## Test plan

**Test gate**: regression.

Named local tests in existing document.rs module: fx364_modeled_owner_spans_use_physical_bytes, fx364_child_namespace_spans_keep_physical_entry_exit, fx364_namespace_owner_discovery_preserves_actual_bom_fragments, fx364_current_frame_and_masked_namespace_spans_preserve_context. Reuse actual Source/namespace/comment controls where applicable. Public composition uses the exact F363 admitted body/related row fixture inputs and retains its Base outcomes distinctly.

Before product edit, claim-Base direct/child assertions must fail semantically on the original helper with independent offsets. Public Base failure is attributed only when actually reached. Preserve the exact fixture/assertion set through fixed GREEN and record real source/toolchain/artifact/config identities. A missing symbol or compilation failure is not semantic RED.

Precise variants: omit physical start, omit physical end, double displacement, force3onplain, shift only final span writes while retaining logical child state, and double-shift in the actual child rebase consumer. The end case needs an Empty and complete End-tag slice discriminator. The state-only case needs empty and nonempty Some(child) eligibility. Consumer mutation is only a controlled test variant within approved affected existing Native scope, not a new shipping fix. Each must compile and have an observed semantic killer, with exact source restoration and fixed rerun. If a proposed variant is actually equivalent, prove and replace it.

Existing modeled_namespace_scope_sharing_matches_original_policy and declaration-copy controls remain authoritative for their existing no-leading-BOM inputs. Keep the legacy implementation unchanged. Newly marked vectors assert independent physical expectations and parser/eligibility policy rather than cloning its logical coordinates.

Scoped checks include direct/child/frame/replay/source/public controls, affected existing template/namespace/story/comment tests, check/alltargets, owned and actual changed-crate fmt/strictClippy, prose/adapters via explicit export root when relevant, source guards and independent microscope until0defects0smells0nitpicks. Private composed prototype currently has frozen predecessor formatting and21Clippy errors before Native. Record them rather than touching unrelated frozen code or calling the gate passed. Actual canonical worker must satisfy genuine scoped gates.

Do not run a new whole workspace/native/Python/Word/RSS/CI/SemVer/hash campaign per prototype. Their final union remains due. Prior49prototype applicability needs exact unchanged no-BOM paths, never baseline re-recording.

## Genuine LOCAL provider gate

Before F363 may use the LOCAL provider exception, require actual current canonical F331 worker direct and child semantic RED, fixed direct/frame/replay/namespace/source GREEN, known actual marked ordinary save/edit and applicable public controls, meaningful mutants/restoration, listed HLD updates, strict scoped gates and independent zero-finding microscope. Prospective F363 composition must then clear all48body and24admitted related cases before F363 itself is completed.

The reviewed worker product must equal integrated bytes and be an ancestor of the F363 claim Base, recorded with status-policy checks. Draft approval, standalone original-function reproduction, an overall process exit0 or partial public success does not complete the provider. All AS_BUILT/tracker/final review and acceptance obligations remain normally owned.

## HLD impact

- docs/hld/04-opc-and-packaging.md, exact-input physical modeled namespace spans and strict child eligibility, original source/read/writer distinctions.
- docs/hld/10-bindings-spec.md, retained namespace/checked template and ordinary publication consistency for leading UTF8 signature, without API or grammar expansion.

## Risk routing

Parser/serializer: exact bytes, Start/Empty/End, aliases/opaque/declaration validation, preserved unknown XML and existing child order. Cached read facts/projections: exact current part/frame/child contexts, held/fresh/masked cases and no writer authority from a positive namespace fact. Shared semantics: whole, per-child, replay/comment/local edit/public template callers. Grammar/scope: zero/one/many, strict child ineligible versus error and already admitted public owner constraints. Bounded work: preserve actual parser/scan/paid output and no allowance or performance promise. Final integrated source/native/binding/Word/hash/risk union stays due. No public API, bindings, dependency graph, fonts, unit conversion, flag, crate/module/file/trait/generic is added.

## Hash harness

Expected unchanged. For sample input without a leading signature the displacement is0and arithmetic is identical. The current actual sample/generator no-BOM applicability receipt and prior49check are evidence only for that exact prototype source. Final integrated49check is still required and no baseline may be re-recorded. Any unexplained delta blocks acceptance.

## Implementation checklist

- [ ] INT adopts the exact private mechanism and separately grants a bounded prototype source phase. Independent different-agent contract review and INT approval follow actual representative proof before implementation claim.
- [ ] Representative fixed span/child/frame/source/public proof, real mutants and exact restoration in authorized scope.
- [ ] Plan approval, actual canonical F331 dependency and claimed worker/own target.
- [ ] Claim-Base RED and fixed complete scoped gates plus HLD files and independent microscope.
- [ ] Exact reviewed integration and genuine LOCAL checkpoint before F363 claim, all final riders retained.

## Open questions

No new product choice is requested. INT selected exact-input displacement and existing semantics at Q90 registration. Actual fixed prototype/consumer/public/mutation proof, canonical worker/source readiness, independent review and final gates are pending verification, not implied approval. No source lease exists in this read-only phase.

## Contract closure and INT draft adoption

The INT adopts the exact-input three-line producer correction, including start translation before child entry/exit and end translation for every recorded owner. Existing whole/child/frame/part/replay/comment/source consumers and their distinct Some-empty, None and error outcomes remain binding. No new callable public surface or unresolved product choice is introduced. Canonical approval remains blocked on representative fixed direct/child/frame/namespace/source/public proofs, precise mutants/restoration and actual independent contract review. Actual canonical claimed worker and approved LOCAL provider gate remain separate later obligations.

Prototype order is clarified to match the canonical design workflow: a separately authorized design prototype may establish the missing proof while this plan stays draft. Independent contract closure and INT approval still precede an implementation claim. No previous private source phase resumes implicitly and no current-source qualification follows from an unchanged-helper standalone execution. The exact per-tree source lease, component guards and pending inherited prototype-only style/lint debt must remain explicit.
