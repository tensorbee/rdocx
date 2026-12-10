# F-X364, Use physical modeled namespace-owner spans in BOM parts

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

This approved contract is implemented in the formal claimed worker on Base `f1f9cf4ad0dd349eaebae77510d080d03d46b49d`. The historical prospective-prototype sections retain their actual source and composition boundaries. Current formal implementation and independent pass2 evidence are recorded below. The actual reviewed integrated LOCAL checkpoint is recorded below. This plan stays approved with final sprint acceptance pending. No prospective composition is relabelled as current canonical Native qualification.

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

The last row preserves the existing difference between whole-reader discovery and strict child eligibility. Do not impose story-parser opacity semantics on this distinct namespace reader or make its two policies agree by broadening the child. The required fixed expectation is physical +3 for marked whole spans and the same valid child eligibility as the plain partner, while truly ineligible opaque/body/scope/error cases keep their policy. That unmodified standalone run makes no fixed-execution claim. Subsequent authorized Native prototype RED/GREEN is documented separately below.

## Dependency readiness

F331 is actually done locally and integrated. F364 must not depend on F363 or F362. Its actual canonical direct span/child proof can be built on current F331 alone. Prospective public composition with unapproved F363 is separate. F364 must be independently reviewed, implemented in a freshly claimed canonical worker with its own target and integrated at an approved genuine LOCAL checkpoint before F363's actual full public gate. F362 then consumes the completed F363 ancestor. No reverse dependency or prototype completion shortcut.

## Acceptance criteria

| ID | Setup | Required observation | Design evidence/current debt |
| --- | --- | --- | --- |
| A1 | Registered actual772byteplain output plus only signature | Physical whole spans and complete exact tag slices, marker discovery/replay no truncation | Historical prospective proof retained. Formal four-case Base RED and exact772 Base RED, fixed five-case GREEN actual |
| A2 | Start/Empty/End, zero/one/many owners, nested eligible owners | All starts/ends physical and ordered, empty list distinct from None/error | Historical matrix retained. Formal direct and child fixed assertions pass |
| A3 | Head-child-tail None/Some physical interval | Valid plain/marked child entry/exit agree, relative subtract/rebase once | Formal Base child RED and fixed child/frame/part/masked assertions pass |
| A4 | Child contains another body or scope does not restore, malformed input | Existing ineligible/error behavior, never successful empty proof or new admission | Formal opaque/malformed and applicable Source/foreign/sticky controls pass |
| A5 | Declaration/w/q/default namespace aliases, multibyte text, interior FEFF and duplicate/redundant/shadow declarations | Exact input0or3, current namespace/error/opaque/snapshot semantics | Historical12case matrix retained. Formal physical-span assertions and affected namespace controls pass |
| A6 | Frame/part/masked/staging spans | Closed guard, exact contexts/part partition and current actual bytes, complete all-or-none list and physical rebasing | Formal frame/proved/masked/current-context assertions pass |
| A7 | Existing template/public ordinary mutation, comment move/projection and save/reopen | Actual public F363 body48 and related24 GREEN with promised counts/content/original callback and atomic refusal, current ordinary Source controls intact |Historical18marked failures and prospective72 successes retained separately. Formal ordinary controls pass. F363 integrated provider public gate remains pending |
| A8 | Source/Field and paid output | No added Original/current/Field input or quota, no read fact becomes writer permission, actual selected output/copy remains charged | Formal production arithmetic only, applicable155-control and current scoped gates pass. Final Source/resource union pending |
| A9 | Final provider lifecycle | Independent contract/microscope, reviewed bytes integrated as ancestor of consumer, approved LOCAL gate and policy | Independent design and implementation reviews pass. Reviewed integration, LOCAL status/ancestor transaction and final acceptance pending |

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

- [x] INT adopted the exact private mechanism and separately granted a bounded prototype source phase. Independent different-agent contract review and INT approval still precede implementation claim.
- [x] Prospective proof remains separately attributed. Formal claim-Base RED, fixed direct/child/frame/replay proof, six semantic mutants and exact restoration are complete at the recorded boundaries.
- [x] Actual independent contract closure and INT approval.
- [x] Actual canonical F331 dependency repin, claimed worker and own target.
- [x] Claim-Base RED, fixed local scoped gates, approved HLD04/HLD10 updates and independent implementation microscope pass2 with 0 defects, 0 smells and 0 nitpicks.
- [x] Exact reviewed integration and genuine LOCAL checkpoint before F363 claim, all final riders retained.

## Open questions

No new product choice is requested. INT selected exact-input displacement and existing semantics at Q90 registration. Prospective Native fixed/consumer/public/mutation proof is complete as recorded below. Formal worker/source readiness and independent implementation review now pass at the boundaries below. Reviewed integration, provider-prefix checkpoint and final qualification remain pending. The separately granted prospective Source phase is ended, no Source lease remains.

## Prospective Native evidence revision

Native before-product direct/child/frame/replay group is actual0PASS4semanticFAIL, artifact12d0faf0caab27e663dc1be7e54da9d25e8466ce2e87ac4e7a8a2e5500a84f61. Plain child/frame/replay controls pass before marked failures. It is separate from the earlier standalone proof. Exactly the same Native fixtures/assertions then pass after only producer displacement once and physical start/end. Initial full composed group15PASS0FAIL includes all48body and24admittedrelated public cases, original callback/count/content/save-reopen, marker/callback/foreign/sticky negatives, actual frame/proved/masked and raw opaque preservation. Fixed/source/artifact receipts retained. This is prospective F363 composition, not a current-canonical Native build or genuine LOCAL checkpoint.

The design-only previous downstream refusal observer is removed from live code and retained as immutable evidence. It must not become a shipping expectation. F363's3line product and six F362 core/resource controls remain, with all six non-NativeDoc guards frozen. All six precise mutants compile and fail semantically. M5whole-span controlPASS/childstateFAIL1/1, M6actualdouble-rebaseconsumerFAIL. Exact final source restoration and full15composedcontrolsPASS, including actual48body+24related public cases with no exclusions. Existing78template and64namespace/comment tests PASS, alltargets0. Ownedhelper/tests rustfmt0 and export-rootadapters0. StrictNativequalification remains blocked by the same21frozenlowererrors as exactf683baseline, fullNativefmt1 remains inherited. no forbidden fix or NativePASS claim. No shipping consumer/lower/API/quota edit is authorized, only the planned M6 consumer negative with exact restoration.

## Final prototype identity and lease boundary

Production Source difference is only modeled_owner_piece_spans three lines. Product-only.patch excludes F363/F362 bridge, tests, observer and all controlled consumer variants. NativeDoc0dc365b0c3ea6cf5436494fc577983c8afef11cf9b641370a5d41f07aa313d10, final restored unit291a81fa82fd3e38ef11fb96c6c2fa8b9f782e8c820eb379e2f8df4d878fba84. Initial fixed unit149d666c and actual Native Base12d0faf0 are separately retained. Every mutant source/executed binary/config/log is identified. Standalone original-function evidence remains separate and is not used as Native RED.

Seven exact product/probe hashes match the initial fixed full-run receipt after restoration. Four lower/Core/Field files, Templatec1df8a83 and probee7165067 never change. All source/test intent is frozen, no Cargo active, product source lease explicitly returned before documentation archival. No further Source write is authorized. Neither private candidate nor prototype is approved, claimed or LOCALdone. IndependentF364contractreview, INTapproval, actualcanonicalworker/target/strictgates, listedHLD and independentmicroscope/genuineLOCALcheckpoint plus finalunion remain mandatory.

## Contract closure and INT draft adoption

The INT adopts the exact-input three-line producer correction, including start translation before child entry/exit and end translation for every recorded owner. Existing whole/child/frame/part/replay/comment/source consumers and their distinct Some-empty, None and error outcomes remain binding. No new callable public surface or unresolved product choice is introduced. Prospective fixed direct/child/frame/namespace/source/public proofs and six precise mutants/restoration are now recorded. Canonical approval still requires actual independent contract review of that evidence and the exact genuine LOCAL boundary. Actual canonical claimed worker and approved LOCAL provider gate remain separate later obligations.

Prototype order is clarified to match the canonical design workflow: a separately authorized design prototype may establish the missing proof while this plan stays draft. Independent contract closure and INT approval still precede an implementation claim. No previous private source phase resumes implicitly and no current-source qualification follows from an unchanged-helper standalone execution. The exact per-tree source lease, component guards and pending inherited prototype-only style/lint debt must remain explicit.

## Independent contract pass1 factual correction

Actual independent report9c66cd82 finds0defects0smells1nitpick. N1 asks that the final lifecycle line unambiguously name the F364 contract review instead of the334token. The INT corrects only that token and registers Q-S961-INT-91 against existing F364A9, no duplicate product story or scope change. All138frozen inputs, product, tests, guards and actual observations remain unchanged. Independent closure remains pending, no plan approval or new product execution is claimed.

## INT contract approval

Actual independent pass2 report4f9abc1a has0defects0smells0nitpicks after the Q91factual label correction. The INT read both complete reports and approves the bounded three-line producer contract and its exact genuine LOCAL provider gate. Representative proof is actual and authenticated at its private composition, including Native semantic RED, restored15controls, all72public cases and six precise mutants. No current-canonical qualification or completion is inferred.

Actual F331 source and dependency completion must be re-pinned at claim. Implementation must use a fresh canonical worker and its exclusive target, port only the three-line production hunk and applicable existing-module assertions, preserve actual Base semantic RED, clear fixed direct/child/frame/replay/ordinary-source gates and strict current-canonical checks, update HLD04/HLD10 and obtain independent implementation microscope until0defects0smells0nitpicks. The unapproved F353/F362/F363 whole Native file and test-only known-refusal observations must not be transplanted. F363 must still clear its complete public/source gate on the integrated actual provider ancestor. Final Source/resource/binding/native/Word/hash49/CI/three-host and full sprint riders remain due. Plan stays approved until actual final acceptance and no baseline is rewritten.

## Independent implementation pass1 remediation, Q-S961-INT-94

Formal independent report04fa2138has0defects1smell0nitpicks. The INT fully read it. S1under existing A1requires the exact accepted772byte plain render output, not only the four independently valid new coordinate fixtures. All actual formal4+155controls and six compiled semantic mutants remain valid at their precise source/test boundary, but do not supply that exact reproducer. No algorithm defect or new product invariant is established.

Port the exact custody actual-rendered-plain.xml bytes1f94b7feecaa4cbe5e088d04d0d8c6c71fb63d868a203067801547fdeaf3c1c7 and the same bytes with only leading EFBBBF, hashd3d92c3a0d6bd939751af3d5a80c2ad5693775ff81f91cfdfb974dbf97c6597a, as literal data in an existing test owner. No binary fixture file or new test binary. Independently locate original complete owner start/end bytes, including marked table94..418versus oldlogical91..415, and assert exact slices plus actual namespace-marker discovery/replay without truncation. Preserve every original fixture byte, assertion and positive Source behavior.

Retain genuine original-producer semantic RED on this exact case, restore the reviewed three-line producer, and record fixed canonical GREEN. Existing counts are not promoted or arithmetically replaced. Actual scoped affected checks are refreshed only where test/source identity earns them, with exact unchanged product/lower/config applicability for the prior six mutants. Independent pass2must reach0defects0smells0nitpicks before preparation or any LOCAL checkpoint. Canonical shared records and all final riders stay pending. This section grants no Source edit by itself.

## Actual formal implementation and A1 remediation freeze

ClaimBasef1f9cf4a, branchwork/f-x364-codex, actualF331ancestry and exclusive target are authenticated. Original canonical Base four tests0PASS4semanticFAIL, fixed/restored4PASS, six compiled semantic mutants and155affected controls pass at their recorded boundaries. Strict all-target/all-feature gates, fmt/prose/adapters/diff0. Product is only the approved three-line producer, HLD04/HLD10 intent is implemented.

Independent implementation pass1report04fa2138has0defects1smell0nitpicks for exact A1fixture coverage. The INT's bounded remediation appends one test with byte-exact772plain1f94b7feand only-BOMd3d92c3a literals. Actual original-producer build0/test101,0PASS1semanticFAIL, artifact9d604f65. Plain physical8owner slices and marker reader succeed, marked spans stay logical and actual marker reader reports truncated tag before the independent range assertion. The exact claimed Base producer body is authenticated. The reviewed fix is then restored unchanged.

Actual current fixed five-test group passes5/0, artifact48995850, NativeDoc78edd7bd. Both plain/marked eight owner ranges and complete slices, marker discovery and actual byte-identical replay succeed, parsed models match. Every byte of the previous Native document prefix, including product and original four assertions, is unchanged. Only the appended fifth test changes the full358manifest. The old six-mutant and155control executions remain applicable at that explicit boundary, never relabeled as the identical current full Source manifest. New strict all-target/all-feature check/Clippy, fmt/prose/26adapters/diff all pass on current358inputs.

An initial substring-count setup guard failed before Cargo because the helper name itself contains source_displacement. That failed setup has no semantic credit. Recovery authenticates exact reversal of the three producer lines against the claim Base, and all actual outcomes above have distinct Source/config/log/executable receipts. Source/test/HLD intent is FROZEN and the INT Source lease is ENDED. Independent narrow pass2 subsequently closes S1 with 0 defects, 0 smells and 0 nitpicks, as recorded below. No LOCAL integration completion, new API/allowance/Source role, final union or baseline write is inferred.

## Factual preparation checkpoint

The INT fully read independent implementation pass2 `fce6990acfef1e8e68d450081b49c2c2adf3860e53f9158c04660b24f610f5db` and authorized metadata-only `/complete-feature F-X364 --prepare`. It reports 0 defects, 0 smells and 0 nitpicks, resolving pass1 S1/Q94. The exact approved Q94 disposition above is retained. The formal worker's five direct assertions and affected Source/namespace/ordinary mutation controls satisfy the approved genuine LOCAL regression gate locally. Reviewed integration, a fresh focused interaction check and the actual dependency-prefix status/ancestor transaction remain INT work, not a completed worker claim.

Formal Native source is `78edd7bd28d40565d85ed44673f4743b3b4bbce401f1e40c0acc3d2b4c7b73ca`. HLD04 is `55f55519d548d286f1f39aede473c20cb9c22933bdb27fe74d71814c83abbc85` and HLD10 is `4460e8f370bfd3ad45162f572ac797aea1f3df180ee93c76b7652b679b78ba3e`. These reviewed source/test/HLD bytes remain unchanged throughout preparation. The 81-file initial evidence manifest and 22-file A1 remediation manifest are authenticated. Old four-test/six-mutant/155-control executions remain qualified by their unchanged prefix, while the current five-test build and refreshed scoped gates have their separate full358 identity. No product tests or Cargo gates are rerun for metadata.

The structured handoff uses `sprint-final-acceptance`, actual named LOCAL regression evidence and deferred final hash49, expected unchanged. No baseline is rewritten. This plan stays approved and no delivery ledger, shared status, AS_BUILT or SPRINT_TRACKER is changed by the worker.

- [x] Exact accepted772byte plain/BOM assertion has genuine original-producer semantic RED and fixed GREEN.
- [x] Source/test/HLD intent is reviewed and frozen, all local implementation items complete.
- [x] Actual current scoped check, strict all-target/all-feature Clippy, fmt, prose, 26 adapters and diff checks pass.
- [x] Independent implementation pass2 reports 0 defects, 0 smells and 0 nitpicks.
- [x] Reviewed integration and focused current-canonical interaction, then genuine LOCAL dependency-prefix policy/ancestor checkpoint.
- [ ] F363 complete body48 and related24 public/source gate on the integrated actual provider ancestor.
- [ ] Final integrated Source/resource/binding/Python/CLI/WASM/schema/native/Word qualification and all applicable risk riders.
- [ ] Final integrated hash49, hosted CI, three-host SemVer, RSS/timing, full verification and sprint review.
- [ ] Final delivery acceptance and plan completion.

## Actual canonical genuine LOCAL provider checkpoint

Reviewed sourcee0b10ade/prepared4dd65c20 integrates f42f75d3. Exact Native78edd7bd is unchanged, current neighboring providers retained, all approved HLD intent merged without semantic source conflict. Actual canonical build0 in632.905s, artifact48581836d0e966b894d1f0cd567c4140cea06af2a7c5b830316405e96f54d081, followed by13focused assertions across five direct, seven template Source and one namespace-copy-ledger control, allPASS. Every358input remains unchanged. Build/test elapsed values are orchestration provenance only, not performance qualification. Reviewed policy256tests2skipped0 in201.833s.

The approved genuine LOCAL dependency-prefix gate is satisfied, with exact reviewed source an actual ancestor required in future F363 claims. LOCAL dependency status may complete with cleared active owner, while plan stays approved. F363 body48/related24 requires its actual F365 callback provider and full-location strong assertions. All named final Source/resource/binding/native/Word/hash49/CI/SemVer/RSS/timing/risk/verification/review/acceptance and delivery ledgers remain pending. Completed policy is separately recorded. No baseline or push.
