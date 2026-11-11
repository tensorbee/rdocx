# F-X299 private owner-gateway source review, pass 1

Independent reviewer: Codex, scope_successor_design_review. Successor author: s96_parallel_readiness, as assigned by Root. The preserved predecessor package proposal is Cell-authored. This reviewer did not author either closure packet.

Bounded verdict: **0 defects, 0 smells, 0 nits**. The finite private package/media/Parsed gateways and borrowed-master callable are source-closed as a proposal. No implementation, whole F299 approval, F295 provider completion, graph/index/allocator selection, actual work improvement or runtime qualification follows.

## Authenticated scope

Read the complete successor report/handoff, both lexical inventories, source pins, the preserved original partial review, current canonical F299 draft and actual affected package/media/stage/importer/field/master consumers.

Packet `/private/tmp/s961-f299-owner-gateway-closure-1` has five sealed members. All lengths and hashes match:

- MANIFEST.json: `c0447401dc0539d33950cbf392c2be316620ba0445052117e14d11bc8bf2dda2`.
- REPORT.md: `86877bbbd81812b35ef72ef94d314a60145ab22aad7de0d08b9eb9d2821c6caa`.
- OWNER_SOURCE_OCCURRENCES.json: `feef1307d2c4e6fc503a7db80f12089392b3c58e799af23172c053e9d62e91f1`.
- DELEGATE_CALL_SITES.json: `580cd5f8bd9f0586d616330c0e446cd7c18698e91f0fb982956740a9df2c98d1`.
- SOURCE_PINS.json: `8c24dea242faf26052853586da709bdb24616bebc36ea3baa96914ba5cfee273`.

At initial authentication all20 external pins matched actual source/contract/evidence bytes. Final read-only authentication later detected the separately recorded F295 metadata append below. The candidate pins remain unchanged. The two inventory files reference665 owner/access lines and250 helper-name lines under24 helper labels. Every referenced line was authenticated against actual pinned source. These totals are lexical navigation facts, not executed work, unique semantic callers or proof by count. Generic insert occurrences and local field-ID allocators remain distinct from private owner gateways, as the report states.

Current rpptx lib.rs is `527dde8cd5911129ea63ef0e1331c92b7dec52477f1d259fa05232b3c1558150`. The prior partial package proposal and independent review remain at their actual be68c75d and20efa381 hashes. Neither was rewritten or promoted to complete F299 approval. The full current draft remains5dd407f3, with original A/B/C and dependencies intact.

Two additionally inspected current type sources, outside the candidate's20 pins, are `crates/rpptx-oxml/src/slide_parts.rs`,103998bytes, SHAb8f01938f8dbf60631a1dab861895c42e7034bb9cde5bed394bd8f2a72c66775, and `crates/oxml-drawing/src/text/paragraph.rs`,259158bytes, SHA63cfd4b2be41d1f23f036ef10ada3c1504400a89c6792c50b8cc74c876b8e140. Their relevant master/field declarations are cited below. Reading their types supplies no font/parser/runtime observation.

## Findings

Defects:0.

Smells:0.

Nits:0.

## Bounded source assessment

1. **Actual owner and mutation surface.** REPORT.md:7 and :17-23 proposes private Arc package/media owners plus immutable Parsed package and per-part ID owners, retaining public OpcPackage, ContentTypes and Relationships. The direct table at:29-84 and delegated table at:92-107 identifies actual field boundaries and distinct owned-local arguments. Actual lib.rs:1196, :1259-1335, :2965-3068 and `crates/oxml-opc/src/package.rs:69-85` support that distinction. Part bytes already share Arcs. Private outer metadata sharing is not a new Source proof or a claim that all metadata copies disappear.

2. **Owned stages and baseline authority.** REPORT.md:113-129 keeps from_package_reusing/staged_package/saved_package/reopen/reread owned at their existing boundaries. Actual lib.rs:4091-4120, :4230, :4300-4334, :5550-5566 and :8145-8156 show the required owned package construction, baseline and fallback. Calling as_ref().clone() at the existing staged_package clone retains its real metadata clone. It does not attempt to move an Arc into an owned signature or add try_unwrap failure. Actual package.rs:337-385 preserves graph, current metadata/source checks and ZIP fallback. Parsed.package is an immutable actual read baseline, not the live field being detached.

3. **Deferred local transaction publication.** REPORT.md:19, :61, :69, :75 and :127 correctly preserves local owners in append_picture, set_run_click and add_chart. Actual lib.rs:12645-12678, :14019-14028 and :14824-14856 performs fallible media/relationship/picture/chart work before those exact existing assignments. The proposed handle clone/local make_mut keeps that boundary. It does not claim every inner helper is independently atomic or move publication later than current code. Public staged callers retain their existing validation/refusal isolation. Source snapshot in duplicate_slide_in_place at:10912-10925 remains live independently while destination detaches, without borrowing live self.package across mutable self.

4. **Shipping child modules, including importer writes.** REPORT.md:78-84 and :163 properly includes the production paths that a lib.rs-only search misses. `embedded.rs:133-148`, :341-444 and :450-537 use a consolidated candidate, real signature policy, selected source rewrites and final ZIP/reopen publication. Their delegated mutable package ingresses require the actual candidate P detach. `html.rs:2533-2569` mutates builder relationships and target-ID reuse before finish:2624-2636 serializes/reopens. `pdf.rs:5024-5060` allocates the relationship before rect_emu and typed overlay parsing. The proposal expressly preserves that order and splits the existing slide/package field borrows. It does not misclassify this shipping function as part of the tests module starting:5063. `odp.rs:999-1039` parses notes before package writes, then retains the later note.to_xml failure at its current argument position. Its exporter accesses:1297 and:1315 are reads. No preflight is hoisted or public deck published early in this proposal.

5. **Delegated mutation, no-op and first cause.** REPORT.md:18, :21 and :88-107 requires a short mutable acquisition at the actual private field/local transaction, with the existing mutable helper signatures. Actual image insertion at lib.rs:3045-3080 performs byte equality after entering the mutable helper, so a COW detach can happen before a dedup no-op. The proposal discloses that cost rather than promising mutation-only cloning. Existing property source/collision checks at:21344 and embedded-media extension checks at:16992-17038 remain in their actual helper order. Graph-copy helpers retain separate immutable source and mutable destination package/store borrows. The existing full prune/reachability and rescan decision stays selected, including its original deletion behavior. No count index or delta validator is approved by this roster.

6. **Parsed field-ID storage and failure behavior.** REPORT.md:135-139 matches actual lib.rs:1298-1335 and :31887-31911. Only successful current scans become new Arc vectors. Carry requires the exact old stored-name/part-byte-allocation predicate, not outer package identity, equal bytes or mutable user-map equality. No mutable entry API exists for this private map. The consumer still returns Option<&[String]> and unions actual IDs. A construction scan error omits its cache entry, while a later authoritative miss executes the real fallible scanner and propagates its error. No error becomes Some(empty). Call-local mutable HashSets used by header/footer/template operations remain separate authoring state at:31198, :31232 and :31755. Their generated ID and source/error order are not changed by sharing prior successful vectors.

7. **Borrowed master signature and all four calls.** REPORT.md:146-159 supplies the exact private `Result<(&CT_SlideLayout,&CT_SlideMaster)>` signature. Current lib.rs:9498-9521 directly indexes layout, resolves the actual internal relationship, finds the actual master record and maps its retained Result error. The proposed as_ref plus cloned error String preserves each same cause and message. The two output borrows derive from self. Calls at:7179, :9428, :9429 and :9493 only read inherited transforms. `part_inherited_target_transform` clones its selected transform before later owner mutation at:7207. `set_slide_layout` reads old then new chains, mutates a separate staged slide at:9431 and needs neither self loan when committing at:9458. `inherited_transform` clones the returned transform immediately. Real `inherited_xfrm` at `crates/rpptx-layout/src/context.rs:4377-4403` reads actual placeholder chains, while keep_unplaced_placeholder_transforms at lib.rs:21821-21848 mutates only staged children. Its existing allocations/traversal remain real. No borrowed master escapes or fabricates an imported Err as usable geometry.

8. **Master/private value distinction.** The successful master is an ordinary derived-Clone value at `crates/rpptx-oxml/src/slide_parts.rs:307-320`. DrawingML TextRun and CT_TextField have actual stored String IDs and derived Clone at `crates/oxml-drawing/src/text/paragraph.rs:3638-3653` and :3873-3877. The proposal removes only the selected full master clone from the private transform loan. It does not conflate that with Parsed.field_ids scanner authority, change field identity generation or broaden a Word private Field shortcut. Full source/output tests still remain due.

9. **Test and read-only closure.** REPORT.md:163-165 distinguishes importer writes, immutable exporter uses, test-only direct field mutations and later debug code. The two retained inventories are suitable compile-audit aids under the pinned source, not a guarantee that a text match's nearest function is a semantic caller. Existing invalid-map tests must keep their actual malformed public states when mechanical make_mut/owned-clone adaptation is implemented. Nothing here authorizes skipping all-targets compilation, replacing the debug whole-ZIP oracle, or making every reference below write_tests a production gateway.

## Remaining boundaries

The report closes the finite private storage/gateway and master-loan direction only. Its required rules still need implementation and actual independent microscope, identified builds and semantic/refusal/held/reopen/copy sensitivity evidence. No make_mut insertion, shorter metadata clone, absence of hidden COW peaks, error equivalence or end-to-end work reduction has executed here. Existing ownership/read/Field/Source/first-error protocols must be checked on the resulting source, not declared passed from this report.

B's changed graph/incoming/source/signature/error schedule and C's allocator/part-ID/ordinal/address bounds remain unclosed under REPORT.md:169-171 and the canonical draft. Public ShapesMut redundant staging is not repaired merely by this Arc roster, and inactive theme sharing is not a measured gain. No mutation index, PackageLookup, public owner API, resource allowance, changed comparator or persistent surrogate is introduced.

F295's actual provider still gates claim. Original issue389/403 and complete catalogue protocols, ordinary final measurements and Native/schema/package/typing/WASM/hash/installed consumer gates remain pending. F286's exact same-source mandatory/equivalence/held/history/calibration/RSS obligations and the preserved28-ID/302-byte failures remain untouched. All unanswered decisions and the fourteen-draft barrier remain unapproved. This result cannot supply full F299 or a dependent provider completion.

## Execution and handback

No product program, import, parser, compiler, build, test, serialization, decoder/font tool, native action, prototype or measurement was executed. The first stdlib pin-check attempt encountered the SOURCE_PINS outer metadata key before the corrected read-only files-map authentication. That utility error was not product evidence. Source/file reads and hashes then authenticated all20 pins and both complete lexical line inventories. Only this private review file was written, with no candidate or canonical changes. Final metadata custody is recorded below. The review phase ends with this completed report.


## Final metadata-only applicability

The first final pin guard actually returned1 after detecting a F295 draft append during this read-only review. The already written unsealed review draft had SHA932d0fab3cc59df11694e9aa6962fa9a0019b56daf3a71570de39b30214c3bcd. No product child ran, failed or was retried. The candidate SOURCE_PINS and all five candidate member bytes were not changed.

Only `.claude/plans/F-X295-design.md` changed, from the initially authenticated6ef078c3fb085afeb117c58d0f2252629a490cff253927564ba4bc2ea748e287 /13093bytes toea8b66bd48196d2cc8c972f7a2aee06ab304e23c897c855e26213c4a13aa7199 /19673bytes. Its complete original13093-byte prefix still hashes exactly to the old pin. All19 other pins, including every product source and the F299/F286 plans, still match their initial bytes. Root directly confirmed its append-only reviewed F295 adoption and no product/CI/source changes.

Read the6580-byte append in full. It adopts the finite existing-unit LOCAL roster and explicitly leaves new hook/cap tables, actual controller/producer/runtime evidence and provider completion unclosed. It expressly says passing that roster cannot unblock F299 and keeps the fourteen-draft barrier and Q06-Q12 unchanged. That remains consistent with this report's F295 prerequisite, not a completed provider. No fresh product proof or candidate source revision is inferred. Final authentication uses this precise observed append/prefix applicability, not a general allowance for metadata drift.
