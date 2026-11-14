# F-X357, Write full styles parts without redundant generated namespace declarations

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X342
**Test gate**: regression

Read-only candidate revision 1, 2026-11-14. This is a private normal design draft, not a review, approved plan or implementation. No product source, prototype, Cargo command, target, canonical record or status was changed. The F334 phase ended before this phase and its worker and target were not accessed. The independent reviewer must be another agent.

Approval is blocked by B1 to B4 below. This candidate deliberately preserves the complete backlog promise rather than declaring a narrower Word-prefix repair complete. Proposed internal seams are not implemented APIs. No prototype GREEN, current-source RED, native application result or sample-delta approval exists for this feature.

## Problem

The full styles writer already emits `xmlns:w` on its `w:styles` root, but it replays namespace-closed retained fragments below that root. `CT_Styles::to_xml` calls `CT_DocDefaults::to_xml` and `CT_Style::to_xml` at `crates/rdocx-oxml/src/styles.rs:1792-1819`. The defaults unchanged path writes `source_xml` literally at `:843-850`. Style property replay selects closed `modeled_xml` at `:192-242`. `round_trip_styles` at `:2667-2707` explicitly expects an added Word declaration on docDefaults and Heading1 pPr/rPr after imported reserialization.

The original F343 design at custody `s961-f343-design-1/F-X343-design.md:20`, `:29`, `:106` and `:187` attributes 30 redundant declarations to the marked-source full-writer fallback. Those are historical observations, not executions by this designer. F343 repairs marked append admission. A non-append style edit still reaches the same full writer, so append repair does not satisfy F357. This registration is Q-S961-INT-73, `docs/hld/14-development-backlog.md:9849-9861`.

Source inspection also establishes two design constraints. Parse-time closure currently returns ordinary Vec bytes without an origin marker, and the Native publisher restores producer root attributes after low-level generation. Neither output equality nor spelling of a declaration proves it was generated. A smaller generated Vec can also change the existing append length guard. These are unresolved design proof obligations, not new executed product findings.

## Spec reference

- `docs/hld/04-opc-and-packaging.md:145-178`, XML characters, preserved opaque XML, namespace declaration values and Word attribute decoding.
- `docs/hld/04-opc-and-packaging.md:1845-1871`, table-style retained source, typed updates, actual expanded names and schema-order publication.
- `docs/hld/03-architecture.md`, Shared styles and cell edits, exact source cache, actual generated reread and pure-append classification.
- `docs/hld/10-bindings-spec.md:773-804`, staged style updates, unmodelled style-root children, omission behavior and unchanged handles/content.
- `docs/hld/10-bindings-spec.md:1647-1682`, Native StyleBuilder properties, all five conditional property layers, typed values and binding dispositions.
- `docs/hld/14-development-backlog.md:9849-9861`, complete F357 acceptance and F342 dependency.
- Approved `.claude/plans/F-X342-design.md:76-91`, current emitted scope, surgical lexical removal and Source guard. Its actual implementation remains pending.

## Approach

### Contract and scope

At full styles publication, generated namespace closure is omitted exactly when the actual destination already binds the same prefix to the same URI. A different prefix for the same URI is insufficient. A missing or rebound prefix keeps its required closure. This is applied at owned retained replay roots and newly generated property roots, not as a global text replacement or recursive cleanup of opaque producer XML.

Preserve all other producer bytes, attributes, entity spellings, quotes, comments, whitespace, opaque descendants, duplicate-owner policy and schema order. Source-role fragments retain their existing namespace completeness and literal behavior. No cache hit, equal model, output equality or successful reopen grants source authority. Full-writer fallback and append remain distinct, with existing admission and allocation bounds unchanged.

The literal word generated is material. Existing model fields store closed Vec bytes without a separate marker saying which declaration was added by capture. A declaration already present on a producer root can have exactly the same bytes as one produced by `raw_with_external_bindings`. B1 must resolve this before implementation. The plan does not authorize treating every same-binding declaration as generated.

### Concrete candidate boundaries

1. Keep existing public signatures. `CT_Styles::to_xml(&self) -> rdocx_oxml::Result<Vec<u8>>` is the complete part publication boundary. Existing `CT_Style::to_xml<W: Write>(&self, &mut Writer<W>) -> Result<()>` and `CT_DocDefaults::to_xml<W: Write>(&self, &mut Writer<W>) -> Result<()>` are also used as fragment/source writers and must not silently acquire a different default contract.
2. Establish the actual emitted styles root first, replacing unrelated ambient state, using the existing root scope at styles.rs:1801-1808. Establish a style, defaults wrapper, property or conditional-region frame only after its exact emitted start exists. Drop/unwind restores the caller. Never pass declarations a Native later root replay might add as though already emitted.
3. Separate private full-publication replay from existing conservative fragment/source replay. A proposed internal role dispatch may use existing `XmlWriteRole`, but no new generic parameter, trait, public method or public model field is approved. If the no-public-API seam cannot be demonstrated, stop at B1 rather than invent a callable API.
4. At each selected replay, use the F342 lexical deletion discipline for an eligible generated declaration only. Validate its actual attribute/value bounds, remove only that declaration and its one separating whitespace byte, and copy every other byte exactly. Do not reconstruct unrelated attributes. Preserve required aliases, default-namespace semantics, local shadows and namespace-valued mc/xsi tokens.
5. Cover changed as well as unchanged owners. `merge_defaults_source`, `merge_defaults_property_root`, `write_style_border_source`, scalar rewriting, retained base table properties and unchanged conditional regions can bypass ordinary typed property writers. Each must either reach the rule at its actual publication boundary or have a checked exclusion. Reuse existing parsing/lexical owners rather than add another XML framework.
6. Native `flush_to_package_in` keeps its actual `styles_differ_from_part`, full serialization, root-attribute retention, parse, serializability proof, append classifier, optional append reread and final cache installation. No forced append, skipped reader or fabricated emitted model. B2 must identify the concrete way final root scope reaches the one shared namespace policy. The OXML layer cannot depend on the facade.
7. B3 must prove the unchanged append guard still meets all admitted append acceptance after serialization becomes smaller. Do not pad output, widen `serialized.len()` to capacity, weaken source equality, increase a budget or label a newly declined valid append unchanged. A genuine out-of-domain source must still take the full writer.

A possible private implementation will plan lexical copy/omission ranges for concrete owned roots and stream retained/generated pieces through the existing transport owner. This is a proposed mechanism, not proof that a provenance or final-root input exists. B1/B2 must pin its real data owner, lifetime, callable seam and each constructor before approval. No origin table keyed only by bytes, global history, embedded XML markers, sentinel ranks in public raw vectors or private fields added to public literal-constructible structs are permitted workarounds.

### Read-only input identities

Canonical metadata HEAD observed at start: `8822d7dd4f193c4ecb1f5642f340bf4b79b9bc89`. Only file content identities qualify the source inspection:

| Input | SHA-256 |
|---|---|
| styles.rs | ce49b5053b2751b509ea8bc938bbb5f097119d9c2d4ad91a94d7c0f8d4ec3f9f |
| text.rs | 893dc32e01eeef901e235f57334c9f2031ef5c3b373366359e06e37d17a1cfbf |
| paragraph_properties.rs | 9691f6d3e25726144920048a2c5c3d08a5a251b30f0a2bc81518cad12a0870e7 |
| Native document.rs | 075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5 |
| Approved F342 plan | 9045d213d6313bfe6611dc938d41eb8d05a9d8e4d34ca827b247fe80cfd3c978 |
| Approved F343 plan | 05a3a010af5f476bca8b1085dddf0a610229af44e05f2e69e306617fe048f6e4 |

The canonical source does not include F342 implementation. Its custody clean prototype is text `2ca14aeb` and pPr `64f21c68`, independently reviewed in `.claude/reviews/F-X342-design-contract-pass-2.md`. That review's old broad and 120-leg results are F342 evidence only. They are not F357 RED/GREEN or provider completion.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Full low-level part | `CT_Styles::from_xml(&[u8])`, typed model changes, `to_xml()` | Root w/r declaration and owned defaults/style replay | Parse, serialize, parse again, second serialization |
| Defaults, unchanged and changed | `CT_DocDefaults::to_xml`, source_xml fast path, `merge_defaults_source` | Existing last physical wrapper/property ownership, retained wrapper attributes | Unchanged Source fragment, changed full publication, reopened facts |
| Style paragraph/run properties | `CT_Style::to_xml`, `style_property_bytes` ranks 20/21, merge helpers | Last direct qualified owner, earlier duplicate retention and deletion behavior | Unchanged owner, typed edit/clear, publication and reopen |
| Base table and conditional styles | table_properties_xml, trPr/tcPr writers, `serialize_conditional_table_style` | Qualified property types and all five layers. Unrecognized region returns exact raw_xml | Unchanged, changed, removed region, foreign lookalikes |
| Native full writer | `Document::set_style`, `set_default_style`, remove/link operations followed by `to_bytes()` | `styles_differ_from_part` and `flush_to_package_in` at document.rs:32052/32219-32329 | Held typed facts, actual generated read, save, reopened save and repeat |
| Native append | `add_style`, `add_common_styles`, generated TOC/caption styles | Existing `appended_styles_source_ranges` at3020/3175-3221, unchanged bound | Appended source bytes and suffix, actual reread, valid fallback |
| Fragment comparison | `fragment_style_numbering_projection`, field.rs:7238-7248, calls `CT_Style::to_xml` before wrapping | Conservative comparison/source semantics and numbering normalization | Same source before/after, no publication-frame inference |
| Python | document.rs:15813/15976, public add_style/set_style, later save | Native stage/graph checks, no new binding or stub API | Existing binding mutation and saved styles, final installed suite |
| Template/scoped publication | Native `flush_to_package_in(Some(template), ...)` | Same styles path, same active work and actual model/cache reads | Scoped publication, actual source/map admission and reopen |
| WASM/CLI | Existing package/save/render consumers | No new style mutation entry point, shared serializer | Final package/CLI/WASM union, no new wrapper claim |

Existing scalar and raw routes at styles.rs:2043,2542,2567,2605 and root `extra_xml` are inventory members, not assumed unaffected. Preserve foreign/unrecognized root children verbatim. If a route does not generate closure, it must remain byte-exact rather than be cleaned opportunistically.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Canonical part root | w:styles binds w=Word and r=relationships. Child scope comes from exact emitted ancestors | styles.rs:1792-1824, text.rs:411-459 | A1/A2, B1/B2 pending |
| Producer versus generated | Identical-looking namespace attributes are not origin evidence. Preserve producer bytes unless an explicit namespace-normalization exception is approved | capture at styles.rs:310-314,425-440,1725-1728 and text.rs:30664-30702 | A3, B1 blocking |
| Source fragments | No unbound intermediate Source and no publication normalization of untouched defaults or comparison fragments | styles.rs:843-850 and test:3150-3167, field.rs:7238 | A4, explicit direct guard |
| Schema order | docDefaults precedes retained root particles and direct styles as currently emitted. CT_Style rank order and conditional five-layer order remain | styles.rs:564-686,1810-1819,2330-2356 | A5, not full schema qualification |
| Foreign/alias scope | Same prefix and URI required. Preserve differing binding, default namespace for qualified attributes and token-only requirements | text.rs:30702 onward, style binding refusal:2090-2171 | A2/A3 |
| Native staging/cache | Actual generated bytes parse before classification. Actual appended bytes reread when used. Parsed/emitted-model roles remain distinct | document.rs:32236-32329 | A6/A8 |
| Full versus append | Existing-style mutation has new_count <= old_count, so append declines independently of byte order mark | document.rs:3175-3185 | A6, representative execution pending |
| Allocation bound | source length plus generated suffix must fit actual serialized length | document.rs:3212-3221 | A7, B3 blocking |
| Public style units | `space_before(Length)` stores `value.as_twips()`, no conversion change | style.rs:439-445 | A6 fixture uses 0 then 241 twips |

For admitted sources, preserve required foreign and rebound bindings. Existing fixed w/r style-prefix admission refusals at styles.rs:2090-2171 remain unchanged and atomic. This draft does not promise a newly supported shadowed fixed-prefix style root.

No new public method, numeric default, None behavior, style graph policy, handle invalidation or resource allowance is selected by this draft.

## Dependency readiness

F342 has an approved revision 3 contract and clean independent contract pass 2, but is pending in BACKLOG and not an integrated implementation provider. Claim requires its genuine completed LOCAL source to be an ancestor and all changed source to be re-pinned. No current canonical Native test result is inferred from its old prototype.

F343 is not a formal dependency. It owns physical marked offsets and append eligibility, and its approved representative cases must compose without losing their bound or source bytes. F334/F340/F343 can change the eventual Base and styles call paths. Re-pin and refresh only affected evidence when their actual source lands. F355 owns modeled body-owner late replay and is not made a cyclic prerequisite here. If B2 proves a shared provider is actually needed, revise the dependency graph explicitly before approval.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Unmarked imported styles with docDefaults and Heading1 pPr/rPr, no producer local redundant declaration | Full low-level and Native full publication add no declaration already supplied at that position. Exact delta is only proven generated closure omissions | OXML/full Native | `full_styles_publication_uses_the_destination_namespace_scope` in existing styles.rs tests and existing regression entrypoint | Provider-composed actual RED/GREEN pending |
| A2 | Alias/default styles roots, style-local aliases, inner rebinding, same URI under another prefix, required x/mc/xsi uses | Every name and namespace token resolves to its original intended URI. Required declarations stay. Foreign lookalikes stay opaque | Both layers | Scope controls and exact URI inventory | B2 and actual source proof pending |
| A3 | Producer explicit declarations, single/double quotes, entity spellings, attrs before/after target, unknown children/comments, duplicates | Only eligible generated closure ranges change. All other slices are exact. Ambiguous origin cannot be guessed | Every raw replay | Provenance and lexical controls | B1 blocks approval |
| A4 | Standalone defaults/source fragments, style-numbering comparison under absent and unrelated ambient frames, Source admission and error | Source closures and exact untouched bytes remain. Publication cannot leak to a later writer, including unwind | OXML Source and Native comparison | Direct Source/publication guard and source constructor controls | Representative proof pending |
| A5 | Paragraph, character, table and numbering style. Base pPr/rPr/tblPr/trPr/tcPr and recognized/unrecognized conditional regions, edited and retained | Typed values and schema positions unchanged. Each emitting owner reaches rule or a justified exact preservation exclusion | OXML styles | Owner matrix in existing unit module | All actual routes pending |
| A6 | Unmarked package with Heading1 space_before=0. `set_style(StyleBuilder::paragraph("Heading1", "heading 1").space_before(Length::twips(241)))`, then `to_bytes()` | Existing count unchanged, append declined, full writer actually runs, getter reports 241 twips, model/cache actual read valid, save/reopen/repeat stable | Public Native and binding equivalent | Existing regression plus document.rs private counter assertion | Native actual RED/GREEN pending |
| A7 | Pure add under unchanged cache, missing cache, same allocation hit, replaced source, marked/unmarked, fits/exceeds generated length | Preserve legitimate append source bytes and exact new suffix. Keep true full fallback and unchanged size bound. No forced append/padding | Native classifier/flush | Existing append tests plus focused composition cases | B3 blocks approval |
| A8 | No-op save, repeated full edit/save, reopened save, edits after an emitted-model cache, parse/refusal/sticky work | Actual current model/bytes agree, unchanged source stays exact, no quota renewal or skipped parse/source map, failed staging installs nothing | Native ordinary/scoped | Cache and source/refusal controls | B2 representative proof pending |
| A9 | round_trip_styles plus every matching current expectation | Change only demonstrated closure expectations with paired old/fixed data. Keep typed facts and legitimate source/append assertions | Existing tests | Inventory and exact re-pin report | No current re-pin selected by execution |
| A10 | All 49 sample entries on actual F342 provider Base and final candidate | Every intentional leaf delta explained and independently reviewed before final checker acceptance. PNG/PDF changes are not assumed acceptable | Hash harness | Exact byte/declaration comparison | B4 blocks delta declaration, baseline unchanged |

A6 fixture is constructed through existing `OpcPackage` editing in test setup and `Document::from_bytes`, not a new public part setter. Explicit input 0 makes 241 a real fact-changing mutation. Use the existing private styles-work/append observations in document.rs tests to prove the actual full branch. A successful public save alone does not prove append declined.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Fresh model versus parsed model, unchanged versus changed defaults | Same typed facts, no generated redundant closure at publication | Only new styles fixed, defaults raw shortcut missed |
| C2 | Property roots and nested owned children, zero/one/duplicate carriers | Preserve owner selection and earlier duplicates, all publishing routes covered | Only pPr root or selected occurrence fixed |
| C3 | All five table layers, known/unknown region, opaque sibling sharing local names | Same order and preserved foreign payload | QName/local-name-only cleanup |
| C4 | Exact prefix+URI, alternate prefix, default namespace and local foreign rebinding | Omit only proved redundant generated binding | URI-only dedup or whole-map stripping |
| C5 | Literal producer declaration versus injected closure, varied quotes/spacing/entities | Distinguish provenance or reject the proposed origin claim | Syntax/byte equality used as an origin oracle |
| C6 | Source with no frame, Source under unrelated Publication, actual full part, unwind/next part | Literal Source and restored caller context | Ambient-frame presence treated as publication role |
| C7 | Existing-style edit versus pure append, true length rejection, BOM controls | Full genuinely runs where promised, append stays valid where admitted | Forced append or widening length/capacity rule |
| C8 | Cache hit/miss, direct fact-changing mutation, save/reopen/repeat | Same successor values and correct actual-read cache | Emitted model passed as parsed proof |
| C9 | Ordinary and template/scoped, valid opaque data and sticky/refused source | Same XML rule with real work/constructor boundaries | Unbound temporary Source or fresh allowance |

Omission of isolated pixel comparisons is intentional because this story changes namespace transport only. Actual render/source facts and final deterministic sample/native checks remain required. A no-diff render cannot replace XML preservation or actual Source proof.

## Rejected alternatives

- Global stripping of xmlns or recursive normalization of every same-binding declaration. It changes producer bytes and opaque descendants.
- Treating an appended double-quoted namespace attribute as proof of generated origin. A producer can write the identical attribute.
- Reconstructing start tags while deleting a closure. F342 already demonstrated corruption of legal producer lexical attributes.
- Changing raw model vectors to carry sentinels, XML comments or hidden serialized provenance. Their current public shapes are not an implementation-private channel.
- Adding private fields to public literal-constructible model structs, or assuming a hidden public field is free compatibility. This requires an explicit API decision.
- Pretending Native root metadata replay was already emitted in the OXML serializer. Source and final destination scope are different facts.
- Forcing append, using capacity instead of the checked generated length, padding output or increasing source credit. These evade the existing proof.
- Claiming F343's marked append fix repairs full-writer output. A6 deliberately uses an unmarked non-append mutation.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| before approval | regression | Representative B1/B2/B3 proof on authenticated actual or approved composed F342 provider, fresh own exports/targets when authorized | Real provenance/role seam, public OXML+Native old/fixed, full branch and append domain |
| local scoped | regression | New asserting tests inside styles.rs and existing rdocx regression_test.rs, with Source/cache checks in existing document.rs test module | A1 to A9, true semantic claim-Base RED and fixed GREEN |
| local scoped | regression | Full-writer, Source and lexical negative controls, exact restore between mutants | C1 to C9 and mutation requirements below |
| local scoped | risk rider | Changed-crate strict all-target/all-feature clippy, fmt, prose, adapters and diff check | Source/config-bound evidence, no whole suite |
| final sprint | regression/risk rider | Whole affected oxml/rdocx test union, installed Python, CLI, WASM, applicable schema/native and full verification once | Final integrated acceptance, no per-worker whole-suite duplication |
| final sprint | golden/risk rider | 49-entry deterministic hash harness, exact declared/reviewed deltas | A10, no baseline re-record |

Meaningful proposed mutants, all currently UNEXECUTED: K1 bypass defaults replay normalization. K2 bypass style pPr/rPr. K3 bypass unchanged table/conditional raw return. K4 bypass changed merge/border route. K5 select local name without expanded owner/parent. K6 use URI equality without prefix. K7 ignore local rebinding or required namespace token. K8 normalize Source fragments or leak parent scope. K9 classify any matching producer declaration as generated. K10 force append or loosen length. K11 skip actual generated/appended parse or forge model-cache proof. K12 grant fresh work/admission on reconciliation. Actual campaigns must record distinct public failures where available, narrower direct guard controls honestly, equivalent survivors and exact source restoration. No invented kill count or extraction-only helper substitutes for required public/source assertions.

Test gate is regression. No new external oracle or benchmark ratio is invented. An unexplained namespace/value change is a product failure even when reopen succeeds.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, Word style source-preservation/typed update paragraphs: describe full-publication scope, exact producer preservation, Source-role exclusion and all table/default routes, with no general XML normalizer claim.
- `docs/hld/03-architecture.md`, Shared styles and cell edits: reconcile the generated writer/actual root/append/cache boundary and unchanged bounds only after B1 to B3 close. Do not describe an unimplemented seam as current reality.
- `docs/hld/10-bindings-spec.md`, Native/Python style editing and five-layer table style paragraphs: intentional saved-byte difference with unchanged public values, signatures, errors and handle behavior.

## Risk routing

Parser/serializer and placement: read HLD04 and HLD06 schema-order rules, preserve exact opaque slices, namespace identities and owned paths. Shared semantic consumers: compare low-level part, Source fragments, Native full/append and scoped cache publication. Cached facts/Source: prove actual reads, immutable/mutable selection, held/fresh/reopened facts and no authority renewal. Published output: review exact expected deltas and final three-host SemVer union. A new public seam is not assumed and would trigger explicit contract/API/packaging review before approval. There is no intended font/unit/layout policy change, no new trait/generic/module/file/flag or cross-family dependency.

## Hash harness

UNRESOLVED, B4. Do not claim unchanged. F342 already declares two XML leaf changes on its provider candidate, with its own baseline mismatch and unchanged49-entry baseline. F357 must compare against that actual provider output, attribute only its additional style-publication changes, inspect every emitted sample part and record exact removals and any effect of append classification. No sample generation or checker was run in this read-only phase. Literal checker exit1 remains a mismatch even if later judged explained. No new expected digest, named changed leaf or passing hash gate is fabricated.

## Implementation checklist

- [ ] Resolve B1 producer/generated distinction with a concrete compatible representation and real Source/publication callers.
- [ ] Resolve B2 actual final-root scope and ordinary/scoped source accounting, without pretending a seam is public or implemented.
- [ ] Resolve B3 unchanged append-bound composition, including marked/unmarked eligible and rejected controls.
- [ ] Resolve B4 exact sample deltas and independent expected-delta review.
- [ ] Independently contract-review and approve the closed plan, then wait for F342 actual dependency completion.
- [ ] Claim/re-pin actual Base, add asserting tests in existing modules and observe genuine RED.
- [ ] Implement only approved publishers, prove GREEN, exact selective re-pins, Source/cache/append controls and meaningful mutations.
- [ ] Implement approved HLD impact before freeze, run affected scoped gates and repeat independent microscope until 0D/0S/0N.
- [ ] Prepare/integrate through workflow, keeping final riders pending until their actual integrated execution.

## Contract closure

All promised existing external operations are callable and mapped above. No new public API is treated as implemented. Namespace, preservation, full-writer versus append, low-level/native, Source and cache acceptance are explicit. This does NOT pass contract closure: B1 origin preservation, B2 final-root/shared Source seam, B3 append compatibility and B4 output delta are open. Filling the template and having an approved provider design cannot close them. No implementation or approval is requested on this draft identity.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F357-1 | F357 A1/A3/A4, public model compatibility | Recommend keep the backlog's strict generated-only restriction and exact producer bytes. Prove a compatible origin/role seam before approval. If implementation instead needs the F342-like exception that may normalize a producer's redundant namespace attribute too, present that exact byte-contract change to INT and align HLD14 before any source work. Never silently call it generated | OPEN, B1. No origin proof executed |
| Q-F357-2 | F357 A2/A6/A8, F355/F343 consumers | Recommend actual emitted final-root scope through one concrete lower-layer policy. Preserve late Native root attributes, Source completeness and operation work. If existing private seams cannot carry this, identify the smallest exact public seam and compatibility cost, then revise rather than infer it exists | OPEN, B2. No new API selected |
| Q-F357-3 | F357 A7, F343 marked append acceptance | Recommend preserve existing length proof and admitted append behavior. Prove the candidate before approval, including a smaller full writer. Do not mask a newly failed append as an old fallback | OPEN, B3. Source arithmetic risk only, no executed finding |
| Q-F357-4 | F357 A9/A10, F342 expected deltas and F321 | Recommend exact old/fixed sample and expectation inventories on actual provider source. Adopt only individually explained namespace-only changes, keep 49 baseline bytes and distinguish literal mismatch from accepted explanation | OPEN, B4. No current sample/repin observation |

## INT draft adoption and ended research boundary

The INT records this full draft under the existing generated-only HLD14 contract, with B1-B4 still hard blockers. Strict producer preservation remains the current contract. Native075a539d is the historical r1 inspection pin, later F334source3d7a555d and F361integration99d4e8f9 are separately recorded and must be re-pinned at any actual prototype or claim. No old whole Native file may replace current source.

The separately ended r2 read-only research checkpoint89641a62 does not supply a complete revised plan or approval. It investigates an explicit F342-like exception limited to actual qualified modeled replay roots, preserving every other producer byte and conservative Source/fragment behavior. That alternative is not adopted here. It requires exact HLD14 scope wording and impact-list revision before approval or product work. A proposed new doc-hidden full_publication_plan and public stage error would be real API additions, not existing facilities, and remain unselected. Actual two-consumer, root/error/accounting and Source proof is still required. No public model field, sentinel or generic XML cleaner is approved.

The r2 append sequence is unexecuted: classify actual conservative bytes before deletion, normalize only the new suffix for an eligible append, preserve the existing bound and qualify actual rereads without a separately normalized old prefix. It does not prove B3 or authorize padding, capacity widening, skipped parsing or free materialization. B4 exact sample effects remain unperformed with all49baseline entries immutable. Future normal design work must close a concrete compatible mechanism and obtain independent review before this draft can be approved. No source lease, product test or final gate is supplied by adoption.
