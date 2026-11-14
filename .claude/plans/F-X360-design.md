# F-X360, Preserve unquoted UNC hyperlink locations in copied references

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Normal design drafted by Codex agent `/root/contract_337`, adopted as canonical draft by the INT after the full candidate and relevant handovers were read. The private phase wrote no product, Cargo, canonical status or commit. The INT supplies explicit machine-template tables below. Neither author may independently review this contract. No F-X360 prototype or fixed GREEN is claimed, and the draft remains unapproved.

## Problem

Current canonical field.rs b8a94c86 reference_instruction_target:15214-15227 calls every unquoted backslash-prefixed word a switch. An unquoted UNC filename becomes an unknown switch, not a positional target, and the external-target guard:15232-15238 never sees it. The l operand is then remapped to a copied local bookmark. Actual current Native32calls produce16wrong UNC external target remaps and16correct quotedUNC/URL/local/REF controls, preserved in the independent investigation. The already-recorded F331 LOCAL completion stays historical. This bounded successor repairs the newly observed lexical shape of its A17/A18 invariant.

A global anyword-starts-UNC exemption is wrong: current canonical helper correctly permits local remapping when UNC text is the unquoted o or t operand. Primary known option arity must decide role BEFORE standalone filename classification. Current generic lower parser lacks explicit HYPERLINK o/l/t/m/n arity, so simply trusting its positional/switch arrays is insufficient for this caller's external-target guard. Do not broaden this into a general field parser/API rewrite.

## Spec reference

- docs/hld/14-development-backlog.md F-X360/Q-S961-INT-82, source-preserving UNC external locations, operand roles, simple/complex/body/related consumers, actualRED/GREEN and no new API/file/module.
- docs/hld/10-bindings-spec.md:2912-2948, Native template three routes, first-copy local references, external HYPERLINK target and staged atomicity.
- docs/hld/10-bindings-spec.md:2857-2875, rich per-record/sections and relationship/callback/fragment validation before publication.
- docs/hld/04-opc-and-packaging.md:2230-2254, copied identity references, whole-word switches, target-document HYPERLINK location preservation and Source-backed staged publication.
- Current .claude/plans/F-X331-design.md A17/A18:216-217, exact external-target preservation, slot-only edits, quoting/whitespace and tooltip controls. Its original126/28assertions and44F329repins remain binding.
- Microsoft primary [Field codes: Hyperlink field](https://support.microsoft.com/en-us/word/field-codes-hyperlink-field), retrieved2026-11-14. Destination filename may name a network path. Spaces require quotation and the documentation explains doubled path backslashes. l supplies location, o supplies ScreenTip and t supplies frame target. m and n have flag effects. The t example has one quoted operand. This identifies option roles, not a new claim of actual Word execution or every malformed-input interpretation.
- Microsoft primary [Format field results](https://support.microsoft.com/en-us/word/format-field-results), retrieved2026-11-14. General star formatting takes a format instruction such as MERGEFORMAT. That word belongs to the format switch, not a HYPERLINK filename. Existing lower parser also has argument-taking hash/at general-format policy, which this caller preserves without claiming meaningful numeric/date rendering for HYPERLINK.

## Dependency readiness

F331 is actually LOCALdone and current canonical field source is b8a94c86418d8cd9957535fe696c512d5f8ad863bcd77fe8f15f6da9cba9319b. Claim/start still follows INT lifecycle and source lease. F353 formally depends on F331, F360 and F362 and must re-pin the repaired slot policy before its approval/claim. F360 must NOT depend on F353 and create a cycle. The F353 designer may continue a clearly labelled prototype, but its private guard is not a shipping repair for today's Native consumers.

No new public/shared provider API is needed here. F360 corrects existing Native grammar in field.rs and its tests. F353's already planned copied-field provider independently adopts the exact reviewed finite policy after F360 actualdone, with its entity/event Source/Field obligations intact. F333 later consumes actual providers under its own end-to-end contract. Do not increase credit budgets or redefine origin/copy allowances to hide disagreement.

## Existing factual evidence

Original investigation /private/tmp/s961-f331-unc-investigation-codex/INVESTIGATION.md SHAd46f914aa6b746e081b476de421681cfffd4cbc720904bc9c661958a507c12eb preserves exact helper14cases/5wrong separately from actualNative32calls/16wrong. Native library82c4a19d from actualF356claimde1 contains currentF331b8/templatef8/document075 and F337b639, not F343Native prototype. All388source/artifact inputs hash-match pre/post. Both compiled observations exited0, which denotes successful observation, not productGREEN. All four public routes show second-copy lLoop becoming lMailMerge1 for each of4UNC filename placements. QuotedUNC/URL preserveLoop, local-only and REF follow actual copy names.

This phase extends ONLY unmodified canonical function observations. role-probe.rs copies the exact same current canonical private functions and links actual matching lower library from F356's readonly target. Compiler1.97.1 exit0, actualchild0,17role cases. All397source/dependency inputs identical pre/post, separate ROLE-PREFLIGHT/POSTGUARD. Root was notified before dependency use and explicitly released afterward. No modified candidate function or product build ran.

Actual role observations: UNC used as unquoted o/t operand still selects separate Loop, positive controls that reject a global UNC exemption. Plain unquoted o/t operand wrongly becomes a positional filename under the current generic fallback, while m/n followed by quotedfilename wrongly consumes that filename as an option argument. StarMERGEFORMAT by itself correctly leaves localLoop eligible, but starformat plus actualUNC filename still misclassifies the filename. Unknown quoted UNC operand retains existing opaque-operand role, unknown bare value is conservatively positional. Missing known operand and UNC used directly as local-location text are additional candidate-boundary controls. The17case comparison has8differences against stated candidate expectations, but those two boundary decisions are not relabelled as independently confirmed Native failures. Actual public failure credit remains the preserved32/16 evidence, not17newNative cases.

## Approach and exact finite algorithm

Shipping source only existing crates/rdocx/src/field.rs. Preserve instruction_words byte spans, quote state and existing escape decoding. Preserve the non-HYPERLINK branch and its existing generic parsed switch arity for REF/PAGEREF/NOTEREF/GOTOBUTTON/TOC/INDEX/XE. The fix is a HYPERLINK-specific role pass before selecting its local l slot. Candidate private semantic extraction, only if function complexity warrants it: fn hyperlink_reference_slot(words: &[ReferenceWord]) -> Option<usize>. It returns the selected word index for the existing common physical-span/value return. No trait/carrier/new module or forwarding wrapper.

1. Lex the complete original instruction using unchanged instruction_words. Invalid quoting returns None as today. Determine actual field kind using current name normalization. This remains a reference selector, not a public instruction validator or serializer. No lower FieldInstruction public behavior change is proposed.
2. Walk words after the keyword with checked indices and one pending required operand role. Whole-word case-insensitive known HYPERLINK switches l/o/t consume exactly one following lexical word. A quoted operand, ordinary unquoted operand or unquoted UNC operand belongs to that option. Do not inspect an operand for filename status again. Preserve physical span of the first l operand as selected, consuming later repeated options without changing the existing first-selection convention. Duplicate field admission/evaluation remains unchanged.
3. A bare next word that starts a single-backslash switch is not swallowed as the previous required operand. Missing/trailing required operand or such an immediately following switch returns None conservatively, preserving raw instruction without remapping or a new public error. A word beginning TWO backslashes is an operand candidate, not a switch, when one is pending. This is what preserves UNC-as-o/t/l-operand role. Quoted switch-like text is always operand text.
4. m/n consume zero operands, even if followed by a quoted filename. General star/hash/at format switches retain their known single-operand role, including unquoted MERGEFORMAT. Such operands do not create a filename. Do not add hypothetical HYPERLINK switches or use prefix matching for names such as longoption.
5. Unknown switches keep the existing conservative source grammar boundary: a following quoted word is their opaque operand, corresponding to today's parsed unknown-switch argument, never reclassified as filename. Without that proved quoted role, do not invent an unquoted option operand. An ordinary following bare word remains a positional filename as before. A standalone UNC word in that same unconsumed position is a filename too. No extra public error is introduced for unknown switches. Preserve actual unknown quoted-operand/local-only controls. An unproved/ambiguous nested or malformed lexical program yields no rewrite, not guessed target arity.
6. Any unconsumed positional word, quoted or unquoted, is filename presence. This includes exact UNC, ordinary paths and URL regardless of position around recognized options. Preserve today's presence-based empty quoted positional boundary. Do not infer filename absence because its bytes start with backslash or equal a local bookmark name. If any filename is present, return None for local reference collection/remapping. Otherwise return the selected first l word index, if present.
7. Existing reference_field_name and remap_reference_instruction share that result. Remapping still rewrites only the selected physical slot when that local name is in the map, preserving keyword, source whitespace, quotes, escaped values, tooltip/frame/format operands, filename and all unrelated bytes. Never canonicalize an entire instruction to repair a substring. Current raw Text/CData/GeneralRef Source ownership remains unchanged, no changed allowed input units or post-hoc credits.

Known-role rules override the generic parser's incomplete HYPERLINK classification only for this reference caller. Unknown quoted-role fallback preserves its existing typed evidence. If a representative prototype cannot reconcile these explicit roles and original126/28cases, revise the candidate before approval instead of claiming a global UNC guard sufficient. Source inspection alone is not a fixed behavior proof.

## Consumer map

| Path | Actual selector consumer | Required comparison |
|---|---|---|
| Body copy identity inventory | collect_reference_field_name -> reference_field_name at15126 | externalUNC not collected as local, actualoptionroles and source coordinates |
| Body/copy edit plan | remap_reference_instruction at15884 | only genuine local operand follows copy, externalfilename/location bytes unchanged |
| Versioned/legacy/formatter template | shared identity collector/patcher, first-copy and related closure | current3routes,0/1/3copies, before/inside/after selected range |
| Rich per-record and sections | same body/companion identity utilities | actualrecords and later copied body/header/footer parts, no active template syntax required |
| Simple and complex fields | same lexical instruction policy reached from attributes or event text | entity/split/Text/CData/GeneralRef boundaries and preserved raw output/capture authority |
| F353/F333 | future shared policy adoption after actualF360 | exact source/role recipes, no provider cycle or credit inflation |

Existing Native API signatures, defaults, return types and mutable-handle lifetimes remain. Python template dispatch gets corrected Native behavior without new methods, rich merge has its current Native surface only. CLI/WASM gain no entrypoint. Fields are copied, not evaluated through an external network path. Final SemVer union/F321 records the bounded behavioral correction, no release version chosen here. Existing F331 accepted empty/duplicate/outside-reference limits remain unchanged, no historical rewrite of its completed record.

## Behavior contracts and evidence

| Contract | Exact boundary | Evidence status |
|---|---|---|
| Known operand roles | l/o/t and general formatting consume one lexical word, m/n consume none | Pinned primary syntax plus17 unchanged-helper observations, fixed proof pending |
| Filename presence | Unconsumed positional UNC/quoted/plain filename anywhere prevents local rewrite | Actual current Native32calls/16wrong, modified prototype pending |
| Local selection | UNC used as option operand is not a filename, first local slot only | Positive actual helper controls, full current public matrix pending |
| Unknown/missing roles | Preserve explicit opaque-quoted policy and conservative no-rewrite boundary | Candidate boundary expectations distinguished from Native findings |
| Source bytes | Shared collection/remapping result, only selected physical span changes | Actual331 source invariant retained, current event/slot/mutant checks pending |

## Test matrix

| Combination | Decisive rows | Wrong implementation rejected |
|---|---|---|
| Filename before/after known options and formats | A1/A3 | UNC-as-switch, filename consumed by flag |
| UNC tooltip/frame/location plus separate local target | A2 | Global any-UNC exemption |
| Unknown/missing/repeated/empty/escaped/Unicode roles | A3/A4 | Guessed arity, malformed target or whole-instruction rewrite |
| Simple/split/entity complex, main/related, all actual copy routes | A5-A8 | Collector-only repair, physical-slot or Source disagreement |

## Acceptance criteria

A1 retain original14helper/32Native witnesses. Exact reported UNC spelling and conventional two-leading/single-separator forms, filename before/after l/o/t/m/n/format switches, external local-location bytes unchanged in every copy. Compiled currentBase actually fails semantic assertions and fixed passes same assertions, no observation exit0 calledGREEN.
A2 mandatory operand controls: unquotedUNC used as o tooltip or t frame is consumed there, separate localLoop follows copied bookmark. UNC used as l location stays that selected operand, not positional filename. Actual filename elsewhere still suppresses local rewrite. Quoted switch-like tooltip/target/location and escaped quote/backslash source spans preserve exact other bytes. No global anyUNC exemption.
A3 m/n flags consume no argument, following quoted/unquoted/UNC filename is external. Flags with only local l remain local. Plain unquoted o/t operands are consumed, starMERGEFORMAT and existing hash/at format operands are not spurious filenames. Keyword/switch case and Unicode whitespace retain current lexical behavior. Required missing operands retain conservative no-remap boundary, no new public parse exception.
A4 unknown quoted opaque operands stay operands with exact bytes. unknown bare values retain conservative positional behavior. Unknown option followed by unquotedUNC remains no local rewrite when target role is unproved, rather than invented arity. Empty quoted filename, multiple positional words, repeated l first-selection, malformed quoted/unquoted mix and nested instruction unsupported controls preserve documented boundary and existing source refusal. No valid known option is silently downgraded to unknown.
A5 versioned/legacy/formatter, rich per-record and rich sections, actualsimple + split/entity complex inputs in body/header/footer, activecopy and no-copy/outside control. Source owner relationship names and old shared-vs-copied header policy unchanged. Assert field instruction raw strings, real bookmark identities, local slot target and unaffected cache text/properties independently after save/reopen. No Word navigation claim from reopen.
A6 F331 original126 and28slot assertions, current F32970rows/exact44repins and relevant reference-switch units unchanged except explicitly new labelled F360 cases. Every other reference kind and non-template name-retention rule retains actual behavior. No whole aggregate baseline replacement.
A7 both collector and remapper follow same repaired selection, no Source/Field budget widening, capture/replay/physical-event unit mismatch hidden, unchecked unknown origin or stale helper adoption. F353 must authenticate exact reviewed successor policy after actualF360, preserving its separate D2 entity/event credit tests.
A8 actual no-op/refusal/emptycopy/template callback-error preserves existing atomic candidate and held-handle behavior, no external file/source access. Expected49hash unchanged, no rerecord. Scoped tests and final integration riders remain distinct.

## Test plan

No modified helper/product prototype authorized in this phase because two product writers hold leases. Representative fixed prototype, meaningful mutants, scoped gates and independent contract review remain pending lease. Claim requires actualdoneF331 and normal approval/claim lifecycle, then source-authenticated own Base/fix trees with separate exclusive targets and explicit manifests/cwd. Existing standalone observations are factual design evidence, not fixed source credit.

Tests belong in existing field.rs unit module and existing integration_test.rs/regression_test.rs. Extend exact reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed with operand-aware table and add public asserting copies using the existing F331 fixture infrastructure. Base semanticRED must include real16wrong observations, while originalquoted/URL/local/REF and UNC-as-option-operand controls remain positive. Fixed actualGREEN includes required current consumer matrix and exact old expectations. Use no new shipping file/module or tests binary.

Meaningful mutants: treatUNCasunknownswitch again. globalanyUNCexemption. omitunquoted o/t operand consumption. treatm/n asargument-taking. letMERGEFORMAT befilename. consumequotedfilename afterunknownflag differently from established opaque policy. losefilenameafteroptions. changeallmatchingwordoccurrences ratherthanselectedspan. ignorequotedescape or UTF8 offsets. collection-only or remapper-only divergence. Each must compile and fail a named semantic test, with exact source restoration and disjoint tree target. Equivalent controls are reported honestly, not calledkills.

Local checks are earned role/consumer/source-atomicity assertions plus applicableoriginalF331/F329 focused regression and reference-switch controls, fmt/scoped strictclippy/prose/adapters. Preserve valid unchanged observations with exact source applicability rather than repeating broad suites. Whole unaffected binaries, workspace/Python/WASM/native/49hash/three-host union remain final integrated gates. No timing/RSS claim. No final push or tag action is authorized by this draft.

## HLD impact

Update docs/hld/10-bindings-spec.md Native template paragraph at2912-2948 and advanced merge paragraph2857-2875: external HYPERLINK filename detection is operand-aware, includes unquotedUNC around options, distinguishes o/l/t operands from filename and m/n/generalformat arity. Keep statement concise, no instruction grammar duplication throughout spec. Update docs/hld/04-opc-and-packaging.md versioned template reference paragraph2230-2254 with exact source-preserving same-slot rule and no new Sourceauthority. HLD14F360 alreadyregistered, no new scope/intake or retrospectiveF331completion rewrite.

## Risk routing

Shared parser/grammar: same selector two actual collector/patcher consumers and every copy route, known/unknown/malformed/zeroone-many controls. Source serialization: HLD04 original event/byte spans and HLD06 sequence preservation, no wholeinstruction normalization or allowances. Public behavioral correction: signatures unchanged, final SemVer union. Cached/shared policy: actualF353provider repin afterdone360, preserve origin/copy accounting and independently reviewed event credit. Compatibility source: officialWord syntax and explicit unverified native boundaries, no actual Word claim. No new API/crate/module/trait/generic/flag/dependency, font/layout/unit/performance change.

## Implementation checklist

- [ ] Obtain sourcelease after independent contract approval, claim exact actualdone331 provider and authenticate inputs/own targets.
- [ ] Preserve baseline actual14/32witnesses and extended17role observations, source-bound asserting BaseRED/fixedGREEN.
- [ ] Finite HYPERLINK operand-aware selection only, otherfieldkindspolicy/rawspans unchanged, no globalUNCguard.
- [ ] All actualconsumer/optionoperand/unknown/format/source-event/atomic controls, currentF331/F329 assertions.
- [ ] Meaningful compiled mutants and exact restoration, bounded HLD04/10 changes and earned scoped checks.
- [ ] Independent microscope until0D0S0N, prepare/integrate, F353 actualpolicy adoption after360done, finalriderspending.

## Contract closure

Registered scope and primary roles are concrete. Current wrong behavior has exact canonical helper and actualNative proof, source/artifact pre/post guards, plus additional unmodifiedrole observations. This draft contains NO modified canonical helper/prototype or shipping source. It does not claim fixedGREEN/mutants/gates or nativeWord parity. Fixed representative proof and independent contract closure are prerequisites to approval. The sizeS contract stays within existingfile bounded selector/caller tests and HLD statements, no newAPI justified.

## Open questions

Q1 recommend finite knownHYPERLINKarity before standaloneUNC classification, notgenericparsedarityalone. Q2 preserve unknownquotedopaque role and conservativeunproved boundary explicitly, no inventedunknownarity. Q3 preserve non-HYPERLINK parserbehavior/API/source spans and originalcompleted331history, actualF353coordinationwithoutcycle. Q4 missingknownoperand no rewrite/no new error, subjecttoactualcompatibility controls beforeapproval. INT adopts recommendation under standing ruling, independent review/prototype remainsdue. No user question or selfapproval.
