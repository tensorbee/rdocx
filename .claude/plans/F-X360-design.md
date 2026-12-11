# F-X360, Preserve unquoted UNC hyperlink locations in copied references

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Private revision 3 by Codex `/root/contract_334`, normal design-prototype phase authorized by INT. This remains a private draft, not an approved canonical plan. Neither its author nor this reviser may independently review it. The revision 2 candidate and its read-only handover remain historical and unchanged. Actual prototype evidence uses one physical export of canonical `2ca7ce3b7208db24b52fcecca6177bc470fa88a0` and its own exclusive target. The production change is only the existing field.rs private helper and HYPERLINK dispatch. No lower policy, public API, module, dependency or credit change is selected. Normal implementation still requires independent contract closure, approval and actual claim/start.

## Problem

Historical canonical field.rs b8a94c86 reference_instruction_target:15214-15227 calls every unquoted backslash-prefixed word a switch. An unquoted UNC filename becomes an unknown switch, not a positional target, and the external-target guard:15232-15238 never sees it. The l operand is then remapped to a copied local bookmark. Actual current Native32calls produce16wrong UNC external target remaps and16correct quotedUNC/URL/local/REF controls, preserved in the independent investigation. The already-recorded F331 LOCAL completion stays historical. This bounded successor repairs the newly observed lexical shape of its A17/A18 invariant.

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

F331 is actually LOCALdone. Historical fieldb8 belongs to the original observation. The historical source pins and exact current-export applicability appear below. Claim/start still follows INT lifecycle and source lease. F353 formally depends on F331, F360 and F362 and must re-pin the repaired slot policy before its approval/claim. F360 must NOT depend on F353 and create a cycle. The F353 designer may continue a clearly labelled prototype, but its private guard is not a shipping repair for today's Native consumers.

No new public/shared provider API is needed here. F360 corrects existing Native grammar in field.rs and its tests. F353's already planned copied-field provider independently adopts the exact reviewed finite policy after F360 actualdone, with its entity/event Source/Field obligations intact. F333 later consumes actual providers under its own end-to-end contract. Do not increase credit budgets or redefine origin/copy allowances to hide disagreement.

## Existing factual evidence

Original investigation /private/tmp/s961-f331-unc-investigation-codex/INVESTIGATION.md SHAd46f914aa6b746e081b476de421681cfffd4cbc720904bc9c661958a507c12eb preserves exact helper14cases/5wrong separately from actualNative32calls/16wrong. Native library82c4a19d from actualF356claimde1 contains currentF331b8/templatef8/document075 and F337b639, not F343Native prototype. All388source/artifact inputs hash-match pre/post. Both compiled observations exited0, which denotes successful observation, not productGREEN. All four public routes show second-copy lLoop becoming lMailMerge1 for each of4UNC filename placements. QuotedUNC/URL preserveLoop, local-only and REF follow actual copy names.

This phase extends ONLY unmodified canonical function observations. role-probe.rs copies the exact same current canonical private functions and links actual matching lower library from F356's readonly target. Compiler1.97.1 exit0, actualchild0,17role cases. All397source/dependency inputs identical pre/post, separate ROLE-PREFLIGHT/POSTGUARD. Root was notified before dependency use and explicitly released afterward. No modified candidate function or product build ran.

Actual role observations: UNC used as unquoted o/t operand still selects separate Loop, positive controls that reject a global UNC exemption. Plain unquoted o/t operand wrongly becomes a positional filename under the current generic fallback, while m/n followed by quotedfilename wrongly consumes that filename as an option argument. StarMERGEFORMAT by itself correctly leaves localLoop eligible, but starformat plus actualUNC filename still misclassifies the filename. Unknown quoted UNC operand retains existing opaque-operand role, unknown bare value is conservatively positional. Missing known operand and UNC used directly as local-location text are additional candidate-boundary controls. Inherited r/s/d/b/f controls were newly required by revision 2. They are now covered by the 91-role paired assertion corpus described in the actual prototype checkpoint below. The17case comparison has8differences against stated candidate expectations, but those two boundary decisions are not relabelled as independently confirmed Native failures. Actual public failure credit remains the preserved32/16 evidence, not17newNative cases.

## Approach and exact finite algorithm

The only shipping production file is existing `crates/rdocx/src/field.rs`. Preserve `ReferenceWord`, `instruction_words`, raw byte spans, Unicode separators and quote/escape decoding. Add one private concrete semantic function beside the selector:

```rust
fn hyperlink_reference_slot(words: &[ReferenceWord]) -> Option<usize>;
```

It returns the word index of the selected local operand, or None when no safe local rewrite exists. It neither returns a Source nor publishes bytes. In `reference_instruction_target`, construct the actual Field and lexical words as today, then dispatch HYPERLINK to this helper before the existing generic switch iterator. The other field kinds keep their exact existing generic selector logic. The common return remains the selected ReferenceWord's physical span and decoded value. Existing collection and remapping both use that one result. No second role parser, lower parser edit, public carrier or API is introduced.

### Authoritative role table

A switch token is an unquoted word beginning with exactly one backslash and containing a nonempty remainder. A word beginning with two or more backslashes is a word candidate, not a switch. A single backslash by itself remains positional as before. Whole switch names compare ASCII case-insensitively, never by a one-character prefix. Quoted switch-like text is a word, never a switch.

| Exact switch name | Operand rule | Selection/compatibility |
| --- | --- | --- |
| l | Require exactly one next word candidate, including quoted empty or UNC | Keep the first l operand index. Consume subsequent complete l operands without changing selection. |
| o, t | Require exactly one next word candidate, including UNC | ScreenTip/frame text is not a filename, even if it resembles a path or bookmark. |
| *, #, @ | Require exactly one next word candidate | Formatting operand is not a filename. This preserves existing general-format role, not numeric/date rendering for HYPERLINK. |
| m, n | Consume none | A following quoted, ordinary or UNC word remains positional unless consumed by another option. |
| r, s, d, b, f | Consume one next word candidate if present, including UNC. If absent or followed by a single-backslash switch, consume none and continue. | Explicit legacy inherited lower-parser roles. These are repository compatibility, not additional documented Word HYPERLINK switches. Old optional-missing behavior is retained. |
| Any other switch | Consume a following quoted word as one opaque operand. Otherwise consume none. | Do not invent a bare operand role. An ordinary/UNC bare next word remains positional. |

For required roles, trailing end or a following unquoted single-backslash switch means no selected reference for the whole instruction, even if a prior l was valid. This conservative no-rewrite is a selector result, not a new public XML/field parse error. It does not refuse a previously admitted document by itself. It never silently swallows the next actual switch as an operand. Legacy optional roles and unknown switches do not inherit this new required-operand boundary.

Walk every lexical word after the keyword, retaining first selected l and filename-presence state. Once a word is consumed as an operand, never inspect it again as a filename or switch. Any other word candidate, including quoted empty, bare ordinary URL/path, exact UNC or the local bookmark's spelling, establishes filename presence. If any filename is present, return None for the whole HYPERLINK regardless of its placement around options. Otherwise return the first selected l, if any. Malformed quote syntax still fails unchanged instruction_words. There is no new general nested-field parser or token admission rule.

`reference_field_name` and `remap_reference_instruction` retain their existing signatures and both use reference_instruction_target. Only the selected physical range is replaced when the exact decoded local value is in the supplied map and the replacement differs. Every keyword, filename, tooltip/frame/format/unknown operand, source separator and nontarget byte remains under the existing slot-preserving writer. Preserve lower Source/Field ownership, admission, capture/event coordinates, work limits and sticky refusal. Do not normalize or re-encode the complete instruction.

### Exact compatibility choices adopted by INT

The new required-operand boundary applies only to l/o/t/*/#/@. Unknown quoted-next behavior stays opaque and unknown bare-next stays positional. The r/s/d/b/f inherited roles and optional missing operands remain explicit compatibility, closing the existing HLD14 preserve-parsed-arity requirement. A UNC immediately after an actual consuming option belongs to that option, whereas the same UNC after a flag, after an unknown bare-only option, or elsewhere unconsumed is a positional external filename. This role distinction replaces a global UNC exemption.

No Word navigation/execution result is inferred from the syntax documentation or from Native save/reopen. Original empty, repeated-name, outside-reference and duplicate-name F331 policies stay binding. No changed non-HYPERLINK policy or Source authority is selected.

## Consumer map

| Path | Actual selector consumer | Required comparison |
|---|---|---|
| Body copy identity inventory | collect_reference_field_name -> reference_field_name at fixed field.rs:15445-15464 | externalUNC not collected as local, actualoptionroles and source coordinates |
| Body/copy edit plan | remap_reference_instruction at fixed field.rs:16268 | only genuine local operand follows copy, externalfilename/location bytes unchanged |
| Versioned/legacy/formatter template | shared identity collector/patcher, first-copy and related closure | current3routes,0/1/3copies, before/inside/after selected range |
| Rich per-record and sections | same body/companion identity utilities | actualrecords and later copied body/header/footer parts, no active template syntax required |
| Simple and complex fields | same lexical instruction policy reached from attributes or event text | entity/split/Text/CData/GeneralRef boundaries and preserved raw output/capture authority |
| F353/F333 | future shared policy adoption after actualF360 | exact source/role recipes, no provider cycle or credit inflation |

Existing Native API signatures, defaults, return types and mutable-handle lifetimes remain. Python template dispatch gets corrected Native behavior without new methods, rich merge has its current Native surface only. CLI/WASM gain no entrypoint. Fields are copied, not evaluated through an external network path. Final SemVer union/F321 records the bounded behavioral correction, no release version chosen here. Existing F331 accepted empty/duplicate/outside-reference limits remain unchanged, no historical rewrite of its completed record.

## Behavior contracts and evidence

| Contract | Exact boundary | Evidence status |
|---|---|---|
| Known operand roles | l/o/t and general formatting consume one lexical word, m/n consume none | Actual paired91-role and preserved14/17 assertions, fixed GREEN |
| Filename presence | Unconsumed positional UNC/quoted/plain filename anywhere prevents local rewrite | Actual current Base32/16wrong and identical fixed32 GREEN |
| Local selection | UNC used as option operand is not a filename, first local slot only | Actual private span/collector/remapper controls and admitted bounded public rows |
| Unknown/missing roles | Preserve explicit opaque-quoted policy and conservative no-rewrite boundary | Candidate boundary expectations distinguished from Native findings |
| Source bytes | Shared collection/remapping result, only selected physical span changes | Actual F331126/28 and F32970 unchanged, separate D2 and Source final debt retained |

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
A5 versioned/legacy/formatter, rich per-record and rich sections, actual simple plus split/entity complex inputs in body/header/footer, active-copy and no-copy/outside control. The LOCAL grammar boundary and the retained final provider-composed boundary are distinguished in the checkpoint below. Known Source refusal and F353 D2 failures are never changed into desired successful output or claimed GREEN. Source owner relationship names and old shared-vs-copied header policy unchanged. Assert field instruction raw strings, real bookmark identities, local slot target and unaffected cache text/properties independently after save/reopen. No Word navigation claim from reopen.
A6 F331 original126 and28slot assertions, current F32970rows/exact44repins and relevant reference-switch units unchanged except explicitly new labelled F360 cases. Every other reference kind and non-template name-retention rule retains actual behavior. No whole aggregate baseline replacement.
A7 both collector and remapper follow same repaired selection, no Source/Field budget widening, capture/replay/physical-event unit mismatch hidden, unchecked unknown origin or stale helper adoption. F353 must authenticate exact reviewed successor policy after actualF360, preserving its separate D2 entity/event credit tests.
A8 actual no-op/refusal/emptycopy/template callback-error preserves existing atomic candidate and held-handle behavior, no external file/source access. Expected49hash unchanged, no rerecord. Scoped tests and final integration riders remain distinct.

## Test plan

INT granted the separate normal design-prototype Source phase against actual canonical `2ca7ce3b`. Use only `/private/tmp/s961-f360-design-1/tree` and its own `/private/tmp/s961-f360-design-1/target`, sequentially for actual Base, candidate, mutants and restoration. Actual Base executables were copied and hashed before rebuild. Every build snapshots the complete 358-input keyset and checks unchanged source while Cargo executes. No installed-library substitution or target reuse across physical trees is allowed. Design prototype evidence does not replace the future actual claimed Base RED/GREEN or independent implementation microscope.
Tests belong in existing field.rs unit module and existing integration_test.rs/regression_test.rs. Extend exact reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed with operand-aware table and add public asserting copies using the existing F331 fixture infrastructure. Base semanticRED must include real16wrong observations, while originalquoted/URL/local/REF and UNC-as-option-operand controls remain positive. Fixed actualGREEN includes required current consumer matrix and exact old expectations. Use no new shipping file/module or tests binary.

Meaningful mutants: treatUNCasunknownswitch again. globalanyUNCexemption. omitunquoted o/t operand consumption. treatm/n asargument-taking. letMERGEFORMAT befilename. consumequotedfilename afterunknownflag differently from established opaque policy. losefilenameafteroptions. changeallmatchingwordoccurrences ratherthanselectedspan. ignorequotedescape or UTF8 offsets. collection-only or remapper-only divergence. Each must compile and fail a named semantic test, with exact source restoration in the original physical export and its exclusive target. Equivalent controls are reported honestly, not calledkills.

Local checks are earned role/consumer/source-atomicity assertions plus applicableoriginalF331/F329 focused regression and reference-switch controls, fmt/scoped strictclippy/prose/adapters. Preserve valid unchanged observations with exact source applicability rather than repeating broad suites. Whole unaffected binaries, workspace/Python/WASM/native/49hash/three-host union remain final integrated gates. No timing/RSS claim. No final push or tag action is authorized by this draft.

## HLD impact

Update docs/hld/10-bindings-spec.md Native template paragraph at2912-2948 and advanced merge paragraph2857-2875: external HYPERLINK filename detection is operand-aware, includes unquotedUNC around options, distinguishes o/l/t operands from filename and m/n/generalformat arity. Keep statement concise, no instruction grammar duplication throughout spec. Update docs/hld/04-opc-and-packaging.md versioned template reference paragraph2230-2254 with exact source-preserving same-slot rule and no new Sourceauthority. HLD14F360 alreadyregistered, no new scope/intake or retrospectiveF331completion rewrite.

## Risk routing

Shared parser/grammar: same selector two actual collector/patcher consumers and every copy route, known/unknown/malformed/zeroone-many controls. Source serialization: HLD04 original event/byte spans and HLD06 sequence preservation, no wholeinstruction normalization or allowances. Public behavioral correction: signatures unchanged, final SemVer union. Cached/shared policy: actualF353provider repin afterdone360, preserve origin/copy accounting and independently reviewed event credit. Compatibility source: officialWord syntax and explicit unverified native boundaries, no actual Word claim. No new API/crate/module/trait/generic/flag/dependency, font/layout/unit/performance change.

## Current source applicability and prototype seam

Actual exported Base is canonical `2ca7ce3b7208db24b52fcecca6177bc470fa88a0`. It includes F334/Q88, F337, F340 and F361. F331 field policy and template lineage remain preserved. `BASE-INPUTS.json` captures the complete 358 compile inputs before assertion installation. The initial export helper captured only 246 extension-selected paths, retained honestly as `INITIAL-246-INPUTS.json`, and is not called complete input closure.

| Original Base source | SHA-256 |
| --- | --- |
| field.rs | 88669238ec6db68d709190a2fa177c980904423c42230de0c9876f9811546482 |
| document.rs | 709f732489652aea1b9259b260c6f934cd974f78f79ef93ae9bcb7e48ed52fc7 |
| template.rs | f8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8 |
| lower text.rs | 893dc32e01eeef901e235f57334c9f2031ef5c3b373366359e06e37d17a1cfbf |
| Complete retained slot/lexer/selector region | a3ef29fd068d8667d460d11b9192b63d2aa635d457d1da335fefd37c5c83cce1 |

The original region digest is authenticated separately in the preflight receipts. Source hashes in each build receipt, rather than the historical line numbers below, decide actual producer applicability. The final reviewed-source manifest pins the restored candidate and exact full diff. No old full document/template file is substituted.

Existing field.rs seams are `reference_field_name`, `instruction_words`, `reference_instruction_target`, `remap_reference_instruction` and the new private `hyperlink_reference_slot`. `reference_field_name` and remapping still call the same selector. Other field kinds retain the complete original generic loop. The source-backed body instruction reconstruction remains unchanged and therefore still has its separately registered F353 event limitations.

Actual assertions live in the existing field.rs test module and integration_test.rs. The original 14 and 17 literal arrays are copied exactly from custody probe sources. The original 32 public input rows remain unchanged. No shipping file, module or binary was added. The original F331 28/126 assertions and F329 70-row/44-change pins were not rewritten.

### Mandatory inherited-role controls

For EACH r/s/d/b/f, assert both reference_field_name and remap_reference_instruction on these exact lexical roles. Record old selected span/value, candidate selected span/value and raw remapped instruction, not merely booleans. These are actual paired span/value, collector and remapper assertions in the 91-role corpus. Base and fixed logs retain their individual actual outputs, including already-correct controls.

| Instruction pattern, with R replaced by each exact inherited switch | Required candidate behavior |
| --- | --- |
| `HYPERLINK \R legacy \l Loop` | Legacy bare operand consumed, select only final Loop. Preserve legacy text and spacing. |
| `HYPERLINK \R "legacy" \l Loop` | Quoted legacy operand consumed, select only final Loop. |
| `HYPERLINK \R \\server\share\opaque \l Loop` | UNC belongs to inherited operand, select Loop. |
| `HYPERLINK \R \l Loop` | Optional operand absent before actual switch, select Loop. |
| `HYPERLINK \l Loop \R` | Optional trailing operand absent, preserve selected Loop. |
| `HYPERLINK \R legacy \\server\share\file.docx \l Loop` | UNC remains unconsumed positional filename, select None and preserve all instruction bytes. |
| `HYPERLINK \R "legacy" \l Loop \\server\share\file.docx` | Same filename suppression after l. |

Contrast every inherited optional case with required l/o/t/*/#/@ missing at end or before a switch. The required case returns None for the complete selector, including after an earlier valid l. A quoted empty operand is present, not missing. Quoted switch-like text is present. A lone single backslash is a positional word, not a nonempty switch name. Two or more leading backslashes form a word, not an unknown option. Also assert mixed case, whole long unknown names, Unicode separators, quoted escapes, first repeated l, unknown quoted UNC versus unknown bare UNC and two different positional words. Preserve malformed-quote no-rewrite without adding new parsing exceptions.

### Public consumer and Source campaign

Actual signatures remain render_template(&mut self,&Value)->Result<usize>, render_template_versioned(&mut self,&Value,u32)->Result<usize>, render_template_with_formatter(&mut self,&Value,&mut dyn FnMut(&TemplateFormatContext,&mut MailMergeFormattedText)->Result<()>)->Result<usize>, mail_merge(&self,&[BTreeMap<String,String>])->Result<Vec<Document>>, mail_merge_sections(&self,&[BTreeMap<String,String>])->Result<Document>, mail_merge_rich(&self,&MailMergeData,Option<&mut dyn FnMut(&MailMergeFormatContext,&mut MailMergeFormattedText)->Result<()>>)->Result<Vec<Document>>, and mail_merge_sections_rich with the same arguments returning Result<Document>. Lifetimes and exact type exports are those in current source, no signature change. Flat per-record is a no-copy control, flat sections and rich sections actually remap later bodies. Rich per-record requires the existing repeat-region fixture to create a later copy within an output, rather than falsely inferring copying merely from several independent output documents.

Port all eight original cases across the original four routes as 32 genuine asserting calls, preserving the original XML instructions and explicit 16 wrong/16 control attribution. Add rich per-record repeat-region and flat sections through their actual existing APIs. Extend a risk-based vector for body, header and footer physical owners, simple attributes and split complex Text/CData/entity spellings. Use actual existing independently copied header/footer fixtures and explicit relationship ownership. A header scalar plus field that currently refuses remains an atomic negative, not newly admitted by this story. Zero/one/three copies, before/inside/after range references and same spelling in tooltip/filename/location must identify the actual bookmark and exact local slot for each physical reference.

Assert namespace-qualified saved instructions, exact nontarget source bytes at their supported current preservation boundary, bookmark name/id/topology, displayed cache text and properties, formatter count/order/original location, and save/reopen. Keep source-error, invalid markers, unsupported grammar, callback error, empty records and existing outside-owner behavior at their actual current boundary. No UNC/network file is accessed.

Run the existing actual Source/factory controls scoped_template_namespace_target_replay_uses_actual_writer_source_and_copy_ledger, scoped_template_returned_field_preparation_uses_same_operation_before_next_writer, scoped_template_cached_reader_uses_actual_factory_before_returned_model_write and applicable related source controls. Instrument no credit constants. Preserve real observed source-parent/physical reference and actual factory ownership, foreign operation/sticky/generated rejection and exact copy allowance. F353's unapproved event/allocation mechanism is not a substitute for this shipping Native proof or an opportunity to widen quotas.

### Precise semantic mutations

| ID | Wrong change | Semantic killer |
| --- | --- | --- |
| K1 | Restore old UNC-as-switch classification | Original 16 actual wrong public outputs. |
| K2 | Any UNC word suppresses local mapping | UNC consumed as o/t/l and each inherited role, separate genuine local target. |
| K3 | o/t do not consume bare operands | Unquoted tooltip/frame plus local copy control. |
| K4 | m/n consume the next quoted word | Flags followed by actual quoted filename remain external. |
| K5 | General format operand becomes filename | Local-only l with star/hash/at formatting. |
| K6 | Required operand missing is silently skipped | Earlier local l followed by missing required o/t/format returns None. |
| K7 | Unknown bare-next is consumed | Unknown bare filename and unknown bare UNC remain external. |
| K8 | Unknown quoted-next becomes positional | Opaque quoted unknown value with genuine local l still remaps. |
| K9 | Inherited r/s/d/b/f become unknown or required | Bare-role and both optional-missing controls across all five names. |
| K10 | Stop scan at first local l | Filename after selected l must suppress it. |
| K11 | Last repeated l selected or substring matching | Two l operands with independent map names, long unknown l-like switch. |
| K12 | Rewrite every matching word or first substring | Same Loop in keyword-adjacent text, tooltip, filename and actual target, old REF REF control unchanged. |
| K13 | Raw byte offset or quote escape mapping corrupted | Multibyte prefix, escaped tooltip and actual simple/split/entity source slot assertions. |
| K14 | Only collection or only remapping adopts new selection | Private selector/collector agreement plus public actual copy outputs and source/identity inventory. If an attempted variant is equivalent, record why and replace with an actual shared-caller discriminator. |

Each variant must compile the real shipping source, execute a named asserting test and fail semantically. Retain variant source hashes, executed binary hash, exact failing assertion and restoration. Use the same physical tree and its exclusive target sequentially. Restore all original inputs and rebuild fixed GREEN before handoff. No negative variant ships, no compile failure is a kill, no unperformed mutant is credited.

## Hash harness

Expected unchanged serialized outputs for the 49 sample entries, with no baseline write or rerecord. This phase ran no harness or generator and claims no new match. Keep the final integrated hash49 gate due. Any unexpected affected output is triaged under the story contract and never hidden by replacing expected hashes. Source equality and old observations qualify only their actual input boundary.

## Implementation checklist

- [x] Separate design-prototype Source lease and actual Base proof.
- [ ] Independent contract review before approval.
- [ ] After approval, claim exact actualdone331 provider through the normal lifecycle and authenticate implementation inputs/own target.
- [x] Preserve actual14/32 witnesses and extended17 plus91 role controls, asserting Base RED/fixed GREEN.
- [x] Private prototype finite HYPERLINK selector only, other field kinds and raw spans unchanged. Normal claimed implementation remains due.
- [ ] All actualconsumer/optionoperand/unknown/format/source-event/atomic controls, currentF331/F329 assertions.
- [ ] Meaningful compiled mutants and exact restoration, bounded HLD04/10 changes and earned scoped checks.
- [ ] Independent microscope until0D0S0N, prepare/integrate, F353 actualpolicy adoption after360done, finalriderspending.

## Contract closure

Finite roles and the bounded shared selector are concrete. Actual Base RED and fixed GREEN cover the original 32 public witnesses, 91 role rows and preserved 14/17 private controls. The broader event/copy exploration remains failed on inherited provider debt, as itemized below. This is not a Source authority or physical-event repair. Independent contract review and future actual claimed implementation remain required. No native Word, timing or final integrated gate is inferred.

## Open questions

INT has adopted Q1 finite known roles before filename classification, Q2 unknown quoted-next opaque and bare-next positional, Q3 unchanged other-field/lower/Source contracts and provider topology, Q4 required missing operands mean no rewrite without a new public error, and Q5 preservation of the exact five inherited generic roles with optional missing operands. There is no unresolved product choice in this revision. Actual paired Q5 span controls are retained. Any remaining prototype obligations and independent contract review still block approval. Do not turn that lack of proof into a new product finding or an invented compatibility pass. No user question or selfapproval.

## Actual prototype checkpoint and gate partition

This section records actual executions in this private export. Build receipt exit 0 means compilation succeeded. A test exit 101 means an actual assertion failed and is never labelled GREEN. The first Base orchestration used Homebrew Python 3.14.7. Its Rust child used pinned Rust 1.97.1, locked/offline/jobs2, stack 8388608 and the same DEV/TEST opt-level 1 profile as subsequent stages. `BASE-ORCHESTRATOR-CLARIFICATION.json` preserves the interpreter distinction. All subsequent build drivers use absolute UV Python 3.12.13. No test is repeated solely to relabel orchestration provenance.

| Stage | Actual result and applicability |
| --- | --- |
| `runs/base` | Build 0, 91-role test 101 with 30 wrong expectations, original public32 test 101 with exactly 16 wrong UNC outputs and 16 passing controls. Immutable executed binaries retained before rebuild. |
| `runs/base-expanded` | Build 0, preserved 14/17 assertions and role assertions 101, original32 101. All 936 exploratory tuples executed. Overall 101 with 414 unmet expectations: 72 wrong successful outputs and 342 Source refusals. These are exploratory fixture observations, not 936 admitted behavior promises. |
| `diagnostic` | Separately authorized temporary diagnostic-only Base, build 0 and two actual refusing tuples 101. No guard, allowance or returned error changed. All 358 original inputs restored exactly afterward. Instrumented evidence is not untouched Base credit. |
| `runs/base-bounded40` | Clean Base rebuilt after exact diagnostic restoration, build 0. Same original32 RED and role/preserved RED. All 40 selected tuples attempted, 101 with 6 wrong successful outputs and 8 Source refusals. |
| `runs/fixed-first` | Build 0, both role tests 0 covering 91 plus original14/17, original32 0. Bounded40 remains 101 with 8 inherited Source refusals and 1 existing F353 D2 wrong output. Five successful wrong grammar rows are corrected. |
| `runs/fixed-postlint` | Actual rebuilt build 0 after the sole equivalent test lint correction, roles 0 and original32 0. Bounded40 retains exactly the same 9 unmet expectations. |
| `controls/RESULTS.json` | 20 actual one-test successes: 10 named original reference/F331/F329/Source/factory/related controls on Base and fixed artifacts. Original F331126/28 and F32970 expectations remain unchanged. |
| `atomic-controls/RESULTS.json` | Eight actual one-test successes: four existing scalar, empty-cell, invalid property and late copied-note callback atomicity tests on each Base/fixed artifact. Actual late callback returns an error after earlier mutation, and byte equality confirms rollback. |
| `authority-controls/RESULTS.json` | Four actual one-test successes: foreign no-op transport does not grant production and generated no-op transport does not renew Original roles or clear sticky failure, on both Base/fixed artifacts. |
| `gates` and `gates-2` | Check 0. First strict Clippy 101 on a new test-only `and_then` returning `Ok`, then exact `map` equivalent correction. Corrected strict all-target/all-feature Clippy 0, formatting 0 and all 26 adapters in sync. `TEST-LINT-APPLICABILITY.json` keeps the before/after test boundary explicit. Assertions, fixtures and production bytes are unchanged by that correction. |

### Exact admitted matrix and retained provider debt

`EXT40-INVENTORY.json` pins the 40 explicit tuples and omitted-axis rationale. It replaces the Cartesian execution plan, not the original 32 witnesses. Named pairs cover each selected route, body/header/footer owner, simple/split/CData/entity event shape, zero/one/three copy count and risky option interaction. Passive header/footer references stay outside the copied body range. They are admitted no-copy controls, not a new promise that copied related scalar-plus-field owners succeed. Rich per-record has an actual repeat region, while independent flat per-record outputs are explicitly no-copy controls.

Selected formatter rows compare the full original pre-render `ContentLocation` from the qualified original scalar paragraph, plus path and occurrence. The body paragraph is nonzero. The decisive table row has a real sibling cell 0 and original scalar cell 1, and pins owner index 1. Passing full-location rows are actual producer results, not a constructed replacement context or weakened fingerprint comparison.

The fixed bounded test intentionally continues to assert the correct desired references for every row. Its nine failures are retained without asserting wrong output as desired:

- `external/simple/cell/3/formatter`, Source refusal.
- `external-after/split/body/3/v1`, Source refusal.
- `external-after/cdata/body/3/legacy`, Source refusal.
- `external-after/entity/body/3/formatter`, Source refusal.
- `tooltip-unc/split/body/3/formatter`, Source refusal.
- `tooltip-unc/entity/body/3/legacy`, Source refusal.
- `tooltip-unc/entity/body/3/rich-region`, successful output incorrectly leaves `Loop` while actual copies own `MailMerge1` through `MailMerge3`.
- `tooltip-bare/cdata/body/3/formatter`, Source refusal.
- `legacy-optional/entity/body/3/v1`, Source refusal.

The exact Source refusal is `normalized result exceeds its preflight source work`. Its cause is not inferred from that shared message. The separately authorized diagnostic run records the actual first reservation guard and backtrace for two original Base tuples. Same-part header range `external/simple/header/3/v1` reaches `compose_sources -> apply_fragment_xml_edits -> import_fragment_content_with_state -> template_import_repeated_blocks -> replay_program_blocks`, with emitted 127, demanded 127 and allowance 127 at `reserve_source_publication_copy`, added 0. This is F336 same-part local range work, not F333 new OPC-part event ownership. Complex body `external/split/body/3/v1` reaches final `repeat_source -> set_story_source_xml_in -> template_publish_program_source -> render_grammar`, with emitted 34101, demanded 1041 and allowance 34786. This is final Source publication within existing F353 per-Field output/copy scope. The evidence does not prove every other refusal has the identical route or numeric cause.

The successful entity wrong output has a distinct source fact: current `body_identity_edits` collects Text and CData instruction fragments and has no GeneralRef arm. Numeric encoded slashes are absent before the shared selector. INT authenticated HLD14 F353 D2 as the existing owner of this physical event/slot reconstruction invariant. F360 does not repair the importer, lower work or quotas. F353 must adopt the actual reviewed finite selector and resolve its own event-source contract, and F336/F333 retain their appropriate final range/related closure. There is no new F360 dependency on those consumers or new admission claim.

The genuine LOCAL grammar gate is original32 admitted public assertions, both role tables, the named original F331/F329 controls, admitted full-context formatter cases and the actual Source/factory/atomicity controls above, plus the source-restored mutant and scoped lint checks. The raw bounded40 overall result is still failed and is never a LOCAL whole-matrix GREEN. The final integrated provider-composed union must discharge the named event and Source debt through the actual responsible providers. Workspace, bindings, Python/CLI/WASM, native Word, source/risk checks, hash49, CI and three-host SemVer remain pending. No acceptance rider is silently waived.

### Mutation evidence boundary

The actual variants edit the real field.rs shipping functions in this one physical tree. Each variant is rebuilt before its named assertions execute. Unit-only variants use both real selector/collector/remapper assertions, never an extracted helper substitute. K1 and K10 additionally execute the original32 public assertion. K9A removes the five inherited operand roles, while K9B independently makes absent inherited operands required. These are two actual variants of one mutation ID, not 15 distinct contract obligations. Per-variant complete358 input manifests, full field source, actual executed binary hashes, profile, build status, assertion exit and logs are preserved in `mutants`. The final semantic summary records exact failed labels where the assertion accumulates them, and records panic/result evidence without inventing a vector when execution stops earlier.

No mutation of Source roles, lower parsing, allowance accounting or event reconstruction is part of this campaign. The separately authorized lower diagnostic instrumentation is restored, not a mutation kill. All provider debt described above remains pending.

### Frozen final prototype outcome

All 14 mutation IDs completed as 15 actual variants, each build 0 and semantic assertion exit101. K9A and K9B are the distinct inherited-role controls. The 91-role failed-label counts in ID order are K1 19, K2 11, K3 4, K4 2, K5 12, K6 12, K7 2, K8 2, K9A 10, K9B 10, K10 26, K11 1, K12 3, K13 1 and K14 30. Preserved14/17 assertions independently fail for K1 through K8 and K10, while the other variants have one passing preserved test and one failing91-role test. K1 and K10 additionally fail the original32 public assertion. Exact failed labels and result lines are in `mutants/SEMANTIC-SUMMARY.json`, not inferred from totals.

The final shipping candidate was restored exactly across all358 inputs, then actually rebuilt with build0. Both role tests pass, and the original32 public test passes. `REVIEW-SOURCE.json` pins all5000 tracked paths, the complete358 compile input manifest, exact two-file diff and production-only diff. Field source is `eeb39aad50c78ba13d9a6c11e6efb50d70469f80e9925d8519ca610e3cd94652`. Integration source is `3a6716208e2c260ef6b79194d92bfffd1c6f7f5e372bb8f723c1d3451f7bc4e4`. Document, template and lower source remain the original exact provider hashes above. The prototype is frozen and its Source lease is returned.

The literal `git diff --no-index --check` between old/new snapshots exits1 with empty output because files differ. This is recorded as raw1, not relabelled exit0. There are no whitespace diagnostics. Private candidate/HANDOVER/progress prose check reports0 violations. No baseline, generated adapter or tracked Markdown was modified in the prototype. Independent contract review, normal claim/start and every named final rider remain pending.

## INT revision3 adoption before independent closure

The INT fully read all277lines and the complete ended prototype HANDOVER11a72f3a. This draft adopts the exact finite selector, preserved inherited roles and actual evidence partition under existing Q82. The original32and91plus14/17assertions are genuine fixed/restored GREEN, all14IDs/15variants are compiled semantic failures, and the32paired focused controls retain their actual execution/environment boundaries. The raw EXT40is still101with31desired-boundary rows,8inherited Source refusals and1F353D2wrong output. No full40or Source/event repair is claimed.

The LOCAL grammar gate remains distinct from the final provider-composed Source/event union, with actual responsible providers and no dependency cycle. F353D2alreadyowns the collector's Text/CData versus GeneralRef reconstruction at HLD14:9803-9807, while same-part related range work is F336and fresh copied OPC-part work remains F333. The two actual diagnostic backtraces do not prove every shared-message refusal's cause. No assertion is allowed to turn wrong output into desired behavior.

No Root Source/API/allowance or callback-identity fix is added by adoption. F365nowowns the separately confirmed canonical original callback fingerprint fault, unrelated to this finite selector. Claim must re-pin current integrated providers and original F331/F329 expectations, preserve all other code and the full final debt. Independent contract approval is still required. Plan remains draft, no Source lease or formal implementation is supplied here.

## INT independent contract approval

The INT fully read fresh nonauthor contract report d0cfdb97. It reports 0 defects, 0 smells and 0 nitpicks, independently authenticates all5000 tracked and358 compile inputs, and replays the two role tests, original32 public assertion, failed EXT40 and all15 semantic mutant variants. The INT approves the bounded finite selector contract and its genuine LOCAL grammar gate. Earlier draft/readiness language above records the historical prototype phase, superseded only by this approval. No formal claim, Source lease, implementation approval or feature completion follows.

Claim must re-pin actual current providers and preserve F331/F329 controls. Actual claim-Base semantic RED, fixed GREEN, strict scoped gates, HLD04/HLD10, independent implementation microscope and reviewed integration remain due. EXT40 remains failed with8 Source refusals and1 F353D2 output error. F336/F333/F353 provider-composed checks and the separately owned F365 callback identity remain pending. Final resource, bindings, Python, CLI, WASM, Word, risk, hash49, hosted CI, three-host SemVer and sprint acceptance are unchanged.

## Formal claimed implementation checkpoint

The actual worker is work/f-x360-codex, claimed on Base
`4af5f1fc51751ab24ed2ed3f7cbe7f8330a14ae5`, with its own exclusive target
`/private/tmp/rdocx-s961-f360-codex-target`. Tests-only commit36121195
preserves the original Field production and ports the reviewed assertions into
the existing lib and integration entrypoints. The shipping correction changes
only the private finite HYPERLINK selector and its dispatch. Other reference
fields retain their original parsed-arity loop. No public API, Source policy,
allowance, module, dependency or hash baseline changes. HLD04 and HLD10 document
the reviewed role choices. All358 compile inputs are authenticated.

Actual original-product compilation succeeds before both role assertions and
the32-call public consumer fail semantically. All91 grammar,14 inherited and17
role-control rows are attempted. The public consumer reaches all32 calls, with
16 wrong UNC outputs and16 correct controls. Fixed source compiles and passes
both role assertions and all32 public calls. The16 existing reference, factory,
foreign, Source, sticky-failure and atomic controls pass on each source.

The extended40-case assertion remains literal exit101 on fixed source, with
eight Source refusals and one entity-event wrong output owned by F353D2. Its
remaining admitted rows do not imply whole40GREEN. F353/F336/F333/F365 and final
Source/event/callback qualification remain pending. Those residuals are never
converted to ignores, weakened assertions or LOCAL grammar acceptance.

All14 mutation IDs,15 variants with K9A and K9B, compile successfully and fail
the intended semantic role assertion. K1 and K10 also compile and fail the
actual32-call public consumer. Every variant has exact source, executable,
profile and log receipts. Exact full358 restoration is followed by a successful
rebuild and both role assertions plus all32 public calls passing. This is the
actual formal worker campaign, distinct from the preserved design prototype.

After that restoration, all six scoped checks pass: whole-workspace formatting,
rdocx all-target/all-feature check, affected strict all-target/all-feature Clippy,
prose,26 generated adapters and whitespace. All358 inputs remain exact. Cargo
uses pinned Rust1.97.1, locked/offline/jobs2, stack8388608 and semantic DEV/TESTopt1.
Orchestration uses absolute UV Python3.12.13. No performance measurement follows.

The evidence root is `/private/tmp/rdocx-s961-f360-codex-evidence`. Actual Base,
fixed, controls, mutations and restored receipts are separate. Setup and guard
failures, the stopped quadratic comparison helper and initial tool-label
corrections remain disclosed with no semantic credit. The earlier prototype
and formal Base evidence are durably archived and never reused as this target.

The implementation now awaits independent microscope. This checkpoint is not
a prepared handoff, approval of implementation, LOCAL completion or final
acceptance. Plan stays approved. Full Source/resource/schema/binding/Python/CLI/
WASM/native/Word16.115/hash49/hosted-CI/three-host-SemVer/RSS/timing/risk and sprint
verification/review/delivery obligations remain pending. The unchanged49-entry
baseline is never re-recorded.

## Metadata-only final acceptance preparation

The INT fully read independent formal implementation microscope1, SHA-256
`9fc51a74c9d50419746d9598b28b6bfd898a8514f34c2c7d4b9c3b86299841eb`,
with zero defects, zero smells and zero nitpicks, and authorized preparation.
The exact report is included unchanged. Earlier prototype/draft checklists
retain their historical boundary. Current formal readiness is recorded here.
The prototype author performs only this metadata preparation and supplies no
independent review or Source implementation in this phase.

- [x] Actual claimed Base4af5f1fc and tests-only36121195 before finite correction.
- [x] Successful formal Base builds, genuine role/public32 semantic RED, identical fixed/restored assertions GREEN.
- [x] Two role assertions covering91 grammar rows and preserved14/17 rows, public32, and16 actual controls on each source.
- [x] All14 mutation IDs as15 actual compiled semantic-failing variants, K1/K10 public failure controls, exact358 restoration and rebuilt GREEN.
- [x] Approved HLD04/HLD10 and all six actual scoped checks, exact reviewed source/test/HLD bytes and baseline49.
- [x] Independent formal implementation microscope0defects0smells0nitpicks and metadata-only preparation.
- [x] Reviewed integration and actual approved LOCAL grammar provider-prefix checkpoint.
- [ ] F353/F336/F333/F365 provider-composed event/Source/callback closure, literal EXT40 still101.
- [ ] Every final workspace/Source/resource/schema/risk/binding/Python/CLI/WASM/native/Word/hash49/CI/three-host/RSS/timing/verify/review/delivery obligation.

SourceHead727d9c2e30fddbbdf190621c9daf1c98099ee432 is the actual committed
reviewed producer. Only metadata follows it. No Cargo, target or Source change
occurs during preparation. The handoff checkpoint is sprint-final-acceptance.
Plan stays approved and feature stays in-progress. No LOCALdone or shared ledger
update is made. Formal gate evidence is consumed, not rerun or borrowed from the
prototype. The genuine LOCAL grammar boundary is the two role assertions,
original32 public calls,16 paired existing controls and precise restored-source
checks. Literal EXT40 remains101 with eight Source refusals and one F353D2
entity-slot wrong output. It is never a whole40GREEN or ignored acceptance.
All existing provider ownership and final acceptance boundaries remain binding.

## Actual integrated genuine LOCAL grammar provider

Source727d9c2e/prepared2b869eaa integrates c74fe44fad49bc625a4f4268c307162cbc0e13cc. Actual current342/364canonical build0 and19focused positive test functions pass, including two role assertions,32public calls and16existing reference/Source/factory/atomic controls. All358inputs remain exact. EXT40literal101observations are byte-exact equal to the formal fixed observations, with eight Source refusals and one F353D2entity-event wrong output. Reviewed-state policy actual256tests2skipped0 in74.233s. Elapsed values are orchestration provenance only, not performance qualification.

The approved genuine LOCAL grammar implementation gate is satisfied, actual source ancestor required in consumer claims. Source edits do not change current342/364Native/lower providers and HLD intent composes without conflict. Dependency state may complete with active owner cleared, while this plan staysapproved. Literal EXT40whole failure, named F353/F336/F333/F365provider composition and every final Source/resource/binding/native/Word/hash49/CI/three-hostSemVer/RSS/timing/risk/full verification/review/delivery gate remain pending. No failed acceptance is relabelled GREEN or discarded. Completedpolicy is separately recorded and final ledgers wait for actual final acceptance.

Actual LOCAL completed-state policy passes256tests with2skipped, exit0 in71.741s, following reviewed-state256/2policy0 in74.233s. All358compile inputs remain unchanged. These elapsed values are orchestration provenance only. Planapproved and all named final/EXT40provider debt remains.

## Final-gate template publication allocation-sharing amendment (E-S2, Q-S961-INT-3434 to Q-S961-INT-3479)

Two integrated final-gate commits under F-X360 (`eef930636` covering Q-S961-INT-3434 and 3446, and `22e1607ae` covering Q-S961-INT-3462, 3465, 3474, 3475, 3478 and 3479) resolved Field template budget exhaustion by sharing verified main and related template replay publication bytes instead of duplicating byte buffers across replay stages:

- Main-part sharing introduces `ScopedWordBytes::Published`, `share_template_publication` and `compose_childless_template_item` to borrow verified main publication backing directly without extra allocations.
- Related-story sharing introduces `PendingRelatedTemplateParagraph`, `PendingRelatedTemplateOwner`, `TemplateProgramPublication`, `TemplateProgramReplay` and `ScopedStoryPublication::ShareRelated` for header and footer replay publication.
- In `ffbd21310` (Q-S961-INT-4357, E-S2), `set_story_source_xml_in` enforces an explicit local refusal when `ShareRelated` is passed for comments, footnotes or glossary parts, preserving full package atomicity.
