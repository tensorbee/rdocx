# F-X360, Preserve unquoted UNC hyperlink locations in copied references

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331
**Test gate**: regression

Private revision 2 by Codex `/root/contract_334` after the ended F340 implementation review. This is a normal design phase and neither its original designer nor this reviser may independently review the resulting contract. The canonical draft remains unchanged and unapproved. No modified helper, product prototype, Cargo, export, worktree, target or fixed GREEN exists from this phase. INT has adopted the finite known roles, legacy inherited roles, missing-operand and unknown quoted-operand choices described below. Actual prototype proof and independent review remain required.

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

F331 is actually LOCALdone. Historical fieldb8 belongs to the original observation. Current source pins and exact helper applicability appear below. Claim/start still follows INT lifecycle and source lease. F353 formally depends on F331, F360 and F362 and must re-pin the repaired slot policy before its approval/claim. F360 must NOT depend on F353 and create a cycle. The F353 designer may continue a clearly labelled prototype, but its private guard is not a shipping repair for today's Native consumers.

No new public/shared provider API is needed here. F360 corrects existing Native grammar in field.rs and its tests. F353's already planned copied-field provider independently adopts the exact reviewed finite policy after F360 actualdone, with its entity/event Source/Field obligations intact. F333 later consumes actual providers under its own end-to-end contract. Do not increase credit budgets or redefine origin/copy allowances to hide disagreement.

## Existing factual evidence

Original investigation /private/tmp/s961-f331-unc-investigation-codex/INVESTIGATION.md SHAd46f914aa6b746e081b476de421681cfffd4cbc720904bc9c661958a507c12eb preserves exact helper14cases/5wrong separately from actualNative32calls/16wrong. Native library82c4a19d from actualF356claimde1 contains currentF331b8/templatef8/document075 and F337b639, not F343Native prototype. All388source/artifact inputs hash-match pre/post. Both compiled observations exited0, which denotes successful observation, not productGREEN. All four public routes show second-copy lLoop becoming lMailMerge1 for each of4UNC filename placements. QuotedUNC/URL preserveLoop, local-only and REF follow actual copy names.

This phase extends ONLY unmodified canonical function observations. role-probe.rs copies the exact same current canonical private functions and links actual matching lower library from F356's readonly target. Compiler1.97.1 exit0, actualchild0,17role cases. All397source/dependency inputs identical pre/post, separate ROLE-PREFLIGHT/POSTGUARD. Root was notified before dependency use and explicitly released afterward. No modified candidate function or product build ran.

Actual role observations: UNC used as unquoted o/t operand still selects separate Loop, positive controls that reject a global UNC exemption. Plain unquoted o/t operand wrongly becomes a positional filename under the current generic fallback, while m/n followed by quotedfilename wrongly consumes that filename as an option argument. StarMERGEFORMAT by itself correctly leaves localLoop eligible, but starformat plus actualUNC filename still misclassifies the filename. Unknown quoted UNC operand retains existing opaque-operand role, unknown bare value is conservatively positional. Missing known operand and UNC used directly as local-location text are additional candidate-boundary controls. Inherited r/s/d/b/f controls are newly required by revision 2 and have not been executed. The17case comparison has8differences against stated candidate expectations, but those two boundary decisions are not relabelled as independently confirmed Native failures. Actual public failure credit remains the preserved32/16 evidence, not17newNative cases.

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

No product-source grant or Cargo/export/target creation is authorized in this phase. Representative proof, meaningful mutants, scoped gates and independent review remain pending. When INT grants a separate design source phase, use exactly one fresh physical export and its own exclusive target sequentially for unchanged Base, candidate, variants and exact restoration. Copy and hash the actual Base executable before rebuilding candidate. Recheck current Base and full source manifest before each mutation. Do not use two fresh targets or another physical tree's target. Actual implementation still requires subsequent independent contract approval and normal claim/start lifecycle. Existing standalone observations are factual design evidence, not fixed source credit.

Tests belong in existing field.rs unit module and existing integration_test.rs/regression_test.rs. Extend exact reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed with operand-aware table and add public asserting copies using the existing F331 fixture infrastructure. Base semanticRED must include real16wrong observations, while originalquoted/URL/local/REF and UNC-as-option-operand controls remain positive. Fixed actualGREEN includes required current consumer matrix and exact old expectations. Use no new shipping file/module or tests binary.

Meaningful mutants: treatUNCasunknownswitch again. globalanyUNCexemption. omitunquoted o/t operand consumption. treatm/n asargument-taking. letMERGEFORMAT befilename. consumequotedfilename afterunknownflag differently from established opaque policy. losefilenameafteroptions. changeallmatchingwordoccurrences ratherthanselectedspan. ignorequotedescape or UTF8 offsets. collection-only or remapper-only divergence. Each must compile and fail a named semantic test, with exact source restoration in the original physical export and its exclusive target. Equivalent controls are reported honestly, not calledkills.

Local checks are earned role/consumer/source-atomicity assertions plus applicableoriginalF331/F329 focused regression and reference-switch controls, fmt/scoped strictclippy/prose/adapters. Preserve valid unchanged observations with exact source applicability rather than repeating broad suites. Whole unaffected binaries, workspace/Python/WASM/native/49hash/three-host union remain final integrated gates. No timing/RSS claim. No final push or tag action is authorized by this draft.

## HLD impact

Update docs/hld/10-bindings-spec.md Native template paragraph at2912-2948 and advanced merge paragraph2857-2875: external HYPERLINK filename detection is operand-aware, includes unquotedUNC around options, distinguishes o/l/t operands from filename and m/n/generalformat arity. Keep statement concise, no instruction grammar duplication throughout spec. Update docs/hld/04-opc-and-packaging.md versioned template reference paragraph2230-2254 with exact source-preserving same-slot rule and no new Sourceauthority. HLD14F360 alreadyregistered, no new scope/intake or retrospectiveF331completion rewrite.

## Risk routing

Shared parser/grammar: same selector two actual collector/patcher consumers and every copy route, known/unknown/malformed/zeroone-many controls. Source serialization: HLD04 original event/byte spans and HLD06 sequence preservation, no wholeinstruction normalization or allowances. Public behavioral correction: signatures unchanged, final SemVer union. Cached/shared policy: actualF353provider repin afterdone360, preserve origin/copy accounting and independently reviewed event credit. Compatibility source: officialWord syntax and explicit unverified native boundaries, no actual Word claim. No new API/crate/module/trait/generic/flag/dependency, font/layout/unit/performance change.

## Current source applicability and minimal prototype proposal

Observed canonical HEAD f1f9cf4ad0dd349eaebae77510d080d03d46b49d is a read-only source pin, not a reserved future Base. Canonical metadata may move while INT works. No unrelated untracked plan is modified.

| Source | SHA-256 |
| --- | --- |
| field.rs | 29e6911be6ce6296dbcfc335b2fb16c526301cfaf49a69dc6ff807408b0d82f0 |
| document.rs | 709f732489652aea1b9259b260c6f934cd974f78f79ef93ae9bcb7e48ed52fc7 |
| template.rs | f8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8 |
| lower text.rs | 893dc32e01eeef901e235f57334c9f2031ef5c3b373366359e06e37d17a1cfbf |
| Complete slot/lexer/selector region | a3ef29fd068d8667d460d11b9192b63d2aa635d457d1da335fefd37c5c83cce1 |

Current field.rs:15312 reference_field_slot, :15322 reference_field_name, :15334 instruction_words, :15402 reference_instruction_target and :16077 remap_reference_instruction are the concrete production seams. The entire retained region is byte-identical to the original canonical-functions.rs.txt, not merely similar function names. Lower generic arity at text.rs:31444 is unchanged. Full-file differences from historical b8 are not old observation qualification for the combined current source. F334/Q88/F337/F361 changes must survive future export and integration.

Smallest prototype hunks: one private helper and the HYPERLINK dispatch in existing field.rs, then extend the existing reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed unit and existing integration tests. The current template_reference_slots_preserve_instruction_spelling supplies 28 exact slot rows, and template_range_first_copy_keeps_its_bookmark_names supplies the 126-leg corpus. Add a named template_unc_hyperlink_reference_roles_follow_original_operands test to that same integration file, with no new file/module/binary. The public fixture must use package XML and actual Document APIs. Existing regression_test F329 70-row/44-change pins remain unmodified, run as a focused existing test.

Requested future paths are physical `/private/tmp/s961-f360-design-1/tree` with only its own `/private/tmp/s961-f360-design-1/target`. These paths do not exist from this phase. After source grant, export the actual then-current canonical commit, capture all 358 compile inputs and exact product/test hashes, install only assertions and run semantic Base before any product correction. Preserve immutable Base binary, selected source snapshots, successful build command, actual child status and per-case outcome. Then apply the two small production hunks and compare the identical asserted fixtures. Cargo uses pinned Rust1.97.1, locked/offline/jobs2, stack8388608, pinned oracle PATH, opt1 consistent semantic profile only. Do not introduce a temporary product test accessor, installed library substitution or shared target.

### Mandatory previously unexecuted inherited-role controls

For EACH r/s/d/b/f, assert both reference_field_name and remap_reference_instruction on these exact lexical roles. Record old selected span/value, candidate selected span/value and raw remapped instruction, not merely booleans. These are required future observations, not results in this draft.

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

### Precise future mutations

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

Expected unchanged serialized outputs for the 49 sample entries, with no baseline write or rerecord. This phase ran no harness or generator and claims no new match. At prototype inspect exact sample applicability, and keep the final integrated hash49 gate due. Any unexpected affected output is triaged under the story contract and never hidden by replacing expected hashes. Source equality and old observations qualify only their actual input boundary.

## Implementation checklist

- [ ] Obtain a separately authorized design-prototype source lease, actual Base proof and independent contract review before approval.
- [ ] After approval, claim exact actualdone331 provider through the normal lifecycle and authenticate implementation inputs/own target.
- [ ] Preserve baseline actual14/32witnesses and extended17role observations, source-bound asserting BaseRED/fixedGREEN.
- [ ] Finite HYPERLINK operand-aware selection only, otherfieldkindspolicy/rawspans unchanged, no globalUNCguard.
- [ ] All actualconsumer/optionoperand/unknown/format/source-event/atomic controls, currentF331/F329 assertions.
- [ ] Meaningful compiled mutants and exact restoration, bounded HLD04/10 changes and earned scoped checks.
- [ ] Independent microscope until0D0S0N, prepare/integrate, F353 actualpolicy adoption after360done, finalriderspending.

## Contract closure

Registered scope, primary roles, five inherited legacy roles and exact missing/unknown boundaries are concrete. Current wrong behavior has exact canonical helper and actualNative proof, source/artifact pre/post guards, plus additional unmodifiedrole observations. This draft contains NO modified canonical helper/prototype or shipping source. It does not claim fixedGREEN/mutants/gates or nativeWord parity. Fixed representative proof and independent contract closure are prerequisites to approval. The sizeS contract stays within existingfile bounded selector/caller tests and HLD statements, no newAPI justified.

## Open questions

INT has adopted Q1 finite known roles before filename classification, Q2 unknown quoted-next opaque and bare-next positional, Q3 unchanged other-field/lower/Source contracts and provider topology, Q4 required missing operands mean no rewrite without a new public error, and Q5 preservation of the exact five inherited generic roles with optional missing operands. There is no unresolved product choice in this revision. Actual Base/candidate span controls for Q5 and all prototype obligations remain unperformed and block approval. Do not turn that lack of proof into a new product finding or an invented compatibility pass. No user question or selfapproval.

## INT revision 2 adoption and distinct prototype authority

The INT fully read revision2candidate72365d87, HANDOVERb9fff257 and PREFLIGHTabbaf825. Adopt the exact finite documented roles, explicitly inheritedr/s/d/b/f optional roles, required-missing no-rewrite and unknown quoted-only boundaries as repository compatibility decisions. No new user question, API or Source allowance is selected. This remains draft, with actual fixed representative proof and independent contract review still required.

A distinct normal design-prototype Source lease is granted to authorcontract_334 for one fresh physical private export of actual canonical2ca7ce3b and its own exclusive target. This Base includes reviewed F340namespace publishers and F361Sourcehelpers. Current full field88669238 differs from earlier29e6911b by F340only. Re-pin the complete source and exact selector region before assertions, preserving every newer provider and collecting actual Base outcomes before product hunks. No canonical Source write, formal claim, approval or final acceptance is granted. All original and added matrix/mutant/scoped requirements remain. The earlier ended read-only phase receives no retroactive prototype credit.
