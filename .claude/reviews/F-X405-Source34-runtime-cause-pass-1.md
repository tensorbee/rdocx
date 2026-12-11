# F-X405 Source34 runtime cause, pass 1

**Reviewed**: actual finite9 execution and the three reached fixture failures, against the frozen Source34 parser, acquisition, constructor and publication paths.
**Verdict**: 1 fixture and setup-contract defect, 0 smells, 0 nitpicks. No product failure or semantic RED is established by the three panics.

## Evidence authentication

Authenticated all85 execution members against `.claude/scratch/F-X405-Source34-lower-native-preparation1-20261201/EXECUTION1/MANIFEST.json`, SHA-256 `d9754143fb5ff18a30a5b207b72dd9f5dbf4e7e46712d27c509995940fc50ddf`. Read all four raw body stdout and stderr streams, END and actual Root owner wait. All nine children ended and have qualified before and after guards. All21 configuration guards qualify. Actual Root86877 waited outer exit1. The build and all four catalogues ended0. BODY02 ended0, while BODY01,03,04 ended101. The lane is released. These are actual completed children, not inferred outcomes from a wrapper or artifact size.

The actual fresh lower test artifact has empty crate features and the recorded debug test profile,64616344 bytes and SHA-256 `66672392e4181abb4081b03199a2acde8fc5566a326e1def415f4fd1973fd20e`. No new execution was performed during this review.

## Defects

### D1, healthy setup requires a typed read that rejects the unchanged lexical fixture

`.claude/scratch/F-X405-Source34-lower-root-declarations-20261201/after/crates/rdocx-oxml/src/document.rs:34756`

The changed existing ten-row policy matrix starts with original XML containing a paragraph w14:paraId attribute without a w14 declaration. Its old lexical declaration helper deliberately handles that form. The newly required CT_Document::from_xml setup instead rejects that paragraph attribute before the test acquires its inherited account or invokes the Source publisher. Actual BODY01 stderr reports InvalidValue("root attribute prefix `w14` is unbound") at34756. This happens in the first row and first prefix, so none of the ten Source-call oracles completed.

The same cause occurs in the new Vec control at document.rs17229 and new Whole and optional-parts control at17302, corroborated by their respective actual stderr streams. The latter stops before even parsing comments or notes. This is one shared invalid healthy-setup premise, not three separately demonstrated product defects.

The adopted Q1834 setup at `.claude/plans/F-X405-design.md:19014` explicitly requires parsing the exact original literal into the model and assumes current attribute tolerance. That assumption is false for the unbound first row. Ordinary paragraph capture calls RootAttributePlan::read, whose root_attribute_namespace at frozen text.rs1045 rejects an unbound qualified attribute. The paragraph record path at text.rs1250 and19583 preserves that error. Those parser bodies were not changed by Source34. Production declare_source_w14_on_root at document.rs8475 does not require a typed document parse before its actual planner and composition work. The added test-only parser is the new failing frontier.

The earlier static clean applied review did not establish that this fixture setup could complete. Preserve it as a historical static assessment alongside this later actual failure. Do not relabel the panics as a producer refusal, weaken the production parser or claim the unvisited namespace, map, work or acceptance assertions passed.

## Smells

None.

## Nitpicks

None.

## Smallest source-backed setup correction

The old ten literal rows, BOM prefixes and every byte, insertion, map, Word-state and pointer oracle can remain unchanged. Amend the test ingress contract explicitly to acquire from the actual original raw Arc alone through the existing substantive private factory:

```rust
let work = super::acquire_model_capture(&[
    super::HeldModelInput::SharedRaw(&original),
])?;
```

This is a recommendation for the separate normal remediation phase, not code applied by this review. HeldModelInput already contains SharedRaw at frozen document.rs6003. The factory at6413 enqueues that real original slot, the collector at6293 calls raw_slot on its actual bytes, and the existing checked limit calculation at6470 multiplies their length by the unchanged W_NS.len()+64. It returns an Owned account with baseline0, spent0 and refusalfalse. No parser, synthetic document, new input class, allowance setter, padding or output-derived credit is necessary. Hold the original Arc through the operation. The existing factory and slot identity still perform their real checked allocation, deduplication and error paths.

For the Source matrix, move that one account into the existing with_template_word_inputs_with_body_work at7190. Supply the same actual original part tuple and original current_word_sources view, empty current_paragraphs, current_bodies, current_texts and current_fields, and the real Null datum required by this constructor. There is no parsed model to enroll. The constructor requires Owned and transfers that exact mutex at7196, marks inherited_model=true at7200, rejects duplicate part names through7143, and freezes physical record membership and checked address intervals at7241-7274. With empty model roots, its model traversal visits no invented owner. It neither parses these raw bytes nor adds allowance. Null and generated Source composition supply no capacity. Subsequent Source membership, Field-resource, planner, Word admission and real copy reservation still execute in their original order.

This explicit raw-input fixture contract replaces the false parsed-model premise. It does not catch a parser error and silently substitute a model, and it does not bypass a production parser that the actual lexical publisher never called. Preserve the existing ordinary typed-parser refusal policy and its actual failure evidence. The raw-only limit can be asserted from the exact original byte count under the existing checked formula. No model bytes or expected output are included. The new Vec helper control can use the same raw-only acquisition on its unchanged original Arc.

## Valid new Whole and related-part fixture choices

These are newly authored fixtures, so they may use a real paragraph-local canonical xmlns:w14 binding while leaving the part root without it. Unlike the old ten-row matrix, their input need not remain malformed. Preserve the actual captured paragraph record and ordinary parsing and writer policy. Do not strip that record to make an invoice fit.

For a simple document or note paragraph carrying locally bound w14:paraId, capture_root_attribute_record retains the used namespace in its record. At text.rs1877, merge_root_attributes omits the canonical local w14 declaration only when actual late_w14 context and real recorded use justify it. The document root installs late_w14=true at document.rs16990, and the note root does so at footnotes.rs284. There are no other captured namespace declarations in the proposed simple fixtures. The retained scalar attribute is not namespace work. Thus the emitted paragraph still uses w14, the actual conditional part-root publisher attempts one65-byte declaration, and the local captured declaration is not separately emitted or charged. Assert its real attempt through W14_DECLARATION_OBSERVATION entry1 as well as the derived namespace difference. Frame does not visit the paragraph and returns before this publisher, so its attempt delta stays0.

Comments have a distinct existing branch. A locally bound paraId is recognized into paragraph_ids at comments.rs370. Its ordinary writer then pushes fixed schema xmlns:w14 on the part root at comments.rs285, before the conditional helper. That is a legitimate conditional no-op and must have0 conditional attempts, not a manufactured65-byte insertion. A separate NEW comment fixture with locally bound w14:textId instead of paraId keeps paragraph_ids absent while retaining a real w14-used paragraph record. Its comments root installs late_w14=true at comments.rs291, the same recorded canonical declaration is omitted, and the conditional helper then has one real65-byte insertion. This provides an actual optional Comments publisher discriminator without suppressing records or billing the fixed schema declaration. A bound paraId partner can additionally retain the genuine no-op policy.

These prospective choices are derived from current source, not successful runtime observations. Exact revised literals, original-root operands and expected declaration attempts must be recorded and independently reviewed before implementation and execution. Any changed context or additional captured declaration requires its own actual invoice, rather than assuming the entire namespace delta belongs to w14.

## Actual credit and unvisited tails

BODY02 is a complete actual pass of fx405_w14_source_unfunded_and_refused_keep_actual_prefix_without_materialization. Both original prefix variants completed their zero-limit insertion refusal after real preparation, the observed preflight and attempt deltas without materialization, unchanged actual zero Field-copy state, already-refused insertion, refused no-op, healthy unfunded no-op pointer preservation, foreign identity and final sticky refusal. That narrow credit remains separate from the failed healthy controls. Reuse it only while its complete function and actual dependency closure remain unchanged.

BODY01 did not reach work acquisition, template construction, Source composition or any of its ten lexical and mapping tails. BODY03 did not reach acquisition, its first or second insertion, cumulative refusal, unchanged failed pending output, no-op or malformed-planner comparison. BODY04 did not parse related parts, acquire its parent, run Frame, run Whole, exercise either optional notes tag or comments, compare ordinary bytes, observe actual namespace charges or finish. No complete healthy setup or late-refusal placement is established for those bodies.

No full LOCAL, Native caller, provider, INPUT, API, HLD, SemVer or final sprint gate is qualified. Only this review report was written. No source, progress, plan, compiler, runtime, controller or target changed. Review END and return to Root for registration and separate contract remediation.
