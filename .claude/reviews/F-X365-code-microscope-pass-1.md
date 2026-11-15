# F-X365, code microscope, pass 1

**Reviewed**: Formal worker `work/f-x365-codex`, actual Base `0d1092e4963390240d415c9e8a637f7bb9d693ed` through clean HEAD `3c298ab84da9dc4842571c4171e1cc11253b8cf7`, including tests-only `6b7092d09eb4485c60c33fd8345cd85a508f9bd0`. Five committed files,1855added and29removed lines. Two Native source files and the approved HLD04/HLD10/HLD14 list.

**Reviewer**: Independent nonauthor of the formal implementation. This implementation audit is separate from the earlier design-contract review. Only the designated canonical report is writable.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Contract and source authentication

Read the formal IMPLEMENTATION-HANDOVER first, SHA-256 `2cbfabf57c00805780a0f1c38ea76ef4efb003d0331f78cb3d289e7665126f58`, then the approved contract, canonical workflow/microscope rules, actual committed diff, evidence and affected callers. Approved plan SHA-256 is `45e6fb12a94b10061a80137d4b25b063104760b82d2ef1942979f4e1e35515e4`. The worker's retained contract is byte-identical. A1toA12and their pending final riders remain intact.

Worker root is `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x365-codex`. Evidence root is its `.claude/scratch/F-X365-evidence`. Independently authenticated all136evidence files under manifest `3e5e34690f6471db7a351e9e6d488a2543635ab96bb0146bf4586b7c80833b42`, all5010tracked files and all358compile inputs, with no mismatches. REVIEW-SOURCE SHA-256 is `ff0f6023b772f173cef4ee7212f830acec1972b758b29a67bbf83fa08fa4a431`. Actual Git Base-to-HEAD diff matches the archived patch at `0554e461855265e01083aea6af51692484b837e14630e7badff34226207ae7ea`.

Final Native document SHA-256 is `7d30bfdd02ae4a8e99c5e69e39b0ea4571ee0faa9a1727916f57681efae02437`. Template is `fe5af81c36e04d1b24c4ecf8d0c455eadf2865de774647f765e3fd4b4c9b05b2`. Final358manifest is `6e5657a344949dd6f03e26b514b19ed5ef09884c096e6a97a044b47d9bcb18c4`. The other356compile inputs equal actual claimed Base. F360Field remains `eeb39aad50c78ba13d9a6c11e6efb50d70469f80e9925d8519ca610e3cd94652`. Reviewed342lower text77b779b1/pPr66decbf9, actual364and the18F320expectations remain inherited, without a whole Native transplant.

Worker branch, HEAD and clean status were independently checked. Final358guards still match after immutable replays. No Cargo, product, worker, target, evidence, plan, status or handoff write occurred during this review.

## Production trace and challenge

The actual freeze order at `crates/rdocx/src/template.rs:2690` retains existing model validation, current paragraphs/bodies/record inputs and ScopedWordOperation construction. The actual clone establishes lineage at `crates/rdocx/src/template.rs:2750`. Cache capture at:2754precedes first scoped program factory and normalization. Collection at:2759runs only when a formatter exists. FormatterNone captures and collects no metadata.

`crates/rdocx/src/document.rs:11062` clones the CURRENT MainBodyScans into an operation-local snapshot and rejects a second still-present capture. `template_callback_locations` at `crates/rdocx/src/document.rs:53399` consumes it once. The shared substantive writer at `crates/rdocx/src/document.rs:31558` retains exact current writer/cache policy. Its ordinary wrapper keeps resource validation and the live-cache lock. Metadata separately validates the original model and uses the isolated snapshot. Temporary public bytes/cache products are not installed into the original's live read cache or enrolled as Source input.

Traced actual first original-part selection at `crates/rdocx/src/document.rs:33069` and the current-model factory at `crates/rdocx/src/document.rs:11198`. Original-part selection requires complete current model correspondence and actual consumed initial binding. Current-model selection uses existing writer inputs or returned-reader proof. The additional full candidate model/part check in collection is a guard after that provenance, not a text/value equality substitute for Source origin. The first-factory Source=None fallback retains its existing explicit unscoped route.

The roster at `crates/rdocx/src/document.rs:19814` uses qualified owner and paragraph readers. It compares source membership/order, physical kind/index/parent and actual modeled route. The existing physical walker is reused for tables and block controls. Every actual body slot is counted independently, so shared table Arcs remain separate occurrences. Paragraph grouping/ranges and complete original program-key coverage precede formatter installation. Empty raw cells acquire no synthetic paragraph origin. Related members must retain actual original/initial shared allocation identity plus checked factory and roster correspondence, rather than part-name or byte equality alone.

Internal keys survive preparation through `crates/rdocx/src/template.rs:2468`. Actual allocation registration and note identities remain separate: Header/Footer uses kind and allocated source/destination chain, while notes use kind/part/checked ID. At `crates/rdocx/src/template.rs:3097`, copied programs are paired with their registered original before formatting. `inherit_template_callback_locations` at:2496checks root kind/owner, range cardinality, table-row context, items and child hierarchy, then installs full copied keys mapped to the original public value. Simple copies and actual copy-of-copy retain original part and fingerprint. Existing copied-Field refusal and numbering checks remain before this step.

Delivery at `crates/rdocx/src/template.rs:1600` performs a checked full-key map lookup only. Missing correspondence returns an error, not a raw-key fallback. Internal program story and item coordinates retain their Source/edit meaning. Existing physical callback order, expression spelling, values/properties, occurrence and staged publication remain unchanged. Model/program mismatch and copied-map errors propagate before unproved formatter delivery. Callback failure leaves document model and package unpublished.

Examined indexing, arithmetic, temporary ownership and recursive paths. Roster stack indexes refer only to previously pushed owners. Map insertions are operation-local. Existing parser depth/admission rules and inherited namespace/excerpt costs remain authoritative. Metadata work is one collection with explicit public XML, cache-frame, roster and complete-key capacities, followed by map lookups without per-callback XML scanning. No new Source/Field credit, quota, API, enum, trait, generic, crate, module, feature flag or binding was introduced.

The HLD changes describe this implementation's present intent and complete the approved file list. HLD04keeps metadata separate from Source/writer authority, HLD10defines complete public original identity and unchanged delivery policy, and HLD14retains provider/dependency and acceptance ownership. No completion or consumer gate is claimed by those edits.

## Tests and independent immutable replays

Inspected the formal test bodies and inputs, including their actual current provider callers. Independently compared all26F365test/helper function bodies with the already reviewed qualified candidate and found no assertion weakening. Formal evidence is nevertheless new claimed-source evidence. All seven mutants were freshly built here by the implementation phase, with no historical mutant reuse.

Before replay, checked the selected bodies for writes and disabled RDOCX/FX environment overrides, including the discovered optional `RDOCX_F284_NATIVE_OUTPUT_DIR`. Ran archived executables only with stack8388608 and bytecode disabled. Output was captured in memory. No new build, probe source, target or temporary output was created. All executable hashes matched their authenticated receipts and remained unchanged.

| Formal archived group | Observed child result | Discriminator |
| --- | --- | --- |
| base-public4-red |101,2PASS2FAIL | Both w controls pass, both q cases reach full original equality/initial lookup assertions and fail |
| fixed-own21 |0,21PASS0FAIL0IGNORE | All selected own-prefix regressions |
| formal-provider-m1 |101,13PASS8FAIL | Raw internal-key delivery instead of public original |
| formal-m2-adjacent-owner |101,0PASS2FAIL | Physical distinctness and shared-Arc occurrences |
| formal-m3-missing-program-coverage |101,0PASS1FAIL | Missing original key coverage, second unwrap_err at110686 |
| formal-m4-stale-package-view |101,0PASS2FAIL | Current edited public view rather than stale package |
| formal-m5-copied-public-key |101,0PASS2FAIL | Actual copied Header/Footer and nested chain retain original public key |
| formal-provider-m6 |101,0PASS2FAIL | Exact current/next-operation input-record retention |
| formal-m7-changed-candidate-model |101,0PASS1FAIL | Changed complete candidate model, first unwrap_err at110674 |
| mutants-restored-own21 |0,21PASS0FAIL0IGNORE | Exact358restoration and rebuilt positive |

Base artifact is `754d90d3c140fe982a08214c2521bda59c17f5dee1712da4c661c1c5c50d76a9`. Fixed own21is `10ae0892f3debd9606d1037786060ce1f07e9de966a044cda365f5cc5c21f5f7`. Restored own21is `1533dc27faf3a1f0093f159ef00b962232370362ee94070355974351e7d01e17`. Each mutant receipt binds its exact single changed Native file, unchanged other357inputs, successful test-profile compilation, executed artifact and semantic assertion. Inspected actual mutation substitutions and authenticated receipt/log hashes. Neither compile absence of new private seams nor a wrapper failure supplies semantic RED.

A1uses independently opened expected and rendering documents, primed and unprimed q/w, both callbacks, correct output/count/path/occurrence, complete key equality and actual initial lookup. A2/A3exercise nonzero/equal-looking/nested/grid cells, shared table Arcs in distinct slots, seven story kinds, SDT/opaque contexts, authored empty sibling, alias/mark/declaration/local namespace forms and admitted versus exact refused imports.

A4compares held stale and fresh valid locations after real tab, break and direct-assignment changes. A5checks actual related copies, nested copy-of-copy and notes. A7/A8include0/1/32expanded callbacks, formatter text edits, second-callback error and complete byte/model/package atomicity, plus changed-candidate and missing-program refusal. A9/A12compare formatter/nonformatter saved bytes, reopen values, one collection and the unrelated1MiBpart without per-delivery scanning. Numeric timing/RSS and general resource bounds are not inferred from capacity logs.

A6replay reports exact four block/one opening identities preserved with metadata on/off. Ordinary32copies pass. Reached Field demand gives1copy before sticky refusal, and two successive operations each give1paid copy with metadata on/off. Foreign producing rejection remains. M6fails record identity retention, not an unexecuted allowance-growth assertion. No metadata XML is passed to a Source factory or frozen input constructor.

The formal default-three test produces12actual rows with zero callbacks and unchanged complete saved bytes, alongside the exact plain/default, missing-p and current-tab-plus-CUSTOMField refusal controls. Historical paired Base/fixed default and refusal attribution stays distinct from this formal execution. These controls do not establish blanket unsupported namespaces or replace desired future cached/copied-Field outputs.

## Controller corrections and scoped checks

Verified the first Base controller's original receipt/log and corrected per-case outcome interpretation. Nocapture diagnostics separated test names from status, so the original one-line regex produced an empty outcome list after an actual completed2PASS2FAIL run. That wrapper exit remains preserved. The tests-only EOF change is explicitly format-only and the original production prefix stayed exact.

Verified the first mutant controller stopped after actual M7failure because its source selector was not bounded to the named test. The finally path restored358. The supplement binds the named first unwrap_err line110674to the original M7artifact/log. Independent replay here confirms that line. M3separately fails the second unwrap_err at110686. Only unrun M1/M6continued, then exact restoration/rebuilt GREEN. Neither controller failure is relabelled as product failure or hidden whole-controller success.

Final check and strict all-target/all-feature Clippy receipts exit0and bind the exact final358set before/after. Formatting, prose,26generated adapters and diff checks report0. Recorded tools are Rust1.97.1and pinned UV CPython3.12.13, locked/offline/jobs2, semantic DEV/TESTopt1. This review consumed those scoped observations and ran no Cargo or policy mutation.

## Limits, not found and handback

No additional correctness, contract, panic/indexing, namespace/opaque preservation, child-order, test-discrimination, structure/API, cache isolation, Source/accounting, atomicity or evidence-attribution finding was established in the reviewed formal scope.

This is not full A11delivery or sprint acceptance. Actual F363must run all48body+24related stronger original-callback cases on the integrated365ancestor. No prospective363product or fixture is present in this worker and no formal72case run is credited. A4current/cached-Field, A5copied-Field/new339composition and every final Source/resource/schema/F286/NativeAll/Python/bindings/CLI/WASM/Word16.115/RSS/timing/hash49/hostedCI/three-hostSemVer/risk/fullverify/sprintreview/delivery rider remain pending.

The49entry baseline is unchanged at `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. No fresh hash corpus, native Word or external parity gate ran during this audit. Source remains exactly frozen at the hashes above and the worker remains clean.

Review ended when this canonical report was written. No remediation, preparation, status, integration, commit or approval action was taken. All review ownership is returned to the INT.
