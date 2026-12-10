# F-X399, Preserve relationship namespace context in imported paragraph sections

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none

## Problem

Q-S961-INT-1218 records the existing imported-reference loss demonstrated by Native8. The PPr section branch at crates/rdocx-oxml/src/paragraph_properties.rs:1283 supplies Word-only prefixes and separately complete owner bindings. CT_SectPr derives child scope from the former. Its namespace-qualified reference lookup cannot recover a relationship declaration omitted from that operand. The valid styles fixture produces empty reference vectors before writer execution. Independent readiness report08d85815 confirms this existing seam and distinguishes it from F357 producer observation.

## Spec reference

- docs/hld/04-opc-and-packaging.md, Checked Word operation source ownership, actual source namespace authority and preserved opaque XML.
- docs/hld/10-bindings-spec.md, Live Word sections and rich related owners, imported header/footer owner selection.
- docs/hld/12-testing-strategy.md, discriminating local regression and final integrated qualification.
- docs/hld/14-development-backlog.md, F-X399 and Q1218.

## Approach

Change only the existing PPr Start sectPr branch. It already obtains local_namespace_overrides(e, word_prefixes) and merged_owner_bindings(owner_bindings, local_bindings). After those existing successful calls, prepare a section-only Vec<String> from the current prefixes operand. For each actual sect_pr_bindings entry in effective order, remove the same bare alias and every encoded entry whose split_namespace_binding prefix matches. Push namespace_binding(prefix, URI), and add the bare alias only when URI equals W_NS. Pass this section-only operand into the current CT_SectPr::from_xml_with_styles_observation call. Preserve all six current operands except the enriched prefix operand: reader, owner bindings, actual root event, consumer bindings and optional styles observation stay unchanged. Preserve the existing begin/finish observation frame and parsed Result handling.

This selects the narrow PPr boundary, rather than globally changing properties::word_prefixes_at or the section reader's other callers. Existing numbering::{namespace_binding, split_namespace_binding} supply the concrete encoding. No new helper, public API, module, trait, generic or parser is required. The section reader's existing word_prefixes_at applies each reference child's real local override and restores parent scope for the next sibling. Incoming bare Word aliases survive only when no actual contrary binding replaces them. An unprefixed attribute never inherits the default namespace.

Do not derive read authority from consumer bindings, destination declarations or literal r/w names. No new Source reads, receipts or limits. Existing declaration decoding and error order remain before the enriched operand is built. Preserve raw_owner_bindings, page-number handling, unknown root attributes, opaque children and writer schema order. Metadata observation records only actual successful assignments, with its existing failure disposition.

## Consumer map

| Rule | Entry points and outputs | Provider and caller context | Lifecycle compared |
|---|---|---|---|
| Imported paragraph section references | CT_Styles::from_xml defaults/style PPr and CT_PPr reader | Actual supplied owner bindings plus sectPr declarations | Parse typed references before any setter, ordinary write and reopen |
| Main-document section break | CT_Document::from_xml through paragraph PPr | Package main-part source scope | Imported reference ID/type/order, ordinary save/reopen |
| Direct section control | CT_SectPr::from_xml_fragment_checked | Existing full root scope, unchanged provider | Same qualified references, negative namespace partners |
| Final body section | Existing body-to-SectPr consumer | Existing rich prefixes, unchanged implementation | Same-source reference agreement and unchanged source custody |
| Native section story consumers | Document::from_bytes and existing Document.sections/section reads | Parsed section references retain actual relationship IDs | Correct effective header/footer owner with admitted package references |
| Python consumers | Existing binding delegates to Native section model | No binding or stub change | Installed and native consumer checks in final union |

Styles/PPr fixtures prove admitted parser behavior, not schema validity of every synthetic styles placement. The final native package fixture uses a schema-valid paragraph section break and actual header/footer relationships. No rendering or Word parity is inferred from an internal round trip.

## Behavior contracts and evidence

| Surface | Required behavior | Existing source | Discriminator |
|---|---|---|---|
| Qualified headerReference/footerReference | Preserve ordered IDs and default/first/even type using the actual relationship URI | CT_SectPr reader and attribute_in_namespace | A1/A2 |
| Missing or foreign namespace | Retain existing omission/error behavior, never recognize a lexical r alias alone | Existing section reader lookup | A3 |
| Source and errors | Preserve unknown bytes and existing mandatory reader errors, no additional model read | Existing PPr/SectPr calls and raw owners | A4 |
| Existing API | Signatures, numeric conversions, authored setters, clearing and handle rules unchanged | Existing Native and lower types | A5 |

No numeric or collection API is added. Absence remains an empty reference vector where the existing reader does not recognize a qualified ID. Repeated parsed references retain current vector order and existing downstream duplicate/refusal policy. This repair does not add or relax admission for malformed XML or invalid relationships.

## Dependency readiness

Formal dependencies are none. F357 integration41e66da3, its passing post-status policy and normal clean worker/target removal release the overlapping source lease. Q1292 independently reconciles the current observed reader call. Revalidate branch, source and exclusive ownership before claim. A clean producer test with authored HdrFtrRef values does not complete this reader repair. Read current branch/status, both execution tables, this plan, latest review and progress before claim.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|---|---|---|---|---|---|
| A1 | Original Native8 relationship declaration on sectPr | Actual imported header and footer vector1, literal IDs and types before any mutation | Styles/PPr | section_relationship_scope_from_paragraph_properties | Hash union |
| A2 | Inherited and child-local aliases with zero/one/many references | Exact ordered ID/type vectors across callers, child scope ends at its boundary | Styles/PPr, main document, direct section | Same existing lower module test and existing Native integration carrier | Installed/native section package checks |
| A3 | Missing, foreign, unqualified and locally shadowed IDs | No false reference. actual shadow affects only its child, later valid alias restored | Same readers | Namespace negative matrix | Final full suite |
| A4 | Raw namespace spellings, unknown attributes/children and section change payload | Unmodelled bytes preserved through existing ordinary write/reopen. real old errors stay authoritative | PPr and section readers/writers | Source/error controls in existing lower test module | Hash and schema union |
| A5 | Schema-valid package section break with actual header/footer relationships | Existing Native section consumer targets the original owners/IDs after open/save/reopen | Native and bindings | Existing integration entrypoint module | Word16.115 and installed final union, pending actual execution |

## Test matrix

| Case | Modes | Expected result | Wrong implementation rejected |
|---|---|---|---|
| Original local relationship binding | Canonical r, alias rel, actual styles/default PPr | Imported1/1 before setter or serialization | Authored-reference surrogate |
| Ancestor inheritance | Alias declared at styles/PPr or main document | Same literal ID/type/order | Section-local-only fix |
| Child-local override | Parent foreign alias, one child actual relationship URI | Only that actual child is recognized | Lookup using parent scope only |
| Child shadow and restoration | Parent valid, first child foreign, following sibling valid | First omitted, following original binding restored | Leaked child scope or literal r guess |
| Expanded attribute identity | Missing binding, foreign same-local ID, unqualified ID, default relationship namespace | No false ID recognition | Default namespace applied to unprefixed attribute |
| Word element selection | Actual Word alias alongside foreign lexical w | Only genuine Word elements modeled | Broad bare-alias widening |
| Reference collections | Absent, one, multiple default/first/even header/footer refs | Current source order and exact types | First-only or swapped header/footer |
| Preservation/error | Opaque/root attributes, local entities, retained change, existing malformed decoder cases | Exact protected bytes and actual original failure disposition | Cleanup or newly reordered reader |
| Native owner lifecycle | Genuine package owners, open/save/reopen, unchanged direct/body section controls | Same target part and reference IDs, no spurious owner creation | Model-only result disconnected from package |

Use bounded combinations rather than a Cartesian product. Rendering metrics and unrelated numbering/property families are unchanged. A local relationship namespace correction cannot establish external Word behavior or replace the final native package checks.

## Rejected alternatives

- Globally replace the property prefix helper, which would broaden unrelated scalar reader semantics.
- Hardcode r or treat lexical prefixes as namespace evidence, which fails aliases and local shadows.
- Change only the producer test to author references, which leaves imported references missing.
- Add a second XML/model parse or public context API, which is unnecessary for existing supplied owner facts.

## Test plan

**Test gate**: regression.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local scoped | RED/GREEN | section_relationship_scope_from_paragraph_properties in existing lower test module | Original valid imported vectors fail on old product and pass after context forwarding |
| Local scoped | Consumer regression | Existing Native integration carrier case for imported paragraph section references | Actual source IDs and owner targeting through open/save/reopen |
| Local scoped | Preservation | Same lower matrix and existing direct/body section controls | Scope shadow, ordinary XML, raw custody and first errors |
| Local scoped | Static gate | cargo check, affected fmt/clippy, prose and /verify --scoped F-X399 | Actual applicable feature floor |
| Final sprint | Hash | scripts/hash_harness.py --check | All49 immutable baselines, reviewed expected delta reconciliation |
| Final sprint | Native/schema | Existing Word16.115 and schema qualification union with schema-valid section fixture | Actual application acceptance, pending execution |
| Final sprint | Bindings/full | /verify --full and installed section consumers | Actual integrated result, no per-worker whole suites |

Use pinned Rust1.97.1, --locked --offline --jobs2 and stack8388608, a unique target and the sequential compiler lane. Tests go into existing modules/carriers, not a new linked test file. Apply independent full microscope until zero defects, smells and nitpicks. No full gate is claimed by this plan.

## HLD impact

- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/14-development-backlog.md

## Risk routing

Shared semantic behavior across consumers and namespace/scope: apply the consumer and zero/one/many/local-shadow matrix and same-source lifecycle checks from differential-testing. XML handling: preserve actual source authority and schema order, retain unknown bytes and existing malformed-input behavior. No new raw-input API or placement operation. Public API unchanged, with an intentional imported-model behavior correction. Final hash, native/schema and installed consumer riders join the existing integrated union once.

## Hash harness

This intentionally recognizes previously omitted imported references. Outputs containing that exact PPr namespace-loss pattern may retain additional header/footer reference children and downstream owners. Do not promise byte identity for affected inputs. Before committing the behavior fix, inventory the49 baseline inputs for this pattern and record exact expected affected entries and deltas, or explicitly prove none contain it. Preserve every baseline. A surprising delta blocks integration and receives source attribution, never a rerecord.

## Implementation checklist

- [x] Independent contract closure and approval, with actual current source facts.
- [x] Reconcile F357 integration and obtain exclusive overlapping source lease.
- [x] Add actual imported-reader RED, keeping Native8 evidence separately attributed.
- [x] Forward effective section-only bindings with existing helpers.
- [x] Run all discriminators and actual Native owner lifecycle.
- [x] Update listed HLD current intent and hash applicability inventory.
- [x] Independent full microscope, meaningful sensitivity and scoped gate.
- [x] Prepare, integrate, preserve verified custody and remove the clean worker and unique target.
- [ ] Satisfy retained final hash, installed consumer, Word/schema and full sprint riders.

## Open questions

| ID | Affected rows | Decision | Status/source |
|---|---|---|---|
| Q-S961-INT-1218 | F399 A1-A5 | Preserve actual source relationship namespace context at the single PPr boundary | INT recommendation adopted, initial contract closure and Q1292 current-call reconciliation independently passed |

No user product choice is outstanding. Initial independent contract closure and approval are recorded below. Current provider-source adaptations require affected reconciliation before claim. The plan alone grants no source implementation or runtime.

## Independent contract closure

Independent contract pass1 report2dcef33a reaches zero defects, smells and nitpicks. INT adopts and approves the bounded design under the standing user ruling. Subsequent punctuation-only prose corrections preserve its semantics. No implementation or runtime is authorized before the F357 source-ownership barrier is satisfied. Final applicability inventory and all actual acceptance gates remain due.


## Baseline-input inventory, 2026-11-28

INT adopts independent baseline-applicability pass1, report34dfa88d4abfd4445e371ab144bcb63f135a08daee4e544dfeaa97a50d0ac17d, zero defects, smells and nitpicks. All49 entries map to seven samples with seven observations each. The21 selected XML digest or absence entries in the existing packages match immutable manifesta15fbb00. Their paragraph sections contain no header/footer references. The17 qualified references are in direct body sections outside this repair. All56 available Word XML parts were inspected without finding the affected paragraph-section pattern. Current generator source authors fresh Documents and section breaks, with no imported DOCX fixture route.

This is static source and historical input applicability. Thirty-five raw entries were checked, fourteen PDF structural fingerprints were inventoried without recomputation, and no generator or harness ran. Reconcile the cited generator, harness and actual integrated source identities before the behavior commit. No future zero-delta theorem or final hash pass follows. The F357 overlapping source-lease barrier and every local/final acceptance requirement remain.


## Q-S961-INT-1292, current F357 section-reader composition

INT registers this current-source reconciliation under F399 and adopts preservation of the integrated F357 observation call. Current paragraph_properties.rs:1297 invokes CT_SectPr::from_xml_with_styles_observation with six operands, including styles.as_deref_mut(). The older five-operand wrapper remains available, but switching this branch back to it would discard the actual optional observation. Enrich only the section prefix vector and keep the current observed reader, root/owner/consumer context, begin/finish frame, success/failure disposition and final parsed assignment unchanged. No new API, helper, module, read or Source role is selected.

Use existing paragraph_properties.rs tests for imported scope discrimination. Update the existing styles.rs generated_style_properties_and_section_children_keep_real_geometry fixture's temporary imported-empty expectations to genuine imported header/footer1/1 before mutation, preserving separate authored producer controls. Use the existing Native integration_test.rs carrier beside ordered_section_mutations_preserve_independent_story_references for a real schema-valid paragraph section break and actual OPC owners through open/save/reopen. Keep unchanged direct/body section-reader controls. These are existing files and modules only.

F357 is locally integrated at41e66da37bcd799a056e4e167adc047b21598c3f with passing post-status policy and normal clean worker/target removal. Its overlapping source lease is released. F399 still has no formal feature dependency. This factual source-ownership clearance is not formal F357 completion or final acceptance. Root must consume an independently clean affected contract assessment before claim. Actual F399 RED/GREEN, Native lifecycle, HLD changes, fault sensitivity, scoped checks and final riders remain unperformed.


## Q1292 affected closure adopted

INT consumes independent current-source contract pass1, reporte6905982f7d2d413f2e836710d830f77c02ccfdb6ab667fabc3962a531bcecbf, zero defects, smells and nitpicks. The current observed six-operand call, error/observation frames and existing carriers are reconciled. The approved narrow contract is ready for normal claim after the canonical tree is clean. No F399 implementation, runtime, status completion or final evidence is inferred.


## Q-S961-INT-1293, valid opaque section attribute loses its binding

INT adopts independent OLD preservation-frontier report12c662e5eca83cb65e408e6c9153bfa14c071f98a66d95456e0ca5e433288db9. The valid original sectPr declares xmlns:x and uses x:flag in that same scope. Its first CT_Document parse fails before any writer because mandatory root-attribute capture receives only the narrowed Word prefix operand, while separately merged section bindings already contain x. This is another observable instance of the same F399 complete-scope transport deficit, not a fixture error or demonstrated writer loss.

Keep the fixture and the mandatory parser checks unchanged. The already approved section-only enrichment must carry every actual effective binding, including x and relationship aliases, into the existing observed reader. Do not remove opaque attributes, waive unbound-prefix errors, broaden a global helper or add a second repair. Actual preservation/reference/reopen and three error schedules remain unvisited in this OLD body and require complete fixed qualification. Two other lower bodies establish actual missing-reference RED, and four unchanged direct/body controls pass. Native OLD outcomes remain separately pending.


## Q-S961-INT-1294, ordinary fragment reopen parent context

INT adopts independent fixed-roundtrip frontier report959f65b243a845bfb846b87d0bbd3ea3b7e2f85a46402349d61437ae554dcbf3. The first fixed imported header/footer assertions pass. Its ordinary section writer uses canonical r:id and relies on the normal full document parent binding, but the handcrafted reopen parent supplies only q and w in that case. The captured result is empty reopened headers. The exact canonical-r emission and absent wrapper binding are source-derived from the executed functions, not a saved full-output byte snapshot. No additional production defect is established.

Authorize only the ordinary-reopen test parent to supply the actual canonical relationship binding used by the normal writer. Preserve every original import scope, missing/foreign/default/shadow negative and literal ID/type/order assertion. Do not change shipping reader/writer behavior or grant lexical r authority. Keep the failed fixed epoch and first imported success explicit. Rebuild and finish the same focused fixed checks, with other lower and Native promises still unvisited until actual execution.


## Q-S961-INT-1295, consumer admission domains in the reference matrix

INT adopts independent consumer-domain escalation reportb4f3ecafed0af50c75ca9113fac3b4bbff0f73b6bb20d2ccbceef731530b064e. Named Style parsing rejects conflicting canonical w/r bindings before reaching PPr. The fixed2 failure is that existing admission boundary, not a second shipping defect. One defaults reference/lifecycle cell completes both epochs, the next named-style import fails before reference assertions and48 cells never start. Other fixed checks remain unvisited.

Retain all ten logical namespace cases, five consumers, literal IDs/types/order, zero/one/many, local shadows and default/unqualified negatives. For named-style reference counterparts only, keep an admitted q=Word and w=Word Style/root boundary, and move the original foreign w declaration onto the actual q:pPr. Move original foreign r there as well when applicable. Preserve every case-specific rel ancestor, PPr, section, default and child declaration at its selected relative scope. Effective q/w/rel/r bindings at the actual section and children must equal the original case. Do not add canonical r authority to missing/foreign imported inputs. Other four consumer import forms remain unchanged.

Retain the original named-style foreign-w root as an explicit expected InvalidValue control. Add an independent foreign-r Style-root control with canonical w. Those existing admission/error-priority controls are separate from the50 logical reference cells and100 epoch observations. Record actual physical counts and complete markers, not an inferred old string. Preserve the original failed forms and all partial outcomes. The shared ordinary section write/reopen checks extracted sections after five admitted imports, not five complete container saves. Native actual package lifecycle remains mandatory.

Keep Q1294's actual canonical w/r parent only for ordinary output reconstruction. Keep the opaque x-root preservation and all three old error schedules unchanged. Shipping scope stays the one approved PPr section prefix vector, with no general Style admission change, helper, reader, API or parser waiver. This is the coherent fixture/design disposition after escalation. Actual fixed qualification, sensitivity, HLD, scoped checks, independent full microscope and final riders remain due.


## Q1295 complete checked-versus-ordinary outcome map

INT adopts independent escalation pass2, reportb3bdf4c8ea87f03c7b72f9e44e4011f92f9a6a1e76fe56eedf1c8c0d02b96976. The labelled diagnostic proves child_override/direct rejects the Word footer's foreign relationship attribute before typed construction. This continues the same fixture-domain finding. Ordinary readers may omit an unrecognized ID, while the checked fragment API requires a valid qualified ID on every actual Word reference. Neither policy changes.

Preserve all ten input cases and five logical consumers. The four ordinary consumers retain exact expected reference vectors and both import/ordinary-reopen epochs. Direct checked succeeds for section_local, ancestor_many, ppr_inherited, foreign_word_elements and absent. It must return its established existing error for child_override, child_shadow_restores, missing_binding, foreign_binding and unqualified_and_default. Require the proper error type/cause, not arbitrary Err. Keep every original input, scope, negative and literal expectation. A strict refusal has no typed model to write or reopen and must not receive a fabricated second epoch.

The intended complete census is50 logical cells:45 typed-success cells with90 import/reopen observations, plus5 strict-refusal admissions, totaling95 reference observations. Named-style root admission controls remain separate2. These are prospective counts until actual checks finish, superseding any blanket100-epoch expectation. The original strict errors are acceptance outcomes, not skipped rows or reference-preservation successes. Keep successful alias/zero/one/many cases, opaque/error checks, four unchanged controls and Native lifecycle distinct.

Root separately reads actual FIXED Native body0 with one passed footer and complete placements3/owners3/sections2/epochs2/original IDs/inherited targets/no new parts marker. Fixture cc3c5c90 and shipping patch are unchanged. Preserve that complete native observation without rerunning it solely for these lower test-only changes. All lower qualification, HLD, sensitivity, scoped lint/microscope and final gates remain due. No further shipping repair is authorized.


## Q-S961-INT-1297 and Q-S961-INT-1298, fixed4 local test oracles

Register these two S96.1 implementation-test findings under the existing F399 story. INT adopts independent report1d1e895c14cbe89e57b2a6c5b08af2b51559cc4ab6918c142af07425443d7f79, with two test-oracle defects and no shipping defect. Q1297 corrects the preservation test's complete revision oracle to include exactly the required inherited q Word declaration on the retained sectPrChange root. Construct that literal expected closure independently, preserving every other revision byte, opaque payload, attribute value, quote, child and order. Do not strip namespaces or substitute generic XML equivalence.

Q1298 corrects the separate generated Style property geometry oracle. Require the actual outer StyleProperty role at slot20 for pPr or21 for rPr, exact Word QName, correct unit and child identity with strict physical containment. Existing coextensive inner Paragraph/Run roots intentionally coalesce into that outer frame. Do not admit arbitrary parents, rely solely on a production equivalence helper, duplicate roots or change shipping observation behavior. Preserve exact ordinary bytes and error checks.

Only those two test expectations may change. The original matrix, all imported negatives, PPr shipping patch and Native fixture remain exact. Rebuild the two affected bodies as one lower batch and stop at any new first failure before repair. Later entity/reopen/error and run geometry assertions remain unvisited until actual execution. The matrix's separate F400 blocker remains open and must not receive retry credit from these two bodies. Other already successful controls and Native evidence remain separately applicable. Next Q is1299 and next F-ID remains F-X401.


## Q1297 namespace entity oracle continuation

INT adopts independent report49ee96ef8f0287a4c10b6f262154bf4a15f7e9eeebb712936a5ee0db2f4391e3 as the same preservation test-oracle finding. Ordinary generated namespace declarations need not preserve the imported declaration token spelling. Keep the original relation&#115;hips input. Replace only the global lexical substring expectation with independently fixed relationship URI checks on actual published Word header/footer id attributes, exact h1/f1 and first/even. Resolve actual scopes, without using a global URI substring or generic XML equivalence. Preserve exact opaque raw&#x20;value, a&amp;b and independently closed revision bytes, imported/reopened typed vectors and every error schedule. No shipping change. Reopen, second epoch and three error checks remain unvisited. Corrected styles is separately actual GREEN. The F400 matrix blocker and all final gates remain.


## Q1297 checked versus ordinary numeric errors

INT consumes independent report589be951058b144d34d749458ec16c1f1b11042a78a6f9f2ab272d2863ccc987. Both preservation epochs and first two priority comparisons passed. The final numeric string equality is a continuing cross-entry oracle defect. Keep the exact numeric input and require proper InvalidValue Results with each independently specified established cause: checked invalid-modeled-value admission, ordinary q:pgSz/@q:w with literal not-a-number and integer-measurement decoding. Keep declaration-before-numeric and duplicate-declaration priority controls intact. No arbitrary Err, input substitution or shipping change is permitted.

Authorize that narrow final oracle correction and one affected complete body execution when its compiler lane is available. No complete marker or GREEN is earned yet. Keep F400-blocked matrix, Native and styles outcomes separately attributed. Preserve exact snapshots before edits and actual source/artifact/results for the replacement epoch.


## Sensitivity1 survivor and actual transport discriminator

INT adopts independent caller assessment0485a828cadfdab00858873aee605e74b20625df40a8a5c24a1f407ed9e1344c, zero defects, smells and nitpicks. The local-only loop mutation survives actual Native qualification because current ordinary document/styles/defaults routes already retain rich encoded inherited entries in the initial prefix vector. Local section deltas and child-local bindings still supply their own scopes. This supported-domain equivalence does not establish a test defect or consume Q1300. Preserve the successful mutant epoch and zero kill credit, exact source restoration and previously unperformed checks.

Replace that candidate with the actual missing-transport fault: leave enrichment computation and all operands unchanged except passing original prefixes rather than sect_pr_prefixes to the existing observed section reader. The Native first section_local input is a source-supported discriminator for the original missing relationship transport. Require actual successful build/catalogue and meaningful semantic detection, with no kill presumed. Keep the separate non-W/non-R filtering candidate and valid opaque x-root preservation discriminator. Execute each isolated variant with copied artifact/source snapshots and exact restoration, then focused restored GREEN and scoped strict checks. Do not retry the equivalent variant, fabricate a matrix failure or construct inconsistent caller context solely to force detection. F400 composition and final matrix remain separate.


## Integrated F400 source adoption and composition

F400 is reviewed and integrated at30618fd839d1e6c26a405ed6070eb61ac7805740. Its post-status policy passes256 tests with2 skipped, every custody payload is verified and its source lease is released after normal clean worker/target removal. F399 still has no formal feature dependency. This is actual integrated-source adoption, not F400 final acceptance or an invented LOCAL completion gate.

Preserve F399 Base and exact prior own-source/HLD snapshots. Adopt byte-exact integrated F400 lower document.rs and Native document.rs from the canonical commit. Do not edit those provider files or attribute their fix/tests to F399. Preserve F399 PPr, styles and Native integration-test carriers exactly. Reconstruct the four listed HLD files from canonical intent plus only the saved F399 HLD patch, checked on ordinary disposable copies first. This retains current provider paragraphs and registered findings while preserving the exact already reviewed F399 intent. Do not copy or edit shared sprint trackers into the worker. Record provider file hashes and the bounded adoption in progress, without rebasing or rewriting history.

Build the combined lower test artifact and run the exact existing full reference matrix, including all50 logical cells,45 typed cells across90 import/reopen observations,5 exact strict refusals and2 separate Style-root controls. Require actual final marker and footer. Preserve original scopes, negatives, literal vectors and refusal causes. No complete census is inferred before execution. Collect any invalidated local check on this actual union, with a fresh scoped joint lint after adoption to bind the combined source. Previously qualified unchanged Native package lifecycle, styles and opaque/error bodies retain their explicit source applicability unless an actual integration change invalidates them. Independent full F399 microscope must assess the final combined source and all local evidence before prepare. Final riders remain due.


## Integrated F401 ordinary-boundary composition

F401 is reviewed and integrated atc728e4c42c0040c047036c1a99c0f620e6a26621 after independent full microscopefc633d2c and actual local gates. Post-status policy passes256 tests with2 skipped. All160 custody payloads are verified, clean worker and exact target are removed and the source lease is released. It fixes the separate body and prior-section context invariant, without changing F399 PPr code. There remains no formal F399 dependency or invented provider completion.

Preserve Base and original own PPr/styles/Native integration-test source exactly. Re-adopt byte-exact provider lower document.rs, revision.rs and Native document.rs from that canonical integration. Reconstruct the four HLD files from the same canonical tree plus only the saved original F399 own HLD patch, checked on ordinary disposable copies first. Keep every current provider paragraph, story and ruling. Do not edit provider code, copy shared trackers or rewrite history. Record all input/output hashes and explicit provider attribution in progress.

Run one combined lower build and the original seven focused lower bodies, preserving exact selectors, fixtures, typed vectors, namespace/refusal expectations and complete50-cell/95-observation/two-Style-control marker. The body/prior provider changes earn this focused source-union reconciliation. Run the original single Native integration lifecycle and fresh scoped joint lint on the combined source. Keep current snapshot/artifact/configuration and actual source applicability explicit. This does not replace required actual independent full F399 microscope, prepare, integration or any final rider. Stop any unexpected frontier before remediation, without reducing the matrix.


## Local final sprint acceptance preparation

Local implementation items are complete on the reviewed current union, with plan status approved and delivery status in-progress. Base remains ff0f14a26f48fe915c744d1eb7573f8904cc2cd6. F400/F401 provider source is byte-exact adopted context at c728e4c42c0040c047036c1a99c0f620e6a26621, not F399-authored work or formal provider completion. The own PPr, styles and Native integration carriers retain their frozen reviewed hashes. Current scoped evidence consumes the exact seven lower bodies, the Native integration lifecycle, joint strict Clippy and noncompiler checks rather than rerunning them.

Independent full working microscope pass1 reports zero defects, smells and nitpicks at `.claude/reviews/F-X399-working-pass-1.md`, SHA42f707b34ff76e27937d23a5321f6f3038eab3c7c883fcad13245234e1c175c7. Actual current matrix census is50 logical cells,45 typed cells across90 epochs and5 specific strict refusals,95 reference observations, with2 separate Style admission controls. Preservation and original Native package lifecycle markers complete. The two meaningful transport and opaque-scope sensitivities were detected and exact restoration was proved. The earlier local-only variant actually survived supported ordinary-domain equivalence and earns zero kill credit.

Historical OLD and intermediate failed observations retain their real logs and source/artifact hash records. Older full source snapshots and overwritten executable byte copies were not archived, and no byte-complete historical custody is claimed. Later faults, exact source snapshots, copied artifacts, restored controls and final union are independently retained. All failed epochs remain failed, never relabelled by later GREEN.

Current harness0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac, generator4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6 and immutable manifest a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb match the independently reviewed applicability inventory. That historical seven-package/49-entry inventory identifies no imported paragraph-section reference trigger. No generation or final hash check is inferred. The intentional behavior delta is recognition and ordinary retention of genuinely qualified imported paragraph-section references and their existing owner targets on affected inputs. Baselines are not rerecorded.

- [ ] Actual integrated49-entry deterministic hash comparison and reviewed delta reconciliation.
- [ ] Word16.115 and native/schema qualification on admitted section packages.
- [ ] Installed ordinary section consumers, binding/full checks and `/verify --full`.
- [ ] Final integrated sprint review and actual acceptance before delivery completion.

Prepare only the sprint-final-acceptance checkpoint. Root still owns integration and final acceptance, and the final checklist item remains unticked. No local pass is a final oracle or successful feature-completion claim.


## Local integration and resource checkpoint

F399 is reviewed and locally integrated at149960bf. All ten integrated source and HLD files equal the independently reviewed worker exactly. Reversing the reviewed incremental seven-file patch recovers the prior canonical source exactly. The sole merge conflict concerned preparation metadata. All current contract bytes were retained, with six local checklist ticks and the reviewed preparation addendum adopted. No product reconciliation or repeated product gate was required.

Post-status policy passes256 tests with2 skipped in81.048s. Archive13f80f42f7c481a409884b9a6ee08b4e16a26909e8f2faba2664f11e2d67fb9d reopens and verifies364 payloads, with four additional earlier review sidecars completing all367 inventory payloads and the inventory itself. Every live payload was rechecked before normal clean worker and exact unique target removal. Branch work/f-x399-codex remains at5e061443. Removed du-accounted bytes total9019047936, without an exact physical free-space claim. Permanent custody is s961-f399-codex-integration-20261128 under the existing custody root.

The unchanged full F399 matrix and Native package lifecycle now supply actual F400/F401 composition evidence. This plan remains approved, delivery status remains in-progress and all final hash, installed consumer, Word/schema, full verification and sprint acceptance obligations remain pending. Historical failed epochs, missing original OLD byte snapshots and the equivalent sensitivity survivor retain their stated limits. No provider-prefix completion, delivery ledger, push or tag follows.
