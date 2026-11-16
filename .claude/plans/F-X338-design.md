# F-X338, Expand template ranges owned by a text box

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X331, F-X372
**Test gate**: regression

Normal design drafted by Codex agent `/root/contract_337` and adopted as canonical draft by the INT after the full candidate and custody handover were read. The private draft phase wrote no product, Cargo, canonical status or commit. The INT supplies the explicit consumer/evidence tables below. Neither author may independently review this contract. No approval or implementation is claimed.

## Problem

prepare_unowned_textbox_edits (template.rs:2486-2540) excludes checked text-box ranges by copying program.ranges, which are positions in that program's source. template_raw_sources_scoped (document.rs:53829-53856) supplies main-part model serialization but related-part retained package bytes. Reusing story-source ranges on a different raw main serialization can let an already checked body box enter the raw literal pass. Structural markers and lexical loop variables then get scalar-only treatment and refuse. Formatter scalars are misclassified as unowned raw boxes. The handover's observed B1 displacement95 is one fixture, never a valid general translation constant.

HLD14 Q-S961-INT-49 requires actual text-box ownership, VML/DML/AlternateContent, versioned/legacy/formatter/loop-only expansion, body-range lexical variables and equal Word alternate copies. The adopted remedy is coordinate alignment in the raw pass, not weakening Source admission, allowing structural markers in a scalar parser, skipping all raw boxes or changing which unsupported source is silently editable.

## Spec reference

- docs/hld/10-bindings-spec.md:2912-2948, Native template grammar and physical owners, main body/cell/header/footer/normal note/checked text box, lexical loop scopes, crossed-owner refusal and TextBox formatter original paragraph context.
- docs/hld/04-opc-and-packaging.md:2230-2245, versioned template staged fragment transaction, identity allocation, related header/footer programs and single final publication.
- docs/hld/14-development-backlog.md F-X338 heading and Q-S961-INT-49, exact range/loop-variable/both-copy acceptance, dependencyF331.
- Current approved .claude/plans/F-X331-design.md, first-copy unique-name retention and accepted limits, actual current LOCAL provider. Existing Source/Field authority and publication contracts remain binding. No rejected F333 candidate is an approved provider.

## Dependency readiness

F331 has an actual LOCAL implementation checkpoint, not merely an approved contract. The claim must verify its integrated source remains an ancestor and authenticate the current selector fixes. This draft is unapproved. Representative current-source prototype, the B15/X2 discriminator and complete callback/source proof remain required before contract closure. Actual claim and implementation still require independent approval and a source lease.

## Source/evidence identity and limits

Current canonical templatef8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8 and document075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5 are byte-identical to custody proto/i331 files. Current fieldb8a94c86 differs from historicald661d72e due to actual F331 microscope remediation. INT reports actual331LOCAL891151da. Exact current source pins and custody artifacts are in SOURCE-PINS.json. This proves source applicability of the offset algorithm observations in unchanged files, not actual current full composition or a new successful binary.

Historical prototype application scriptc3e039b88908f943b48f4ef011dd0e29f434bec9c94e0ee0bc74ed58dfd9e701 creates private template401b8d64/document9d1a9fcd from old provider. Reparsed logs show Base37/fix37 observations,29 changed outputs, X1 differs34, X3 differs29, X2 differs0. HISTORICAL-OBSERVATIONS.json lists each key. B12's changed refusal message is included in29, so29 is not a count of repaired successful cases. The old test harness prints result/count/output/calls. exit0 does not assert all semantic expectations. This is observational feasibility, not an asserting37-leg GREEN.

The handover says0/1/3 but the retained source actually uses0/2/3 (default items one,two). Explicit1item is pending. B15 headerAlternateContent was added to the source after the recorded37-leg execution and has no actual result. No matching old binary/source receipt for the augmented B15 probe is asserted. Historical X2 has zero changed observations, not a killed mutant. Its necessity/equivalence remains unresolved. No helper deletion is authorized by this draft.

Old fix-fx329-worker.log prints70rows and ends FAILED on the old pre-F331-repin expected aggregate. They reportedly match historical F331r4 outputs and can inform comparison only. They are not a passing currentF329 run. Current F331 already deliberately repinned44 of70 and passed its asserting test. that current70-row contract is the comparison target for F338, without adopting old failure as a current pass. Historical chain was interrupted before broad lib/fmt/clippy/harness completion, none promoted here.

## Approach

Shipping changes only existing template.rs and document.rs, tests only their existing test modules or existing integration_test.rs/regression_test.rs. No public API, binding, module, trait, generic, crate, dependency or flag. Candidate existing-file concrete signature:

pub(crate) fn template_text_box_ranges(xml: &[u8], root_kind: StoryKind, indices: &HashSet<usize>) -> Result<Vec<Range<usize>>>

This is crate-private and performs actual namespace-aware owner discovery, canonical coordinate selection and optional paired-copy analysis. It has the actual template raw exclusion caller, not a public forwarding surface.

Collect checked physical TextBox program keys recursively as (part, StoryKind::TextBox, owner_index), plus the part's actual root kind from the program roots. Do not copy program byte offsets to a new source. Checked means every qualified w:txbxContent that the existing story scanner exposes as a typed TextBox owner and the existing template compiler admits as a program. A physical box under w:object is checked if this actual discovery admits it. wrapper spelling alone does not make it raw. VML/DML are carrier forms, not separate text-box ownership APIs. Table-cell programs inside a box and nested boxes retain the existing owner hierarchy and lexical scope.

For each (part, original ScopedWordSource) returned by template_raw_sources_scoped, run existing scan_story_owners(original.as_bytes(), actual_root_kind, false, None). Resolve the checked owner indices in THIS exact buffer. Scanner sorts physical starts then assigns per-kind owner_index (:20507-20512). Return each selected owner.full range, plus paired branch ranges if the existing validated paired_scoped_ranges supplies them. Do not infer offsets from a95-byte prefix or use the original package input for a main model source. Do not match boxes by text, shape id, substring, or the same index in a different part. The owning-part name and scanner's namespace-aware owner ordering are part of the key.

Require correspondence for every requested checked index in the exact selected raw source before excluding. An absent/ambiguous owner mapping or changed root correspondence fails with a named template error on the staging candidate, not permission to process that checked box as raw. The existing retain_original_template_locations checks and original source owner lineage remain the authority for callbacks. Owner-index scanning is a locator, not a minted Source/Field credit or proof that any arbitrary new bytes are original. Add explicit discriminators for mixed checked/unowned sibling shapes, canonical root declarations/attributes/whitespace and shifted physical offsets, including differing offsets across two boxes. Do not validate correspondence using a hardcoded byte fingerprint that legitimate serialization changes.

Sort nonempty ranges by start then reverse end and union strictly overlapping intervals, preserving touching intervals separately. This covers nested boxes and overlapping physical alternate-copy ranges. Use these exact ranges as exclusions for BOTH existing replace_original_template_literals calls on original/discovered sources. Preserve their existing source/output provenance and operand dependency collection. Checked programs execute through the existing typed template engine only. raw unowned scalars keep their original accepted/refused built-in/formatter policy.

The retained prototype calls paired_scoped_ranges for selected owners. X2 removes that extra pairing but historical37 observations are identical. B15 header AC and a discriminating mixed checked/unchecked alternate-branch fixture are mandatory before deciding minimal implementation. If actual proof shows duplicate exclusion unnecessary because current story/raw selection already covers every relevant physical alias, remove only that proved-equivalent extra branch in a subsequent coordinated prototype revision, preserving required equal outputs. If it is necessary, retain it and a genuine asserting semantic kill. This checkpoint does not choose helper removal, assert X2RED or excuse asymmetric output. Paired-copy asymmetry must retain its existing named refusal and atomicity, not be hidden by broad exclusion.

## Public compatibility and actual ownership

All existing Native template signatures remain unchanged. Python template legacy/grammar_version dispatch delegates same Native behavior, no new formatter callback. CLI/WASM gain no template surface. Grammar1 and legacy continue their existing marker syntax, formatter uses grammar1, version!=1 refusal stays. Checked body text-box scalar callbacks now succeed with original TextBox paragraph locations where the bug previously refused. This is an intentional public behavior repair, part of final SemVer union/F321 without a version choice here.

Callbacks occur once per original scalar occurrence in final physical order, with TextBox story kind, actual main/header/footer owning part, checked paragraph index/path and lexical variable name. Word's paired alternate copies do not duplicate callback invocations. The formatter's validated result reaches corresponding admitted copies through existing publication, not an extra unlocated callback. No callback on skipped empty loops. false conditions remove their content. No user-source mutation on callback error, malformed marker, missing value, crossed physical owner or failed paired topology. Existing nonqualified raw text-box and chart callback refusals remain.

## Consumer map

| Rule | Actual consumers | Required lifecycle and evidence |
|---|---|---|
| Raw exclusion | prepare_unowned_textbox_edits and both replace_original_template_literals calls | Resolve checked physical owners in the exact current raw buffer, A6 |
| Checked expansion | Existing versioned, legacy, formatter and admitted loop-only renderer | Main/related, nested body/row/cell and VML/DML/paired owners, A1-A4 |
| Formatter publication | Existing TextBox location and validated alias publication | Original part/paragraph/path, final order, once per logical occurrence, A5 |
| Source identity and copies | Existing scoped Source and F331 copy/reference policy | No new authority, unchanged applicable126/70 assertions, A6/A7 |
| Python | Existing template legacy/grammar_version dispatch | Same Native behavior, no new formatter surface, final binding rider |
| CLI/WASM | No template entrypoint added | No new exposure claimed |

## Behavior contracts and evidence

| Contract | Exact boundary | Current evidence and missing proof |
|---|---|---|
| Coordinate selection | Part/root/checked owner index locates range in actual supplied raw bytes, never fixed95 or another serialization | Historical37 observations, actual revised prototype and shifted-sibling proof pending |
| Alias ownership | Existing validated paired copies stay equal, callbacks once | Old X2 equivalent on37 observations, actual B15/mixed-alias discriminator pending |
| Admitted versus raw | Checked typed programs execute structurally, unowned raw callbacks keep existing refusal | Historical B4/B14 change attributed, full current callback assertions pending |
| Copy identity | Preserve actual first-copy names and Source lineage | Actual331 provider done, current126/70 consumer comparison pending |
| Failure publication | Existing staged atomicity and callback validation | No new public signature/error policy, actual held/fresh/reopen controls pending |

## Acceptance criteria

A1 checked VML and DrawingML boxes, in body beside ordinary text and in their own paragraph, range inside box and outer body range holding box, expand with0/1/3items plus retained2item control through versioned/legacy/formatter and loop-only. Exact visible text, substitution count, absence of active template markers and unchanged unrelated drawing data are separate assertions.
A2 mc:AlternateContent contains equal typed choice/fallback box contents after the same edits, including0/1/3items, both main and related header/footer. Preserve branch order/attributes/unsupported opaque children, actual existing pairing refusal and shape relationships. B15 Base/fix/X2 actual evidence due. No helper drop before disposition.
A3 nested body loop containing a text-box inner loop and text-box-owned nested if/for, lexical shadowing, empty inner/outer cases and adjacent box siblings maintain physical owner scope. Crossing markers into/out of a box or across separate boxes refuse atomically. Existing F352 empty-inner-owner work remains separate if a confirmed independent case reaches its owned gap, no hidden weakening here.
A4 body/header/footer, default/first/even related owner identities, VML/DML/AC/object carriers, own-paragraph and nested/table-cell contexts. Discovery defines admitted checked owner, not a carrier hardcoded whitelist. Foreign/rebound txbxContent, opaque/unadmitted raw shapes and unsupported program cases preserve existing refusal/fallback, with exact witness. Body textbox relationships belong to main. related textbox relationships belong to their related part.
A5 original scalar-onlyB4 and objectB14 formatter behavior changes are declared. Actual callback TextBox/part/path/order/count and custom formatting publication assertions, zeroitems skip loop callbacks, alias copies do not duplicate callbacks. Raw/unqualified source still refuses formatter before callback. Error leaves source/package/live handles unchanged.
A6 map every checked index to exact raw-source range, multiple shifted siblings/nested boxes, nonempty/sorted/overlap-union/touching rules, empty-owner/no-markers/no-op input, canonical root normalization and multibyte prefixes. Never fixed95. Current Source admission, dependency provenance, per-copy/replay/capture allowance and named underived-input refusal remain unchanged. Tests must detect excluded checked content, not simply successful output after raising a budget.
A7 Preserve the full F331126 and F32970 assertions, incorporating only independently justified owning-story changes. F372 owns its ten callback-part literal rows. F338 owns the intended E9/E9b text-box range success, with first copy retaining TB and later names fresh. Their current refusal literals remain unchanged until actual fixed output and independent name/reference checks justify a separately labelled F338 expectation change. No wholesale aggregate repin. Body outsideREF resolves to first. Zeroitems retains approved missing-target behavior. Current F331 lexer and copied-field refusal controls stay, old rejected F333 compositional evidence receives no provider credit.
A8 saved/reopened paragraphs/story inventory, raw XML branches and exact copied-part relationships agree. Read/no-op save preserves applicable original bytes under existing serializer policy. Expected49hash unchanged, no rerecord. No native Word/render proof inferred from reopen.

## Test matrix

| Combination | Decisive requirement | Wrong implementation rejected |
|---|---|---|
|0/1/3 plus historical2, main/related, VML/DML/AC | A1/A2 exact values/branches/counts | Fixed95 and main-only repair |
| Nested/shifted siblings and row/cell/object | A3/A4/A6 exact raw owner correspondence | Text matching, wrong part/index, skipped nested exclusion |
| Formatter plus paired aliases | A5 original location and once-only callback | Raw reprocessing or duplicate callback |
| B15 and mixed alias, Base/fix/X2 | A2 actual discriminator or proved equivalence | Invented kill or premature helper deletion |
| Source/refusal/current331 controls | A6-A8 exact authority and established expected outputs | Budget increase, stale source or aggregate repin |

## Test plan

Representative prototype remains pending lease. Authenticate actual claim Base/full inputs/configs/cwd/manifests with exclusive Base/fix targets. Never use the removed historical s961-f338 trees/targets or another story's target. Add asserting tests in existing entrypoints, not the old new tests/fx338_probe.rs binary. Base must compile and fail semantic expectations on checked body ranges/formatter context while aligned header controls pass. fixed must pass exact same assertions.

Reuse historical37 case construction only after current source applicability and outcome parsing are explicit. Upgrade printed observations to assertions. Run B15 and new1item/footer/current-source/source-alignment controls actual Base/fix. Investigate X2 with exact producer hashes, no discard or equivalent-to-RED relabel. Rebuild only invalidated focused evidence. Mutants X1removecheckedexclusion and X3oldmainoffsets must compile and fail named assertions, plus wrongpart/index, fixed95 displacement, missing nested exclusion, touching interval union bug and duplicated formatter callback as earned concrete variants. Paired-copy mutant disposition follows actual B15 discriminator. Source restore hashes guard sequential runs. no shared target or concurrent compiler mutation.

Local earned checks are affected text-box assertions, existing source alignment/paired topology controls, current F32970-row test and F331126 cases where current product applicability requires them, relevant legacy/versioned/formatter/binding dispatch control, fmt/scoped strictclippy/prose/adapters. Whole unaffected test binaries, workspace/native/Word/binding/package risk union and final49/seven-sample checks are integrated gates. Do not rerun whole binaries from the old handover merely to refresh a report. All final qualified riders remain due, no full GREEN inference.

## HLD impact

Update docs/hld/10-bindings-spec.md Native template paragraph: checked text boxes are precisely qualified w:txbxContent owners admitted by existing story discovery/template programs, including admitted VML/DML/paired/object carrier forms, all owning parts, and body checked scalars now give original TextBox formatter locations. Keep unowned raw/chart formatter refusal separate. State markers pair within one admitted physical owner and both validated Word copies stay equal. No HLD14 scope replacement or new blanket raw textbox support. HLD04 staged Source/Field authority remains unchanged, no allowance increase or new authority API.

## Risk routing

Shared semantic behavior and grammar: same-input three Native routes/loop-only/Pythondispatch, zero/one/many/nested/cross-owner cases. Parser/source-offset publication: HLD04 staged transaction and HLD06 schema-order preservation, namespaces/multibyte/raw lexical bytes and exact original-current range correspondence. Cached projections: original callback locations and rediscovery after raw edits, held/fresh/reopened output. XML relocation: alternate branches/shape relationships and actual owning-part mappings, no off-schema parent invention. Public behavioral repair: formatter location success, final SemVer union. Source/Field work ledger and resource riders remain integrated qualification. No new public API/module/trait/flag/dependency, no font/layout baseline/performance measurement claim.

## Implementation checklist

- [ ] Claim only after doneF331 and source lease, freeze actual current-source/config/cwd/manifest/exclusive targets.
- [ ] Convert retained observation fixture to existing-file asserting test, actual BaseRED/fixedGREEN and0/1/3items across main/header/footer.
- [ ] Implement exact raw-source owner-index range mapping and preserve Source/Field authority. no95constant.
- [ ] Complete actual B15/X2 discriminatory proof before simplifying paired branch/helper, preserve historical evidence.
- [ ] Formatter originalTextBoxlocation/order/once-per-occurrence and no-mutation controls, nested/cross-owner/foreign/raw controls.
- [ ] Current applicable F32970/F331126 assertions, source restoration and meaningful mutants.
- [ ] HLD10 bounded edit, earned scoped gates and independent contract/code microscope until0D0S0N, final riders pending.

## Contract closure

Current template/document source exactly matches the historical affected files,37 observational legs and mutant output differences are independently recomputed from retained logs. Historical field producer differs from current actual331. No new product compiled, no asserting37GREEN, no current70rowpass, B15/X2/1item/footer and full current composition remain unverified. Source prototype lease is the immediate execution prerequisite. Actual outcome may require a private revision, not approval inferred from this design. No outside finding or new intake asserted.

## Open questions

Q1 checked owner definition: recommend existing qualified story discovery/template admission, including actual admitted object-wrapped boxes, no speculative carrier whitelist. Q2 locator: canonical raw-source owner-index alignment keyed by actual part/root, no fixedoffset/textmatch and no Sourcecredit. Q3 pairedhelper:X2 currently equivalent on37 printed observations, preserve candidate until B15/mixedalias proves retained necessity or safe exactbranch removal. Q4 compatibility: declare checked body formatter success/originalTextBoxlocations and preserve unowned refusal. Q5 oldcounts: retain0/2/3historicalobservations, add actual1item and footer coverage. old F329failure remains historical. These are candidate recommendations, no selfapproval or execution claim.

## Current source applicability checkpoint2

Normal INT read-only inspection at eece5e80 authenticates current templatefe5af81c, Native73951343 and Fielda90eaa01, each different from the historical whole-file producer cited above. The exact prepare_unowned_textbox_edits function remains5627bytes with hash ab9a0374574b0328bc8329db60a5b8b71e17cce557ac21022e6af82e667e8d26. Exact template_raw_sources_scoped remains1154bytes with hash ff0877e0cde629c6204fd2ec0560a32325a47a819fa75d46cb32dd15b65a95c8. Both equal their historical i331 function bytes. Slice starts at the exact signature and ends at its first closing line at the signature indentation, including one newline. Separate before/after files, full-file hashes and explicit receipt are retained in s961-f338-current-readiness2. This is static mechanism applicability, no current semantic RED or fixed proof.

The surrounding template pipeline now captures the original formatter callback view and maps locations before staged preparation. A later prototype must apply only owned F338 hunks to the actual current source and preserve that current F365 callback behavior, actual Source lineage and every provider helper. Never replace complete historical template/document/field files. Original historical counts and all pending B15/X2/one-item/footer/formatter/Source/mutant obligations remain exact. No prototype Source grant, independent approval, status change or runtime acceptance is supplied by this checkpoint. Plan stays draft and every final rider remains pending.

## INT execution-readiness3 adoption and tests-only current prototype

INT read complete readiness3 handover488a0f38/recipe9d320204 and authenticated3members196b5da8. Current exact affected functions remain5627bytes/ab9a0374 and1154bytes/ff0877e0 while current Native7395/templatefe5/Fielda90 whole files include newer provider and callback work. Adopt the bounded recipe, not historical whole-file transplantation or actual runtime. Under the standing ruling select existing qualified discovery/program owner definition, exact same-part/root/index locator with no Source credit, declared checked body formatter success and original location preservation, and actual singleton/footer additions while retaining0/2/3historical identity. Q3paired-exclusion necessity remains an execution obligation with a concrete discriminator, not an unanswered user choice or helper-removal approval. Plan stays draft.

After separate Source grant, create one fresh committed-current physical private export and its own new exclusive target, both absent beforehand. Pin actual Root branch/head/clean status, actual doneF331ancestor, full Source358 and tracked catalog/config, affected function bytes and existing126/70/UNC/F365guards. Never reuse historical targets or share a target across trees. TESTS ONLY first in existing Native document.rs test module and existing integration_test.rs, no new file/module/binary/API/helper absence as RED. All production bytes stay current and exact. Upgrade actual37key manifest to assertions with independent per-row outcomes, explicit1item/footer/B15 and exact counts/values/typed branches/relationships. Producer/discovery/owner/source admission precedes semantic expectations. Missing setup, inactive section or unsupported ingress is not semantic RED.

The new X2candidate uses actual checked AC plus genuine unowned raw sibling in the SAME actual part with IDENTICAL title placeholder. Existing lower discovery has no operands and edit_copies false, while a subsequent nonempty same-part replacement visits alternate copies. Current selected owner alone does not enumerate every physical alias. Prove actual discovery/program/operand/topology premises before eventual Base/fix/X2attribution. Add no-operand/different-part controls and actual header/footer B15partners. Formatter with active raw unowned scalar retains old pre-callback refusal. Do not invent partial index sets, drop paired exclusions, patch lower walking policy or call unexecuted equivalence a kill. Any future owned helper must cover every requested checked index in actual Source or fail at the checked staged boundary, never silently process a missing checked owner as raw.

Preserve F365current original callback view/mapping/delivery/inheritance functions, actual full ContentLocation/path/part/order/resolution and logical-copy count with independent original expectations. Rendering instance stays unprimed in one case, with separate primed control. Same text/index/fingerprint shape is not Source authority. Physical Word aliases do not double logical callbacks. Current exact331126/current32970andUNC expected arrays and field-owned textbox refusal controls remain unchanged, old failed70log is not current evidence. Real Source factories, first error and held/fresh/reopen atomicity need actual reached witnesses. No detached byte re-admission, new credit, budget increase or new public Source hook.

Freeze Source before ONE batched Native lib/integration compiler and positively listed bounded independent groups, escalation-safe own-child supervision, pinned1.97.1/locked/offline/jobs2/stack8MiB and semanticopt1. Preserve actual compiler/artifacts/config/input/PID/wait/row results and all failed premises. Return all holds and sealed Base evidence before ANY product hunk, helper implementation, X2mutation or expected-vector correction. No formal approval/claim/strict/microscope/LOCAL/final acceptance follows this tests-only design probe. Later code changes need a new grant. All A1-A8/current-source/B15/X2/Source/126/70/mutant and final obligations remain binding.

## Actual current Base and separate callback expectation provider

Actual29da9a9a export tests1first stops at JSON-macro setupcompiler101, with no runtime. Narrow tests2slice-binding correction then gives actual scopedcheck0/build0 and26waited groups,21PASS5FAIL/noTimeout. Complete441members089c7ce1 are authenticated. Original37reaches8matches,28intended-success refusals and one B12atomic-refusal-message-only difference. New57rows reach54PASS and3bodyDrawingML singleton refusals, both shifted q/w formatter rows refuse after qualified original locations. Factory6/mixed21/atomic3and Source7/F365seven/UNCcontrols pass. No product helper/fix or X2variant ran, so necessity/equivalence remains pending.

Inherited126/70aggregate assertions still fail on3and7callback-part fields only, with every other changed-row byte equal. This conflicts with approved365original-public callback intent, not permission for this feature to return copied public locations. Q106/F372 now separately owns the test-only literal expectation maintenance and must actually complete its reviewed genuine LOCAL provider gate before formal F338claim. Do not silently patch those arrays in this private prototype or count their current failures as passes. Preserve original full vectors and every own coordinate/source/alias/formatter/relationship acceptance. Plan remains draft, no product Source continuation or formal approval follows these observations.

## INT read-only product-readiness4 reconciliation

INT read complete handover5281b7fe and recipef22697c1, authenticating all three members against manifestf3e94768. Adopt the concrete owned-hunk proposal for further contract closure, without a product Source grant or implementation claim. Keep prepare_unowned_textbox_edits and the existing raw Source factory/order. Collect physical checked indices recursively and retain an unambiguous part root, with conflicts sticky rather than first-wins. The proposed crate-private locator above performs actual qualified discovery and requested-root/index coverage on that visit's exact Source bytes before returning primary and existing paired ranges. Preserve both replacement calls, strict-overlap union with touching intervals separate, refresh, current F365 callback map/delivery and every Source/Field authority boundary.

Coverage applies to each actual raw-source visit. Current raw_text_bearing_part_names enumerates main and referenced headers/footers, not typed-only notes/comments. Do not reject leftover typed programs in unvisited parts or broaden the raw factory. Distinct relationship IDs may resolve to the same part, so retain checked.get for repeated visits and recompute against each actual buffer. Do not consume the part entry, cache another buffer's ranges or introduce a blanket duplicate-part refusal. A nonempty request requires Body/Header/Footer root correspondence and every requested index. Missing or conflicting root metadata, absent actual matching root and missing requested owner each receive the recipe's distinct named staged template error. Existing scanner and paired ambiguity errors propagate. No partial exclusion or raw fallback.

The proposal adds finite checked/root maps, a cloned missing set, returned ranges and an actual owner scan per relevant visit. Existing paired analysis can scan the part and allocate namespace/path/signature projections and temporary models. These are real analysis and allocation costs, with no free metadata, Source credit, quota increase or measured linear-work claim. Keep paired exclusions until actual fixed/X2 results decide necessity or equivalence. The future bounded batch retains all existing 26 selected functions and their individual rows. Any new helper/root/coverage test is separately authorized and never retrospectively called Base RED. No product, helper, observer, X2, API, strict-gate or approval outcome follows this read-only reconciliation.

Current E9/E9b refusal literals at integration_test.rs:36148-36149 conflict with this feature's already intended text-box range success. A7 now states the ownership explicitly. Preserve them in the private prototype and report actual semantic deltas after a real fix. F372 changes only callback-owner literals and cannot resolve this separate F338 expectation debt. Final full aggregate success requires the exact justified F338 change and complete assertions, with copied-field refusals and all other rows preserved. Plan remains draft and all final riders remain pending.


## INT bounded observer and restoration reconciliation

The complete X2 packet824 manifest6388f6e1 proves one actual compiled public kill: six same-part body/header/footer alias cases and the known-plus-opaque control fail when paired exclusion is removed. Original37actual objects remain unchanged by that variant. The first restored attempt has exact source but fresh:true stale variant executables and is invalid restored-source evidence. Preserve that failure. A separately authorized mtime-only touch produces fresh:false normal library and both test artifacts before runtime. Restoration2packet428 manifest3ab01864 has49waited zero-exit children and all24selected positive functions pass. INT authenticated every member and the actual regenerated binding. Keep the paired extension. No aggregate GREEN or full design approval follows.

The causal64packet1c936964 proves the two B11 simple-field caches and public visible text already exist before rendering and remain after rendering and reopening. The historical saved-main observer uses lower CT_P.text, which excludes simple-field display. Actual independent bounded observer contract pass1 report9f4d91ea records zero defects, zero smells and zero nitpicks. INT read it completely and adopts only the proposed one-call replacement by existing accepted_text in the same direct-body paragraph domain. All37expected objects, fixtures, field/cache/marker observations, ordering, filtering, joins and JSON fields remain exact. No extra regression group or product change is approved by this bounded ruling.

Actual implementation must demonstrate full37 equality, byte-identical35non-B11 outputs and only body empty-to-ref for the two B11 rows, with every other field exact. The accepted projection has broader wrapper/revision behavior than text, so any further delta returns for separate investigation without repinning. This correction is authorized in the private prototype only. Formal current-prefix reconciliation, complete contract, all acceptance criteria, intended E9/E9b changes, F372 inherited callback reconciliation, mutations, strict gates, HLD and final union remain pending. The sole plan remains draft.
