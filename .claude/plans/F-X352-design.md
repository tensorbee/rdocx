# F-X352, Render nested template ranges with an empty inner array

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: F-X339, F-X405
**Test gate**: regression

The current design selects the F-X405 and F-X339 composition below.
The historical investigations retain their original source and outcome
attributions. The paired F-X352 replay identifies the later generated
Header scope gap on the now-integrated F-X339 product.

## Problem

Independent F339 contract pass1 G10c reports document fragment main body is empty on both Base and the rejected F339 revision1 composition, unchanged input. The outer range contains only an inner range, data groups A/items[] and B/items[b1]. G10d adds outer group.name content and renders3 with A/B/b1. G10e adds notes and has a separate F339 scope-policy outcome. Preserve these exact attributions. None is a new current-source F352 execution or a successful repaired case.

An evaluated empty iteration is a normal template result. It must contribute no blocks or scalars, while another outer iteration still contributes its actual inner content. Do not convert an internal empty-fragment assumption into an error for a valid evaluated template, insert dummy visible content, drop later nonempty items or weaken malformed input validation.

## Spec reference

- HLD14 F-X352 and Q-S961-INT-64, nested empty inner range, all routes, body/row/cell and malformed-template control.
- HLD10 Native template grammar around2908-2948, lexical scope, zero iterations, checked owners, counts, formatter context and staged publication.
- HLD04 versioned template fragment publication around2230-2254, actual copied identity/part ownership and single candidate commit.
- .claude/plans/F-X339-design.md approved provider contract, A6/A15/A17/A19/A20/A21, common structural drain, actual note allocation and per-reference context, and retained originals and orphans.
- .claude/reviews/F-X339-design-contract-pass-1.md:78-85 and219, retained G10c/d/e observation provenance and registered outside finding.

## Dependency readiness

The direct dependencies are F-X405 and F-X339. F-X405 is done and
`fbb9e039c` is an actual sprint ancestor. Its generated Body and
nested-empty component passes the Main G10c control in both group
orders. The historical G10c refusal still describes the old Base.
For A1 on the whole-story predecessor, rerun F-X405's passing control.
A new refusal requires an actual regression on the composed source.

F-X339 integrated as `b2d75f5c83d25e4c7136600240da865a604a35f0`.
Its local dependency checkpoint is
`077985082ccb6f79ef68ebd9112f1c78b67abbd4`. Both actual providers
are done. The integrated crate sources and Cargo lock match the
reviewed F-X339 product compiled from `d1df465ce`. Its per-reference
scope, physical owner join and late drain govern this consumer.
The preclaim observation below used that exact provider product
and requires a claim-Base replay with the newly recorded checkpoint.

## Historical source trace and evidence limits

At the historical read pin, template.rs:1961-2042 skips a Repeat only when source_range itself is empty or an immediate copy vector is empty. A copy containing a nested Repeat with zero emitted iterations need not have an empty execution vector. The importer is called before that nested replay finishes. These facts identify a candidate mismatch, not a proven current failing call stack.

Native document.rs:16179 and16238 require a first direct main-body item in the byte and scoped authoritative fragment producers. The omitted-fragment path at41499 makes the same assumption. General fragment callers can legitimately require nonempty input, so removing those checks globally is not authorized. An actual scoped/no-scope trace must identify which call first mistakes a semantically empty evaluated result for malformed input, including any omission/preparation stage, before choosing the narrow repair.

The original deleted G carrier is not recovered. The F339 record retains the historical 49-observation attribution and the G10c/d/e descriptions. Current availability of its private observations is a separate custody question. At initial drafting no library, compiler or target had been used. The current ordinary-body characterization below now identifies its scoped post-replay extractor. The S96.2 boundary below records the installed F-X405 callable. The new later related-owner failure was reproduced against the F-X339 product in the paired replay below.

## Current approach

Use F-X405's existing byte and scoped post-replay payload and
retained-contribution checks. Preserve row and cell minima, section
properties, retained gaps, accounting and error order. Keep real
allocations and the established F-X339 retained and orphan note
rules when an evaluated inner range emits no Body block. An emitted
empty scalar retains its formatter event.

An outer import can publish a related Header or Footer that a later
inner import selects as its complete owner. After the existing
checked transport and Source handback, select only actual fresh
whole-related tuples from the current import. Match the kind, source
and destination part names and both whole-owner slots. Keep the
physical origin and ordered, actually remapped Note and Comment
occurrences alongside the installed package and Source identities.
Equivalent reused companions follow their established path.

Register the operation-local copied owner in the existing Native
import and routing code after owner, dependency and lexical checks.
A later decode accepts it only through the checked complete owner,
exact retained package and Source pair and ordered occurrence join.
A separate byte-equal image supplies no owner identity. Preserve the
existing first error when copied metadata allocation also fails.
Formatter locations resolve to the original physical paragraph.
A successful saved reopen identifies the real generated section
relationships, Header and Footer parts and note references.

The product edits are in `crates/rdocx/src/field.rs` and
`crates/rdocx/src/template.rs`. Keep the public API and current
copy/work allowance. Existing fragment reader and general admission
behavior stay intact. The existing integration and regression
entrypoints carry the local cases.

## Historical approach before F-X405

The original empty-result repair stays in existing template.rs/document.rs and the existing regression entrypoint. Q460 additionally selects the exact shared current Body model and nine existing files listed below. A narrowly necessary existing field.rs importer adaptation must be identified and added to the exact approved checklist before implementation. Q460 explicitly adds public CT_Body storage, with the source-compatibility consequence below. No new module, file, crate, trait, generic, feature or quota.

Represent zero emitted content through the existing evaluated block/copy data and checked owner correspondence. Do not infer semantic emptiness from raw XML length, whitespace, an absent first paragraph alone, a missing package part or an error string. A nested execution vector with an empty Repeat is not itself a malformed program. Preserve the actual lexical scope and sibling order when deciding what it emits.

The preferred narrow fix skips the particular fragment import/publication only after validated execution proves that this selected copy emits no actual block or retained content. Preserve relevant candidate bookkeeping and actual already-created companion allocations under F339. An empty selected child does not suppress an outer sibling scalar, a later nonempty outer iteration or a retained note callback. Do not rerun user callbacks while probing emptiness. An emitted scalar whose value is empty still follows its existing count/formatter contract, rather than becoming a zero-iteration omission.

Unknown/preserved XML, nonempty wrapper metadata, an actual section boundary, shape relationships and related physical owners are not empty merely because visible text is empty. Their existing retained-source publication path remains. Keep a section-inclusive operation's required section and existing zero-row/zero-cell behavior. Never silently manufacture invalid empty tables/rows/cells or drop a containing table to avoid an internal error. Prototype must pin the actual existing direct-empty-loop placement policy and apply it consistently to the nested equivalent before approval.

If the first failing path truly requires carrying a validated empty body through a helper, add a narrow private actual-template boundary to that existing helper and both byte/scoped callers, with explicit genuine malformed/source controls. Do not add a bool that merely disables validation, an error-catching fallback or a forwarding wrapper. The actual callable private signature and exact validation/side-effect point remain unresolved until the required trace. This draft cannot be approved by selecting this alternative in prose alone.

Retain operation-bound actual Source and F362 inventory qualification through a skipped or empty selection. Do not call source_part again to manufacture Original input, clear sticky refusal, mint copy credit for a non-copy or suppress charges for actual nonempty emissions. No allowance increase or blanket Field exemption. Every real companion/body copy still has its normal allocation and provenance.

## Consumer map

| Consumer | Existing surface/owner | Required evidence |
|---|---|---|
| Native versioned | render_template_versioned(data,1) and its shared replay | Minimal nested body,0/1/many and sibling order |
| Native legacy/loop-only | Existing render_template and admitted loop-only final-section route | Same admitted nested output/count, no grammar expansion |
| Formatter | Existing render_template_with_formatter | Existing mutable carrier, exact emitted count/location/order, no callback for skipped iteration |
| Physical nested owners | Body, existing row/cell programs and admitted checked text boxes/related programs | Use actual existing owner hierarchy and direct-zero equivalent policy, no cross-owner markers |
| Note/story allocation | Actual F339 trace/context/drain and retained-note policy | No lost late/orphan contexts or duplicate allocations |
| Python | Existing Document.render_template(data,grammar_version=...) | Final same Native semantics and atomic publication |
| CLI/WASM | No template entrypoint introduced | No new exposure |

## Behavior contracts and evidence

| Contract | Required result | Evidence status |
|---|---|---|
| Mixed empty/nonempty | A/items[], B/items[b1] yields only b1, count1 in the minimal scalar-only inner fixture | Historical G10c refused. Integrated F-X405 control passed both orders |
| Outer content | Outer group.name plus same inner fixture yields A/B/b1, count3 | Historical G10d success retained. Provider outer-content control passed |
| All/outer empty | No inner output and zero scalar count, retain existing valid document/section envelope | Provider cardinality and existing required-cell policy passed. Composed cases pending |
| Empty scalar versus empty loop | Emitted empty scalar counted/formatted, skipped iteration not counted | Provider present-empty delivery, refusal and retry passed. Composed callback proof pending |
| Companion retention | Keep actual F339 normal notes and contexts if a Header or Body contribution disappears under its policy | Private mixed and all-empty copy routes passed. Integrated replay remains due |
| Malformed/refusal | Bad markers, wrong types, missing active path and source mismatch keep named atomic refusal | Private old-error and copied-metadata refusal controls passed. Integrated replay remains due |

## Acceptance criteria

A1 Preserve the historical G10c refusal at its original epoch.
On the composed Base run the passing F-X405 control with empty then
nonempty groups and the reverse order. Require only b1, count one,
no active markers and a matching independent reopen. Record any
new refusal at its actual reached boundary.

A2 Zero outer items, one empty inner, all empty inners, empty between two nonempty siblings, and0/1/3inner items preserve order and exact counts. An empty-valued emitted inner scalar still counts and reaches the formatter, distinctly from zero inner items. No dummy paragraph/text is inserted solely to appease a fragment helper.

A3 Retain G10d outer scalar and a plain outer paragraph control. Outer A/B scalars remain even when their inner loop is empty, exact count3 for the declared fixture. A parent with retained opaque content, a valid section boundary or a shape/reference-only owner must not be classified empty based on visible text.

A4 Existing versioned/legacy/formatter and admitted loop-only routes, body nested loops and checked row/cell programs. Pin the actual existing direct-empty-loop row/cell policy, then compare nested equivalent output and valid physical placement. Crossed markers/owners remain refused. Header/footer/text-box combinations are included only through their existing approved discovery, never a blanket new owner promise.

A5 Formatter payload/path/occurrence/location and count agree with emitted original scalar order. No callback for a skipped inner iteration, exactly one for a present empty scalar, and active missing-path/callback error preserves the original candidate/package/live handles. No dry-run callback and later replay duplication.

A6 Actual F339 composition with normal footnote/endnote references, retained originals/intermediates and actual late story allocations. Every real note context is bound once, existing retained/orphan callback policy survives. G10e's F339 repair remains its own evidence. Empty body logic must neither garbage-collect notes nor create companion copies for nonexistent content. Pin actual counts after approved provider trace, no invented old numbers.

A7 Malformed missing/extra/end markers, crossed owners, wrong array/scalar values and an active missing key retain their existing named errors and unchanged source. A deliberately malformed absent body/source is not accepted as an empty result. Whitespace/foreign raw bytes and invalid owner correspondence are not authorization to bypass validation.

A8 Scoped/unscoped actual execution paths, known Field Source, generated/raw/foreign/sticky controls and mixed empty/nonempty copies preserve existing authority and work. Only avoided production avoids work. No granted credit or fresh admission for skipped copies, real copies still pay and produce exact actual output.

A9 Repeat independent render from a fresh source, retry after refusal and fresh/save/reopened physical owners. No operation-local emptiness flag/context leaks. Python's actual binding is final integrated evidence, no native application/schema acceptance inferred merely from parsing. Current unrelated F329/F331/F339 expected vectors stay their approved values.

## Test matrix

| Combination | Wrong implementation rejected | Proving rows |
|---|---|---|
| Empty first/middle/last versus later nonempty | Stop after first empty or remove whole outer loop | A1/A2 |
| Outer scalar/plain/opaque/section/reference-only content | Visible-text or first-paragraph emptiness guess | A3 |
| Nested body/row/cell and direct-zero equivalents | Body-only or invalid empty container fix | A4 |
| Empty scalar, zero loop, active missing and formatter failure | Suppressed callback/count or dry-run user callback | A2/A5/A7 |
| Notes and late copied stories | Lost contexts, wrong credits, manufactured Original input | A6/A8 |
| Copied related owner and metadata reservation | Detached or mismatched owner passes, or supplemental allocation failure overrides an existing error | A6/A7/A8/A9 |
| Fresh/reopen/retry/three routes | State leak or route-local workaround | A4/A9 |

## Test plan

Pin the actual approved F-X339 and integrated F-X405 sources.
Use the shared target under the current sprint job limit with a
distinct build fingerprint. Retain the compiled source identity,
executable, exact matched counts and saved, reopened, formatter
and refusal outcomes.

Run `fx405_nested_empty_body_keeps_later_copy` in the existing
regression entrypoint as a passing claim-Base provider control.
Copy only the public fixture for
`fx352_late_header_notes_follow_nonempty_inner_copies` into the
existing `integration_test.rs` on the actual claimed Base. Across
legacy, grammar 1 and formatter and both group orders, require the
actual checked-grammar-owner refusal, equal caller ZIP bytes and
physical paragraph observations, and zero callbacks. The test then
fails its required success assertion. Record the exact first error.
Repeat the same assertion on the changed source. GREEN retains
both emitted inner values, the two generated Header targets, exact
notes and count, saved/reopened output and original callbacks.
A missing helper, compiler error or different earlier refusal
cannot establish this RED.

Keep the inherited empty-result discriminators around premature
skip, later nonempty siblings, scalar callback, malformed/source
refusal, retained section and opaque payload, orphan scope and real
copy accounting. Reuse applicable provider evidence where source
and reached operation are unchanged. For the new owner path, bypass
the exact package/Source join and exercise the resulting
detached-image difference. Exercise metadata allocation alone and
alongside an existing grammar-owner refusal. Verify old-error
priority for the pair, the actual new refusal in isolation, zero
callbacks, byte and held-location stability, and success on retry.
Keep exact mutation and restored-source receipts for affected work.

The local gate includes A1 through A9, all of A6, the applicable
provider controls, fmt, strict affected Clippy, prose, adapters and
independent microscope. It keeps ordinary note/endnote and opaque
comment composition, same-owner and refusal routes, and the mixed
and all-empty late related cases. The final integrated gate retains
workspace, installed Python and applicable CLI, Word, schema, hash,
risk and required compatibility observations.

## HLD impact

- `docs/hld/04-opc-and-packaging.md` records the fresh related copy
  tuple, exact installed package and Source handback, remapped
  physical occurrence order and existing first-error boundary.
- `docs/hld/10-bindings-spec.md` records the valid empty result,
  original formatter locations, retained real note allocations and
  final related relationship behavior in mixed and all-empty cases.
- `docs/hld/14-development-backlog.md` records the F-X405 provider
  boundary and the F-X339 composition, opaque comment and generated
  related-owner retention.

The Q460 Body storage, downstream literals and standalone accounting
material below records the provider investigation and the adopted
F-X405 allocation of work. F-X352 consumes that provider behavior.

## Risk routing

Grammar and collection checks cover zero, one and many, both group
orders, direct-zero placement and all established Native routes.
Physical OOXML checks retain qualified section, opaque and
reference-only payload, and distinguish the actual copied related
part from a byte-equal detached part. The existing operation owns
all Source, lexical scope and copy work. Check retry, held inputs,
reopen, old errors and unchanged real allowance. F-X352 uses the
existing public types and entrypoints. Its final integrated union
retains the applicable binding, schema, Word and API checks.

## Hash harness

Expected unchanged because the generator does not render these nested templates, subject to actual source search at implementation. No new hash execution or per-story whole qualification is claimed. Never re-record49baseline. Any unexplained actual final delta blocks acceptance.

## Implementation checklist

- [x] Authenticate the completed integrated F-X339 provider and F-X405 ancestry, verify the selected scope on that source, and complete independent review and approval of this sole draft.
- [x] Claim through the normal workflow. Repeat the F-X405 passing Base control and exact later generated Header semantic RED, preserving claim-Base source and actual result evidence.
- [x] Implement the existing field and template routing changes, cover A1 through A9 including all of A6 LOCAL, and confirm the saved/reopened, refusal, restored mutation and provider controls.
- [x] Update HLD04, HLD10 and HLD14. Run scoped checks and independent microscope to zero defects, smells and nitpicks before normal prepare and integration.
- [ ] Complete final integrated qualification and delivery records.

## Contract closure

F-X405 supplies the scoped and byte post-replay extraction boundary,
direct-zero placement and metadata behavior. The approved F-X339
contract supplies the original, copied and retained note policy.
The exact preclaim paired replay below demonstrates the generated
Header boundary and selected correction. Both actual providers
have reached their local dependency checkpoints. The actual
claim-Base replay and all local and final gates retain their
ordinary requirements.

## Open questions

| ID | Scope | Recommendation/status |
|---|---|---|
| Q-F352-1 | Empty result representation | F-X405's existing validated extraction supplies the empty result and retained payload policy |
| Q-F352-2 | General fragment nonempty guard | Preserve the existing general admission boundary |
| Q-F352-3 | Rows, cells and companions | Preserve F-X405 direct-zero placement and all F-X339 retained contexts. Requalify the exact combined provider after integration |
| Q-F352-4 | Evidence | Retain original G10c/d/e attributions, run the passing Main control and the composed generated Header RED on the actual claim Base |

The subsequent historical sections retain the contemporary proposals,
rulings, evidence and limits of their respective source snapshots.


## New actual current-worker reproduction, no provider completion

F338formal worker on originald106Base plus its exact coordinate repair supplies a new reached reproduction, remaining1packet495/43420b70, HNDe9ec391e. Root fully read and authenticated all495members. Boxed v1has actualDocument.from_bytes, qualified owner1/originalsnapshots8, five exact marker paragraphs and groups firstitems[] thenitems[b1]. Desiredb1/count1instead refuses document fragment main body is empty. Ordinary body v1/legacy observations independently give the same error. Boxedlegacy/formatter remain unreached. This is that worker's actual artifact, not a fresh canonical/provider-Base execution or an instrumented choice among three same-string sites.

The registered F352boundary now blocks F338A3without a waiver. F338preserves its dirty carried branch/target and releases Native source scheduling. This evidence does not approve F339orF352, remove F352's provider edge, permit a general nonempty-guard removal or infer every new field/related-owner state. F339still must not depend on F352. Its scope/drain and all transitive actual provider gates remain required before this design can be independently closed and implemented. New evidence narrows the future trace, with original failure artifacts and every desired success retained.


## Current ordinary-body characterization

Root read the normal static boundary packet and independently reviewed source-only characterization before execution. A fresh literal HEAD2e9bbe80838a1dde35ec82f78f3187d45359286f archive and its exclusive target supply5567 authenticated inputs. Only three additive existing Native test-module bodies and cfgtest leaf/caller labels are added. General guards and actual returned errors are unchanged. Source11 manifestbc16dcdce03acdba3d86be318f337c157123c148a29ec2d8638eebb86c0daaf3 and runtime22 manifest7fd6b2e55d645f399030cd3634680a93f2b50306de5bb13172e741daf97bd891 are retained under `.claude/scratch/F-X352-current-boundary-source-prep-20261121` and `.claude/scratch/F-X352-current-boundary-run-20261121`. Different-agent source and runtime assessments each report0defects0smells0nitpicks.

Native all-targets check21446/afd8f2 and own LIB compile13652/29ccd3 actually exit0 with zero warnings/errors. Saved executable88e476d76b07ad81554df8f41be56ebcc2f08e06628260414958f33d775bcbbbd4 is authenticated. Each of three actual catalogue names occurs once and runs once, with actual exits101,0,0. No compiler/setup failure is counted as semantic RED. All5567 source bytes/modes/membership match after execution.

The desired nested first-empty/later-nonempty fixture reaches the scoped first-item empty error, then the matching post-replay extraction caller label, then public Err. Its held model/package assertions pass before the desired count1 success expectation panics. This establishes a genuine current-Base semantic RED at the scoped post-recursive-copy extraction. It does not reach the desired b1 text/publication/save tails, identify every earlier helper call as failing or prove byte/glossary failures generally unreachable. The two separate controls pass: outer content returns3 and exact A/B/b1, while direct-zero returns0 and save/reopen observes an empty paragraph-text vector. That vector is a bounded observation, not a universal body/row/cell assertion.

This advances the earliest-helper evidence only. No repaired result, producer-born retained body/section/root/gap/opaque witness, optional callable, provider completion, formal design approval or full F352 gate follows. The old G10c/d/e and F338 observations retain their original epochs. Complete byte/scoped publication correspondence, actual direct-zero row/cell, formatter/malformed/Source/companion controls and final integrated qualification remain required.


## Qualified Body metadata loss, Q-S961-INT-460

INT registers this S96.1 remediation substory under existing F352 A3 and its actual owner-retention contract. Actual source-preserving test runtime22manifest8cf6d38b1f505d974c8a53993cf89c10a363b482638e0ce832cc1248a2cfa4f1 supplies the new S2 result on unchanged current production. Real package/open and qualified physical owner premises pass, including original Continuous paragraph section and nondefault final geometry. Public render actually returns Ok1. Exact texts empty/empty/b1, final geometry13001/17003, three Paragraph Items plus final PreservedNode, paragraph-section positions0/1 and direct section3 assertions pass. The next qualified metadata assertion at prepared Native59282 fails: root keep attribute R survives, but Body keep attribute B in namespace urn:f352:keep is absent. This is a successful-render owner-metadata loss, not the existing empty-fragment error or a compiler/setup failure. Post-render typed Continuous checks and save/reopen remain unreached.

Adopt the INT recommendation without another question: identify the FIRST actual publication that loses the Body attribute, then preserve the actual qualified current owner/source metadata through every reached publication needed by this route. Keep the shared physical owner, namespace and Source/copy policy, actual valid sections, existing malformed/correspondence refusals and all original assertions. Do not restore metadata by blind old-byte graft, copied output comparison, synthetic generated shell or a template-only competing serializer. Do not claim a particular writer as cause before source-backed or reached evidence. If the real correction needs broader current model/serializer scope, extend the exact approved file/HLD list and review it before coding. General imported-XML validation, schema acceptance and new supported shapes are not implied by this preservation finding.

Retain S2 as the genuine current-Base metadata RED. Require future fixed successful output and one actual save/reopen to preserve qualified root/body metadata, section ownership/type/geometry, text/count and held original inputs. Keep S1's separately reached scoped post-replay empty-body RED. C actually opens and then refuses with the existing whole-range importer direct-item-correspondence error, with held model/package assertions passing. Its exit0 is observational completion, never repaired GREEN or proof that Document opening rejected it. Its exact section-disposition policy remains separate from the metadata repair. Independent actual-outcome assessment is pending. No repair, source grant, provider completion, formal status change or final acceptance follows from registration. NextQ461unused.


## Q460 shared current Body repair selection, 2026-11-21

Root fully read the complete supporting144-line DESIGN and HND at `.claude/scratch/F-X352-q460-shared-owner-metadata-design-20261121`. Adopt its shared-owner recommendation under the standing user ruling. The packet is supporting design evidence, not another sole plan. The actual diagnostic runtime17manifestf4f3d5fd and independent runtime pass1 zero findings establish omission in shared complete frame/model output before the later installation, without a universal first-cause claim. Original S2 remains semantic RED and the separately reached C/S1 refusals remain distinct.

Select finite actual main-document w:body capture. Add prospective `#[doc(hidden)] pub root_attributes: Option<Vec<u8>>` to CT_Body. The representation is the existing opaque attribute record, extended for this owner to retain actual local namespace declarations even when no nonnamespace attribute exists. None means no captured main Body metadata. New/default/root-unavailable/body-like-wrapper callers use None. Actual current Body clones and rich merge-record construction preserve their actual owner record. Do not transplant main Body metadata onto docPartBody or txbxContent wrappers. Existing wrapper/source behavior is retained and tested. No generalized body-like-root feature or drawing product edit is selected.

This is explicitly source-breaking for exhaustive downstream Rust literals and patterns. doc(hidden) does not make it private or compatibility-neutral. Migrate every actual workspace construction/pattern in the supporting inventory, retain complete compare/swap/rollback state and document downstream `root_attributes: None` or actual-owner propagation. Final three-host SemVer union and F321 must include this public source break before version selection. No version or release action is authorized here.

Select the existing opaque-root capture interpretation and validation policy at this newly represented Body opening. Decode and resolve captured qualified attributes, reject duplicate expanded names and preserve actual required/local namespace meaning. Apply it only to the actual Start/Empty main-document Body metadata being modeled, not to unrelated imported descendants or wrapper roots. This deliberately adds a possible opening error boundary where those Body attributes were previously ignored. Do not silently swallow Err as None or substitute guessed raw fallback. Record exact errors and ordering on real previously accepted malformed/duplicate attribute controls before claiming compatibility. Successful ordinary Start/Empty, declaration-only, aliased/foreign/default, escaped-value, xml/unqualified and QName-valued controls must preserve expanded identity across full/frame/model Source/per-item/standalone/save-reopen paths. Final API/HLD disclosure must state this boundary. This selection is preservation plus a named root-capture interpretation, not a general imported-XML validation project.

Existing-file scope is exactly: crates/rdocx-oxml/src/document.rs, crates/rdocx-oxml/src/text.rs, crates/rdocx/src/document.rs, crates/rdocx/src/field.rs, crates/rdocx-oxml/src/glossary.rs, crates/rdocx/src/comparison.rs, crates/rdocx-layout/src/table.rs, crates/rdocx/tests/integration_test.rs and crates/rdocx/tests/regression_test.rs. The supporting DESIGN parser/writer/frame/cache/readback/literal inventory and all discriminators form the work list. No template.rs production change is earned by Q460 metadata alone. No new file/module/type/trait/generic/feature is selected.

The actual physical Body capture must contribute its exact escaped attribute/framing/local declaration bytes to the existing producer-specific admission census before allocation. Reuse existing sizing/pooling work in that same traversal. Declaration-only records cannot be charged zero. Add no extra input scan, Field/raw owner, allowance, quota, grant, renewed association or generated Original enrollment. Debug clone records actual copied metadata bytes. Full/frame/standalone/per-item writers use the same actual current owner and namespace merge policy, with real scope restoration and unchanged child/section order. Native equality, opening-proof/cache eligibility and readback commit/rollback include that actual field. Equal bytes never renew provenance.

Independent contract assessment of these concrete choices precedes a separate bounded source-feasibility lease. Source readiness additionally requires actual capture-census integration, namespace/owner/cost discriminators and unchanged old tests/values. Require original S2 successful render with all old assertions, both typed Continuous sections and actual save/reopen qualified R/B retention. C keeps its actual correspondence refusal and S1 keeps its independent empty-body RED until its own repair. No provider completion, formal status change, SourceReady, F362 fourth terminal or funding, hard202, broad qualification or final acceptance follows. F362 must derive its future Body semantic prefix from the actual reviewed shared policy, not this prospective declaration alone.


## Finite glossary owner handoff, Q-S961-INT-463

INT registers Q460 contractpass1 D1 at supporting DESIGN58/68/92 and this plan191: public CT_DocPart.body may receive an actual parsed main Body clone carrying Some root_attributes. Existing serialize_doc_part_body assumes the literal bare w:body prefix and fixed8 content start. Parser-side None on glossary roots cannot prevent this valid later public assignment. This is a prospective contract omission, not an executed glossary regression.

Adopt the recommendation: preserve actual docPartBody wrapper/source metadata authority and publish the assigned current Body's actual content/section through a substantive shared wrapper-independent core. Do not transplant main Body metadata onto the glossary wrapper, refuse the valid assignment through incidental MissingElement, serialize a temporary cloned Body, graft an old byte prefix or rely on fixed8 offsets. Main-document Body writers still emit their actual main root metadata. Glossary publishing retains actual children/section/order, map/event spans, error and work schedule under its existing wrapper authority. This is finite handoff work in the already listed glossary.rs/document.rs, not generalized glossary capture or drawing scope.

The exact substantive private callable and actual source/event/lifetime/cost handoff must be specified and independently assessed before source preparation. Add a genuine public CT_DocPart::from_body_xml entry plus parsed main Body assignment and CT_GlossaryDocument::to_xml discriminator, current metadata mutation/held originals, required section/children, actual qualified wrapper metadata and save/reparse controls, alongside existing None-origin glossary behavior. Preserve all old tests/values. Separate read-only normal contract remediation follows the ended audit, then independent pass2. No source lease, repaired result, formal status change or provider/final credit. NextQ464unused.


## Selected Q463 exact wrapper handoff contract

Root fully read HND, complete CALLABLE-CONTRACT/AMENDMENT/PINS and authenticated all4members of manifest9e634cc5. Independent Ruby contractpass1 zero defects/smells/nitpicks is fully read and adopted. Select the following exact prospective callable and policy for private source feasibility, retaining formal draft status and all broader Q460 obligations. Source/API availability is not claimed. The previous historical proposal provenance stays in its supporting packet.

## Selected finite wrapper handoff contract

All signatures and changes below are selected prospective source requirements, not existing canonical APIs. Frozen source citations refer to the actual Q460 diagnostic5567 epoch authenticated in PINS. No function has been implemented or executed by this packet.

### Substantive shared core, two actual callers

Add this crate-visible method in existing lower document.rs:

```rust
impl CT_Body {
    pub(crate) fn write_contents_marked<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        mode: PartWrite,
        mark: &mut dyn FnMut(&Writer<W>),
        work: Option<&mut crate::text::WordOperationWork>,
    ) -> Result<()>;
}
```

The actual new method contains the MOVED substantive loop from document.rs14102-14115: initial mark(writer), then Whole-mode current content in encounter order via write_body_content and a mark after each child, then the actual optional sect_pr.to_xml. Frame mode performs its initial mark and section only. It emits no outer start/end, reads no root_attributes, installs no scope, clones no Body/model and registers no Source/input. Its work binding is locally mutable only to reborrow the same actual Option through child writes. No return borrow escapes.

The generic W has two existing concrete instantiations today: Writer<Vec<u8>> and Writer<NormalizedWordOutput>, used by the ordinary and tracked glossary/full Body paths. It is the same existing writer generic, not a speculative trait/extension. The existing borrowed mark callback is reused, not stored or wrapped. No new trait/type/public lifetime or callback framework is introduced.

This core does NOT call admit_word_model. The two actual outer callers each retain exactly their existing per-Body admission before their output work at the points below. It is a private implementation precondition, not a new token or flag. Existing top-level glossary validation also remains, no admission is skipped or duplicated by extraction. Source assessment must enumerate these two call roots and verify that no unrelated caller uses the core as a public validation bypass.

### Main Body wrapper stays the actual main owner

CT_Body::write_marked retains its current signature at document.rs14093 and is the first caller. It executes its old admit_word_model(WordOwner::Body(self)) first. It then uses Q460's selected actual main Body start/metadata policy, writes that real start, installs only that actual start's emitted scope, invokes write_contents_marked with the SAME writer/mode/mark/work, then writes its matching actual closing QName. Existing RAII scope restoration spans children/section/end and every Result exit. It does not install prospective main declarations before writing the start.

Initial mark remains after the real outer start. Each child mark and Frame/Whole section boundary remains exactly where current frame callers expect. Main full/frame/model Source and standalone/per-item policy keep Q460's actual root metadata. No main root error or interpretation boundary is moved by this extraction. Current to_xml and actual document callers keep their public signatures and common owner path. Sources: document.rs14085-14124,14577,14615 and the selected sole Q460 appendix.

### Actual glossary caller and owner authority

serialize_doc_part_body keeps its existing private signature at glossary.rs2033:

```rust
fn serialize_doc_part_body(
    body: &CT_Body,
    source: &[u8],
    work: Option<&mut crate::text::WordOperationWork>,
) -> Result<GlossaryXml>;
```

Only CT_DocPart::to_xml_in supplies this call at glossary.rs454, using its actual current body and actual private body_xml. That wrapper comes from real parse_doc_part or replace_body_content_xml, not an unrelated main/header lookup. CT_DocPart.body is public, so it may now hold a real main Body clone with Some(root_attributes). No predicate that it was glossary-parsed is assumed.

Main-root metadata remains stored in that value and continues participating in its Clone/PartialEq/resource state. In this wrapper context it is NOT interpreted, copied onto docPartBody, cleared on the model or used to install namespaces. The actual docPartBody wrapper remains authoritative. Saving/reparsing a glossary therefore restores None for its parsed Body metadata while retaining its own wrapper metadata and actual children/section. This finite owner projection is explicit, not a promise every CT_Body field round-trips through every root kind.

Exact old/new sequence:

1. Keep raw_root_binding_scope(source,false) FIRST, at glossary.rs2037, including its existing actual wrapper/parent scope and error. No main Body merge/scope helper runs here.
2. Keep tracked selection and, when Some(work), the existing template_word_record_output lease at2039-2042. The lease borrows that same actual mutable work. Ordinary mode keeps Writer<Vec<u8>>.
3. At the former inner Body admission point call the existing body.validate_resource_limits() once. It is the same weighted-owner and table-depth admission over the ACTUAL assigned value. This guard is not a metadata-byte ledger. New Body record bytes are accounted by the actual matched physical capture census before capture, actual debug clone byte observation and actual output work where performed, without a new model byte quota or Original enrollment. Do not parse/emit that value's main root record as a glossary root, create a temporary None clone or register it as Original input.
4. Call body.write_contents_marked with Whole and the existing no-op mark. Tracked mode passes the same lease.work, ordinary mode None. No fake Body root is written. Actual children, opaque bytes and final section use the existing write_body_content/section functions under the unchanged glossary source scope.
5. Keep actual into_word_parts and explicit lease drop at the same successful extraction point. A content error unwinds writer/lease/scope in the same lexical order. Do not clone/release/reacquire a work or source context to satisfy borrowing.
6. Only AFTER contents succeed and the lease is dropped, call the EXISTING expanded_root_wrapper(source), previously at2066. This preserves the old ordering of wrapper expansion/name errors behind actual content/refusal work. Its actual Start/Empty-root expansion and QName policy are unchanged, with no additional parse or generic new capture.
7. Build the same GlossaryXml::generated(root_start,tracked), call EXISTING append_slice(&contents,0..contents.bytes.len()), then append the same generated root_end. The range is the COMPLETE actual contents, not a fixed prefix offset, search, strip or guessed wrapper span. Retain append_slice's map slice/check, event containment/clone and byte-copy behavior. No new map API is needed.

The source-derived wrapper expansion is the existing actual docPartBody owner's publication policy. It is not grafting an old MAIN Body prefix or choosing metadata from equal unrelated bytes. raw_root_binding_scope and expanded_root_wrapper remain at their existing sites, each once. Existing parsing already closes Body raw descendants with their actual owner bindings, e.g. document.rs13956/14017, so do not repair relocated child namespaces by transplanting all main-root declarations. Their actual namespace/Source transport policy remains and must be tested.

### Maps, events and lifetimes

Existing types remain GlossaryXml { bytes, source_map, events }, NormalizedWordOutput and TemplateWordWriterLease. template_word_record_output at text.rs4727 borrows &mut WordOperationWork and returns its existing output plus lease. write_contents_marked borrows self/writer/mark/work only for the synchronous call. Model/storage never enters the lease or output as a new strong graph, and no borrowed reference escapes through GlossaryXml.

Wrapperless child/section bytes occupy0..N in their actual output. Word event encoded ranges and the actual Source map use those coordinates. Let H be the actual expanded wrapper-start length. Existing append_slice moves a contained event[a,b) to[H+a,H+b) and slices actual map0..N before extension. This is the same final child positioning as the old temporary offset8, followed by subtraction8 and additionH. The output wrapper start/end retain existing generated-map classification and the current wrapper's declarations/attributes.

Keep the complete-range map validation/event containment rather than silently dropping it via another append API. Actual Source/map or payload/refusal errors retain their reached point. No original key, initial_delivery, Field current activation, source map origin or permission is fabricated from this coordinate equation. No new Source output is constructed by the core. Existing glossary edit recipes still own final copying/publication.

### Actual work and intentional temporary-production delta

Every real child/section write, Body resource check, existing scope, lease, actual map/event slice and final wrapper composition remains. The discarded bare <w:body> and </w:body> intermediate writes are genuinely removed. The old literal pair contributed17 temporary bytes before slicing, but the new algorithm NEVER uses that constant. Its output starts at real contents offset0.

Do not issue a phantom debit, cancel/refund earlier work, enlarge allowance, manufacture input or claim cost neutrality. NormalizedWordOutput::write at text.rs3740 decides generation/prepaid/retained work from actual state. Its field_only/new_field flags mean the old temporary writes cannot be assigned a universal paid-byte delta in prose. New code avoids only their actual production. Keep existing work on everything still produced and disclose any resulting resource/refusal difference with before/after real controls. No remaining budget is renewed. Untracked allocation capacity/OOM timing and tracked metadata peak may differ and require actual measurement.

This is Root's selected avoided-temporary-production policy, not permission to omit real descendants or use changed=false/equality to avoid charges. Source proof and runtime must retain first reached body/Field/map/namespace/resource errors and explicitly record the removed-write boundary. If a real source dependency on those discarded events cannot be reconciled without changing this contract, return that exact counterpath before SourceReady rather than fabricate equivalent work.

### Scope and discriminators

Only existing lower document.rs and glossary.rs gain this Q463 factor/caller change, already within the nine Q460 files. Existing test modules/entrypoints only. No drawing/template product change, public method/type, module, generic framework, quota or Source API. Q460 capture-census/declaration-only/root error policy and all other nine-file migrations remain unchanged.

Required finite tests, all unexecuted:

- Public CT_DocPart::from_body_xml plus actual parsed main Body assignment into its public body, inserted into CT_GlossaryDocument and actually to_xml/reparsed. Qualified main metadata exists before assignment, no fake private record. Require no incidental serialized-w:body MissingElement and no nested main w:body wrapper.
- A separately parsed glossary with qualified docPartBody wrapper attributes/declarations must retain that actual wrapper through the same assignment, including Start/Empty wrapper expansion. Main Body B/B2 must not be transplanted or overwrite the wrapper. Compare expanded names/values, not prefix spelling alone.
- Preserve actual children/order, raw namespace-closed descendants and optional final section with nondefault geometry/type. Metadata-only movement with no section and the real section-bearing case are distinct. No manufactured default section.
- Hold original main Body/document and glossary. Mutate actual current main metadata using another genuine captured record and use the intended current Body. Main serialization retains that current record, glossary publication ignores it only at its own wrapper, and the assigned in-memory record/held originals remain unchanged. Equality never renews origin/cache eligibility.
- Tracked and ordinary paths retain existing byte/semantic promises and real contained map/events at actual final positions. Invalid child, namespace/Source/map and real resource refusals retain first reached errors and atomic held state. No guessed counts/overflow-sized request or raised allowance.
- Existing None-origin glossary tests and all original semantic assertions remain. Main full/frame/model Source/item/standalone Q460 retention plus original S2 render/Continuous/save-reopen still required. C and S1 keep their distinct actual refusals.

No test/metadata size/allocation/source funding or repaired result has run. Independent contract assessment and separate Source lease precede implementation. Full F352/F339, Q460 capture, F362 terminal, HLD/API/SemVer/F321/formal/final gates remain open.

The finite glossary work item now includes both None initialization on its own parse and the substantive selected wrapper-independent handoff. Main-only metadata remains on the assigned in-memory value, but glossary wrapper authority ignores that field and reparse yields None without mutating the held main owner. HLD04 must distinguish current child contents from actual wrapper authority and Source/map classification. HLD10 must disclose this public value path and finite projection, alongside the main public field source break. HLD14 retains Q460/Q463 acceptance. No new file beyond the selected nine, generalized root capture or drawing/template change is earned. Actual avoided temporary production and all surviving work/errors require qualification, without phantom debit/refund.


## Q-S961-INT-490, actual Body admission cost classification

The source author identifies a factual cost statement in the selected Q463 handoff: actual CT_Body::validate_resource_limits at document.rs14082 delegates to admit_word_model1760, word_model_maxima1764 and the weighted-owner/table-depth traversal. It is not a root-metadata byte ledger. Correct the single cost claim while preserving that one existing admission at the exact old point. Keep actual Body metadata capture-census sizing before allocation, actual Vec clone byte observation and actual output charges where work occurs. No new model byte quota, synthetic Original owner, grant, refund or altered existing limit is selected. The immutable supporting contract retains its historical wording. Independent finite correction assessment and source-author acknowledgment of this canonical revision precede affected cost-proof continuation. No source, resource-neutrality or measured qualification follows.


## Q-S961-INT-492, preserve document-root error priority before Body interpretation

Root fully read independent shared-owner sourcepass1: one defect, zero smells, zero nitpicks. Register D1 at prepared lower document.rs8986/2453/14361 and SOURCE-PROOF23 in the immutable49member candidate ee741bfe. The new same-walk Body sizing path eagerly decodes Body values before unchanged document-root model interpretation. A small actual Word document with root="&rootBad;" and an Empty Body with body="&bodyBad;" formerly reaches the rootBad error first, but the candidate's new census returns bodyBad instead. This is a source-traced priority defect, not executed runtime evidence and not the selected addition of Body-opening errors.

Adopt the preservation recommendation. Keep the same physical demand census and the before-record allocation guard for every successful Body capture, without a second full input scan, writer, new quota/input/owner/grant or guessed size. A new Body value-interpretation failure must remain at its actual selected opening after prior required document-root checks. An invalid Body that cannot construct a record must not escape the sizing walk as an earlier new interpretation error, become successful unaccounted capture or cause an actual capture Err to become None/success. Preserve all previously reached whole-source/admission/resource errors and the real Body capture's own error policy. Specify a concrete narrow deferred-interpretation mechanism and its error classification/actual mandatory capture handoff before coding, rather than broadly catching arbitrary failures or suppressing resource errors. No wider compatibility/error-order boundary is selected.

Require actual simultaneous root/Body invalid-value, root-only and Body-only Start/Empty controls, preserving the original root error owner/priority and genuine Body-only error. Valid escaped/declaration-only/QName/capture-census controls and all old C/S1/S2 assertions remain. The entire original source candidate, review, all full images/diffs/protections and unexecuted tests remain immutable. Normal finite remediation proposal and independent assessment precede revised source, which receives a fresh independent source pass before any overlay. No repair/runtime/SourceReady/funding/formal/provider or final credit. NextQ493unused.


## Selected exact Q492 opening-error-order remediation mechanism

Root fully read the complete HND/106-line REMEDIATION-CONTRACT/PINS and authenticated all8reference/2output pins. Independent Model finite contractpass1 zero defects/smells/nitpicks is fully read and adopted. Select the following exact private mechanism and staged-fact/no-accepted-unaccounted-capture proof for separately prepared revision2 source. Historical supporting authoring statements remain provenance, not source/API/runtime readiness. The original49-member source and ended nonzero pass remain unchanged.

### Q492 actual opening error-order remediation contract

#### Decision and scope

Recommend a typed, call-local Body sizing disposition that defers only the new nonnamespace Body interpretation operations. Keep the old run/hyperlink census helper and all old whole-source/admission/resource behavior intact. Keep real Body capture UNCONDITIONAL at its actual Start/Empty model opening after document-root interpretation. Do not store the census error as the later Body error, propagate a broad caught error, change input/classification, or allow a deferred census to become successful unaccounted record emission.

This is supporting author design for Root selection and independent finite assessment. I authored rejected candidate49 ee741bfe and this proposal. I did not author its independent source review. The governing sole F352 isadc54d448b978f430b029fc46dbb8479a74934f12feff54fe93b174ca68480ca. All49 old packet members remain authenticated and immutable. No code, status, source lease, Rust or execution is supplied here. The broader compatibility boundary is unselected.

Aliases below are full images in `.claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121`. B is before/crates/rdocx-oxml/src/document.rs3863ab1f. C is prepared/crates/rdocx-oxml/src/document.rs16ecfd03. T is prepared/crates/rdocx-oxml/src/text.rs5d96e658. PINS gives every full path/hash. Line citations identify those immutable images, not live source.

#### Actual defect and old boundary

C8986 invokes the new Body branch of original_capture_root_attributes. Its C2453 value decode currently propagates before old admission finishes. B14350/C14433 is the actual old document-root attribute value decode. Thus `root="&rootBad;"` with `body="&bodyBad;"` wrongly reaches Body first, exactly as independent sourcepass1 D1 describes. No runtime outcome is asserted.

The required order is old qualification/namespace/capture/weighted admission and their real errors, then actual document root/opening interpretation, then new actual main Body opening interpretation, then successful child construction/install. Existing source membership/sticky/map guards before the actual scoped reader also remain in place. This proposal does not make document-root interpretation precede whole-source/resource failures that already belong to admission.

#### Exact prospective private callable and type

In existing lower document.rs only, restore original_capture_root_attributes to B2438's old three-argument signature and old implementation. Its run/hyperlink caller returns to B8954's actual call. This removes the Body flag from that original policy owner and preserves its exact old overflow/error behavior.

Add one private enum and one substantive private Body census function, not an API or transported carrier:

```rust
enum BodyCaptureCensus {
    Sized { record_bytes: usize, attribute_bytes: usize },
    DeferredInterpretation,
}

fn original_body_capture_attributes(
    start: &BytesStart<'_>,
    namespace_state: &CaptureNamespaceState,
    pool: &CaptureDeclarations,
    declarations: &[u32],
    facts: &mut Vec<u32>,
) -> WordSourceResult<BodyCaptureCensus>;
```

The function owns the actual Body-specific sizing operation from C2438, including its complete nonnamespace attribute loop, current namespace lookup, exact escaped attribute selector,22-byte record framing, declaration-only/local/referenced binding copies and checked pooled sizing. It does not construct RootAttributePlan, a record Vec, model, Source, input, owner, grant, new operation or error registry. It is neither a forwarding wrapper nor a second semantic validator.

All borrows are synchronous. The event, state, pool and local-declaration indices belong to the same actual existing capture walk. facts is its same mutable pooled-index vector. No borrow or new lifetime parameter escapes. The enum has two scalar payloads and no heap storage, error payload, Clone, public surface, token or history meaning. The existing temporary used-prefix vector is dropped on return. Namespace facts are committed only after ALL nonnamespace attributes have completed the data-interpretation phase successfully, as explained below.

#### Narrow error classification by producer operation

| Actual operation | Census disposition | Real later owner |
| --- | --- | --- |
| Event read, existing namespace declaration extraction/pooling, attribute iterator failure | Existing Err propagation | Existing qualification/capture/admission priority |
| decoded_and_normalized_value on a NONNAMESPACE Body attribute, and only that call | On its primitive Err, return Ok(DeferredInterpretation) | Actual Body RootAttributePlan::read repeats that same value interpretation and propagates its real Err |
| from_utf8 on a NONNAMESPACE Body attribute name/prefix newly needed by Body sizing | On its primitive Err, return Ok(DeferredInterpretation) | Actual Body RootAttributePlan::read must reject that name or an earlier actual Body error |
| Escaped length, checked add/framing/index arithmetic, pooled declaration sizing, capture admission or any WordSourceFailure::Resource | Propagate existing Resource Err, never DeferredInterpretation | Existing resource producer/refusal path |
| Unbound attribute namespace or duplicate expanded name | Census does not invent an early validator | Existing RootAttributePlan::read at actual Body opening |
| Actual capture_body_root_attribute_record or RootAttributePlan::read Err | Ordinary Err propagation, never None/success/deferred | Actual selected Body opening |

Classify the EXACT primitive call sites, not a broad OxmlError or WordSourceFailure match around the helper. The attribute-value decoder is an in-memory decoder over this event, not a reader I/O/resource producer. Its character/entity/encoding interpretation failures are the new early observation being deferred. Namespace values remain in the existing earlier namespace walk and are NEVER included in this deferral. Attribute iteration errors are already checked by that same namespace walk and remain real early errors.

The UTF-8 sites are included because merely deferring the named entity example would leave the analogous new nonnamespace-name interpretation path early. This is within the same selected Body capture policy, not a new validation project. No new error category is manufactured from message text. A deferred error is not recorded as resource_refused and no error payload is cached for replay.

#### Same physical walk and atomic contribution

Keep C8983's actual main_body predicate, same current qualified outer-document state and same physical Start/Empty event. Replace only its Body helper call with this function and match its typed result.

Sized adds record_bytes through the existing checked total_needed addition and adds the actual physical opening's attribute_bytes fact when nonzero. Referenced/local namespace indices have been joined through the existing capture_index_push after the complete Body attribute interpretation phase. The exact same OriginalCaptureWork/current_bytes/admit arithmetic and physical pooling remain. No second input traversal is introduced.

DeferredInterpretation adds NO Body record demand, NO Body attribute occurrence, and NO new Body namespace allowance fact. It does not clear existing facts, roll back genuine old owner facts, change namespace state or skip the rest of the XML. The caller continues its complete old owner/namespace/capture traversal, then the existing capture guard, then the complete old weighted admission. Descendant, map, parser and resource failures still occur at their actual old owners. The already visited Body declaration input still enters/leaves the ordinary namespace state exactly as before.

This is not a guessed size for an accepted record. DeferredInterpretation means that a successful Body record producer is impossible for this header. There is no record contribution to fund. The local prefix/data planning work already performed is real, and its temporary storage drops normally. No operation allowance or copy spend is refunded or renewed. No Source/Field input is enrolled. Valid, decodable headers retain the candidate's exact full demand and before-record guard.

The helper must stage its new Body contribution until that data phase is complete. In particular, do not add Body facts for an early valid attribute and then defer on a later invalid attribute, since that could subsidize old owners for a Body record that cannot exist. Existing namespace pooling itself is unchanged. If an actual checked resource failure occurs during or after successful sizing, it propagates through WordSourceFailure::Resource. It is not hidden because a different Body attribute might also be invalid.

#### Mandatory actual opening handoff and no unaccounted success

Retain both C14471 Start and C14512 Empty calls to text::capture_body_root_attribute_record. They remain unconditional once the real parser reaches a genuine main Body opening. No census disposition, bool, optional permission or fallback is passed to this producer. Body child parse/current installation still follows only its successful capture. The Empty branch keeps the existing default-letter behavior and successful record assignment.

T915's producer always calls RootAttributePlan::read before emit_in. T804's read visits and decodes every nonnamespace attribute, resolves names and builds its validated plan. Only successful completion enters T854's emit_in and its actual record allocation. Even a valid no-metadata None result is produced AFTER read completes. An invalid value/name can therefore never become the producer's None. RootAttributePlan::read's actual first error is propagated, which may be an earlier Body unbound/duplicate error rather than the later primitive that made sizing defer.

The proof obligation is a concrete implication, not a stored failure flag:

```text
Body sizing DeferredInterpretation for actual opening H
    => a nonnamespace value decode or raw-name UTF-8 interpretation failed
    => actual mandatory RootAttributePlan::read for H cannot succeed
    => actual record emission/current Body installation cannot occur
```

Actual document root interpretation remains earlier in the model parser. If it fails, Body capture is unvisited and the root error wins. If root interpretation succeeds, actual Body capture returns its own real error before any record Vec is emitted or Body children/current value are installed. On every successful Body capture, the sizing data phase could not have deferred and its exact Sized contribution was admitted before the record producer. No post-allocation size comparison, new scan, output writer or guessed record is needed.

The implication relies only on the SAME immutable input/header and existing decoder/version, not on byte equality between different owners. Both existing Reader routes use the actual XML declaration and XmlVersion::Implicit1_0. Both primitives interpret the same nonnamespace name/value bytes. Namespace scope cannot turn an entity/value decode failure or invalid raw UTF-8 name into success. It may make a different earlier Body error occur, which is why no error is cached and replayed.

#### Actual reader and constructor reuse boundaries

Ordinary CT_Document::from_xml performs B14278 admit_word_source before B14293's common model reader. Scoped source_document at B7641 performs membership/sticky/map work and obtains admitted facts before calling that SAME model reader at B7656. These share the mandatory Start/Empty capture sites. ScopedWordSource owns its private bytes at B5752 and exposes only a borrowed as_bytes at B5764. admitted_word_source at B5768 may reuse its existing constructor Arc, but does not provide a way to mutate nonnamespace header bytes or bypass actual root/Body interpretation.

No new state is added to ConstructorFailures, AdmittedWordSource, ControlSourceCursor or Source. Consequently no new remapping, clone, post-read recovery or after_insertion protocol is invented. Existing namespace-only closure/insertion may change bindings/positions but cannot cure the deferred name/value primitive. Actual output-byte producers retain their existing fresh admission or constructors=None route. In particular full source_model_document keeps constructors=None at B6886. document_block's existing admitted synthetic wrapper at B8658 is a bare generated Body, and its root record remains absent. Original invalid Body-looking bytes nested inside that wrapper are ordinary children, not the actual main opening for this capture.

Source assessment for revision2 must enumerate these actual common parser entry paths and confirm there is still no conditional skip/catch at either opening. If any concrete producer can reuse admission while changing the deferred nonnamespace bytes or decoder into a successful main Body header without its existing actual admission, stop at that path before code expansion. No speculative frame or Source extension is selected merely to avoid this finite proof.

#### Required finite controls and acceptance boundary

Add root-only, Body-only and simultaneous-invalid cases for BOTH Start and Empty Body, through the real ordinary CT_Document::from_xml entry. Use distinct synthetic rootBad and bodyBad entity references with valid actual Word namespace and small otherwise admitted documents. Root-only and simultaneous cases must preserve the same actual root error identity/text, while Body-only must produce the actual bodyBad interpretation error. No compiler/setup failure counts as this discriminator. Base Body-only acceptance versus the newly selected opening error remains an intentional Q460 boundary, not an old Body error claim.

The simultaneous case must distinguish the candidate1 failure by asserting root error equality against its real root-only control, not just generic is_err. Body-only must assert its distinct bodyBad marker and absence of rootBad. Expected outer error is the real OxmlError surface. Do not guess a whole quick-xml error string or assert an unrelated later namespace failure. Actual existing prior whole-source/admission/resource refusals retain their named tests and exact old outcomes.

Retain every existing escaped/declaration-only/Start/Empty/QName/census test from immutable candidate1, including exact needed-versus-record length and no enrollment/grant checks. They must still execute exact successful capture demand. Keep all twelve existing new tests, original C/S1/S2 assertions, diagnostics, source migrations, glossary map/events and current-owner semantics unchanged except the narrowly revised census/helper and additive Q492 controls. The actual original S2 success/save-reopen gate remains pending.

Revision2 source lease is separate and requires independent finite contract assessment first. It should change only the rejected Body census mechanism in existing lower document.rs plus additive controls in its existing test module, while restoring the old non-Body helper byte-for-byte. The other eight prepared file behaviors remain unchanged. Do not modify candidate1's49 members. Prepare a new full before/prepared/diff/inverse/roster/protection packet, then obtain fresh independent source review before Root overlay/execution selection.

No source patch, new validation/security work, second full scan, writer, operation/input, public API, quota, grant, refund, cached error or accepted-unaccounted Body path is selected. This is a finite mechanism proposal, not source/type/runtime qualification, SourceReady, repaired S2, F339/F352/F362 funding/provider/formal or final acceptance. End supporting author phase here.

## Q-S961-INT-493, actual glossary assignment output cannot reopen

The first actual lower-body batch at .claude/scratch/F-X352-q492-shared-owner-run-20261121 stops at body09. q463_public_main_body_assignment_preserves_current_children_and_final_section exits101 after successful glossary serialization, at prepared glossary.rs:2189, when CT_GlossaryDocument::from_xml rejects the actual output with InvalidValue("glossary XML uses an unbound namespace prefix"). The unchanged fixture includes an assigned current main Body with an opaque qualified child and a final section. Q492 and the preceding seven actual lower bodies pass. The remaining two lower bodies and Native bodies are not run. No blanket runtime repair or full-feature success follows from static source review.

Adopt the INT recommendation: diagnose the actual namespace provenance at the shared wrapperless child publication and repair the substantive owner handoff so serialized assigned children reopen with their original expanded identity. Inspect serialize_doc_part_body at prepared glossary.rs:2034 and direct raw-child output at prepared document.rs:14342. Retain the actual glossary wrapper metadata authority, final-section order, Source maps/events and real work/error policy. Do not transplant main Body attributes onto the glossary wrapper, invent namespace authority, suppress the reopen error or weaken any original assertion/input. Preserve this first failure and exact source epoch. A concrete bounded namespace handoff contract and independent assessment precede source changes.

## Q-S961-INT-497, actual Native S2 shadowed-namespace refusal

Separate Native qualification at .claude/scratch/F-X352-q460-native-owner-run-20261121 compiles the unchanged reviewed source successfully with zero diagnostics, then stops at its first body. The original fx352_current_nested_empty_body_retains_paragraph_owned_sections exits101. Its actual last incoming main XML/scoped Source observations retain root R and Body B, but render returns Other("cannot serialize a modified document with a shadowed `k` namespace"). The unchanged held model/package assertions pass before the original success expectation fails at prepared Native document.rs:59470. Later section geometry and successful save/reopen remain unvisited. No remaining Native selectors were run and no S2 success is claimed.

Adopt INT remediation: reconcile the genuine current root/Body namespace preservation policy with Native serializer and setter guards. Inspect unsafe_serializer_namespace_prefix call sites at prepared Native document.rs:18084 and:33283, their actual declaration inputs, and the current typed Body writer. The old setter comment at:18069 says every Body declaration is dropped, which the new main-Body record policy changes. Exact failing-gate attribution and a concrete shared current-owner policy are required before code. Preserve real shadow/conflict refusals, root/Body scope identity, map/work/currentness and atomic receiver state. Do not globally waive a prefix, filter the observed error, assume redundant declarations are foreign or weaken original S2 assertions. Preserve this failed Native epoch independently of the earlier Q493 glossary failure. Independent contract/source assessment and actual affected controls precede repair credit.

## Selected Q493 and Q497 namespace repair contracts

INT fully read both HND/CONTRACT/PINS packets, authenticated all24 Q493 and12 Q497 reference/output pins, and fully read their independent contractpass1 reports. Adopt Model Q493 and Numbering Q497 assessments, each zero defects, smells and nitpicks. Select both exact bounded namespace policies below for one private F352 source preparation. Supporting authoring-epoch statements retain their provenance. This selection grants neither SourceReady nor an executed helper, repaired body09, successful S2, funding, provider or formal/final acceptance.

Q493 closes actual common Body raw capture against complete effective INPUT context using the existing closure/map policy, with exact same-walk aggregate declaration demand and narrowly deferred NEW known-QName value primitive only. Preserve Q492 root-error priority, actual name Option policy, old owners/resource errors and no accepted unaccounted successful closure. Q497 reconciles the shared Native guard with the actual retained current Body scope by replacing only blanket Body-declaration refusal with ordered canonical-conflict classification, leaving root/default/nested/currentness/map/work boundaries intact. No fixture prefix waiver or header transplant.

One source owner prepares these together against the existing reviewed revision2 nine-file snapshot. Product edits are restricted to existing lower document.rs/text.rs/glossary.rs and Native document.rs within that original scope. Other five prepared images and protected Template remain exact. No new module/file/public type/API, quota, Source/Original grant, late budget, second writer or second whole-input census scan is selected. Existing F352 Body field/HLD/SemVer/F321 obligations remain due. Preserve every original C/S1/S2 assertion/input and diagnostic, all prior tests except meaningful additive controls, and both first failed runtime packets unchanged. A complete fresh revision with full images/directional/census/storage/error/adapter/test protection and independent source assessment precedes Root overlay and earned checks. Any concrete incompatible producer/decoder or wider scope is a return-to-Root boundary.

### Q493 exact capture-owner and census policy

# Q493 glossary namespace-owner handoff contract

## Status, authorship and actual evidence

Normal supporting remediation design, no source lease. I authored the ended Body candidate and its tests, including the failed row, and this proposal. I did not execute the runtime or author its independent assessment. Initial Q493 sole8cafce4c is superseded by current sole F352a2102f20eaf3b6eab6f6b8cbf14cdc6aeff19bafc3d9a6010f90390cf8a98f72. The new Q497 tail/progress are read and acknowledged without expanding this Q493 proposal. All53 revision2 source and36 actual runtime members authenticate and remain immutable. The earlier candidate49 is untouched. Only this three-file supporting packet is written.

Actual check23912/d04d8d and lower compile93059/875321 pass without diagnostics. Saved100 c4b6a0c9 is the actual reviewed executable. Bodies01-08 pass, including six Q492 priority rows. Body09 successfully serializes, passes no-main-attribute-transplant/no-nested-main-wrapper assertions, then reopening returns InvalidValue("glossary XML uses an unbound namespace prefix"). Raw output bytes were NOT saved. No exact prefix/serialized byte sequence or unique production cause is reported as observed. At this stopped lower epoch the last two lower selectors and Native bodies were unrun. Root subsequently registers separate Q497 Native S2 shadowed-namespace refusal. That independent Native guard/current-Body policy remains outside this proposal, with no S2 GREEN or combined repair claim. Independent actual runtime review adds zero NEW findings while Q493 remains blocking.

## Source-backed loss path and missing data

Frozen lower document.rs0e1af9ac and glossary.rsbbb104d9 support a concrete candidate path. Main parsing at lower document.rs14562 supplies local_namespace_overrides of the Body opening as owner_bindings. This contains Body-local overrides, not every declaration inherited from the document root. The common Body parser captures unknown Start/Empty raw children using raw_with_external_bindings with that owner subset at lower document.rs14163 and14192. Its direct RawXml writer at14342 writes stored bytes unchanged. Glossary serialize_doc_part_body at2034 emits those children under the actual glossary wrapper, while deliberately ignoring main Body attributes.

In the unchanged body09 source fixture at glossary.rs2179, the opaque child uses a binding declared on the main document root. The Body uses that prefix on its own attribute but does not declare it locally. This statically explains how a stored child can depend on a former root frame when moved. It is a source-derived diagnosis, not captured-runtime attribution of the failing prefix. The next selected execution must inspect actual synthetic output namespace facts before reopen to close that attribution.

A glossary-only lookup of Body.root_attributes is insufficient in the general finite case: an attribute-free main Body can hold a raw child using a root-only prefix, while its current metadata record is None. The detached CT_Body contains neither the original document root nor an authority to look up an unrelated equal header. Thus wrapperless publication cannot reliably recover a lost source binding. Installing current glossary TLS also cannot supply the former child's namespace meaning.

## Minimal selected direction for independent assessment

Make each actual Body raw capture namespace-complete at its REAL parse/capture owner, using its complete effective input namespace context. Reuse existing raw closure and mapped closure policy. The child's own namespace declarations and internally nested shadowing win. Preserve all ordinary raw lexical payload except the existing closure algorithm's necessary root declaration insertion. Stored raw content then carries its own captured expanded-name meaning when the Body is assigned elsewhere.

Do not put main Body attributes on docPartBody, copy the entire main root header, install main declarations on the glossary wrapper, infer context from equal bytes or enlarge the public Body representation. Do not consult a previous Document, global address registry or latest-source cache. Existing main Body metadata remains on its actual in-memory owner and is ignored only as wrapper metadata during glossary publication. Namespace closure belongs to the copied raw child, not to the glossary wrapper.

This is a prospective namespace/capture behavior amendment. It intentionally adds necessary declaration bytes to affected stored raw children and may change canonical main/fragment output bytes, allocations and refusal thresholds. It is not neutral by construction. Plain content without such inherited raw dependencies keeps the old bytes. Root must select this exact delta and its capture-census/error obligations before code, with independent assessment. No version/harness baseline change is authorized here.

## Exact private producer handoff

In existing lower document.rs, add a substantive private capture helper with the actual current arguments:

```rust
fn close_body_raw_capture(
    raw: &[u8],
    prefixes: &[String],
    owner_bindings: &[(String, String)],
    source_map: Option<std::sync::Arc<WordSourceMap>>,
) -> Result<(Vec<u8>, Option<std::sync::Arc<WordSourceMap>>)>;
```

The helper derives complete effective borrowed input bindings using existing reduce_inherited_bindings/inherited_capture_binding semantics. Encoded bindings take their actual meanings and conventional bare Word aliases retain their existing fallback. Overlay the actual owner_bindings in their existing outer-to-inner/current precedence. Represent an absent default binding explicitly as (empty prefix, empty URI), matching existing retained_binding_plan semantics: absence means the input element has no namespace, not permission to inherit a destination default. This is an input absence fact, not an invented URI/Source grant. Copy only bindings the existing raw-usage policy requires, including this default reset when used by an unprefixed element or known QName value. Size the concrete owned binding vector/strings before its copies using existing retained-binding arithmetic, then invoke existing raw_with_external_bindings_and_map ONCE with this complete context, emission=None and the actual optional map. This helper performs substantive context reduction/overlay/admission/closure, not a forwarding wrapper or new semantic validator. Do not parse a model or construct a Source here.

Build owned context lazily only at an actual raw capture. No context copy is needed for a Body with no raw capture. References to prefixes/owner_bindings are call-local. The returned raw Vec and optional Arc map own their output. No borrowed context, RootBindingScope, input registration or namespace-role token escapes. Actual metadata storage/copies are paid observations, not free merely because string references can be borrowed during reduction.

Replace the existing closure operation at EVERY direct common Body raw-capture route: unknown Start, unknown Empty, repeated sectPr Start/Empty retained as raw, and the sdt Start raw capture before its unchanged typed-or-Raw decision. Preserve the existing capture_element/capture_empty_element call, map acquisition, typed constructor/Option result and child insertion point. Use the actual event's effective prefixes plus its actual owner frame. No second closure pass or temporary Body clone is allowed. The existing helper scan replaces that capture's existing raw-closure operation, with real additional scan work where the old external subset was empty.

The sdt route must pass its actual captured map to this SAME closure call before the existing from_raw_with_mapped_context_and_maps. Existing map propagation/typed-or-Raw fallback remains, without an invented map for ordinary None. Other direct RawXml captures still carry no invented Word/Original map. Paragraph/table/first typed section algorithms remain their actual implementations. This finite repair does not silently modify their reader contracts or claim unrelated nested-owner qualification. If source tracing exposes a typed nested producer requiring a different owner handoff, return that exact path for explicit scope selection before expanding it.

## Required matching namespace-copy census

The new context cannot be supplied by an unchecked dictionary copy or per-child renewed envelope. Repeated children may depend on the same long root URI. Account the aggregate REAL namespace insertions in the existing same-physical-input capture traversal BEFORE successful closure output allocation. OriginalCaptureWork and existing pooled declarations remain the policy owners. No new Field/raw Original owner, input, allowance, quota or refund is introduced.

Use one call-local active raw-capture fold with explicit prospective storage:

```rust
struct BodyRawNamespaceCensus {
    root_depth: usize,
    used: Vec<u32>,
    deferred_interpretation: bool,
    empty_default: Option<u32>,
}

enum BodyRawNamespaceDemand {
    Sized { namespace_bytes: usize, namespaces: Vec<u32> },
    DeferredInterpretation,
}

fn observe_body_raw_namespace_event(
    state: &mut BodyRawNamespaceCensus,
    start: &BytesStart<'_>,
    namespaces: &CaptureNamespaceState,
    pool: &CaptureDeclarations,
) -> WordSourceResult<()>;

fn finish_body_raw_namespace_census(
    state: BodyRawNamespaceCensus,
    pool: &CaptureDeclarations,
) -> WordSourceResult<BodyRawNamespaceDemand>;
```

This is numeric pooled metadata for ONE currently captured subtree, not an operation token, stored model, constructor cache, address registry or Source carrier. It is not added to CT_Body or a public type. At the physical Body raw root selected by the same actual dispatch above, enter the fold. During the existing event walk, collect a binding index only if the actual QName/known QName-valued attribute uses that binding from OUTSIDE this raw root. A binding declared at or below root_depth is internal and must not be copied from the external owner. Each required effective index is recorded once per raw root. If the actual input has no default binding, empty_default names the pooled empty-prefix/empty-URI fact created at this real root, using existing checked pooling. That matches the actual helper's explicit default reset. Internal declarations/undeclarations still win and require no external copy. This fact never becomes a Field or Source permission. Nested events remain part of that one capture, not new raw owners.

On successful closure completion, sum the exact existing capture_declaration_bytes for those indices into total_needed, and join actual pooled input namespace facts once in the existing global fact vector. This records each real inserted binding copy per output while input facts remain pooled once. finish_body_raw_namespace_census returns the actual scalar bytes and moves the staged numeric indices through Sized without another vector copy. Only that Sized result joins total demand/facts. DeferredInterpretation joins neither. The observer is same-event metadata selection, not a second XML reader. It adds no22-byte RootAttributes framing and no second charge for unchanged raw payload, since this is raw declaration closure, not the Body attribute record. Existing raw copies/capture work still happen. Map insertion bytes are Generated according to the existing helper.

The physical dispatch must match the five actual capture routes. sdt Start is captured regardless of its later typed-or-Raw outcome. Empty sdt follows the existing raw branch. First typed sectPr is not counted as a direct raw capture, and later retained sectPr roots are. Source packet must demonstrate the shared qualified-name/section-occurrence dispatch against the actual successful Body reader and existing constructor-failure facts. It must not guess a new capture owner from arbitrary Word-looking descendants. Successful Body construction implies the earlier typed-section transition succeeded. A genuinely unconstructed/discarded subtree retains the existing negative-fact policy.

Only NEW in-memory known-QName attribute VALUE interpretation needed by this new fold may be deferred at its exact primitive site, following Q492's staged mechanism. No new strict name UTF-8 interpretation is introduced: the raw policy uses qualified_name_prefix with its existing Option/.ok behavior, unlike the Body attribute record policy. A name failure is not assumed to imply a late raw-closure Err. Namespace/event/attribute-iterator/pool/arithmetic/admission/resource errors remain real and propagate. No broad catch or string classifier is allowed. A deferred new closure fold contributes no new closure demand/facts, continues the complete OLD walk, and the actual mandatory raw closure helper must report its own error before producing a namespace-closed Vec. Existing old owners still execute their own checks on those events, so an old reached error is never swallowed as a new deferral.

For a successful raw closure, the fold must therefore have provided exact complete demand. The old walk remains before actual root interpretation. A new value-decode error is NOT raised there: only this new delta/facts defer, and all old guards continue. Existing resource errors remain at their actual producer. At the real later capture, the existing helper reports its actual first Err, which can precede the particular bad value seen by sizing. No error payload is cached or replayed.

### Why actual late closure cannot cure this value deferral

The proposed capture helper REPLACES the existing unconditional closure at each selected raw route. It cannot decide from the deferred fold to skip closure, return raw unchanged or retry with empty context. For main Body, an actual qualified opening necessarily has its Word binding in prefixes. The root-unavailable public from_xml adapter explicitly supplies the existing conventional w alias at lower document.rs13960. Glossary parse_doc_part_body at1995 calls the common parser only after recognizing its qualified Word wrapper. The drawing adapter at drawing.rs1964 supplies root bindings over its conventional w fallback. Even a foreign explicit binding is a nonempty context entry. Complete reduction/overlay cannot erase every context binding. More directly, the helper's explicit default/absence entry guarantees a nonempty external context even for an adapter with no other binding. Thus the actual external binding argument cannot use text.rs30758's empty-context early return. The adapter inventory also bounds known source context: root-unavailable callers do not gain a missing unknown-prefix URI by this completion rule.

Namespace-only closure is separately valid: it copies the exact discovered required binding set, with no new opaque-value failure to defer. An EMPTY REQUIRED SET is distinct from an empty external context: the actual helper still scans under its nonempty complete context before deciding to copy unchanged raw. Thus an invalid known QName value cannot evade its mandatory late error even when no declaration would ultimately have been inserted. For known QName values, the existing late policy at text.rs30906 resolves the attribute namespace from local raw declarations/scopes first, then external context, and calls decoded_and_normalized_value at30957 only for its actual MC/xsi kinds. The new fold must use those same namespace/known-kind tests, version and primitive. It does not decode arbitrary opaque attribute values or introduce stricter name validation. In particular do not reuse a stricter name-UTF8 helper and then assume raw publication will reject it. Existing qualified_name_prefix at30997 uses from_utf8(...).ok().

Actual raw capture preserves encoded nonnamespace attribute values. oxml-core raw_xml.rs206 writes the borrowed Start at218/221 and borrowed nested events, without attribute-value rewriting. ControlSourceCursor::capture_element at lower document.rs3568 uses that SAME core capture with optional source ranges, not a comparison/model writer. capture_empty_element likewise writes the actual Empty event. No nonnamespace value rewrite exists between the sizing event and mandatory late closure.

The actual frozen check/compile artifacts record quick-xml0.41 with features[default], without the encoding feature. In this qualification epoch the census and standalone raw Reader use the same UTF-8 decoding policy and XmlVersion::Implicit1_0. A failed entity/value interpretation remains failed on the preserved bytes. Future profiles that change decoder policy must prove the same relationship or return the exact unsupported proof boundary to Root, without silently broadening this source qualification.

Existing namespace closure/insertion can add a declaration but does not rewrite nonnamespace attribute values. Its declaration comes from the same actual effective input context and preserves its URI attribution. Internal raw declarations already dominate at both stages. Therefore it cannot turn the same attribute from a known MC/xsi namespace into an unrelated one merely to avoid its failed value interpretation. Existing Source constructor reuse passes immutable bytes through the common reader. Fresh output producers use their actual admission, while namespace-only insertion uses the actual inherited scope already supplied to its original census. The synthetic document_block outer Body is bare. No deferred flag or permission crosses those routes. A concrete caller with contradictory owner_bindings, changed decoder/nonnamespace bytes, or empty context would invalidate the implication and is an explicit STOP before code or scope expansion.

No such curing path is identified in these frozen actual adapters. This is a source-derived mechanism proof, not executed new closure evidence. Source preparation must still show exact physical dispatch/census placement for every selected route and the unchanged old error paths. It must not replace that proof by a later allocation-size comparison or a guessed all-root demand. No late-budget provider, new Source API or second full XML scan is selected.

The census does not install a new default into the old namespace-state history or change Word membership. Its empty_default index is used only to represent the actual absence meaning for this raw closure. A locally declared default/undeclaration remains internal and needs no external copy.

The separate Body root-record Q492 helper and mandatory Start/Empty RootAttributePlan calls remain unchanged, including the actual six priority rows. Actual root errors still precede later model/raw capture interpretation after prior whole-source/admission/resource checks. The new namespace-copy guard remains an actual input capture-resource boundary and may refuse newly required work. Its size/namespace fact/temporary allocation profile must be explicit, without calling old weighted Body depth admission a byte ledger.

## Glossary writer, map/event and error schedule

Keep serialize_doc_part_body's actual raw_root_binding_scope(source,false), tracked lease selection, one old weighted Body admission, wrapperless contents/section writes, successful extraction/drop, then late expanded_root_wrapper and complete-range append_slice. It receives already closed actual child content. No main header is installed there, and no new wrapper root is synthesized. Actual docPartBody Start/Empty wrapper attributes/declarations stay authoritative and the assigned in-memory main metadata is not cleared.

The existing raw closure map helper preserves actual source prefix/payload/suffix slices and classifies inserted declaration bytes as Generated. Existing final whole-contents append still slices/extends the map and contains/clones/rebases events by actual wrapper start H. Do not infer map authority from byte equality or fabricate events. Descendant/final-section order, nondefault section geometry/Continuous and old source/namespace/resource/lease errors retain their actual owners. Every real new context/closure copy is real work. Avoided17 intermediate main-wrapper bytes remain avoided, with no compensating debit or refund.

## Required evidence without changing first feedback

Keep body09 and ALL its existing assertions/input unchanged. First reopen must actually succeed before its child/text/geometry/Continuous/opaque-expanded-name/held-owner tail earns credit. Add a distinct rootBad versus raw known-QName-value rawBad Start/Empty priority control: real root error must win after all old admission guards, and good-root/rawBad must reach the actual late closure error. This must reject a new eager-census variant without weakening Q492's existing six rows. Preserve original C/S1/S2, all24 diagnostics,12 prior added bodies, Q492 six rows and the stopped runtime epoch. Add no catch around reopen and no declaration to the test fixture to hide the missing handoff.

Add discriminating fixtures for a main Body with NO attributes and a root-only-qualified opaque child, conflicting same prefix on glossary wrapper, Body-local override, raw-local/nested override, foreign Word alias/default namespace, Start/Empty raw roots, known QName-valued raw attributes, one/many URI-heavy children and real aggregate refusal. Both ordinary and tracked public assignment must preserve the child expanded names and current glossary wrapper metadata while retaining exact sections/maps/events/held originals. A merely lexical substring check is insufficient. Use actual qualified readers on emitted bytes. Capture bounded synthetic output namespace facts before reopen so the exact failure prefix can finally be observed, without logging user payload or claiming the old packet captured it.

The source packet must enumerate actual binding/frame/container byte widths and simultaneous owners, exact same-walk raw-root selection, required declaration demand and successful no-unaccounted-output implication. Any inability to match a real capture route, preserve required old errors/maps or fit the selected existing-file scope is a precise stop before source lease expansion. Do not weaken old byte assertions or silently absorb an unexplained output delta. This is the substantive work needed for the corrected handoff, not a request for unrelated XML validation.

## Scope and disposition

Prospective product work remains in existing lower document.rs/text.rs and existing lower glossary tests, within the already selected nine-file F352 scope. No drawing/template product edit, public field/type/method or Source API addition is selected by this proposal. The existing public Body field compatibility/HLD/SemVer/F321 riders remain due. Any required wider producer edit or new persistent metadata/error policy returns to Root before code.

This packet proposes a concrete capture-owner handoff and its mandatory resource/census/source proof for independent assessment. It supplies no implemented private helper/type, actual output capture, successful body09, repaired S2, SourceReady, allocation/funding, provider/formal or final credit. Root selection and independent contract assessment precede a fresh code lease. The failed runtime and both source packets stay immutable. The separate Q497 Native guard/current-Body namespace policy remains a dependency/rider, not a repair supplied by this packet. End supporting author phase here.

### Q497 exact Native current-owner guard policy

# Q497 current main Body namespace policy

Normal read-only supporting author contract. ACK sole F352a2102f20 and progress Q497. This is not independent runtime review, source selection or a second plan. I authored earlier adjacent F352 research and F362 source work, neither the current nine-file Body candidate nor Root's Native execution. No concurrent F352 implementation is performed here. Numbering's separate Q493 wrapperless glossary handoff remains separate.

ND denotes `.claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121/prepared/crates/rdocx/src/document.rs` (6aa4f064). LD denotes `.claude/scratch/F-X352-q492-opening-error-order-source-revision2-20261121/prepared/crates/rdocx-oxml/src/document.rs` (0e1af9ac). LT denotes the original shared-owner packet's prepared lower text.rs (5d96e658). All three full hashes match actual Native-run INPUTS5567. PINS records exact bytes. No moving live source is used.

## Exact reached guard

The actual first S2 body exits101 after render returns Other(shadowed k), with held model/package checks passing. See runtime body-01.stderr.log:928-933 and stdout:1-11. Actual opening succeeds at stderr67. The final incoming bytes and scoped Source both retain R/B at stderr926-927. No final set.main.normalized follows. The previous setter at stderr900-903 had normalized and installed1695 bytes successfully. The later incoming length1696 is not full printed XML, so do not invent its entire declaration order or other output values.

The final failure is ND18084 in set_story_source_xml_in. ND18062-18068 emits the two incoming observations, then ND18077-18091 collects selected old root declarations and calls unsafe_serializer_namespace_prefix before normalization at18102 and its observation18108. The shadowed-k error is returned there before declaration/repeat/finish, reparse or installation. This is not the later flush guard at ND33283.

The helper at ND3338-3346 returns namespace_prefix(body_declarations.first()) before examining any root declaration. Its root loop ignores unknown prefixes through canonical_serializer_namespace(None), and k is not in the canonical table at ND3418-3433. Therefore k is attributed to that first-Body-declaration branch, not proof of a canonical URI conflict or a lost Body attribute. The arrays at this call belong to the current installed receiver, not necessarily the new incoming header. The earlier successful setter refreshes those arrays from actual document_namespace_scopes at ND18175-18190. This distinction matters: incoming R/B diagnostics alone do not authenticate every stored binding.

S2's actual literal is ND59435-59444: root declares k=urn:f352:keep and uses k:root=R, Body uses inherited k:body=B without a local declaration. Successful reconstruction now materializes k on the Body because the retained attribute requires it. It is a real producer declaration, not a fabricated parser observation. The new lower capture at LT915-939 also retains every actual Body-local declaration, including declaration-only ones. The generic RootAttributePlan still re-declares attribute-used inherited prefixes at LT804-902. This explains the static path to a real Body xmlns:k, while the error itself establishes the reached stored prefix, not a byte-for-byte full output transcript.

## Actual current owner policy

The old setter comment ND18069-18076 says every Body declaration is dropped. That premise no longer matches this source epoch. Current main Body owns its actual root_attributes record (LD13648-13658). The successful main-document reader installs that real captured record after ordinary owner/constructor completion at LD14560 onward. Body-like and root-unavailable readers still use None. Body writer admission remains at LD14247, with actual root_start at LD14260. The root start merges that record in Publication. Full/frame, standalone and item writers use the same current Body start and actual Body emitted scope. They do not transplant unrelated original XML or a glossary wrapper.

Specialized Body capture retains local declarations in its actual record at LT915-939, and declaration-required inherited names arise from the same RootAttributePlan producer. The current merger keeps ordinary unknown-prefix and default declarations. It can omit r/mc/wp only when their value equals the canonical URI and the real parent guarantee permits omission, at LT1474 onward. It separately handles generated w conflicts, aliases and QName-valued attributes. These are substantive existing producers and errors, not a promise that every arbitrary retained binding is safe for every serializer consumer.

Document root policy remains different. LD14998-15030 always emits canonical w/r/mc, conditionally supplies wp, and replays the current extra namespaces and root attributes. The reader omits known root default/w/r/mc declarations from stored extras at LD14506-14535. Consequently the old root shadow/default guard is still necessary. A local Body default is physically retained by the new Body record, unlike the root default that this document writer drops. Do not conflate them.

## Recommended minimal shared classifier

Keep the existing private signature and all its actual callers:

```rust
fn unsafe_serializer_namespace_prefix(
    root_declarations: &[(String, String)],
    body_declarations: &[(String, String)],
    document_xml: Option<&[u8]>,
) -> Option<String>;
```

Replace only the unconditional first-Body-declaration rejection with a substantive Body declaration classification loop. In existing declaration order, reject a Body binding whose prefix belongs to canonical_serializer_namespace and whose decoded URI differs from that actual canonical URI. Then run the existing root loop unchanged. Reuse canonical_serializer_namespace as the single canonical-prefix table, including w/r/mc/wp/a/pic/c/w14/w15. No k-specific exception, lexical whitelist of fixtures or comparison against byte equality is selected by this recommendation.

This policy is justified by the actual main Body producer now retaining its own scope, not by assuming every declaration is redundant with the document root. Body custom-prefix declarations, including a different URI from an inherited custom binding, retain their actual descendant/attribute scope. Body-local default bindings likewise remain on their actual owner. They do not become unsafe merely because a canonical root exists. Canonical-prefix URI conflicts remain rejected conservatively because generated modeled names and attributes may use those reserved prefixes. No existing foreign-w fallback is removed from lower writers, and no guard error is caught or reclassified into success.

| Actual declaration case | Required classifier direction |
|---|---|
| Body custom k inherited/materialized for k:body | Permit namespace classification, with actual current record and normal parse/work checks unchanged |
| Body custom-only local declaration, including one used by opaque descendants | Preserve that declaration through the actual main Body wrapper, permit this classifier, retain all real parser/map/nested-owner failures |
| Body default binding retained by the Body record | Keep its actual local scope, do not apply the dropped-root-default rule to it |
| Body w/r/mc/wp/w14 or another canonical table prefix with foreign URI | Return the first real conflicting Body prefix in existing Body order |
| Body canonical prefix bound to its canonical URI | Permit the classifier, existing producer may retain or omit only under its real guarantee |
| Root canonical prefix with foreign URI | Preserve the existing root refusal and exact table |
| Root default genuinely used by unqualified elements, unknown/malformed or duplicate scope | Preserve root_default_namespace_is_used and its conservative failure/default refusal at ND3364-3415 |
| Root default proven unused or shadowed by actual local descendants | Preserve the existing allowed outcome and actual scope-aware scan |

This is an intentional change to the new Body-publication compatibility boundary. Where a formerly first harmless declaration preempted a later genuine conflict, the new error is that first genuine conflict, still Body-before-root. It is not universal old error-string equivalence. Root must select and independently assess this exact direction before code. It does not authorize changing body values, removing declarations, avoiding an edit or accepting an unresolved owner. Existing malformed/read/resource errors retain their old producer and earlier order.

The helper is a namespace capability filter, not proof that model/header/package/Source are current or that arbitrary model mutation is valid. All actual current-model/resource, scoped Source/map/Field, input and constructor checks remain at their real owners. It must not return a Source fact, role, custody token or public admission. No equal-byte match confers permission. Direct edits of actual model Body metadata still must publish through its current record and normal parser/namespace failures. If implementation finds a caller that is not a main-document Body producer retaining its own scope, preserve that caller's old conservative path and return the exact counterpath to Root before widening the policy.

## All actual Native consumers and first-error boundaries

1. ND18084 setter keeps its actual root-declaration subset (root default/w/r/mc) and performs the shared classification before normalization/repeat/finish/read/install. Its historical comment must be corrected narrowly to say main Body metadata is retained, while canonical root bindings are still owned by the current document writer. Do not run a second serializer or scope proof just to pass this check.
2. ND33283 flush keeps the same full root/body classification before unsafe_nested_namespace_prefix and before changed-model serialization. Do not relax nested-owner replay, alter typed_document_is_unchanged or move this check past serialization.
3. ND4721 plain_local_edit_facts uses the same classifier for its diagnostic/block decision. Harmless retained Body declarations must not leave a stale unsavable error there. Actual nested-owner scanning and unknown/failed classifications remain unchanged. A namespace-safe result is not a whole-document savability certificate.
4. ND43241 compute_unsavable_body_edit uses the same classifier before its existing replay/changed-owner proof. Keep cache invalidation at real source/model updates, with no manual cache clearing as a workaround. Existing distinct replay fallibility remains.
5. Existing root-only tests at ND81210-81249 continue to call the same signature. Their actual scoped default/ambiguity controls remain exact.

The producer_source_blocks restriction at ND31957 declines optimization for Body declarations. It is a separate proof eligibility fallback, not this reached semantic refusal. Do not delete it or advertise more source-block reuse as part of Q497. No newly inferred Source/funding/identity applies to that path.

The proposed classifier adds a real linear pass over already collected Body declaration operands instead of first-entry rejection. Count its actual cardinality/width and temporary prefix-string allocations at that owner. No parser, additional full XML scan or header serialization is needed for Body classification. The old root-default XML scan stays only on its existing root-default branch. No new quota, allowance, grant or phantom refund is proposed. Exact cost/funding qualification remains separate, and any actual unknown allocation/error boundary must return to Root rather than be hidden behind this namespace decision.

## Required finite source and runtime proof

Source should show the minimal shared classifier and comment reconciliation, with no early return based only on prefix k, no new Source API and no changes to lower capture/writer/map/work policy. Verify that current full/frame/item/standalone ordinary and scoped main Body callers continue to retain actual bindings. Actual Source input is not normalized to make the guard pass. All C/S1/S2 assertions and diagnostics remain unchanged. Q493 wrapperless glossary handoff is independently blocking and is not fixed by allowing a main Body declaration.

Controls must distinguish actual custom/Body-default preservation from true canonical conflicts. Use genuine saved/opened packages and public render/save where currently supported, with qualified owner/attribute/opaque descendant identities before and after. Include canonical Body values, custom local/redundant/shadowed custom bindings, root-default used/unused/local-shadow cases, and foreign w/r/mc/wp/w14 conflicts plus any existing canonical-prefix controls. Include harmless first Body declaration followed by a real conflicting second one, to prove the new loop does not simply inspect the first. Preserve actual rejected model/package and scoped Source on error. Mutating the actual public Body record must not get authority from stored old arrays or equal bytes: qualify its real producer output and old errors separately where supported.

Actual S2 must then reach beyond this setter, all original section/text/root/Body assertions, Continuous loop, save and reopen. Any earlier real failure remains its actual stage. C and S1 keep their separate actual errors/desired outcomes, with no blanket closure or assumed success. The current run earned only incoming R/B preservation, a reached guard refusal and held receiver. No downstream section/save/reopen success is claimed here.

No source lease, applied policy, implementation readiness, SourceReady, hard202, F339/F352/F362 funding/provider/formal or final acceptance follows. Independent contract assessment and both Q493/Q497 selections precede any combined source repair.

## Q-S961-INT-504, genuine overlapping typed Body captures

Source preparation stops before product edits at .claude/scratch/F-X352-q493-q497-namespace-source-revision3-20261121/CONCRETE-STOP.md. Root fully read the stop and actual cited owners. The common Body sdt capture closes its whole raw subtree at frozen lower document.rs:14109 before typed construction at:14122. Actual typed content reaches content_control.rs:3234, run drawing at text.rs:10457, drawing.rs:1194 and text_box_body:1966, then the same common Body parser for inner raw children. A main paragraph can also reach this genuine nested Body without an outer sdt. Existing DrawingConsumed classification and weighted text-box admission do not count each new declaration copy. The selected one-active-fold description cannot cover the overlapping outer and inner copies. This is a concrete pre-code contract/census stop, not a new executed fixture or namespace repair. All nine stopped images remain exact revision2.

Adopt INT remediation: specify simultaneous numeric folds for every genuinely reached capture and derive their physical dispatch from the existing actual typed DrawingML anchor and text-box Body traversal. Preserve one existing input census traversal, staged exact per-output demand, pooled facts, explicit default absence, value-only deferral, old constructor/resource/error paths and no successful unaccounted closure. Do not infer capture owners from Word-looking names, substitute weighted depth for byte accounting, renew allowance per child, introduce a post-allocation check, late budget or second input scan. Exact storage, nesting, attempted/final capture multiplicity and shared real producer predicates require independent finite assessment before Q493 code. Any required wider existing-file or persistent metadata change must be explicitly specified and selected first.

The source lease for the combined revision3 ended at this unchanged stop. Q497's already reviewed Native classifier is independent of this Q493 census refinement. Permit one separately scoped private Q497-only Native source prefix while Q504 contract work proceeds read-only, with no partial Q493 application or formal completion claim. Preserve both old actual failure epochs. There is never more than one F352 product-source writer at a time. Combined Body/namespace/funding/provider/final acceptance remains pending.

## Q-S961-INT-506 to Q-S961-INT-509, actual Native strict findings

The Q497 Native-only source passes actual alltargets check98987/0fb138 with zero diagnostics. Actual Native strict Clippy23231/6096a4 exits101 with four distinct primaries below. This is strict feedback, not semantic RED or evidence that every site originated in the Q497 edit. No Native body or new executable was produced at this epoch.

| Remediation substory | Actual primary source | Lint |
| --- | --- | --- |
| Q-S961-INT-506 | crates/rdocx/src/template.rs:2125 | clippy::map_identity |
| Q-S961-INT-507 | crates/rdocx/src/template.rs:2142 | clippy::map_identity |
| Q-S961-INT-508 | crates/rdocx/src/document.rs:33384 | clippy::collapsible_if |
| Q-S961-INT-509 | crates/rdocx/src/document.rs:59664 | clippy::explicit_auto_deref |

Adopt INT remediation: replace both test-observing identity map_err closures with inspect_err while preserving each cfg(test) diagnostic output and the exact error propagation. Use a borrowed closure operand with no production unused-variable warning, suppression, new wrapper or error classification. Do not delete the observers to satisfy release linting. Collapse the one nested conditional using the same ordered short-circuit predicate and borrowed XML, preserving cfg(test) scope and its existing observation. Remove only the explicit dereference at the actual add_paragraph call, relying on its existing auto-deref. Preserve inputs, assertions, all original diagnostic observations, canonical namespace policy and actual resource/work/error order.

The two existing template.rs observer idioms require a bounded Native source-scope extension for this strict-only repair. That file stays exact except these two expression changes. No other template, lower, Q493/Q504 or Source API change is authorized. A fresh two-file revision with full images/directional/observer/Result/protection proof and independent source assessment precedes overlay and actual type/strict/affected bodies. Q497 semantic acceptance and all original namespace/funding/provider/final gates remain pending.

## Q-S961-INT-510, missing outer AlternateContent copy prerequisite

Independent Q504 operand refinement pass1 reports one defect, zero smells and zero nitpicks at .claude/reviews/F-X352-q504-closure-operands-contract-pass-1.md. The proposed seven-site partition omits the earlier whole-AlternateContent closure at frozen drawing.rs:518, reached from text.rs:10496. It uses namespace_bindings(inherited_prefixes) without the drawing helper's extra bare-w fallback, before resolver creation, Choice selection and drawing inventory. Its temporary binding owner and .ok()? failure boundary differ from the selected-Choice drawing closure at:584. A successful temporary copy remains actual work even when later selection returns None, including a VML-only negative path. This is a missing existing producer, not an executed fixture or complete scheduler proof.

Adopt INT remediation: add that distinct outer scope site, exact encoded operand, temporary lifetime and success/None prerequisite to the finite site/discriminator/operand table and next shared-selector scope. Preserve successful prior work and exclude only genuinely unvisited dependent calls. The actual typed Body route is DrawingML anchor/text-box construction. VML-only AlternateContent is a negative typed-projection control with real outer temporary closure, not an invented typed VML Body route. Keep the complete Q504 scheduler STOP at actual postscan and typed-sdt entry predicates. No source lease, extra input scan, quota, Source authority, funding or formal qualification follows. A separate corrected supporting revision requires independent assessment before selecting its next callable factoring scope. Old proposals and failed runtime epochs remain immutable.

## Q-S961-INT-511, actual unqualified frame-cache control

The separate Native strict repair passes actual alltargets check76297/7470b0, strict17526/688632 and LIB compile86824/254d4b with zero diagnostics. Saved104 executes the original S2 successfully, including root/Body metadata, paragraph Continuous sections, final geometry, save and reopen. Four new Q497 controls pass. The next old Q460 frame-cache control exits101 at prepared Native document.rs:59360: proved_document_matches returns None rather than expected Some(true) immediately after MainPartBlocks::serialize. Its later changed-owner and save/reopen assertions are unvisited, and the final two controls are unrun. The actual initial mistaken S1 selection retains its known scoped empty-fragment refusal separately. No full feature success follows.

Register this new failed control independently from Q497 and the known S1 refusal. Source diagnosis observes that proved_document_context at:12040 requires the actual part association, while assemble_in constructs part=None at:12022. Adopt INT remediation: identify and use the genuine existing current-part qualification producer before asserting a positive cache comparison, or report any actual production correspondence defect revealed there. Preserve the actual unqualified None fallback, avoid installing guessed fields or granting proof from equal bytes, and retain meaningful changed-current versus held-frame/save/reopen assertions. Independent factual assessment and a separately frozen candidate precede any test or production change. Actual saved104 failure and complete logs remain immutable. No semantic RED attribution to production, Source authority, funding/provider/formal/final credit is inferred.

## Selected finite Q510 producer correction

INT fully read the corrected supporting CONTRACT e2f9fde84cb251c65e91c2fbb3846a288148aa6da00e7a2484d017140512cc17 and independent closure-operands contractpass2 with zero defects, smells and nitpicks. Adopt the eight distinct prospective copy sites: CommonBodyRaw, AlternateWholeScoped, AlternateDrawingScoped, InlineScoped, InlineStored, AnchorScoped, TextBoxScoped and AnchorStored. This corrects the finite missing-site finding Q510. It does not close Q504 or select a working scheduler/type/source patch.

The whole AlternateContent call uses actual namespace_bindings(inherited_prefixes) without extra bare-w fallback, with its borrowed statement-temporary bindings and longer-lived whole raw output. Its actual .ok()? None precedes resolver creation, root/Choice selection and selected drawing closure. Successful earlier temporary work remains after later negative selection, including VML-only negative typed projection. Numeric span equality never merges actual copies. Keep separate full/resolver/lost/encoded operands, actual map alternatives, synthetic default absence as demand only, producer-success staging and old reached errors.

The next finite design scope is shared actual encoded/resolver/full/lost operand selection, actual DrawingML nonvisual/image/chart postscan selectors and typed-sdt early entry versus later child failure. It must specify real callable/event inputs, concrete current reader and existing census consumers, fallible conversion points and exact owner lifetimes without another whole-input scan, competing validator, guessed permission, cached failure or invented finished API. Any newly uncovered real producer returns to INT. Full Q504 remains stopped until that complete shared callable schedule is independently assessed. No SourceReady, implementation claim, funding/provider/formal or final credit follows from this finite adoption.

## Selected Q511 genuine producer test correction

INT fully read the Q511 diagnosis6a0acc35 and independent frame-cache control contractpass1 with zero defects, smells and nitpicks. Select a private test-only revision of the existing q460_current_body_metadata_rejects_held_frame_cache_and_survives_save_reopen. Retain its actual fixture, B/B2 inputs, held model/package, text, section geometry and public save/reopen assertions. Add the ordinary serialize comparison as an explicit None negative. Obtain baseline through existing Document::canonical_source_from(&model, None), observe actual Result and Some record, then require exact qualified bytes/model Some(true). After the existing Body-only mutation, require qualified old bytes/record versus changed model Some(false). Obtain current output through canonical_source_from(&changed, Some(&old_record)), require actual B2 and fresh qualified Some(true), then old record versus different current bytes None. No direct part assignment, parsed-model substitution, new helper, production policy or expectation weakening is selected.

The fresh candidate must preserve every production byte and every other test body/assertion, retain full before/prepared images and exact directional/roster proof, and receive independent changed-source assessment before Root overlay/type/strict/affected execution. Any real normalization or missing/false qualification remains its first failure. Original saved104 remains immutable. No semantic GREEN, full feature or funding/provider/formal/final credit follows from selection.

## Q-S961-INT-512, genuine canonical comparison differs from supplied model

The Q511 test-only correction passes actual Native alltargets check70456/c1042c, strict and LIB compile11369/d8f0c0/eca3d4 without diagnostics. Saved105 executes the corrected control through its ordinary None negative and actual canonical_source_from Result/Some, then the qualified exact-model comparison fails at prepared Native document.rs:59365: actual Some(false), expected Some(true). This is a later genuine comparison mismatch, distinct from saved104's unqualified None. No Body mutation, current-output or public save/reopen assertions run, and the two remaining controls are unrun.

Adopt INT remediation: diagnose the exact canonical producer/model field or child correspondence that makes the real qualified comparison false before another repair. Preserve actual record association and complete child qualification, original supplied model, canonical bytes, namespaces and old errors. Do not replace the input model with a parse, weaken Some(true), assign proof fields or infer a production metadata regression from this output alone. Use actual existing source owners and, only if necessary after a concrete diagnostic design and independent assessment, a bounded test-only observation of genuine compared fields. The failed source/executable/runtime epoch stays immutable. No additional source patch, expectation change, Source grant, funding/provider/formal or final acceptance follows from registration.

## Q-S961-INT-513, concrete image-selector module boundary

Independent image-postscan contractpass1 reports one defect, zero smells and zero nitpicks. The finite proposal names document.rs as its second consumer, but its exact drawing.rs state/action/slot/value declarations remain module-private. The proposed relationship-attribute namespace adapter also lacks a concrete signature and selected shared physical-rule join. See supporting CONTRACT508b058d lines19-88 and .claude/reviews/F-X352-q504-image-postscan-contract-pass-1.md. The current numeric/event/value/duplicate/error ordering otherwise matches the frozen owner. This is a pre-code callable contract defect, not an executed compiler failure.

Adopt INT remediation: specify exactly the crate-private types and methods needed by the existing document census, preserving private fields and private ordinary reader adapter. Specify the exact document-owned attribute predicate and its shared canonical/physical namespace rule, with explicit-prefix requirement and no default-namespace application to attributes. Keep signatures within the strict argument limit, actual lifetime/decoder/physical_since operands, and no new public API, wrapper framework or competing namespace validator. Preserve all selected ordering and keep actual context delivery, constructor/nonvisual release and full scheduler stopped. Independently assess a fresh corrected supporting revision before any source selection. No source lease or funding/provider/formal/final credit follows.

## Selected Q512 distinct normalization and metadata fixtures

INT fully read diagnosis4270e17d and independent qualified-model mismatch contractpass1 with zero defects, smells and nitpicks. Adopt the decisive source-backed writer-added wp mismatch without claiming it is the only differing field. The genuine canonical record certifies its own bytes and does not normalize the supplied input model. Preserve the actual saved104/105 failures and their unvisited tails.

Select a private test-only candidate in the existing Q460 cache-control body. Preserve the EXACT original w+k XML input as a separate labelled normalization negative, open it through the genuine package loader, obtain its actual canonical_source_from Result/Some record and actual proved_document_context. Assert that the supplied model lacks the wp extra namespace and the real shell contains canonical wp, then require its genuine complete comparison Some(false). Do not replace or mutate that model from the parse. This negative is a new prospective assertion, never a relabelled past pass.

For the existing positive, Body B2 mismatch, fresh-current positive, old-record/different-bytes None and public save/reopen/held assertions, use a DISTINCT real imported fixture with explicit canonical xmlns:wp present from the start. Preserve its same k root/Body metadata, text, final section and all existing assertion statements. Keep ordinary serialization None and all genuine canonical Result/Option checks. Existing writer/parser namespace ordering and late-w14 policy remain unchanged. No guessed extra declaration, part injection, comparator change or model substitution is selected. A further real false/None or child mismatch is the next actual failure, not permission to weaken Some(true).

Prepare only this existing Native test in a fresh full-image/inverse/protection/roster/PINS packet, with every production byte and other test unchanged. Independent changed-source assessment precedes overlay/type/strict/affected execution. No diagnostic or product helper, full feature or funding/provider/formal/final claim follows from selection.

## Selected finite Q513 image callable correction

INT fully read the original image contract508b058d, corrected callable contract5414bc9f and independent image-postscan contractpass2 with zero defects, smells and nitpicks. Adopt Q513's exact crate-private ImagePostscanState, ImageElementNamespace, ImagePostscanAction, BlipRelationshipSlot, BlipRelationshipSlots and substantive methods plus read_blip_relationship_value. Preserve their private fields and ordinary private NsReader adapters. In document.rs the exact five-input capture_namespace_prefix_matches(prefix, namespace, state, pool, physical_since) owns the original canonical/physical rule, shared by existing six-input constructor_namespace_name and four-input image_relationship_attribute_is_selected(name, state, pool, physical_since). The latter requires an explicit nonempty prefix, excludes namespace declarations and uses the real fixed R namespace, never default namespace for attributes.

This closes Q513's finite interface defect at proposal scope. It does not select product code while the census delivery consumer is unavailable. Original image state/value/duplicate/Start/Empty/End/EOF and Result/Option ordering remain binding in the pinned supporting contracts, including real ownership and decoder temporary costs. The next finite design scope is the actual per-attempt post-closure effective namespace, decoder, physical_since and physical versus closure-injected literal provenance at those existing consumers. It must identify concrete current owner/context inputs and exact event release prerequisites without a second reader, copied validator, new authority or invented available helper. Actual constructor/nonvisual/chart/sdt scheduling and full Q504 remain stopped. No source lease, SourceReady, funding/provider/formal or final qualification follows.

## Selected next Q504 physical declaration observation design

INT fully read context-facts contractebaae2da and independent image-context contractpass1 with zero defects, smells and nitpicks. The concrete numeric-census gap is LD8950-8974 entering decoded namespace pairs with literals=None, which existing enter interprets as true. The qualifier separately observes raw versus decoded attribute spelling at LD4271-4296. This is the already disclosed delivery stop, not a new executed product defect or another Q-ID.

Select only the next finite supporting design for event-local literal observation and transport at the same existing declaration entry. It must specify a shared actual raw-versus-decoded decision with the qualifier, concrete current event/state/pool inputs, exact Start/Empty/End scope restoration and checked metadata/storage/drop/error costs. Existing decoded numeric classification, counts, reached resource/namespace errors and constructor qualification must retain their old behavior. Do not globally flip None to Some flags and assume neutrality. Any required distinct actual namespace view or temporary flag storage must have explicit existing consumers and exact costs before source selection.

No second input reader, duplicate namespace validation/decoding algorithm, fabricated physical_since, guessed predecessor success, new registry/Source fact, Original namespace allowance, renewed input or grant is selected. Per-attempt capture boundary, predecessor closure membership, fresh decoder and constructor/nonvisual/chart/sdt release remain separate unresolved inputs. Return concrete incompatibility before code rather than claim the new observation closes full delivery. This selects supporting contract work only, with independent assessment before any product patch or new metadata representation.

## Selected next S1 retained-content and envelope join design

INT fully read finite boundary contractadcafb81 and independent validated-empty boundary contractpass1 with zero defects, smells and nitpicks. Adopt the exact two scoped/byte post-recursive-copy consumers and their actual before/after effects. The general extractors remain nonempty-only. TemplateReplay currently carries raw bytes and optional Source, while item absence excludes a final direct section and proves neither retained gaps nor current envelope disposition. No empty-capable API is selected by those facts.

Select only a concrete supporting design for the real selected-copy producer handoff in existing template.rs and document.rs. It must join retained scalar/block/gap/opaque/reference-only content, actual enclosing versus copy-payload root/Body metadata and final-section authority, valid destination omission and the same current operation/Source/map/work. Derive facts during actual production or the existing physical selection work, without rerunning evaluation, adding a competing scanner/validator or inferring authority from raw length, source presence or equal original headers. Specify exact private result/owner/lifetime/storage/cost only when grounded in genuine producer facts.

Keep both actual post-replay branches, all already incurred import/companion/copy/wrapper effects and reached errors, old general admission, table-row/cell routes and separate C correspondence policy. S1's count1/b1, root/Body/final section, held state and save/reopen remain acceptance. S2 retains its paragraph-owned sections. Missing, duplicate, malformed, opaque/foreign/reference-only, wrong Source/sticky and section-inclusive cases require discriminating controls. Return a concrete producer/operand stop before any product scope or empty signature that these facts cannot justify. This authorizes supporting contract work, no source lease or Source/grant/provider/formal credit.

## Q-S961-INT-514, observation allocation refusal owner and priority

INT fully read failure-owner contract7539b18f and independent observation-failure-owner contractpass1 with zero defects, smells and nitpicks. Register this explicit new error/work-boundary decision under F352 Q504. The actual producer graph cannot preserve priority over every hypothetical unvisited constructor/root error while also completing exact accounting before scoped closure output and interval/work commit. Q492 invalid-interpretation deferral does not solve unavailable allocation metadata for otherwise valid input.

Adopt recommendation A. A private CaptureObservationAllocation status on existing ConstructorFailures records only NoRefusal or actual reserve Refused, never an Error payload, Source fact or completed physical view. Refusal is monotonic through actual offset/insertion transforms and cannot be reset by equal bytes, another Source or a manual initializer. The original numeric walk and every reached old validation continue unchanged. NoRefusal alone never authorizes an incomplete context or schedule.

Select the exact new Resource diagnostic: namespace observation metadata allocation unavailable. The substantive finish_capture_observation_allocation returns WordSourceResult<()> and constructs WordSourceFailure::Resource(OxmlError::InvalidValue(...)) only at the actual completion owner. Ordinary, reader, Field and with_constructors paths finalize after the existing classified weighted loop and checked arithmetic, before AdmittedWordSource/source-map construction. Scoped prepare finalizes in its actual prepare_part body after reached local old range/union/attribute/capture/insertion guards and map/constructor offset Results, immediately before closure.write and before interval/work commits.

Preserve each actual error conversion: raw admission catches only Input, Field registry records Resource, direct parsers retain the existing OxmlError conversion, and scoped preparation introduces no invented registry write. All reached old errors and old-versus-old order remain intact. This NEW metadata Resource may preempt unvisited later weighted or actual constructor/root errors. That priority change is intentional and must be disclosed in source review, HLD/risk/consumer records and the eventual separately labelled behavioral commit. It is not strict priority preservation or an existing allocator-failure result. No copies, Source escape or accepted underaccounted success may precede required completion.

This selects the finite A policy and incorporated contract below, not product source or full Q504 readiness. The incorporated author-phase choice text is historical, with A selected by this section and B unselected. Exact actual consumer/initializer/transform inventory and new field/storage costs remain required before code. Physical view, per-attempt boundary, predecessor closure membership, decoder and constructor/nonvisual/image/chart/sdt release are separate unresolved inputs. No new quota, public API, cached failure, duplicate constructor/reader, Source renewal, F353 carrier assumption or baseline update is permitted. No source lease, funding/provider/formal or final credit follows.

### Incorporated observation allocation completion contract

# Q504 observation allocation completion and error frontier

## Authority and bounded recommendation

Normal supporting read-only author design, not independent review or product lease. Read literal-observation CONTRACT11b86a9f, its independent pass1zero, actual frozen admission/constructor consumers and selected sole F3525be97dd3/progress0c5de3bd. The existing event observation and scope storage proposal remains unchanged. This packet proposes its outward allocation-status owner and identifies a real incompatible stronger priority requirement.

INT recommendation A below is explicit new metadata Resource refusal BEFORE a copy can escape with incomplete accounting. Preserve every reached old error and old-versus-old sequence, but disclose that this new failure can precede unvisited later weighted/constructor/root errors on the scoped prepare path. This is not yet selected policy. If full old-constructor-before-new-error priority is mandatory, choice B keeps source blocked instead. Root and a different independent assessor must decide before implementation.

LD/LT denote the exact frozen document0e1af9ac/text5d96e658 in PINS. The actual tuple producer is plan_capture_with_context at LD8919, called by plan_original_capture_records at LD8900. There is NO inspect_word_input symbol in this frozen source. That task shorthand must not be represented as an existing callable.

## Existing actual admission graph

| Actual owner | Existing order and returned representation |
| --- | --- |
| plan_capture_with_context, LD8928-9280 | Old constructor qualifier first, then numeric declaration/capture walk, then (ConstructorFailures, OriginalCaptureWork) |
| admit_original_capture_records, LD9283-9294 | Plan, old capture work.admit, return ConstructorFailures |
| admit_word_input, LD9472-9485 | Old capture admission, then admit_word_input_classified |
| admit_reader_source, LD9328-9349 | Reader-role plan, old capture.admit, then classified weighted admission |
| admit_actual_field_reader, LD9420-9451 | Same plan/capture/weighted order, then registry-aware failure mapping |
| admit_word_input_classified, LD9556-10200 | Existing weighted envelope/event walk and checked context arithmetic, then AdmittedWordSource with constructors Arc and source map |
| ScopedWordOperation::prepare, LD8615-8746 | Plan, actual interval/attribute/namespace/insertion arithmetic and old capture/insertion limits, actual map/constructor offset Results, closure.write, then interval/work commit and returned bytes/facts |
| document_block, LD8757-8788 | prepare first, then real wrapper/source map, weighted admission with returned constructors, then actual document constructor |

All routes must be covered. A finalizer only on ordinary admit_word_input misses the real operation producer and its already materialized output. No new registry, Source or duplicate scan is needed to observe this graph.

## Concrete private status owner

Propose a single private two-state enum and one field in EXISTING ConstructorFailures:

```rust
#[derive(Debug)]
enum CaptureObservationAllocation {
    NoRefusal,
    Refused,
}

// Additional private field in existing ConstructorFailures:
// observation_allocation: CaptureObservationAllocation

fn finish_capture_observation_allocation(
    status: &CaptureObservationAllocation,
) -> WordSourceResult<()>;
```

NoRefusal means ONLY that attempted new literal-flag reserves have not refused. It does not mean physical context, predecessor membership, decoder or full schedule is available. Refused means an actual new flag try_reserve_exact failed. Do not retain TryReserveError or a constructed OxmlError. No cloned Arc/permission token is needed for this status. The new enum has no public API or owned buffer and no speculative generic framework.

The numeric tuple producer records its local status while continuing ALL old validation and classification. On a new observation allocation failure, store None only for that scope's observation, set status Refused monotonically and drop the actual reserve error immediately. Do not overwrite an available earlier flag, skip old work or retry. Old qualifier/numeric/namespace/resource errors continue to return through their existing question marks. If the old walk returns Err, that actual old error wins and no allocation status escapes. If it succeeds, move this status into the returned ConstructorFailures field.

The private fact field remains attached through actual with_original_offset/after_insertion transformations and their existing errors, with no reset to NoRefusal from matching bytes or another Source. Ordinary reusable constructors can escape admission only AFTER their producer's finalizer has succeeded. Any existing manual ConstructorFailures initializer must initialize NoRefusal for its actual no-new-observation path, not manufacture completed physical metadata. New production initialization and source census require independent assessment before source selection.

The finalizer owns the new Result. NoRefusal returns Ok. Refused constructs an actual WordSourceFailure::Resource(OxmlError::InvalidValue) with a fixed diagnostic identifying unavailable namespace-observation metadata allocation, and returns Err. Exact wording is a Root-selected behavior choice before source. It must not become Input, None, false literalness, an empty schedule or a successful AdmittedWordSource. Standard String/error construction follows existing resource-error conventions, with no promise of recoverability after a fatal process allocator abort.

## Recommendation A, actual two-frontier completion

For ordinary and reader/Field admission, carry the status through old capture work.admit and the complete existing weighted loop. Finalize in admit_word_input_classified after its existing copy_nodes/context multiplication and copy_bytes addition at LD10175-10182, projected_aliases computation and successful xml.len evaluation, BEFORE creating the returned AdmittedWordSource/source-map Arc at LD10191. Keep all old fallible operations before this new refusal. This changes only where an actual NEW observation allocation failure is surfaced, not the order of old failures. The finalizer must be part of this concrete classified owner, covering ordinary, reader, actual Field and with_constructors adapters rather than an optional caller convention.

At the scoped prepare producer, finalize after its existing old original-range, origin, union, capture/insertion limit checks AND actual source-map/constructor offset transformations at LD8726-8730, immediately BEFORE closure.write at LD8731. It must return before any newly closed owned XML is produced and before self.ranges/source_bytes/attributes/namespace sets/capture_needed/insertion_needed commits at LD8732-8745. Actual already pooled declaration effects and old fallible checks remain at their old locations, not rolled back or claimed absent. This is a local preparation refusal, not an atomicity upgrade or phantom refund.

No Refused constructor facts or closed source may be returned from prepare. Subsequent with_constructors admission observes NoRefusal and completes its old work. Future new scheduler contributions cannot be released on status Refused, and a failed flag observation must not be accepted as a zero copy requirement. Successful NoRefusal alone also cannot release a schedule with independently unavailable physical context.

For resource mapping, retain actual paths. admit_raw_word_source at LD9359-9362 propagates Resource and catches only Input to None. record_word_source_failure at LD9454-9468 records Resource in the actual optional FieldOriginRegistry, while Input remains nonsticky. Direct public parsers convert WordSourceFailure into the existing OxmlError at LD312-316. Scoped prepare already returns Result directly, so do not invent a new registry write there. New metadata failures must follow each actual owner's existing error conversion, not classify by message text.

This is a concrete new internal allocation-failure frontier, not an already implemented API. It needs an explicit intentional error/work-boundary rider and source/consumer inventory before code. There is no extra input pass and no model constructor is run merely to discover what error would have happened.

## Exact stronger-priority incompatibility and Q492 distinction

Ordinary CT_Document::from_xml admits at LD14454 before actual from_xml_admitted parsing. Its real document-root nonnamespace attributes decode at LD14525-14529. The actual Body root capture is later at LD14562-14563 for Start and LD14604-14605 for Empty. Therefore even the ordinary post-weighted metadata refusal can precede an unvisited actual root value error. The scoped prepare path can additionally refuse before the later document_block weighted pass, because its real closure.copy/commit already occurs first.

A valid document with new observation reserve failure may otherwise construct successfully. Deferring that failure until after full constructor success would allow unqualified copies or operation commit before exact capture completion. Running the full old constructor once early would need the very admitted/copy budget being completed, add a model construction or second decode, and change actual effects. There is no existing typed authority that resolves this cycle. An old invalid root together with Refused status illustrates the priority conflict: old root error is unvisited under A, not suppressed after being reached. This is a new hypothetical failure interleaving, not an executed allocator experiment or shipped defect.

Q492 does NOT provide a reusable solution. BodyCaptureCensus::DeferredInterpretation at LD2515-2548 is restricted to actual new Body value/name primitives. It commits no new demand/facts for that component, continues old admission and relies on mandatory actual capture_body_root_attribute_record at the same immutable Body opening. That actual primitive necessarily re-encounters its invalid interpretation after the earlier real root error. New observation reserve failure has no guaranteed later existing constructor Err. A perfectly valid input could succeed while metadata stayed unavailable, so reusing Q492 deferral as successful final census would accept underaccounted copies. No cached failure or ConstructorFailures sidecar containing an error changes this dependency.

## Two bounded Root choices

A, recommended: select the explicit new Resource frontier pair above. Every actually reached old namespace/resource/root error and each old-versus-old sequence stays intact. New metadata refusal may preempt UNVISITED later weighted or actual constructor/root errors. No invalid copy escapes and no source/model is created to establish its hypothetical error. Cost is one small enum field in constructor facts plus the previously proposed flag storage/reserve attempts and exact existing old validation before refusal. No new quota or allowance is added. Error message, affected private call sites and consumer/HLD/API risk disclosure require selection and independent review before source.

B: require full old constructor/root priority over any new metadata refusal, and retain Q504 source STOP. Do NOT add this status or the new flag storage under that policy. There is no bounded compatible completion frontier in the existing graph without another mechanism, an allocation-free derivation proved on the existing owners, or an explicitly wider producer-order change. Cost and behavior remain the current unresolved implementation, not a repaired fallback. No late-budget constructor, second reader, fake Source, renewed credit or guessed old error is an allowed workaround. A future different mechanism needs its own exact evidence and assessment, not an assumed free flag vector.

These choices are intentionally observable: A introduces a named new refusal before some old unvisited errors on real producer boundaries, while B preserves current behavior and leaves completion unavailable. Root can adopt A after independent review without asking the user, consistent with standing rulings. This packet does not itself select it.

## Residual stop and verification obligations

The new status is NOT the physical observation view, root/capture boundary, predecessor closure membership or fresh decoder. Those original stops and constructor/nonvisual/chart/sdt scheduling remain separate. No complete eight-site exact demand is supplied here. No Finalizer success can grant Original input or namespace allowance or certify missing per-attempt data.

Future source controls must distinguish actual new reserve failure plus later old census/weighted refusal, the selected early new refusal plus unvisited root error, valid otherwise-successful input refusal before closed output/commit, direct/raw/registry error conversion, normal success parity and held operation effects appropriate to each reached frontier. No fake OOM, capacity-overflow-as-allocator failure or changed baseline is proposed. Scope is existing lower document.rs plus its existing tests and actual consumers, no new module/type API/reader/framework. Exact scope/layout/capacity/drop and error-owner source census is due before any source lease.

Only this supporting HND/CONTRACT/PINS packet was written. Old packets, failed epochs and49 baselines remain immutable. No source/live/target/Rust/formatter/shared/controller/process/probe/held-tree or execution occurred. No SourceReady, repair, funding/provider/formal/final acceptance.


## Selected bounded Q504 physical view and decoder contracts

INT fully read the physical namespace view contract cfa890a9 and independent pass1 with zero defects, smells and nitpicks. Adopt its shared five-scalar canonical/depth/literal policy and separate borrowed physical view as a design proposal. The historical five-input bool prefix and six-input constructor adapters remain unchanged. The new unimplemented Q513 attribute adapter becomes two-input Option<bool>, with Unknown distinct from false. A separate current event covers Empty before scope push. Inherited bindings and retained part updates remain Unknown. Actual complete selected post-closure additions, physical boundary and predecessor transport are still unavailable. No source lease or completed scheduler follows. The next supporting selection examines the real existing closure membership producer, without a second input reader or treating candidates as actual additions.

INT fully read decoder contract a7c1f5a1 and independent pass1 with zero defects, smells and nitpicks. Adopt only its actual resolved-build applicability proof: saved107 used quick-xml0.41.0 with default=[] and no encoding feature, so the existing pre-read decoder and actual fresh postscan decoders are UTF-8 throughout this graph. Use that genuine existing operand and existing value primitive if the future call is otherwise proven. This supplies no geometry, namespace or scheduling proof. Any changed resolved feature graph invalidates this applicability proof. The encoding-enabled/downstream feature-general decoder transition remains explicitly unresolved. Do not silently narrow supported inputs or claim final all-feature qualification from this finite build.

Q514 A remains the selected new observation allocation failure policy, including its explicit priority over unvisited later errors. NoRefusal grants no physical context, Source input or funding. The full provider and final gates remain pending.


## Selected next payload provenance and namespace producer designs

INT fully read and adopts the finite S1 surviving-interval contract0ec55159 and independent pass1 with zero defects, smells and nitpicks. Every nonzero actual surviving payload gap stays retained, including whitespace. Genuine generated Body factories know payload bounds, but current returned program/replay state does not transport that association. Select the next supporting concrete scalar field/result inventory and local Body-only no-payload versus retained-gap result design. The existing compose_sources candidate is fallible and supplies no automatic placement or metadata acceptance. No whitespace omission, source lease or repaired S1 is selected.

INT fully read and adopts namespace selected-binding producer contract9439a498 and independent pass1 with zero defects, smells and nitpicks. Its real event selector uses capture-local declaration presence and ordered first-match candidates, unlike global census scopes or later physical literalness. Complete selection and successful materialization remain separate. Actual candidate owner, boundary, predecessor lineage and old error release remain required. Examine a supporting causal queried-prefix alternative to the unimplemented complete-additions view, since a current actual prefix use may establish its own selected dependency. This is a design investigation only. It does not select partial membership as complete, relax Unknown, alter existing error order or supply the missing producer.


## Selected Q504 causal QName alternative and private index prefix

INT fully read causal QName contracteabfb73c and independent pass1 with zero defects, smells and nitpicks. Adopt its conditional QName-local alternative for the prospective census consumer. This explicitly supersedes the earlier complete-additions requirement only for actual Start/Empty element and explicit attribute QName uses covered by that proof. It does not label a partial required set complete or supply any missing producer. Unrelated arbitrary-prefix queries retain the earlier complete-context requirement.

Select the proposed private CaptureQNameKind, borrowed CaptureCausalAttemptBindings and CaptureCausalNamespaceView shapes, four-input capture_causal_qname_matches and optional current-event observation for genuinely matched End as the design surface. No constructor or delivered attempt is available yet. A matched End requires the same accepted opener and actual pre-leave scope. Unknown stays distinct from false. Nonvisual Unbound is actual Attribute.key.prefix().is_none() on real yielded attributes, with explicit prefixes distinct from no prefix. The old decoded MC/xsi selection policy stays unchanged.

The shared three-input external_binding_index_for_use(prefix, internally_declared, external_bindings) -> Option<usize> owns only the actual internal-presence short circuit and first candidate position. Select an isolated existing text.rs private source feasibility prefix for this kernel and its ordinary record_external_prefix_used caller. Preserve actual current/ancestor presence calculation, conditional candidate scan, required-index deduplication/push, all old Result consumers and drop points. The future numeric consumer, new view types and query remain unimplemented in this source prefix.

Use genuine ordinary selector and closure controls for candidate first match, unused candidates, internal shadow, known MC/xsi dependencies, default element versus explicit attribute and old selected-value errors. Preserve old source/tests and use a separate F352 frozen tree/target, never the F362 tree or target. Full source proof and independent changed-source assessment precede Root overlay and scoped execution. Actual capture boundary, complete ordered candidate owner, predecessor lineage, pool borrowing and successful planning/release remain mandatory and unavailable. Q514 does not reorder old semantic errors. No Source/input/funding/provider/formal/final grant or full scheduler completion follows.


## Q-S961-INT-517, late replay geometry operand

Register independent scalar payload contract pass1 D1, one defect with zero smells and nitpicks. The proposed late helper cannot borrow the whole output after the old byte splice moves output.raw. Adopt INT recommendation automatically: capture the actual output length as a scalar before that move and pass it to the same four-input geometry owner after all old successful Results. Capture the Copy retained-contribution flag separately where needed. Do not clone bytes or compute and publish successful geometry early. Original proposal and review remain unchanged. Corrected supporting revision2 awaits independent pass2. No source lease or nonzero-gap acceptance follows.


## Selected S1 scalar provenance and zero-only boundary contract

INT fully read corrected contracte8de0f59 and independent pass2 with zero defects, smells and nitpicks. Q-S961-INT-517 is resolved at the proposed callable boundary. Adopt the scalar fields on existing Program and Replay, genuine factory association and checked current-owner rebasing, complete initializer/clone/reacquire inventory and actual contribution fold from that corrected contract. The four-input replay_generated_body_payload receives current, replacement range, saved output_len and final rendered_len. Capture the actual length before the old byte move and compute geometry only after existing successful Results.

Select the proposed shared authoritative_body_items and concrete byte/scoped copy stages, plus the two fixed template-only Option-returning producers for genuine zero payload at the two authorized post-replay callers. The exact old physical scans and prior wrapper/Source/import effects remain reached. None requires actual physical Body container, internally generated current association, zero payload and no retained contribution. General helpers stay nonempty-only. Every nonzero gap and unsupported or unknown association retains its old outcome. No fake empty Source, whitespace omission, early success or work refund is selected.

This is bounded design adoption. Product preparation waits for the separate nonzero-gap section/placement join so that related Native changes and meaningful cases can be qualified together. All original S1 success, metadata, held state and save/reopen criteria remain due. The zero-only proposal supplies no observed S1 repair or Source readiness. Q514 does not authorize a new S1 metadata failure policy.


## Q-S961-INT-519, candidate overlay gate and permission notation

Register the Root setup failure before causal-index overlay. The expected roster spells permissions as 0644 and 0755, while the initial guard compared Git mode strings. That guard stopped before source mutation. Root then incorrectly launched dependent checks, which completed over the unchanged baseline. Preserve those actual results in the separate preoverlay-baseline epoch and give them no candidate qualification credit. Adopt the correction automatically: compare actual permission bits with the expected octal suffix and launch Cargo only after the separate overlay result succeeds. Corrected actual overlay7e7f3929 authenticates all5567 before/after bytes and permissions. Candidate checks are a new separate epoch.

## Q-S961-INT-520, retained-gap parser-fidelity acceptance

INT fully read retained-gap contract16f89009 and independent pass1 with zero defects, smells and nitpicks. Adopt recommendation A automatically under the standing user ruling. In the genuine generated-copy payload and actual physical Body destination, permit only the same-walk witnessed no-element XML-S Text/CData, numeric XML-S references and actual parser-yielded Comment/PI. Copy every selected byte verbatim. Any element blocks before sectPr filtering. Unsupported or uncertain classification keeps the old path. Old reached decoding, Field, scan, source, map, sticky and copy errors remain actual Results in their existing order.

This is an intentional local acceptance change from the old blanket no-item error. It follows the existing parser's Comment/PI behavior and supplies no complete lexical validator. Parser-tolerated malformed miscellaneous spellings can therefore newly pass this narrowly witnessed branch. Do not claim every former miscellaneous no-item refusal is preserved or general schema validity. Do not enable new parser checks, trim bytes, copy another validator or add a second reader. Preserve this limit in the eventual review, HLD and labelled behavior commit. B remains an unselected alternative.

Select the concrete stack BodyGapObservation, same-walk scanner/direct-selector private signatures and exact Option-returning byte/scoped copy frontier described in contract16f89009, joined with corrected scalar contracte8de0f59. The observation is read only after all old selector Results finish. New reference-classification failure blocks this new success branch without replacing an old error. Scoped success uses the same real compose_sources producer and all subsequent repeat/finish effects. Actual Body provenance, final-section authority and non-Body placement remain separate. No Source/input allowance or funding grant is created.

Permit one isolated existing Native document.rs/template.rs private source feasibility candidate for that joined contract, with complete old-caller and test protection, all original S1/S2/C inputs and assertions retained, genuine new byte/scoped/placement/refusal controls and independent changed-source assessment before Root execution. This source preparation remains separate from formal implementation approval and supplies no observed S1 repair or final acceptance.


## Q-S961-INT-521, mechanical private scanner arguments in old tests

Register the source-protection conflict between the selected scanner signatures and literal old-test byte preservation. Existing test calls at the frozen Native source lines65035 and65059, among other inventoried sites, require the newly selected final observation argument. Adopt the smallest correction automatically: add only final None to those actual old private scanner calls. Preserve every old input, assertion, diagnostic and other control flow. No forwarding-only compatibility wrapper is selected.

The source packet must enumerate every mechanical call-site edit and prove the complete old test tail after reversing exactly those edits. Do not claim literal byte identity without that inverse. All original S1/S2/C bodies remain exact unless an actual selected signature call requires that same mechanical argument, which must be listed. No other old-test modification or expectation change is authorized. This clarifies source protection without changing product acceptance or the selected scanner policy.


## Q-S961-INT-522, namespace transport strict arity

Register independent attempt-local producer pass1 D1, one defect with zero smells and nitpicks. Appending the proposed pending closure creates eight inputs against the actual strict seven-input limit. Adopt INT correction automatically: replace the existing inherited slice argument with a private cohesive CaptureNamespaceInput containing that same borrowed slice and the actual optional pending FragmentNamespaceClosure borrow. Preserve seven inputs, all old qualifier/state operands and the three real caller lifetimes. Do not add a lint allowance, forwarding wrapper, cloned vector or pretend the still-missing consumer is implemented. Corrected revision2 awaits independent pass2 before selection.


## Q-S961-INT-523, complete checked-reader caller inventory

Register independent attempt-local producer pass2 D1, one defect with zero smells and nitpicks. Q522's seven-input correction is sound, but the claimed caller inventory omitted admit_reader_source at frozen lower document.rs9333. Adopt INT correction automatically: include its actual empty inherited slice and root_closure=None while preserving Some(reader), qualifier/capture, subsequent weighted admission and existing error/drop order. All four direct calls are now listed. No new reader, operation or namespace authority is introduced. Corrected revision3 awaits independent pass3 before selection.


## Q-S961-INT-524, actual sticky-wrapper control diagnostic

Register the first joined Body-gap runtime failure at Native Template6249. Native check, strict lint and compilation passed. Original S1 and S2 passed, as did the new byte/scoped valid-gap and ineligible-gap controls. The fifth sticky-wrapper test received an actual compose_sources error, then failed its message substring assertion. The actual error text was not printed. The four later requested bodies were not run.

Adopt INT recommendation automatically: trace the actual repeat-source exhaustion and mandatory wrapper-copy error producers before selecting a correction. Qualify the real error variant and resource classification, rather than assume every earlier error was resource refusal. Preserve the actual operation, Source identity, wrapper frontier and old reached work. Correct a wrong new-test premise only when source evidence establishes it, with stronger real error assertions and diagnostics. Do not force production wording, weaken to generic is_err or manufacture refusal state. Preserve saved114 and its failed epoch unchanged.


### Q524 selected combined test-only correction

INT fully read diagnosis contract287616c0 and independent contract pass1 with zero defects, smells and nitpicks. The actual sticky error producer canonicalizes its local diagnostic to OxmlError::InvalidValue with payload normalized result exceeds its preflight source work. This is a source deduction, not a captured historical error. Adopt the combined alternative: retain the same bounded repeat operation and source, capture the first actual error with find_map, print its Debug value and assert that exact variant and payload. Print and assert the mandatory wrapper error identically. Preserve production bytes, all other controls and original C/S1/S2. A different reached error stops for diagnosis. No intentionally failing diagnostic-only epoch is required. Independent exact source assessment precedes Root execution.


### Q523 corrected namespace transport and first-choice representation

INT fully read independent attempt-local producer pass3 with zero defects, smells and nitpicks. Adopt corrected contractd6a13dae: all four real callers, including checked reader admission with empty inherited bindings and no pending closure, retain their actual qualification, admission, reader and drop order. The seven-input cohesive borrowed namespace argument is a design only. Successful per-attempt candidate, context and release remain required before source installation.

INT fully read representation contractcce95e6f and independent pass1 with zero defects, smells and nitpicks. Adopt its concrete borrowed Pairs/Encoded cursor design with one first-prefix loop, actual original owner index and borrowed URI. Pair indices retain old required-output ordering. Encoded indices retain original String positions across skipped undecodable entries. Internal declarations short-circuit before candidate traversal, and the first foreign or empty URI remains the first choice. No vector copy, duplicate selection policy or new generic is selected. Source remains blocked until both genuine consumers exist together and the encoded attempt context and successful release are closed. Pending pooled closure indices are not an assumed third candidate form.


### Q524 corrected focused runtime qualification

The two-edit candidate received independent source pass1 with zero defects, smells and nitpicks. Actual Native check, strict lint and LIB compilation passed with zero compiler diagnostics. Saved115 and runtime40 manifest705f66c1 record all nine exact focused bodies passing. Both first repeat and mandatory wrapper errors were actually printed and matched as the exact canonical InvalidValue. Independent runtime pass1 has zero defects, smells and nitpicks, fully read and adopted. This closes the bounded Q524 new-test premise finding. Saved114 remains a historical failed epoch with unprinted error values. Original C still returns its correspondence refusal and passes only its observation and atomicity branch. No full F352 or Q504 completion is implied.

## Selected Q504 reservation architecture design direction

INT fully read release-joins contractd789788c and later-consumer contract3b3d0c04, each independently assessed with zero defects, smells and nitpicks. The eight actual success continuations occur after substantive early capture admission. Existing negative qualifier facts cannot certify their later success. A later-success observation cannot make the already completed early comparison exact. Retain this concrete incompatibility instead of adding an unused receipt or pretending the old contract is satisfied.

Select the independently assessed pre-materialization alternative as the next DESIGN direction only. Preserve all existing early admission, allowance, original input union and weighted checks. For the newly missing namespace-copy component only, design a real same-operation cumulative reservation at each actually reached existing closure discovery and exact-length frontier, before that output allocation. This intentionally replaces the earlier requirement that this new component be fully counted by the completed early census. Earlier no-late-budget statements remain binding on old checks and prohibit post-allocation checks, while this explicitly selected pre-output reservation is the proposed exception for the new component. Q514 observation metadata allocation policy remains separate and unchanged.

Disclose the resulting schedule change: real earlier constructor or postscan errors can win before the newly reached reservation. Completed temporary copy work remains charged when a later parent returns None or Err. Unvisited dependent copies receive no new charge. No refunds, new allowance, input renewal, changed grammar, unsupported decline or raised limits are selected. This is not the former complete early-preflight guarantee.

Before any source selection, close one actual accounting owner across ordinary, scoped, checked reader, Field and nested consumers, exact partition from old demand with no duplicate charge, input union once, concrete at-most-seven-input callables, borrow and storage lifetime, real discovery allocation and map-failure boundaries, Option versus Result conversion and sticky refusal. Existing FieldXmlEmission and origin registries are not assumed to supply that owner. No future-only fields, second parser, copied validator, error cache, TLS installation or persistent scaffolding is authorized. If that complete mechanism cannot close, stop without source. A separate concrete contract and independent assessment are required. This direction supplies no implementation lease, provider, funding or formal approval.


### Q504 selected five-route new demand partition

INT fully read partition contract03c7c2da and independent pass1 with zero defects, smells and nitpicks. Select the new unit as actual namespace declaration chunks inserted into each reached Common Body raw output: sdt Start, repeated sectPr Start, unknown Start, repeated sectPr Empty and unknown Empty. First typed sectPr is excluded. Empty sdt follows the genuine unknown Empty route. A failed typed-sdt projection still retains the one already-created root raw output.

Use the existing discovery and checked declaration-length calculation. Default chunks cost nine bytes plus escaped URI bytes. Named chunks cost ten bytes plus prefix bytes plus escaped URI bytes. Exclude unchanged raw payload, root canonicalization, old record framing and separate enclosing outputs. Preserve all old run, hyperlink, drawing, comment and main-Body census terms, including conservative opaque-descendant terms. They do not identify these five Body child output allocations. Do not claim every old transient was individually prepaid. No subtraction, refund or per-child input renewal is selected.

Actual physical predecessor declarations can eliminate a new insertion. Generated maps and equal namespace values confer no input credit. Reached reservation remains charged if subsequent map construction or parent projection fails. One real operation allowance, cumulative old-plus-new relation, capacity, sticky refusal and final Result delivery remain separate unresolved owner obligations. No source lease follows this finite partition. Reconcile formerly proposed predictive-census interfaces against the actual new consumers before source, retaining no unused scaffolding.


### Q504 current namespace scope and accounting owner direction

INT fully read scope reconciliation987a03ed and continuity inventory96bb779d, each independently assessed with zero defects, smells and nitpicks. Retain existing pair discovery, decoder, checked writer, maps and all old qualifier/census/admission. For this five-route new component, do not install predictive physical observations, encoded cursor variants, pending-closure transport or CaptureNamespaceInput. The reached main Body uses its actual local override set and the text-box path uses its actual resolver-derived predecessor context. Do not inflate either into a broader namespace promise. The old pair kernel remains used. Historical proposed mechanisms remain preserved, with no unused source scaffolding. Q514 policy is unchanged but its proposed observation mechanism has no instance in this selected scope. Actual new accounting storage needs its own policy.

Select the existing-allocation placement as the next concrete DESIGN direction. Ordinary roots can use their actual facts allocation, while scoped ownership must use the existing operation identity allocation shared across reclassification and constructors=None. Facts identity is not operation identity. Migrate the actual Field and template Weak identity receipts consistently if this direction closes. Enlarged payload and Weak-retained allocation space are real costs, requiring layout, auto-trait, lifetime and final resource qualification. No allocation-free claim or separate hidden heap owner is selected. Complete context signatures and numeric seed/update remain required before source.

Select the recommended swallowed-refusal priority explicitly. Preserve every old reached Err as the returned Err. Only an otherwise successful accepting root becomes the new resource refusal when its shared state records a swallowed new refusal. Ordinary unrelated Option None remains unchanged. Standalone Option and bool roots retain their existing None and false surfaces. Internal projections share the parent's accounting independently of optional Field provenance. Refusal is monotonic without a cached Error payload. Subsequent newly charged Body closure outputs must refuse before their output allocation. Old reached parsing, validation and cleanup work may still occur, and no blanket absence of later allocations is claimed. Final checks precede successful model, read-map, edit or Source publication. Locks end before recursive constructors and output work. This priority is a disclosed policy, not preservation of chronological precedence for every new error over later old errors.

A substantive parser-context design must keep accounting independent of negative constructor facts and provenance without changing their eligibility or manufacturing maps. Retain existing public signatures and at most seven private inputs. Numeric-only admission uses are not new semantic roots. No source, type, SourceReady, provider, funding or formal approval follows until complete signatures, ordinary/scoped seed relation, actual finalizers and meaningful controls are joined and independently assessed.


### Q504 selected bounded numeric and parser-context contracts

INT fully read numeric contractd38ee154 and parser-context contract54f098f9, with separate independent pass1 reports each showing zero defects, smells and nitpicks. Adopt their concrete existing arithmetic and central private-context substitutions as bounded designs. Existing ordinary and scoped capture checks, the distinct scoped insertion check and all old input unions remain unchanged. The new relation uses checked old capture baseline plus cumulative reached Body declaration chunks against the proved same-owner limit. Generated and reclassified scoped buffers supply no new Original credit. The old weighted work tuple and Field normalization allowance are not interchangeable with this capture measure.

Select the proposed additional scoped update frontier for design, conditional on the complete operation-borrow confinement proof: after all old gates and map/constructor-coordinate Results, before closure.write, compare the prospective capture baseline plus already charged chunks against the prospective proved limit. Commit no prospective credit there. Only after the existing write and old commit succeed may the already-checked snapshot replace the same owner's baseline and limit, preserving charged chunks. No lock spans output or recursion. If a context can escape or interleave, this design is not source-ready. Actual caller/type proof remains required.

Select the concrete WordParseContext direction: it owns only the existing optional cursor and separately borrows real accounting and optional Resource sink. Old fact and map eligibility apply only to the cursor. Five Body closures pass the context to the existing substantive discovery and checked writer. Other closure callers retain None. Zero-insertion Body output checks sticky refusal before raw copying. No additional parser, escape calculation or output-minus-input measure is introduced. Ordinary context construction occurs inside the substantive parser that owns its moved admitted input. Scoped context creators remain operation-borrow-bound and never derive a budget handle from Source or Weak identity.

Select the proposed new direct refusal diagnostic Body raw namespace output exceeds admitted source work, classified by its actual new reservation producer. Select the distinct poisoned-owner diagnostic Body raw namespace accounting state unavailable, without trusting poisoned counters, clearing poison or panicking from this new owner. Guards drop before error construction or registry calls. Existing registry poison policy remains unchanged. Actual first-message registry recording has real allocation cost. Neither diagnostic turns arbitrary InvalidValue or None into Resource.

These selections do not close causal ordinary seed, checked-reader wrapper provenance, model-only capacity, any Original namespace-fact extension, Field/revision normalization handoff or complete publication-withholding placement. Public signatures remain unchanged and private callables stay within seven inputs. The no-map, derived-facts, accepted revision, swallowed refusal and exact lifetime/Weak/resource controls remain required. No complete state assignment, source lease, funding or formal approval follows.


## Q-S961-INT-531, normalization identity adapter parent

Register independent normalization-handoff pass1 D1, one defect with zero smells and nitpicks. The proposed mandatory parent input for retain_ordered_field_source_identities_in leaves its actual two-input adapter unchanged. The nested non-scoped revision refresh calls that adapter without a parent, including normalize_pending_fields_in's scoped=false path. This is a static contract callability gap, not an executed compiler failure or the separate independent model-root creator stop.

Adopt the exact smallest correction automatically: add the same mandatory parent to the existing crate-private adapter, retain its origins=None operand and pass both to the substantive _in method. Its actual non-scoped revision caller passes its already supplied parent. Reconcile every actual adapter caller and keep public signatures, old comparisons, error order and private arity within seven. Do not let scoped select accounting identity, create a fresh budget or derive one from Weak or Source. Preserve the original contract and failed review, author a separate corrected contract and obtain independent pass2 before selection.


### Q531 corrected normalization handoff adopted

INT fully read corrected contract5057721a, its complete delta and independent pass2 with zero defects, smells and nitpicks. Adopt the existing adapter's mandatory parent and sole caller correction. Both provenance branches retain their actual Some or None independently of accounting identity. Nested normalizers and capped writers use the real shared parent with the paired temporary work operand where required. No independent model-root creator, numeric capacity or publication gate is waived, and no source lease follows.

### Q504 independent checked-root numeric capacity

INT fully read coverage/seed-choice contractdc06d669 and independent pass1 with zero defects, smells and nitpicks. Select retention of a genuine independent ordinary or checked XML root's already accepted capture limit exactly once as LEGACY NUMERIC RESOURCE CAPACITY. Existing reconstructed wrapper contribution is not represented as physical Original input, and no Source map, Field origin or input entitlement is created from this scalar. Child, derived, reclassified and scoped model buffers retain their local old gates but cannot initialize another owner or renew capacity. This preserves the old zero-new-insertion numeric boundary.

Use capture_limit rather than original_limit as the descriptive private state-field name where the state can hold this legacy checked-root ceiling. Scoped actual Original union still has its existing producer and commit. No independent public model root is invented merely because a later generated reparse has an old local limit. Its outer creator and seed remain required.

The deep-anchor binding witness disproves universal old-fact coverage. Continue concrete investigation of the once-only witnessed Original fact extension under the existing coefficient, as the contract recommends. This selects a design investigation, not an increased allowance or a Source role. No extra credit can be implemented before its real producer, effective binding transport, union and metadata costs are independently closed. The unchanged-capacity alternative and its stricter resource acceptance consequence remain preserved and unselected.


### Q504 selected generic MODEL resource envelope

INT fully read choice contractee9811bc and its independent assessment with zero defects, smells and nitpicks. Select recommended B for generic independent MODEL roots as an explicit new Resource policy: cumulative actual new CommonBody declaration bytes N must satisfy checked N <= checked K*B_model, with the existing K=W_NS.len()+64. B_model counts only actual held raw XML and stored namespace-context byte slots in the genuine entry forest, once per actual immutable owner and storage slot. Original Field plus supplied replacement runs are both entry operands. Generated future output, scalar replacement text, historical counters and normalization allowances supply no credit. This grants no Original or Source role. All actual old local capture, insertion, normalization, depth and strict checks remain independent and unchanged.

Acquire once after the entry's already reached old guards and validation-root scope, before its first charged writer. Empty replacement runs still need the same outer owner. The acquisition is real additional graph and metadata work. New acquisition arithmetic or metadata refusal can precede unvisited old validation errors, whose relative old order remains unchanged. Insufficient or zero eligible bytes with positive demand can newly refuse an operation previously accepted without this new component. This compatibility consequence is selected explicitly, not concealed as an existing old quota. No allowance increase or per-child renewal follows.

The selection is design authority only. Complete actual byte-slot coverage, every public entry and private parent route, finite traversal and shared-storage/cycle treatment, fallible growth, exact borrowing and state moves, finalizers and publication placement still require concrete source proof and independent assessment before any source lease. Retain separately authenticated fixed-record legacy root admission only where it actually precedes the entire independent operation. A serializer-first acquisition remains rejected as circular. The separate Field sink-priority choice remains unselected pending independent assessment.


### Q504 selected separate Body refusal channel

INT fully read sink-choice contractd38ce079 and its different independent assessment with zero defects, smells and nitpicks. Select recommended B: NEW Body namespace refusal and Body accounting poison remain authoritative in their actual shared Body accounting owner and never populate the old Field source-resource sink, including acceptance and retry. Existing old sink producers, checker inputs and statement order remain unchanged. The real paragraph/table/control adapters keep their stored Result or Option, old checker and unchanged fallback order. A caught internal parser error is not described as a root error returned to the caller. A genuinely reached old escaping Result retains its actual priority.

The same new Body owner refuses subsequent selected output before allocation, including zero-insertion output, and guards actual publication and otherwise-successful accepting roots. Keep poison checks, selected diagnostics and short lock lifetimes. Old validation and cleanup can continue under their old guards after new refusal, with no guarantee of zero later allocation or rollback of completed earlier publication. Final otherwise-successful acceptance must still refuse. Do not promote new Body state into the old sink later, clear old sticky state, inspect error text to classify origin or manufacture an Ok edit after withholding installation.

Remove the proposed accounting-only WordParseContext.resource_registry member and its initializer transport, since its new recording consumer is no longer selected. Preserve all actual existing cursor, WordFieldInput and old admission registry duties. This changes a previous proposal, not existing production. Exact actual root/finalizer/context coverage and mutation placement remain source gates. No new state, tag, message cache, public signature, allowance, Source role or source lease is selected. Earlier immutable proposals retain their historical contents and must be reconciled to this controlling selection before any source preparation.


## Q-S961-INT-535, actual early control-constructor refusal anchors

Register the independent F-X352 acceptance-placement pass1 citation nit in S96.1, with zero defects and smells. CONTRACT.md17 cites content_control.rs2514-2517 for an early constructor None, but those lines finish the signature and initialize the registry. Actual projected construction and property-measurement failures return None at2522 and2536. Adopt only those exact source anchors in a preserved contract revision. Keep the actual fallback, separate Body channel, shared-publication guards, local candidate work and single accepting-root finalizer unchanged. No source, numeric producer, runtime, complete root coverage or formal completion follows. A different clean correction assessment precedes further source selection.


### Q504 bounded MODEL slot and writer-operand direction

INT fully read inventory1f561455 and its different independent assessment with zero defects, smells and nitpicks. Adopt the grounded held storage families, typed-owner and actual storage-slot deduplication, independent shared normalized-blob identity, representative setter frontier and unchanged old guard order. Include original Field and all replacement runs, retired/source alternatives and shared span/ordered payloads. Current depth-only traversal does not supply this storage walk. Keep the explicitly open leaf, mixed-attribute, recursive math and all-entry coverage as actual barriers.

For the actual seven-input run writer, select the proposed substantive borrowed operand direction: replace its existing optional capture operand with a concrete context that retains that real capture and borrows the same accounting parent. The writer's existing text-input and note-drawing branches consume capture directly, while nested semantic drawing work consumes the parent. Do not add an eighth operand, copy normalized-output state, create a per-run allowance or retain a borrow into its enclosing mutable work. Actual private type visibility, all callers and downstream lifetime/Result/drop placement still require concrete closure before source. This selection grants no implementation or generic model-root completion.


### Q535 corrected concrete accepting-root placement

INT fully read corrected contract7536dca8, its exact citation-only inverse and different independent pass2 with zero defects, smells and nitpicks. Adopt the concrete proposed scoped Template path from the real textbox control constructor and its unchanged None fallback through replace_original_template_literals. Its actual shared coverage commits check the same Body refusal owner, while genuine local rewrite, map transport and old fallible admission remain in their old order. Construct the actual local Source/count/text tuple first, then perform one otherwise-successful accepting-root finalization immediately before escape. Keep the actual old Field sink separate. No fake edit success or rollback of earlier completed publication is introduced.

Use the grounded seven-input private work/parent substitution and existing editor transport, with no extra operand on the existing walker. The same-operation empty-operands fallback and a genuinely reached zero-insertion Body closure remain distinct required controls. A real prior refusal, capacity producer and complete threshold fixture still need proof. This closes one placement proposal, not all Source/public acceptors, deep constructor commits or caller-owned installers. No source lease, numeric credit or implementation approval follows.


### Q504 finite leaf storage and outer-route decisions

INT fully read leaf inventory74618573 and routing ledger039494b9 with their different independent assessments, each at zero defects, smells and nitpicks. Adopt their finite actual slot and caller facts, retaining every explicitly open source join. Include all stored math successors and private preservation, hyperlink raw storage, grid changes and complete section/property leaf storage. Auxiliary page-number QName and reserved-prefix byte caches remain excluded by the selected raw/context storage policy. No package relationship target is traversed merely because a model holds its relationship ID.

Select the exact mixed-attribute storage test name == xmlns or name starting xmlns:, using checked lengths of the actual stored name and value Strings. This is lexical storage classification only, including malformed-looking matching names, with old validation untouched. Do not decode, trim, normalize, resolve or rerun a producer. Count final stored Strings as held, whether the existing producer stored lexical or decoded spelling. Dedicated context slots retain their separate actual storage classification. This creates no namespace fact, binding validity, Original or Source entitlement.

Retain one actual public-entry forest and inherited parent through earlier instruction/attachment validation, pre-creator normalization planning, Revision callbacks and detached-span loops. The eighteen creator occurrences are not eighteen automatically independent roots. Actual caller-owned vector pushes and arbitrary writer partial effects differ from local candidate output needed by later old validation. The exact six remaining routing joins, private local math/control access, fallible metadata growth and finalizers must close before generic source. No all-root or implementation acceptance follows from these bounded adoptions.


## Q-S961-INT-537, actual Revision callback input counts

Register the F-X352 routing ledger's incorrect Revision replacement input count. LEDGER.md70 says seven including self, while the actual frozen revision.rs1035 signature has six. The split signature at1088 has five. Adopt those exact counts, retaining the proposed cohesive optional old-work and mandatory accounting-parent direction as a separate callable proof. No input widening, public signature or old-work timing change follows from the factual correction. Preserve the earlier packet and obtain a clean different assessment of its successor.

## Q-S961-INT-538, semantic text before normalization planning

Register the earlier semantic-work gap in the F-X352 routing ledger's normalization-plan row. LEDGER.md33 places acquisition after no-change guards and before attachment validation6791, but text.rs6787 calls accepted_text. That call reaches append_accepted_text17787 and run_wrapper_paragraph17502, whose real synthetic paragraph parser17525 can reach drawing and Body work. The text comparison is not a proven pure guard.

Adopt acquisition before the actual reached semantic text path, after genuinely earlier old guards. Retain the same numeric state even when the eventual plan is None, and close the actual inherited accepted-text/wrapper path and standalone public String-return fallback separately. Do not grant a new per-wrapper owner, discard a refusal with the absent plan, change swallowed old errors into new propagated errors or infer callable source closure. The new early error frontier and no-plan mutation/finalization need exact contract and independent assessment. Preserve the old ledger and all old Result behavior. No source, runtime or formal acceptance follows.


### Q537/Q538 corrected routing and bounded plan/constructor joins

INT fully read corrected ledgera409804b, its exact three-edit inverse and different independent correction assessment with zero defects, smells and nitpicks. Adopt its actual six/five Revision input counts and acquisition before reached accepted-text wrapper parsing, with state retained through a no-plan outcome. The private wrapper route and nonfallible public String getter remain explicit source barriers. Earlier ledger039494b9 and its review remain immutable history.

INT also fully read plan/constructor contractde1382fe and its independent clean assessment. Select the substantive guard-request and parent-taking completion direction, separately borrowed plan and movable numeric-state handback, complete incoming constructor forests before child validation, and actual old constructor/raw-update order. Empty scalar-only legacy construction earns zero capacity. Do not add an unused inherited constructor body or renew capacity from generated models. Exact private wrapper propagation, validator scope factoring, parser-produced storage and external inherited callers remain source gates.

For the explicitly assessed inherited pending/install mutation proposal, select the conservative direct refusal immediately before an actual pending-flag clear or candidate assignment, after the real old preparation Result and after releasing its short accounting lock. It applies even to a local candidate and can prevent unvisited later outer work. This changed frontier is explicit. Already reached old errors retain priority, no owner or already-false flag introduces no fabricated mutation failure, and the true outer root still owns final refusal. Do not withhold an actual mutation and report fake Ok, promote to the old Field sink or classify failure by error text. No generic implementation or source lease follows from these decisions.


## Q-S961-INT-539, concrete Ruby input storage coverage

Register the independent F-X352 acquisition-interface pass1 defect, with zero smells and nitpicks. Its exact node/tag contract at CONTRACT.md19 and120 omits a concrete paragraph Ruby observation. Actual text.rs17351 owns Ruby values with separate raw payloads at ruby.rs399 and optional property raw payloads at102, plus ruby_text runs390. These are already selected MODEL input storage, not conditional roots. No product or runtime defect is claimed before implementation.

Adopt explicit inline observation under the real paragraph owner, using separate Ruby/raw-property tags and actual ruby-index/raw-index coordinates, then queue each actual ruby_text Run. Retain paragraph-based base-run ownership and exclude scalar base ranges. Do not collide with paragraph extra XML, reuse old depth children as a storage fold, parse Ruby XML or copy models. Preserve the failed proposal and report, then independently assess a literal successor before claiming complete acquisition interfaces. No source lease follows.


### Q504 Revision callback and candidate direction

INT fully read Revision/span contract9038b2d9 and its different independent assessment with zero defects, smells and nitpicks. Select the concrete mandatory accounting-parent and genuine optional OLD-work context, preserving actual six/five input counts. Inherited work=None still has its real parent and does not become a new root or scoped refresh. Preserve the old fallible ordinary work initializer after a true callback, including real callback Err/false and captured removal outcomes.

Select guard-preserving owned candidate preparation before moving a replacement into its actual callback. Acquire only from the original Revision and actual supplied replacement Run, with loans ended before that move. Candidate copies supply no new input capacity. Keep prepared versus unprepared guard and read-context differences, actual refresh work, and true outer finalization before original-owner installation. The exact PH938/940 and LD6840 accepting-install joins, recursive caller census, lazy detached-span owner and public versus local output append remain concrete barriers. This adopts the local direction only, without a source lease or complete mutable-install acceptance.


### Q539 corrected acquisition interfaces and isolated type proof

INT fully read corrected interfacesdc1ce518, their exact two-edit inverse and independent pass2 with zero defects, smells and nitpicks. Adopt the explicit inline paragraph Ruby observation, distinct RubyRaw and RubyPropertyRaw tags, actual Ruby/raw indices, optional properties and genuine borrowed phonetic Run successors. Every unrelated interface, privacy, growth, scheduler and root-policy contract byte remains unchanged. The previous failed proposal and report remain immutable.

Permit one isolated private cfg(test)-only feasibility composition of that complete storage-acquisition function in the five existing lower document, text, content-control, revision and math modules. This exception is for actual Rust type, borrow, concrete matcher and focused storage-count proof. It does not install a production acquisition provider or qualify unresolved public entry, getter, witness, namespace-output, finalizer or funding routes. Preserve every old product statement, test and prototype byte outside the new cfg(test) declarations and focused tests. No module, source file, public API, trait, type generic, dynamic visitor or old-helper dependency is selected.

The test-only scalar acquisition returns only complete held-input bytes. Its dedicated new arithmetic, cycle, internal-consistency or metadata reserve failure uses OxmlError::InvalidValue with fixed diagnostic Body namespace model input accounting unavailable. The producer invokes no old semantic reader or validator, so no error-text classification or old-error conversion is needed. Real try_reserve and checked arithmetic precede new metadata contribution. Error construction can allocate under existing Rust behavior. No actual allocator refusal or overflow coverage is claimed without genuine evidence, and no injected failure hook or synthetic graph substitutes for it.

Use at least the actual Field-plus-Run forest and paragraph/Ruby/private math/control storage consumers, with independently specified fixture totals and real sharing versus separately owned copies. Test storage preservation and deduplication without an XML reader inside acquisition or a parser-derived expected count. Real setup parsing, if needed for existing constructors, stays explicit outside the function. New code remains test-only in the private snapshot. Different independent changed-source assessment precedes Root scoped check, strict lint, lower-crate LIB compilation, actual positive discovery and focused bodies. All old tests and output baselines remain exact. Global draft/formal implementation barriers stay in place.


## Q-S961-INT-540, isolated type-proof base applicability

Register Root's first private acquisition type-proof setup failure. The old S352 private tree differs from the selected current reference at crates/rdocx-layout/src/table.rs outside the intended lower-module scope. This is an unrelated baseline mismatch, not a new parser or storage-count result. No source author lease, overlay, Cargo or test ran. Preserve the actual mismatch and the frozen ordinary Rust input copies.

Adopt a separately fresh current HEAD source export with explicit approved lower-module before images and its own new target directory. Verify baseline bytes, Git modes and complete input membership before the new test-only composition. Never reuse the old tree's target for a new tree, alter its unrelated source or erase earlier qualified evidence. This setup correction grants no implementation, runtime or formal acceptance.


## Q-S961-INT-541, accepted-text wrapper source anchors

Register the independent accepted-text boundary pass1 citation nit in S96.1, with zero defects and smells in that pass. CONTRACT.md25 and26 label17625 and17628 as post-resource guard and parsed-result match, but the actual frozen text.rs guard is17612-17614 and match is17615-17616. Adopt those exact anchors only. Preserve the actual old guard priority, new candidate-withholding point, scalar policy alternatives and all pending source gates. Keep the failed packet and report unchanged.

## Q-S961-INT-542, removed context registry member

Register Root's separate integration finding in the same accepted-text proposal. CONTRACT.md72 shares parent.resource_registry into a child and84 initializes resource_registryNone, but the selected separate-Body-channel contract explicitly removed that proposed member and initializer transport. The new parent supplies the actual Body accounting owner and actual controls only.

Adopt removal of both phantom field references and their initializer wording. Keep old mapped input, cursor, work and registry failure duties at their actual existing owners. New Body refusal never enters the old Field sink. Do not restore unused context scaffolding or weaken failure propagation to make the proposal compile. This is a proposed-callable defect, not an executed product regression. A preserved successor and different clean assessment must cover both Q541 and Q542 before scalar policy/source selection.


## Q-S961-INT-543, empty glossary Body baseline constructor

Register the first actual isolated acquisition check failure. Rust E0063 at glossary.rs2017 reports missing root_attributes when the current canonical glossary constructor is composed with the approved prototype CT_Body type. The duplicate lib and lib-test messages have one cause. Check exits101, and strict lint, LIB compilation, discovery and bodies remain unrun. No new executable or acquisition result exists. Preserve that failed epoch.

Adopt a separately reviewed minimal baseline companion for the empty docPartBody constructor: initialize the new optional Body metadata as None, retaining actual glossary-wrapper source authority. Do not import unrelated old-tree changes, transplant main-root attributes, add a parser or change the five reviewed cfg(test) acquisition files. The constructor role and exact source delta require independent assessment before a new check. This is a private baseline prerequisite, not a production-provider, formal or full-feature qualification.


### Q541 and Q542 corrected getter contract and mutation placement

INT authenticates all eleven permitted corrected-contract members, six direct input pins and the exact four-edit forward/inverse. Independent pass2 reports zero defects, smells and nitpicks for Q541 and Q542. Select recommendation A for the scalar-only String boundary, conditional on the actual indirect-reader and producer-invariant proofs retained in CONTRACT90590144. Acquire from the genuine whole paragraph forest once. If acquisition fails, suppress direct wrapper parsing and preserve only scalar branches proven not to reenter an unparented reader. Later refusal withholds parsed wrapper/maps while retaining actual scalar prefix and suffix. Preserve the old wrapper guards and error swallowing. No public signature change, independent derived-input renewal or model escape follows. Unproven indirect calls remain source barriers, including successful-parent reentry. No production source lease is granted.

INT also adopts the independently clean mutable-install contractd28aeddc at its bounded Result-returning sites. Preserve real old preparation and validation Results, then use the same short refusal reader immediately before the actual direct Run assignment and the coupled paragraph/maps assignments. A real new Err may stop later unvisited work even for a local candidate, as explicitly selected. Keep actual public early-false finalizers and old lease lifetimes. The ordinary PH early-root route, nested dispatch, detached span and output append joins remain barriers. No completed caller census or formal qualification follows.


## Q-S961-INT-544, glossary baseline explanation

Register the independent Q543 source pass1 documentation nit, with zero defects and smells. Its HND.md3 incorrectly attributes root_attributesNone to the nonempty parser call final argument. That argument is control_facts at actual Body signature13967-13972. The Body return initializes root_attributesNone at14220-14224. Adopt only that explanation correction in a preserved successor. Both whole Rust images and the one-line source delta remain byte-identical. Independent clean correction assessment precedes overlay and new Rust evidence.


## Q-S961-INT-545, test-only Revision helper placement

Register the actual isolated strict-lint failure after check0. Clippy items_after_test_module reports the new cfg(test) helper at revision.rs4604 after the existing test module2521. Compilation, discovery and bodies remain unrun, with no new executable. Adopt relocation of the unchanged new helper before the test module. Preserve every old source and test byte, all other reviewed modules and both failed epochs. Add no lint suppression. A different clean placement assessment precedes new Rust evidence.


### Q504 detached-span lazy owner and retained registration

INT fully read contractb46a80e7 and its different independent assessment with zero defects, smells and nitpicks. Select its bounded factoring: preserve old model_fields initialization at every actually selected span, acquire one whole-original-Paragraph Body owner lazily after the first successful old registration and retain it across spans. Keep no-span behavior, actual selector and second owner lookup, original self-borrowed raw slices, old writer Results and local result pushes. The same parent must finalize before the public result escapes. This is a proposed same-owner seam, not production source readiness. The current acquisition fold is cfg(test)-only, and actual production checked initialization, parent-aware writers, indirect selector and output-append joins remain required. No source lease or formal qualification follows.


### Q539 actual private acquisition qualification

INT fully reads and adopts the independent epoch3 runtime assessment with zero defects, smells and nitpicks. Actual lower check, strict lint and LIB compilation pass with no compiler diagnostics. Saved executable120 has hash1a3f3f27 and a1,366-test catalogue. Each of the four exact requested bodies runs one test and passes. Their actual source assertions cover Field/Run storage20and24, private control87, Ruby/math52 and shared Body item8. Full post-source bytes, modes and membership match all5,567 inputs. Q543's minimal glossary initializer and Q545's unchanged helper relocation are thereby qualified for this isolated composition. The earlier failed epochs remain preserved.

This earns the cfg(test)-only complete-usize storage fold type/lint and four bounded execution proofs. It supplies no production acquisition/checked-state provider, allocator-refusal coverage, universal model grammar proof or remaining1,362 test results. Complete public-root/getter/context/witness/output/finalizer and formal/full-feature gates remain pending. No source lease is granted.

INT also adopts the independently clean finite scalar-arm facts063ba435. Actual form/instruction work is scalar lexing, enum inspection or owned data cloning. The retained Revision root-attribute check is explicitly present and cannot construct Body output. Together with the separately reviewed effective-cache producer invariant, this closes only the analyzed hidden scalar reentry candidates. Two explicit wrapper branches, their parent recursion and parser/publication/failure joins, independently entered cached getters and external callers remain required.


### Q504 public append and local collection

INT fully read contractddf3edf6 and its independent clean pass, with all four members and eight input pins authenticated. Select the two existing driver distinction: the public replacement method owns true caller-buffer append, while its existing inherited collector serves only actual local buffers. Preserve real candidate tuple evaluation, source copies, producer Results and counts. Query the same short refusal predicate immediately before each true public push. Withhold only a refused push, continue reached old Results and finalize once before public success. Earlier healthy caller-visible pushes remain real partial effects.

Keep unconditional local pushes for actual CC coverage/cardinality/extents/source checks and the six-input Simple-source updater. Their derived paragraph/output supplies no new owner. Preserve actual staged CC Results, then check before public false acceptance or actual control assignment. The explicitly repeated short selection driver shares existing semantic producers, without a purpose framework, wrapper or staging buffer. Source must preserve equal candidate/count selection. Production acquisition, earlier/child parent transport, exact source-write acceptor and real refusal fixtures remain barriers. No source lease or complete public45 acceptance follows.


### Q504 standalone borrowed cached-view policy

INT fully read contractabd08582 and its different clean assessment, authenticated all three members and fourteen immutable direct input pins. Select its whole-result empty fallback only for a genuinely independent held-Field acquisition/checked-initialization failure or later same-owner refusal/poison. Preserve public signatures and exact healthy text, order, empty entries, formatting and descendant Field identities. Legitimate empty and new refused empty remain indistinguishable on the existing nonfallible surface. This changed frontier must be described in HLD10 before verification.

Select the substantive private two-input selector and same-parent recursive projection direction. Returned references borrow only the held Field. The public pair and Native adapters perform their existing mappings without a second root. Inherited semantic paths acquire and finalize nowhere locally, retain actual old work/results and use the true outer accepting root. The public unit-returning refresh mutator, actual writer/source helpers, effective-display/parser callers, cross-crate owner/acceptor seam and genuine refusal fixtures remain barriers. No public context export, hidden parent, Source/Original grant or production provider is selected. The independent external caller assessment is now adopted, while its unresolved policy/source duties remain open. No code lease or whole-policy qualification follows.


### Prepared-control semantic-reader fixture exception

INT fully read fixture contracta984cd6e and the different clean assessment, with three members and eleven direct inputs authenticated. The underlying prepared-control static facts684d7a48 and fresh-child exclusiond2a5e009 also have separate clean assessments. Select one private cfg(test)-only test in the existing lower text module, preserving every current source and test byte outside the appended case. Use the exact public-construction positive/fresh-negative pair and existing passive PARSED_RUN_CONSTRUCTIONS snapshots without resets, new hooks or forced state. Proposed public outcomes are Okempty with exact deltas1and0, earned only by actual execution.

This is an isolated semantic CT_P/CT_R reader characterization, not a production implementation or Body-output witness. Every real setup, admission, constructor, preservation and old Result is a first-failure gate. Do not weaken assertions or manufacture storage to make it run. No new helper, module, public API, error injection, capacity or baseline is selected. Different independent changed-source review precedes Root check, strict lint, lower LIB compilation, saved executable, exact discovery and this body. All Body N/refusal, production provider, inherited parent, public-root, formal and full-feature gates remain open. The global draft barrier remains in place.


### Q504 standalone unit refresh and inherited mutation

INT fully read contract024767ce and its different clean assessment, authenticating five members, eight direct inputs and eighteen explicitly named Rust corpus hashes. Select the explicit standalone no-update fallback only for dedicated new acquisition/checked-initialization failure or same-owner refusal/poison. Acquire from the actual whole held Field once. Preserve the old healthy projection and its real cached_result assignment followed by derived-cache clone. Preserve unrelated None as a no-op and existing panic behavior. Earlier caller edits are not rolled back, and unit completion does not establish cache agreement. HLD10 and actual method documentation must describe this new compatibility frontier before verification.

Select the substantive two-input private Result body and mandatory same-parent projection direction. On Some, preserve reached projection work and check the same short Result reader before the coupled assignments. On None, retain local Ok without claiming acceptance. The independent public coordinator also checks its actual accepting boundary. Inherited checked mutations propagate the real new Err through their true Result root. Preserve the concrete writer work/parent tuple substitutions and private argument limits without another projection algorithm or old-work state member. Native field21112 still requires an actual cross-crate batch/parent seam. No public export, hidden parent, production provider or source lease is selected.


## Q-S961-INT-546, prepared-control retained-source fixture premise

Register the first actual semantic-reader fixture failure. Check, strict lint and lower LIB compilation pass, but saved121's body stops in the first fresh-negative setup at text.rs52111 because retained_resource_run_xml does not expose the expected fourth source occurrence. Control content length4 and earlier setup pass. Neither counter interval, public projection nor the edited-positive arm runs. Preserve the exact failed source, executable and epoch.

Adopt source-backed diagnosis of the iterator's actual selection and real source-record producer before a corrected fixture contract. Do not infer a missing private record from this public view alone, weaken the source premise or fabricate private storage. Different assessment precedes any exact test correction. No semantic-reader, Body accounting, provider or full-feature success follows from this failed body.


### Q546 selected genuine ordinary-run source correction

INT fully read diagnosise5734bf7 and the different clean assessment, authenticating all three diagnosis members and twenty-three direct inputs. The iterator is unfiltered. The public standalone parser does not own direct fldSimple, so the original fixture's fourth child was opaque content without an indexed run record. This corrects the fixture premise, not product admission. Failed121 remains immutable, with both counter observations and positive arm unrun.

Select the smaller genuine producer: retain the same public control reader and original unfinished prefix, but change only the original fourth XML child and exact expected source bytes to the regular Text-X Run. Require that actual original fourth public content is precisely Run/Text X before substitution. Keep the real indexed source assertion before and after substitution and operation, all ordered child/cache/identity checks, the passive interval and exact Okempty/delta0and1 assertions. The direct branch requires current sole-Field plus original index, not original Field kind or equality. It preserves P and continues before scanning that original X payload.

Permit a preserved test-only successor with those two literal edits and the added original-content premise only. Preserve the complete pre-fixture text prefix and every other file, source mode and old test byte. No parser/owner/iterator change, private record, new hook, counter reset or weakened assertion is selected. Different independent changed-source assessment precedes the next overlay and actual lower checks/body. No new provider, Body N/refusal or formal credit follows.


### Q546 actual corrected fixture qualification

INT fully read/adopts the independent actual122 runtime review with zero defects, smells and nitpicks. Check, strict lint and lower LIB compilation pass with no diagnostics. Saved12216fddb16 has the1,367-test catalogue and the exact case once. Its one body passes both arms, all genuine regular-X source, cache and identity checks, actual Okempty and passive deltas0fresh/1edited. These values are established by completed assertions, not printed numerical rows. Full post5,567 bytes/modes/membership match inputs. Q546 is resolved only at this corrected fixture boundary.

Failed121 and the earlier standalone/fldSimple construction remain failed and superseded, not retroactively qualified. The original prepared-control facts' private-record producer premise is invalid for that standalone input. The corrected actual regular-Run input supplies the proven reachability. This earns only semantic CT_P/CT_R reader characterization, with no Body declaration bytes, N/refusal, production provider, inherited parent, Source or formal/full-feature credit.

### One typed Document storage component and private feasibility exception

INT fully read contract016a8db1 and its independent clean assessment, authenticating five members and four direct inputs. Select the acquisition-only Document node/owner kind and dedicated namespace slot in the existing cfg(test) kernel, using existing owned raw, mixed-attribute and actual Body operations. Preserve the old WordOwner admission graph and every product statement. Observe all five actual document fields with complete owner/slot/sharing semantics and existing fallible checked failure behavior. Dedicated namespace pairs differ from the mixed lexical attribute filter. No parser, serializer, public API or binding authority is selected.

Permit one isolated private document.rs cfg(test)-only composition with exact declared kernel edits and one focused storage case. Independently specify50 for repeated document/direct-Body overlap,96 for real document cloning with owned metadata and shared Body payload, and100 after a genuinely different equal payload allocation. Preserve all earlier test bytes and the full pre-acquisition product prefix. Different independent source assessment precedes Root checks, strict lint, lower LIB compilation, exact discovery and that body. Native wrapper Arc sharing is not a deep clone or renewed capacity. This is one held main typed document component only. Complete Native package/part roots, MODEL initialization, actual parent/public entry and provider/formal gates remain pending.


### Typed notes and comments private storage composition

INT fully read the notes contractd171060a and comments contract13b4c95e with their different clean independent assessments. All packet members and eight notes plus nine comments direct inputs authenticate. Select only their finite cfg(test) acquisition extensions and independently specified focused controls against the qualified Document3e1a28d1 and accepted text8200ac32 composition. Notes add two actual borrowed node kinds with no byte slots. Comments add two actual part kinds, one entry raw slot and substantive observers in their existing modules. Preserve WordOwner, every existing product byte and prior tests. No synthetic Body, source recovery, parser, writer or public API is selected.

One source author prepares the combined three-existing-file candidate durably, without live application or Cargo. A different source assessment precedes Root application and actual qualification. Proposed totals remain unearned until executed. Complete Native roots, initialization, inherited parent, new refusal, production provider and formal gates remain open. The global draft barrier remains in place.


### Shared Word XML private component

INT fully read contract6f22e4a6 and its different clean assessment, authenticating all three members and eight direct inputs. Select the finite cfg(test) SharedWordXml node/kind, actual Arc target key and direct existing shared observer. No new slot, helper, package dependency or public API. Separate owner traversal from the existing global shared allocation union so typed descendants remain visited in either root order. Independently specified alias4, distinct equal8, empty0 and genuine public-parsed ordered component50/100 controls remain unearned.

Source must use the next qualified composition without replacing its notes/comments changes. Every public constructor, exact retained-shape, pointer and zero-other-storage premise remains an actual first-failure gate. No private owner assignment, new accessor, forced allocator or expectation rewrite. Different changed-source assessment precedes actual application and qualification. Package-to-Field alias, complete forest eligibility, production initialization, parent/finalizer, Body refusal and formal gates remain open. No production source lease or draft-barrier change follows.


### Ordinary Native numeric parent bridge

INT fully read contractd509ccf4 and its different clean assessment, authenticating three members and nine direct inputs. Select the finite existing-carrier direction with proposed complete_field_cache_update(current,refresh_cached), combining the actual conditional refresh and following ordinary normalization under one numeric parent. Preserve the actual branch predicate and ordinary local old-work creation timing. Frozen Field pairing is not required merely for that numeric transport. Actual Source/template APIs retain all their membership and origin premises.

Select the proposed true outer finish_body_namespace_outputs direction after reached candidate preparation and reopening, before commit. Zero updates skip old preparation and still finalize. Keep the operation outside the consumed candidate and end receiver loans before mutation. This is a proposed public API direction subject to HLD10 and SemVer qualification, not available source. Exact whole-entry forest, mode-safe MODEL activation against XML capture updates, all earlier/later semantic callee joins, consuming-preparer transport and genuine refusal tests remain hard source stops. No fake data, empty-source constructor, scalar grant, public context export or production source lease is selected.


### Dedicated Native namespace pair private component

INT fully read contract7583f1ae and its different clean assessment, authenticating three members and seven direct inputs. Select the finite cfg(test) NamespaceDeclarations node/kind with actual Vec header identity and existing pair observer/DocumentNamespaces slot. No slot, helper, public type or dependency edge. Distinct empty Vec headers remain distinct owners. Dedicated facade declaration containers retain all actual pair bytes, while mixed bags keep their existing lexical filter and typed owner. Do not enroll a typed embedded bag again through this node. That unsupported alias domain remains an explicit genuine root membership obligation.

Independently specified38/76/16/8/0 and separately owned typed Document17/mixed55 controls are private assertions to earn. Source must compose with the next qualified notes/comments and shared raw component images, preserving all old bytes and tests. Different source assessment precedes application and actual qualification. This selects no whole-forest eligibility, public initializer, Source/Original authority, provider, production source lease or formal advancement.


INT fully reads and adopts actual124 independent runtime pass with zero defects, smells and nitpicks. Lower check, strict lint and LIB compilation pass without compiler diagnostics. Saved1246c57431f8 has a1,370-test catalogue and both exact new bodies pass all selected notes/comments assertions. Other1,368 tests remain unrun. All5,567 post bytes, modes and membership are exact. Select one combined private source-author phase for the already adopted shared raw and dedicated declaration components against this qualified composition. Only existing lower document/text modules may change through protected additive cfg(test) spans. Different source and runtime assessment remain required. No production lease or formal advancement.


## Q-S961-INT-547, activation identity citation

Register the independent activation contract pass1 citation nit, with zero defects and smells. CONTRACT.md9 cites the current Arc identity at lower document.rs6170, which is source_bytes. The actual identity field is6167 and its birth is6199. Adopt only6170 to6167 in that sentence, preserving every semantic byte and the original packet. A different successor assessment must reach zero findings before activation policy selection. No source, execution, initializer or formal status change follows.


### Fixed MODEL and XML capture basis

INT fully read original activation1b18cd84 and its independent pass1 with one citation nit. Q547 preserves that packet and corrects only the identity anchor in successor41676afb. All four successor members, ten unchanged direct pins and the literal full inverse authenticate. Different pass2 reaches zero defects, smells and nitpicks and is fully read/adopted. Q547 is resolved at the contract level.

Select the private immutable XmlCapture versus Model basis in the already selected identity state. Birth is the only initialization point, with no activate, switch, reset or conversion surface. MODEL capacity follows complete genuine acquisition and checked multiplication once. Preserve all existing XML capture unions, old gates, writes and commits in both bases. Only XmlCapture performs the selected new C/L mirror update. Model retains fixed B/E and never gains Original credit from Source preparation. Common reservations and finalizers keep same-owner sticky refusal and short locks.

This explicitly amends the earlier ambiguous scalar payload direction. Full forest and substantive initializer, genuine XML Original-L witness, actual confinement and poison-safe two-stage mirror proof, all semantic and accepting-root joins, genuine refusal controls, layout/Weak/resource and public API/HLD10/SemVer qualification remain hard source stops. No implementation lease, production provider, public availability or formal status change follows.


### Ordinary field-update entry membership

INT fully read contract426ab77b and its different clean assessment, authenticating three members and fourteen direct inputs. Select its bounded NF3409 domain direction, including current typed main plus separately held current raw main, three genuinely consumed facade namespace vectors, actual related typed notes/comments and conditionally targeted CommentsEx, and loaded glossary. Exclude the separately stored footnote namespace vector, which has no consumer on the pinned path. Presence of a storage component alone does not establish eligibility.

Select the proposed finite potential domain of current internal present Extended and Ids annotation companions for this complete ordinary operation, with actual old ambiguity, missing-target and external-target behavior retained at its reached point. This is a disclosed conservative operation domain, not blanket package or support XML credit. Preserve the distinct permissive Field selectors and stricter story-source selectors. Shared allocation identity deduplicates genuinely selected buffers without suppressing typed descendants or separately owned slots.

The forest remains incomplete until nonmaterializing selector factoring, guaranteed-replaced comments retirement with real earlier-use and alias proof, unnamed dirty-footnote parent selection, exact glossary storage and narrow transitive dependency/preparation Body consumers are closed. Do not infer an available root or run old Result-producing selectors early. The new acquisition cost/error frontier, precise clone placement, substantive initializer and full same-parent/finalizer source join remain separate required selections. No production source lease, Source/Original authority, complete forest, provider or formal advancement follows.


### Glossary private held-storage component

INT fully read contractc4823a53 and its different clean assessment, authenticating three members and seven direct inputs. Select the finite acquisition-only three-node/three-kind and five-slot direction with substantive observers in existing glossary.rs. Inventory actual root/entry/property retained raw and context storage, plus both actual current and original Body successors. Exclude scalar semantic properties, ranges and snapshots while preserving their old behavior. Observe genuine shared Body children through the existing union. No wrapper Arc or Source entitlement is invented.

Proposed authored340/properties106/root477, parsed541, raw child406/shared clone790/separate812 and rich properties201/scalar-only0 controls remain setup-gated assertions to earn. Genuine public constructors and exact retained spelling, body/source/pointer premises precede counts. No source patch may repin a failed fixture or fabricate a private owner. Source must use the next qualified composition, protect every old byte/test and remain within existing document/glossary modules. Different source and runtime assessment precede qualification. This does not close full-forest selectors/retirement/indirect-consumer, production initializer, parent, refusal, provider or formal gates.


INT fully reads and adopts actual125 independent runtime with zero findings. Check, strict lint and lower LIB compilation pass without diagnostics. Saved125f0a0458e has1,373 discovered tests. All three exact new bodies pass their actual premises and fixed raw, declaration and typed-overlap assertions. Other1,370 tests remain unrun. All5,567 post bytes, modes and membership are exact. Select the already reviewed glossary component's bounded private source-author phase against this qualified composition. Independent changed-source and runtime passes remain mandatory. No production lease, provider or formal advance follows.


### Initial related-part input roles

INT fully read dirty-footnote factsfe45a681 and dirty-comments facts5dffab5d with their different clean assessments. All three members and five footnote direct pins, plus three members and eleven comments direct pins, authenticate. Select the finite role-local retirement rule: omit only an unread overwritten comments role. Preserve earlier or independently surviving eligible roles, then union actual shared payload identity. Existing same-receiver get_part_shared loans allow map-value-slot identity to distinguish a replaced entry from a separate key sharing its payload. Never compare slots across cloned maps or globally subtract an Arc.

For the proved ordinary-reader canonical-key domain, an active dirty nonempty footnote branch with Some name may use that actual existing entry parent even when reservation repairs its relationship. Missing target adds none. Active None selects a fresh occupied-name-safe target and adds no entry parent. Do not invoke reservation early, guess a conventional name or credit its derived output. Wider current-key producer coverage remains open, rather than assumed from this bounded proof.

Actual public Native dirty-entry and cross-key alias witnesses remain unproved. Preserve those limits and the real production branches. Shared nonmaterializing selectors, complete transitive Body consumer coverage, genuine initializer/entry classification and parent/finalizer implementation remain required. No source lease, complete forest, Source/Original grant or formal advancement follows.


## Q-S961-INT-548, auxiliary source-read range scope

Register the disclosed auxiliary current-package producer scan range error. Intended ordinary constructor range29915to29946 and accessor range1170to1210 included adjacent out-of-scope optional definitions. No optional callees, execution, external action or product change followed. Adopt withdrawal of this auxiliary scan, with no further source reads or conclusion adoption. Preserve only its incident handover. The wider current-key producer invariant remains explicitly unproved. Future ordinary source tasks must select their exact allowed definitions and exclude adjacent unrelated ranges. Main glossary qualification and already adopted bounded canonical-reader facts remain separate.


## Q-S961-INT-549, shared selector owning metadata lifetime

Register independent selector contract pass1 D1, with zero smells and nitpicks. The proposed relationship choice drops its original resolved String before the caller copies payload bytes, and strict furniture consumes its owned relationship ID before the caller pushes the selected source. Actual old callers retain those owning values through the respective copy and push. Adopt concrete interface and caller ownership changes that preserve both lifetimes and old String evaluation/drop order. Preserve the original packet and obtain a different clean successor assessment. This is distinct from the already open new-forest allocation policy. No product source or formal status changes.


INT fully reads and adopts actual126 independent runtime with zero findings. Lower check, strict lint and LIB compilation pass without diagnostics. Saved1260ee4719d has1,377 discovered tests and all four exact glossary bodies pass their constructor, retained-storage, context, Body and clone assertions. Other1,373 tests remain unrun in that epoch. All5,567 post bytes, modes and membership are exact. This qualifies the private glossary storage composition, with production forest, initializer, parent/refusal, provider and formal gates still open. One focused whole-acquisition family sweep on the composed saved binary will separately check earlier components against this final private composition.


### Q549 selectors and new entry metadata choices

INT fully read corrected selector8a300fdc and its different clean pass2, authenticating seven members, ten direct pins and all twelve literal replacements plus proof suffix with complete inverse. Q549 is resolved at the contract level. Retain the actual original resolved name through the old payload copy and Some construction, then drop before collect insertion. Retain strict furniture IDs and repeated resolved names through their old push, error and iteration frontiers.

Select the proposed new strict potential-domain continuation: collect other genuinely present entry targets after an invalid typed choice without constructing or caching its old Error. The real old strict consumer still reconstructs and returns its first reached Error at its original point. This conservatively includes a finite operation-specific potential domain even when a later old failure leaves some targets unvisited. It does not validate a bad reference or count a generated repaired target as entry input.

Select the recommended existing allocation conventions for additionally invoked section/reference/path/key/String producers. Their added metadata work and ordinary fatal allocation limitation are explicit. Do not claim all metadata allocation is recoverable. All new acquisition-owned queue/set/slot growth and arithmetic retain their selected checked failure policy. Selection names, containers and other metadata provide no B. Preserve every old materializer allocation, copy and Error frontier. Exact real source, caller/forest integration, resource measurements, refusal tests and full initialization/parent/finalizer proof remain gates. No production source lease or formal advance follows.


### First-writer MODEL initialization frontier

INT fully read contractb80dd8f5 and its different clean assessment within the explicit sealed-Markdown evidence boundary. Three members and fifteen Markdown inputs authenticate, with no source read/hash or withdrawn-scan reuse. Select the finite first-writer frontier: preserve the actual initial clone and active footnote scalar reservation/name assignment once, then acquire the genuine complete original-receiver forest and birth Model before the first existing-parent parse or ordinary Body emission. Use the actual returned target name to loan any original entry parent, without guessing None is fresh or copying the allocator.

An old reservation failure escapes before new acquisition. On success, candidate scalar partial effects precede new acquisition failure, which can preempt unvisited parse, writer or later errors. Preserve all old-versus-old order. This explicitly refines the earlier before-flush direction. One-input scalar preparation and three-input ordinary emission are bounded signature directions, with no repeat reservation, assignment or guard evaluation. Exact shared legacy/template factoring, full initializer/forest/selectors, lower parent joins, once-only caller proof, refusal and resource/API qualification remain source stops. The wider current-key invariant stays unproved and is no longer assumed for this operand. No production source lease or formal advancement follows.


### Whole MODEL public birth boundary

INT fully read constructor3a292044 and its different clean assessment, authenticating three members and thirteen direct inputs. Select the proposed doc-hidden PUBLIC ScopedWordOperation::from_model_inputs seven-existing-type signature and its documented logical genuine-whole-operation input contract. Native role eligibility and the dedicated-container alias domain are caller obligations proved at the actual coordinator. Matching Rust types alone certify neither. Do not pass unused buffers, copied facade containers or embedded typed bags twice. This is no scalar grant and supplies no Source/Original authority. HLD10, API/binding exposure and three-host SemVer qualification remain mandatory.

Select one complete checked root vector and union fold, checked E before direct Model birth, all twenty-four old fields initialized without Original/current/template enrollment, and counter-only Self lifetime independent of temporary input loans. Dedicated new-only acquisition/capacity failures use the existing internal Resource channel before intentional public OxmlError conversion. Preserve actual empty old work and ordinary local normalizer timing. Actual eight-file production promotion, complete coordinator/selectors/retirement, same-parent semantic calls, finalizers and resource/refusal qualification remain hard source stops. No production lease or formal advancement.


### Source-backed initial related emission ownership

INT fully read factoring0a7def05 and its different clean assessment, authenticating three members and eight direct inputs. Select the cohesive actual owning return Option<(old stored Option<String>, reserved String)> from scalar preparation. Both real names remain alive through footnote emission and drop before comments. This refines the earlier MD-only single-String and borrowed three-input emission direction, without changing its selected first-writer frontier.

Select the existing common _in body with four actual inputs: receiver, real template writer Option, prepared owning tuple and ordinary operation Option. Retain one emission algorithm, exact old branches and sixteen direct caller adaptations. Permit only the three stated real carrier configurations, with the selected ordinary root always supplying its operation and a real template carrier preserving its own owner even on SourceNone fallback. Add no forwarding three-input facade, duplicated algorithm, repeat reservation or fake lineage. The actual lower parser/writer/drawing/fragment parent gateways and consuming-preparer joins remain unavailable and must be completed before source. No provider or formal credit.


### Indirect raw and named input roles

INT fully read indirect facts8ac3342a and its different clean assessment. Three members and twelve historical identities authenticate, with the sole advanced glossary path resolved through the explicitly authorized immutable9f58 beforeimage. The graph-only dependency recursion supplies no additional Body input. Select the concrete named footnote/comment Some-and-present target roles and surviving raw glossary role on consuming reopen, with exact old selectors and errors retained at their reached points. These are distinct from typed models and may overlap earlier raw roles only by actual storage identity.

An entry payload contributes only through a genuine selected role. A later same-key derived replacement earns no new B, while independently earlier or surviving roles remain in the union. Do not assume a clean flag excludes another role's replacement. Shared nonmaterializing raw-glossary/named selectors, exact retirement/caller composition and lower getter/block/scanner/support-parser proof remain required. This bounded direction closes no whole-forest or production readiness gate.


## Q-S961-INT-550, zero-update candidate wording

Register coordinator composition pass1 N1, with zero defects and smells. Its zero-update sentence calls the local candidate unchanged, although earlier scalar preparation and related emission may already have changed it. Adopt only unchanged to uncommitted in that sentence. Preserve the actual owned candidate lifetime, zero-count preparation/commit skip and all algorithm bytes. Preserve the original packet and obtain a different clean successor assessment. No product or formal status change follows.


## Q-S961-INT-551, lower writer factory visibility

Register lower-parent bridge contract pass1 D1, with zero smells and nitpicks. The proposed document-side operation gateway calls module-private CT_Footnotes::to_xml_root without a crate-visible access change. Adopt the narrow pub(crate) factory signature and explicitly crate-visible new comments to_xml_with_parent declaration. Keep one complete old factory body, W14 tail, Result order and one successful-boundary guard. Export no public context or factory and duplicate no algorithm. Preserve the original packet and obtain a different clean successor assessment before API selection or source.


### Coordinator, lower factories and remaining input roles

INT fully read Q550 coordinator revision2 25400df9 and different clean pass2. Four members and twelve direct pins authenticate, with the one-word forward and inverse exact. Q550 is contract-resolved. Select the one original-receiver acquisition scope, counter-only Model birth, owned zero/nonzero candidate completion, same-owner query before outer commit and inherited three-input driver preserving the old nested transaction. Outer evaluate/layout/save callers retain their separate unresolved ownership contract. No derived candidate renews input capacity.

INT fully read Q551 bridge revision2 642c6a6d and different clean pass2. Seven members and eight direct pins authenticate. Four literal replacements reconstruct and invert exactly. Q551 is contract-resolved. Select the three proposed public operation methods parse_notes_xml, serialize_footnotes and serialize_comments, with the explicit crate-private complete notes and comments factories. Keep actual old admission, validation, work creation, W14 and error order, followed by the single successful output guard. The existing work/parent tuple keeps the stated argument limits. Public API, HLD10, binding and three-host SemVer qualification remain required. Standalone providers, deeper Body/drawing/fragment/append callers and actual compilation remain open.

INT fully read raw-owner contract13973e52 and its different clean review. Three members and eighteen direct pins authenticate. Select the shared substantive glossary relationship filter only with both actual consumers, direct existing OPC resolution/loans and actual named-cache Some-and-present roles. Select the finite all-internal-present glossary potential domain. This may include targets rejected by later old validation, whose errors remain at the original consumer. Known overwritten later-only roles retire without removing earlier or independently surviving roles from the global union. Unknown replacement or later-name joins remain unresolved. Existing producer allocation limitations remain explicit.

INT fully read XML-limit contractcd6e19ed and its different clean review. Three members and twelve direct pins authenticate. Adopt the concrete old accepted numeric C/L producer and restricted original-only empty-context scoped base-limit operand. Retain the selected before-write check and after-old-commit scalar mirror direction subject to actual confinement and nonpanicking numeric-guard proof. Arbitrary external contexts, causal deep-anchor extension, generic credit union and actual root census remain open. No universal extra allowance or blanket unchanged-capacity refusal is selected.

These are bounded design decisions. The global draft barrier, production source lease and all provider, refusal, resource and final acceptance gates remain unchanged.


### Shared REF companion metadata choice

INT authored companion proposal67363848 and fully read its different clean assessment. Three members and four direct inputs authenticate. Select the existing-module two-input ref_comment_companion_relationship choice, preserving actual ordered matching, second-match short circuit and internal-mode policy. Its Result<Option<&Relationship>,()> creates no old Error. The old selector immediately retains its real error, resolved String, presence check and caller-owned name through the old parse/copy frontier. Introduce the substantive extraction only with both actual consumers.

The new forest retains the already selected unique-internal-present Extended/Ids potential domain, distinct from glossary and strict-story policies. It offers actual original receiver loans without early old error construction. Original-map correspondence, temporal retirement, later-name coverage, full production forest/provider, parent/finalizer and resource qualification remain required. This contract decision grants no production source lease or formal status advancement.


### Initial raw-role retirement composition

INT fully read retirementbb9292a8 and its different clean assessment, authenticating three members and thirteen direct inputs. Select the actual initial note/comments replacement-slot comparisons in the same immutable original-receiver acquisition scope. On paths reaching the later update, completed initial replacement retires only a later-only raw role at that same original slot. The genuine earlier note-parent read remains eligible. Distinct surviving keys can retain an allocation, which the one shared union counts once. No stored pointer ledger, global subtraction, forwarding retirement helper or cloned-map slot comparison.

The actual Field story path reads before staging and publishing its changed XML, so that genuine earlier surviving input is retained despite later replacement. Named cache and CommentsEx read-before-own-write roles remain distinct. Later naming, conditional survival and raw-glossary no-earlier-use proof remain explicit source obligations. The minimal implementation is actual coordinator push sites plus substantive shared selectors. No complete forest, public dirty/alias witness, production source lease, provider or formal completion follows.


### XML root admission scalar handback

INT fully read creator census89b43c8a and its different clean assessment, authenticating three members and sixteen direct inputs. Select returning the actual accepted limit from the existing private capture admission, then carrying actual(C,L) alongside the admitted facts through the existing admission return chain. Preserve capture, weighted and already reached validation Results before genuine independent root birth. Add no facts ledger field, second scan, wrapper helper or public scalar grant.

The actual three production admission sites serve both independent and inherited callers. Scoped/raw/local Field classifications explicitly discard the new tuple and retain their real existing parent. Constructor-supplied facts have no capture tuple and cannot manufacture one. Keep existing controls and facts/pool/temporary drop boundaries. The finite entry-family table does not close all independent/inherited workspace callers. Concrete owner storage/context, complete semantic/accepting joins, generic external-context and deep-anchor witness, resource and API qualification remain gates. No production source lease, provider or formal status advancement follows.


### Outer composite operation ownership and file publication

INT fully read outer contract0befe80a and its different clean assessment, authenticating three members and eight direct immutable inputs. Select one genuine original-entry Model owner across update_all_fields and each update-plus-save/bytes composite. Preserve the first evaluator's separate source clone and once-only prefix, inherited ordinary update's nested prepare/reopen/local commit, layout's different local commit without a new prepare, checked totals and final outer conditional preparation/commit. Temporary constructor loans end before receiver commits. Derived candidates never acquire another root.

Save composites retain the actual earlier field commit into self. A later IO, serialization or new refusal does not roll it back. Keep path conversion and class choice at their old point after updating. Select byte delivery after reached buffer/accounting Results and before normalized installation/return. For normal file saving, select the minimal same-owner guard after staging/reopen and immediately before package.save. This deliberately permits a new pending refusal to preempt unvisited package-buffer/IO errors, while healthy-state later IO errors remain real. Class conversion guards after its reached derived-byte validation and before atomic file publication. No post-publication guard substitutes for this boundary.

The proposed private helpers own existing substantive bodies, with no copied algorithm or atomicity upgrade. Complete outer input union, later names, inherited evaluator/layout/output/derived-validator transport, seven-input reopen composition, standalone root providers and actual compiler/resource qualification remain required. This selects the finite design and new error frontier without granting production source, complete provider or formal completion.


### Later target-name producer facts

INT fully read later-name facts75d4972d and its different clean assessment, authenticating three members and eleven direct inputs. Adopt the bounded successful REF join: resolve actual note source before destination reservation, then retain the old destination-equals-source guard. Its successful destination is therefore bounded by the real selected source-owner role, without guessed allocator freshness. Comments and companions reuse their actual selected names and preserve all earlier scalar effects and reached errors. Name equality is the actual old guard, not new input authority.

Later ordinary preflight None-note activation, rich-import caller/input handoffs, nested-story copying and conditional role survival remain explicit proof obligations. Loaded/reopened names and newly materialized targets do not renew entry capacity. No wider public-state/key invariant, whole-graph membership or full forest is asserted. Continue the precise later reservation operand trace before source readiness.


## Q-S961-INT-552, nested-story copier source attribution

Register the author's correction to later-name FACTS75d4972d:60. Its residual clause attributes copy_fragment_part at29458 to the Native document nested-story remapper. The actual29458 occurrence is a Native field test, and the production import copier has different callers. Adopt correcting that exact residual attribution, distinguishing the actual document remapper from import/test copier paths. Preserve the original packet and obtain a different clean assessment of the literal successor and the actual new input facts. No new product defect, source readiness or formal status change is asserted.


### Concrete owner storage and parent transport

INT fully read storage6a614d52 and its different clean assessment, authenticating three members and nine direct inputs. Select the single private ScopedWordIdentity Mutex payload replacing only the actual operation/Source Arc unit identity and two Field/registry Weak anchors. Preserve pointer equality, liveness, membership, origins and Field work. Independent XML roots use a stack Mutex from their actual accepted(C,L), with no Source identity or extra heap owner. Mandatory private WordParseContext has TWO distinct owner/facts lifetimes and retains the actual optional cursor. This refines earlier proposed one-lifetime spellings. Actual source signatures must reconcile both lifetimes before compilation or approval.

Select checked sticky/poison numeric operations with guards released before diagnostics, and producer-only Resource mapping. Scoped contexts are direct literals confined inside exclusive substantive operation calls, with no Source/Weak context getter or identity clone used to evade borrowing. The larger Arc retains its existing fatal-allocation convention and can retain a larger allocation through Weak handles. Layout, auto traits, exact borrowing/confinement and genuine consumers remain qualification gates.

INT fully read preparation/reopen12f32b2e and its different clean assessment, authenticating three members and eight direct inputs. Select the real Source-read/ordinary-parent pair in the existing final loader operand, retaining three/seven inputs and the Source-only hinted predicate. The same external counter owner survives candidate consumption and all derived in-memory/ZIP rereads. Real template provenance, old checks/kept reuse, class-validation loader differences and all old Results remain. No Source placeholder, eighth argument or fresh root on derived bytes. The debug comparison stop remains unresolved until the separately proposed explicit frontier is independently assessed and selected.

### Ordinary later-note activation and named import boundaries

INT fully read ordinary note operand856a105c and its different clean assessment, authenticating three members and seven direct inputs. Adopt the bounded state-transition proof: successful active initial flush assigns Some, cache publication clears dirty, REF ensure assigns Some, and current normalization neither inserts notes nor sets dirty. These transitions cannot newly activate later ordinary preflight with dirty/nonempty/None. This closes that specific operand stop without a global key or public-state invariant. Genuine Some original-map roles and temporal survival still need their actual composition.

INT authored rich-entry facts3412cc2b and fully read its different clean assessment. Three members and four direct inputs authenticate. Adopt the exact named helper caller partition into rich mail merge, explicit fragment/building-block mutation and template-repeat entry families. It does not provide blanket transitive exclusion or qualify those operations' own forests. Direct ordinary REF remains its separate actual source-owner path. Nested-story remapping and conditional survival remain required. Q552 separately corrects the prior residual copier citation without altering these bounded facts.

No complete provider, production source lease or formal status change follows from these decisions.


### Selected debug comparison refusal frontiers

INT authored comparator proposalce83d98b and fully read its different clean assessment, authenticating three members and four direct inputs. Select its explicit NEW comparison policy. Preserve actual primary and reference reopen attempts in their old order. The substantive three-input comparator may return Err only from its two new same-owner numeric queries. Query first after both attempts and before match-arm assertions. The caller combines a new-only failure with primary.and(Err(new_failure)), preserving the actual primary Err without cause classification.

After a healthy first query, all old model, identifier, package, error-string and mixed-result assertions retain their order and reached panics. In the successful branch, retain both saved-copy serializations and their String mappings left then right, with the same cumulative owner. Query second only after both attempts, before their final comparison. New refusal can deliberately preempt these specified UNREACHED assertions or later branch work. No reached old panic is caught, no skipped comparison returns Ok, and no reference error is labeled by status or message. A healthy state still runs the real original comparisons.

This refines the earlier unconditional-comparison STOP by explicitly selecting the new frontier, rather than proving unconditional equality under finite capacity. Actual lower queries, parented serializers, Result conversions, exact drops, genuine refusal witnesses and resource/provider qualification remain required before source. No debug exemption, extra allowance, fresh derived root or formal completion follows.


## Q-S961-INT-553, standalone initializer error return boundary

Register independent standalone MODEL contract pass1 D1, with zero smells and nitpicks. CONTRACT7aad793e:14-16 proposes a crate-visible initializer returning document-private WordSourceResult, whose WordSourceFailure is also module-private at pinned document.rs:301/320. Sibling text callers therefore have no selected usable return boundary. Adopt the existing crate-usable OxmlError Result return for this dedicated new-only producer, converting its internal Resource failure through the actual From<WordSourceFailure> for OxmlError. Keep private arithmetic and error types private. Any internal Resource mapping remains limited to this known acquisition producer, never arbitrary semantic errors. Preserve the original packet and obtain a different clean successor assessment. No public scalar/error export, copied fold or formal/source advancement.


## Q-S961-INT-554, fragment copier caller corpus

Register independent nested-story facts pass1 D1, with zero smells and nitpicks. FACTS8019c657:7/49 describes the production copier set without limiting its corpus. A real additional comparison.rs:1558 call exists inside compare_with_options at1138, separate from the field-module import calls and tests. Adopt explicitly limiting those counts to the pinned field-module production calls and acknowledging the separate comparison entry without a broader audit or ordinary-update input grant. Preserve the original packet and obtain a different clean correction assessment. The real document remapper has no copier, so Q552 remains a valid separate correction. No product defect, new forest family or formal/source advancement follows.


### Standalone MODEL acquisition return and context convergence

INT fully read Q553 corrected standalone proposal1b830403 through the complete prior contract and four literal return-boundary replacements, its handoff and different clean pass2. Eight members, thirteen original and five remediation inputs authenticate. Forward/inverse reconstruct the complete images and all five untouched intervals are exact. Q553 is contract-resolved. Select one substantive from_model_roots sharing the same complete checked fold and B/E construction for whole construction and genuine standalone Field/Run/Paragraph entry roots. Return existing crate-usable OxmlError Result after document-local producer-only Resource conversion. Keep private error/scalar helpers private and never classify arbitrary old errors.

Select the single direct from_owner context constructor for real XML and MODEL stack consumers, replacing the earlier proposed for_xml name rather than adding a forwarder. Retain both lifetimes, actual cursor eligibility, whole-Field view/unit policies and lazy whole-Paragraph span acquisition after first successful old registration. No child or derived model renews input. General writer entry admission placement, semantic child-cursor routing, Native bridges, production promotion and genuine resource/refusal controls remain explicit source gates.

### Context-only mutation readiness

INT fully read readiness8494e17d and its different clean assessment, authenticating three members and seven direct Markdown inputs. Select the existing substantive reservation method with receiver &self and literal0 ONCE at the already selected actual pre-mutation boundary. This explicitly refines the earlier mutable numerical receiver and no-reserve0 preference. Positive copies still supply their actual byte count to the same algorithm. Add no forwarding finish accessor, duplicate lock/error algorithm or reserve0-plus-finish pair at one frontier.

Equivalence to a pending-refusal/poison query depends on actual healthy birth, reservation and noninterleaving mirror invariants. Under those proved states zero leaves N/basis unchanged and rejects pending refusal/poison. It does not grant capacity or an atomic commit token. Old selection, candidate, origin, lease and validation Results stay before the check. The public root finalizer remains separate. Shared numerical access does not permit escaping contexts, callbacks/tasks, a second reserver during mirror or arbitrary corrupt payloads. Mutable semantic cursor and derived-child context transport remain separate source gates. No source/provider/formal advancement follows.


### Corrected remapper and copier input facts

INT fully read Q552 successor045c78b1 and its different clean assessment, authenticating seven members, eleven original and six correction inputs. The one literal correction and full inverse preserve every other fact. Q552 is contract-resolved. INT also fully read Q554 successore4c3d1bf through the complete predecessor and three literal replacements, plus its different clean assessment. Seven members, seven original and six correction inputs authenticate, with full inverse and original PINS identity. Q554 is contract-resolved.

Adopt the bounded actual distinction. The ordinary document nested-story remapper has no fragment copier. Its real semantic fallback reparses derived current main output under the same parent, with the existing current-main input role retained. The real field-module import copier copies bytes and relationship metadata, with actual allocations, partial publication and errors, but has no Body/model parser in its own body. Its separate comparison caller is explicitly acknowledged outside the field-module count and grants no ordinary-update input. No new graph-input helper or blanket relationship-closure credit is justified by the corrected edge. Conditional selected-story/main provenance, real semantic descendants, full forest and parent routing remain required.

Preserve both originals and failed reviews as history. No source/runtime, production provider or formal completion follows.


### Local derived-child cursor and parser seam

INT fully read child contract32d3521c and its different clean assessment, authenticating three members and seven direct inputs. Select the finite separate actual LOCAL child cursor plus same immutable numeric parent at the existing substantive Paragraph read-output factory, for six inputs. Mapped wrapper and ordered-result paths retain their actual Some/None and lexical cursor/facts/drop scope, without extra admission. Wrapper and ordered helpers stay within seven and four inputs. Use the exact existing output literal instead of adding an eighth input to the forwarding revision-facts facade.

Select the substantive private derived-fragment context method owning the actual old admission, controls and selector request plus fragment factory. Discard child C/L as new capacity. Parent controls remain unchanged. This does not permit overlapping parent.controls.as_mut with the whole parent, create another context or erase a real Some. Root factories whose only cursor is inside the context, descendants and publication guards retain their exact separate source obligations.

### Standalone Run and Paragraph writer entries

INT fully read writer contractc7b52881 and its different clean assessment, authenticating three members and twelve direct inputs. Select acquisition from the whole original held model immediately after the actual old registration/admission prefix and before emission. Retain each prefix once. Move each existing post-admission emitter once into a substantive private continuation. Existing emission/parent and work/parent pairs retain the seven-input cap. Optional parent selection is allowed only at the reconciled genuine standalone coordinator. Inherited work always receives its real parent even when old Source or emission operands are absent.

Empty Paragraph output also reaches the independent root final query. Reached old IO errors, caller-owned Write callbacks, panics, partial bytes and old drop scopes remain real. No lock spans a writer call and final refusal cannot retract bytes already accepted by the caller. Root metadata scanning and raw drawing writes are not falsely treated as Body parsing. Exact charged descendants, all caller/context migration and production provider/type/resource qualification remain required.

### Finite ordinary input assembly

INT fully read forest compositiond1f97521 and its different clean assessment, authenticating three members and sixteen direct inputs. Adopt its single checked original-receiver assembly, distinct policy selectors, initial slot-local retirement, closed later-None operand and corrected current-main remapper. Actual main/story and CommentsEx read-before-own-write roles remain eligible when original. Guaranteed glossary publication retires only its proved later role while earlier independent roles remain in the union.

Complete forest approval remains STOP at real earlier support publication aliasing a later CommentsEx or glossary source. The first concrete case is styles before CommentsEx. Require actual separation, an earlier eligible role or the genuine old publication decision and target continuity. Do not count unknown bytes, copy a comparator, preview a writer or add support-package credit. The new styles/CommentsEx factual task addresses that case. These finite decisions grant no production source lease, complete provider or formal status change.


## Q-S961-INT-555, plan prose gate correction

Register two actual prose-check violations in the latest F-X352 plan notes, at former lines1476 and1482. Adopt replacing the two prose semicolons with full stops and matching sentence capitals. Preserve the captured before/after images and exact inverse, mirror the wording in the existing progress record, rerun the prose gate and obtain a different correction review. This changes no product behavior, contract meaning or formal status.


### Styles and CommentsEx alias source facts

INT fully read alias facts008e5663 and its different clean assessment, authenticating three members and nine direct inputs. The actual loader and lower parsers do not establish target or root separation. Styles preserves a simple actual CommentsEx root as unknown XML, while CommentsEx requires its recognized root. The old matching-source/model cache branch can preserve the original slot. Public add_style supplies a real changed-model producer retaining the source/name, with the actual later full writer and append-root decision capable of replacing that slot before the CommentsEx read.

These are conditional source-backed operands, not an executed public Native witness. A real public OPC/open plus nonzero ordinary update and the survivor/replacement observations remain required. Zero skips the relevant final tail. Keep the old comparison/serialization/publication decisions at their actual points. No early preview, guessed separation, private alias flag, styles-as-Body credit or input-policy change is selected. The complete-forest stop remains until this composition is qualified.

### Q555 correction accepted

INT fully read the different clean prose-correction assessment and authenticated all seven members. The exact two punctuation replacements and inverse preserve every other captured byte, with matching current plan/progress sentences. The actual saved prose rerun exits0 with zero violations and empty stderr. Q555 is resolved as a prose correction, with no product or contract meaning change. Subsequent workflow annotations remain separately checked by the prose gate.


### Ordinary part-reader operation bridges

INT fully read reader contractf6bc3033 and its different clean assessment, authenticating three members and fourteen direct inputs. Select the three proposed public operation methods parse_document_xml, parse_comments_xml and parse_header_footer_xml, with the selected notes reader reused. Each owns its actual old admission once, local facts/cursor and complete same-parser call, then a single otherwise-successful model guard. Child accepted C/L grants no new capacity. Retain existing actual Source checks/maps/origins and Native swallowing behavior with sticky outer delivery.

Explicitly refine the named main/part families: construct numeric context controlsNone from birth while the actual old local cursorSome stays at its original factory/gateway point and is passed separately. No old Some is erased or moved out, and no second context/ledger view resolves a borrow. Keep both lifetimes. Document/property, comments/notes/HeaderFooter and Paragraph signatures retain their stated caps, with Body's cursor/parent pair replacing its existing cursor operand at seven inputs. Actual descendant/other caller migration, Source publication, standalone creators, Native loans and public API/HLD10/three-host qualification remain required.

### Whole-document owned writer operation bridge

INT fully read main writer contract4c9306c4 and its different clean assessment, authenticating three members and ten direct inputs. Select only its proposed serialize_document operation method and the existing complete write_part Vec/W14 algorithm with a real parent. Shared contents/Body work-parent pairs preserve actual old document and Body checks, root/section/metadata order, ordinary per-child work timing and real Source lease work. Guard only after the complete old writer and W14 Result succeeds. No new fold, extra Vec serializer, Source placeholder or scoped field_work replaces ordinary work.

Actual Native whole-Vec consumers use the same operation. Frame/span/item and usual MainPartBlocks canonical routes remain separate required joins under their current author task. Standalone Document writer admission/frontier, Native shared-self evaluation/layout loans, actual child providers, Source output leases and append/install guards remain open. These select finite public API directions with HLD/bindings/SemVer qualification still pending, and grant no production source lease or provider/formal readiness.


## Q-S961-INT-556, public alias witness observation phase

Register independent public styles/CommentsEx witness contract pass1 D1, with zero smells and nitpicks. CONTRACTc047a9ee:77 observes the entire nonzero update, but its exact single-read/event predictions at85/87 omit real debug saved-copy preparations and their repeated final-flush hooks. Adopt an explicit primary-preparation observation protocol while retaining every actual debug reader, writer and assertion. Prefer the bounded prefix through the first actual primary CommentsEx read, with source-backed first-phase identification and later visits retained as diagnostics rather than erased or claimed absent. Preserve all public setup, failure-stage rules and observer noninterference. Obtain a different clean successor assessment before any private source exception. No executed witness or product defect is inferred.


### Main frame, span and item operation outputs

INT fully read frame contractea9da30a and its different clean assessment, authenticating three members and eight direct inputs. Select its four proposed public operation methods for frame pair, whole spans, bare item and minimal standalone item output. Share the existing complete private algorithms. Preserve Frame's no-W14 return, Whole mark shifts, bare-item envelope/admission/scopes and minimal-part W14 distinctions. Add no fake Document, whole-Vec slicing, public ancestor overload, extra input or Source grant.

Select the finite Native serialize_in and assemble_in ordinary-operation transport alongside the real template carrier, within five and six inputs. Preserve per-item work before frame assembly, actual Source branches, SourceNone template fallback, same-owner retries and whole fallback. Actual frame/namespace proofs, Option swallowing, debug comparisons, shared-self loans, standalone root eligibility, append/install and all descendants remain required source gates. Existing partial effects are not transactional.

### Native semantic getter operation bridges

INT fully read getter contract4823d800 and its different clean assessment, authenticating three members and nineteen direct inputs. Select paragraph_accepted_text and field_cached_display_segments as substantive same-operation Result methods, with the actual private accumulator/selector made crate-visible and shared once. Retain candidates and apply the selected readiness0 before delivery. Borrowed Field pairs are tied only to the supplied Field, with no operation/context loan escaping. No public context or private error type is exported, and no standalone empty/partial fallback becomes an inherited success receipt.

The concrete textbox path uses sequential operation reborrows after the owned paragraph parse. REF propagates the real Result before its legitimate-empty stored-cache fallback. Existing public standalone getter signatures and partial-String/whole-empty-view/unit policies remain distinct. Earlier REF preparation/projection, full caller transport and layout's eight-input transaction/root remain explicit separate gates. These finite API directions require HLD/bindings/three-host qualification and grant no production source lease, complete provider or formal advancement.


### Q556 primary-prefix witness and private source exception

INT fully read Q556 corrected public witnesse66c10c3 and its different clean pass2, authenticating eight members, thirteen original and five remediation inputs. Seven positional edits and full inverse reconstruct both complete contracts, with all eight untouched intervals exact. Q556 is contract-resolved. Select the source-backed first actual CommentsEx read as the primary-prefix boundary for this exact two-part MERGEFIELD fixture. Freeze its real source/parse record and prior style count, retaining later debug visits as suffix diagnostics. Do not search for a preferred row, reset visits, suppress debug work or claim whole-call counts.

Select a bounded PRIVATE cfgtest source-feasibility exception for these two public pipelines only. Prepare on a fresh literal HEAD2e9bbe80838a1dde35ec82f78f3187d45359286f archive under /private/tmp/s961-f352-styles-commentsex-public1 with its exclusive /private/tmp/rdocx-s961-f352-styles-commentsex-public1-target. Only existing Native document.rs may gain the two cfgtest notifications and genuine public fixtures in its existing test module. No product branch/guard/API/model/private-state mutation, new file/module/crate, quota, Source fabrication or baseline change is authorized.

The implementing author seals exact before/prepared source, additive edits/inverse/protection and a complete source-roster proof before a different source review. No Cargo or execution until that source review is clean and INT consumes it. Later actual compile/test stages must retain their first failure, with no admission, nonzero-update, alias/publication, provider or formal credit until their real assertions pass. Keep canonical product source, formal statuses and production source lease unchanged. Preserve evidence durably outside temporary source/target paths.


### Private witness preparation stopped

The delegated private test-preparation turn was stopped by an automatic content filter before producing a source packet. Stop this preparation path and do not retry it through another agent, tool or access change. No broader access is requested. The private source exception is inactive. The canonical product and fresh Native beforeimage remain unchanged, and no target, Cargo execution, source review or runtime witness exists.

Preserve the durable base/roster/stop records. The unused unchanged temporary export was verified against all5567 bytes, modes and membership and removed to reclaim space. The alias/public-setup and complete-forest gates remain open. Continue unrelated ordinary sprint review and documentation within the existing workflow, without treating this stopped path as qualified evidence.


### Standalone complete-document writer frontier

INT fully read contracta3da4805 and the different clean assessment, and authenticated all three members and nine direct inputs. Select one fresh outer owned Option<Mutex<BodyNamespaceWork>> only in the genuine public standalone document coordinator. Initialize it after the existing document validation and root-binding scope setup, before declaration output. Preserve the one complete writer algorithm, separate later Body admission, actual Writer/marks allocation order and root-scope destruction.

Use only the two explicit private configurations: inherited parentSome/storageNone or standalone parentNone/fresh storageSome. Missing Source or work does not select a new root. Keep the same owner through the actual Whole W14, Frame missing-tail and span construction tails, then apply the genuine otherwise-success query. Actual fresh-slot initialization, Some-on-success delivery, exhaustive caller transport and safe local/incoming context borrows remain source gates. No empty-slot success, invented impossible-owner error, copied writer or changed item eligibility is selected. Independent item roots, Source publication, Native loans, descendants and provider/API qualification remain open. This is a finite design selection with no source lease, runtime or formal advancement.


## Proposed original empty-result owner and section disposition, 2026-11-29

NONAUTHORITATIVE until different-agent review and INT adoption. This reconciles the original replay/import/extract boundary only. It selects no additional public/private API, new Source operation, quota, formal completion or source lease. Existing Q517/Q520 candidate factoring remains a prospective implementation, not shipping callable availability. All A1-A9, F339 composition, LOCAL and final obligations remain.

### Direct selected section C and valid retained sections

Close the earlier conditional C decision by retaining its actually observed existing operation refusal: public opening succeeds with five paragraphs and qualified root/Body/section premises, then render returns invalid template: whole-range importer changed direct item correspondence. Original held model/package checks pass. This exact outcome was already executed in section-boundary-run manifest8cf6d38b and independently assessed. It is a named refusal control before recursive replay and optional extraction, not a new refusal, an opening rejection, repaired GREEN, schema judgement or global section exclusion. Do not introduce a section paragraph carrier, change include_final_section_properties, relax Item correspondence or catch this error.

S1's actual final direct section is outside the selected half-open repeat interval and remains an original root Item. S2's paragraph-owned pPr/sectPr stays a Paragraph Item in each copied occurrence and is retained-positive even when its scalar text is empty. The original document root/Body attributes remain with the actual parent/current owner, distinct from the synthetic copy envelope. These positive requirements remain decisive, including section type/position/geometry, root/Body metadata, held inputs and real save/reopen. Q460's separate metadata RED is not excused by this section decision.

Later private joined-gap runtime supplies original S1 and S2 passing bodies plus genuine byte/scoped valid-gap and ineligible-gap controls, with the original assertions retained. That is finite evidence at Native5e4c2d66/Templatead6bc9b0 with their protected lower source. The fifth sticky-wrapper new test fails its diagnostic assertion and four later requested bodies are UNRUN. Preserve that whole epoch and Q524. It proves neither current shipping composition nor all controls, Source readiness, F352 completion or a general prefix.

### Concrete template-local boundary and Results

The only production entry changes belong to the two existing post-recursive-copy extraction calls in replay_program_blocks. Retain ordinary factory/import, first-copy naming, companion allocation, prepare, drawing claims, direct Item count/kind comparison, recursive replay, and mandatory wrapper composition before extraction in the same order. Both general package_authoritative_body extractors stay nonempty-only for all old callers. Table-row/cell required-paragraph and physical non-Body routes retain their old policy.

Use the already selected Q517/Q520 generated-copy association and shared selector, without widening it. The real byte/scoped Body factory associates its actual generated body/payload endpoints only after old closure/inventory/unique-program success. Original/reacquired package programs have no such association. Actual replay records successful Item, retained gap and completed repeat contributions, then remaps the known payload through the successful prefix/output/suffix splice with checked arithmetic. Snapshot output length before moving output storage. An uncertain geometry conservatively retains the old extraction route. No text/whitespace/flattened-Item or equal-header proof, callback reevaluation or Original-source renewal is allowed.

After the unchanged scanner/namespace/Field/selection Results complete: actual nonempty Items use the existing copy algorithm and return Some. Qualified zero generated payload plus actual zero retained contribution returns None and appends nothing, without creating an empty Source. A nonzero no-element payload returns Some only under Q520's actual same-walk XML-S Text/CData/numeric-reference and parser-yielded Comment/PI observation. Every selected byte is copied verbatim. Any element, including a direct sectPr before filtering, blocks that gap-only success. Unknown/non-S/reference/coverage/owner cases take the old path/error. Missing Body and all earlier scan errors remain actual errors. No unavailable proof or caught error becomes None.

Q520 already selects a parser-fidelity local acceptance change: parser-tolerated miscellaneous spellings may pass. Preserve that disclosed limit. It is not a new full lexical validator or a promise that every former miscellaneous no-item refusal remains. Other malformed/template/owner/source controls retain their actual current errors.

Scoped wrapping and nonzero payload copies use the same actual operation.compose_sources, with existing source identity, range/map, sticky and publication/work checks. Existing Source result repeat/finish and actual allocation/import effects stay incurred, including when the final result is None. No refund, fresh operation/source_part, identity rewind, renewed role, credit or larger allowance is selected. Unexpected Err abandons the candidate and preserves the immediate input under the existing transaction.

### Discriminators and honest readiness

Require original nested first-empty/later-b1 and reversed order, empty outer/all-inner/empty-between, empty scalar versus no iteration and exact formatter delivery. Keep C's existing atomic correspondence refusal, S1 outside final section, S2 paragraph-owned sections and complete root/Body metadata. Pin actual byte/scoped zero and literal retained XML-S/CData/numeric/comment/PI payloads, direct-section/opaque/reference elements, non-S/unknown references, missing/wrong physical owner, real Source error order and retained nonempty siblings. Non-Body and row/cell routes need actual old-policy counterparts. No new test, runtime or source artifact is supplied by this amendment.

This closes C's disposition and names the complete already selected template-local outcome. Shipping composition still needs exact current-source reconciliation, genuine Q460 Body metadata/provider and all original controls. Existing private S1/S2 success cannot import an unapproved Body/Source candidate wholesale or excuse Q493/Q504.

### Minimal dependency and prefix reconciliation still needed

Separate original empty-result callability from future F339 companion composition and the Body-record/accounting interface F362 requires. Current ordinary replay/extraction uses existing operations and does not call the proposed F339 drain or F362 fourth terminal. However the present F352 formal F339 prerequisite and A6 LOCAL composition are real accepted obligations. This amendment does not delete that edge, rename A6 final debt or invent completed LOCAL.

Before any provider checkpoint, independently reconcile exact component causality and an executable finite LOCAL contract on the sole plans. Any proposed Body/empty provider prefix must use genuine qualified APIs, pass its actual required source/metadata/work/refusal gates and identify which remaining LOCAL obligations still bar whole F352 completion. If its consumer requires formal F352 completion, those obligations must actually be satisfied or an independently approved dependency restructuring must preserve them as LOCAL in the composed development order. An informal partial prefix is not completion. No such already approved gate is established here.

The observed readiness loop F352→F339→F333→F353→F362→F352 Body cannot be removed by assuming an API exists, accepting expected Err as GREEN, or borrowing a stopped experiment. The smallest next design action is this explicit component/gate causality review using the now concrete C/S1/S2 outcomes. No automatic source start, status change or user question follows.


INT bounded adoption, 2026-11-29: adopt the preceding C/S1/S2 and ordinary outcome amendment after independent affected contract pass1 SHA1aceeefac87d07cbc2e266956e4c834138f3e429b509c13dfb852c906f1498bc reached zero defects, smells and nitpicks. C retains its actual earlier atomic correspondence refusal. S1/S2/root/Body metadata remain positive requirements. This is bounded design closure only. The sole plan remains draft and the semantic dependency loop still requires explicit component causality and executable LOCAL-gate reconciliation. No source grant, completed prefix, formal readiness or final acceptance follows.


## Adopted current provider ownership, 2026-11-29

Root adopts causal separation647d763c after independent bounded reviewff1df5c4. F405 owns the current generated-body/Body-metadata component with its complete genuine LOCAL. F352 remains the full composed story after F339 and F405. Every original A1-A9 and all A6 LOCAL remain required. Earlier F352 ownership language for the shared current Body/Q460/Q492/Q493/Q497/Q504 and Q517/Q520 foundation now identifies the F405 provider contract, not an implemented API or completed F352 prefix. Existing signature, compatibility, namespace, parser-fidelity, work/error, storage/copy/guard and actual qualification duties transfer without deletion. The sole plan remains draft.

| Original F352 obligation | F405 complete current-component LOCAL | Mandatory later composed LOCAL owner |
|---|---|---|
| A1 minimal groups first-empty/later-b1 and reverse | Real current OLD failure, then actual b1/count1, no markers and save/reopen | Whole F352 after F339 retains original minimal fixture applicability and outcome. F338's actual qualified textbox A3 is independently re-earned on its own caller |
| A2 zero outer/all-inner/empty-between,0/1/3, empty scalar | Exact actual count/order and formatter distinction, no dummy content | Whole F352 with future composition. Any new F339-context interaction is F339/F352 LOCAL, never final-only |
| A3 retained outer scalar/plain/opaque/section/reference and Q460 | Current outer3 control, C refusal, S1/S2/root/Body positive ownership and all shared metadata/namespace/source controls | Whole F352 repeats affected composition and keeps real late companion payloads. New F339 context behavior does not retroactively replace core owner proof |
| A4 versioned/legacy/formatter/loop-only, body/row/cell and admitted discovery | Actual current direct-zero versus nested placement and old malformed cross-owner controls. Do not assume text-box coordinate repair is shipping | F338 owns its introduced checked textbox caller's nested-empty/legacy/formatter completion. F339/F352 retain actual newly introduced related/companion composition LOCAL |
| A5 formatter payload/path/location/order/count and atomic failure | Exact current callbacks, no callback for zero iteration, one for present-empty scalar, no dry-run | F338 caller context and F339 late note/context callbacks remain their LOCAL, plus whole F352 A5 |
| A6 actual approved F339 notes/endnotes/late contexts/retained originals | Preserve actual current copy/import effects, do not invent future policy or count | Entire original F352 A6 stays mandatory LOCAL under whole F352 after actual F339. F339's own drain/context gate also remains LOCAL |
| A7 malformed markers/types/keys/body/source | Named current first errors and actual unchanged package/model/held state, no Err-as-empty | F339/F352 actual new-context errors and immediate-input atomicity remain LOCAL |
| A8 scoped/unscoped, generated/raw/foreign/sticky Field Source, accounting | All existing source/copy/work/sticky/registration/publication rules at real reached operations, zero as well as nonempty/retained-gap outcomes. No allowance increase, credit/refund/renewal | F353/F339 own future producer/context semantics and their LOCAL composition. Whole F352 keeps A8 on the introduced union |
| A9 fresh/retry/reopen and approved unrelated vectors | Actual repeated independent render/retry, no leaked flag/context and positive metadata reopen | Whole F352 preserves affected composition. Existing final Python/Word/schema/three-host/hash/resource riders stay where originally final, not a substitute for LOCAL |

No original LOCAL is moved to final. Actual provider closure, approval, implementation and integrated completion precede dependent use. All whole-F352 future-composition and final gates remain due.

## S96.2 current provider boundary

The current F-X405 implementation owns the generated empty Body and
retained gap behavior in the provider split above. F-X362 and F-X355
are integrated and have passed their local checkpoints. Reuse the
existing minimal, reverse-order, outer section and scoped Body controls
on the post-F-X339 prefix. A passing minimal case preserves the
integrated F-X405 result. Qualify the later F-X339 composition on that
same actual prefix and attribute any new failure there.

The first composed check uses the original empty-inner and later-item
shape in both orders with real note references on the emitted inner
paragraph. Check the actual visible, retained and allocated note
owners, callback path and order, saved/reopened output, and the
original package on a missing key in an active copy. Retain the
planned late-header control and the rest of A1 through A9, including
the complete note/endnote/comment acceptance. An earlier Body-only
result supplies no proof of the F-X339 context or allocation.
Keep the current provider split and the existing final checks.

### Cumulative Native provider controls

The unchanged F405 control functions pass on the cumulative Native
prototype. Both group orders return one replacement and reopen with
only `b1` across legacy, grammar 1 and formatter. The section, owner,
cardinality, callback rollback, retry and required empty-cell body
assertions also pass. The 22-file receipt SHA-256 is
`7942c428136ce221d5368fd23e4bdcebdc153980485deff19ecc44573a06ffb0`.

The adjacent F338 text-box control saves one empty box followed by
one with `b1`. Both crossed-owner errors retain the original ZIP and
invoke no callback. This fixture inspects the saved OPC part. Its
13-file receipt SHA-256 is
`0f87988e8dfc605f1b0d24ea86be560b812aa123ada007947f5f6f71e410c5f7`.
The full note, endnote and late related-owner composition awaits
the actual F339 provider.


### Integrated sources and composed fixture sequence

The 54855c31a source contains the F-X405 implementation and the
unchanged `fx405_nested_empty_body_keeps_later_copy` regression at
`crates/rdocx/tests/regression_test.rs:433001`. The exact passed
provider assertions and their cumulative public run are retained at
`/private/tmp/s962-f352-cumulative-public.cnxizUSw/scope.md` and
`orders.stdout` in that directory. The sidecar keyed bank SHA-256 is
`7942c428136ce221d5368fd23e4bdcebdc153980485deff19ecc44573a06ffb0`.
This passing control has no notes, endnotes or late copied owners.

1. **Main G10c.** Use the five original paragraph strings in the
   provider test and swap only A/items[] and B/items[b1] in the data.
   In each public route expect one substitution and one reopened
   paragraph containing `b1`. For the strengthened formatter
   check capture the original Main paragraph at index 2 and assert
   path `item.name`, occurrence 0 and no callback for A. Assert
   the saved OPC Main direct children `p`, `sectPr`, in that order.
   The section/cell and malformed controls start from the adjacent
   F-X405 functions at `:433053` and `:433231`.
2. **Main nested note order.** Keep the exact G10c paragraphs and
   append one normal Footnote reference to the inner scalar paragraph.
   Seed the note with `{{ group.name }}/{{ item.name }}`. Use the
   existing Footnote factory and actual `add_footnote_ref` method.
   Run both [A,B] and [B,A] on fresh inputs. For the Endnote analogue
   use `create_endnote` with the checked inner paragraph as in
   `crates/rdocx/src/template.rs:9889`. On fixed composition the
   final Body has one `b1` paragraph and one ref of the requested
   kind, whose actual reopened note resolves `B/b1`. Independently
   trace both orders' retained original and already allocated
   intermediates, expected callback locations and note IDs. A
   later zero contribution cannot create a note solely to stand in
   for omitted output. An actual allocation reached earlier
   remains bound under the F-X339 retained-note policy even if no
   final visible reference reaches it. Establish exact totals,
   callback ordering and ID maps from the actual provider trace
   for each order. Preserve historical G10e, which adds outer
   content and has separate provenance. Add a matching missing
   active item property with document/held-source preservation and
   zero callbacks if refusal occurs during F-X339 preflight.
3. **Original related owner.** Put the same five paragraphs in the
   actual relationship-owned Header, then Footer, keeping Main as
   an unmarked sentinel. `document.rs:122444` provides the existing
   related owner discovery and checked ContentLocation insertion,
   and F-X336's separate minimal Header/Footer fixtures provide
   qualified physical owner construction. Compare each nested
   case to a directly empty loop in the same checked owner and
   route. Count only the emitted scalar, assert its original
   physical related callback location, and inspect the unchanged
   Main and actual related part on reopen. Keep row, cell and
   checked text-box controls separate.
4. **Late copied story.** Start from the actual nested Body
   bookmark-and-section copy recipe at
   `crates/rdocx/src/document.rs:145150`. It uses a header
   hyperlink to Loop and an actual copied paragraph-owned section.
   Start one fresh run with the empty group first and one with it
   last. Use two nonempty inner items for the surviving group to
   exercise both original and genuinely copied story paths.
   In the relationship-owned header place its own local loop using
   `header_items:[H]` and a valid normal-note reference in the
   selected header paragraph. The F-X339 A19 proposed late-header
   and disappearing-header controls govern the actual normal-note
   copies. Retain the no-Body-output control and its already
   allocated orphan if that allocation really occurred. Confirm
   the copied header and note owner tuples, original physical
   callback locations, visible referenced notes, retained
   originals and intermediates, and the entire late drain before
   callbacks. Pin amounts after actual copies are observed. This
   combined case and the A21 opaque-comment counterpart remain
   composed gates.

At the current Native join, `template.rs:3093` performs the ordinary
selected import and can record an actual companion allocation before
recursive replay at `:3114`. Verify the imported direct item
correspondence first. The generated payload and retained-contribution
facts at `:3170` select the existing optional extractors at
`:3202` and `:3238`. Their actual scoped and byte implementations
are at `crates/rdocx/src/document.rs:21926` and `:21897`.
A real zero-payload result omits only its current output. Keep
actual retained gap/section/nonempty Source behavior, previous
import effects, authoritative fallback and the established
malformed-error order.

The current normal-note allocation tuple is recorded at
`crates/rdocx/src/field.rs:7061`, with late selected dependency
allocations at `:8482`. Normal-note physical identities are
reacquired at `crates/rdocx/src/document.rs:66332`. The present
Native drain consumes an actual tuple and prepared origin at
`template.rs:4774`. Later copied-story replay at `:5017` can
append allocations before callback formatting at `:5058`. The
post-F-X339 composition must keep the context and real owner
for every reached tuple across the empty-result decision. Trace
existing actual allocation, output and callback boundaries rather
than classifying a pre-import selection as empty from its text.

### Preclaim composed note observation

On the sealed F-X339 candidate, both orderings deliver one visible
Body scalar and four retained notes of each kind. Each normal note
has two emitted scalars, for a total count of 17. Empty-first keeps
the original empty notes, the A and B intermediates and the visible
B note, with visible ID 5 of each kind. Empty-last preserves the same
actual contexts in physical order and uses visible ID 4. Every
retained intermediate came from an actual outer import. The empty
group emits no Body item. A real missing label leaves the original
archive and held paragraph locations intact before callbacks.
Supplying the label on the same document succeeds on retry.

The exact note-bearing test passed all three Native routes on the
private F-X339 candidate. The isolated original related Header and
Footer test also passed on the then-integrated product base.
Recheck their applicability after F-X339 integration. Keep the
mixed late related and opaque comment cases and all composed
A1 through A9 checks on the actual worker source.

### Checked companion provenance and priority

The exact missing grammar owner was the generated
`/word/header1-merge-2.xml` at `55..568` while the nested importer
allocated Footnote 4 to 5 and selected a later generated Header.
The selected related transport binds the existing checked input
index and captured owner. Register the actual completed output
against the exact installed package and Source after existing
graph validation. The scoped decoder's independent package Arc
does not itself establish custody. The existing checked Source
handback proves that the retained pre-decode pair is the actual
owner. A distinct byte-equal package cannot supply that identity.

The related scope and copied destinations retain the original
formatter locations. Saved and reopened relationships identify each
physical generated part. Both group orders and the legacy, grammar
1 and formatter routes passed the earlier isolated controls. The
physical late Header case has count ten, note IDs 2 to 9 retained,
and two visible generated ref targets 8 and 9. The competing
Header and Footer case holds the ordered lexical scopes and keeps
the literal Header epilog comment and Footer processing instruction.
An actual retained Word comment's normal note remains at the root
while the nested inner reference selects its own copied note. The
complete and split anchors that the existing F407 policy refuses
retain their original errors.

The prior distinct byte-equal package diagnostic reached the actual
copied-root check in all six route and order combinations. It
refused before callbacks and preserved the original archive.
Its receipt and exact source restoration were captured separately.
The updated two-error discriminator exercises the actual copied
metadata reservation and original grammar owner refusal in the same
render. The actual run preserves the old refusal when both
are present and reaches the new allocation refusal by itself.
Each refusal preserves held paragraph observations and exact
archive bytes and delivers zero callbacks. The unarmed retry
succeeds on the same document. A related transport can reserve
metadata only if the current import reports the matching fresh
copy tuple. Equivalent reused companion parts have no such row
and retain their existing path. The exact isolated reader and
companion composition passed all 13 scoped selectors, including
saved and reopened notes, Header and Footer suffix content, the
Body metadata lifecycle and existing provider controls. The
private receipt SHA-256 is
`429fa80129f2047ef83d1563ae731421bcf09f7bcdd1cfa828ff799e37aa2486`.
This earlier receipt records its independent source scope. The
integrated F-X339 checkpoint above now supplies the actual provider.

The separate all-empty case keeps the same authored section and
Header note loop. Both outer groups have zero inner items. In each
of the three Native routes the saved Main has only its required
final section, no Header relationship or generated Header parts,
and no visible note references. The saved note IDs are 2 to 5.
ID 2 is the original note. Three actual allocations remain,
including orphan ID 5 with the evaluated value H. The formatter
receives empty values for the first three and H for the fourth,
all at the original note location. The all-empty and mixed exact
selectors passed on the same integration build. The private receipt
SHA-256 is
`2ffae5a87af043e718d8344d8c83941eaa067661a31750d468ac34926583f9cb`.

### Exact preclaim paired replay

A source-checked F-X339 worker build on claimed Base
`113ed678a30f3c9d7ad3409877e27269637e0b96` supplied the ordinary
Native rlibs for the standalone public fixture. The same fixture and
test assertion were linked to the independently pinned F-X352
post-entity projection. Both direct test links succeeded. Actual
F-X339 runtime exit 101 followed all six expected checked-grammar-owner
refusals. Each compared the original 6,762-byte ZIP and all eleven
physical paragraph observations, and observed zero callbacks.
The F-X352 runtime exited zero with all six success cases and the
saved/reopened count, generated relationship and note assertions.

The authenticated paired receipts are held at
`/private/tmp/s962-f352-claim-base-red.07DS5sbq`. The F-X339 receipt
is `94bf5f467bfd9debf4c8ffa96fa6a3968afd36fbe3f17e09ff79618ce449c28f`.
The F-X352 receipt is
`858d6e0745e46ac706b95bb0a1fba31332acc020fdb1642329ba06b58293811e`.
Test-only integration patch SHA-256
`740b9b2a4aa0cfdb14ec6b1a66642cdd5090a93b1afade4c3cba54a8ceda3ae9`
includes the exact generated Header selector and caller preservation
assertions. The actual claim-Base pair must still be run.

The full 16-selector post-entity Native receipt
`518bb10f9888e6ad219c243e919249503bc4a1b9a2b5cafd2f5990a11598349f`
and strict affected Clippy receipt
`5c924ff8cd9dce8ecffbd7c6ef9076b633300f09eb6933dc1a7f866be5fe9db3`
are under `/private/tmp/s962-f352-post-priority.c03sv6hs`. These
cover the private composition following the entity and priority
changes. The separate earlier 13-selector and all-empty receipts
retain their earlier source scope. The F-X352 product and HLD
patches apply-check against the integrated F-X339 product with
the reviewed alias index. The scoped worker reruns remain mandatory.


## Actual claim and scoped qualification

The exact claim Base was `e32840bb62ba8a6f376071c0eb76233460052bf1`.
The Base reproduced the six late generated-Header refusals with
6,762 unchanged caller bytes, all 11 held physical observations, and
zero callbacks. The F-X405 Main provider control passed on this Base.
The verified actual claim-Base receipt SHA-256 is
`84130ee5bc247832db4ea4703e1fa58a697c8ad774d9c74c69326f6d05f1a196`.

On the remediated worker all 19 exact local selectors passed. The
strengthened mixed case and all-empty control preserve the requested
output, actual saved relationships and note counts across the three
Native routes. The live candidate checks the exact copy tuple and
retained Source pair before reserving metadata. The two actual
grammar-owner and allocation fault arms preserve first-error order,
zero callbacks, exact caller bytes, held locations and a successful
same-document retry. The earlier byte-equal distinct-package control
continues to apply to the unchanged checked package/Source comparison.
The fresh and reused companion checks use the actual ordered trace
and the copy tuple emitted at initial, forked or suffix publication.

The exact worker receipt SHA-256 is
`900b40531b1a414e1f5524a176ce23cbaa7fadfc78d287d2a63cc31dfa751a30`.
Strict affected Clippy and the second independent microscope passed.
The final installed-binding, workspace, Word, schema, compatibility,
deterministic hash and sprint review remain pending. Keep the plan
approved until the integrated union is verified.
