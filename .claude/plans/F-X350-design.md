# F-X350, Render templates that hold argument-free complex and simple fields

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: F-X346, F-X336
**Test gate**: regression

The original contract came from the design handoff. The current
source checkpoint adds direct observations and prototype evidence for
B1 and B2. A separate reviewer approves the design before claim.

## Problem

Authentic controls show complex PAGE, NUMPAGES, DATE and SECTION
refusing in Main ranges and simple PAGE refusing on all three Main
routes when the actual copy reaches its prepared work limit. The
F-X336 provider already handles local PAGE in Header and Footer.
The remaining refusals occur when real copies lack exact proof for
their copied Fields. Reusing the drawing inventory output only moves
those refusals to later producers.

F362 owns qualified borrowed inventory and F346 consumes that actual provider for legacy-form acceptance. F350 follows the actual F346 checkpoint and owns separate complex/simple argument-free-field acceptance. If those providers already repair the entire invariant, retain tests and causal evidence instead of inventing a new product edit or false Base RED.

## Spec reference

- docs/hld/14-development-backlog.md:9803-9815, expanded F350 title/scope, S size, F-X346 and F-X336 dependencies, regression gate and Q-S961-INT-86. CURRENT_SPRINT's F350 wrapper coverage paragraph records the same adoption. Simple counterparts are existing-owner scope, not new findings.
- docs/hld/10-bindings-spec.md:2912-2948, Native legacy/versioned/formatter template entrypoints, checked owner boundaries, range grammar, callbacks and atomic publication. Existing copied-header refusals remain their own contract, not silently broadened by this story.
- docs/hld/04-opc-and-packaging.md:2940-2978, scoped Source identity, generated/current/original correspondence, finite work and actual production. Lines2506-2508 describe current-model/source qualification and complete fallback, not a source-by-name shortcut.
- Integrated F-X346 product `69cff0f51` and checkpoint `46c36ca97`. Its actual direct Body legacy-Form receipts do not admit bare argument-free fields.
- Approved F-X336 Approach at `54855c31a` specifies checked physical Header/Footer authority and per-copy proof. F-X336 is integrated at 42d63a0ae and its local prerequisite is recorded at 08451b60c.

No external application parity, new field-evaluation semantics or XML schema capability is proposed. Current HLD and pinned actual source define the existing operation being repaired.

## Dependency readiness

The formal prerequisites are F-X346 and F-X336. Both are integrated
at sprint checkpoint `08451b60c`, with the F-X362 qualified inventory.
Re-pin the current callers and Lower sources at claim Base. The
prototype and fallback controls described below establish the
representative Main and related mechanism. Complete acceptance still
requires an approved worker and the asserting test matrix.

## Actual observations and provenance

The observations in this section predate the integrated providers. See the current-source baseline below.

No per-story custody HANDOVER exists at the expected s961-f350-design-1 path. The source evidence is the F346 custody HANDOVER plus /private/tmp/s961-f346-codex-design/FEASIBILITY.md, original/corrected sources, logs and receipts. Its current producer was retained F356 Native82c4a19da4cf8d33fc51a06ecc62c54794d50123a30d57d5161b2836d314114c, linked read-only with its actual dependency directory. That dependency was explicitly released. No executable or target is reused here.

At that producer boundary there are51qualified F350 observations:24complex body/range refusals,3simple PAGE body refusals and24corrected outside-related complex renders. Other simple NUMPAGES/DATE/SECTION and related placements are unperformed matrix obligations, not newly established failures. The six historical trace controls are separate rows, not additional F350 matrix success.

All27current body/range/simple errors leave the original serialized document unchanged. The simple PAGE formatter case calls Body title #0 once before the late error. This is disclosed, not a separately established callback-atomicity defect. The24corrected related cases render the body TITLE scalar, retain qualified hdr/ftr roots plus actual field instruction/cache and reopen. They do not prove related local-range or simple-field behavior.

The initial24related fixtures had unqualified hdr/ftr roots and were invalid controls. Initial source/log/receipts remain unchanged, followed by a separate24case correction. Never reuse their results as valid related evidence. Across the wider F346 investigation,131physical calls yield107qualified observations,71refusals/36renders. Those totals are not all F350 cases or an asserting GREEN. Both observer processes exit0 while printing product failures.

Recorded source identities are Native document075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5, fieldb8a94c86418d8cd9957535fe696c512d5f8ad863bcd77fe8f15f6da9cba9319b, templatef8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8, lower text893dc32e01eeef901e235f57334c9f2031ef5c3b373366359e06e37d17a1cfbf and lower document27d5427f287e49ebeb04180114b22912e96612374472b5e9008414c84995574a. Evidence pre/post guards match390initial and391corrected identities. Their commands/profiles belong to those old executions, not a new current test here.

The earlier instrumented PAGE trace shows7successful201byte copies and refusal on attempt8, with emitted1407 plus requested201 exceeding allowance1518. Other successful cases show26positive-byte copy records. Neither is a current inventory call count, a required quota or a timing metric. The ledger correctly charges real copies. The unrun64slot form prototype is not this story's algorithm.

## Public API and compatibility contract

Keep existing signatures and routing:

```rust
Document::render_template(&mut self, data: &serde_json::Value) -> Result<usize>
Document::render_template_versioned(&mut self, data: &serde_json::Value, grammar_version: u32) -> Result<usize>
Document::render_template_with_formatter(
    &mut self,
    data: &serde_json::Value,
    formatter: &mut dyn FnMut(&TemplateFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>,
) -> Result<usize>
```

Versioned1 and legacy keep their existing grammar. Invalid versions retain existing refusal. Formatter is grammar1 with current occurrence context, text carrier validation and original physical callback locations. Scalar-free loop-only means the same existing operations on a range without scalar tags, not a new API. Returned counts track template scalar occurrences, not the number of PAGE/DATE fields or duplicated caches. Python keeps existing optional grammar_version and no formatter callback. No CLI/WASM template capability, field setter, clock, locale, page evaluator or public Source API is added.

The primary fixtures use bare PAGE, NUMPAGES, DATE and SECTION with zero instruction arguments in both complex fldChar and simple fldSimple representations. Formatting switches and other fields are controls, not a reason to strip options or impose a new grammar. Render replaces template tags and expands admitted owners. It must preserve each field's existing prepared-current instruction/cache, dirty/lock state, run properties, retained source and namespace role. It does not reevaluate DATE against ambient time or update pagination to a new page value. Existing normalization may still occur according to its established current-source writer policy. Compare against the same input's no-template staged baseline when byte normalization already belongs to that path, rather than promising raw ZIP equality.

Main, header and footer local ranges are in scope where the current template grammar admits them. Existing unsupported copied-header mixtures, ambiguous source owners, private/unknown placements and malformed inputs keep their established preserve/refuse behavior. This does not turn existing broad copied-header or field-update limitations into new support. Within the admitted owners, simple and complex wrappers must both work without being silently flattened, dropped or reclassified as ordinary text.

Zero items remove fields only inside the removed range. One/many items retain one field per actual copied occurrence. An outside field remains present exactly once with unchanged current cache. A successful no-op must not publish a synthetic modification. Any established failure leaves the source document unchanged. Callback ordering and error precedence remain the existing contract. This repair adds no stronger callback rollback guarantee from the observed late-error disclosure.

No signature or XML admission change is intended. Refusal-to-success on admitted inputs is an intentional behavior correction, with copied caches still unchanged. Final three-host SemVer union remains authoritative. No current Python/native application or schema validation result is claimed.

## Approach and concrete resource boundary

The shared call path at `54855c31a` is
`crates/rdocx/src/template.rs:4274` and the current-root refresh at
`:3815`, then `crates/rdocx/src/document.rs:66133` and qualified
borrowed program construction at `:26070`. Current model preparation
at `:39655` uses the Native cache and source checks in
`crates/rdocx/src/field.rs:24651` and `:24675`. The Lower simple and
complex entry points are `parse_simple_field` and
`project_complex_fields` at `crates/rdocx-oxml/src/text.rs:18950` and
`:23237`. Keep both actual parser paths and their complete Field
coverage.

Bare instructions have no argument slots. The real raw, name, cache
and inherited scope still participate in `initial_field_work_bytes`
and `NormalizationInputWork` at `text.rs:3631` and `:3758`.
The charged publication reservation at `:7955` keeps the same
operation, charges real copied ranges and retains sticky refusal.
The direct Body first-copy condition at `template.rs:2960` and
`crates/rdocx-oxml/src/document.rs:17464` is the implemented legacy
Form route. The ordinary fallback remains the route for this
argument-free baseline.

The Main simple historical frontier maps to the current childless
item selection at `template.rs:2493` and the actual Lower
`compose_childless_template_item_classified` at
`crates/rdocx-oxml/src/document.rs:15342`. The Main complex historical
frontier maps to import at `template.rs:3093` and the generated
Body envelope in `crates/rdocx/src/document.rs:66530`. Both are actual
materializations. Confirm the first refusal in the claim build before
choosing a correction. Keep preparation read-only where provided, and
keep namespace, aggregate, repeat, import, writer and final output
copies charged. Matching bytes alone supply no exact Source or owning
Field evidence.

For the related local ranges, the first actual selected item uses
the ordinary debit under the approved F-X336 Approach. Qualify
exact original intervals from the checked physical Header/Footer
owner. Install proof on the actual new output only after that
copy completes. Later namespace, aggregate, repeat, packaging,
Body envelope, nested replay, formatter and final output copies
can use only their own complete installed images under the
provider contract. The internal Body envelope keeps its actual
parsing and generated-coordinate roles. A Main or note path has
no related owner authority.

The F-X336 related census reads the existing
`is_template_related_field` predicate in
`crates/rdocx-oxml/src/text.rs:3809` and its actual grammar
observation at `:5747`. It admits REF, PAGE, GOTOBUTTON and HYPERLINK.
PAGE is the only overlap with this story's PAGE, NUMPAGES, DATE and
SECTION group. On the integrated provider, simple and complex PAGE
pass in actual related owners. Local NUMPAGES, DATE and SECTION
refuse at the per-item copy until the prototype observes their own
qualified images. Apply that observation only to selected local
copies. Keep the existing fresh-part predicate, full acceptance
obligations and exact passing controls.

For admitted nested and SDT controls reuse existing physical inventory
and grammar. The existing nested Body/cell/Header and opaque/inline
control tests at `document.rs:122444` and `template.rs:7261` are the
closest owner controls. Qualify the simple and complex Field in the
same actual owned ranges and compare any unsupported control against
the exact claim Base. Note placements stay predecessor controls where
they use the preexisting note loader, with no request here for new
note-template ownership.

The actual refusal sites, selected Field ranges and charged work below
determine the correction. The worker rechecks unqualified owners and
preserves the existing work limit and parser admission.

If providers already pass every criterion, the F350 deliverable is asserting regression/acceptance evidence, HLD intent reconciliation where earned, independent review and its own labelled workflow commit. Old failing observations remain historical. Passing current Base rows are controls, not fabricated RED. Do not manufacture product churn merely to give this story a code patch.

## Consumer map

| Rule | Actual callers and contexts | Shared policy boundary | Compared lifecycle |
|---|---|---|---|
| Public argument-free render | Existing three Native entrypoints, Python legacy/versioned delegation | Existing grammar/owner/scalar counts, no field evaluation | Render, callbacks, save and reopen |
| Read-only inventory | template_programs_scoped, canonical_root_base and prepare_template_source_programs_in | Actual F362/F346 qualified parent and range, no duplicate materialization | Original/current model versions, related/main refresh |
| Complex Field source | Existing complex parser/prepared_current_field/current-source writer | Actual begin/separate/end source, current cache and copied coverage | Accepted parse, normalization, range copy and output |
| Simple Field source | parse_simple_field and same Native preparation/publication | Qualified fldSimple/instr, current cache and actual source mapping | Accepted parse, render, saved wrapper/instruction/cache |
| Related and range owners | Existing header/footer source resolution and local ranges | Actual relationship owner and paired bytes, existing copied-header restrictions | Outside/local range, same cache and callback location |
| Charged production | compose_sources/repeat_source and current publishers | No renewed Original/current authority, finite real Field-copy demand | Real output, exhaustion and subsequent sticky refusal |
| Controls/dependent forms | Actual F346 source/form acceptance and current F329/F331 cases | No causal reattribution, no broad repins | Current provider composition and final union |

## Behavior contracts and evidence

| Input boundary | Expected behavior | Actual evidence | Remaining discriminator |
|---|---|---|---|
| Complex four built-ins, main outside/range, three routes | Admitted render, prepared cache/instruction retained |24current refusals, original unchanged | Actual provider-Base/fixed or passing-control attribution |
| Simple PAGE main outside, three routes | Same bounded-source invariant |3current refusals, one formatter callback before late error | Genuine asserted current composition |
| Related complex fields outside range | Render body scalar and retain actual related field |24corrected current renders with saved qualified roots/cache | Passing controls, not fabricated RED |
| Other simple fields/related local ranges | All original scoped acceptance retained | Unperformed | Actual public matrix and Source coverage |
| Scalar-free/zero-one-many and nested wrappers | Correct actual field count and owner, no manufactured scalar count | Unperformed | Independent XML and current parser observations |
| Foreign/generated/sticky/stale | Preserve actual input role and refusal boundary | Existing source contracts only | Focused actual current-operation integration tests |

## Acceptance criteria

The last two columns preserve the initial evidence inventory. The
current diagnostic observations and worker obligations follow below.

| ID | Concrete input/consumer | Required observation | Initial local evidence | Initial open work |
|---|---|---|---|---|
| A1 | Complex PAGE/NUMPAGES/DATE/SECTION in main mixed/own paragraphs, all three routes | Successful ordinary template substitution, outside field once, same instruction and prepared cache | Existing24body/range rows converted to asserting scenarios with A3 | Actual provider composition unperformed |
| A2 | Simple versions of all four fields, same main contexts/routes | Same accepted render and cache/instruction preservation, real Field remains present | Simple PAGE3historical errors, other names pending | No extrapolated simpleGREEN |
| A3 | Each representation with0/1/3items in main range, plus scalar-free loop-only | Exact0/1/3Field occurrences and cache values, scalar count follows tags only. Outside fields untouched | Existing regression entrypoint, known expected physical XML vectors | No successful multi-copy claim yet |
| A4 | Header/footer outside controls and local ranges, both representations | Current relationship-owned part, exact field/cache occurrence count, body/related scalar policy preserved | Retain corrected24complex outside cases and add simple/local-range legs | Other related placements unperformed |
| A5 | w and alias roots, BOM/declaration, admitted inline/control/table wrappers | Qualified same owner and physical coordinates, saved instruction/cache survives reopen | Bounded paired main/related/representation controls | Existing unsupported owner policy unchanged |
| A6 | No tag/no range, empty collection and rejected version/malformed markers | No-op stays no-op, removed range removes only its fields, established refusal atomic | No-action staged baseline plus actual Native before/after | No new callback rollback contract |
| A7 | Cache differs from possible current date/page, dirty/lock/format properties and lexical instruction whitespace | No ambient reevaluation, invented page update, cache stripping or option loss. Existing normalization only | Raw saved spans plus independently read current Field/cache observations | No evaluation parity claim |
| A8 | Known generated Source equal to frozen bytes, foreign and sticky operation | Never new Original/input credit, producing foreign/sticky refusal survives, fieldless compose after sticky still fails | Existing actual source-operation test patterns | Current provider integration proof due |
| A9 | Same model unchanged then actual model edit, package-byte edit and range/owner mismatch | Only qualified current parent/range borrowed. Stale/foreign/unproved source cannot become silent literal fallback | Actual F362 consumer tests plus representative public re-render | Provider closure B1 pending |
| A10 | Real repeated output and growing owner sets with no duplicate inventory copies | Actual finite paid producer work, no hidden copy, no quota/role renewal. Record true allocation/copy amounts | Existing provider counters and actual Source/Field reservations | No constant7/26/64/245 pin or performance claim |
| A11 | Unbalanced field structure, unknown field or malformed metadata/owner plus valid neighbor | Preserve actual preexisting parser/fallback/refusal policy, no new typed admission or disappearance to evade work | Characterize current Base, retain exact expected outcome/source/error | Unperformed, approval cannot invent a success/refusal |
| A12 | Save/reopen and repeated render, current F346/F329/F331 affected controls | Same valid cache/instruction/owner and callbacks, only intended refusal-to-success deltas | Actual current source-bound controls, no unexplained repins | Whole Native/binding/source/risk final union |

The current A11 observations below establish the baseline for the
tested unknown and unbalanced inputs. The worker verifies additional
malformed combinations against the exact Base while retaining the
admitted-field requirements A1-A5.

## Test matrix

| Case family | Required axes and sampling | Independent observation | Wrong implementation rejected |
|---|---|---|---|
| Bare built-ins | All four names, simple/complex, three public routes in main | Known instruction/cache count and unrelated TITLE output | Fix only PAGE, only complex or only versioned |
| Range cardinality |0/1/3items for main names/representations, scalar-free branch | Physical occurrence count, unchanged caches and returned scalar count | Strip Field, skip copy or count a field as substitution |
| Related scope | Both header/footer, four names and wrappers outside, representative local-range0/1/3and no-op | Correct relationship-owned part/root/instruction/cache | Preserve only body, stale part name or omit simple coverage |
| Namespace/offset | Main and related alias, BOM/declaration, nested scope | Independent physical byte spans and qualified names | Raw prefix/local-name or constant-offset fix |
| Prepared cache | Different stored value, optional switch, dirty/lock/properties, accepted nested result control | Existing prepared-current meaning and exact unaffected bytes | Reevaluate DATE, drop PAGE cache, force simple to plain text |
| Invalid with positive neighbor | Broken template markers/version, characterized malformed/opaque fields, valid field next to it | Established refusal/fallback and candidate atomicity | Global parser exemption or lost error/Field coverage |
| Source lifetime | Unchanged/edited model, edited package, selected range/owner and two operations | Actual qualified borrow or existing failure, no implicit re-ingress | Stale opening token, bytes/hash/name provenance recovery |
| Paid output | Actual parsed known Field versus generated/equal bytes, real output copies and sticky failure | True producer/copy counters and final resource error | Unmetered copies, invented slots or renewed input |

The four names and two wrappers are mandatory primary axes because instruction/cache/source sizes and parser routes differ. Owner/namespace/stale/opaque combinations use a risk-based basis, not every Cartesian product. At least one related local range of each wrapper and each related part kind, one short-cache bare field and one longer prepared-cache field are required. Absence of an unrun combination is recorded, never filled with a copied aggregate result.

## Test plan

Test gate regression. Add tests inside existing crates/rdocx/tests/regression_test.rs, with helpers in its existing structure, and focused existing document.rs/field.rs test modules only where a private consumer needs direct assertion. No new test file, binary or module.

Name the actual public regression `fx350_argument_free_fields_keep_prepared_caches_across_template_routes` in the existing regression entrypoint, and the private current-operation control `fx350_argument_free_field_source_work_is_qualified_and_paid` in the existing document.rs test module. Both use the actual shipping consumers. The focused commands are `cargo test --locked --offline --jobs 2 -p rdocx --test regression_test fx350_ -- --test-threads=1` and `cargo test --locked --offline --jobs 2 -p rdocx --lib fx350_ -- --test-threads=1`. Use the actual worker manifest and working directory, shared sprint Cargo target, pinned toolchain and requested stack. These commands run after claim.

A genuine LOCAL checkpoint, if INT explicitly uses the workflow dependency-prefix exception, requires those actual source-bound assertions and earned controls, meaningful negative/restored outcomes, independent zero-defect/zero-smell/zero-nitpick microscope, exact integrated-source correspondence and required status-policy checks. Approval or this plan alone does not qualify. Full Native/Python/Word/hash/source/risk/three-host riders remain final integrated debt, and final plan/ledger completion waits for that actual acceptance.

Use public render operations for behavior. Save packages, resolve actual header/footer relationships and independently collect qualified complex instrText or simple instr plus cache spans. Compare known expected values and counts, not just reopen success or a producer-derived digest. Cross-check parsed Field/current cache through existing actual lower model reading after save. That parser is a second consumer observation, not an external native oracle. Pure observer exit0 with printed errors is never GREEN.

At actual provider-complete claim, capture Base/source/config/artifacts and port assertions before product edits. Classify already repaired rows as passing provider controls. Use genuine semantic Base RED only if an unmet criterion actually remains. If all rows pass, retain the evidence and stop before an invented repair. Prototype/approval must first settle B1/B2 and baseline classes, without claiming that this future process already happened.

| Timing | Command/case category | Required meaning |
|---|---|---|
| Design, after source lease | Representative actual F362/F346 composition, at least main complex/simple and qualified related controls | Concrete provider consumer/interface and both wrappers, not approval from headings |
| Claim/local | New asserting scenarios on unchanged actual Base and applicable prior controls | Genuine RED versus provider GREEN attribution |
| Fixed/local if correction earned | Focused A1-A12 plus exact source/role/paid-copy checks | Actual fixed acceptance and meaningful restore |
| Local negative | M1-M9 below and restored final controls | Real semantic failure, no compile error as kill |
| Local scoped | Earned library/regression controls, fmt/check/strict changed-crate clippy/prose/adapters and independent microscope | Source-bound scoped gate, no broad per-worker repeat |
| Final integrated | Complete regression/integration/Native/Python/binding/source/risk union, Word/native riders, hash49 and three-host SemVer | Actual final source, pending external qualification remains explicit |

| Mutant | Concrete discriminator |
|---|---|
| M1 | Restore duplicate inventory materialization at an actual selected provider consumer. Paid-copy/counter and short bare Field case reject it |
| M2 | Skip simple Field source ownership or erase its wrapper/cache. A2/A3 exact instruction/cache and parsed Field count fail |
| M3 | Exclude bare instructions from Field-copy coverage to evade work. A8/A10 actual known-Field producing/sticky tests fail |
| M4 | Inflate allowance or renew ingress on refresh. Finite no-op/current-version and generated-equal-byte controls reject extra rights |
| M5 | Reuse source by stored opening token, part name or equal bytes. Actual model/package edit and foreign/range-owner controls fail |
| M6 | Bypass paid real repeat/composition. Positive real-copy demand and eventual known-Field/fieldless sticky refusal fail |
| M7 | Reevaluate or blank DATE/PAGE caches during render. Explicit deliberately different stored cache and no-action baseline fail |
| M8 | Keep only first copied Field, omit zero-loop deletion or inflate scalar count. A3field cardinality plus callback/return count fail |
| M9 | Scope repair to main/complex/w or remove alias/BOM qualification. Related simple/alias/physical coordinate basis fails |

All variants are unperformed design obligations. When providers already supply the required product correction, exercise applicable precise variants against that integrated path, never ship a reversal or pretend a test-only change made prior failures pass. Equivalent variants need concrete alternative discriminators and truthful kill classification. No quota or parser exemption is a shipping option.

## HLD impact

- docs/hld/04-opc-and-packaging.md: clarify supported template inventory is read-only selected-source borrowing while actual complex/simple Field publication/copy remains metered. Preserve all current Source roles/refusal and lower imported writer rules. Consume F362 mechanism without duplicating an incompatible second description.
- docs/hld/10-bindings-spec.md: state existing render operations preserve supported argument-free complex/simple field instructions and prepared caches in main and admitted related local ranges, including zero/many copies. Keep current count, formatter, owner, no-evaluation and transactional boundaries.

Only earned intent clarifications are written after actual implementation evidence. If both clauses are already fully satisfied by integrated provider HLD, record exact content identity and require design reconciliation before adding redundant prose. HLD14/Q86 are already centrally registered and are not edited by this private phase.

## Risk routing

| Trigger | Reading and exact added obligation |
|---|---|
| Parser/serializer/shared source path | HLD04/HLD06, both wrappers, qualification, unknown-source preservation, actual saved instruction/cache and affected part comparison |
| Shared semantic behavior and grammar cardinality | Current template spec/differential-testing composition, all public routes, main/related/range,0/1/3and malformed controls |
| Cached/current Source and bounded work | Actual provider closure, fact-changing model/package publishers, selected ranges, finite paid copies and generated/foreign/sticky checks |
| Behavioral compatibility/bindings | Exact current parser/preparation source, no public signature change, actual intended deltas and final installed Python/native/three-host union |

No new rounding, unit, trait, generic, feature, module, dependency or public Source API. Final complete checks and external oracles run once over the integrated risk union. No timing, RSS or generic Word roundtrip substitutes for actual Source-work correctness.

## Hash harness

Expected49entries unchanged. Never re-record the baseline. The labelled story commit records actual refusal-to-success or test-only provider acceptance and independent review, not a hidden behavior change inside a refactor. Every unexplained final harness delta blocks acceptance. No harness result is claimed in this design phase.

## Rejected alternatives

- Add an argument-like slot for every bare field or increase a quota until the observer exits0. This neither removes copies nor proves true work bounds.
- Stop charging copies solely because their caller is inventory. Actual copies remain work.
- Treat simple/complex forms as the same untested wrapper or flatten them to text. Both parser/publication routes require proving.
- Reevaluate counters/dates, invent page values or discard cached display. This task renders templates, not update_fields/pagination.
- Re-admit a saved/foreign/generated source by name or bytes. Equal payload is not input authority.
- Require another product patch when F362/F346 already pass. Preserve causal tests/evidence and use a truthful workflow result.

## Open questions

Standing user rulings allow INT to adopt recommendations without another question. These local IDs are draft decisions, not new finding registrations.

| ID | Affected acceptance | Recommendation | State |
|---|---|---|---|
| Q-F350-1 | All, B1 | Consume the F346/F362 inventory and F336 paid Source producer contract | Current Main and related provider composition demonstrated. Preserve mixed Form and retained roles in production |
| Q-F350-2 | A1-A5/A8-A11, B2 | Require actual representative simple and complex composition and baseline owner and fallback characterization before approval | Current prototype and malformed and unknown controls qualify the design. The complete asserting matrix remains due |
| Q-F350-3 | Scope | Keep simple PAGE/NUMPAGES/DATE/SECTION in this existing story, no duplicate findings | Adopted centrally asQ-S961-INT-86, actual tests pending |
| Q-F350-4 | A6/A7 | Preserve caches and existing callback/publication semantics, disclose late callback without new rollback guarantee | Recommendation follows current methods/spec, no new evaluation policy |
| Q-F350-5 | Actual claim | If integrated providers already pass all criteria, deliver tests/acceptance and earned HLD reconciliation with truthful causal attribution | Keep passing controls and attribute measured Main refusals to their first actual writer |
| Q-F350-6 | All | Retain registeredS while provider owns inventory mechanism, escalate a demonstrated larger consumer repair before scope changes | Recommendation only, no metadata edit |

## Implementation checklist

- [x] Obtain actual approved provider contracts, settle B1 interface/authority and B2 representative composition/baseline policy before plan approval.
- [x] Independent contract review by another actual agent and INT approval. This designer cannot independently review its own F350 design.
- [x] Claim only after the F-X346 and F-X336 local checkpoints are integrated, with an exclusive worker worktree and the declared source and target configuration.
- [x] Re-pin actual source/config/artifacts and execute asserting Base/control scenarios before product edits.
- [x] Implement only causally earned existing-file correction, or preserve tests-only provider attribution if all criteria already pass.
- [x] Actual focused GREEN/negative/restored controls, listed HLD reconciliation and scoped checks.
- [x] Independent code microscope until0defects0smells0nitpicks, then normal prepare/integrate workflow.
- [ ] Final whole Native/Python/source/Word/hash49/risk/compatibility acceptance and delivery ledgers, no push/baseline shortcut.

## Contract closure

The contract retains all four names, both wrappers, all three routes,
scalar-free loops, Main and related ranges, outside controls, zero or
many copies, prepared caches and malformed and positive controls.
The source-bound design observations precede the scoped implementation
qualification recorded below. The integrated final sprint checks and
delivery ledgers remain due.

## INT draft adoption

The initial adoption assigned the simple counterpart to Q86 and
required actual provider controls before approval. The current
source evidence and selected proof below supersede that initial
dependency checkpoint. The design review precedes the worker lease.

### F-X353 prefix preflight

A disposable Native preflight used the corrected integrated F-X353
prefix with the F-X346 diagnostic switches inactive. It revisited all
four bare built-ins in both wrappers and all three public render routes,
using the same short cached value. The 33 outside-range observations
per item count rendered. All 24 range rows rendered on zero items and
removed the in-range Fields. With one item, six rows rendered, which
were simple NUMPAGES and SECTION on all three routes. The remaining 18
refused. On three items all 24 range rows refused. The preflight exercised the existing copy sequence. The F-X346 provider
dependency, the related-owner and paired wrapper matrix, and the F-X350
approval and implementation gates remain due.

### Related PAGE observations before the provider

The full original F4c archive and six minimal or regenerated
controls now have complete-input results on the authenticated
ordinary `4426a7e52` Python wheel. The original holds a separate
two-item Body range. The related range succeeds at zero items
and refuses at one and three on the original, both minimal
simple inputs and both in-range complex inputs. All refusals
preserve the exact pre-render package. The regenerated outside
range complex header and footer render at all three counts and
retain the related part byte for byte. Legacy and grammar 1
agree on all 21 pairs. The fixture manifest and observation log
digests start `c8b63444` and `9d8adb7c`.

The same seven inputs also ran across 63 Native calls on the
disposable F-X346 prototype. The formatter returns the same
counts, reaches zero callbacks on the related refusals and
visits the expected Body locations on success. Outside ranges
keep the exact related bytes and one complete PAGE field. The
Native observation SHA-256 is
`0d2fc0ec6fe469ebfa1cae97f578778c04afd12e129c6e76bf757c376226fb92`.
The integrated F-X346 source at 69cff0f51 reproduced all 63 related
and 171 Main results from the earlier ordinary probe byte for byte.
All 30 nonempty related refusals preserve the complete package and
invoke no formatter callbacks. The other 33 related renders retain
their previously observed output. The exact observation receipt
SHA-256 is `b93135d8ec196afd20c74fce72192a15634471d999af572038707f23879e903b`.

F-X336 is now an explicit dependency for the related local ranges
in A4. Its checked related reader must land before F-X350 expands
those ranges. The Main fixture work can continue in this same
draft while the provider is pending. The complete story still
includes the original simple and complex related cases.

Independent inspection bounds this observation to a refusal before
formatter execution on the nonempty uncopied Header or Footer ranges.
The diagnostic only records zero legacy-form observations. Trace the
actual selected item, namespace close, aggregate, repeat and any later
pre-formatter boundary to identify the first refusing reservation before
attributing a fix. F-X336 supplies the checked related owner and its
existing materialization boundary. F-X346 supplies the selected Body
legacy-form proof. Qualify the simple and complex argument-free Field
readers on the actual related owner and compare the exact instruction,
wrapper and cached value after save and reopen. Preserve the original's
two separate Body scalars when the related range is removed, and keep
the outside-range related bytes exact while its independent Body loop changes.

A trace-only build of the clean sprint product identifies that first
refusal on all 30 nonempty failing cases. The full 63 public outcomes
match the untraced and earlier runs byte for byte. The simple form
spends 67 ordinary units at its first covered reservation and the
complex form spends 224. The next original checked composition in
`package_body_source_items` demands the same complete Field after
the authoritative import and before any formatter callback. No
original Field credit or installed row is present. The traced case
index SHA-256 is
`e1d6bf27696c1f9b673be220c932e2ef273a5e7fd07e51dfcf91f7ecf4967204`.
Reconfirm the actual sequence once the related-owner provider lands.

### Cumulative template preflight and scalar-free range

The current cumulative F346 prototype reproduces all 234 prior public
observations from the authentic related and historical Main banks.
The output files match the earlier observations byte for byte. Both
PAGE forms pass outside ranges and at zero items within a range.
With existing scalar tags, both PAGE forms still refuse at one and
three items. The 26-file receipt SHA-256 is
`4dd21d026caa739d8ba9eb546ff1fbde434bb0642a6ccfc89094d2735090dd05`.

The separate new scalar-free matrix reuses the existing PAGE XML
and actual loop markers, removes the title and item substitutions,
and runs each public render route at zero, one and three items. Both
forms render at zero and remove the field. Simple PAGE also renders
at one item as a typed Simple field, with cache 31 and exact lexical
instruction in the saved part. Complex at one and both forms at
three refuse and reopen the exact original ZIP. All 18 cases use
zero callbacks. Every successful route returns zero replacements.
The 74-file receipt SHA-256 is
`901dc93b22b588622ca5f65d3f328f962a43d9e1c477823027a32d6a555c9a1a`.

Unchanged sprint commit `260001ec6` reproduces all 234 public output
rows byte for byte and the complete 18-case scalar-free comparison,
including all before and saved DOCX hashes. The related rows contain
33 renders and 30 exact rollbacks. The Main rows contain 129 renders
and 42 exact rollbacks. The scalar-free rows contain nine of each.
This establishes the current baseline before the Form provider lands.
The 68-file receipt SHA-256 is
`2b796a9bd9320ee98200b4c25dd647bec47db3e32ec4adb834d63d45caf57910`.

The exact current trace identifies distinct first reservations.
Simple PAGE at three reaches the ordinary childless paragraph writer
and refuses 68 unclassified units. Complex PAGE at one and three
first refuses 225 unclassified units at the existing imported Body
wrapper. The diagnostic runs reproduce all 18 public results and all
38 archives byte for byte. The 95-file receipt SHA-256 is
`3894af8b92a6ed4ce630b290f3a1559c2faf73c00ab8b07ae647c199856ff8d8`.
The provider-complete claim and remaining range fixes are still due.


### Integrated Form checkpoint baseline for current review

The retained integrated Form public comparison is
`/private/tmp/s962-f350-integrated-scalar.xkiVg8XC/comparison.json`.
It records the 18 scalar-free Main PAGE calls. For each Native route,
simple at zero and one and complex at zero render with zero
substitutions and zero callbacks. Simple at three and complex at one
and three refuse with exact original packages. The one surviving
simple field reopens as Simple PAGE with cache 31 and saved
`w:instr=" PAGE "`. This is nine renders and nine atomic refusals.
The comparison SHA-256 is
`25f89f64c2d31e4f3b7eef52f86e6e74efe289014f44480b6d0ac898c35b2cad`.

The pair uses `archives/simple-input.docx` and
`archives/complex-input.docx` under the same receipt. Their SHA-256
values are `7b4a417cffc30bbe0483a730ce2250d5c5703b4dedaef31b89a7317d5bd053c0`
and `041896c051c16536041d4ba2f58edb4c671b34182ec7604ae585d5c424bb52fe`.
Use the empty paragraph carriers, explicit loop markers, field
paragraph and `sectPr` as recorded. The first asserting Main
discriminator is simple at zero, one and three. On a fixed source
it must reopen exactly that many typed fields with the lexical saved
instruction and cache, then the paired complex case must do the same.
The existing three-route receipts remain baseline controls.

The 68-unit simple and 225-unit complex first-writer traces above
predate the current sprint checkpoint. Their source call sites are
mapped here for a fresh exact-Base comparison. The integrated
comparison above confirms the public outcomes, while production
diffs since F-X346 touch the mapped writers. Keep the F-X336
related 67-unit predecessor trace and the separate original-owner
control in that story's approved plan. No combined qualification,
new test execution or passing fixed-source claim is made here.


## Current source evidence and selected proof for qualification

The controlled source is 08451b60c, after F-X336 integration.
The observations retain the same Main PAGE input, actual typed
Field representations and independent save/reopen controls.
All six zero-item calls and the three simple one-item calls
succeed. The three simple three-item calls refuse at the reached
imported childless materialization. That copy requests 68 ordinary
bytes after 1,360 of 1,376. All six nonempty complex calls refuse
at the generated Body envelope. That copy requests 225 ordinary
bytes after 1,575 of 1,690. None has installed evidence for the
actual copied Field. Each refused call leaves the saved package
unchanged.

The Header and Footer observations cover both Field forms and
unchanged, one-item and three-item related programs. Every PAGE
case and every outside control passes. Every nonempty local
NUMPAGES, DATE and SECTION case still refuses. The actual first
failure reaches per-item packaging. These observations preserve
the established four-name fresh-companion scope and establish
the separate local need. The CUSTOM control keeps its typed
simple Field and literal cache. The unbalanced complex control
keeps its raw begin and instruction while the independent
qualified PAGE and title scalar render in both controls.

A prototype shared the already materialized Main package bytes
for the drawing inventory. It left all nine Main refusals and
moved each to the next genuine materialization. This is evidence
about the copy frontier. Normalization budget and input admission
remain unchanged.

A second prototype observes the original bare Field at the
existing Main paragraph read and offers that exact image to
the first selected copy. With subsequent copies using their
installed images, all 18 Main PAGE and all 48 Header/Footer
observations render and reopen with the expected caches. This
includes every prior nonempty refusal. The related outside
observations here are no-op controls. An independent title
render alongside each outside Field remains in the test plan.
The prototype did not exercise styled, retained or mixed Form
owners. The executable and log receipt are in
`/private/tmp/s962-f350-current-trace.QiKyyHdS/bare-proof-prototype.sha256`.

Use the existing selected original item and immutable-copy
receipts established by F-X336. Observe the exact complete
unchanged argument-free PAGE, NUMPAGES, DATE and SECTION images
during the reached original Main paragraph read alongside its
existing Form observation. Keep the accepted Form receipts and
all earlier producer errors. Apply the retained Form reader's
existing current-identity and original interval projection to
the separate bare candidates on that same read. Bind the bare
roster to that installation and require the current identity
again when a retained original selection offers a candidate.
Use the existing exact cache property span admission on the
bare complex candidate while retaining the legacy Form reader's
own evidence. Only a successfully materialized original
selection installs proof. Source or byte equality alone yields
no new read or budget.

Keep the existing fresh Header/Footer observation and whole-part
selection separate from the local-only bare fields and their
metadata failures. Separate the rosters and their pending
dispositions during the same reached read. Use only the existing
fresh eligibility and fresh pending failures for the whole-part
gate and copy. A local-only row or failure cannot trigger a
whole-part materialization or suppress an eligible fresh row.
The first selected local copy still pays
ordinary work. Later copies activate only complete installed
rows that reach the real materialization. Proof remains tied to
the four bare instructions, with empty arguments and switches
for newly covered images. Existing related PAGE behavior keeps
its current eligibility.

The Native replay carries checked Main or related physical
ownership explicitly through actual compilation, import and
publication. Installed Main evidence uses the same producer
accounting and preserves the existing Main refusal message.
Only the checked related route names a physical part. Existing
legacy Form work keeps its selected roles, including when an
independently qualified bare Field shares the materialization.
The existing original Form selection offers proved bare images
through its single actual assembly and preserves the offered live
Form receipts on the materialized Source. A later mixed copy preserves the Form producer's
returned receipt type, role and completeness checks. Partition
only the exact complete, disjoint installed bare ranges within
the reached extent. Stage the Form roster separately and merge
only when its existing completeness checks hold for the remaining
bytes. Compare Form activation, initial ordinary demand, retained
prior balances and held roles only for those Form rows. An otherwise
matching clipped output occurrence stays ordinary even when a
complete occurrence of the same Field activates its root. If the
optional Form roster declines, retain valid bare rows and their
own debit and charge the Form bytes ordinarily. Preserve independent
bare allocation and size failures. Choose the fallback before the
sole budget check. Reserve both kinds of work through the same
producer and extend its active roots only for the same actual
Main owner. Preserve the existing childless admission, reservation,
lease restoration, materialization and fallible map rebind in that
order. Exercise one and two
Forms beside a bare Field, cached run properties, retained and
held copies, and an exact boundary. A refused first or later
reservation keeps every existing balance and installs no new
evidence or grant. Test the first ordinary refusal separately
from a refused later reservation.
Namespace insertion reserves against its unshifted input and
keeps the actual shifted Field image. Fieldless, foreign,
generated-equal and clipped inputs retain normal admission,
and callbacks and existing old failures keep their order.

This candidate uses existing Source and public template
signatures. Both prototype representatives pass on the exact
source. The independent contract review assesses the selected
mechanism. The worker qualifies the retained, held and mixed
routes and the full acceptance matrix during implementation.

## Scoped implementation qualification

The claimed Base is `993c0b2fffdf86356232e68c06fabaa9080e12d0`.
The exact assertions on that Base reached ordinary work refusals at
the mixed Main Form, scalar-free Main PAGE and local Header NUMPAGES
consumers. Their separate sealed RED receipt is
`claimed-semantic-red.sha256` in the private public assertions bundle.

The scoped gate covers the four field names and both physical forms
in Main ranges, outside paragraphs, checked cells and related part
ranges. It verifies zero, one and multiple items, unchanged no-op
package bytes, saved instructions and caches, reopened relationship
owners, original formatter locations, mixed Form identities and the
reported invalid-version, generated, foreign and sticky routes.
The aliased complex Header case retires the actual dependency writer
refusal while preserving the saved dirty and locked values. The
independent Header and Footer controls also qualify the selected
alias, BOM, flag and callback combinations. Three malformed neighbor
fixtures keep their established outcomes on all public routes.

The sealed ordinary debug artifacts, exact commands and log digests
are recorded in the scoped receipt `9466125f8f40069cb223057d562a88adfa14a90d861089184be41189450472e6`.
The standalone saved-package and callback receipts are pinned by
`8fa4cb5f1e66f511598623b8a8e50d3c70a64f754074bb5cb3924f40b6b4f4bb`. The primary workspace regression target,
the Lower receipt cases and the Native ownership tests all passed.
Formatting, strict affected Clippy, prose and skill sync passed.

Private M1 through M9 and the D1 opaque case passed their default-off
controls and reached the expected failures with each reversal.
The exact library and regression receipts are
`c8895fb44b5ac96f6410372cec8c620e1ec2f82efdf7735c0b5a74ac95bed4a4`
and `c25cc538c0ae17d06b037475b84ad3e21a5ecb7bdf48a6199130611ee554f978`.
They apply to the unchanged copy proof, allowance and output rules.
The later alias dependency path has separate source-bound RED and
GREEN receipts and no private switch in the worktree.

Independent code review in `.claude/reviews/F-X350-implementation-microscope-pass-2.md` reports zero
defects, smells and nitpicks. The selected HLD04 and HLD10 clauses
are implemented. Installed Python and Word checks, workspace,
compatibility, sprint review and the 49-entry hash gate remain due
on the integrated sprint result. Expected hash result is unchanged.
