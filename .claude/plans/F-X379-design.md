# F-X379, Preserve inherited numbering when consuming grid-edit cells

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X376
**Test gate**: regression

Draft under `/run-sprint` at `00d921ef796fbcf3e3bc635df75aca22264456d5`.
Only this sole new plan is authored. No Source, test, runtime, probe, formatter,
Cargo, target, policy, status, HLD, review, commit or cleanup action follows.
At initial drafting F376 awaited contract2. INT has since approved the unchanged
provider mechanism after independent contract2 reported0defects/0smells/0nitpicks.
The required postapproval policy suite passed256tests with2skips. F376 remains
unimplemented, and this draft supplies no Source or execution grant.

## Problem

The current `cell_is_discardable_for_grid_edit` at
`crates/rdocx/src/table.rs:1012-1036` accepts a width-only cell containing
`CT_P::new()` in both modes. Span growth passes true at2306 and removes the
cell at2324. Leading and trailing omission increases pass false at2208/2226
and remove/pop at2213/2231. Exact default paragraph equality does not prove
absence of semantic content when document or table styles supply numbering.

The current renderer resolves docDefaults, table pPr and default paragraph
style chains even with no direct paragraph properties. It generates numbering
at `rdocx-layout/src/engine.rs:12665-12667` and emits an actual marker at12764,
before ordinary run conversion. There is no nonempty-run/text prerequisite.
A cell whose text is empty can therefore display a number that these setters
currently delete. This is a current source-supported defect, not a hypothetical
future style feature and not an executed F379 RED.

Q-S961-INT-117 gives this pre-existing shared fault a separate owner. F293's
finite direct-property widening did not introduce it, and F293 deliberately
froze strict omission behavior. F375 owns boundary rebasing, and F376 owns
merge retention plus the real current style-context provider. This story adds
operation-specific refusal at the three destructive grid boundaries.

## Spec reference

- `docs/hld/14-development-backlog.md:10192`, F-X379, exact dependency, regression gate and inherited-numbering acceptance.
- `docs/hld/03-architecture.md:995-1019`, table mutation/content ownership and operation-specific consumption.
- `docs/hld/04-opc-and-packaging.md:1725-1778`, grid/omission validation, cloned candidates, semantic and raw preservation.
- `docs/hld/08-rendering-spec.md`, Word numbering/property cascade and table styles around1343-1381, including table paragraph layers between docDefaults and paragraph styles.
- `docs/hld/10-bindings-spec.md:691-710`, Native checked span/omission behavior, actual Python span surface, tri-state representation and count-dependent publication.
- `docs/hld/12-testing-strategy.md:5071`, Word document-operation parity controls, physical owner, current context, atomicity and actual positioned evidence.
- `.claude/plans/F-X293-design.md:61-69,148,151,318-325`, finite direct domain, semantic-negative debt, frozen omission policy and lack of a complete style provider in the old classifier.
- `.claude/plans/F-X376-design.md`, proposed current readonly handle context, Q121 retained-source/current-projection proof and genuine LOCAL provider contract for F379.

Read Root's retained intake
`.claude/scratch/S96.1-restart-20261116-1/F379-INTAKE-SOURCE-FACTS.json`,
SHA-256 `a7899085656a05dd5161289b40dd43e0616210d3bc116110d43ee4a32e708467`.
It records the actual read-only applicability analysis, not a runtime result.
There is no F379 worker or custody Source HANDOVER to resume. F376's plan and
the existing PR448 mapping HANDOVER remain constraints, not new evidence.

Preparation input pins, SHA-256:

| Input | Identity |
|---|---|
| Native `table.rs` | `b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b` |
| Native `document.rs` | `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87` |
| Layout `engine.rs` | `d8bdf35196a489855f7e7458f055ec2b865f3497aca9c6b228e2c688fd5bbd7f` |
| Layout `style_resolver.rs` | `db27eadf7f0f037250c35970a7016e693fecd1b5c378a267e916eebff837a7f5` |
| Layout `table.rs` | `1443a0d1a9e13481d10d6a0fbec83b375379ee8addf5a51148885d982129f94e` |
| `crates/oxml-layout/src/output.rs` | `6821c032917c04743ad685b30df0a7c6b5a0d50ae8ae47d5e1a98c885ca6af1c` |
| Python binding `src/table.rs` | `6658cf5f18e1cf661c5ba0e795a69386c7bcd363ec7d1f56047a753a24dc65aa` |
| F376 sole proposed provider plan | `b0b00a49e48fb71de0049bf77b9270efb31ce213e95073880c279911b6652539` |

Re-read actual integrated provider/current Source and applicable reviews before
approval and again before implementation. These are intake/preparation pins,
not an assertion that the missing provider has already changed Native Source.

## Approach

Keep the exact current cell classifier and operation-specific direct modes.
Add a second necessary condition only when an operation is about to consume
an otherwise admitted cell: the actual current document/table paragraph context
must be proved ordinary and free of possible numbering/semantic/opaque state.
Failure refuses with the existing operation's nonempty-cell error. No new cell
content becomes consumable. Do not call merge's complete discard predicate.

F376 must first supply actual concrete borrowed `CT_Styles` and optional current
settings defaultTableStyle facts on the existing mutable Table/Row/Cell paths.
Use those actual owner facts, never a fresh default Document or an unknown
context treated as safe. Current table properties come from this operation's
candidate. Current direct paragraph facts come from the actual physical target
cell at each iteration. No creation-time Boolean or cross-call context cache.

### Reuse only the context proof

Within existing Native `table.rs`, reuse the provider's implemented current
context and Q121 retained-source proof. If its implementation nests the
context-only decision inside merge, factor that substantive decision into one
private concrete helper used by merge and the grid consumers. A concrete local
signature is
`fn ordinary_table_paragraph_context(properties: Option<&CT_TblPr>, styles: &CT_Styles, default_table_style: Option<&str>) -> bool`.
Its two actual consumer policies are merge's retention and grid consumption's
refusal. It owns real default/style/source selection rather than forwarding.
There is no new public API, trait, generic, module, shipping file, renderer
dependency, context factory or universal emptiness abstraction.

The helper implements the approved F376 context policy exactly: docDefaults,
complete default paragraph basedOn chain, current selected/default Table chain,
conservative settings defaultTableStyle candidate when applicable, and every
conditional pPr in selected chains. Missing/cyclic/ambiguous context does not
become proof through collect_style_chain truncation. An unrelated numbered
style outside those selected chains does not globally reject every table.

For each selected source layer, BOTH its current typed finite property proof
and the provider's actual retained-source proof must pass. Reuse Q121's exact
style rank20, defaults wrapper and conditional raw ownership, qualified root,
namespace-only wrapper, finite modeled-child attributes, occurrence/duplicate
and current-edit dispositions. Do not reconstruct source from typed properties,
select a convenient physical occurrence or replace opaque bytes with generated
XML. If the provider contract changes before approval, revise this sole plan
against the approved contract, not a stale proposed API. Shared-context
refactoring must preserve merge's actual approved behavior and its tests.

### Explicit classification

| State | Grid consumption disposition |
|---|---|
| Ordinary unnumbered current direct properties and clean selected context | Old cell predicate still decides. Span true mode retains F293's complete finite direct formatting domain. Strict omission false mode still requires its exact old default paragraph |
| Direct style, numPr, numbering/revision/section/opaque/cell metadata | Existing direct predicate refuses first, unchanged. No contextual cancellation bypass |
| Positive inherited numId from defaults/default paragraph/table/base/conditional layer | Refuse consumption. Do not require a currently rendered glyph or successfully resolved numbering definition to protect the state |
| Inherited numId0, later cancellation, unresolved id, hidden or unsupported marker format | Refuse conservatively. These controls are not falsely described as visible-number witnesses. They preserve potential semantic/counter state and the provider's policy |
| Missing style, incomplete/cyclic chain, duplicate defaults, unknown source, opaque root/modeled-child attributes | Refuse using the existing operation error, without a new style/numbering validation API or new first error |
| Clean old source plus current ordinary typed edit | Eligible only if all provider source/current conditions and old cell predicate pass. Current numbering/revision edit refuses despite clean old bytes |
| Opaque/semantic old source plus current cleared/ordinary projection | Refuse conservatively as specified by Q121. Typed clearing alone does not prove the retained capsule disappeared |

This is conservative refusal, not exact visible-number resolution. Known
ordinary unnumbered positives remain necessary controls. No implicit context
state is erased, materialized into every paragraph or normalized to obtain
permission to consume.

### Destructive boundaries and borrowing

At span growth, keep the existing `cell_is_discardable_for_grid_edit(next,true)`
as the first direct admission condition at2306. Evaluate the context condition
only after it succeeds, then return the same horizontal nonempty error if
context is unproved. Keep the current next-span arithmetic and removal order.
Leading omission at2208 and trailing at2226 keep their false-mode predicate
first, then apply the same context proof with their respective existing errors.
Context failure is a refusal, never a second merge or content-transfer attempt.

Use disjoint immutable candidate table-property and mutable row fields, not an
immutable borrow of the whole candidate while its row is mutably borrowed.
No additional table/style/Source clone is needed. A context result may be
computed once, lazily after the first old-admitted target within this operation,
because document styles/settings/table style do not change during that call
and the policy conservatively checks all selected regions. It expires at return.
Every target's direct classifier still runs on its current paragraph. This is
operation-local reuse, not a stored handle flag or permission reused after a
later edit. Rust borrowing and current-context facts need actual compilation.

No new context refusal on span same-count/property edits, narrowing, omission
no-ops or omission restoration, because those paths do not consume a cell.
Restoring a cell can inherit numbering as before. A subsequent consuming edit
may therefore refuse. Do not silently change creation semantics to force an
inverse roundtrip. Plain unnumbered restoration/consumption controls and F375's
marker-boundary rules must remain intact.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Span consumption | Native `Table::set_cell_grid_span_checked:2250-2344` | Old true-mode finite direct predicate AND actual current context proof | Positioned pre-edit marker, actual Base loss, fixed refusal/model/package and saved/reopened marker |
| Leading omission increase | Native `Table::set_row_grid_omissions:2155-2246`, leading branch | Exact old false-mode predicate then context proof, old leading error | Same physical edge cell before/after, full omission options/model, marker and failure bytes |
| Trailing omission increase | Same method, trailing branch | False mode and context proof, old trailing error | Same physical trailing cell and terminal boundary, marker and failure bytes |
| Nonconsuming paths | Span unchanged/narrowing and omission no-op/restoration | Existing behavior, no new permission gate or content synthesis | Widths/counts/options and ordinary restore/consume sequence |
| Context provider | F376 real Document table_mut/add/insert/edit_story_table and Table->Row/Cell->nested handles, local-cell/HTML seams | Actual immutable current document styles/settings, current inner table style, exact retained-source/current conjunction | Real selected physical owner, same-handle current edits, fresh operation after default/style changes |
| Python span | `PyTable::set_cell_grid_span:1137-1171`, stub `_rdocx.pyi:1979` | Existing coordinate normalization, staging, Conservative count-change or property adoption | Actual public call, old result versus new RdocxError, held/fresh owners and saved bytes |
| Python omissions | No setter exists | Open/read/save/reopen Native omission witness/refusal packages through existing APIs only | Actual installed read/resave preserves the same Native graph/paragraphs, no invented setter |
| Merge | F376's already implemented merge predicate | Context-only helper sharing must preserve merge retention, not substitute merge consumption for grid false/true modes | Bounded F376 semantic/context/ordinary regressions after any factoring |
| Lower/layout | Existing style resolver, table layer, marker generation and positioned output | Unchanged renderer and source model | Actual bundled-font positioned marker witness, not cached paragraph.text or only effective properties |

Before implementation, audit every production caller and equivalent destructive
publisher of the existing grid classifier. Currently there are exactly the
span and two omission consumers above. Exclude merge/split/column operations
only with their actual existing ownership/topology policies recorded. No new
unchecked span/cell API is repaired by pretending it calls this checked setter.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Native span | `pub fn set_cell_grid_span_checked(&mut self,row_index:usize,cell_index:usize,span:Option<u32>)->Result<()>`. None/Some1 request one, Some0 refuses first. Width is the same checked i32 twip sum, span remains checked u32. Growth now refuses contextually nonempty targets | Pinned Native `table.rs:2250-2344` | A1/A4/A6, actual Base/fixed due |
| Native omissions | `pub fn set_row_grid_omissions(&mut self,row_index:usize,before:Option<u32>,after:Option<u32>)->Result<()>`. None means zero target, Some0 representation remains distinct in stored properties. Sum leaves an active grid column, restoring exact width-derived empties as before | Native `table.rs:2155-2246` | A2/A4/A6 |
| Public Python span | `Table.set_cell_grid_span(self,row:int,col:int,span:int \| None)->None`, all arguments required. Negative row/col normalize like cell(). Existing unsigned extraction/bool/overflow behavior unchanged. Native Other maps to public RdocxError | Binding `table.rs:637-647,1137-1171`, `src/lib.rs:117-133` | A3 actual installed public route |
| Publication | Native clones CT_Tbl, mutates candidate and assigns only after final topology. Python stages whole Document and commits no revision on refusal. Successful count change retains Conservative once, same-count edit retains property adoption. Native table_mut's earlier layout invalidation is not a new rollback promise | Existing setters and binding paths | A3/A6 held/fresh and bytes |
| Marker production | Layout includes docDefaults/table/default paragraph pPr at `style_resolver.rs:486-523`, chooses effective numbering at `engine.rs:12533-12561`, creates marker at12665 and pushes it at12764 before run loop12898 | Exact renderer inputs pinned above, actual positive decimal list | A1/A2 actual positioned pre-edit evidence |
| XML/ownership | Existing row/cell/paragraph child order, original source capsules, notes, identifiers, raw boundary markers and containing OPC owner remain on refusal. No new row/cell content, list id, namespace normalization or wrapper placement is introduced | Current topology/publishers, F375/F376 constraints | A4-A6 and final schema/application union |

Span first errors remain zero, grid, row/current ranges, cell existence,
requested end, checked width, next cell existence, direct discardability,
context refusal at that same consumption boundary, existing span arithmetic,
final topology and assignment. The new refusal message is the existing
`horizontal merge cannot consume a nonempty cell`. Do not move context ahead
of these established checks or swallow earlier Source/ownership errors.

Omission first errors remain grid, row/current range, target sum, leading
consumption/restoration, trailing consumption/restoration, property assignment,
final topology and assignment. Contextual refusals use exactly
`table row cannot omit a nonempty leading cell` or
`table row cannot omit a nonempty trailing cell`. A late trailing failure must
not publish earlier candidate leading changes. Python coordinate/stale-owner
checks retain their order before the Native staged call. There is no new public
error class or style-validation error.

For newly contextually nonempty inputs, that classification occupies the
existing cell-admission position in the stated order. Its specified nonempty
refusal can precede a later final-topology check that the old permissive
classifier would have reached. Existing checks preceding that position keep
their original first errors. Do not move final topology earlier or promise
the old later failure as the first result after the new consumption refusal.

## Dependency readiness

F376 is **approved** in its sole plan and run state after actual independent
contract2 and the required policy suite passed. Its reviewed mechanism is the
b0b00a49 plan pinned above, with only approval metadata added by INT. It remains
unimplemented and its delivery row remains pending until normal claim. F379
still requires its own independent contract closure before approval.
Before claim/start, F376's genuine LOCAL conjunction must actually pass and
its normal provider-prefix completion must be integrated as an ancestor of
the consumer Base. A reviewed-only provider, an unavailable final oracle or
this draft's assumed fields cannot substitute for that gate.

The provider's named Native semantic/context aggregates, existing integration
entrypoint's actual constructor/physical-owner cases, installed public Python,
bounded unchanged controls, meaningful restored mutants, scoped HLD and clean
independent implementation review remain required. F379 adds its own actual
grid evidence. No reverse dependency on F379, F293 or F375 is introduced.
F293's historical local results and F375's boundary repair remain independently
applicable only to their unchanged contracts. Reconcile any source overlap
under the normal single-writer workflow before implementation.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Valid two-column row, Total origin with direct numId0, width-only adjacent CT_P::new, valid positive decimal numbering inherited through docDefaults/default paragraph/base/table/default/conditional pPr | Actual pre-edit positioned1. marker despite zero runs/text in target. Actual Base growth deletes target and marker. Fixed growth refuses with exact old nonempty error and retains complete model/package, marker, widths and local owners | Native span and public Python span | `checked_grid_consumption_preserves_inherited_numbering` | Final Word/schema/installed/resource union |
| A2 | Same marker-bearing CT_P::new at leading or trailing edge, unnumbered Total neighbor, valid grid and corresponding omission increase | Actual Base removes positioned marker, fixed each edge refuses its own old error and preserves omission options, cell/paragraph and boundary state. Both directions independently proven | Native omissions, Python read/resave only | Same aggregate, two edge schedules | Same union |
| A3 | Actual public span call with same frozen bytes, direct/nested/related table, held selected/unrelated owners, negative equivalent indexes and a later successful ordinary edit | Contextual refusal installs nothing and preserves bytes/held/fresh values. Existing success publication and stale-owner rules remain. Actual installed artifact and interpreter identified | Python `Table.set_cell_grid_span` | `test_checked_grid_context_refusal_preserves_owners` | Installed Python3.9/3.12/typing and final union |
| A4 | Ordinary unnumbered same-source context, F293 direct ordinary formatting, strict formatted-omission negatives, selected numbering/cancellation/missing/opaque/duplicate source controls | Old direct finite/strict domain unchanged. Context adds conservative refusal only. Clean sourced positives and unselected-style controls pass. numId0/hidden/unresolved cases are not mislabeled visible marker witnesses | Native and existing Python surfaces | `checked_grid_context_policy_keeps_operation_specific_admission`, provider context controls | Full safety/schema debt |
| A5 | Actual provider constructors, current paragraph/table edits through same handle and default/style changes before a fresh operation, nested inner style versus outer, same ordinals in unrelated tables | Actual current physical owner and current Source/projection decide refusal. No default substitute, stale flag or merge-policy substitution. Retained unrelated cells/parts exact | Native Document/related/nested, installed span | Existing integration entrypoint `checked_grid_context_uses_current_physical_owner` | Resource/Source and SemVer union |
| A6 | Invalid span/grid/rectangle/source/topology, old nonempty/opaque/section/revision direct target, mixed leading/trailing candidate edits, primitive restoration/no-op | Earlier original errors and the specified consumption-boundary priority, width arithmetic and complete failure atomicity remain. F375 boundary rebasing survives. Nonconsuming operations keep old publication. After any shared-context factoring, merge keeps F376 behavior | All affected checked consumers | Existing checked topology/F293/F375 filters plus aggregate assertions | Full verify/hash49 |

Every inherited-number witness first proves a valid resolved decimal list,
no hidden marker property, positive marker ink and target identity. Missing,
cancelled or invisible formats have their separate conservative-policy outcomes
and cannot stand in for the required visible-content loss. Source proof alone
does not discharge A1/A2's promised actual positioned observations.

Freeze the literal witness with two3000-twip columns and width-only3000-twip
cell properties, level0 decimal formatting, start1, level text `%1.`, no
numbering override and no hidden marker. Assert the target is exactly one
paragraph with properties None, zero runs and empty text, and the only other
cell is Total with direct numId0. Assert there are no additional numbered
paragraphs that could supply the observed1. The two omission schedules place
that same target at the first and last edge respectively. No malformed graph,
empty active grid, vertical continuation or unsupported placement is used to
obtain the loss. Actual admitted setup remains to be compiled and observed.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Three independent span/leading/trailing schedules with fresh same-input Document, empty inherited-number target and numId0 Total neighbor | Marker1. is positioned in the target before the operation, removed by actual Base and preserved by fixed atomic refusal | text/runs-only emptiness, guarding only span or one omission edge |
| T2 | DocDefaults, default paragraph basedOn, explicit/default table and real selected conditional region numbering | Each layer reaches the existing marker renderer. Fixed refuses without needing direct style_id/numPr | Direct-property-only check, ignoring default/table context |
| T3 | Clean context with one/many empty cells, F293 right alignment/combined formatting for span, untouched strict formatted omission | Ordinary span remains successful, formatted omissions still fail, plain omission succeeds. Width/order and origin formatting match | Treating every empty as unsafe, wholesale merge predicate reuse, widening strict mode |
| T4 | Direct and inherited cancellation0, unresolved id, hidden/unsupported marker, incomplete/cyclic/ambiguous chain | Exact conservative refusals without claiming a visible marker. Unrelated numbered style outside selected chains remains positive | Graph-resolution permission, cancellation bypass, global style scan |
| T5 | Clean namespace-only retained context versus equal typed projection with opaque root/modeled-child attr, duplicates and current edits after import | Actual selected source/current conjunction, same provider finite grammar and conservative outcomes | Regenerating raw source from typed values, stale original projection, convenient occurrence selection |
| T6 | Same-handle target formatting/table style changes, fresh operation after default edits, two nested levels and related table | Current facts from correct owner, unrelated same-shaped table unchanged | Creation-time cached Boolean, outer table style reused inside, bare ordinal owner selection |
| T7 | Invalid zero/grid/row/end/width before context, nonempty direct target, partial candidate changes then later refusal | Exact original first error and entire pre-call table/package state, not only count/text | Early context validation error, premature assignment, lost raw/identifier state |
| T8 | Same-count span/narrowing/no-op omission/restoration in numbered and clean contexts | No new consumption gate on nonconsuming path. Restored inherited-number cells can later refuse consumption. Plain inverse remains valid | Blocking every operation on a numbered table, changing restoration to force inverse success |

Use bounded risk-based combinations, not every Cartesian product. Reuse frozen
inputs across Native/Python and before/after/reopen observations. Do not mutate
the consumed target's empty setup merely to expose a marker. Rendering must
precede the Base destructive call on an independent qualification clone, so a
layout cache prime is not silently inserted into the operation schedule.

### Actual marker evidence

Use existing `Document::layout_deterministic()` returning
`Result<Arc<rdocx_layout::WordLayoutResult>>` at `document.rs:55089`, with bundled
fonts. Walk `layout.pages[*].elements` using existing `oxml_layout::walk` and
`PositionedElement::Text(GlyphRun)` / `MultilingualText` as appropriate. The
existing integration carrier around22196-22217 already traverses these actual
positioned outputs. Inspect marker text1., nonempty glyph/advance data and a
finite positive ink/advance extent at the target cell's known separate column
or row position. Distinct Total text and explicit numId0 keep it from supplying
the marker. Assert target zero runs/text separately from positioned marker.
Apply the accumulated Transform supplied by `walk` to each GlyphRun origin
before associating page coordinates with the target cell. The walker composes
nested groups at `output.rs:508-524`, and `Transform::apply` is the existing
point operation. Raw local origins are insufficient for nested table evidence.

For the literal decimal witness, no other text contains1. The public positioned
marker has `source=None` at the marker producer, so do not invent a direct-run
source span as its authority. Establish physical target association through
the distinct cell position, complete input structure and controlled neighbor.
Base saved/reopened output must lose that identified marker alongside the
physical paragraph. Fixed refusal's unchanged output must retain it. Do not
call an effective-property getter, numbering cache or a source-level marker
description a completed positioned observation. Reopen layout uses the same
frozen input and bundled policy. Record actual scalar positions/extent. For
fixed refusal versus its unchanged input, compare marker text and glyph IDs
exactly and origin x/y, font size and summed advance within1e-6 points.
Require finite coordinates, a nonempty glyph vector and positive summed
advance. No new hash/pixel baseline is recorded.

## Rejected alternatives

- Checking only direct style_id/numPr. CT_P::new can inherit a real number today.
- Reuse all of merge's discard policy or relax strict omissions. Grid consumption must still satisfy its old false/true mode first.
- Resolve a currently visible label to authorize destruction. Cancellation, unresolved metadata and unknown source remain conservative semantic state.
- Copy the renderer's table-region evaluator or make a new generic style framework. The F376 context provider already supplies a conservative selected-layer proof.
- Cache context when constructing a handle or substitute a default Document. Later edits and nested/related owner identity would be lost.
- Add Python omission setters, diagnostic APIs or new shipping/test modules. Existing Native setters, public Python span and current carriers suffice.
- Re-record rendering/hash baselines or repin Base to refusal. Actual loss versus fixed refusal must remain visible as the intended behavioral delta.

## Test plan

The single test gate is **regression**. Use existing Native `table.rs` tests,
existing `crates/rdocx/tests/integration_test.rs` and existing
`crates/rdocx-py/tests/test_core.py`. No new test file/binary. Build against the
actual integrated completed F376 provider Base, not today's missing context.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Actual consumer Base | regression | Tests-only aggregate and positioned integration witness, three independent destructive schedules, plus actual installed Python span predecessor on the same frozen bytes | Successful resolved-marker setup, actual old success/loss, exact expected fixed refusal assertions fail semantically. Qualify Python's old saved output through the same Native positioned reader. Setup/compile failure is not RED |
| Local fixed | regression | `cargo test -p rdocx --lib checked_grid_` plus exact new aggregate memberships | A1/A2/A4/A6, false/true modes, full candidate atomicity and context/source controls |
| Local fixed | regression/positioned evidence | Existing integration entrypoint `checked_grid_context_uses_current_physical_owner` and its literal marker schedules | Actual bundled positioned marker before Base, loss after old success, preservation after fixed refusal, correct selected table and reopened packages |
| Local installed | regression | `pytest crates/rdocx-py/tests/test_core.py -k checked_grid_context_refusal_preserves_owners` | Actual public span calls, same bytes and negative indexes, held/fresh/refusal, Native omission read/resave without a setter claim |
| Local unchanged controls | regression | Bounded original F293 finite/direct/strict omission, F375 boundary and F376 semantic/context/ordinary aggregates by actual positive selector membership | Provider behavior and three operation policies preserved after shared factoring, no whole-suite rerun |
| Local mutation qualification | regression | Compiled restored guard/context/admission variants | Actual semantic failures with positive setup and first-cause checks, exact fixed Source restored |
| Scoped completion | workflow | `/verify --scoped F-X379`, applicable prose/adapters/HLD and policy after actual metadata transitions, independent microscope until0D0S0N | Real named local evidence and normal lifecycle, then prepare/integrate |
| Final integrated sprint | risk/qualification | `/verify --full`, SDK3.0.1 Office2019/2021 MaxErrors0, existing Word16.115 session union, installed Python3.9/3.12/typing | Exact final source/build/artifact, application/schema/runtime, no local internal agreement called native parity |
| Final integrated sprint | qualification | Immutable49hash/seven samples, Source/Field/resource/ordinary-source performance, F286 NativeAll/PythonAll and quiet final RSS/timing, hosted CI final gate, WASM and three-host SemVer/F321 | Full retained sprint union, no new allowances or baseline recording |

Meaningful mutants include bypassing the context condition in each of the
three consumers independently, ignoring default paragraph/docDefaults,
ignoring selected/default/conditional table context, treating absent context
as safe, resolving/cancelling away retained numbering, stale handle-context
reuse, typed-only opacity proof and replacing strict omission admission with
the span/merge path. Require actual compiled mutation, positive fixture setup,
named failed assertion and Source restoration. Unsupported/equivalent variants
are disclosed rather than counted killed. No new hooks or resource credits
are justified merely to manufacture a mutant.

All later Cargo uses prescribed Rust1.97.1, `--locked --offline --jobs 2`,
`RUST_MIN_STACK=8388608`, exclusive per-tree targets and bounded background logs.
Recheck actual compiler/Source leases before execution. No policy or Cargo runs
under this draft grant. Actual consumer Base/fixed outcomes, fixture grammar,
positioned values, helper borrowing/privacy/types, installed behavior, mutations
and scoped checks are entirely pending. No Word or external oracle has run.

## HLD impact

- `docs/hld/03-architecture.md`: checked grid consumers combine unchanged direct admission with current context proof and operation-specific refusal.
- `docs/hld/04-opc-and-packaging.md`: inherited semantic content prevents destructive span/edge consumption, exact candidate/error/source preservation and unchanged restoration behavior.
- `docs/hld/08-rendering-spec.md`: empty paragraph markers remain actual content under the current cascade, clarify this consuming-edit invariant without changing renderer or list counter policy.
- `docs/hld/10-bindings-spec.md`: precise Native span/omission contextual refusals, existing Python span exposure and publication, no fabricated omission binding.
- `docs/hld/12-testing-strategy.md`: actual literal positioned marker/Base-loss/fixed-refusal, operation-specific positives, physical owner and independent current-source evidence.
- `docs/hld/14-development-backlog.md`: align F379 current intent and F376 provider requirement with approved bounded contract, no history or premature completion claim.

Implement exactly these HLD intent changes before verification/completion. This
draft modifies none of them or another story's sole plan.

## Risk routing

| Matched trigger | Reading applied | Added checks |
|---|---|---|
| Shared semantic behavior/multiple consumers | Design and differential-testing composition rules, current three callers | Separate span/leading/trailing discriminators, provider merge regression after factoring, same-input Native/public binding and save/reopen |
| Grammar/defaults/empty collection/compatibility | Current style/default/table source rules and F293 finite contract | Empty paragraph with actual marker, cancelled/unknown states, strict ordinary positives, exact first errors and no broad consumption |
| Cached context/current publishers | Design closure, F376 constructor/source conjunction | Current same-handle/fresh default/table edits, actual nested/related physical owners, no stored derived flag |
| Parser/serializer effects | HLD04, HLD06 raw-slot/schema-order rule and Q121 finite source proof | Actual retained property/root/child/source identity, unknown/duplicate/current edits, final schema/application union |
| Layout observation without renderer change | HLD08 current numbering cascade | Bundled deterministic positioned glyph witness. No new baseline or incidental renderer/font change |
| PyO3/public behavioral change | HLD10 actual span/error/revision semantics | Installed public route and held/fresh state, final runtime/typing/WASM/SemVer union with binding test exclusions retained |

No new public signature, unit conversion, dependency graph, font, feature flag,
Source allowance or performance budget. The finite context read is real work
and remains in final resource/ordinary-source measurement. No renderer work
is moved into a permission predicate to claim it is free.

## Hash harness

Expected unchanged for all **49 baseline entries** and seven existing sample
outputs. New marker witness fixtures qualify the intended refusal delta without
recording baselines. Unexpected deltas block acceptance until explained and
independently reviewed. Never re-record hashes or deterministic pixel baselines.

## Implementation checklist

- [x] Obtain F376 contract approval and actual genuine LOCAL completed/integrated context provider, then independent F379 contract approval before claim.
- [x] Reconfirm actual consumer Base, provider source/fields/seams, latest reviews and no competing Source/target writer. Freeze selectors/fixtures and literal marker observations.
- [x] Prove actual Base positioned empty-paragraph marker and loss for all three consumers, with exact unchanged ordinary controls.
- [x] Share only the implemented context proof, retain direct modes/first errors, add contextual refusal at all destructive boundaries, no new restoration gate or Source copy.
- [x] Actual fixed Native/installed public span/read-resave, physical-owner/current-edit/atomicity and positioned preservation, plus bounded provider/F293/F375 controls.
- [x] Meaningful compiled mutants and restoration, all listed HLD intent, earned scoped checks and independent microscope until0D0S0N.
- [ ] Normal prepare/integration, keep full schema/Word/installed/resource/hash/CI/SemVer/F286/final union pending.

## Contract closure

All three destructive consumers have existing callable signatures, direct-mode
policy, current context, exact refusal and A-IDs. Nonconsuming paths are
explicitly separate. The required renderer observation is actual positioned
ink on a qualified independent input, not paragraph text or a hypothetical
future layout branch. Python span is actual public API and Native omissions
are exposed only through existing read/save here. Provider approval and actual
completion remain separate, with no reverse edge or invented readiness.

F379 may factor one private context-only decision after reading implemented
F376 Source, but may not silently redefine provider semantics or use all of
merge's classifier. The exact approved provider/source/callable facts must be
reconciled before approval/start. This is author closure only, with actual
independent contract review, types, fixture validity and all execution due.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-117 | F379 A1-A6, F376 provider, F293 A4 safety debt and F375 scope | Adopt context-aware refusal for span and both omissions using completed F376 current-context provider. Keep old direct policies, conservative numbering/opaque/cancellation disposition, exact errors/publication and ordinary positives | Registered INT-adopted scope under standing user ruling. Provider contract is now approved with implementation/LOCAL pending. This plan remains draft and independent review is required |
| Q-S961-INT-121 | F379 A4/A5 and provider source proof | Consume the exact approved finite selected-source/current-projection rule and its actual LOCAL discrimination, never typed-only opacity proof | F376 contract2 is independently clean and its contract is approved. The reviewed b0b00a49 mechanism is retained with approval metadata. F379 still requires its own clean contract review, and claim/start requires actual completed LOCAL/integrated F376 provider |

No new product choice is deferred to the absent user. Resolve factual/provider
review findings under INT before implementation, without dropping visible
numbering or local/final evidence. Sole-plan ownership returns frozen after
delivery.


## Contract1 readiness correction, Q-S961-INT-123

INT adopts independent pass1 S1 within this sole F379 contract. Q121 now records the actual clean independent F376 contract2 and approved design, while retaining the unimplemented LOCAL and integrated-ancestor barrier before claim. No product mechanism, acceptance row, Source or provider completion changes. A fresh independent pass2 must close the metadata smell before approval.

## INT topological contract approval

INT adopts Q-S961-INT-117 and Q-S961-INT-121 under the standing user ruling
and approves this contract after full closure and actual independent pass2
`2d46d049f69967a2ae238edb8a0f8ae8b9c023c7000eb7cc015c654bff9fdbf6`,
0defects/0smells/0nitpicks. Reviewed preapproval plan is
`c049a5573a0de8200f03c4a7b44bed1649e13ac92958831c07b343666d31be60`.
F376 is contract-approved at
`9e54ec48b1f716652643a57d416727fb0f7b91224c326c0ee0f48b9dc3431029`,
retaining the reviewed b0b00a49 mechanism. Earlier draft/readiness statements
record their preparation time. Actual completed genuine LOCAL, scoped/HLD,
clean independent microscope and integrated provider ancestry remain required
before claim. The three destructive boundaries, unchanged direct modes and
first errors, actual positioned marker loss/refusal discriminator, installed
Python route and all final riders remain binding. No Source fix, actual
marker observation, RED/GREEN, dependency completion or integration is claimed.

## Current completed-provider claim reconciliation

F376 actual implementation is integrated at dc4a2766b7a7bec3d5b63bc2c5c285629cc8334a and its full approved genuine LOCAL conjunction is completed at provider checkpoint042b02caf3fe7b21be83a28763a699a977397cac. Both are ancestors of this claim prefix. Source08ee3e9d and consumed handoff8c732502 have independent clean source and LOCAL evidence reviews. The clean provider worktree is retired after all477 custody streams were authenticated. F376's plan remains approved with full final rider debt, so earlier unimplemented/readiness statements above are historical.

Actual current Native table.rs is e34d535432f9845d717a41aab954ebb46488b4e520d2233a8545d672c03c5011 and Document is79e54fec1d1f90bc40c5e7b97b3fa068761ebfaed24fb436abb5d9cc20658221. The other five original layout/output/binding pins above remain exact. The actual F376 fields match the selected contract. Factor only its context decision, including default paragraph, docDefaults, selected/default/settings table chains and conditional/current-source proofs. Keep direct paragraph/payload guards in merge and old true/false grid admission first. Preserve F375 boundary semantics and all F376 Q848/Q850/Q851/Q855 controls. No private proposed helper is treated as an existing API.

Parallel ownership is conflict-free with F393: F379 owns table.rs and its existing integration/test_core carriers, while F393 owns template.rs and the released Document test tail only. F379 reads Document but does not edit it. Shared HLD03/04/10/12/14 changes stay in distinct table/grid versus template replay sections, with F379 also owning its approved HLD08 intent. Compiler targets stay separate and Root grants one active compiler lane. The required policy gate remains unpassed after actual post-provider256tests/7environmenterrors/2skips, while focused live-owner metadata passes. No final gate or baseline is waived.

The freshly reconciled sole F376 provider plan SHA256 is 7b91e8e032127f91a6eb9e9fa2c86345b5f72846c4a69399ffe8d20f3a5aaf26. Actual Base, positive marker evidence, RED/GREEN and all new consumer observations remain to be obtained in this claimed tree.

## Q-S961-INT-866, import the actual existing cell-content type

Register under S96.1 F-X379. The first tests-only scoped CHECK stops101 before build or body execution with E0432: the integration test imports CellContent from the document module, while the existing type belongs to rdocx_oxml::table. INT adopts only splitting that test import to its actual module. Preserve every fixture, glyph/transform and refusal assertion, and all product bytes. Keep the original source and compiler outcome. No semantic RED or marker observation exists before successful compilation. Corrected scoped qualification and independent implementation review remain required. NextQ867.

## Q-S961-INT-869, install the existing Python test dependency before qualification

Register under S96.1 F-X379. The fresh Base wheel builds successfully, and both pinned Python imports match its extension. Both exact test attempts stop with collection exit4 because the existing test_core.py imports Pillow and it is absent from the isolated environments. No selected body runs and no Python semantic RED is established.

INT adopts installing ordinary cached Pillow offline into those isolated test environments, then rerunning the identical frozen node against the same Native input packages. Preserve the original collection failures, actual wheel/import identities and all fixture/refusal assertions. No network installation, product change, test weakening or successful body inference is authorized. Final Python/current-owner and all other local obligations remain pending. NextQ870.

## Q-S961-INT-870, preserve an honest supplement for the missing Python invocation receipt

Register under S96.1 F-X379 from independent installed baseline evidence pass1, one invocation-traceability defect, zero smells and zero nitpicks. All39 original members authenticate, both semantic RED logs and preceding assertions are supported, and all eight Python outputs equal their Native Base counterparts. The seal lacks exact executed pytest argv and absolute fixture/output environment bindings, which source descriptors cannot replace.

INT adopts one separately sealed post-hoc supplement derived only from retained actual tool-call history. Record exact cwd, interpreter/argv/selector, both environment directory values, original/corrected launch mapping, outcomes and source/input/output hashes. Distinguish contemporaneous facts from reconstructed facts and retain any unrecoverable launch detail as an explicit limit. Preserve the complete original39-member packet. No backdated preflight, invented input guard, automatic rerun or source/expectation change is authorized. Independent affected evidence pass2 reports zero defects, smells and nitpicks and addresses this traceability finding through the separately sealed post-hoc supplement f36ded90. Original seals remain unchanged. Exact launch UTC, full inherited environment, OS process IDs and a contemporaneous input-directory guard remain explicitly unrecoverable. This supplies no fixed GREEN or LOCAL acceptance. NextQ871.

## Q-S961-INT-876, extract recorded Python groups independently of pytest progress prefixes

Register under S96.1 F-X379. Both pinned broader installed runs actually pass two nodes and print all12 new group records. An anchored receipt extractor misses the first record because pytest's progress dot shares its line, counts11 and stops unsealed receipt preparation. The following output redirection fails before Cargo starts because its receipt folder was not created. Preserve both preparation failures. Neither is a product/test failure or an executed Native check.

INT adopts matching the existing physical/current record token after any pytest progress prefix, preserving complete raw logs and every actual group. Correct only the unsealed receipt extraction and ensure declared receipt paths exist before the later command starts. No source/test/expectation change, test rerun, backdated guard or fabricated launch is authorized. The separately sealed failure descriptor is explicitly post-hoc tool-history transcription, with its real limitation retained. Original Python successes remain their actual outcomes. Subsequent real Native CHECK0 belongs to its later successful preflight and cannot relabel the failed attempt. Preserve full source/input/wheel identities and stage mapping. NextQ877.

## Q-S961-INT-877, qualify the actual ordinary conditional-style refusal before repair

Register under S96.1 F-X379. The wider Native build and exact catalogues pass. The layer aggregate completes24 earlier cases and the numbered conditional span case, then fails at the ordinary conditional span operation unwrap with the existing nonempty-cell refusal. Its marker-absence, empty-target and numbering prerequisites have passed. Four later conditional cases and the three independent selected bodies are not outcomes of that failing body. No product or fixture cause is established.

INT adopts bounded ordinary test-carrier diagnostics of the exact admitted failing input: retain complete package/hash, actual target cell and current table properties, exact styles member, and CT_Styles parsed from those same bytes with conditional region/raw/attribute/typed-property facts. Preserve input history, all premises, operations and expected positive behavior. Capture before any repair. Freeze diagnostic edits/inverse for independent assessment before execution, keeping all production unchanged. Do not substitute a similar donor, force Source state, add an API, normalize XML or relax a guard/predicate.

The initial missing-pPr hypothesis is withdrawn: the governing finite contract and current source allow zero paragraph-property children. Missing namespace/region/roundtrip metadata also remain hypotheses. No contract narrowing or new admission follows a guessed explanation. Independent remaining controls may run on the unchanged fresh artifacts with their own actual guards and results. Any eventual correction needs its actual owner, explicit plan disposition, preserved failed evidence, qualified RED/GREEN and independent affected review. NextQ878.

## Q-S961-INT-877, preserve the unproved capsule and add a qualified ordinary positive

INT adopts the ended independent diagnostic evidence assessment: one existing fixture-qualification defect, zero smells and zero nitpicks, with no product guard defect. The actual conditional raw slice has paired tblStylePr and recognized firstRow but no standalone w declaration. Its strict XML proof fails before pPr-shape checks. The lower capture deliberately filters inherited canonical w/r bindings, while governing Q121 forbids prebinding lexical w. Zero pPr remains allowed. The full styles document being valid does not supply the missing standalone proof.

Explicit test-domain amendment: preserve the inherited-only unproved capsule as a conservative-refusal control with its actual input/history and unchanged production guard. Add a separately authored ordinary conditional positive whose producer writes its own canonical namespace declaration on the conditional root before initial load. Keep zero pPr, recognized region, empty target, marker-absence/layout, same operations and complete model/package/reopen assertions. Verify actual capture retains that local declaration and the standalone root qualifies. This adds a genuine qualified input rather than normalizing the captured failed bytes or dropping the positive.

Freeze the existing-aggregate test delta/inverse for independent review, then qualify positive/refusal controls and previously unvisited conditional iterations under a compiler grant. No prebound namespace, synthetic source declaration, typed replacement capsule, new public API, guard relaxation or new dependency is selected. Broader inherited-only acceptance would require a separate provider/capture design and real retained-parent facts. Preserve all original failures and diagnostic outputs without historical hash identity claims. Product7519 remains unchanged by this decision. NextQ878.

## Q-S961-INT-878, preserve type inference in the span bypass mutation recipe

Register under S96.1 F-X379 from independent mutation contract source pass1, one recipe-construction defect, zero smells and zero nitpicks. M01 replaces span's sole ordinary_context use while retaining an unconstrained None local, so the proposed variant would stop at type inference before its intended semantic test. No variant has run and no kill is credited.

INT adopts a recipe-only type-preserving false conjunction around the existing context expression, keeping the original direct guard, actual span consumer, baseline and every test assertion unchanged. Do not alter production or add storage, Source state, counter or public admission. Preserve the original20-member packet, seal the corrected literal/hash/inverse separately and obtain independent affected review before compilation. Actual diagnostics and the first reached assertion remain authoritative. M12/M13 remain current-state/owner mutations, not genuine stored-cache implementations or cache kills. All other planned scope, unsupported/survivor limits, actual campaign, unchanged controls and final gates remain. NextQ879.

## Current local sprint-final-acceptance preparation

The claimed Base remains70488995e4a54ebb2b19b720d8667438a86baf74. F376 genuine completed provider and integrated source are actual ancestors. Approved implementation and six HLD impacts are complete. Historical pending statements above describe their read-time state. The plan remains approved, the feature remains in-progress and no delivery ledger is updated.

Actual local acceptance is retained in the existing worker progress and sealed packets: qualified Base Native three-schedule marker loss, both installed Base semantic losses and Native reading of allfour exported outputs, fixed Native context/policy/positioned/physical-owner/current/refusal/atomicity checks and both pinned installed public nodes. Q877 separately preserves inherited-only conditional refusal and qualifies locally declared zero-pPr conditional success across allthree schedules, all33layer observations PASS. Original failures, diagnostic data and missing historical input hash limitations remain unchanged.

Fourteen actual compiled semantic mutations are killed with exact nine-file restores, without setup or compiler-failure credit. M12 and M13 exercise ignored current projection and wrong physical owner, not genuine cached-handle implementations or cache kills. Thirteen unchanged F293/F375/F376 controls and two restored affected lib bodies pass. Strict scoped alltarget/allfeature Clippy, formatting, prose and adapter drift all pass. Final fixed lib162f464d and good integration934a58fd are preserved.

Full independent microscope1 covers exact table7519, Python57d, HLD6 and integration8cd. The zero-finding Q877 qualified fixture assessment covers only the complete8cd to e0c7 aggregate correction and proves every outside byte unchanged. The Q878 recipe correction and subsequent fourteen exact source restores add no uncovered implementation delta. Current source9 matches this complete full-plus-affected coverage. No redundant confirmation pass or unperformed runtime is claimed.

Named immutable local packets are F-X379-mutants1-20261124 manifest9e37ec2e14f3574e0a191de452e7220d60d4ae96dba0ed7d7c26907eae643700 and F-X379-scoped1-20261124 manifest88b90f48a5663275335548337dd99de89b3d50e7f15097796543b87c6d7fee47. Their direct pins bind all earlier Base, installed, fixed, full-source and corrected-fixture records. Preparation and integration remain separate from completed delivery.

Final checks remain unticked and pending: full verify, immutable49 and seven samples, SDK3.0.1 Office2019/2021 MaxErrors0, Word16.115 session union, complete installed Python and typing, Source/Field/resource/ordinary performance, F286 NativeAll/PythonAll and quiet RSS/timing, final authorized hosted CI push and manual dispatch, WASM and three-host SemVer/F321, required policy, sprint review and close. The known full256 policy has seven environment errors and two skips and remains unpassed, with no waiver.
