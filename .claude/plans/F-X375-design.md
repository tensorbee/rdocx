# F-X375, Preserve row boundary XML through span and omission edits

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Draft under `/run-sprint`, prepared at canonical
`81c5d8910641f781cdae75cf9bd87152b3cc7a1e`. This is a proposed implementation
contract, not approval, a claim, implementation evidence or completion. Root's
four-story intake edits remain untouched. No product import, runtime, Cargo,
formatter, policy command, status transition, commit or cleanup was performed.

## Problem

Native `crates/rdocx/src/table.rs:2213-2237,2324-2330` mutates the direct-cell
vector without rebasing preserved row-child positions. Lower
`crates/rdocx-oxml/src/table.rs:230-255,3257-3275` writes row children only at
boundaries `0..=cells.len()`. Removing a last cell leaves its former terminal
marker beyond the final emitted boundary. Leading removal and restoration can
also associate markers with a different surviving cell. This is static
dataflow evidence. No actual old-source failure has yet been executed for F375.

Existing Native helpers at `table.rs:1209-1227` own cell-boundary rebasing, but
their insertion tie policy is only suitable for some restorations. Row content
controls also carry a boundary and a raw-child ordinal. Their preservation must
be considered alongside raw markers, rather than assuming the column edit's
control refusal applies to span and omission setters.

## Spec reference

- `docs/hld/14-development-backlog.md:10120`, F-X375, Q-S961-INT-111, all six mutation directions and the regression gate.
- `docs/hld/03-architecture.md:995-1019`, checked table ownership, operation-specific content admission and preservation.
- `docs/hld/04-opc-and-packaging.md:1725-1778`, candidate publication, table topology, raw children, controls and schema order.
- `docs/hld/10-bindings-spec.md:660-712`, Native table edits, public Python span setter, physical indexing and revision policy.
- `docs/hld/12-testing-strategy.md:5071`, Word document-operation parity controls, especially grid-span atomicity, retained physical owners and installed consumers.
- `.claude/plans/F-X293-design.md`, approved finite ordinary-property span admission, strict omission policy and separate final qualification.

The frozen contributor packet is
`.claude/scratch/S96.1-github-intake-20261116-1/PR448-mapping/`.
Read its `HANDOVER.md` before `MATRIX.md` and the complete 546-line Native table
patch. PR head is `77c101edd5a8394daf9a993aaa0154285cdb7e4d`, PR base is
`eb980e94c8ae1f8b42612f918482bc627e0141a0`, and packet canonical comparison
head is `30e46b9a0eadc183c99541dacf0127a45b313a0d`. Contributor results are
unadopted assertions at that PR head, not F375 verification or oracle evidence.

Source identities at draft preparation:

| Input | SHA-256 |
|---|---|
| `crates/rdocx/src/table.rs` | `b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b` |
| `crates/rdocx-oxml/src/table.rs` | `f44485b3e5a34992bcaf3edd881d44685d89ae2dcd14a26a9b0ed44204210d4f` |
| `crates/rdocx-py/src/table.rs` | `6658cf5f18e1cf661c5ba0e795a69386c7bcd363ec7d1f56047a753a24dc65aa` |
| F293 sole plan | `f38cae6d3afcd251a01af038f4fff040015f2b0aef5b0d57092ee7944af88657` |
| Packet `HANDOVER.md` | `6b96f15c69a38ecb78e1ace1bf3fa2633d7d94f006ffac903b97db1f286caa1c` |
| Packet `MATRIX.md` | `4a14e675b8ec12410538c19332ba81adde59d3d499527e31750ee10c470d73a2` |
| Packet Native table patch | `24dc427d15105c3b79978987b902a4796d2a2726c20618a8d6d7501d5938f3ef` |

Recheck actual integrated source and concurrent table-owner contracts before
implementation. A changed pin requires reading the change, not replacing the
pin to suggest prior evidence applies unchanged.

## Approach

Use the existing private helpers in Native `table.rs`. No new public API,
crate, module, shipping file, trait, generic, validator, cache or history tape.
Keep the lower parser and serializer unchanged. Keep all content classifiers
and their caller arguments unchanged. The diff repairs row-child positions
when existing operations change direct-cell count.

### Boundary model and concrete helper contract

For a row with `n` direct cells, boundary `p` precedes cell `p` when `p<n` and
is terminal when `p=n`. Imported row extras have positions in `0..=n`.
`usize::MAX` root-attribute carriers remain exact and never participate in
arithmetic. A row-level control is `(p, raw_before, control)`.
Lower `write_boundary` emits each boundary's raw entries in retained order,
with controls interleaved before the indicated raw ordinal. The control payload
and ordinal are part of the preservation contract. The parser records that
ordinal at `rdocx-oxml/src/table.rs:3093-3106`.

Extend the existing private insertion helper to express the two actual policies,
for example
`fn insert_row_cell(row: &mut CT_Row, index: usize, cell: CT_Tc, before_boundary_children: bool)`.
The argument names the inserted cell's relation to children, not their relation
to the cell. Existing callers and leading restoration pass `false`. Span
narrowing and trailing restoration pass `true`. Both policies have current
callers. Do not add a forwarding wrapper or an unused third policy.

| Operation | Existing boundary transform | Equal-boundary rule |
|---|---|---|
| Remove cell `i`, `0<=i<n` | `p<=i` unchanged, `i<p<=n` becomes `p-1` | Concatenate old boundary `i` then `i+1` at `i` |
| Insert cell `i` after boundary children, `0<=i<=n` | `p<=i` unchanged, `i<p<=n` becomes `p+1` | Existing children remain before the inserted cell |
| Insert cell `i` before boundary children, `0<=i<=n` | `p<i` unchanged, `i<=p<=n` becomes `p+1` | Existing children remain after the inserted cell |

Apply the selected transform to both raw extras and row-control positions.
Insertion leaves each control's `raw_before` unchanged because an entire
boundary moves together. On removal, let `L` be the number of ordinary raw
entries at old boundary `i`. Controls at old `i+1` gain `L` in `raw_before`.
Controls from old `i` keep their ordinal. Preserve left-boundary controls before
right-boundary controls when they share the merged ordinal. Preserve the old
serialized order of each boundary, including multiple controls at one ordinal.
If storage groups are interleaved, coalescing must still concatenate the two
serialized boundary groups rather than accidentally use cross-boundary vector
order. No control payload rewrite, unwrap, cloning or new control admission.
Other boundaries, row properties and root carriers retain their meaning.

Use only valid existing direct-cell insertion/removal indexes and valid parsed
boundary metadata. Do not normalize arbitrary invalid externally manufactured
lower-model indexes, add a new global validator or silently saturate positions.
Keep sentinel handling explicit. Valid positions are bounded by the cell vector,
so index changes cannot approach `usize::MAX`. Tests prove terminal and zero-cell
helper boundaries, without claiming the public omission API permits an empty
active row. Public row topology continues to require active coverage.

Removal coalesces two boundaries and has no memory of which side of a removed
cell each child occupied. Restoration therefore follows the explicit tie policy,
not a claim to recover an arbitrary original empty-cell interval. Leading
markers stay leading. Span restoration places restored cells before the
coalesced following children. Trailing restoration places restored cells before
terminal children. Retained physical cells keep their payload and order. No
new custody metadata is justified for removed empty cells.

### Six publishers

1. Span growth removes each admitted next cell with `remove_row_cell`.
2. Span narrowing inserts each width-derived empty cell before boundary
   children at `cell_index+1+offset`, in the current width order.
3. Leading omission increase removes index zero with `remove_row_cell`.
4. Leading omission decrease retains the reverse width loop and inserts at
   zero after boundary children. Repeated insertions keep all leading children
   before the restored cells and retain restored grid-column order.
5. Trailing omission increase removes the checked last index with
   `remove_row_cell`, preserving terminal children at the new terminal boundary.
6. Trailing omission decrease inserts at current length before boundary
   children, retaining the current ascending width slice.

Do not move validation, change error messages or reorder the leading/trailing
loops. Preserve the candidate clone and final validated assignment.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Span growth/narrowing | `Table::set_cell_grid_span_checked`, `table.rs:2250-2344` | Removal and explicit before-children insertion, existing finite span admission | Native result, physical cells, saved XML and reopened row |
| Leading/trailing omission increase/decrease | `Table::set_row_grid_omissions`, `table.rs:2155-2246` | Removal, after-children leading insertion, before-children trailing insertion, strict admission | Both leading and trailing values, raw/control order, saved and reopened row |
| Existing helper removal consumers | `remove_grid_column:1292`, `merge_cells:1581` | Same removal semantics for raw markers, no content-policy change. Column/merge topology already refuses controlled tables/rows through `check_column_edit_topology:1182` | Existing regressions plus exact boundary controls |
| Existing helper insertion consumers | `insert_column:1479`, `split_cell:1678` | Explicit old after-children policy, formatting/split defaults unchanged | Existing `issue432_added_cells_preserve_mark_priority_and_split_defaults` and new tie controls |
| Public Python span | `PyTable::set_cell_grid_span`, `crates/rdocx-py/src/table.rs:1137-1171`, `_rdocx.pyi:1979` | Existing coordinate resolution, staged Native edit and count-dependent publication | Actual public call, held/fresh scopes, save and reopen |
| Python omission observation | Existing document open, table/cell reads and save | No Python omission setter exists. Read and resave the same Native-produced omission outputs | Native versus installed Python member/order and reopen observations |
| Lower row emission | `CT_Row::write_xml_role_in`, `rdocx-oxml/src/table.rs:3218-3290` | Unchanged boundary emitter and schema owner | Direct boundary observations and actual saved qualified XML |
| Fresh-row constructors | `Table::add_row:1368-1386`, nested table constructors at `table.rs:2941,2990`, `Document::detached_table:43352-43375`, HTML import `html.rs:3891` | Fresh rows have no inherited boundary children to rebase | Existing construction controls, no new mutation path |
| Temporary wrappers | `field.rs:2152-2156,2344-2352` | A new empty row temporarily owns a cloned cell, then extracts it. No inherited row boundaries or edited existing cell vector | Excluded from repair for concrete absence of row extras |
| Different model/test publishers | `math.rs:1616` clears math-matrix cells, Native test-only constructors and local reader vectors | Not `CT_Row` mutation of an existing preserved row | Excluded, no source edits |

Before implementation, repeat the behavioral search for multiline `insert`,
`remove`, `pop`, `push`, assignments and other direct-cell vector edits, not just
helper references. The inventory above is the current source audit, not license
to skip new concurrent publishers. Existing operations refusing content controls
must keep that refusal. Span/omission operations that already admit a row with
boundary controls retain those controls and their interleaving. Do not import
the column-wide control refusal into these setters or grant wrapped cells new
grid coverage.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Native span | `pub fn set_cell_grid_span_checked(&mut self, row_index: usize, cell_index: usize, span: Option<u32>) -> Result<()>`. `None` and `Some(1)` request span one. `Some(0)` refuses first. Grid counts are integers, widths are existing signed twips summed with checked `i32` arithmetic, no conversion or rounding change | Pinned Native `table.rs:2250-2344` | A1, A2, A6 |
| Native omissions | `pub fn set_row_grid_omissions(&mut self, row_index: usize, before: Option<u32>, after: Option<u32>) -> Result<()>`. Absent options mean zero target columns. Store caller's `None` versus `Some(0)` exactly as today. Sum must leave at least one active grid column. Decrease creates width-derived empty cells | Pinned Native `table.rs:2155-2246` | A3, A4, A6 |
| Public Python | `Table.set_cell_grid_span(self, row: int, col: int, span: int \| None) -> None`, all arguments required, `None` clears to one. Negative row/col normalize against current physical row/cell counts. Native `Error::Other` maps to public `RdocxError` through existing `rdocx_to_pyerr` at `crates/rdocx-py/src/lib.rs:117-133`. Unsigned extraction for span and its bool/overflow behavior stay unchanged | Pinned binding `table.rs:637-647,1137-1171`, existing stub `1979` | A7. Preserve actual current extraction controls, do not assert new scalar coercion policy |
| Publication | Native mutates a cloned table and replaces only after whole-table topology validation. No claim that obtaining `Document::table_mut` rolls back earlier document cache invalidation. Python stages the document. Direct-cell count change prepares/commits Conservative revision once, then installs. Same-count span edit uses `adopt_property_edit`. Refusal installs nothing | Native setters and binding `1150-1168`, F293 contract | A6, A7 |
| Qualified row children | Existing raw qualified bookmark/permission elements and opaque siblings stay in `w:tr` at direct-cell boundaries. `tblPrEx` and `trPr` remain before cells. Root attribute carriers remain attributes. Payload names, namespaces, IDs, pairing, raw bytes and relative order are retained. A lookalike foreign element remains opaque, not a recognized marker | Lower parser `2990-3165`, row writer `3218-3290` | A1-A5, A8 |
| Transparent controls | Only already parsed/admitted row controls move as whole existing row children. Their payload grammar remains the lower model's existing responsibility. No row/table/paragraph wrapper becomes a cell, no descendant is hoisted and no opaque subtree is parsed to infer ownership | Lower `write_boundary:230-255`, parser `3093-3106`, current topology | A5, A6 |
| Content admission | Span alone uses `cell_is_discardable_for_grid_edit(cell,true)`. Omissions continue passing `false`. Keep F293 finite paragraph/run-property checks, width-only cell metadata, numbering/revision/section/opaque refusals and semantic border/tab source capsules. Text, whitespace, empty runs, bookmarks inside cells, nested tables and multiple paragraphs remain substantive | Native `678-1046`, approved F293 sole plan | A6, original F293 regression sweep |

Preserve the exact Native first-error order. Span: zero, grid presence/count,
row and current range validity, cell existence, requested end, width sum, next
cell existence, discardability, covered-span overflow/cut, final topology.
Omission: grid presence, row existence/current row range, target sum, leading
consumption/restoration, trailing consumption/restoration, property assignment,
final topology. Keep all current `Error::Other` messages, including the separate
nonempty leading/trailing and horizontal-consumption messages. Python coordinate
and stale-owner checks precede its staged Native call as currently implemented.

## Dependency readiness

The registered dependency is **none**, not a new dependency on F293 or F376.
F293 is **in-progress** in both `CURRENT_SPRINT.md:33` and `BACKLOG.md:875`.
Its approved finite contract is a constraint, not completion evidence. Current
canonical source contains its classifier, which F375 must leave unchanged.
F376 owns the separately registered merge paragraph-property loss, not this
story. Coordinate any shared `table.rs` authoring with INT and re-read changed
source before starting. There is no active F375 claim or implementation
permission from this draft. The current fixed F348 Cargo worker and target are
outside this task and must remain untouched.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Span grows across one then several admissible empty cells, with zero/one/many raw children at the origin, removed-cell and terminal boundaries | Every qualified marker remains once, paired IDs and exact raw bytes survive. Surviving distinct cell payloads stay ordered. Old terminal `n` becomes new terminal `n-k` | Native span, Python span | `row_boundary_span_edits_preserve_children` | Schema/order and installed Python union |
| A2 | Narrow a previously spanned cell with following children and distinct grid widths | Restored empty cells precede the following children, have exact widths and ascending physical order. Repeat growth/narrowing/save/reopen obeys the stated coalescing policy | Native span, Python span | Same test, inverse cases | Same union |
| A3 | Increase and decrease leading omission by one and many, markers before first and after removed cells | Removal concatenates boundary groups, markers stay leading on restoration, retained cell payload is exact, restored column widths/order correct | Native omission, Python read/resave | `row_boundary_omissions_preserve_children` | Native/installed binding agreement and schema |
| A4 | Increase and decrease trailing omission, marker at former terminal, one/many restored widths | Terminal children never fall beyond emitted length, restored cells precede all terminal children. `None`/`Some(0)` properties keep existing representation | Native omission, Python read/resave | Same test, trailing cases | Same union |
| A5 | Coalescing boundaries each with raw children and admitted empty row controls, multiple controls before/after raw entries, plus unrelated nested table content | Full serialized child sequence survives. Right control ordinals gain left raw count, equal ordinals keep left-before-right order. Unedited nested cells and opaque subtree bytes stay exact. Zero-cell private helper insertion obeys both ties | Private helpers, actual Native setters and saved row | `row_boundary_helpers_preserve_control_order` and setter cases | Schema and application qualification remain separate |
| A6 | First legal removal followed by nonempty/opaque cell, ordinary-format-only omission, numbering, cell metadata, invalid span/grid/topology, incompatible nested payload | Original first refusal and complete pre-call table/package state remain unchanged, including extras/control positions. F293 finite span positives still pass. Omission admission remains strict | Native setters, public Python span | `row_boundary_edits_refuse_atomically`, existing F293 controls | Full safety/schema gates |
| A7 | Actual public `set_cell_grid_span(0,0,2)`, negative equivalent indexes and `None` narrowing, same-count edit and failure, direct/nested/related table selection | Same Native-qualified marker/cell output. Held/fresh handle behavior follows existing Conservative/property publication, revision advances exactly once only when count changes. Refusal preserves current owner state and saved members | Installed Python public route | `test_row_boundary_span_edits_preserve_children` in existing carrier | Installed Python3.9/3.12 and typing union |
| A8 | Existing column insertion/removal, merge and split, fresh row construction, mixed opaque lookalikes, root attributes and retained nested payload | Existing callers retain old insertion tie and formatting defaults. No new control admission, metadata consumption, marker interpretation or serializer behavior | Native existing helpers and constructors | Existing issue432 regression plus discriminating old-policy controls | Hash49, schema, full integrated checks |

PR448 MATRIX C18-C23 map individually to A1, A2, A3 increase, A3 decrease,
A4 increase and A4 decrease. C1-C10 and C25 are preserved constraints under A6,
not adoption of the donor universal classifier. C27 maps to A7 and the explicit
absence of a Python omission setter. Other PR acceptance belongs to F291/F292/
F294/F374/F376 and their original owners. Nothing in this plan closes PR448 or
Issue446 or replaces their unreduced acceptance.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | `[A, empty, B]`, raw following empty and terminal permission/bookmark endpoints, span two then one | Growth keeps markers before B and terminal, narrowing inserts restored cell before following markers, width order exact | Raw remove, `>` instead of `>=` on span restoration |
| T2 | `[empty, A, B]`, children at boundaries zero and one, leading omission and restoration | Growth concatenates both child groups before A. Restoration leaves both before restored leading cell, as explicit tie policy | Raw index shift, wrong leading `>=` bias, invented recovery of erased boundary provenance |
| T3 | `[A, B, empty]`, terminal marker, trailing omission and restoration | Marker remains terminal after removal and follows restored cell after restoration | Raw pop/push, old insertion tie at terminal |
| T4 | Unequal widths `[700,1100,1700,2300]`, multiple empty cells removed/restored, markers at every affected boundary | Correct aggregate span width and restored individual widths/order, raw payload sequence retained | One-step-only shift, reversed restore loop, using origin width for all new cells |
| T5 | Zero/one/many qualified markers, matched bookmark and permission endpoints, foreign namespace lookalike, nested opaque subtree and row root attributes | Raw bytes remain exact and each original node appears exactly once in expected qualified location. Existing lower emission may retain its documented namespace capsule, no whole-package ZIP-byte identity promise after successful edit | Text/name-only comparison, dropped terminal, duplicated marker, parsing and rewriting opaque payload |
| T6 | Empty controls between raw children on both coalescing boundaries and multiple controls with equal final ordinal | Full emitted sequence matches left group then right group and survives reopen | Rebasing extras alone, failing right ordinal offset, reversing equal-ordinal controls |
| T7 | Valid first removal then whitespace, nested table or opaque numbered cell | Exact original first error and full table/package atomicity after partial candidate work | Early publication, widened classifier, assertions only on text/count |
| T8 | Existing insertion/split callers, public span in direct, nested and related story tables, unrelated sibling table | Current helper tie stays unchanged outside new restoration callsites. Only selected physical owner changes | Changing insertion policy globally, comparing numeric ordinal instead of physical owner |

Use distinct retained paragraphs, widths and raw payloads as literal expected
values, not two readers agreeing on a shared implementation. Assert both helper
positions and actual emitted/reopened qualified XML. Raw-equality checks refer
to the retained raw child bytes, not ZIP timestamps or a second normalized
serializer. Do not promote parser acceptance or a permissive reopen to schema
or Word evidence. Controlled physical routing retains current acceptance and
refusal controls. A table wrapped at another level is not proof that direct
cells wrapped within its row are admitted.

## Rejected alternatives

- Copy PR448 wholesale. It broadens omission, numbering and cell-metadata consumption beyond F293 and changes independent merge behavior.
- Change `write_boundary` to flush every out-of-range child at row end. It masks invalid positions and loses intended physical association.
- Use one insertion tie everywhere. Leading restoration and span/trailing restoration have different concrete requirements, while old callers retain their existing rule.
- Rebase only raw markers. Admitted row controls can disappear or reorder when their shared boundary and raw ordinal are stale.
- Add saved-cell history, a new generic boundary framework or public omission binding. Current helpers and current operations suffice, and no new API was requested.
- Refuse every controlled row to simplify the repair. That adds a new admission restriction to setters whose existing topology path differs from column edits.
- Treat donor row-order helper or contributor tests as evidence. Name-only lists do not prove lexical payload, qualified placement, pairing, serialization or public publication.

## Test plan

The single test gate is **regression**. Add tests to existing modules and test
carriers only: `crates/rdocx/src/table.rs`, the existing
`crates/rdocx/tests/integration_test.rs` and
`crates/rdocx-py/tests/test_core.py`. Extend existing Python formatting coverage
only if its present fixture carrier is the appropriate owner, not by adding a
test binary or file. Freeze common fixture bytes and argument transcripts for
Native and installed Python. Native omission outputs feed Python read/resave
checks without suggesting Python exposes the Native setter.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Before repair, isolated actual Base | regression | The new named Native boundary tests against exact implementation Base, with test-only changes | Real semantic RED from lost/misplaced boundary children. Compile failure is not RED. Preserve actual failure logs and exact source identity |
| Local fixed source | regression | `cargo test -p rdocx --lib row_boundary_` and existing issue432/F293/checked omission filters | A1-A6/A8, body counts and real assertions, complete expected marker/physical cell values |
| Local fixed source | regression | `cargo test -p rdocx --test integration_test checked_row_cell_topology_is_atomic` plus the existing-entrypoint boundary roundtrip case | Public Native candidate atomicity, saved/reopened XML, topology and unrelated members |
| Local installed binding | regression | Exact installed interpreter/node selected by sprint controller, `pytest crates/rdocx-py/tests/test_core.py -k row_boundary_span_edits_preserve_children` | A7, same frozen input and actual public route, held/fresh state and save/reopen. Record actual extension path/hash and Python version |
| Local mutation qualification | regression | Independently applied and compiled mutations in the same existing carriers | Each mutation changes a real semantic rule and fails its named assertion, with restored Source between mutants |
| Scoped completion | workflow | `/verify --scoped F-X375`, prose/drift and required policy at actual metadata transitions | Clean source, tests, HLD intent, independent review and lifecycle checks |
| Final integrated sprint | schema/application/bindings | Existing SDK3.0.1 Office2019/2021 MaxErrors0 and Word16.115 session union, installed Python3.9/3.12 and typing | Valid emitted placement and actual application behavior. No separate per-story Word campaign is invented or existing session waived |
| Final integrated sprint | qualification | `/verify --full`, three-host SemVer union, hosted CI once at authorized final gate, F286 final NativeAll/PythonAll and RSS/timing | Final source/build/artifact and semantic outcomes, no local test credit substituted |

All Cargo later uses the prescribed1.97.1 toolchain, `--locked --offline
--jobs 2`, `RUST_MIN_STACK=8388608`, exclusive per-tree targets and finite
background controller logs. No Cargo execution is authorized by writing this
draft. Recheck INT's active-worker/target lease before any later start.

Meaningful mutations must include raw span removal, raw omission removal,
missing terminal shift, wrong span/trailing insertion tie, wrong leading tie,
no control-position update, no right control ordinal adjustment, reversed
coalesced order, widened omission admission and early candidate publication.
Name the exact test/assertion for each mutant at implementation time. Compile
each mutant, require semantic failure and restore the exact fixed source.
Do not count equivalent edits, compilation errors or unexecuted descriptions
as killed mutants. Existing F293 guards are swept without reauthoring its
finite field inventory. Repeat independent microscope passes until zero
defects, smells and nitpicks, then prepare and integrate through the workflow.

No runtime observation, type check, compiled mutation, installed binding pass,
schema pass or new oracle result is supplied by this draft. Toolchain,
fixture construction, control grammar acceptance and exact binding error
extraction still require actual validation on the frozen implementation Base.

## HLD impact

- `docs/hld/03-architecture.md`: table mutation ownership, place boundary rebasing in the existing Native helpers and retain operation-specific admission.
- `docs/hld/04-opc-and-packaging.md`: row child/control boundary positions, terminal emission, coalescing order and exact raw preservation.
- `docs/hld/10-bindings-spec.md`: span/omission restoration tie rules and existing Native versus Python exposure/publication, without a new API.
- `docs/hld/12-testing-strategy.md`: actual Base/fixed row-boundary regressions, shared Native/Python fixture, marker/control atomicity and retained final riders.
- `docs/hld/14-development-backlog.md`: reconcile F375 current intent with the approved boundary contract and evidence limits, not a change history or premature completion claim.

Implement these specific HLD changes before scoped verification and completion.
This draft itself changes none of them.

## Risk routing

| Matched trigger | Reading applied | Added checks, integrated once where applicable |
|---|---|---|
| Parser or serializer effects, despite unchanged lower writer | HLD04 preserved raw/table sections and HLD06 raw-slot/sequence rule around902 | Exact raw subtree roundtrip, qualified row placement and schema child order, final schema/application union |
| Compatibility, collection ordering and empty collection | `/design`, differential-testing composition guidance, pinned Native helpers and lower row emitter | Explicit equal-boundary tie policies, zero/one/many boundary children, first-error/atomicity, no unsupported external parity claim |
| Shared semantic behavior with multiple consumers | Differential-testing consumer/composition rules | Inventory every helper caller and raw publisher, same input through Native/public Python/save/reopen, physical-owner controls |
| XML relocation across boundaries and transparent wrappers | `/design` parent/payload validation, existing row parser/writer grammar | Row extras/control interleaving, qualified foreign lookalikes, retained nested payload, incompatible atomic refusal and final schema gate |
| PyO3 consumer | HLD10 table publication | Actual installed public span test, held/fresh scopes and final installed runtime/typing union. Preserve workspace binding exclusions and final WASM check |
| Contributed PR/new issue acceptance | `/design`, PR448 frozen HANDOVER/MATRIX/Native patch | C18-C23 individually mapped, broader donor classifier rejected, contributor claims kept separate from actual Base/fixed and final evidence |

No public API surface is added and no dependency graph, font, unit conversion,
feature flag or bounded-performance contract changes. Existing sprint SemVer,
archive, schema, resource and ordinary-source performance obligations remain.

## Hash harness

Expected unchanged for all **49 existing baseline entries**. New marker fixtures
exercise previously broken edits outside those frozen baselines. Never
re-record baselines. An unexpected harness delta blocks completion until
explained and reviewed through the workflow, not accepted from the donor patch.
Final deterministic font/pixel and archive checks remain integrated obligations.

## Implementation checklist

- [x] Obtain a full independent contract pass and resolve its findings before approval/start.
- [x] Reconfirm actual Base, shared statuses, F293 finite contract and other active table writers. Claim only through the workflow.
- [x] Freeze common Native/Python input bytes and actual argument/expected-output cases in existing carriers, then obtain actual Base RED.
- [x] Repair existing helpers and the six span/omission publishers, preserve all unchanged caller policies and classifiers, audit equivalent vector publishers.
- [x] Prove boundary/control interleaving, terminal emission, raw identity, retained cells, error ordering and candidate atomicity with fixed-source tests.
- [x] Complete real installed binding comparisons and compiled semantic mutants with Source restoration evidence.
- [x] Update the listed HLD intent, repeat independent microscope to zero defects/smells/nitpicks, complete scoped gates and structured preparation.
- [ ] Leave final full/schema/Word/Python/resource/CI/SemVer/F286 union pending until the authorized final gate.

## Contract closure

All six registered directions have concrete existing callsites, insertion ties
and A-IDs. The helper audit distinguishes real row mutation, fresh construction,
temporary wrappers and other cell types. Control position/ordinal preservation
is explicit rather than inferred from raw marker success. Native and Python
exposure, argument defaults, count-dependent publication, error ordering and
unsupported payload disposition are recorded. No new universal content
classifier or reverse dependency is introduced. Roundtrip success is limited
to the stated coalescing policy and lexical preservation, not reconstruction of
erased empty-cell provenance or external schema/application parity.

This author closure is not the required independent contract verdict. Actual
Base fixture/type validation and all execution evidence remain pending. Source
and draft ownership return frozen to INT when this file is delivered.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-111 | F375 A1-A8, F293 guard compatibility, F376 separation | Adopt the smallest existing helper repair with explicit insertion ties and control interleaving, preserve F293 finite admission and strict omissions, leave merge property repair to F376. No new public omission API or validator | INT-adopted scope per the registered F375 ruling and standing user instruction to adopt INT recommendations without asking. This design remains draft and requires independent contract review, not another user permission round |

No additional product decision is deferred to the absent user. Review findings
or changed source facts must be resolved by INT under the standing ruling and
registered as required. This row records scope authorization, not approval of
unverified implementation or a waiver of any acceptance gate.


## Known separate inherited-numbering owner

Q117/F379 separately registers the current default/table-inherited numbering loss in span and strict omission consumption with absent direct pPr. This rebasing story intentionally leaves the classifiers and admission rules unchanged. Its direct numbering/finite-field controls do not claim that inherited case is repaired. F379 consumes F376's actual context provider and supplies the new semantic refusal. No F375 dependency, insertion tie, boundary/control rule or public API changes. The complete sprint must qualify that separate owner before final acceptance. The clean independent contract1 verdict applies to the unchanged rebasing mechanism and original direct-property scope, with this newly named debt explicit. Original6783a475draft is preserved under F375-design-before-Q117.


## INT approval after independent contract1

INT approves the unchanged boundary-rebasing mechanism and direct-property scope after actual independent contract1 reports0defects/0smells/0nitpicks. The reviewed original6783a475 draft and later explicit F379 inherited-numbering debt remain preserved. This latter note changes no classifier, dependency, tie or control rule. The report is .claude/reviews/F-X375-contract-pass-1.md, SHA1d865d1e102200eb5f92c8c69235eb7d4cf31a041381a325ed20ac22da0b1daa. Earlier draft statements record preparation-time status. Approval supplies no implementation, Base fixture admission, Source/runtime result, claim or final acceptance. All named tests, scoped/independent gates, F379 debt and final riders remain binding.


## Row-boundary setter discriminator amendment, Q-S961-INT-129

Actual independent F375 tests-only Source pass1 reports1defect/0smells/0nitpicks. The parsed row-control fixture exercises private helpers, while the six span/omission setter directions and saved rows currently have raw markers only. INT adopts the correction within existing approved A5: carry finite admitted empty controls through actual span and both omission round trips, with affected leading/intermediate/terminal boundaries, control raw ordinals, coalescing/insertion ties and serialized order/payload. The saved-row route must prove the same control contract. Preserve all existing tests/product bytes, grammar-premise checks and F293 admission/first errors. Freeze a separate tests-only successor and obtain fresh different-author Source assessment before compile. No setup/refusal or missing API may count as semantic RED. No product-source fix, new grammar/API/module, runtime acceptance or completion follows this amendment.

## Q-S961-INT-803, correct the F375 HLD prose separator

Register under S96.1 F-X375. The worker's required prose gate found one prose semicolon in its existing HLD12 addition at docs/hld/12-testing-strategy.md:5082. INT adopts the punctuation-only full-stop correction. The worker preserved the failed gate, applied the exact own-section correction and obtained actual prose0 and generated-adapter drift0 with26 adapters synchronized. Product source, approved behavior and Native/installed observations are unchanged. Independent final working-diff review still covers that HLD addition. NextQ804.

## Q-S961-INT-805, repair the F375 test-only Clippy loop

Register under S96.1 F-X375. After all eleven compiled semantic mutants were killed and the fixed source restored, required scoped Clippy exited101 on needless_range_loop at worker table.rs:4235. The span regression indexes widths through an existing bounded index range. INT adopts the equivalent enumerate iterator with take(count + 1) and skip(1), using the yielded width in the unchanged assertion. Preserve the same indices, assertion and count, with no product behavior change or lint suppression. Retain the failed log, require corrected Clippy and the focused fixed-source gate, and obtain independent affected review of assertion equivalence and retained mutation applicability. NextQ806.

## Q-S961-INT-806, repair empty-string comparisons in F375 integration assertions

Register under S96.1 F-X375. Corrected scoped Clippy next exposed two comparison_to_empty sites at worker integration_test.rs:53402 and :53637. INT adopts the exact test-only replacement of text == "" with text.is_empty() at both sites. Preserve the assertions, original failure log and precise forward/inverse proof. No product or behavior change follows. Require corrected Clippy, the fixed focused gate and affected independent review before preparation. NextQ807.
