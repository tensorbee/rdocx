# F-X376, Keep semantic paragraph properties when merging table cells

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Draft under `/run-sprint` at canonical
`fec3bb960c95c39f7ba4a5df2866e50394cc5c47`, with Root's authorized intake and
other plan/review changes present. Only this sole plan is authored here. No
Source, runtime, probe, formatter, Cargo, target, policy, status, HLD, tracker,
commit or cleanup action follows. Independent contract review and approval are
still required before claim or implementation.

## Problem

`crates/rdocx/src/table.rs:678-685` clones a paragraph and clears every paragraph
property before comparing its remaining payload with `CT_P::new()`.
`Table::merge_cells:1550-1564` drops each selected cell classified this way when
another selected cell has substantive content. If all are classified empty,
only the top-left cell's content survives. A non-origin empty paragraph with
tracked mark, numbering, section or opaque property state can therefore vanish.
An origin semantic paragraph can also vanish beside substantive content.
These are static source proofs, not executed F376 failures.

A direct-property check alone is insufficient. A paragraph without `pStyle`
or `numPr` can inherit numbering through `docDefaults` or the default paragraph
style. A table style can provide another paragraph-property layer.
`Document::effective_paragraph_properties:48425-48461`, Native
`style.rs:984-1010`, layout `style_resolver.rs:486-525` and
`rdocx-layout/src/table.rs:2123-2239` establish those actual sources. The mutable
`Table` currently carries only `inner`, so it cannot establish absence of that
context. F376 must supply current readonly context rather than silently treating
missing context as proof that an empty paragraph has no visible list number.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X376, Q-S961-INT-112, regression gate and complete origin/non-origin, numbering, revision, section and refusal scope.
- `docs/hld/03-architecture.md:995-1019`, checked table content ownership and operation-specific paragraph handling.
- `docs/hld/04-opc-and-packaging.md:1725-1778`, preserved table/paragraph properties, candidate topology validation and raw XML ownership.
- `docs/hld/10-bindings-spec.md:691-710` and the `Cell.merge` TableGrid publication paragraph around5556, finite span admission, strict omissions, returned cell and section-owning paragraph restrictions.
- `docs/hld/12-testing-strategy.md:5071`, Word document-operation parity controls, physical owners, Native/public consumer distinctions and atomicity.
- `.claude/plans/F-X293-design.md`, approved finite ordinary-property domain, raw border/tab capsules, strict omission policy and explicitly frozen older merge behavior.
- PR448 frozen `.claude/scratch/S96.1-github-intake-20261116-1/PR448-mapping/HANDOVER.md`, `MATRIX.md` and complete Native table patch, read in that order.

PR448 head is `77c101edd5a8394daf9a993aaa0154285cdb7e4d`, base is
`eb980e94c8ae1f8b42612f918482bc627e0141a0` and mapper comparison head is
`30e46b9a0eadc183c99541dacf0127a45b313a0d`. Contributor results are unadopted
historical assertions. Their universal classifier neither proves current
behavior nor authorizes widening span or omission admission.

Preparation pins, SHA-256:

| Input | Identity |
|---|---|
| `crates/rdocx/src/table.rs` | `b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b` |
| `crates/rdocx/src/document.rs` | `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87` |
| `crates/rdocx/src/style.rs` | `b91c02d8dde42e45f1554ea80d71d835ee48e710d1bc82447df8f4e976cb265d` |
| `crates/rdocx/src/html.rs` | `9f18b607b000cc471e96a334771c23c8c8be7fe3a94a6ea94995f92721bde7fe` |
| `crates/rdocx-layout/src/style_resolver.rs` | `db27eadf7f0f037250c35970a7016e693fecd1b5c378a267e916eebff837a7f5` |
| `crates/rdocx-layout/src/table.rs` | `1443a0d1a9e13481d10d6a0fbec83b375379ee8addf5a51148885d982129f94e` |
| `crates/rdocx-oxml/src/paragraph_properties.rs` | `66decbf94c2c02c0d8414dfe55f59041b17efcfb929ffe7b58e772cd61969db8` |
| `crates/rdocx-oxml/src/styles.rs` | `ce49b5053b2751b509ea8bc938bbb5f097119d9c2d4ad91a94d7c0f8d4ec3f9f` |
| `crates/rdocx-oxml/src/numbering.rs`, Q121 source projection | `4b715495161041df7e209927e37728918b68d227a8c1e3ab395c538e2d15d259` |
| `crates/rdocx-oxml/src/shared.rs`, Q121 scalar lexical facts | `bc595eaa9f2eb3675db53bb4cd9f86e6135a3186021f9ec8d4dabcc9a37fdd91` |
| `crates/rdocx-py/src/table.rs` | `6658cf5f18e1cf661c5ba0e795a69386c7bcd363ec7d1f56047a753a24dc65aa` |
| F293 sole plan | `f38cae6d3afcd251a01af038f4fff040015f2b0aef5b0d57092ee7944af88657` |

Re-read and repin actual integrated changes before implementation. These are
preparation identities, not claims that current Source is compiled or fixtures
have been admitted.

## Approach

Repair only merge's paragraph-discard decision. Leave
`lone_merge_paragraph_is_empty`, `ordinary_grid_paragraph_properties`, the span
caller and both strict omission callers unchanged. The existing payload
comparator remains the broader historical comparator. At the merge callsite,
combine it with the existing finite direct-property guard and a current-context
proof. No universal cell classifier, parser framework, renderer dependency,
new public API, crate, module, shipping file, trait, generic or cache.

### Current readonly context on existing handles

Add concrete private readonly fields to the existing mutable `Table`, `Row`
and `Cell` handles, sufficient to borrow the current `CT_Styles` and optional
existing settings `defaultTableStyle` identifier. The selected concrete fields are
`styles: &'a CT_Styles` and `default_table_style: Option<&'a str>`. Keep every
public method signature unchanged. Do not clone a document, styles or numbering
part merely to carry context, and do not add a wrapper that only forwards.
The immutable references share the handle's existing borrow lifetime, so safe
Rust cannot mutate the document's styles while that borrow remains live.

Populate that context from disjoint fields of the actual owning Document in
`edit_story_table:39446-39455`, `table_mut:42644-42648`, `add_table:43056-43066`
and `insert_table:43338-43345`. Preserve the existing source-qualified owner
selection and staging. Forward it through `Table::add_row:1392`,
`Table::row:2445`, `Table::cell:2450`, `Row::cell:2591` and
`Cell::add_table:2952` / `add_table_checked:2999`. A nested table uses its own
current table properties with the same document styles, not the outer table's
style id. A related story table uses its actual document context through
`edit_story_table`, not a fresh default document.

Also update the existing temporary `Cell` construction in Document's local-cell
editing seam at `document.rs:43271` and HTML Importer's existing facade at
`html.rs:3869`. Both already have their real Document owner. Private unit-test
Table literals at `table.rs:3879,3911,3939` receive explicit local test styles.
Repeat a behavioral/literal search for all other constructors at actual Base.
Do not give any public Document path an absent-context fallback that authorizes
discard. If a real existing constructor cannot supply context, its safe
temporary behavior is to retain the paragraph, and contract review must resolve
the path before approval. No invented detached public Table factory.

### Merge-only erasure proof

A concrete private predicate in existing `table.rs`, for example
`fn merge_paragraph_is_discardable(paragraph: &CT_P, table: &CT_Tbl, styles: &CT_Styles, default_table_style: Option<&str>) -> bool`, owns the decision.
It is used only for each selected cell's sole paragraph inside `merge_cells`.
It reads the paragraph and table as they exist at the merge call, after prior
edits through the handle. No creation-time `is_numbered` boolean or cached
paragraph/style decision. The original content remains unmodified.

Discard is allowed only when all of these hold:

1. The existing payload comparator says there is no substantive content.
   Multiple paragraphs, runs, bookmarks, fields, nested tables, raw children
   and other existing nonempty states keep the current substantive path.
2. Direct pPr is absent or accepted by the unchanged finite
   `ordinary_grid_paragraph_properties`. This keeps ordinary direct alignment,
   spacing, indentation, keep/direction and qualified paragraph-mark formatting
   positives. All style ids, numbering fields/capsules, revisions, section
   properties and unproved raw/source-bearing properties retain the paragraph.
3. Current document/default/table paragraph context proves no numbering or
   other semantic/opaque property state that could be erased with this paragraph.
   Require BOTH the finite current typed-property guard and the retained-source
   proof specified below for every selected layer. Typed equality alone never
   proves source opacity absent. Do not resolve a visible label and assume
   absence of a currently rendered glyph is safe.

For context, inspect docDefaults pPr, the current default paragraph style's
complete basedOn chain, and the current table style's complete basedOn chain.
When the table has no explicit style, conservatively inspect both the styles
part's default Table style and a settings defaultTableStyle candidate if present.
This includes the settings candidate as a safety boundary, not a claim that the
current layout resolver applies it. An explicit table style selects its own
chain. Check every conditional table pPr on the selected chain, without
duplicating layout's region evaluator. Numbering in even an unproven-active
region causes retention. An unused style elsewhere in the styles collection
does not cause global retention.

Reuse the existing `style::collect_style_chain:1070-1088` for finite traversal,
but do not treat its truncated result as proof of a complete chain. Verify that
the requested id exists, each declared basedOn link is accounted for, types
match the selected context and the chain terminates without a cycle/missing
base. Ambiguous duplicate defaults, incomplete/unknown selected style context
and opaque selected property layers retain the paragraph without introducing
a new merge error. Preserve all context bytes in the original styles/settings
parts. Do not parse unrelated XML or search every document paragraph.

Any direct or inherited `numId`, including0, `ilvl`, raw numPr attribute/child
capsule or numbering revision prevents discard. Consequently actual visible
numbering cannot be consumed merely because direct `style_id` and `numPr` are
absent. There is no dependency on a resolved numbering definition, counter
state, list formatting, numbering level fallback or an application font. It is
intentionally conservative when numbering is suppressed, unresolved or only
potential through a conditional layer. Explicit styled but unnumbered empty
paragraphs are also retained. These deliberate retained-paragraph differences
must be asserted and described in HLD, not hidden as oracle equivalence.

### Selected retained-source proof, Q-S961-INT-121

The typed parser is NOT a complete source-opacity projection. In particular,
`numbering.rs:1466-1475` passes property namespace context without preserving
arbitrary pPr root attributes, and `paragraph_properties.rs:991-994` projects
justification without preserving arbitrary extra attributes on that child.
Consequently clean right alignment and right alignment with `x:producer` can
have equal typed properties. The proof must read the selected retained bytes,
not infer absence of those bytes from the finite typed helper.

Use a closed local token check in existing Native `table.rs`, for example
`fn merge_context_ppr_source_is_ordinary(raw: &[u8]) -> bool`, with the existing
quick-xml namespace-aware reader. This is an erasure-permission proof for the
finite source forms below, not a new XML admission API, general validator,
schema interpreter or serializer. No lower private helper is made public. A
tokenization, binding, value or shape failure returns false and retains the
paragraph, without changing public merge errors. Inspect only the current
selected layers, never every style, document paragraph or package member.

| Selected layer | Exact retained owner and physical selection | No-source/current-projection disposition |
|---|---|---|
| Default paragraph or selected table basedOn member | That current `CT_Style::modeled_xml` vector's rank20 entries, each physical record in order. Capture is namespace-closed at `styles.rs:433-444`. Require exactly one qualified Word pPr record when any rank20 record exists. A foreign/non-pPr rank20 record, two qualified occurrences, malformed record or unresolved binding is unproved and retains | Zero rank20 records permits the current typed finite guard. Do not fabricate retained source by serializing the typed pPr. A retained record is checked even if current `style.ppr` has been cleared |
| Document defaults | Current `CT_DocDefaults::source_xml`, the whole captured wrapper at `styles.rs:696-710`. Read the qualified `docDefaults/pPrDefault/pPr` DIRECT-child path. At most one pPrDefault and one pPr are permitted. Empty/absent pPrDefault or pPr is an ordinary absence only with the wrapper checks below | `source_xml=None` uses the current typed pPr guard. With source present, inspect it even when current defaults.ppr is None. Missing/malformed/ambiguous source is not equivalent to None |
| Each selected table conditional layer | That current `CT_TblStylePr::raw_xml`, alongside `paragraph_properties`, `region` and `extra_attributes`. Parse only the qualified tblStylePr root and its DIRECT pPr child, whose projection is at `styles.rs:2253-2259`. At most one qualified pPr. All selected regions are checked independently in physical vector order | Empty raw_xml is the existing authored no-source case only when the current region is recognized and there is no extra-attribute ambiguity. Nonempty raw_xml must pass the wrapper and pPr proof even if current paragraph_properties is None. Unknown region or source retains |

Selected style `extra_xml` rank20 or another preserved pPr lookalike cannot be
treated as an absence of the property owner. Such ambiguous selected source
retains, rather than using the no-rank20 fast case. The source check never
copies the style writer's last-occurrence choice to
authorize discarding other physical occurrences. `CT_Style::style_property_bytes`
at `styles.rs:192-242` selects the last qualified source for typed editing but
can retain earlier duplicates. Duplicate pPr owners or duplicate modeled
property children therefore cause retention, including two ordinary-looking
duplicates whose typed projection equals one clean child. Do not deduplicate,
normalize, choose a convenient occurrence or patch source in this proof.

All accepted roots must resolve to the existing qualified Word namespace from
their actual captured namespace declarations. Do not prebind lexical `w`, use
local-name identity or borrow a different style's bindings. Namespace-only
declarations, including aliases and unused declarations, are permitted and are
not opaque semantic attributes. Arbitrary non-namespace attributes on pPr,
pPrDefault or docDefaults retain. A conditional tblStylePr root permits only
namespace declarations and its single qualified Word type attribute, whose
value must name a recognized TableStyleRegion. Current recognized region edits
do not establish raw equality and do not waive checking its original source.
An unknown/foreign root, shadowed child or attribute namespace, unbound prefix,
duplicate expanded attribute name, invalid entity/value, extra root, DTD,
comment, PI or non-whitespace text is outside the proof and retains. Allow
ordinary ASCII indentation whitespace between qualified children.

For defaults, the qualified rPrDefault sibling is a different grammar and is
not a second pPrDefault or a source of numbering pPr. Preserve it unchanged and
do not search descendants through it. For a conditional wrapper, its qualified
rPr, tblPr, trPr and tcPr siblings are likewise outside this pPr proof and stay
unchanged. An unknown direct wrapper child retains rather than being skipped
as an invented transparent ancestor. A pPr hidden inside another sibling is
never selected as the wrapper's direct paragraph layer. This proof grants no
authority over those other source owners or their existing admission policy.

The accepted sourced pPr subset is deliberately finite:

| Qualified child | Permitted payload and attributes, in addition to namespace declarations |
|---|---|
| jc | Empty payload, exactly one qualified Word val accepted by existing ST_Jc::from_str, including its current Kashida/justify aliases |
| keepNext, keepLines, pageBreakBefore, widowControl, suppressAutoHyphens, kinsoku, wordWrap, overflowPunct, topLinePunct, autoSpaceDE, autoSpaceDN, snapToGrid, bidi, suppressLineNumbers, adjustRightInd, contextualSpacing, mirrorIndents, suppressOverlap | Empty payload. No attribute or one qualified Word val with the current ordinary on/off lexical forms: empty, true, false, 1, 0, on, off |
| spacing | Empty payload. Only qualified Word before, after, line, lineRule, beforeAutospacing and afterAutospacing, each at most once. Twip integers must be representable by the existing typed field without fallback or overflow. lineRule is auto, exact or atLeast. Autospacing uses the listed on/off forms |
| ind | Empty payload. Only qualified Word left, right, start, end, firstLine and hanging, each at most once and representable by the corresponding existing signed twip field without fallback or overflow. Character-unit or other attributes are outside this proof |
| rPr | Namespace-only root attributes and zero/one occurrences of the boolean leaves b, bCs, i, iCs, caps, smallCaps, strike, dstrike, vanish, webHidden, rtl, cs, noProof, snapToGrid, outline, shadow, emboss and imprint. Each leaf has the same empty-payload/on-off attribute rule above |

Empty pPr is ordinary under these rules. Every other child or attribute is
unproved and retains, including numPr, pStyle, semantic revisions, sectPr,
opaque producer attributes on an otherwise modeled child and unsupported
ordinary source composites. The latter retention is an explicit conservative
boundary for IMPORTED CONTEXT source, not a restriction of the unchanged F293
direct typed ordinary helper. Clean context sources using the listed ordinary
forms, including the original F293 right-alignment and combined ordinary
same-source controls, must continue to permit removal when the actual current
typed projection also passes the unchanged finite guard. Source grammar
acceptance alone does not authorize removal. Authored contexts with no retained
source still use the complete existing typed finite guard.

Require the existing Word pPr/rPr schema order for the accepted finite children,
using the corresponding ordering already defined by their lower writers.
This is a closed subset check, not validation of other property grammars.
Reject repeated qualified pPr children, including aliases for the same expanded
name, even when both project to the same value. Attribute checks similarly use
expanded namespace identity and explicit attribute membership, not only the
typed projection or lexical prefix. Use both Start and Empty event forms with
the same finite source grammar. Current typed eligibility is a separate
conjunct. For example, the existing parser retains Started jc as a raw
revision_xml capsule instead of typed jc, so that current projection retains
the paragraph even when its source-only grammar is ordinary. Genuine Empty
and Start/End pPr-root default projections, Empty-jc and supported combined
ordinary positives remain required. A normally closed leaf containing children
or text does not become ordinary merely because its typed field was read successfully.
No new numeric conversion, rounding or fallback rule is introduced by the
proof. Representational uncertainty retains instead of returning a merge error.

Current typed facts and retained source are independent conjuncts. Source
ordinary/right plus current ordinary/left remains eligible, subject to all
other layers, without claiming their byte equality. Source ordinary plus
current numbering, style, revision or section state retains. Source opaque or
semantic plus current cleared/ordinary state ALSO retains conservatively,
because the historical source can still be preserved by the existing writer.
Do not reinterpret stale raw bytes as the current typed value or claim that
clearing a typed field erased its capsule. Removal eligibility can be proved
again when the real current owner has no retained capsule or has independently
ordinary retained bytes, not by adding a capsule-reset API here.

No property writer, source producer, model replacement, source-counter credit
or whole-style serialization is invoked to establish this proof. The actual
bounded token-reading cost is real merge work. This closed dual gate replaces
the earlier unsupported claim that typed finiteness alone captured all opacity.
Actual fixture/type/behavior qualification is still due under LOCAL, and the
chosen contract requires independent pass2 before approval.

### Retained content and operation boundaries

Keep the current row-major content concatenation and all-lone-empty top-left
fallback. With the refined predicate, semantic paragraphs enter `content`
unchanged, including their properties and raw XML. Preserve exact order and
multiplicity. Vertical continuation cells still receive their required empty
paragraphs under the existing merge contract. Do not transfer paragraph
properties to another paragraph, flatten revision history, synthesize new list
ids, normalize source capsules or strip section state to obtain publication.

Native checked table merge preserves a section-bearing paragraph in its content
result when existing table topology/metadata guards admit it. It does not claim
that arbitrary imported section placement is schema-valid. Python's actual
story-table publication path retains its existing section-owning fragment
refusal before publication. Native table-level retention and that public
refusal are separate required outcomes. Do not bypass or relocate the existing
section guard to make the binding test agree with Native success.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Merge discard | `Table::merge_cells`, Native `table.rs:1490-1603` | New private merge-only proof uses unchanged payload/finite-property helpers and current borrowed context | Origin/non-origin, across/down, all-empty/mixed, saved/reopened paragraphs |
| Direct body/native table construction | Document `table_mut`, `add_table`, `insert_table`, local-cell seam | Real current styles/default candidates on existing handles, original COW and invalidation | Public Native edit, held borrow's current pPr/table style, fresh/reopened output |
| Nested mutable construction | Table->Row/Cell and Cell nested-table methods | Forward context without substituting outer table style | Both access routes, two nested levels, current inner style and unchanged neighbors |
| Related/story table edit | `Document::edit_story_table` | Current owning Document styles, existing qualified location and `replace_story_content` | Actual header/footer/nested owner, selected result versus unrelated body table |
| Python merge | `PyCell::merge`, `rdocx-py/src/table.rs:2352-2425` | Same physical owner checks, staged Native merge, section refusal, TableGrid prepared returned owner | Held/fresh selected and unrelated owners, returned cell, bytes/refusal, save/reopen |
| Span admission | `set_cell_grid_span_checked:2250`, `cell_is_discardable_for_grid_edit(cell,true):1012` | Existing F293 finite domain and broader payload comparator unchanged, no new context gate for span | Original positive/refusal/same-count suite unchanged |
| Omission admission | `set_row_grid_omissions:2155`, both `false` callers | Strict default paragraph and width-only metadata, unchanged errors | Leading and trailing positives/refusals/partial-candidate atomicity |
| Other helper/serialization users | Search shows old payload comparator's only production users are merge and the span helper | Leave comparator body unchanged. Existing row-boundary helpers retain F375 ownership. Lower paragraph writer retains schema/raw carriers | Existing merge/split/issue432 regressions, qualified retained pPr and raw bytes |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Native API | `pub fn merge_cells(&mut self, from: (usize,usize), to: (usize,usize)) -> Result<(usize,usize)>`. Endpoints are physical zero-based row/cell coordinates. Reverse endpoints select the same rectangle. Success returns top-left physical cell. Same-cell request returns that coordinate after current topology/bounds checks | Pinned `table.rs:1490-1517` | A1, A2, A7 |
| Content choice | Ordinary-only unnumbered empty placeholders remain removable. Semantic, explicit styled, potential inherited numbered and opaque paragraphs survive with exact properties. Retain `numId0` and unresolved ids conservatively | Current models `paragraph_properties.rs:309-454`, finite helper `table.rs:902-1010`, style/layout sources above | A1-A5, real Base/fixed due |
| Numeric state | No new units, rounding or scalar extraction. Existing checked i32 twip width sum and u32 span conversion remain. Numbering ids/levels are retained metadata, not a new list counter or displayed-label calculation | `table.rs:1565-1582`, `Document::apply_effective_numbering:48445` | Overflow/first-error controls A7 |
| Python API | `Cell.merge(self, other: Cell) -> Cell`, stub `_rdocx.pyi:2089`. No optional arguments. Other Document gives ValueError, different physical table gives ValueError, stale handles retain current failure. Same cell returns the original Python object after current ownership checks. Native Other errors map to existing RdocxError | `rdocx-py/src/table.rs:2352-2425`, `src/lib.rs:117-133` | A6, A7 |
| Python publication | Clone staging, native story-table edit, returned-owner preparation before commit, TableGrid revision then install. Successful affected table topology owners retire under existing rules, unrelated owners retain their established scopes. Refusal changes neither bytes nor live revisions/owners | Binding `2383-2425`, Native `edit_story_table:39446-39455` | Actual held/fresh/returned owner tests A6 |
| Section ownership | Native table content retains sectPr. Actual Python path reaches `replace_story_content:38273` and `reject_section_owning_content_fragment:16807-16825`, which refuses retained section-owning fragments with the existing message | Pinned Native and binding routes | A3, A6. This is not a new successful Python section merge |
| XML | Retained `w:p/w:pPr` and `w:rPr` keep schema-final pPrChange, revision markers, numPr children, sectPr and opaque/source-bearing siblings in existing writer order. Unknown raw XML and namespace aliases retain their qualified identity. Merge moves whole original paragraph payload, not its pPr alone | Lower pPr parser/writer and existing content concatenation | A1, A3, A5, final schema/application rider |

Preserve first-error ordering: current table control/hMerge/topology checks,
endpoint rows/cells, same-cell return, rectangle boundary selection,
opaque cell/cell-property/border and existing vMerge ownership checks, candidate
content preparation, checked width/span, final topology, assignment. Retention
classification adds no error. Do not add style/numbering validation errors or
move pre-existing guards. Python retains document/owner/table checks before
its candidate Native edit, then section/publication failures before revision
commit. Obtaining `Document::table_mut` already invalidates layout, and Native
table atomicity does not promise rollback of that earlier access effect.

## Dependency readiness

Registered dependency is **none**. F293 remains **in-progress** in authoritative
`BACKLOG.md:875` and `CURRENT_SPRINT.md:33`, with an approved finite contract
present in current Source. Preserve it without inventing completion or adding a
reverse dependency. F375 independently owns row boundary rebasing and is pending.
F374/F378 own import closure, not this merge repair. No existing owner silently
absorbs F376. Reconcile concurrent table/document/HTML constructors and approved
plan revisions before claim. A plan approval would not itself grant Source or
compiler execution or mark any provider complete.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Lone pPr-only tracked insertion/deletion mark, pPrChange, typed/raw numbering revision, semantic numPr, origin or non-origin, mixed with Total | Paragraph remains once in row-major content, properties/raw identity exact, Total unchanged. Old source must actually lose it in discriminating rows | Native, actual Python where admitted | `checked_merge_retains_semantic_empty_paragraphs` | Schema/Word and installed binding union |
| A2 | All selected cells content-empty, semantic paragraph in non-origin, across/down, forward/reverse endpoints, ordinary-only counterpart | All semantic paragraphs remain, ordinary empty placeholders may drop. Ordinary-only all-empty merge still keeps original top-left content exactly. Returned coordinate and continuation structure unchanged | Native, Python | Same test, all-empty cases and existing issue432 | Full topology/hash qualification |
| A3 | Direct sectPr or paragraph-mark/property/source-capsule semantic/opaque state, qualified aliases and locally rebound lookalikes | Native preserves admitted content and exact source state. Python actual section-owning route refuses atomically with unchanged old first error. Unsupported placement is not newly made valid | Native table and public Python | `checked_merge_retains_section_and_opaque_paragraphs`, binding section case | Actual schema/application qualification stays separate |
| A4 | No direct style_id/numPr, numbered docDefaults or numbered default paragraph style via basedOn, explicit style, suppressed numId0, unresolved id, table base/default/conditional pPr numbering | No potentially numbered paragraph disappears. Unused numbered style outside selected context does not globally retain every blank. Ordinary default/table style without semantic/opaque pPr keeps existing empty-removal positive | Native public Document and Python | `checked_merge_observes_current_numbering_context` | Installed/default-style and final union |
| A5 | Acquire mutable handles, change current paragraph pPr/table style, then merge. Direct cell, Row.cell, nested add_table/add_table_checked, direct/related edit_story_table, local-cell and HTML constructor paths | Every constructor carries real context. Current edit determines retention, not a stale bool. Selected inner table uses its own style, actual document defaults, exact retained neighbors and saved/reopened properties | All named constructor seams, public paths where exposed | Same context test plus existing integration entrypoint and installed Python case | Scope/resource and SemVer riders |
| A6 | Actual `cell.merge(other)` direct/nested/header table, semantic success, same-cell, different document/table, stale owner and section refusal | Returned owner, TableGrid revision and held/fresh staleness/survival match existing contract. Refusals retain bytes and all pre-call live owner state. No blanket Native/Python success equality for sections | Installed public Python | `test_checked_merge_retains_semantic_paragraphs_and_owners` | Installed Python3.9/3.12 and typing union |
| A7 | hMerge/control/vMerge/opaque cell metadata, malformed rectangle or topology, overflow, ordinary-only placeholder and original finite span/strict omission fixtures | Exact old first errors and full candidate atomicity, unchanged width/span/formatting. No widened consumption or unrelated merge admission. F293 ordinary right-alignment and combined-property merge/span controls remain green | Native and Python existing operations | Existing checked topology/issue432/F293 tests plus atomic merge case | Full verify/hash49/final riders |
| A8 | Equal typed properties from clean source versus opaque pPr root/ordinary jc child attributes, each selected defaults/paragraph-base/table-base/conditional layer. Namespace-only aliases, duplicate physical owners and current edits after import | Clean finite source plus clean current properties permits ordinary removal. Opaque, duplicate, foreign/unbound or unsupported source retains even with equal typed projection. Current numbering/revision changes retain despite clean old source. Ordinary-to-ordinary edit remains eligible without rewriting source, while opaque-to-ordinary clear conservatively retains | Native merge context provider, public Document and installed Python cases | Extend `checked_merge_observes_current_numbering_context` and the named installed context aggregate, no new carrier | Required LOCAL discriminator, final schema/application debt retained |

PR448 MATRIX C11-C15 and C25 map to A1/A3/A4. C16/C17 remain A7 constraints.
C1-C10 and C24 are partitioned by actual operation and finite domain, not
adopted as 75 identical outcomes. C18-C23 remain F375. C27 maps to A6 and the
existing public API. F376 does not close the other PR/Issue446 owners or adopt
the donor's broader cell metadata/omission/numbering consumption.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Semantic origin plus substantive neighbor, semantic non-origin in all-empty rectangle, both orientations | Both are actual old-loss candidates. Exact paragraph multiplicity and complete pPr/raw bytes, not just text, survive fixed output | Keeping only top-left pPr, checking only all-empty merges, text-only assertions |
| T2 | Each typed revision family plus foreign/raw capsule and ordinary bold/right-alignment/spacing counterpart | Semantic retained, ordinary-only empties still consumed under clean unnumbered context | Donor's short blacklist, treating all pPr as substantive, stripping all properties |
| T3 | Explicit numPr and style inheritance, absent pPr under numbered Normal/docDefaults, basedOn chain, positive numId0/unresolved retention | Current context retains paragraphs even with no direct metadata. Unknown numbering resolution never authorizes loss | Direct num_id/style_id-only guard, default-style omission, definition-resolution precondition |
| T4 | Explicit and default table styles, base and conditional pPr numbering, row/cell selectors, unrelated numbered style | Potential selected conditional numbering retains conservatively. Unrelated style does not affect clean ordinary merge | Ignoring table context, scanning all styles globally, using outer table style for nested table |
| T5 | Change pPr/table style through same handle before merge, then acquire fresh document/style handles and edit defaults before next merge | Operation-time current facts determine result, borrowed context never becomes a stored derived flag | Creation-time numbered boolean, stale context cache, original-Document context used for staged candidate |
| T6 | Qualified sectPr retained in Native and actual Python story publication, unrelated ordinary merge positive | Native content proof and Python exact atomic refusal are distinct observations, no new schema placement claim | Dropping sectPr to evade binding guard, bypassing section guard, expecting Python success by Native analogy |
| T7 | Direct/Row.cell/nested/related construction, same physical indexes in different tables, held/fresh neighbors | Actual current owner context and existing live scopes remain, independent of numeric ordinal coincidence | Fallback default styles, dropped context on one constructor, unrelated owner retirement |
| T8 | Multi-paragraph, whitespace, empty formatted run, bookmark/field/nested table, rejected cell metadata and partial rectangle | Existing substantive content and first errors unchanged, complete failure bytes/model preserved | New universal emptiness, premature publication, checking only output text |
| T9 | Freeze a clean namespace-only `<q:pPr><q:jc q:val='right'/></q:pPr>` source and paired pPr-root or jc-child `x:producer='kept'` source. Repeat on docDefaults, default paragraph/base, selected table/base and conditional pPr owners | First qualify equal typed pPr projections and unequal retained raw payloads, then clean source permits ordinary removal while opaque source retains the selected paragraph. Retained style/default source bytes stay exact in all outputs | Typed equality as opacity proof, rejecting all sourced properties, checking only child names |
| T10 | One/two physical pPr owners, one/two jc children, aliased expanded duplicates and ordinary XML-whitespace/namespace aliases. Both Start/End and Empty forms, shadowed/unbound and foreign lookalikes | A single source-ordinary owner with a qualifying current typed projection is positive. Started jc retained as raw by the existing parser is an explicit retention case. Any duplicate or namespace/source ambiguity retains without changing merge errors. The actual full selected occurrence count is checked, not last typed value | Selecting a convenient duplicate, lexical prefix/local-name checks, stale or borrowed namespace context |
| T11 | Import clean ordinary source, change current typed jc right-to-left, then add current numbering/revision. Separately clear typed properties while retained source has opaque or semantic state, and select a clean different style | Ordinary edit stays eligible with unchanged retained source, semantic current edit retains, source opacity remains a conservative retention gate after clear. An unselected opaque style does not globally affect a clean selected layer | Stale original source overriding current facts, regenerated typed bytes replacing the real source, global style scan |

T9's actual frozen sources explicitly declare q as the Word namespace and x as
the producer namespace. The displayed short element names are not permission
to construct an unbound-prefix positive. The opaque-pair assertion compares
both the current typed projection and the exact original retained bytes before
merge, and repeats after the selected imported-source edit. Successful clean
fixtures must include namespace-only wrappers for every source owner in the
selection table, not only an authored no-source object.

Use risk-based combinations rather than a Cartesian product. Layered numbering
fixtures must be saved/reopened and qualify effective numbering through the
existing public Document property/numbering observations before the old merge.
For table styles, inspect the actual selected/default base and conditional pPr
and the existing layout resolver's relevant path. Structure plus the retained
original paragraph proves absence of destructive removal. Do not call that
an observed Word-rendered numeral. Source fixtures containing only an explicit
numPr cannot discharge the absent-direct-property default-style case.

## Rejected alternatives

- A direct style_id/numPr guard alone. It misses default paragraph, docDefaults and table-style numbering.
- Change the shared broader comparator or finite span helper. F293 and strict omissions have separately approved operation-specific policies.
- Copy the PR448 blacklist/universal classifier. It omits visible numbering and unproved properties while broadening cell consumption.
- Always retain every empty paragraph. It breaks the required ordinary-formatting-only merge positives and historical all-empty behavior.
- Ask layout to compute exact visible numbering or duplicate its region evaluator. Retaining potential semantic state suffices without new dependencies, publication surfaces or a second renderer.
- Cache numbered state at handle creation or materialize styles into every paragraph. Later pPr/table edits can change it, and materialization rewrites unrelated source.
- Bypass Python section refusal or strip sectPr to publish. The actual public ownership contract remains binding.
- Add public context parameters, a new merge API, a wrapper framework or new shipping module/file. Existing private fields and concrete helper seams suffice.

## Test plan

The one test gate is **regression**. Use existing Native `table.rs` test module,
existing `crates/rdocx/tests/integration_test.rs` and existing
`crates/rdocx-py/tests/test_core.py`. No new test file/binary. Reuse existing
formatting-table coverage if that carrier owns the selected binding case.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Actual implementation Base | regression | New semantic and current-numbering-context tests with tests-only changes, including absent pPr under numbered defaults | Successful setup and actual old semantic paragraph loss. Compile, schema/setup or section refusal is not RED |
| Local fixed | regression | `cargo test -p rdocx --lib checked_merge_` and bounded existing issue432/checked topology/F293 filters | A1-A5/A7, explicit paragraph/raw values, context and ordinary positives |
| Local fixed | regression | Existing integration entrypoint's physical table/context roundtrip and atomicity controls | Real Document constructor seams, selected owner, same-input save/reopen and full failure atomicity |
| Local installed binding | regression | `pytest crates/rdocx-py/tests/test_core.py -k checked_merge_retains_semantic_paragraphs_and_owners` under actual installed artifact | A6, public Cell.merge, real returned/held/fresh state, current section refusal. Retain exact interpreter and extension identities |
| Local mutants | regression | Sequential compiled Source-restored semantic variants with named assertions | Drop merge-only pPr guard, ignore default paragraph/docDefaults, omit table/default/conditional context, omit one handle propagation, cache stale decision, strip section/revision state, retain every ordinary empty paragraph |
| Scoped completion | workflow | `/verify --scoped F-X376`, earned fmt/clippy/prose/adapters and policy at actual status changes | Approved contract/HLD, Source checks, unique local evidence, independent microscope until0D0S0N |
| Final integrated sprint | qualification | SDK3.0.1 Office2019/2021 MaxErrors0 and Word16.115 session union, installed Python3.9/3.12/typing, `/verify --full` | Actual final schema/application/runtime outcomes, not claimed by local XML reopen |
| Final integrated sprint | qualification | Hash49/seven samples, Source/Field/resource riders, F286 final NativeAll/PythonAll/RSS/timing, hosted CI at authorized final gate, three-host SemVer/F321 | Exact integrated source/build/artifact and full sprint acceptance |

Later Cargo uses prescribed Rust1.97.1, `--locked --offline --jobs 2`,
`RUST_MIN_STACK=8388608`, exclusive per-tree target and bounded background logs.
No execution is authorized by this draft. Recheck all active compiler/Source
leases before start. Test actual fixed controls, compile each meaningful mutant,
require semantic assertion failure and restore exact Source. Do not count an
equivalent edit, missing fixture, type error or unsupported mutant as a kill.

All Base/fixed cases, fixture grammar, Rust borrowing/private-field propagation,
installed behavior and mutations are uncompiled/unexecuted for F376. Existing
F293 observations remain historical and cannot establish this new repair.
Imported default/table source-capsule cases and ordinary same-source positives
are required actual outcomes under the chosen dual-gate contract, not waived
because the conservative design is plausible. Independent contract pass2 must
assess that exact finite source rule before approval. No design-stage execution
or source-model opacity proof from typed equality is claimed.

## HLD impact

- `docs/hld/03-architecture.md`: merge-only semantic erasure proof, concrete borrowed style context and unchanged operation-specific span/omission policies.
- `docs/hld/04-opc-and-packaging.md`: retention of original semantic/opaque paragraphs and current default/table numbering context, without materializing inherited formatting.
- `docs/hld/10-bindings-spec.md`: revised merge behavior and conservative style/potential-numbering retention, unchanged signatures/TableGrid ownership and actual section-owning refusal. Remove only the obsolete claim that all broader properties-only merge behavior remains frozen.
- `docs/hld/12-testing-strategy.md`: actual default/table-numbering, origin/non-origin, Native/public refusal, current-handle and Base/fixed discrimination, with final riders retained.
- `docs/hld/14-development-backlog.md`: align F376 current intent with the approved bounded context/retention contract, no change history or premature completion.

Implement exactly these HLD intent changes before verification/completion. This
draft changes none of those files or the F293 approved plan.

## Risk routing

| Matched trigger | Reading applied | Added checks |
|---|---|---|
| Shared semantic rule/multiple consumers | Differential-testing composition rules, actual constructor and caller map | Current Native/public Python same-input, direct/nested/related physical owner, held/fresh and reopen observations |
| Compatibility/ordering/empty collection | Design closure, F293 plan, PR448 mapping, current merge implementation | Explicit conservative deviations, all-empty/origin/non-origin/multi-paragraph controls, preserved first errors and atomicity |
| Parser/serializer effects and XML relocation | HLD04 preservation, HLD06 raw-slot/schema-sequence rule, lower pPr source model | Qualified semantic/raw pPr preservation and exact owned placement, final schema/Word rider. No parser allowance added |
| Cached/projection context risk | Design current-fact publisher discipline | No cache, actual current pPr/table/style/default publishers and all context constructors, same-handle discriminator |
| PyO3/public behavioral change | HLD10 actual Cell.merge/section ownership | Existing error and returned-owner policy, installed runtime/typing and final WASM/SemVer union, preserve workspace binding-test exclusions |
| Contributed PR acceptance | Design acceptance mapping and frozen PR448 packet | All semantic rows mapped separately, donor broader classifier rejected, contributor results not adopted |

No dependency edge, unit conversion, font, feature flag or layout implementation
change. The mutable handles gain private context fields, so compile every actual
constructor and include their Rust public-type/auto-trait compatibility in
normal SemVer review. No new performance budget or additional Source allowance
is invented. Current-context traversal is real merge work, not exempted work.

## Hash harness

Expected unchanged for the frozen **49 entries** and seven sample outputs.
New targeted fixtures must demonstrate the intended semantic delta separately.
Never re-record baselines. An unexpected delta blocks completion until explained
and independently reviewed. Deterministic pixel/archive and final risk gates
remain separate integrated obligations.

## Implementation checklist

- [x] Full independent contract pass, including default/table context and imported source-capsule proof, then approval before claim.
- [x] Reconfirm current Base, authoritative statuses, F293 constraints and concurrent table/document/HTML changes. Acknowledge applicable revisions.
- [x] Establish actual tests-only Base RED for direct semantic loss and absent-direct-property default numbering, with ordinary positives qualified.
- [x] Add concrete readonly context to all existing mutable handle constructors, no cached flags or styles cloning. Compile all actual paths.
- [x] Apply merge-only predicate, preserving comparator, finite helper, span/omission admission, first errors and publication seams.
- [x] Prove Native/public Python current context, returned/held/fresh ownership, section refusal, complete retained pPr/raw values and same-source ordinary positives.
- [x] Complete meaningful compiled mutants, exact restoration, scoped HLD/prose/drift/checks and independent microscope until0D0S0N.
- [ ] Prepare/integrate only through workflow, retain final full/schema/Word/runtime/resource/hash/CI/SemVer/F286 obligations as pending.

## Contract closure

All registered merge directions and semantic families have exact existing APIs,
consumer seams and A-IDs. The no-direct-style default-numbering case is part of
the contract, not excluded by Table's current lack of context. Proposed private
context propagates real document styles to nested/related tables and is read
against the current paragraph/table during merge. Conservative potential-state
retention avoids exact list rendering/numbering resolution, and preserves the
required ordinary clean-context positive domain. Native table retention versus
Python section refusal is explicit. Unknown context never authorizes discard.

This author closure is not independent approval, implementation readiness or
runtime evidence. The chosen imported-context rule is the explicit finite
retained-source/current-projection conjunction above, not a future decision to
be supplied by passing tests. Independent pass2 must assess that exact rule,
complete-chain proof, constructor/lifetime arrangement and ordinary positive
controls. Actual fixture/type/behavior evidence remains LOCAL work. If current
source contradicts the bounded mechanism, revise this sole plan under INT
before Source. Do not narrow visible-numbering acceptance or replace missing
proof with a default false.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-112 | F376 A1-A7, F293 admission boundary, F375 separation | Adopt the smallest merge-only finite-property/current-context retention rule. Retain explicit styles, all numbering metadata and potential default/table numbering conservatively. Propagate concrete readonly context through existing handles. Keep ordinary clean-context positives, no new public API, span/omission change or section-guard bypass | Registered INT-adopted repair scope under standing user ruling. This draft supplies a proposed mechanism and requires independent contract review, not another permission round or self-approval |
| Q-S961-INT-121 | F376 A4/A5/A8 and genuine LOCAL conjunct1, F379 provider consumption | Resolve contract pass1 D1 with the selected physical retained-source/current-projection conjunction, explicit finite source grammar and conservative duplicate/opaque/current-edit outcomes above. Never treat typed equality as source-opacity proof or reject every sourced layer | Adopted same-owner acceptance amendment by Root under standing user ruling. Source mechanism remains unimplemented and this sole plan remains draft until independent pass2 and approval |

No product question is deferred to the absent user. Factual qualification and
independent findings remain binding work for INT under the standing ruling.
Source and sole-plan ownership return frozen after this draft is delivered.


## Context provider consumer reconciliation pending

New registered F379/Q-S961-INT-117 depends on the actual context propagation owned here. It repairs inherited numbering refusal for span and both omissions, which remain unchanged under this merge story. No reverse edge or additional speculative context API is selected. Before approval, make the genuine LOCAL context provider gate and actual callable/context facts explicit in this sole plan, including all current Document/related/nested constructors and operation-time rather than cached paragraph facts. F379 cannot begin from draft context descriptions, a reviewed-only provider or an unperformed final Word gate. The independent F376 contract review and actual provider implementation completion remain required. Original7aca3d73draft is preserved under F376-design-before-Q117.


## Genuine LOCAL context provider contract for F379

F379 depends on actual completed F376 implementation, not a proposed field or reviewed-only status. The concrete internal provider is the current owning CT_Styles borrow and optional existing settings defaultTableStyle borrow on the existing Table, Row and Cell handles. Current Document fields are Arc<CT_Styles> and Option<Arc<CT_Settings>> at document.rs8439/8464. No public context API, cached Boolean, numbering-definition resolver or new role is selected. F379 may use those real current inputs at its own consuming boundary after this provider is completed. It must not reuse merge's operation-specific discard rule for span or omission.

The genuine LOCAL gate is the conjunction of the following actual observations at the fixed implementation Source. Freeze exact fixtures and selectors before execution, require positive test membership and preserve all Base/fixed, artifact, profile, log and wait provenance. No unexecuted oracle can satisfy a conjunct.

1. The complete Native aggregates named in this plan, checked_merge_retains_semantic_empty_paragraphs, checked_merge_retains_section_and_opaque_paragraphs and checked_merge_observes_current_numbering_context, actually pass. The context aggregate must prove absent direct properties with numbered docDefaults, default paragraph basedOn, selected/default/conditional table pPr, explicit cancellation/unresolved retention and clean ordinary unnumbered controls. It must inspect current paragraph/table facts after same-handle edits, rather than only constructor flags. A8/T9-T11 are conjunctive: qualify equal typed projections with distinct opaque root/modeled-child source attributes, clean namespace-only sourced positives for every selected layer, duplicate physical owners and current edits after import. Typed equality, authored no-source positives or one source family cannot replace those imported-source cases.
2. One new function checked_merge_context_preserves_physical_owner_and_atomicity in the EXISTING integration_test entrypoint qualifies actual Document table_mut/add/insert, Table to Row/Cell to nested Table, related edit_story_table and the local-cell/HTML context construction seams. Cover both nested constructors, the selected inner table's own style, source/default changes before a fresh operation, exact preserved neighbors and refusal state. Direct wrappers or mocked context do not discharge a real public constructor. Type/privacy/borrowing and public mutable-handle auto-traits must remain valid under affected scoped native and binding checks.
3. The actual installed Python function test_checked_merge_retains_semantic_paragraphs_and_owners passes against the new extension. It exercises the real Cell.merge direct/nested/related routes, returned and held/fresh owner behavior, clean ordinary positive and existing section-owning atomic refusal. Retain exact interpreter/extension identities. No whole PythonAll or Word campaign runs here.
4. Consume the bounded existing issue432/topology and F293 finite/direct positive and strict omission controls named by actual positive membership. Their current inherited-numbering grid loss remains explicitly owned by F379 and is not relabelled repaired here. The new constructor context must not widen span/omission policy or change their historical direct-property errors. Complete meaningful compiled context/retention mutants with exact restored Source, earned scoped checks and every HLD impact item, then obtain actual independent implementation microscope0defects/0smells/0nitpicks.
5. Prepare and integrate normally, authenticate applicable worker evidence and resolve any actual semantic reconciliation. Only an integrated source ancestor with this explicitly approved gate actually passed can qualify the normal provider-prefix completed/done transition for F379. The plan remains approved, final delivery ledgers stay unwritten and all named final riders stay pending until final acceptance. A missing local installed case, constructor or context discriminator blocks this provider checkpoint.

This gate is prospective and part of this draft, not a pass, provider completion or Source grant. Full NativeAll/PythonAll, SDK/Word16.115, Source/Field/resource and original performance, immutable49hash/seven samples, WASM/typing/three-host SemVer/F321, hosted CI, F286 quiet final-source RSS/timing, full verify/review and delivery remain due. The independent contract pass must assess this exact provider gate and original projection/chain/ordinary-positive questions before approval. No reverse dependency on F379 is introduced.

## Q-S961-INT-121 revision evidence

This normal design remediation reads and addresses the full independent
`.claude/reviews/F-X376-contract-pass-1.md`, SHA-256
`4c943b79d12b35c853c95c9679100ca8a123c7a73b6b967bad2c4a5989934ff3`,
1defect/0smells/0nitpicks. Pre-revision sole-plan SHA-256 is
`ab208aa036bc57cfb0499010ccb871ab4281234df6a329e1a4b99c24fbd7ca2f`.
The defect's source observations are accepted, rather than asserting the typed
model carries arbitrary property-root or modeled-child attributes.
The two additional lower input pins above record the source projection and
existing ST_Jc/on-off lexical facts actually read for this revision. They are
read-only design inputs, not new lower implementation scope.

Only this plan changes. D1's proposed contract closure is physical-source
selection, the closed namespace/attribute/occurrence grammar, current-and-source
conjuncts and A8/T9-T11 LOCAL discrimination. F293 helper, grid/omission behavior,
F375 scope, F379 provider edge and the genuine LOCAL conjunction remain intact.
No code, tests, Source proof execution or actual result is supplied. Status
remains draft and independent contract pass2 by another actual agent is due.


## INT approval after independent contract2

INT approves this contract and its explicit genuine LOCAL provider gate after actual independent contract2 reports0defects/0smells/0nitpicks on reviewed planb0b00a49. The report is .claude/reviews/F-X376-contract-pass-2.md, SHA9b7c662086ad732353ee4e5ed00bc135390567bfcc26853931a8421f6ded1b0b. Q112 and Q121 recommendations are adopted under the standing user ruling. Earlier draft/revision statements above describe preparation-time evidence, not a remaining design decision. No implementation, fixture admission, Source/type/runtime result, LOCAL pass, F379 dependency completion or final acceptance follows approval. All named gates and debt remain binding. Claim and actual Source work must follow the normal workflow and exclusive leases.

## Current integrated claim reconciliation

Before claim, INT reauthenticated all twelve preparation inputs. Ten remain exact. Current Native table.rs is d672a1dd7891fd31fad3625817e536b635c115ded55c339c68456df672eb7ca9 from integrated F375 d0b7eb56. Preserve its row-boundary insertion/removal helpers and direction-specific marker semantics. Current Native document.rs is ff641cb63d52b46ab2fcd6b826eae852555da015ded48fe91856e13c0725c9b1 from integrated F382 8a891ef0. Its F382 delta adds the existing test aggregate and fixtures, leaving the owning mutable-table constructor production paths unchanged. Preserve those tests and the current Python test_core namespace cases. The source diff and actual Base must still be acknowledged by the implementing owner before edits.

Both earlier implementations remain reviewed with final sprint debt, not newly completed prerequisites. F376 has no formal dependency and introduces none through these source pins. F386 owns comparison/revision and the distinct parity/CLI carriers, while F376 owns its approved table/document/HTML and test_core carriers. Shared HLD edits stay in the specific table-merge sections and retain neighboring comparison and namespace intent. Normal tests-only Base qualification precedes the merge-only context/retention repair. The genuine LOCAL provider gate for F379, all current-source/retained-source conjuncts, ordinary positives, installed ownership/refusal checks and final riders remain binding. This reconciliation changes no product contract or grants historical runtime credit.

## Q-S961-INT-838, qualify merge fixtures against one real input history

Register under S96.1 F-X376. First tests-only Base CHECK passes and three actual tests expose genuine admitted semantic-origin/mixed, non-origin/all-empty, section/opaque and both absent-direct numbered-default losses. Ordinary controls pass. Five semantic-origin/all-empty survivors fail only full equality after reparse because isolated issue432 paragraph fixtures carry w/m cached bindings while the real document has w/r/mc/wp context. Those cache-only failures are unqualified, not additional semantic RED.

INT inspected f376_merge_pair at table.rs:5122-5182 and expected-content construction at :5206-5215. Adopt one actual whole-document save/reopen BEFORE merge, capture both complete CT_P inputs from that admitted normalized document and derive expected full content from those exact inputs at all three helper callers. Retain full property/raw equality, actual output/reopen equality, topology, ordinary positives and effective numId7/level0/real graph premises. Do not reduce to text or selected fields, fabricate context or alter production. Preserve the initial raw logs and exact classification, then qualify the corrected three-test Base batch before product repair. NextQ839.

## Q-S961-INT-840, remove the unused initial test binding mutability

Register under S96.1 F-X376. Q838 CHECK passes with one own-test unused_mut warning at table.rs:5132. After pre-merge normalization moved the actual merge into the second block, the first construction binding only edits through its existing inner mutable reference. INT adopts removing only that first binding mut, with all fixture, expected-content and numbering assertions unchanged. Preserve the warning log, count no warning as RED and keep production Base-exact until the qualified baseline boundary. The corrected batch has29 genuine admitted old losses and13 positive observations, with prior cache-only failures now passing. NextQ841.

## Q-S961-INT-844 and Q-S961-INT-845, close the first retention proof compile boundary

Register both under S96.1 F-X376. First retention implementation CHECK stops101 before tests with three diagnostics from two narrow causes. Q844 is ambiguous BytesText.as_ref receiver inference at table.rs:1223/:1270 in the new finite source proof. INT adopts direct deref-slice is_empty/iter calls with identical byte and whitespace predicates. Q845 is the nonexistent CT_TblPr.style field at :1397. Use its actual style_id field with the same selected table-style lookup semantics. No admission, public API, proof-policy or runtime-result claim changes. Preserve failed diagnostics and do not count compilation as GREEN or RED. Freeze exact corrections, then resume scoped qualification at the next compiler boundary. NextQ846.

## Q-S961-INT-848, distinguish source grammar from actual current projection

Register under S96.1 F-X376. Independent Started-property fixture contract pass1 confirms one unshipped contract/fixture discrepancy and no product defect. Started jc is retained in revision_xml with jc None, while Empty jc sets typed Right. The unchanged finite typed guard rejects that raw capsule. Expanded tests failed an equal-typed premise before merge, not a retention rule.

INT adopts the explicit active-plan amendment: Start/Empty source grammar acceptance and actual finite current typed eligibility are independent conjuncts. Keep Started jc on every layer as retention with its actual None/raw premise, and separately prove its source-only checker acceptance. Add genuine Empty and Start/End pPr-root default-projection positives per layer. Retain all Empty-jc clean/opaque-root/opaque-child equal-typed pairs, numbering, current edits, duplicates, aliases and A8/T9-T11/source identity obligations. No lower parser, existing finite helper, admission or merge policy widening. Preserve initial expanded failure/logs and qualify the corrected complete aggregate before provider readiness. The full pre-amendment plan is retained in canonical scratch. NextQ849.

## Q-S961-INT-849, qualify the installed header fixture namespace history

Register under S96.1 F-X376. Both installed interpreter runs reach ten passing direct/nested observations, then fail the immediate header/tracked-mark full paragraph XML equality. The observed added mc/r/wp declarations follow existing standalone fragment publication. Independent installed-header-fixture contract pass1 confirms one fixture qualification discrepancy and no demonstrated product defect. Original generated ZIP bytes were not exported, so preserve the actual construction source and failure XML without inventing input hashes or later observations.

INT adopts the test-only correction before the existing load/save/reload: preserve actual existing main-root mc/r/wp prefix bindings on the generated header opening, retaining existing header declarations and conflicts explicitly. Keep every complete paragraph XML, tracked mark, source/member, neighbor, same-cell, returned/held/fresh, save/reopen and atomic refusal assertion. Do not strip compared declarations, weaken equality or change production. Retain both original failed logs and test snapshot. Corrected installed execution on both interpreters remains required before full LOCAL qualification. NextQ850.

## Q-S961-INT-850 and Q-S961-INT-851, complete the required current-context discriminators

Register under S96.1 F-X376 from full independent microscope1, two required test-coverage defects and zero smells or nitpicks. Q850 adds an admitted absent-direct-property inherited positive numId with no instance. Qualify the selected layer, actual missing numbering definition and complete original paragraph/source before merge. Require full retention and save/reopen preservation. Keep real id7 graph and explicit cancellation cases unchanged. Direct unresolved properties do not discharge inherited context.

Q851 extends the existing selected-layer edit loop with actual current revision-bearing paragraph properties over unchanged independently clean retained source. Qualify the current revision and old clean capsule separately before merge, then require full paragraph/source retention and output/reopen equality. Keep ordinary left edits, current numbering and clearing cases intact. INT adopts these minimal existing-aggregate additions without production, parser, resolver, API or test-carrier changes. Full source review found no production logic defect. Compile and execute the affected complete context aggregate, then obtain an ended independent affected review. Installed qualification, controls, mutants, scoped and full genuine LOCAL gate remain due. NextQ852.

## Q-S961-INT-852, give the controlled empty header paragraph one lexical history

Register under S96.1 F-X376. Both Q849 installed runs reach twelve passing route observations, then fail full XML equality on a doubled versus single separator before namespace declarations in an empty paragraph opening. Independent empty-header-fixture contract pass1 traces the exact existing source closure and modeled publication spellings. No product loss of text, attributes, opaque payload or namespace meaning is established. Original fixture ZIP bytes were not exported and no such input hash is claimed.

INT adopts only the exact controlled generated header token replacement from `<w:p />` to `<w:p/>` after ElementTree serialization and before the first load. Validate that no-attribute empty-paragraph premise. Keep namespace preservation and all immediate/fresh/reopened full XML, source/member, graph, held-state and refusal assertions unchanged. No arbitrary XML normalization, output rewrite, comparator weakening, parser or product change is authorized. Preserve both failed runs and source epochs. Corrected installed execution on both interpreters remains due. Any remaining difference is a new finding, not permission to normalize output. NextQ853.

## Q-S961-INT-855, update the old merge expectation while preserving grid controls

Register under S96.1 F-X376. Actual unchanged issue432 controls pass5. The existing fx293 selection passes4 and fails its semantic/opaque test tail, which deliberately expected the old broader merge to erase a numId7-only paragraph. Its preceding span refusals and full candidate equality checks complete. INT inspected the literal numbered fixture, old comment and actual Total-newline versus Total failure. This is the intentional F376 merge retention delta, not a span policy regression.

Adopt only that tail's test expectation and comment: capture both complete actual pre-merge CellContent values, require the exact retained concatenated content and numId7 after merge, paragraph count2 and text Total followed by its paragraph separator. Preserve every span/refusal fixture, first-error and candidate equality assertion. No production, F293 finite helper, omission or admission change. Keep the failed control log and source epoch. Rerun the affected complete existing test, run the remaining control selections, and obtain ended independent affected review before qualification. Mutants and strict scoped gates remain due. NextQ856.

## Worker local preparation checkpoint

Implementation and genuine LOCAL conjuncts1-4 have actual applicable passing evidence. Independent full microscope1 findings are closed by zero-finding affected2 and3. The independent LOCAL evidence audit is0defects/0smells/0nitpicks. The exact fixed source passes all three Native aggregates, the public owner integration, both installed Python3.9/3.12 selections,13existing controls,12compiled semantic mutants with exact restoration and all scoped checks. Retained source-epoch applicability and limits are in the existing progress record and local-acceptance packet. Earlier design-only and failed-attempt statements above remain historical.

Prepare only the sprint-final-acceptance handoff. Conjunct5 still needs normal source commit, validated preparation, actual integration and INT's provider-prefix/status/ancestor reconciliation. F379 receives no dependency completion from this worker checkpoint. The plan stays approved and the final checklist item stays unticked. Full verify, SDK3.0.1 Office2019/2021, Word16.115/F322, full Native/Python/binding/typing/WASM, immutable49/seven samples, Source/Field/performance/F286 final-source, authorized hosted CI, three-host SemVer/F321, required policy, sprint review and close remain pending. No delivery ledger, shared status, push, tag or release is performed here.

## INT genuine LOCAL provider-prefix checkpoint

INT completes provider implementation through the approved dependency-prefix route. Source08ee3e9d and validated handoff8c732502 are integrated at dc4a2766b7a7bec3d5b63bc2c5c285629cc8334a, an actual ancestor of this prefix. All five product/test blobs equal the reviewed worker source. The only plan conflict retained every canonical decision with seven local ticks and the checkpoint, independently reviewed with zero findings. Handoff consumption and source ancestry were authenticated.

The independent LOCAL evidence audit supports conjuncts1-4. Actual preparation, integration and this status/ancestor reconciliation complete conjunct5. F379 may claim only from a later Base containing the integrated provider. This is scoped provider implementation completion, not final sprint acceptance. The plan remains approved, final checklist and named rider debt stay pending, and no AS_BUILT or SPRINT_TRACKER entry is written. Full Word/schema/Native/Python/binding/typing/WASM/hash49/seven-sample/Source/performance/F286/CI/SemVer/F321/policy/full-verify/review/close gates remain due.

Post-reviewed policy actually executed256tests in37.553s with seven environment errors and two skips, exit1 and unpassed. The focused live-owner metadata test passed. No gate is waived by the provider transition. Required post-completion policy and metadata checks bind the new status records separately.
