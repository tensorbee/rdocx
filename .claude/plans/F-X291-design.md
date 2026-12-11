# F-X291, Preserve whole-word runs in word-granularity comparison

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X272, F-X279

Prepared for Root adoption only. No implementation, regression execution, current timing, native acceptance or completed formal review is claimed. Bind the actual claim Base to released M `eb980e94c8ae1f8b42612f918482bc627e0141a0` and subsequent approved source changes. The current comparison product bytes are authenticated against M in .claude/scratch/S96.1-design-inputs/f-x291/READ_INPUT_PINS.json.

## Problem

Issue446 case1 reports that Word granularity produces per-character runs and text leaves in changed paragraphs, while retaining the intended400revision records for200paragraphs. Its pinned body SHA256 is `c59b37f750d0b5309af6eef6e811641d6755cb24ef1a949f0d98a31e9c76541b`, from `.claude/scratch/S96.1-github-intake-20261109-2/CURRENT_PUBLIC_RECORDS.json`. Preserve the original0.16.4/0.17.0 timings0.65s/6.85s, XML245/517KiB and6200/17180public run observations as reported history, not executed results or new budgets.

Actual source explains two separate output mechanisms. `compare_granular_paragraph` intentionally builds Character units for ordinary Word alignment at `crates/rdocx/src/comparison.rs:14097-14108`. `coalesced_granular_alignment:15557` coalesces changed actions but does not group Equal units, so unchanged surrounding characters emit separately. `merge_unit_runs:15817` merges unit runs while appending every scalar Text and TypedSourceSelection separately, leaving multiple text leaves in one changed run. The final word wrapper join at14665 preserves separate payloads and shares only the revision wrapper. These facts identify an emission-shape repair without removing the actual attributed alignment or source validation.

Comment6739409618 also reports independent default-run slowdown and dense/sparse run+word rows. That complete comment is pinned separately. F-X294 owns that separate throughput repair and its four rows, depending on F284 and genuine F291 completion. F291 does not claim that compacting Word output repairs default-run cost. Issue446 closure requires the full F291/F292/F293/F294 union.

## Spec reference

- `docs/hld/14-development-backlog.md`, section “F-X291, Preserve whole-word runs in word-granularity comparison”, exact scope and regression gate.
- `.claude/plans/F-X279b-design.md:242-258`, original Native signatures, default run behavior, equivalent split-run equality, one deletion/insertion per changed logical word, protected physical boundaries and atomic refusal.
- `docs/hld/03-architecture.md`, Shared Word document operations and attributed comparison/source ownership.
- `docs/hld/10-bindings-spec.md`, Native Word facade stability and Python Word document operations, comparison granularity/revision projection.
- `docs/hld/12-testing-strategy.md`, Word document-operation parity controls, actual source/build/semantic outcome and unchanged original numerical protocols.
- Canonical design, risk-routing and differential-testing rules, particularly actual physical owner/typed-slot authority and independent final-native provenance.

## Approach

Keep scalar Word alignment, logical-word matching, SourceMetadata and actual physical owner attribution. Compact only the emission partition of the ordinary coalesced Word path, where the existing `coalesced_words` is true and `metadata.leaf_capture` is false. Do not replace it with a text-only paragraph diff, call the old run route for Word, or post-process serialized XML without source authority.

1. Extend the existing group builder to accept actual segment IDs and an explicit `compact_word_text` input. In the paragraph caller14259 pass the existing `coalesced_words` value. The second current caller, `compare_control_runs_with_options:18536`/18668, passes false and keeps its current behavior. Existing Run and Character and paired-leaf projection paths pass false. No public option, feature flag or generic is added.
2. With compact Word enabled, permit adjacent Equal groups as well as the existing changed groups to form maximal compatible text stretches. A candidate continuation must have the same action and shell segment, the same pair of physical input run-owner indices on the participating sides, equal actual RPr including absence versus explicit empty, no ignored unit, and plain Text-only units with no raw children/attribution, drawings, fields or other atom. On each participating side require the same actual typed source ordinal and adjacent scalar ranges with previous end equal to next start. Preserve ordered unit consumption and all existing shell/format-policy cuts. The existing ignore_formatting split by `word_format_owners` remains authoritative and can split an otherwise merged group before emission. Never infer owner identity from equal XML/text/property values.
3. Add actual source-run slices and an explicit compact Word input to existing `merge_unit_runs`, passed from original.runs/edited.runs at14375/14381 and from the actual original/edited control run slices with false at18722/18728. In enabled eligible Text stretches, join adjacent CT_Text payloads only when their original typed owner+ordinal and contiguous scalar ranges prove one physical source text interval. Replace their several typed selections with one union range, preserving content/selection cardinality and real source coverage. Read the actual original Text slot through source_runs[owner].content[ordinal] and compute preserve-space as that source Text flag OR has_edge_whitespace(joined_text). Fragment-local flags cannot alone recover the original flag, because granular_text added edge flags during scalarization. The unchanged publisher still restores the actual text shell and source-space policy. Do not merge across original typed ordinals, None/whole-source selections, distinct physical owners, intervening raw slots or any non-Text content. No loss of an input unit, duplicated scalar, invented source role or metadata normalization is permitted. All other content and selections retain the old append/rebase path.
4. Feed that compact CT_R and exact union selection into unchanged publish_run_source19044, preserve_run_source12698 and source_text_fragment12605. The latter already serializes a Unicode-scalar range from the actual source text leaf while retaining its actual shell, qualified attributes and required xml:space policy. Preserve actual first errors and location-qualified refusal. Do not create one selector for text spanning multiple physical sources. A logical word split across compatible original runs may retain separate physically attributed payload pieces under the one logical deletion/insertion wrapper, preserving the original F279 contract and formatting.
5. Retain validate_raw_attribution16292, validate_fragment_partition15031, projection/action ledgers, returned semantics and comparison acceptance/rejection postconditions. Groups still partition the same ordered original scalar roles. Do not change ignored-field/comment/story behavior, selection of shell source versus content source, or formatting inheritance. No mutation occurs before the existing candidate/source validation and checked publication.

Exact proposed changed internal signatures, using existing concrete types:

```rust
fn coalesced_granular_alignment(
    aligned: &[(Option<usize>, Option<usize>)],
    segments: &[usize],
    original_units: &[AttributedRunUnit],
    edited_units: &[AttributedRunUnit],
    original_signatures: &[String],
    edited_signatures: &[String],
    compact_word_text: bool,
) -> Vec<(GranularAction, Range<usize>)>;
fn merge_unit_runs(
    units: &[AttributedRunUnit],
    indices: &[usize],
    source_runs: &[CT_R],
    raw_sources: &mut Vec<(usize, usize, usize)>,
    typed_sources: &mut Vec<Option<TypedSourceSelection>>,
    compact_word_text: bool,
) -> Result<Option<CT_R>>;
```

The eligibility test may remain a small local closure in these existing functions. Do not introduce a new source module, type-erased publisher, wrapper trait or global run normalizer. Both actual caller families above must pass an explicit policy. Before claim confirm any added caller receives a disposition. Compact false follows the existing exact grouping/merge behavior, so Character remains Unicode-scalar granularity and the control/projection serializer is not accidentally compacted.

## Consumer map

| Rule | Entry points and outputs | Shared provider/caller policy | Lifecycle |
|---|---|---|---|
| Native comparison | Document::compare1117 and compare_with_options1127 | ComparisonOptions default Run. Ordinary granular paragraph13950 selects compact Word | Candidate preparation, alignment, actual source publication, model/package acceptance/rejection |
| Public installed Python | `rdocx-py/src/document.rs:14925` compare and `_rdocx.pyi` existing signature | Builds native candidate, serializes before and after inside compare, exact existing options/defaults and revision publication | Immediate result/held state, part_xml, paragraph.runs, revisions, save/reopen, accept/reject |
| CLI | `rdocx-cli/src/commands.rs:1990` compare, main.rs existing flags | Same Native options, file/process/output boundary remains its own caller | Open input files, compare, save output, revision list, accepted/rejected files |
| Ordinary Word paragraph | compare_granular_paragraph13950 -> group14259 -> merge14375/14381 | Coalesced Word only, same owner/slot/range/segment/format attribution | Prefix, deletion, insertion, suffix and protected shell interleave |
| Inline controls and policy projection | compare_control_runs_with_options18536 -> group18668 -> merge18722/18728 | Explicit compact false, existing shell/raw/field/projection safeguards | Native/binding comparison and source postconditions, unchanged protected refusal |
| Source-preserving output | TypedSourceSelection11904, RunSource8615, publisher19044 and source_text_fragment12605 | Actual input owner and typed ordinal/scalar range, never string-equality authority | Actual typed selection, retained shell/unknown metadata, generated delText name, reopened resolution |

## Behavior contracts and evidence

No public signatures change:

```rust
pub fn compare(&mut self, edited: &Document, author: &str, timestamp: &str)
    -> Result<Vec<ComparisonDiagnostic>>;
pub fn compare_with_options(&mut self, edited: &Document, author: &str,
    timestamp: &str, options: &ComparisonOptions)
    -> Result<Vec<ComparisonDiagnostic>>;
```

Python stays `compare(edited, author, timestamp, *, granularity="run", ignore_formatting=False, ignore_whitespace=False, ignore_fields=False, ignore_comments=False, ignored_stories=None)` and returns the existing diagnostic tuple. Omitted granularity is Run, explicit valid strings remain run/word/character, invalid input keeps the existing error. None/empty/clearing conventions of unrelated APIs do not change. CLI `--granularity` and existing flags remain unchanged. No numeric conversion or unit contract changes.

| Surface/placement | Exact behavior | Authority | Discriminator |
|---|---|---|---|
| Plain one-source Text | A maximal compatible contiguous output stretch uses one run and one corresponding selected text leaf, not scalar leaves | Issue446 case1, current attributed source/selection types | Exact Pay-within thirty/sixty, one delText "thirty" and insertion t "sixty", no individual-letter text payloads |
| Changed logical word | Exactly one deletion and one insertion wrapper for one word, even if original equivalent split-run context exists | F279b254-256 | invoice split invoi/ce and thirty->sixty. Revisions texts exactly thirty/sixty |
| Distinct source owners/slots | Formatting equality alone does not authorize a union text selector | Current merge15817 and RunSource/TypedSourceSelection | Same spelled text in adjacent physical slots with distinct attributes, true duplicate occurrences and noncontiguous ranges |
| Formatting | Exact effective formatting and original formatting policy retained, None versus empty RPr distinct | F279b250-256, existing whitespace/property tests | Mixed bold/italic change with same visible words, ignore_formatting mapped original owner split |
| Protected boundaries | No merge across field/marker/drawing/raw/revision/control/hyperlink shell cuts. Supported within-shell edits remain supported | Existing current boundary/source/field machinery | Equal text around a bookmark/comment marker, field result and opaque typed-leaf attributes, supported edits/refusals unchanged |
| Publication | No-op/refusal and live-handle retirement preserve existing actual behavior, exact errors before publication | Native candidate and Python prepare/commit paths | Refusal leaves immediate input ZIP/part/model/held handles unchanged, then a separate valid edit succeeds |
| Granularity | Run actual edits retain larger-run behavior, Character remains Unicode scalars, equivalent split text produces zero revisions in all3 | F279b248-256, current options657-680 | Unicode A😀, whitespace/punctuation/underscore, empty/equal cases and default versus explicit Run |

## Dependency readiness

F-X272 and F-X279 are completed providers in the released baseline. Revalidate exact status and source ancestors before claim. F291 does not reopen their historical counters or acceptance records. All S96.1 designs must be concrete and approved before implementation. Coordinate comparison.rs and existing Word regression/binding/CLI carriers with F287/F292/F293 and the wider F285/F286 source freeze. F294 is a genuine dependent consumer, not permission to start while F291 only has an approved plan.

The proposed genuine LOCAL provider gate for F294 is: all named local F291 functional/shape/source-attribution regressions actually passed on the current integrated source, source-bound installed Python one-word and200paragraph functional checks passed, focused CLI one-word/equivalent split proof passed, actual `/verify --scoped F-X291` passed and independent microscope has zero defects/smells. Then record the actual source-bound integration/prefix checkpoint under WORKFLOW, retaining explicitly pending final numerical/native/schema/hash/typing/full-union riders. No review status or hand-authored fixture alone supplies this provider completion. Final plan/AS_BUILT/ledger completion waits for full acceptance as WORKFLOW requires.

## Acceptance criteria

| ID | Input/setup | Expected observation | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A291-1 | Pay within thirty days. -> Pay within sixty days., exact Word | One deletion thirty and one insertion sixty, each whole selected text leaf, surrounding compatible text stretches compact. Same accept/reject destinations and formatting | Native, installed Python, CLI | Genuine released/old-source RED shape, repaired GREEN values+XML+selectors | Final integrated source/schema/runtime proof |
| A291-2 | Exact issue200paragraph factory and date/author | Exactly400revision records,200deletion twelve/200insertion fifteen in correct physical paragraphs. Complete original/edited text after reject/accept, compact compatible stretches instead of per-character output | Installed public Python plus Native structure | Full exact functional reproduction outside timing with complete XML/public run/leaf counts and source identity | Authenticated ordinary baseline/current samples and output receipts |
| A291-3 | Equivalent invoice run split and changed logical word, all3granularities | Equal comparison has0revisions and original paragraph bytes. Real Word replacement retains two logical revisions and correct resolution | Native/Python/CLI | Existing issue434 consumers plus compact source-selection regression | Final integrated union |
| A291-4 | Mixed formatting/protected owner and distinct metadata occurrence | Correct source owner/slot coverage, no cross-boundary/coalescing, exact attributes/markers/order. Same supported edit or atomic location-qualified refusal | Native and installed bindings | Different invariant discriminator and predecessor sensitivity. Existing raw/field/control protections | Relevant current-source schema/native affected rider, no blanket new native matrix |
| A291-5 | Explicit Run/Character, defaults and ignore options | Existing semantics and Character scalar shape preserved. No accidental compacting of second helper caller/projection | All named consumers | Actual default-vs-explicit, Unicode and paired projection controls | Existing functional/hash/typing union |
| A291-6 | Same M/repaired ordinary200inputs | Raw compare elapsed and complete output structure reported honestly with identical host/config. No invented absolute ratio/cap | Public installed Python | Reviewed sampler/fake boundary controls if adapting a recorder | Three fresh alternating baseline/current pairs with all raw observations, not a pass inferred from time alone |
| A291-7 | Actual integrated local feature | Genuine provider gate before F294, with final debt preserved | F294 and integrator | Scoped functional consumers+clean microscope+actual integration source | Final full acceptance remains separate |

## Test matrix

| Case | Modes/state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Exact plain one-word substitution, one Text slot | Whole thirty/sixty leaves and maximal safe surrounding stretches, two revisions | Only sharing revision IDs while leaving character runs/leaves |
| C2 |200paragraph exact original, all changed |400revision records, exact paragraph ownership and accept/reject destinations, complete counts | Fixing only one paragraph or dropping equal characters/output paths |
| C3 | Same visible invoice with split runs, None versus empty RPr, all3modes | Original equivalent split behavior, actual formatting distinction | Reverting to run-only matching or broad same-text coalescing |
| C4 | A😀_東京 words, tabs/breaks and whitespace/edge xml:space | Word rule unchanged, Character Unicode scalars, no nontext atom merge | Byte-range union, ASCII-only scalar count or trimming whitespace |
| C5 | Two adjacent actual text slots with same text and distinct x:slot attributes. Selected intervals include gaps | No cross-ordinal/cross-owner interval union. Metadata occurrence preserved | Value equality substitutes for actual source ownership/contiguity |
| C6 | Mixed bold/italic word change around bookmark/comment marker with protected opaque neighbor | Same rPr/owner/segment barriers, exact markers/unknown bytes or existing atomic refusal | Grouping all Equal actions globally or joining text over protected atoms |
| C7 | Supported field-result/hyperlink/control edit plus policy paired projection | Existing route behavior, explicit compact false in control/projection path | Unconditional shared merge helper change breaks raw/field/leaf attribution |
| C8 | ignore_formatting maps insertion to original word_format_owner. Ignore whitespace/fields/comments/stories controls | Existing policy shell and first-error/source publication rules remain | Equal edited properties incorrectly license original-format ownership crossing |

Omitted axes are unrelated rendering algorithms, numeric units and a Cartesian product of all stories/options. Representative body and cell/related contexts reuse the same source fragment owner with actual caller proof. Existing admitted supported states and refusal protections are not narrowed to easy-to-compact inputs.

## Rejected alternatives

- Removing Character-unit Word alignment, which would regress equivalent split-run/logical-word attribution.
- String/XML post-processing after publication, which loses actual source slot and destination ownership.
- Cross-owner or cross-ordinal Text concatenation based only on RPr/text equality, which existing source selection cannot authorize.
- Only grouping revision wrappers, which current code already does and leaves the reported leaves/runs fragmented.
- Global `merge_unit_runs` compaction, which would change Character and paired control/field/projection callers.
- Treating the reporter's0.65s or historical byte/run counts as new absolute acceptance budgets.
- Calling default-run slowdown fixed or moving it silently to original F285 protocols. F294 explicitly owns it.

## Test plan

**Test gate, verbatim**: regression.

Use existing comparison.rs test module, existing `crates/rdocx-py/tests/test_core.py`, and existing `crates/rdocx-cli/tests/integration.rs`. Do not add a test binary/module. Proposed local regression names:

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local | regression | `issue446_word_emission_coalesces_contiguous_source_text` | Actual old-source character shape RED and final compact text-selection GREEN, exact one-word revision payloads |
| local | regression | `issue446_compaction_keeps_scalar_source_slots_and_protected_cuts` | Different metadata/format/boundary discriminator, selector coverage/atomic errors, no Character/projection behavior change |
| local | installed regression | `test_issue446_word_compare_compact_payload_and_resolution` | Exact one-word and200functional public reproductions,400revisions, original/edited resolution, run/XML/leaf counts |
| local | CLI regression | extend existing `issue434_compare_equal_splits_and_word_revision_text` or adjacent named case in same carrier | Same Native compact XML and revision text via compare/revision-list/accept/reject consumers |
| local retained | regression | `comparison_defaults_preserve_run_granularity`, `word_and_character_granularity_split_only_text_content`, `issue434_scalar_equality_keeps_explicit_empty_model_properties`, `coalesced_run_equality_preserves_actual_whitespace_edge_policy`. Installed `test_issue434_compare_equal_split_and_one_word_public` | Default/split/Unicode/property/whitespace contracts, no invented new feature acceptance |
| final once | measurement | Exact issue200Python factory on actual M/repaired ordinary artifacts | Defined sampling below, all raw elapsed/output observations, no threshold substitution |
| final once | inherited affected riders | `/verify --full`, current-source relevant protected comparison/schema/native, complete installed typing/runtime, hash, docs/WASM/archive/hosted where actual source inputs change | Original gates retained and unioned once, no per-worker full runs |

The reported clock is only the full public `out.compare(...)` call. Input Document construction, original serialization, `out=from_bytes(...)` and imports precede the clock. Native comparison and binding's own before/after serialization/validation/publication stay inside. Read part_xml, public paragraph.runs/revisions, complete output bytes and accept/reject semantics after the clock. Do not pre-warm or serialize the measured `out` after setup to collect provenance. Use separate identical untimed fixtures for source/ZIP audits.

Run three fresh process pairs with actual released M versus repaired ordinary wheel. Pair order M/current, current/M, M/current. Each member builds exactly the200reported paragraphs, uses author R and exact timestamp2026-11-09T00:00:00Z, opens out from original bytes, then executes exactly one first compare. Record perf_counter start/end/elapsed, interpreter/wheel/native/stub/config/source/host pins, whole XML byte length, every physical run/t/delText count separately from public accepted-view p.runs, revision identities/text/owners, saved ZIP/member hashes and both resolution destinations. Retain all raw samples, pair order, median and range as observations, never choose a favorable minimum. No compiler, other timing, xdist or unrelated process load during deciding windows. A protocol/semantic/identity failure is incomplete/failed regardless of time. All original F268/437/445/F276 budgets remain separately owned and unchanged.

The comment's400/400and100/1000 run/word rows remain pinned F294 workloads with no F291 timing success inferred. Relevant semantic/granularity controls may overlap, and actual unchanged evidence is reused by source/input applicability rather than repeated to inflate a count.

## HLD impact

- `docs/hld/03-architecture.md`, attributed comparison aligns scalars but emits maximal source-compatible ordinary Word text stretches without changing physical source ownership.
- `docs/hld/10-bindings-spec.md`, unchanged public granularities/default and compact word text/revision projection behavior, no new API.
- `docs/hld/12-testing-strategy.md`, exact Issue446 case1 functional/shape/source-attribution regressions and observational baseline/current protocol, separate F294 throughput ownership.

## Risk routing

Performance/bounded output repair: successful identified ordinary build, workload/clock/sample pinning and actual semantic output distinct from reported history. Shared consumers and cached/projection facts: Native/Python/CLI same-input mapping and actual formatter/source-shell context, no inferred authority. Parser/serializer: HLD04/06 child order, prefix/unknown XML preservation and actual schema/native qualification only where affected. PyO3/public published API: no signature/default change, SemVer and installed runtime/mypy/stub checks, WASM graph/check and final archive/dry-run size rider. Compatibility/granularity/empty states: pinned F279 contract, zero/equal/changed, Unicode, field/marker/opaque and atomic refusal. External oracle if inherited affected native rider requires it: pinned actual source/oracle, final union once. New feature/module/trait/file rows do not trigger because none is proposed.

## Hash harness

Expected product source diff is confined to `crates/rdocx/src/comparison.rs`, with existing Native/Python/CLI test carriers and the HLD files listed above. No binding implementation/signature or public option changes are proposed.

The intentional change is compact tracked-comparison run/text segmentation on the described Word path. It needs its own labelled behavior commit and reviewed expected output delta. Existing render/hash49/pixels7 are expected unchanged because visible text, revisions and formatting are preserved. Never re-record baselines merely to pass. Unexpected semantic/render delta blocks acceptance even when the XML is smaller.

## Implementation checklist

- [x] Root adopts canonical draft with concrete source/pin/protocol rows, no dangling temporary companion dependency.
- [x] Approve all current sprint designs, confirm completed providers and exclusive source ownership.
- [x] Add genuine old-source shape RED and distinct source/format/protected-boundary RED discriminator.
- [x] Implement only guarded ordinary Word emission grouping and same-source text-range union in existing helpers/callers.
- [x] Preserve full current raw/typed/projection/source/field validators and public errors/atomicity.
- [x] Actual local Native, installed Python and CLI proofs, zero-finding microscope and scoped gate.
- [x] Actual integrated local provider checkpoint before F294 claim, pending final riders explicit.
- [ ] Authenticated ordinary baseline/current observations and final affected risk/full union once.
- [ ] Issue446 stays open until F291/F292/F293/F294 actual criteria pass.

## Open questions

| ID | Affected criteria | Decision/readiness | Status |
|---|---|---|---|
| none new | All F291 | Public API, existing granularity and attribution contracts are already specified. Same-source text intervals are the bounded supported mechanism | Initial approval and clean local microscope recorded. Integration and final qualification pending, no new user policy question |

The initial design left execution unclaimed. Actual local source, regression, artifact and microscope observations are now recorded below. Final native/schema applicability and timing remain pending, with no measured claim inferred from prose.

## Canonical adoption and current scope

Adopted by Codex as a draft on2026-11-09 under the user's all-open-issue direction. All eleven active designs require contract closure and approval before implementation. F-X284 opening review remains first. No claim, successful reproduction, build, timing/native observation or completion is recorded. Scope includes Issues424/430/437/445/446 and every open PR if one appears on refresh. Issues264/281/377 remain excluded,381 stays in S97, and the earlier Q-S961-01/Q-S961-02 are answered by the user, without approving unproved implementation. Issue446 closure requires F-X291/F-X292/F-X293/F-X294 actual acceptance.

## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the concrete source repair and its exact local/final obligations. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.

## Local implementation checkpoint, 2026-11-09

The reviewed six-path implementation and HLD03/10/12 worklist passed the actual independent word-emission microscope pass1 with0defects/0smells/0nitpicks. `/verify --scoped F-X291` consumed eleven unique Native, eighteen installed Python and one CLI passing observations, the two genuine8MiB predecessor shape REDs, current all-target/all-feature check/strict Clippy and cheap checks. Exact A291-2 uses the pinned200paragraph twelve/fifteen factory, original byte-open, R/midnight and no original clock. Earlier200thirty/sixty observations remain supplementary.

The existing F-X291 progress record and retained implementation packet bind raw outcomes and source/artifact applicability. Later Native changes are confined to excluded cfg(test) items, and Python test/HLD annotations do not change the ordinary product. The wheel keeps its actual build-source hash, not the final whole Rust file hash. Failed attempts and corrected premises remain retained.

This is sprint-final-acceptance preparation. Plan status stays approved. Actual provider integration before F294, three alternating released/current exact200 observations, final integrated ordinary artifact/full/risk checks and relevant schema/native/runtime/typing/WASM/hash/pixel/package/hosted riders remain pending. Issue446 stays open for its complete F291/F292/F293/F294 union. No numerical pass, source credit, baseline rewrite or blanket native compatibility is supplied by the local checkpoint.
