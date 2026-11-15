# F-X359, Reuse exact surviving heading-fragment bookmarks on repeated TOC rebuild

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X343, F-X366, F-X371
**Test gate**: regression

Private normal read-only design by Codex /root/contract_337, after ended F358 drafting. Only this candidate and new full-design-HANDOVER.md are written. Original investigation, custody and observations remain immutable. No source lease, product/prototype/Cargo/probe/target/canonical/status/commit changes. This designer cannot independently review its own F359 plan. Another actual author and INT must review/adopt it after representative proof.

## Problem

Repeated supported T5 TOC rebuild retains another matched bookmark pair and changes the target on every call despite unchanged heading input. This predates F343. Current field.rs:3800-3834 excludes every TOC boundary heading from whole-paragraph reuse, then allocates. The strict whole-paragraph predicate is correct: a pair enclosing only Omega after the field-end run is not a whole-paragraph bookmark. Add a distinct exact surviving-fragment lookup, preserving that predicate and every old marker.

The problem is retained identity growth until actual resource/ID limits, not a measured memory/time failure, literally infinite loop, dangling-link observation or native Word defect. Normal first rebuild may need one new target. Later unchanged eligible-fragment rebuilds must reuse with zero new allocation, stable target/markers/main XML and valid generated references.

## Spec reference

- docs/hld/14-development-backlog.md:9879-9889, complete F359 M/F343/regression scope and Q-S961-INT-81.
- docs/hld/10-bindings-spec.md:2034-2062, supported main-story rebuild_toc, counts/diagnostics, deterministic page targets and Native/Python/CLI delegation. Lines1763-1767 preserve existing no-op field/TOC publication/handle policy.
- docs/hld/12-testing-strategy.md:925-936, strict whole-paragraph and repeatable first-marker selection. Lines1093-1110 require exact surviving-fragment begin/end targets, marker repair, accepted wrappers, generated hyperlinks/PAGEREF and repeat/reopen.
- docs/hld/04-opc-and-packaging.md, existing TOC/field staged publication and preserved unmodeled source rules. No change to Field budgets, locale, numbering/page formatting, fonts or public API.
- Approved canonical F343 revision2: physical whole-part displacement and independent byte-boundary controls, separate inherited F340 parsing. F343's actual provider still requires integrated F334/F340, not just approved designs.

## Dependency readiness

At the original draft boundary F343 was approved but unimplemented. It is now actually integrated and genuine LOCAL completed, as is staged-preparation providerF366. Actual sourceb431addb and9c4bc618 are current canonical ancestors. Claim still requires independent F359 contract approval, current-Base source reconciliation and these completed checkpoints. Approval needs complete representative B1-B3 evidence, not provider completion alone. Do not apply old complete field.rs files over current F331/F337 source, borrow a live target or infer current Native qualification from F343 private prototypes.

F286 final Source/resource/native/performance qualification remains final-source debt, not a new formal dependency cycle. Any relevant F362/source-borrowing edits at actual claim must be re-pinned and acknowledged, without inventing another public Source API or a quota change.

## Immutable observations and provenance correction

Read custody s961-f359-intake-1/HANDOVER.md first, then this agent's original INVESTIGATION.md/receipts. Actual root executions use two different retained executables: original Baseb5be44956b5d93a5f365487e6b04ccf083096ec436aea603df4125e811d63869 and fresh F343 guard7 fixed6b3944b6bff6da8d3a3ec2813634bbcdd6634430f2e1c44529e0242c47e22fe7. Two namespace forms times four successive rounds on each yield16saved XML observations, all recorded child0, bookmark counts5/6/7/8 and changing target_Toc5/6/7/8, with67main XML bytes added per subsequent call. Inputs are each prior output with no content edit. Other three target anchors stay_Toc2/3/4. These are adopted actual executions, not this draft's reruns or a fixed F359 result.

Their immutable source/artifact/input/log/XML receipts establish the historical behavior. The original Base artifact has its original manifested producer, while later source copies may contain test-only guard carriers. Do not relabel it as a newly executed whole source. No target or executable is reused in this phase.

There is an old provenance wording error, preserved rather than overwritten. INVESTIGATION.md says FUNCTION-IDENTITIES.json allocation_branch is90871e7bfe52637a32cce25b02704a79f928c3a434af05bad4c35330e14eda0d. The actual immutable JSON records allocation_branch1a5229ee6ad47cd4fb4f642d7841c6cc10269f2d4541032ce0001bfeb28f09bd for canonical/Base/fix. The exact slice/normalization behind the old908label was not recovered by bounded source inspection, so that label is unsupported and is not repeated as authenticated proof here. The JSON label is reported accurately without pretending its old slice definition was independently reconstructed. INT owns same-owner provenance reconciliation, no product finding or duplicate feature is self-registered.

New explicit source-only comparison is unambiguous: take the first literal `        for source in sources.iter().flatten() {` inside rebuild_toc_reporting_rebuilt through, but excluding, the next literal `        if !bookmark_name_remap.is_empty() {`, preserving all bytes/newlines. SHA-256 is a717e8de13f491d9a6be22f4a3c4439cc8fde86bb0fc43f11fd9dcec7bd0e72e in current fieldb8a94c86, custody canonicalb8, custody Base90774cbf and fixed58efd881. inspect_toc_bookmarks including its closing newline independently hashes a9459d4c14c3a59a1b6ddf0e80d694852b0aa2f19b9e8222be0cb58ea066d566, matching the actual receipt. This preserves causal source equality without silently substituting provenance labels. Runtime observations are unaffected by the wording correction.

## Public and compatibility contract

Keep `Document::rebuild_toc(&mut self) -> Result<TocRebuildReport>` and its existing report fields/count semantics. bookmark_count means actual newly inserted target pairs, not the number of retained matches or repaired original markers. entry_count and diagnostics preserve their existing meaning/order. Python returns existing counts/immutable diagnostics, CLI toc rebuild retains its existing schema1 explicit-output record. No new method, option, locale, page formatting, source token, font policy or version decision.

A successful unchanged repeat after initial necessary repair selects the same eligible existing id/name, inserts no target and retains marker count/main XML. Existing whole-paragraph first-marker selection and strict partial rejection remain unchanged outside this new boundary-fragment path. No-op binding/handle publication follows the current actual changed/no-change protocol, without a new handle guarantee or extra conservative revision.

Every original/previously accumulated pair is retained, including author names and generated-looking names with external references. No _Toc prefix, author flag, text equality, same paragraph ordinal elsewhere, numeric ID order or lexical name order confers reuse eligibility. No deletion/cleanup/renaming of old pairs is a space optimization here. If no candidate qualifies, use the existing one-new-target allocation/repair path and unchanged errors, then require the newly generated exact target to qualify on the next unchanged rebuild.

A content edit inside a still exact complete pair does not force a new name. Added payload outside that pair makes it incomplete and may require one new complete pair, while preserving the old one. Changed title alone is not a provenance comparison. Removed heading/source needs no new target, and retained old bookmarks stay for external references. No stale stored source extent is reused after any edit.

## Current caller and source facts

rebuild_toc_reporting_rebuilt at field.rs:3709 captures actual staged main XML, scans current dynamic spans, parses supported fields, prepares the current semantic body, inspects bookmarks and discovers source headings with deterministic current layout. discover_toc_sources:12171 skips owned TOC runs using actual TocOwnedPosition, collects accepted current heading/TC sources and sets needs_bookmark to hyperlink or visible page number. It does not authorize raw string lookalikes as headings.

inspect_toc_bookmarks:11652 validates current accepted marker identity/names, duplicate/unmatched/reversed pairs, records physical offsets from the actual source and preserves start encounter order. Whole-paragraph recognition at11952 remains strict: every Content token must lie inside its pair. Nested markers may be ignored for that predicate, but the preceding field-end run is Content and cannot be ignored to force a whole-paragraph match.

Current physical insertion derives a single surviving range for each source paragraph: start is max end_run_end of rebuilt TOCs ending there, else content_start, and end is min begin_run_start of rebuilt TOCs beginning there, else content_end, at12954-12971. End before start retains the existing no-unowned-range error. First/last and multiple-TOC cases must consume this exact existing publisher boundary, not independently guess a shortest fragment. DynamicTocSpan:9423 has actual paragraph/run/source/end-wrapper facts. TocParagraphInsertion:12922 has actual qualified paragraph source/content bounds.

Existing insert_toc_bookmarks_xml:12933, end_boundary_bookmark_starts:13336, dynamic_toc_replacement:13383 and relocate_end_boundary_bookmark_starts:14246 preserve/reposition valid original markers through the actual end wrapper. They remain authoritative for placement/repair. This repair does not waive raw namespace/root, current owner or source-range validation. F343's physical BOM displacement must be present on actual source before these coordinates are consumed.

## Approach

### 1. Centralize the exact current fragment boundary

Change existing field.rs only for production policy, with tests in existing entrypoints. No new module/file/type exposed publicly. Factor the actual existing insertion bound calculation into one private helper used by eligibility and insertion, rather than duplicating a new geometry rule:

```rust
fn toc_heading_fragment_bounds(
    paragraph_index: usize,
    paragraph: &TocParagraphInsertion,
    rebuilt_spans: &[DynamicTocSpan],
) -> Result<std::ops::Range<usize>>;
```

It uses the exact max-end/min-begin rule above and validates current span/paragraph/source bounds. For nonboundary sources retain existing whole-paragraph logic. For boundary sources associate that range with the actual current qualified paragraph/accepted owner and current immutable XML, not an index in another model or a raw equality hash. A paragraph can have zero or one such valid surviving interval under the current publisher. Multiple disjoint surviving fragments that do not fit its existing model keep the existing outcome, never become an invented single title/target through coincidence. Actual admitted multiple-TOC/shared-boundary cases must still succeed as before.

Prepare source-aware fragment facts once from the same actual XML/accepted traversal that produced the heading and marker state. Reuse DynamicXmlElement classification, admitted inline/control/revision rules and TocRunPosition/TocRawOrder/nested order, rather than a second looser wrapper parser. If accepted-model and physical-source owner correspondence cannot be proved, do not claim a candidate by ordinal/text equality. The representative prototype must close that gap without adding a new public refusal on an otherwise admitted source.

### 2. Qualify a complete existing pair, not a text match

Proposed private selection signature:

```rust
fn existing_toc_fragment_bookmark(
    xml: &[u8],
    fragment: &TocHeadingFragment,
    state: &TocBookmarkState,
) -> Result<Option<(i32, String)>>;
```

TocHeadingFragment is a private concrete current-source fact record, containing the actual paragraph/accepted-owner correspondence, physical surviving range and first/last nonmarker payload extents. It must borrow the actual captured XML owner, with the selected marker state bound to that same source, rather than hold only reusable numeric offsets. The private selector verifies exact borrowed-source correspondence before consuming its ranges. No public Source identity or new authority token is introduced. Its exact fields are settled by prototype before approval, not a public carrier or a cache across edits. The selector has an actual caller in the existing source-to-bookmark allocation loop and uses the same bounds as insertion. All candidate pairs already pass inspect_toc_bookmarks. Existing malformed/duplicate/unmatched/reversed and crossing-TOC repair rules stay in their original order.

Eligibility requires all of the following, without prefix/author guesses:

1. Both markers are the current validated qualified Word pair with the same ID/name and actual source offsets, in the selected actual paragraph/accepted owner. Namespace-resolved source identity and current model marker identity agree. A marker in another physical owner with the same run ordinal/text is not interchangeable.
2. The pair's complete marker syntax lies within the actual surviving interval. It cannot start before the consumed field-end run or end after a consumed field-begin boundary, cross another paragraph or include rebuilt TOC payload. Physical bounds are checked before slicing. The actual current content is nonempty under the existing selected heading/TC source policy, not an empty-position bookmark around an unrelated source.
3. Every substantive physical payload atom of that interval lies wholly between that pair's marker boundaries, with no partial atom cut. First and last complete nonmarker atoms provide the ordered extent test after one qualified scan. Accepted run content, Field source syntax, tabs/breaks/drawings and unknown retained raw elements/characters are payload, even when plain text is equal or empty. Nothing is dropped because it fails to paint.
4. Outside the pair but inside the interval, only the specific nonpayload syntax listed below may occur. An earlier or later literal/opaque/foreign element or real run, including a field-end run, invalidates exactness. No global text normalization or cached title comparison proves ownership.

Marker-insensitive edge qualification may skip only current validated matched bookmark marker events, XML indentation whitespace outside actual text-bearing elements, and structural open/close syntax of the already admitted enclosing wrapper path. Its fixed wrapper property envelope may be outside a pair only when it belongs to that same qualified current owner and is retained by the existing publisher. It is not heading payload by itself and cannot introduce another unexamined child. Namespaces/attributes remain part of the owner proof and preserved bytes, not discarded from comparison.

This permits nested equal-extent historical targets5/6/7/8 and generated wrapper-local markers without pretending that their byte offsets are literally equal to the outer paragraph edge. It does not skip comments/PI, foreign/unmodeled wrapper subtrees, unknown siblings, arbitrary whitespace in w:t, or any accepted run/Field payload outside the pair. Those are retained payload for complete-fragment eligibility. Known wrapper syntax is not a blanket pass for every ancestor called hyperlink/ins/sdt: current qualified grammar and source path must already admit it. Unsupported or malformed wrappers keep their existing opaque/refused behavior.

Pair nesting/crossing with other markers is governed by existing actual bookmark/TOC rules. Do not introduce a blanket ban on previously valid producer crossing pairs, and do not accept a pair crossing consumed field payload just because other markers are zero-width. Candidate failure means None/normal existing allocation when appropriate, not deletion, new namespace promotion or global validation relaxation.

### 3. Deterministic selection and reserved identity

For multiple eligible exact pairs, choose the first validated bookmarkStart in physical source encounter order. This is an explicit adoption of inspect_toc_bookmarks start_order/or_insert and HLD12's existing first-marker policy. It is not guessed earliest numeric ID, shortest byte range, current generated link name, _Toc spelling or authored preference. Physical marker offsets are unique after existing validation. If an owner mapping makes their ordering ambiguous, do not invent a tie breaker or reuse an unproved target.

On previously accumulated T5 source with starts8,7,6,5,1 around the same current Omega fragment, select the first eligible actual pair, typically8 in that observed nesting. Preserve5/6/7/1 and external links. Subsequent unchanged repeats reuse8 rather than delete history or allocate9. A producer-named exact pair is equally eligible. Its name need not resemble _Toc.

Preselect and reserve all elected fragment names/IDs across the current requested source set before allocating any new target. Current TocBookmarkAllocator::new removes authored names from its canonical new-name occupancy. Therefore a reused fragment name must be explicitly restored to occupied names before another source can allocate it, including when its id is recorded as authored. Preserve its id/name byte value, insert=false and actual provenance flag. Retained ID reservation uses existing max/current occupancy facts, never another reserve_preferred_bookmark_id call on that pair, which could allocate a different ID. A retained target does not advance the new-allocation counter. Do not call allocate_name to rename an otherwise qualified reused fragment merely because it is authored. This is exact-fragment reuse, distinct from the unchanged existing whole-paragraph authored-name canonicalization path.

Add a private allocator preparation/reservation step in the same file, not another global allocator. New allocations use its existing checked preferred-ID/name reservation and source collision rules. No new ID numeric range, generated-prefix authority or name policy. Whole-paragraph selection/strictness/canonicalization remains unchanged except respecting already reserved retained fragment targets so the combined plan cannot collide.

The current per-paragraph target map may share one elected target for multiple TOCs requesting the exact same actual fragment. Verify actual fragment identity before that deduplication. If two sources at the same paragraph ordinal mean different physical owners or incompatible fragments, do not collapse them by the map key. Use the existing valid range/error contract and settle any admitted representation gap in prototype before approval. A target-free entry never causes candidate lookup/allocation merely because a convenient pair exists.

### 4. Keep existing staged publication and repair

Once elected, feed the existing TocBookmark insert=false path. Preserve all original/accumulated markers and independent crossing-boundary repairs, including hyperlink-only and target-free modes. Rebuilt TOC entries use the chosen target consistently for hyperlink/PAGEREF. Page resolution still comes from existing deterministic layout and checked final update. No extra pagination or raw-text provenance scan is added.

Facts apply only to the captured actual source/model pair. Any relevant source rewrite or model/package change invalidates the descriptor and requires checked reconstruction at its existing staging boundary. Namespace closure/reopen cannot carry numeric offsets blindly. Use actual F343 physical displacement and current accepted owner ordering. No source_part reconstruction, wrapper literal bypass, fieldless certificate, budget change or unmetered Field copy is selected.

Build token/owner/marker indices in one borrowed source pass, use ordered payload extents and constant work per candidate after validation, then deterministic first-match selection. Do not rescan the whole part for every candidate or compare every pair's normalized text. Actual cost is bounded by input tokens/pairs/sources and existing writes. Instrument real traversal/copy counts in the prototype, not a constant counter. This is not a timing/RSS acceptance claim.

## Consumer map

| Rule | Actual entry points/callees | Shared context | Lifecycle proof |
|---|---|---|---|
| Rebuild target selection | Native rebuild_toc/reporting_rebuilt, source allocation loop | Actual supported current sources and needs_bookmark | First repair, unchanged repeat, save/reopen repeat |
| Whole-paragraph policy | inspect_toc_bookmarks/whole_paragraph_bookmark_ids/TocBookmarkAllocator | Existing strict Content and first-marker policy | Partial/cross-boundary negatives and ordinary full positives unchanged |
| Surviving fragment | DynamicTocSpan, TocParagraphInsertion, factored bounds/helper | Current model/physical XML/accepted path, begin/end/max/min | Both boundaries/wrappers/BOM/multiple TOCs |
| Marker/namespace proof | Current marker projection, toc_bookmark_marker_offsets and DynamicXmlElement scopes | Current actual pair, no local-name/raw-text substitution | Alias/foreign/malformed/source-bound negatives |
| Entry writers | render_toc_entries, existing target/page replacement | Hyperlink plus PAGEREF, hyperlink-only and target-free | Selected id/name referenced consistently, page resolves |
| Placement/repairs | insert_toc_bookmarks_xml/end_boundary_bookmark_starts/dynamic_toc_replacement/relocation | Preserve original pairs, qualified wrapper topology | Retained markers/public bookmarks after repeat/reopen |
| Python/CLI | Existing Native delegated rebuild surfaces | Same report/no-op/output contracts, no new method | Actual final installed/CLI same-input proof |
| Source/resource/final | Existing current/source producer and F286 integrated overlay | Actual coordinate/copy/role checks, no quota/font/locale changes | Scoped composition and final whole-source riders |

## Behavior contracts

| Case | Required observation | Existing evidence | Pending proof |
|---|---|---|---|
| Original T5 unchanged repetition | Initial required pair then stable target/count/XML, bookmark_count0 on repeats |16actual Base/F343fixed XML observations show old growth | Actual F343-composed asserting RED/GREEN |
| Whole paragraph versus fragment | Partial target remains ineligible as whole, exact survivor eligible separately | Existing strict source and HLD12 regressions | Direct independent physical extent tests |
| Multiple exact nested pairs | First source-order eligible pair reused, all older pairs retained | Actual5/6/7/8nested saved topology | New selection/author/provenance assertions |
| Changed current payload | Reuse only if current pair still complete, otherwise one required new target then stable | No new executions | Actual mutation and subsequent repeat matrix |
| Invalid/foreign/current source | Existing validation/refusal/opaque behavior, no borrowed coordinate or namespace promotion | Current code/spec | Representative actual model/Source bounds and role controls |

## Acceptance criteria

| ID | Concrete input/consumer | Required observation | Local discriminator | Final/pending |
|---|---|---|---|---|
| A1 | Original T5 w/ns0, unchanged4rounds on actual provider source | First needed repair allowed, subsequent same id/name/main XML and bookmark count, report new allocations0 | fx359_unchanged_toc_fragment_reuses_its_actual_target, old growth semantic RED | Representative prototype unperformed |
| A2 | Existing accumulated pairs5..8 plus author-named exact pair | First eligible physical start selected, every old marker/id/name preserved, no prefix deletion/renaming | Exact independently located target/marker vector | No new raw execution claim |
| A3 | Begin/end/first/last and shared-boundary multiple TOCs | Actual existing surviving interval, one target for same fragment, no other owner's ordinal reused | Physical min/max bounds, distinct owner/collision falsifiers | Current provider composition due |
| A4 | Whole-paragraph full and partial markers with earlier real Content | Old whole-paragraph strictness and source-order selection unchanged | Existing strict controls plus disable-predicate mutant | No waiver for boundary heading |
| A5 | Authored retained fragment target and competing new source allocation | Reused name/id reserved before new allocation, no alias/collision or pointless authored rename | Reordered source set and live versus reopened source | Actual allocator integration pending |
| A6 | Hyperlink, accepted insertion/control wrapped end marker | Exact current fragment/pair, wrapper source/attrs retained, no dangling generated target | Existing wrapper tests extended to unchanged repeats and marker-insensitive edges | Prototype current physical proof due |
| A7 | Hyperlink+PAGEREF, hyperlink-only and target-free | Both targets same selected name when required, target-free new bookmark_count0 with original repairs intact | Actual entry/public bookmark/page observation | Final installedPython/CLI/native riders |
| A8 | Add/change/delete heading/payload/marker inputs | Reuse if complete under current source, allocate only when old pair incomplete and then stabilize, preserve external references | Current source mutation then two unchanged repeats | No text-equality authority |
| A9 | Duplicate/unmatched/reversed/crossing/partial/empty/foreign lookalikes | Existing exact validation/repair/opaque outcomes, invalid candidate never weakens whole-part policy | Positive controls plus independently wrong pair/source bounds | No new blanket crossing refusal |
| A10 | Marker-only/indentation/accepted envelope versus comments/PI/raw/real payload outside pair | Only stated nonpayload syntax may be skipped, complete retained payload enclosed | Direct fragment tests with exact bytes/known current owners | No normalized-text shortcut |
| A11 | Same paragraph index in another control/revision/current source, BOM/alias/local rebound | Actual matched physical source/owner, no stale range/namespace promotion | Independent byte positions and paired model/physical witnesses | Actual F343/source integration pending |
| A12 | Save/reopen and live repeated rebuild, public bookmarks and external links | Stable target/id/text/page and marker inventory, old external targets retained | Actual Native calls and known expected targets, not writer self-oracle | Word/native final pending |
| A13 | Original valid marker history/new allocations/resource edge | Input-bounded traversal, no hidden materialization/quota/Original renewal, checked ID/name exhaustion unchanged | Actual indexed-work/source controls and exact affected source restore | Final F286/source/Native risk union |
| A14 | Current public counts/diagnostics/CLI/Python/no-TOC and other TOCs | Existing APIs/order/unsupported cases unchanged, no unexplained repin | Affected existing Native regressions and final same-input delegates | No public API/locale/font/version change |

All new A rows are unperformed. The ordinary uniquely eligible source gets a concrete0-or-1target decision. Existing malformed or multiple incompatible fragment states cannot be waved away by a broad aggregate success.

## Test matrix

### Meaningful variants and coverage

| Family | Required variants | Wrong implementation rejected |
|---|---|---|
| Unchanged actual repeat | Original w/ns0, live and save/reopen,1then3further updates | Always allocate, unstable chosen marker, process0-asGREEN |
| Nested exact targets | Historical5..8, producer name, arbitrary generated-looking foreign name, different source order | Lowest ID/name/prefix/current-link/shortest guess instead of actual first eligible start |
| Boundaries/TOCs | Begin/end and shared paragraphs, multiple supported/unsupported TOCs, same/different actual fragments | Use only one span/incorrect paragraph key or include consumed field payload |
| Owner/wrapper | Direct/hyperlink/insertion/control, opaque/foreign/deleted/invalid wrappers | Arbitrary ancestor/local-name promotion or borrowed run ordinal |
| Complete extent | Extra prefix/suffix run, tab/break/Field/raw sibling/comment/PI, valid markers and indentation | Normalize text, ignore opaque payload or relax whole-paragraph rule |
| Identity reservation | Authored reused target and earlier/later new allocation, max IDs and name collision | Preserve reuse but allocate same name elsewhere, rename selected authored target |
| Changed fragments | Edit text inside pair, add payload outside, remove heading, move source/marker | Cached signature/text equality, unnecessary allocation or destructive cleanup |
| Modes/current source | Link-page/link-only/target-free, aliases/BOM/new model/package | New target-free bookmarks, stale offsets or changed namespace/source authority |

| Mutant | Required killer |
|---|---|
| M1 | Bypass exact fragment lookup. A1restores actual repeated allocations and67byte growth |
| M2 | Relax whole_paragraph_bookmark_ids Content enclosure. A4earlier field/control/content partial markers fail |
| M3 | Choose lowest ID, generated prefix, shortest range or current hyperlink instead of source order. A2reordered nested/producer cases fail |
| M4 | Accept a matching title or same paragraph/run ordinal without owner/source proof. A3/A8/A11foreign/current-owner falsifiers fail |
| M5 | Ignore before/after surviving bounds or a real/opaque payload atom. A9/A10partial/field-boundary/unknown controls fail |
| M6 | Ignore all wrapper syntax without qualified accepted envelope. A6/A11foreign/malformed/scope controls fail |
| M7 | Reuse name without reserving it before allocations, or rename authored reused target. A5competing new-source/live state fails |
| M8 | Delete old _Toc markers or overwrite their IDs. A2/A12external/public original target and exact XML vectors fail |
| M9 | Add target in target-free mode or bind hyperlink/PAGEREF differently. A7entry/count/page controls fail |
| M10 | Cache fragments across source/namespace edits or lose physical displacement. A8/A11changed source/BOM positions fail |
| M11 | Rescan all pairs against all text or add unmetered copy/renew authority. A13real work/source role and growing history controls fail |

These are future required semantic variants, not actual kills. A compile error is not RED, and equivalent mutants need an actual alternative discriminator. Existing strictness tests are controls until an intentionally wrong variant fails them. Do not re-record expected hashes or delete hard cases to make reuse pass.

## Test plan

Regression gate, tests in existing crates/rdocx/tests/regression_test.rs and direct private helper tests in existing field.rs module only. No new test file/binary, product module or public type. Extend toc_rebuild_targets_post_end_text_inside_each_accepted_wrapper, whole-boundary/partial/repair modes and first-marker regressions. Add fx359_unchanged_toc_fragment_reuses_its_actual_target and fx359_fragment_pair_requires_complete_current_physical_owner as asserting cases, not a printer whose process exit is accepted as success.

First actual prototype after source lease must use approved F343 composition, exact source/config/manifest/cwd and one exclusive target per tree. Preserve original16XML observations. Reproduce old repeated allocation with unchanged-source public tests before repair. Independently supply fragment/marker byte coordinates in direct tests, inspect actual saved qualified XML/public bookmarks and observe deterministic PAGEREF pages. A second call that merely succeeds is insufficient: assert zero new allocations, stable selected id/name/full marker vector and unchanged main XML. Retain whole-paragraph false positives as failing negative variants.

After reviewed helper implementation, execute focused GREEN, exact mutable variants and restoration, earned existing controls and source role/copy checks. Name actual commands and profiles in receipts, using locked/offline/jobs2/stack8388608 and pinned toolchain/Python. Scope cargo test to fx359/private tests and earned existing-entrypoint filters, plus fmt/check/strict changed-crate clippy/prose/adapters. No broad suite/native application/timing/RSS per worker.

A genuine LOCAL checkpoint, if explicitly approved for a dependency-prefix use, requires A1-A14actual local source-bound proofs/controls, independent0defects0smells0nitpicks microscope, exact integrated ancestry and status-policy checks. No plan/review status alone qualifies. All final Native/Python/Word/CLI/source/hash49/CI/three-host and applicable F286 performance riders remain due on final source. Do not rerun final measurements to settle source-only paperwork or call an old F343artifact a F359current gate.

## HLD impact

- docs/hld/10-bindings-spec.md: state exact eligible surviving boundary-fragment reuse with first-source-marker selection, preserved markers and zero new allocations on unchanged repeat, retaining current public/owner/diagnostic/target-free rules.
- docs/hld/12-testing-strategy.md: extend strict whole-paragraph and fragment tests to stable repeated target/id/count/XML, nested history/author targets, true physical nonmarker extent and reservation/collision/changed-fragment falsifiers.
- docs/hld/04-opc-and-packaging.md: describe current-source fragment qualification and actual staged target reuse without new source authority, preserving every producer marker/opaque sibling and existing paid publication.

No append-only changelog or claim that a draft is built. HLD14 registration already owns its size/dependency and Q81. INT separately corrects the old provenance label through central same-owner records, not this draft rewriting immutable evidence.

## Risk routing

| Trigger | Added obligation |
|---|---|
| Shared semantic identity and actual owner projection | Existing Native/Python/CLI consumers, complete current physical fragment and qualified markers, same-input save/reopen/repeat/page outcomes |
| Parser/serializer and multiple parent contexts | HLD04/HLD06, aliases/BOM/current accepted wrappers, unknown raw preservation and invalid/crossing/partial controls |
| Bounded optimization and cached facts | One actual source index, input-bounded pair selection/reservation, model/package/source mutation invalidation, no text/hash authority or extra full layout |
| No-op/compatibility/metadata | Existing counts/diagnostics/handle policy, explicit intended behavior delta, source-bound status policy and final three-host/hash/native union |

## Hash harness

Expected49entry baseline unchanged and never re-recorded. The actual intentional change is stable existing eligible-fragment target reuse instead of another retained pair. First repair may still allocate. If an existing sample unexpectedly has such a target or an unexplained hash change, classify and review the actual delta under the standing no-rerecord rule before acceptance. No F359harness run or native Word result is claimed.

## Rejected alternatives

- Remove the partial-boundary guard and treat a partial pair as whole paragraph. It weakens the independently correct strict rule.
- Delete generated-looking accumulated bookmarks. Their names/IDs may have external references and carry no deletion authority.
- Use normalized/raw text equality, a _Toc prefix, minimum ID or shortest span. None proves the current selected complete fragment owner.
- Reuse marker offsets across another namespace/model/package or fix BOM independently from F343. Current actual physical source is required.
- Increase Core Field budgets, change locale/fonts or add another layout pass to hide identity growth. Those are not this source-selection repair.

## Open questions

Standing user rulings allow INT adoption of recommendations without another user question. Local IDs are design decisions, not new registered findings.

| ID | Criteria | Recommendation | State |
|---|---|---|---|
| Q-F359-1 | A1-A4/A9/A10 | Add separate exact fragment path using same existing publisher max-end/min-begin bounds and qualified marker-insensitive payload predicate | Recommended, actual representative/private fact layout B1pending |
| Q-F359-2 | A2/A5 | First eligible physical source-start order, grounded in existing first-marker rule, reserve retained names before any allocation and keep exact reused authored id/name | Recommended deterministic policy, allocator/source prototype due |
| Q-F359-3 | A6/A10/A11 | Skip only validated markers, nontext indentation and actual admitted structural envelope, retain all other payload atoms | Recommended exact semantic boundary, wrapper/partial-run Source proof B2pending |
| Q-F359-4 | A3/A7/A8 | One target for same actual fragment, changed content can reuse when complete, target-free allocation remains0 | Recommended, multiple-source/current identity prototype due |
| Q-F359-5 | A1/A12/A14 | Stable unchanged repeat, existing no-op/diagnostic/binding contracts without new handle policy | Registered direction, actual public asserts pending |
| Q-F359-6 | Evidence | Disclose unsupported old908label, actual JSON1a522label and new exact delimited a717comparison, preserve all immutable records | INT owns central same-owner provenance correction, runtime16observations unchanged |

B1 actual approved-provider representative prototype and exact shared helper/fact fields, B2 current model/source/accepted-wrapper/partial-run physical binding, B3 authored-name reservation/multiple-TOC/target mode and Source/resource composition. All are approval blockers until demonstrated, not answered by headings or guessed shortest geometry.

## Implementation checklist

- [ ] INT adopts/revises exact fragment/selection/nonpayload/reservation recommendations and closes provenance disposition without altering old evidence.
- [ ] Coordinated prototype lease, approved F343 composition, authenticated exclusive trees/targets and actual B1-B3proof.
- [ ] Independent contract review by another actual agent, then INT approval. This designer cannot review its own plan.
- [ ] Claim only after actual F343 completion and required policy/source ancestry, capture real Base semantic RED/controls before repair.
- [ ] Existing-file shared bounds/eligibility/index/reservation implementation with all old marker/predicate/target mode rules preserved.
- [ ] Focused GREEN/meaningful mutants/exact restoration, source/resource and affected existing controls, listed HLD updates.
- [ ] Independent microscope until0defects0smells0nitpicks, source-bound scoped gate and normal prepare/integrate.
- [ ] Final integrated Native/Python/CLI/Word/source/hash/CI/three-host/risk qualification and delivery ledgers. No push, tag or baseline shortcut.

## Contract closure

All original boundary/namespace/wrapper/multiple-target/multiple-TOC/changed-fragment modes, complete physical owner proof, original marker preservation, target/reference/count/resource and public API obligations remain explicit. Concrete existing callers and proposed private signatures are named. The exact source-aware fact layout and representative B1-B3proof are unverified, so this is not approval-ready. No product prototype/fixed GREEN/mutant/independent approval/LOCAL/final gate or new finding is claimed. End of normal phase is the new full-design-HANDOVER.md.

## INT draft adoption

The INT adopts the exact-fragment lookup, physical first-marker choice, qualified nonpayload boundary, retained-name reservation and target-free recommendations under the standing user ruling. Q-S961-INT-89 has corrected the central evidence labels without altering immutable records. B1-B3 remain hard approval blockers. No prototype, independent verdict or provider completion is supplied by adoption.

## Live repeated rebuild intake, Q-S961-INT-99

The tests-first current-source prototype compiles successfully, then both live
w/ns0cases fail on their first unchanged repeat with an unresolved page target
_Toc1. The actual public call is regression_test.rs:423065 in the preserved
prototype. Current field.rs:4000and14725contain that error text in distinct
placeholder and deterministic-page checks. At that intake the originating branch and cause
were unproved. The actual later causal diagnostic is recorded below. This is separate from the two reopened cases, which complete
all four rounds and demonstrate67bytes of growth per round, changing targets
_Toc5through_Toc8. Neither outcome is called GREEN or substituted for the other.

The INT registers the live refusal under existing S96.1F359A12/A5/B3, preserving
the exact live/reopen input and all A1-A14requirements. No duplicate story or
unrelated invariant is added. Adopt a minimal current-fragment/target identity
repair after tracing actual staged source, model, identifier provenance,
authored-name reservation and page resolution. Keep both live cases admitted,
all original markers, real PAGEREF/page behavior, atomic staging and existing
Source work. Do not remove a page target, force a constant page or replace live
acceptance with reopened observations. A cause outside this contract requires
separate finding intake before broadening.

Preserved tests-only artifacteb5176eband15filemanifestef0afd6aidentify compiler0,
actual0PASS4FAILand eight completed reopened observations. Production is exact
the reviewed F343source union and has not been repaired. Source is returned.
Independent contract review, complete B1-B3proof, all eleven meaningful mutants,
normal claim/implementation review and every final gate remain pending. The
existing F343known67repeat expectation changes only as an explicit F359-owned
behavior correction after actual proof, retaining its first50vectors and
586part-byte/namespace comparisons. No baseline recording or final acceptance.

## Shared staged preparation provider F366

Q-S961-INT-100 registers F366 after actual paired depth31 noncompletion and literal-marker diagnosis. The45-second probes enter staged Native preparation before any TOC XML capture, scanners, layout or new fragment index. Its inner cause remains unknown. Complete preparation body234ae1cb matches current canonical source, without claiming fresh canonical execution. F366has no reverse dependency. Approval needs its approved contract and claim needs its integrated genuine LOCAL completion. Retain every depth/current-source acceptance and historical receipt. Do not skip this fixture, weaken Source/resource limits, repin67growth or count the timeout as an accepted output.

## Current completed providers and retained prototype applicability

Normal INT factual reconciliation after read-only current-source readiness. Current Fielda90eaa01, Native73951343, lower document3863ab1f and revision0b149688 contain actual completed F343 and F366 source ancestors. F366 completed LOCAL metadataa73fa605 retains every final rider. No F359 readiness or final performance result follows from that provider. The old physical private tree is predecessorFieldd3a3f9f9/Native278014d5/lower151bfe73/revision3edc07ff/regression107d2861. Saved candidate7321 in immutable checkpoint12 is not its active source. Never restore that entire old Field or Native file over current providers.

Actual diagnostic packet design-2/diagnostic-1, compiler0/child101 on preservedf3003b69, distinguishes both aliases. Initial live repeat treats retained names as authored, excludes them from allocator occupancy and allocates newID5 with retained name_Toc1. Actual qualified pre-page XML has two starts named_Toc1 on IDs5and1. The deterministic map omits this ambiguous name and the captured placeholder_lookup site refuses. The other deterministic invalid-target branch did not originate the refusal. Reopened inputs retain occupied names and allocate unique_Toc5through8, giving67bytes growth per call. This is an actual trace of the shared forced-allocation/name-reservation cause, not authority to change lower page uniqueness or clear provenance.

Actual direct candidate91973772, compiler0 on each existing regression/lib artifact, passes all4original T5 tests and16direct rows. Its16live/reopened repeat observations have0allocations,8marker events,0XML delta and stable_Toc1. Direct independent physical bounds, copied-XML allocation and wrong model-owner controls are partial source proofs. Candidate7321 later passes32accepted-wrapper admissions/128stable repeats and28legacy calls. Only20shallow nested admissions completed before depth31 preparation noncompletion. All nested repeats, remaining deep admissions, current edit, depth33 and dependent private/index/partial-atom cases were unreached on that artifact. Original compile failure, exact diagnostic Source, timeout and all partial packets remain immutable, with no aggregate success or current-prefix qualification inferred.

B1 now has actual representative direct paired RED/GREEN and concrete borrowed fact layout. Complete first-marker/history/shared-boundary/current-prefix evidence remains due. B2 current accepted physical-owner/wrapper/partial-atom correspondence, same-shaped sourceA/modelB factory falsifiers, actual staging-origin lineage, unknown/comment/PI payload and previously unreached deep/current controls remain hard blockers. Structural path/run equality alone does not prove common origin. B3 reservation order/collisions/history/multipleTOCs/target modes/exhaustion and deterministic work remain open. The candidate's three counters omit geometry span scans, model projections and path-storage work. Shared min/max geometry must be indexed once rather than rescanned per source, with actual scan/projection/storage observations. No linearity claim is earned by constant entry counters or the passing P1 subset.

Next bounded tests-first prototype must begin with a fresh committed current canonical export and its NEW exclusive target, after INT assigns an available product Source slot. Port only existing-entrypoint public assertions first, preserving all current F366 code/tests and every other compiled input. Capture current Base admission and repeat outcomes separately for original4 and wrapper32, retaining live refusal versus reopened growth distinctions. No new helper absence, old artifact or timeout is a semantic RED. Freeze Source during actual guarded Cargo. Only after those outcomes may INT separately authorize the owned Field hunks, private tests and current geometry/index repair. Existing current production Native/lower files remain exact. Batch related cases, run quick coherence before bounded deep cases, retain exact inputs/config/artifacts/results, and return on any unproved outside cause.

Complete A1-A14, B1-B3, eleven meaningful compiled mutants/restoration, strict earned gates and independent contract review remain required before formal approval/claim. Original F343known67 remains unchanged until the later labelled F359 behavior correction deliberately changes only the repaired T5 repeat expectation to0 after actual proof, preserving its50first-mode vectors and586part comparisons. All final Native/Python/CLI/Word/Source/hash49/hostedCI/three-hostSemVer/F286/fullverification/review/delivery remain pending. Plan stays draft. This reconciliation grants no Source, Cargo, target, approval, LOCAL or final acceptance.

## Actual current-prefix RED and owned-hunk prototype scope

INT read complete current-prefix tests1 handoverd49d095f and authenticated527members manifest4f1d1f82. Committed producer07841600 and5040catalog/358inputs include completed F343/F366 ancestors, with current Fielda90/Native7395/lower3863/revision0b149. Actual compiler0/artifact279a877a, T5child101 fourFAIL and wrapperchild101 oneFAIL, no timeouts. All36admissions and90repeat outcomes are retained with126XML files. T5live2 refuse at the first repeat and only historical previous-success saved XML is observed, not actual in-memory/pre-call atomicity. Reopened8grow67/134/201/268. Wrapperlive16 retain original saved-mainXML equality on refusal and reopened64grow identically. Source/currentF366/known67 prefix remains exact. Every result is semantic RED, no current fix or index proof.

Authorize the next bounded design prototype in the SAME fresh current tree/exclusive target, existing field.rs and regression entrypoint only. Apply only the owned candidate7321 hunks to authenticated current Fielda90, preserving protected current helpers and every Native/lower/revision/config input. Do not replace an old complete file. First prove the patch's original-side bytes and ownership against current source. Retain actual diff and protected helper guards. The newly owned source-token scanner and strict whole-paragraph refactor need explicit review, not assumed equality. Add the previously frozen existing-module coherence/partial-atom and public nested/current-edit/depth controls without deleting or weakening original desired assertions. T5 observation labels must truthfully say historical saved-XML comparison, while retaining exact prior evidence and the original public call sequence.

Freeze Source before one batched lib/regression compiler. Positively list all selected groups. Run independent quick direct/coherence controls before bounded public direct/wrapper/nested31-32/current-edit/depth33 groups, retaining each actual result even if another independent semantic group fails. Supervise only verified own children under declared bounds, with timeout distinct from semantic output. Do not print recursive models or claim counters that omit real work. Current Source/model factory lineage, copied-owner negatives, opaque/comment/PI partial atoms and previously unreached cases remain hard acceptance, not an admission waiver.

This grant includes no geometry/work-bound repair, broader production policy, Native/lower source edit, Source authority, quota, public API or known67 expectation change. The old three index counters do not prove B3. Any failure or new outside cause returns to INT with unchanged assertions and exact artifacts. Complete current B1-B3, actual indexed geometry/projection/storage work, eleven mutants, independent contract review, formal claim and every final rider remain pending. Plan stays draft, no formal implementation/LOCAL completion is inferred from this bounded prototype.

## Current2 actual outcomes and proposed same-operation factory

INT read complete current2 handoverfaf84fbf and authenticated591members manifest007c79c3. Actual batched compiler0, lib93e6cd77/regression2729f4bd. Twelve functions pass, one private factory assertion fails, all own children return/reap with no timeout. Original public4 has16stable repeats, wrappers32have128stable repeats, nested28have112stable repeats including31/32, current typed edit and depth33 existing refusal pass, plus direct16/priorcoherence3/partial/legacy28. All current Native/lower/revision inputs and known67 remain exact. The new same-shaped SourceA/modelB case really returns Some(7,Chosen) instead ofNone despite correct distinct-owner/equal-geometry premises. Structural shape is not lineage. Passing cross-index checks do not validate the raw factory that assembled them.

INT adopts a bounded design-prototype refinement, not approval or Source authority. Replace the independently supplied XML/body/state factory with actual same-operation construction in existing field.rs. Proposed private owned TocRebuildInput holds the already-needed staged candidate Document and captured XML Vec. capture(candidate) moves the existing clone_for_staging result, performs exactly the original prepare_staged_package(None), then the original package-part get/to_vec capture. It accepts no independent XML/body/state and creates no extra payload clone. Original scan/simple-diagnostic/no-span/simple-conversion/all-None work and return/reopen points remain in their original order.

On the actual accepted dynamic branch, project(self) performs the existing prepare_semantic_body_projection then inspect_toc_bookmarks using its OWN candidate body and captured XML, returning private TocProjectedRebuild with those owned existing values and bookmark state. These two stages do actual producer/projection work, not forwarding wrappers or optional state flags. Existing layout, discovery, diagnostics, style changes and flush remain exactly ordered. No source recapture, extra parser, equality-as-authority, second preparation or new source permission is selected. The style helper changes styles, layout reads, and flush does not replace the operation with an unrelated body. Audit those actual caller invariants, do not merely stamp arbitrary inspect(body,xml) inputs.

The projected operation exposes fragment_index on its borrowed self. It derives actual XML/body/bookmark state internally and replaces the raw four-input semantic factory, with no alternative raw tuple trust entry. Physical byte scanning may remain a separate byte-only helper. Existing rebuilt-span geometry remains a checked geometry input at its current point, never model/Source identity. The index and fragments borrow the operation only within the retained-fragments block. Only owned selected ID/name results escape before later mutable allocation/publication. No new public API, module, field role, quota, identity token, persistent pointer stamp or payload copy is allowed.

Preserve the current2 raw-cross semantic failure as immutable proof. Removing a raw tuple API is not runtime GREEN. Adapt that case to real independently captured/projected A and B operations, retaining same-shaped text/marker/owner premises and both coherent selections, then reject actual A-index/B-fragment and B-index/A-fragment at the remaining callable boundary. Also set current model B on actual SourceA package BEFORE capture using the real supported edit path: existing preparation must publish B, and actual captured bytes/model/index must prove B rather than refusing a valid current edit. Keep actual current context after style flush, Source allocation lifetimes and cross-owner controls explicit. Disclose every old factory-call adaptation, retaining old fixtures/desired invariants and exact before-images, no absent-signature or compile failure as proof.

Next bounded scope is only this origin construction and necessary existing tests in field.rs/regression. Preserve the old public4/wrappers32/nested28/deep31-32/current-edit/depth33/direct16/partial/P6/legacy28 acceptance, add captured-current/coherent-cross-operation and no-span/all-None/simple-conversion/error-order controls, and batch actual lib/regression evidence after Source freeze. B3 geometry pre-indexing, full counters/projection/path storage, all eleven mutants, independent whole contract/microscope, formal claim and every final rider remain hard pending. A recipe or context address does not grant writer/Source authority, and no prototype outcome is yet supplied for this refinement.

## Actual same-operation factory qualification

INT authenticated current3 all615members manifest3268a1d1 and handover6deb8f66. One actual compiler0 produces lib121dc43f/regression615c52ff. The initial sandbox supervisor cannot launch ps after direct16 starts, so its PASS log without a waited-child receipt remains unqualified supervision. Authorized runtime-only recovery uses those SAME artifacts, no Cargo rerun or Source edit. All15qualified groups return0,18functionsPASS, no timeouts, each child verified and waited. Public4/wrappers32/nested28 retain16/128/112stable repeats, including all eight31/32forms, plus current edit, depth33 existing refusal and old controls. Real A/B operation selection, crossed-fragment refusal, current modelB-before-capture/after-flush and early no-span/all-None/simple conversion/error controls pass.

Actual independent nonauthor factory-aspect reportc6b6a710 records0defects0smells0nitpicks within that aspect. It independently authenticates both591/615packets, the complete main-pipeline inverse and actual producer/caller/lifetime tests. No raw tuple trust entry, extra producer/parse/copy, permission, role or quota is added. This is not the full F359 contract or implementation microscope. Complete source-order/history/shared boundaries, remaining opaque/property/partial provenance, B3 reservation/collisions/modes/exhaustion/actual geometry-projection-path work, eleven mutants, strict gates/HLD/formal claim and every final rider remain pending. Plan stays draft and known67 remains unchanged.

## INT bounded remaining-matrix and actual-work observation phase

INT adopts the ended author's read-only readiness recipe after actual product3 and independent factory-aspect closure. The next bounded design-prototype phase is TESTS ONLY in the same current-prefix tree and exclusive target. Keep the same-operation factory, every production decision, all current provider helpers and known67 expectations exact. Existing field.rs test instrumentation may count actual visited span endpoints, scanned XML events/bytes, emitted projection elements/capacities, copied path elements, cloned namespace entries/UTF8 bytes, retained metadata, candidate/marker/payload probes, elected-name copies and real suffix/reservation/allocation work. Counters belong at the actual work sites under test configuration. Entry constants and invocation counts alone do not prove internal work or linearity. No production geometry fix, new public hook, quota, Source authority, Native/lower edit or new file/module is authorized.

Cover remaining A1-A14 discriminators in existing lib/regression modules: independently ordered historical pairs and external references, producer names and ineligible first markers, genuinely authored retained targets with competing earlier allocation through the real live public sequence, multiple TOCs/shared boundaries/distinct owners, all three target modes, accepted owner/property envelopes versus enclosed/outside opaque atoms, current payload/heading/marker/owner changes, namespace rebinding, actual validation order and checked exhaustion. Establish typed admission and physical premises first. Preserve every original desired assertion and actual call order. A malformed fixture or unsupported ingress is neither a rebuild failure nor a repair. Name-cursor maximum tests are private boundary tests, not fabricated public billions-of-names exhaustion. Target-free candidate work needs actual observation before any correction is selected.

Use independent growing paragraph, history and TOC families, then owner depth and namespace breadth. Report actual geometry/span work, projection outputs and storage, path/namespace copies and retained bytes separately from inherited preparation/layout/discovery/publication. Derive expected cardinalities independently. Preserve Source before-images, exact instrumentation delta and all unaffected-input guards. Freeze Source before one batched existing lib/regression build, positively list membership, and execute independent bounded groups using an escalated process supervisor from its first launch. Preserve every failure and applicable original18 controls. Semantic opt1 supplies no timing/RSS claim. Stop and return sealed evidence before any product repair, even if a new discriminator fails.

A possible later operation-local shared geometry index is a proposal only. It would fold each span endpoint once and reuse the already required paragraph scan for selection/allocation/insertion, preserving missing-paragraph then selected-interval error priority and actual owner authority. It is not approved or granted by this tests-only phase. Any omitted or unacceptable growth returns to INT before broadening. Full B1-B3, eleven meaningful compiled mutants, independent complete contract/microscope, strict/HLD, formal lifecycle, separately labelled known67 correction and every final integrated rider remain pending.

## Actual remaining-matrix tests4 and bounded causal follow-up

INT read complete tests4 handover52ae8d58 and observation limits, authenticated652members manifest6278e062, both actual libb2a112b4/regressiond86bcce4 and34waited runtime groups. One compiler0,34test functionsPASS and3FAIL, no timeout or rerun. Original18controls and7existing Source guards pass. Source remains tests-only d9a81582/a86c12b0, with complete inverse to product3Field246a, originalcfd03regression prefix and other356inputs exact. No product repair or current acceptance is supplied.

Actual history24cases/96stable repeats, shared-boundary12rows/48repeats plus mixed-unsupported4,30enclosed/outside atom rows, both genuine-authored reservation orders, mutations5/20repeats, namespace/max-ID and validation/priority controls pass. Remaining geometry observes27independent paragraph/history/TOC rows and12inline-depth/namespace rows. Existing predicates actually perform2times physicalParagraphs times TOCs, largest1440inspections versus24endpoint-fold target. Target-free index pair work is observed separately. Logical projection/path/namespace storage and copy counts are bounded observations, excluding unmeasured lower internals, allocator/RSS and arbitrary deep block hierarchies. No universal XML-linear claim follows.

Two admitted sdtPr fixtures selectSome7Chosen versus binding desiredNone. All30atom rows and the qualified-alias envelope pass. Actual captured property bytes need a stronger premise before selecting a remedy. A missing-author revision separately refuses during original project/inspect before selection, so it is a constructor/preparation premise failure, not selector semantic RED. Preserve those distinctions and the desiredNone expectations. No schema/admission waiver or product source change is adopted from these outcomes.

All8public competing-allocation rows admit and initial reservation/target/count assertions pass. Four reopened variants remain stable. Four LIVE first repeats retain boundary_Toc1ID2 and pass new-allocation assertions, but the NEW whole-paragraph_Toc2 changesID1to3. INT independently compares all4actual XML pairs and confirms exactly two single-character ID differences per pair. This does not identify the responsible stage, establish predecessor shipping behavior or authorize a whole-paragraph repair. Preserve original live call order and complete XML assertions, without extra saves or invented provenance. Read-only readiness5 must isolate actual capture/preparation/flush/model/package/registry facts and a minimal causal discriminator before attribution or Source broadening.

Next phases remain separately bounded: propose the one-operation shared geometry fold with existing lazy error order, strengthen actual property admission/capture premises, and investigate the live ID change. Current sealed factory, whole-paragraph strictness, current Native7395/F366/lower/Core/Source permissions and known67 remain exact. No Source continuation, full B1-B3 closure, formal approval/claim, eleven mutants, strict/HLD, independent complete review or final acceptance follows tests4. All final integrated riders remain pending.

## INT readiness5 adoption and tests-only property and ID observations

INT read complete readiness5 handovera327f6b9 and recipe343ea980, authenticated all4members manifest67509b0c, and adopts the proposed P/I tests-only batch before any geometry, property or ID repair. The G proposal remains a future bounded product phase. Its optional extrema must preserve original endpoint values and lazy error priority, not clamp against paragraph defaults or reuse geometry across rewritten XML. No G Source grant follows this note.

The next permitted prototype files are existing field.rs and regression_test.rs test modules plus inert cfg(test) observations in current Native document.rs. Every new observation or helper must have an exact removal proof recovering complete current d9a81582Field and73951343Native, with originala86c12b0regression bodies and live save/rebuild sequence preserved. All remaining355compiler inputs, lower/Core/revision/provider Source and known67 stay exact. No production API, stage order, preparation, canonicalization, registry, provenance, validation, allocator or factory change is permitted. Do not add a public metadata forwarder, fault hook, extra model serialization, save, prepare, layout, validation or projection merely to observe state.

P must first prove the actual captured qualified sdtPr child bytes and position outside the selected pair, actual current typed CT_P/CT_Sdt/content-run owner and marker correspondence for both binding desiredNone cases. Keep the qualified-alias positive partner. Separately pin the missing-author revision's existing project/inspect refusal at its actual first stage and add the required-author partner. This corrects a constructor premise classification, with no schema widening, blanket refusal or changed propertyNone expectation.

I observes already computed primitive values at the original clone/capture/preparation/flush, general/TOC ID remap, reopen/reconcile/restore and to_bytes normalized/install boundaries. Record bookmark, preserved, authored and authored-TOC sets separately, plus names, actual map decisions and package/model IDs. Addresses, bytes and hashes remain diagnostics, never ownership or Source authority. Preserve EVERY existing document_xml/to_bytes call used by signatures/baseline/post-repeat as well as rebuild calls.

Native cfg(test) hooks do not run in the normal regression artifact. A private-lib causal mirror must first reproduce the exact original public fixture, package seed/opening, calls, saves and actual ID pattern under its own producer. Its qualification of the historical bad pattern is diagnostic evidence, not an intended-success test or repaired behavior. Keep original normal-regression complete-XML assertions unchanged and selected. If the mirror diverges, report the cfg/input split and stop causal inference. Diagnostic observers/mirror remain separately removable before any shipping qualification, with immutable failure evidence retained. No outside owner or new story is assigned before actual earliest-transition proof and a current canonical/predecessor discriminator.

Freeze Source before one batched existing lib/regression compiler, positively list bounded P/I and original affected controls, preserve independent failures and escalation-safe process/artifact/source receipts. Old geometry predicates and all39growth rows remain uncorrected and honestly attributed. Any premise, preservation, cfg or unexpected Source failure returns to INT before repair. No automatic Source continuation, full B1-B3 closure, formal claim, independent whole review or final acceptance is supplied. All final riders remain pending.

## INT authenticated predecessor discriminator scope8

INT read complete readiness8 handover5a391d6c and recipe37e75ec6. They authenticate committed07841600cd435ee7cf17db22140e064b24bca313 as the proposed actual predecessor, with no execution yet. Its Native73951343, Fielda90eaa01 and regression6843dfe4 are exact Git blobs, with other355compiler inputs and5037catalog paths equal to PI7. No current canonical or predecessor execution is yet claimed. The next bounded phase temporarily installs this authentic predecessor for one public-only counterfactual, then restores the complete PI7 source. This is neither a port of old prototype files into shipping code nor a product repair.

Before mutation, durably preserve and independently verify the complete3current files and all358PI7input hashes in both custody and a new private packet. Reserve the same physical tree's exclusive target and the restoration Source slot for the entire transaction. Install only the3exact committed blobs and append ONE existing-regression-entrypoint test. No new test file/module, history operation, flag/marker/ID/provenance injection or private helper API. Verify every other input against078. Freeze Source before one selected regression build and bounded public execution. After every child ends, restore ALL358PI7inputs exactly and preserve both producer identities/artifacts. No restored-prefix rerun or Source continuation follows automatically.

The public fixture has ordinary Earlier Heading1 then Later Heading2 paragraphs, followed by two independently bounded nonheading TOCs requesting2-2 then1-1. Actual typed/source admission, two entries/targets and reverse physical/request order are required premises. No heading shares a field boundary, and no F359factory/index/fragment policy is present. Perform exactly one intended first save, one unchanged LIVE rebuild and one second save using current public APIs and existing output-inspection facilities. Require intended stable full saved XML, marker/target/page vectors, zero new targets and unchanged inventory across the repeated saved result. Preserve any actual post-admission error at its precise stage.

A first save can perform existing ID normalization. Record first-saved versus current live IDs diagnostically, but do not count that alone as a new contract failure without an explicit existing invariant. The deciding assertion is the unchanged rebuild/second saved result after the first saved baseline, not a new demand that this test redefine normalization or self-install policy. Accumulate remaining observations without adding hidden saves, reopening the live receiver or replacing intended stability with a historical bad-pattern expectation.

The qualified PI7stage evidence shows a remap permutation with both model IDs retained but registry membership lost. This remains producer-scoped until the actual predecessor discriminator is read and attributed by INT. No outside owner/story registration, Native/Field fix, geometry/property repair, approval, formal claim or final gate is granted by this scope. Failed admission or compilation is not semantic RED. All existing PI7failures, originals, known67 and final obligations remain binding.

## INT control8 compiler failure and narrow retry9

INT read complete control8 handover466036f8 and authenticated all380manifest members36f9c47a plus all358actual restored PI7inputs. The sole appended public inventory helper expected owned String but BookmarkRef::text returns borrowed str. Compiler101 E0277 precedes every runtime observation. This is a test setup failure, not admission, semantic RED, predecessor proof or a new product finding. The complete failed attempt remains immutable. The controller waited the compiler and restored all358PI7inputs, with no restored-prefix build.

Authorize one separate controlled predecessor retry9 in the same physical tree and exclusive target. Preserve and reauthenticate current PI7inputs before reinstalling the exact same078product blobs and sole appended public test. The ONLY test correction is b.text().to_owned() at that inventory tuple. Preserve all intended premises, calls, two saves and assertions. Freeze source before one selected regression compiler and bounded execution, then wait all children and restore all358PI7inputs exactly even on failure. Reserve a Source slot for restoration throughout. No product, diagnostic cleanup, additional test, expectation change, new API, hidden save, Native fix or automatic further retry. Keep both attempt producers and artifacts distinct. Return sealed actual compiler, membership, semantic and restoration evidence. No outside intake or acceptance follows until INT attributes an actual qualified result. All existing scope8 restrictions and final debt remain binding.

## INT actual PI7 premises and predecessor9 attribution

PI7 handover662c1df5 and485member manifestc52b8511 are authenticated. One compiler0 supports strong captured-property/typed-owner premises: two genuine Some7 versus desiredNone cases remain RED, qualified alias passes, missing-author revision separately refuses at original preparation and its required-author partner passes. The mechanically matched private Native mirror qualifies every original public ID pattern before observers attribute first TOC permutation1to2/2to1 to registry membership collapse. Original normal-regression live failures and geometry39rows remain RED, not fixed. No property, geometry or Native repair is supplied by these observations.

Failed predecessor8 is compiler setup only. Separately granted retry9 changes only borrowed inventory text to owned text, then actually compiles0 and runs101 with no timeout. All389members8c352378, executed artifactab6f962e and all358restored PI7inputs are independently authenticated. Ordinary headings and independently bounded reverse-order TOCs admit2entries/2newtargets/0diagnostics. First save and actual title/style/anchor/PAGEREF/page signatures pass. One unchanged LIVE rebuild refuses ambiguous duplicate bookmarks at frozen regression423309. No second save or downstream comparison is reached. First-save versus live ID normalization remains diagnostic only. The uninstrumented public error does not select among original inspect return sites.

Q105/F371 now owns the outside Native registry permutation repair, registered8cbc486c with actual registration policy256tests2skipped pass. Add it to this draft's formal dependency list and HLD14, without changing any F359 fixture, known67 expectation, fragment selection, original markers, API, Source budget or desired live/reopened acceptance. F371 must independently prove its current-source causal fix and genuine LOCAL completion before this consumer can claim. F359 retains all own property/geometry/factory/fragment and B1-B3 proof, eleven meaningful mutants, full independent contract/microscope, strict/HLD and final union obligations. No Source continuation or formal approval follows attribution.
