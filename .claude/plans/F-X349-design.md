# F-X349, Field-only special-character projection

**Status**: draft
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X337
**Test gate**: regression

Normal design revision2 copied to the canonical plan by INT after complete reading. It stays draft with no approval, implementation or review claim. INT adopts sizeM for the existing field-only scope. This is normal design, not an independent audit. No product or Cargo change in this drafting phase. A later prototype lease is required for executable closure.

## Spec reference

- docs/hld/10-bindings-spec.md:5254-5298, Word chart text export, exact Markdown code behavior and currently declared field projection omission.
- docs/hld/10-bindings-spec.md:3092-3108, Native ordered field cache attachment and properties across reopen, invalid attachment atomicity.
- docs/hld/04-opc-and-packaging.md:49-60, staged cache publication, protected producer topologies, structured field spans and ordinary-save preservation.
- docs/hld/14-development-backlog.md, F-X349 heading and Q-S961-INT-61 acceptance, exact3special display projection and every consumer. SizeM is INT adopted for this draft and reconciled in the shared metadata.
- Current actual provider .claude/plans/F-X337-design.md and HLD10 code Special-vs-literal semantics, not a historical rejected field candidate. The original4618body and seven-case guard remain acceptance, not an inferred general Unicode normalization rule.

## Acceptance and exact compatibility decision

INT adopts Option N from FEASIBILITY.md shaf4f455c5484f6d2526ae19e7bc6813c8abb7ea3d4c1e9b077e0c41a27aab7fba. Field display contributes SpecialCharacter::NoBreakHyphen as U+2011, SoftHyphen as U+00AD and PositionalTab as U+0009. Repair stored/effective result segments, owner cache comparisons, ingress, extraction and all consumers. Do not map literal U+2011 to ASCII. Markdown code maps an actual NoBreakHyphen kind to ASCII hyphen, an actual SoftHyphen to U+00AD, a positional tab to U+0009, and a literal Text U+2011 to unchanged U+2011.

Keep CT_R::content_text, ordinary CT_R::text special arms, ordinary Native Run/RunRef.text, ordinary hyperlink text, literal split offsets and ordinary layout special-item offset rules unchanged. A run containing a complex field intentionally observes its repaired field display. A paragraph/document containing a field intentionally gains the missing field characters. FieldRef display segments, cache strings, comparisons, field evaluation/reference graphs and consumer serialization intentionally change. Do not claim no observable API behavior change. No new public signature, type, doc-hidden public method, dependency, module or feature is proposed. Final SemVer union/F321 includes actual behavioral changes and any later proven necessary API change, without deciding a release version now.

The alternative global content_text substitution is rejected because it changes ordinary Run APIs and the layout counter at engine.rs:2868. Option N must prove ordinary controls unchanged, not merely omit them from its tests.

## Source/provider and existing evidence

DRAFT-SOURCE-PINS.json records current source. Lower text.rs remains893dc32e, Markdown is actual F337b6398b97. F337 actual LOCAL checkpoint2b941326 is done. F335 is also done. The imported provider is the committed current contract, not a rejected historical prototype. Re-pin actual Base before prototype and again before implementation.

The retained read-only lower probe already compiled and ran23 actual cache/preparation states using the authenticated 64-input lower producer and its exact librarydd330cd3. It shows existing APIs preserve actual kinds, clone preparation can recover current nested cache runs while preserving explicit parent overrides, and scalar overrides invalidate original typed facts. It does not prove repaired caches, a shipping exporter, resource bounds or publication changes. Preserve original FEASIBILITY/RESULT and failed initial compilation. This draft adds no product GREEN or fresh execution. No dependency on the retired F331 target is introduced. No library or Cargo target is used in this drafting phase.

## Concrete lower repair, existing text.rs only

Add private field_result_content_text(content: &RunContent) -> &str beside cached_run_display. Match exactly three special kinds to their Unicode scalar strings, then fall back to CT_R::content_text. Existing callers retain their explicit Field, DeletedText and Page/Column-break branches before using this helper. This is a semantic helper with three real branches, not a forwarding wrapper. Preserve complex ingress's intentional unwrapped DeletedText suppression.

Replace exactly seven field-scoped calls, preserving the ordinary eighth call:

| text.rs line | Role | Decision |
|---|---|---|
| 8184 | ordered stored field display segments | field helper |
| 8225 | typed/nested stored field display segments | field helper |
| 8551 | ordered effective nested segments | field helper |
| 8600 | typed effective nested segments | field helper |
| 8943 | cached_runs_display_eq | field helper, same byte-exact comparison |
| 8960 | cached_run_display | field helper |
| 15376 | complex-field result ingress | field helper after existing deletion and page/column exceptions |
| 10000 | ordinary CT_R::text | unchanged legacy content_text |

Add private field_result_paragraph_text(paragraph: &CT_P) -> String using the existing accepted-text traversal with an explicit field-result mode, rather than walking paragraph.runs or rebuilding wrapper order. The mode is private and has two actual callers: ordinary CT_P::accepted_text retains legacy behavior, and the nine field-owner sites select field-result behavior. Carry the mode through existing boundary owner/control/revision/wrapper recursion. Keep the exact accepted policy for deleted/moveFrom, smart tags/custom XML, hyperlinks, nested controls and source wrappers. For each accepted run, retain the current special handling for a simple field and the effective_projected_text branch for complex Field items. Only the three non-Field special-item arms differ in field-result mode. Page/column special treatment in field caches remains at its existing layer, not copied into ordinary text extraction. Never change public CT_P::accepted_text globally to field mode.

Route every one of the nine owner accepted_text calls:

| text.rs line | Role |
|---|---|
| 6521 | ordered set_cached_runs candidate cache publication |
| 6606 | ordered set_cached_runs_with_comment_ranges candidate cache publication |
| 6761 | ordered-normalization unchanged-cache comparison |
| 6803 | explicit scalar requested-cache comparison before replacement |
| 6814 | post-normalization cache construction and requested-complete-display check |
| 7399 | new-result source selection authority comparison |
| 7827 | nested ordered cached projection |
| 11783 | simple ordered ingress cache construction |
| 14667 | retained complex ordered attachment cache construction |

Simple-field extraction is separate from those substitutions. append_current_run_text currently reparses unchanged simple source into plain runs and recursively calls ordinary append_accepted_text at17784 onward. Once the repaired typed Field has a semantic display, use that field's effective_display for the supported simple-field branch, including an unchanged parsed simple source. Preserve malformed/unrecognized wrapper fallback exactly. Never map simple result source through ordinary Run text and lose the repaired characters a second time. Existing source wrapper recursion remains for non-field wrappers. Assert real Native Paragraph/Document and held FieldRef results, not only cached_result.

## Ordered scalar publication and visibility

At replace_ordered_result_text:12256, treat the three newly textual special variants as text-bearing replacement slots alongside Text/Tab/Break. Insert scalar replacement exactly once at the first actual text-bearing slot, remove the old textual specials from every accepted later run, and retain the existing Field-child override/locked-child refusal. Preserve all unrelated Special kinds, raw children, drawings, markers and properties, plus boundary remapping. If the only original text-bearing item is one of the three specials, it is the actual replacement anchor. Empty scalar removes those text-bearing contents. Literal U+2011 Text remains normal text. Candidate publication must match the complete requested scalar exactly, never append retained special characters after it. Existing checked normalization/work accounting and transaction commit stay intact.

cached_runs_need_typed_projection:26806 must include SoftHyphen. A soft-only field now has cache U+00AD and actual typed source runs, allowing Native visibility to ignore the glyph using existing typed semantics rather than treating nonempty cached text as visible. No-break and positional-tab fields remain visible. Repin only exact cache/typed-selection expectations in visibility_parsed_nontext_field_results_keep_owned_order_and_current_cache:47144 and soft-only controls:47278, with before/after list derived from actual execution. Keep visibility verdict and unchanged serialized source assertions. The broad ordinary soft-hyphen behavior is unchanged.

## Exporter algorithm and precise fallback

Existing physical cache APIs are not an accepted-view renderer. Do not blind-walk cached_result_physical_runs, revive DeletedText or normalize U+2011 by string substitution. Use existing APIs to select authoritative current semantic content. The two shipping consumers are HTML emitter.rs and Markdown markdown.rs. Shared preparation belongs as a concrete private crate-visible function in existing emitter.rs, with its two consumers, no new module/carrier/public API. Candidate signature: pub(crate) fn prepare_field_display(field: &Field) -> Option<Field>. Some means an independently owned current, authority-checked candidate. None means use original semantic fallback. No change to public String-returning emitters.

Preparation algorithm:

1. Read-only prewalk cached_fields_in_source_order using an explicit stack, checked field/depth counts and maximum cached-field depth256, matching the existing Word model depth ceiling as an upper preparation bound. This bound is for optional preparation, not a new public error. Stop preparation at overflow or deeper input. No instruction operands are emitted as result content. Do not recursively clone per descendant. Field::clone is already iterative for its owned field children (:2120 onward), so clone the root once only after this cached-result preflight. Existing ordered owner admission still validates its true weighted model depth, scopes and work budget, which this simple field-depth check does not replace.
2. For each actual cached-result field in postorder, capture that node's original effective_display BEFORE changing any child. Prepare its actual children via cached_field_mut(index), never a separately reparsed/raw owner. After child preparation, call refresh_cached_field_projection only if the captured effective_display differs from the node's cached_result. This is the observed derived-parent case. An explicit parent override yields wanted==cached_result and is never refreshed away. Verify refreshed cache equals the captured wanted value. No implicit assertion or panic in production: mismatch abandons the candidate.
3. Call normalize_cached_result_owner on each prepared node. Any missing actual child, normalization error or inconsistent authority abandons the entire clone without publishing anything. Preserve locked-owner errors as a fallback trigger. The original field/source/cache remains unchanged on every branch. The existing normalization guards account for source and emitted work. No parse-save-reparse or whole-document layout is added.
4. Require final candidate effective_display exactly equals original selected effective_display. For ordered owners obtain cached_result_owner_projection and consume ONLY accepted_run_paths/accepted_run in order. A failed owner projection is not permission to consume stored_ordered_result. For nonordered candidates use cached_result_runs only when its selected concatenated semantic display exactly matches current effective display, including nested field selection. Prefer prepared ordered owner where present. A typed getter returning None is authoritative inability to borrow its old source, not permission to revive physical source.
5. Render actual accepted typed content with its source kind. Field-result renderer inherits outer formatting and overlays each accepted result run's CT_RPr, carries links/accepted container order already selected by the owner, and recurses only through current prepared child results. It must filter unwrapped DeletedText according to the existing field projection policy rather than use the ordinary code branch, which intentionally accepts DeletedText in other contexts. Existing typed-result standalone controls prove this distinction. Keep physical hard boundaries around fields and existing Markdown reference-ahead/ampersand behavior, code joining, breaks, image resolution and emitted ordering.
6. If optional preparation, owner projection or authority proof fails, use original effective_display_field_segments, not cached_display_segments and not stored cached_result. It preserves current nested semantics and parent override precedence without publishing normalized state. HTML escapes the semantic text and keeps the segment's properties. Markdown applies its current text/code escaping and properties to each segment. Unknown provenance remains literal: code fallback retains U+2011, it NEVER guesses that it came from NoBreakHyphen. Do not panic, discard the whole field or resurrect old special-kind/source facts. This fallback preserves current semantic text rather than promising kind-aware code conversion for invalid/unpreparable low-level owner states. Qualify that exception explicitly: admitted valid states that retain authoritative typed result content in acceptance must succeed on the typed route, with the correct kind-aware conversion. A valid admitted typed fixture falling into fallback is a failed prototype discriminator, not an allowed waiver. An explicit scalar override or a genuinely string-only authored cache has intentionally replaced the kind provenance and legitimately uses semantic scalar fallback, including unchanged literal U+2011 in code. That normal scalar-authority case is distinct from a refused owner/preparation failure. Pending invalid/refused models get exact current semantic text fallback with a no-mutation witness.

No new full global XML scan or ambient cache refresh is allowed. Cost is bounded by actual cached tree size and the256 preparation-depth ceiling plus existing normalization guards, not a claim of linear runtime or measured improvement. Instrument focused no-child/one/deep/wide cases to prove root clone occurs once, no failed branch publishes, and normalization visit behavior is bounded by actual ancestors. If exposed existing APIs cannot implement the described authority or resource check without broad duplication, stop and revise this private contract with the exact observed blocker before proposing any new public API. A speculative fourth F353 API is forbidden.

Markdown reference_text:1021 must use current semantic projection for entity lookahead, including fallback. Its Field branch cannot continue reading stored segments while the rendered branch uses current children. A code-style outer run containing a Field must not hit the current code switch's wildcard and erase it. The field dispatch must precede that early-return code path or explicitly emit prepared field content with inherited code status. Formatting overlays and the final producer kind, not just an inner rStyle, decide code. HTML field branch:345 must use the same selected current result and preserve the HTML special spellings NoBreak &#8209;, soft &shy; and positional-tab &emsp; where the typed kind is available. Fallback literal tabs keep current text-escape semantics. Do not conflate HTML lexical ptab spacing with the extraction U+0009 contract.

## Consumers and actual observer matrix

| Consumer | Required proof |
|---|---|
| Lower stored/effective display and owner source selection | seven helper sites and nine owner calls, exact strings and properties, no cache-comparison split |
| Native FieldRef.cached_display_segments, Run with complex Field, Paragraph/Document.text | held and fresh readers, simple/complex/nested, ordinary Run controls unchanged |
| Native visibility | soft-only false, no-break/ptab true, typed payload present, scalar override policy |
| Markdown/HTML | actual kind-aware current prepared accepted owner, code/literal distinction, source/fallback controls |
| Layout engine.rs:762/2876/4226/13578 | repaired field semantic strings and field offsets, ordinary special counter unchanged, computed-field override priority unchanged |
| Field evaluation/REF and note graph, comparison.rs:8905 | selected cache display and bookmark/reference character offsets, save/reopen after child/parent overrides |
| RTF:1233 and EPUB:1867 | projected_text gets repaired fields, exact decoded characters, no unrelated export rewrites |
| ODT:485/900/1675 | all three stored-display consumers, exact tab/text pieces and accepted ordering |
| Python Run/Paragraph/Document, WASM text, CLI text | shared Native semantics same input, no public binding addition, relevant integrated riders remain due |

## Test plan

Add lower tests in existing text.rs test module and actual public consumer/body tests in existing crates/rdocx/tests/regression_test.rs. Add exporter-specific unit controls in existing rdocx-html/src/lib.rs test module. Native visibility controls use the existing document.rs tests, whose predicate at2497 ignores SoftHyphen and at2514 chooses cached_result_runs. No new tests binary/file. Reuse exact F337 tests without weakening or replacing expectations.

A1 exact3specials plus identical literal characters, zero/one/many payload, ordinary/simple/complex, nested CC/CS/SC/SS, code/noncode, mixed content, formatting transitions and hyperlink adjacency. Cache string, segment marks, Native text and source kinds independently asserted.
A2 original F337 seven-case exact guard and original4618-case body, with both pulldown and pinned cmark-gfm readers. Separate positional-tab assertion on actual U+0009 counts/order before whitespace filtering, code tab preservation and field display segmentation. Original raw14144/9703 hyphen losses must become0 on current final source, with no projection-metadata qualification hiding them. Existing e/s/r matrices current F337 retain exact source/config and both qualified/raw counts. Literal U+2011 complex code control remains unchanged.
A3 all23 observed cache states, add ordered insertion/control/revision/hyperlink owner variants, child-only and parent-only override, parent-plus-child, empty/current-equal cache, refreshed/unrefreshed, retained/new/parsed, locked refusal, child current special-vs-literal replacement, accepted deletion/raw siblings. Save/reopen and held/fresh text/segments agree with requested precedence. Scalar override removes old three textual Specials, preserves unrelated payload/source and no-op reads/save preserve exact source bytes.
A4 soft-only/empty/whitespace/no-break/ptab visibility, default model and low-level invalid owner states, failed preparation normalization, failed owner projection, absent typed route and explicit scalar override. Valid admitted typed states must use typed semantics. Valid authoritative scalar-only states compare literal semantic fallback. Invalid failure states separately compare exact current semantic fallback and unchanged originals. Outer-code Field and nested code marks have exact expected output.
A5 narrow compatibility controls ordinary Run/RunRef/hyperlink text, split offsets and layout char starts unchanged. Containing field values change deliberately. Exact affected lower expectation list, no blanket repin.
A6 meaningful mutants for each of3mapping arms, literal U2011 conflation, omitted owner-call mode, old simple extraction, soft-only typed exclusion, retained orderedSpecial scalar override, stale nested child cache, unconditional refresh clobbering parent override, raw physical DeletedText resurrection, owner-order loss, stale segment fallback and dropped field in outer-code early return. Every mutant compiles then fails a named semantic assertion with exact source restore. Equivalent variants reported honestly.
A7 local earned assertions are A1-A6 focused lower cache/owner/visibility/public consumer tests, original F3374618body and seven-case guard with both actual readers and separate Tab assertions, plus the affected unique exporter checks. Run only these local discriminators and their necessary controls, then scoped fmt/clippy/prose/adapters as required by the actual diff. Unaffected whole lower/Native/export test binaries, workspace suites, seven-sample/49hash final comparison and final risk union belong to the final integrated gate. Expected seven samples and49hash entries remain unchanged unless an actual affected sample delta is identified, declared and independently reviewed. Never re-record hash baselines. No private prototype claims /verify full or final Word/native qualification.

## Risk routing

Shared semantic projection/caches: actual consumer matrix, all publication paths/current overrides, held/fresh/save/reopen comparison. Parser/serializer: HLD04/HLD06 preservation and sequence rules, ordered replacement/namespace/unknown-byte retention, no ordinary parser broadening. Public behavior: HLD10 semantics and final SemVer union, no new public API. Grammar/accepted owners: zero/one/many, invalid/refused atomicity and order controls. External oracles: differential-testing pin both readers and actual same inputs, whitespace-blind mark comparison is insufficient for tabs. Layout affected field display uses deterministic fonts if any rendered baseline is compared, no new baseline recording/performance claim. Final binding/WASM/package/native riders are integrated sprint obligations, not rerun for design prose.

## HLD impact

HLD10 Word Markdown paragraph removes current complex-field omission sentence only after actual repair, and explicitly retains Special-vs-literal code behavior. Update the existing Native Word facade paragraph at HLD10:3092 describing ordered caches and properties, adding exact field-display special mappings and preservation of ordinary Run text, plus the soft-only visibility rule. HLD14 sizeM metadata is INT's shared-record change, not a designer write. No unrequested new source documentation file. Those two anchored HLD10 paragraphs are the bounded documentation work list, not a broad HLD rewrite.

## Implementation checklist

- [ ] Obtain source lease and authenticate exact Base sources/config/cwd/manifests and separate exclusive targets.
- [ ] Actual representative Base RED/fixed GREEN for all3specials, simple extraction, soft-only visibility and source-kind code distinction.
- [ ] Seven field calls plus nine owner computations and simple extraction use the scoped helper, ordinary APIs unchanged.
- [ ] Actual ordered scalar override, current-child/parent precedence and prepared/fallback controls, no silent admitted typed-route failure.
- [ ] Original4618body/seven exact guard/both reader acceptance and exact Tab controls, meaningful compiled mutants and hash-checked restore.
- [ ] Bounded HLD10 changes and earned scoped checks, independent contract/microscope, no final gate promotion.

## Contract closure

The complete proposed algorithm and its fallback are stated above, with actual23-state feasibility distinct from unbuilt repaired product. Representative prototype, bounded work/copy controls, publication/consumer assertions and affected expectation list remain unverified. No readiness, approval or fixedGREEN is inferred. A demonstrated inability to implement this through existing APIs triggers a revised private contract with a concrete blocker before any public addition.

## Open questions

INT has adopted narrow OptionN and sizeM. Recommend source-kind preservation, explicit parent override wins, current child-derived cache otherwise wins, soft-only invisible, ordinary Run compatibility preserved, and exact semantic fallback for refused/unpreparable invalid states with no type guessing. These are explicit draft consequences, not a completed API approval. Existing APIs remain preferred and representative prototype is due. Source-stable tests must demonstrate preparation bounds, source/no-op preservation and admitted typed-route coverage before approval. No source lease is held, no actual fixedGREEN/mutants/new49check asserted. This designer cannot later independently contract-review or microscope F349.
