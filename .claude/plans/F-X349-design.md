# F-X349, Field-only special-character projection

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X337
**Test gate**: regression

INT approves this sizeM field-only design after independent contract pass1 reports0defects,0smells,0nitpicks and the bounded representative checks below pass. Existing APIs implement the contract without a public addition. Approval is design readiness only. The sprint all-design barrier remains, and complete A1-A7 implementation qualification, independent implementation microscope and final integrated gates remain due.

## Spec reference

- docs/hld/10-bindings-spec.md, paragraph beginning Word Markdown, used by to_markdown, Word chart text export, exact Markdown code behavior and currently declared field projection omission.
- docs/hld/10-bindings-spec.md, paragraph beginning Field readers expose effective instruction text, Native ordered field cache attachment and properties across reopen, invalid attachment atomicity.
- docs/hld/04-opc-and-packaging.md:49-60, staged cache publication, protected producer topologies, structured field spans and ordinary-save preservation.
- docs/hld/14-development-backlog.md, F-X349 heading and Q-S961-INT-61 acceptance, exact3special display projection and every consumer. SizeM is INT adopted for this draft and reconciled in the shared metadata.
- Current actual provider .claude/plans/F-X337-design.md and HLD10 code Special-vs-literal semantics, not a historical rejected field candidate. The original4618body and seven-case guard remain acceptance, not an inferred general Unicode normalization rule.

## Acceptance and exact compatibility decision

INT adopts Option N from FEASIBILITY.md shaf4f455c5484f6d2526ae19e7bc6813c8abb7ea3d4c1e9b077e0c41a27aab7fba. Field display contributes SpecialCharacter::NoBreakHyphen as U+2011, SoftHyphen as U+00AD and PositionalTab as U+0009. Repair stored/effective result segments, owner cache comparisons, ingress, extraction and all consumers. Do not map literal U+2011 to ASCII. Markdown code maps an actual NoBreakHyphen kind to ASCII hyphen, an actual SoftHyphen to U+00AD, a positional tab to U+0009, and a literal Text U+2011 to unchanged U+2011.

Keep CT_R::content_text, ordinary CT_R::text special arms, ordinary Native Run/RunRef.text, ordinary hyperlink text, literal split offsets and ordinary layout special-item offset rules unchanged. A run containing a complex field intentionally observes its repaired field display. A paragraph/document containing a field intentionally gains the missing field characters. FieldRef display segments, cache strings, comparisons, field evaluation/reference graphs and consumer serialization intentionally change. Do not claim no observable API behavior change. No new public signature, type, doc-hidden public method, dependency, module or feature is proposed. Final SemVer union/F321 includes actual behavioral changes and any later proven necessary API change, without deciding a release version now.

The alternative global content_text substitution is rejected because it changes ordinary Run APIs and the layout counter at engine.rs:2868. Option N must prove ordinary controls unchanged, not merely omit them from its tests.

## Source/provider and existing evidence

The original source-pin record describes the earlier feasibility generation. Current lower text.rs is77b779b1 and Markdown is9cbd2e4e. All22 referenced lower source lines were checked against the current files, with exact correspondence retained in the existing progress evidence. Current Markdown includes the completed F370 plain-gap change. F337 actual LOCAL checkpoint2b941326 is done. F335 is also done. The imported provider is the committed current contract, not a rejected historical prototype. Re-pin actual Base before prototype and again before implementation.

The retained read-only lower probe already compiled and ran23 actual cache/preparation states using the authenticated 64-input lower producer and its exact librarydd330cd3. It shows existing APIs preserve actual kinds, clone preparation can recover current nested cache runs while preserving explicit parent overrides, and scalar overrides invalidate original typed facts. It does not prove repaired caches, a shipping exporter, resource bounds or publication changes. Preserve original FEASIBILITY/RESULT and failed initial compilation. This draft adds no product GREEN or fresh execution. No dependency on the retired F331 target is introduced. The current public-API check below uses an existing read-only lower library. No Cargo target is shared between source trees.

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
| 15395 | complex-field result ingress | field helper after existing deletion and page/column exceptions |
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
| 11802 | simple ordered ingress cache construction |
| 14686 | retained complex ordered attachment cache construction |

Simple-field extraction is separate from those substitutions. append_current_run_text currently reparses unchanged simple source into plain runs and recursively calls ordinary append_accepted_text through append_current_run_text at17791. Once the repaired typed Field has a semantic display, use that field's effective_display for the supported simple-field branch, including an unchanged parsed simple source. Preserve malformed/unrecognized wrapper fallback exactly. Never map simple result source through ordinary Run text and lose the repaired characters a second time. Existing source wrapper recursion remains for non-field wrappers. Assert real Native Paragraph/Document and held FieldRef results, not only cached_result.

## Ordered scalar publication and visibility

At replace_ordered_result_text:12275, treat the three newly textual special variants as text-bearing replacement slots alongside Text/Tab/Break. Insert scalar replacement exactly once at the first actual text-bearing slot, remove the old textual specials from every accepted later run, and retain the existing Field-child override/locked-child refusal. Preserve all unrelated Special kinds, raw children, drawings, markers and properties, plus boundary remapping. If the only original text-bearing item is one of the three specials, it is the actual replacement anchor. Empty scalar removes those text-bearing contents. Literal U+2011 Text remains normal text. Candidate publication must match the complete requested scalar exactly, never append retained special characters after it. Existing checked normalization/work accounting and transaction commit stay intact.

cached_runs_need_typed_projection:26825 must include SoftHyphen. A soft-only field now has cache U+00AD and actual typed source runs, allowing Native visibility to ignore the glyph using existing typed semantics rather than treating nonempty cached text as visible. No-break and positional-tab fields remain visible. Repin only exact cache/typed-selection expectations in visibility_parsed_nontext_field_results_keep_owned_order_and_current_cache:47245 and soft-only controls:47379, with before/after list derived from actual execution. Keep visibility verdict and unchanged serialized source assertions. The broad ordinary soft-hyphen behavior is unchanged.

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
| RTF:1233 | F349 qualifies current field export characters, decoded Complex output and independently located Simple no-break/soft/tab controls. Shared Simple optional-hyphen import preservation and diagnostics are owned by F396, with full same-operation decoded U+00AD required there and in final joint replay. No reduced expected text or importer fix is hidden in F349 |
| EPUB:1867 | projected_text gets repaired fields and exact heading/text labels, no unrelated export rewrites |
| ODT:485/900/1675 | all three stored-display consumers, exact tab/text pieces and accepted ordering |
| Python Run/Paragraph/Document, WASM text, CLI text | shared Native semantics same input, no public binding addition, relevant integrated riders remain due |

## Test plan

Add lower tests in existing text.rs test module and actual public consumer/body tests in existing crates/rdocx/tests/regression_test.rs. Add exporter-specific unit controls in existing rdocx-html/src/lib.rs test module. Native visibility controls use the existing document.rs tests, whose predicate at2497 ignores SoftHyphen and at2514 chooses cached_result_runs. No new tests binary/file. Reuse exact F337 tests without weakening or replacing expectations.

A1 exact3specials plus identical literal characters, zero/one/many payload, ordinary/simple/complex, nested CC/CS/SC/SS, code/noncode, mixed content, formatting transitions and hyperlink adjacency. Cache string, segment marks, Native text and source kinds independently asserted.
A2 original F337 seven-case exact guard and original4618-case body, with both pulldown and pinned cmark-gfm readers. Separate positional-tab assertion on actual U+0009 counts/order before whitespace filtering, code tab preservation and field display segmentation. Original raw14144/9703 hyphen losses must become0 on current final source, with no projection-metadata qualification hiding them. Existing e/s/r matrices current F337 retain exact source/config and both qualified/raw counts. Literal U+2011 complex code control remains unchanged. Run the external actual two-reader comparison once over the final integrated sprint union, with exact source, tool, input and configuration identities. Local named in-repo controls retain their separate actual evidence and do not claim the external reader passed.
A3 all23 observed cache states, add ordered insertion/control/revision/hyperlink owner variants, child-only and parent-only override, parent-plus-child, empty/current-equal cache, refreshed/unrefreshed, retained/new/parsed, locked refusal, child current special-vs-literal replacement, accepted deletion/raw siblings. Save/reopen and held/fresh text/segments agree with requested precedence. Scalar override removes old three textual Specials, preserves unrelated payload/source and no-op reads/save preserve exact source bytes.
A4 soft-only/empty/whitespace/no-break/ptab visibility, default model and low-level invalid owner states, failed preparation normalization, failed owner projection, absent typed route and explicit scalar override. Valid admitted typed states must use typed semantics. Valid authoritative scalar-only states compare literal semantic fallback. Invalid failure states separately compare exact current semantic fallback and unchanged originals. Outer-code Field and nested code marks have exact expected output.
A5 narrow compatibility controls ordinary Run/RunRef/hyperlink text, split offsets and layout char starts unchanged. Containing field values change deliberately. Exact affected lower expectation list, no blanket repin.
A6 meaningful mutants for each of3mapping arms, literal U2011 conflation, omitted owner-call mode, old simple extraction, soft-only typed exclusion, retained orderedSpecial scalar override, stale nested child cache, unconditional refresh clobbering parent override, raw physical DeletedText resurrection, owner-order loss, stale segment fallback and dropped field in outer-code early return. Every mutant compiles then fails a named semantic assertion with exact source restore. Equivalent variants reported honestly.
A7 local earned assertions are A1-A6 focused lower cache/owner/visibility/public consumer tests, the original F3374618body plus the restored24 complex-field cases with the actual in-repo pulldown reader, seven exact-character guard and separate Tab assertions, plus the affected unique exporter checks. Run only these local discriminators and necessary controls, then scoped fmt/clippy/prose/adapters as required by the actual diff. The independently packaged actual cmark comparison and the complete actual two-reader A2 union run once at the final integrated gate. Preserve exact inputs, raw and qualified losses, all e/s/r obligations, marks/code and tab counts/order before whitespace filtering. Never label a modeled cmark classification or an unperformed external campaign actual-reader acceptance. Unaffected whole lower/Native/export binaries, workspace suites, seven-sample/49hash final comparison and final risk union belong to the final integrated gate. Expected seven samples and49hash entries remain unchanged unless an actual affected sample delta is identified, declared and independently reviewed. Never re-record hash baselines. No private prototype claims /verify full or final Word/native qualification.

## Risk routing

Shared semantic projection/caches: actual consumer matrix, all publication paths/current overrides, held/fresh/save/reopen comparison. Parser/serializer: HLD04/HLD06 preservation and sequence rules, ordered replacement/namespace/unknown-byte retention, no ordinary parser broadening. Public behavior: HLD10 semantics and final SemVer union, no new public API. Grammar/accepted owners: zero/one/many, invalid/refused atomicity and order controls. External oracles: differential-testing pin both readers and actual same inputs, whitespace-blind mark comparison is insufficient for tabs. Layout affected field display uses deterministic fonts if any rendered baseline is compared, no new baseline recording/performance claim. Final binding/WASM/package/native riders are integrated sprint obligations, not rerun for design prose.

## HLD impact

HLD10 Word Markdown paragraph removes current complex-field omission sentence only after actual repair, and explicitly retains Special-vs-literal code behavior. Update the existing Native Word facade paragraph at the paragraph beginning Field readers expose effective instruction text, describing ordered caches and properties, adding exact field-display special mappings and preservation of ordinary Run text, plus the soft-only visibility rule. HLD14 sizeM metadata is INT's shared-record change, not a designer write. No unrequested new source documentation file. Those two anchored HLD10 paragraphs are the bounded documentation work list, not a broad HLD rewrite.

## Implementation checklist

- [x] Obtain source lease and authenticate exact Base sources/config/cwd/manifests and separate exclusive targets.
- [x] Actual representative Base RED/fixed GREEN for all3specials, simple extraction, soft-only visibility and source-kind code distinction.
- [x] Seven field calls plus nine owner computations and simple extraction use the scoped helper, ordinary APIs unchanged.
- [x] Actual ordered scalar override, current-child/parent precedence and prepared/fallback controls, no silent admitted typed-route failure.
- [x] Local original4618body plus restored24 complex-field cases, actual in-repo reader, seven exact-character guard and separate Tab controls, meaningful compiled mutants and hash-checked restore.
- [x] Bounded HLD10 changes and earned scoped checks, independent contract/microscope, no final gate promotion.

- [ ] Finish LOCAL349 reviewed integration and establish the actual integrated provider/gate ancestry before F395 claim.
- [ ] Run final integrated actual two-reader A2 union, workspace/fullverify, Word/schema/hash49/F286, hosted CI, SemVer, native/application/installed/binding/WASM/package/version and final review/policy/close gates.

## Contract closure

The complete proposed algorithm and fallback use existing APIs. Independent contract pass1 confirms the consumer, publication, variant and imported-state contract. Actual23-state historical feasibility remains separate from the current representative repaired checks. The representative lower, HTML and Native checks now pass within their recorded scope. Complete work/copy, publication, consumer, reader and mutation acceptance remains due during implementation and final qualification. A demonstrated inability to implement the complete contract through existing APIs requires a concrete design revision before any public addition.

## Open questions

INT has adopted narrow OptionN and sizeM, source-kind preservation, explicit parent override priority, current child-derived cache otherwise, soft-only invisibility, ordinary Run compatibility and exact current semantic fallback for refused or unpreparable invalid states. No material product question remains. Independent contract pass1 confirms an implementable existing-API route. Full acceptance remains due, including the separate F-X395 simple-field hyperlink metadata repair. This plan author cannot independently review its implementation.


## Current field-text check, 2026-11-20

The unchanged public-API example was compiled and run against the current lower library. All23 preparation assertions passed, including nested child changes and explicit parent overrides. The ordinary complex-field case still returns ab while its typed content contains a no-break hyphen, soft hyphen and positional tab between a and b. This confirms the existing F349 defect on the current input generation. It is not repaired-product GREEN or completion.

The current library inputs match37Rust source files plus the workspace lockfile and relevant manifests. Source, executable, compiler output, program output and result are retained under .claude/scratch/F-X349-current-api-20261120. Source-line correspondence is retained in .claude/scratch/F-X349-current-source-lines-20261120.json. No product source was changed.

This continuation uses ordinary repository build and test commands for the next document-behavior checks. Earlier runner-development work is preserved and is not being resumed. All functional A1-A7 acceptance, unchanged ordinary Run behavior, actual character comparisons, read-only export behavior and independent review remain due. The plan was draft at this observation.


## Simple-field ingress reader, Q-S961-INT-353

The current baseline compiled without diagnostics, discovered the exact lower regression and returned101 at its first simple-field no-break-hyphen assertion. The reviewed prototype also compiled without diagnostics and returned101 at the identical assertion. Its existing simple_result_run_display path still recognizes only carriage return among the selected empty special elements. It supplies cached_result and cached display segments before later extraction. Changing the later projection alone does not repair this ingress path. See the retained simple-reader-before.rs:11959 and:12912 under the current API evidence folder.

Extend that existing reader for no-break hyphen, soft hyphen and positional tab, for the existing modeled empty elements. Explicit start/end forms retain their current raw-preservation behavior. Reuse the field-result character mapping. Preserve its current carriage-return, tab, break, text and deleted-text behavior, selected Word names, run properties and source bytes. Add no new parser pass or public API. The nested and ordered simple-field paths retain their separate existing mappings. Retain identical semantic assertions across baseline and corrected tests. Ordinary Run text remains unchanged.

The isolated v2 reader correction compiled with zero diagnostics. The exact selected lower test passes its eight simple/complex and special/literal cases, while the identical baseline test fails at the missing no-break hyphen. This is bounded lower evidence only. Full F349 acceptance and formal approval remain pending. Independent review remains due for this additional change.


## Literal field cache expectation, Q-S961-INT-354

The F349 prototype regression incorrectly requires an optional typed cache for plain unformatted literal text. The existing cached_result_runs contract returns None for that case. Two ordinary public-API checks confirm that simple and complex fields preserve literal U+2011 in their scalar cache while returning None for typed runs. INT registers Q354 under F-X349 and adopts exact Some expectations for the three modeled special elements and None for plain literal text. Keep identical baseline and corrected test bodies and every character, source-preservation, scalar-publication and ordinary Run assertion. This changes the test expectation only. F349 remains draft and all remaining acceptance and independent review stay due. NextQ355.

## Bounded field-text observations, 2026-11-20

The corrected lower test passes all eight cases after the actual fresh compilation. The identical baseline test fails at the first missing simple-field no-break hyphen. Both existing affected lower tests pass with their exact four intentional expectation edits. All four focused HTML tests pass after fresh compilation, including source-kind code output, child/parent authority and preparation observations. Independent field-text-correction-pass-1 reports0defects,0smells,0nitpicks for Q353 and Q354. The public Native visibility/save-reopen test is still compiling. Full A1-A7, broader contract review, mutations, scoped verification and final integrated qualification remain pending. The plan was draft at this observation.


## Markdown field-piece composition, Q-S961-INT-355

The F349 prototype passes the focused lower, HTML, public visibility/save-reopen and exact seven-case character checks. Its actual original Markdown composition regression still fails66of4642cases at regression_test.rs:407377. The proposed collect_current_field renders each field to a String before its caller appends it as an unmarked piece. This hides marks and code boundaries from the enclosing inline renderer. Adjacent code can become `c``c` and adjacent emphasis can become **a****a**, changing how readers interpret the output. See the isolated markdown.rs:1092/:1166/:1281 and retained actual regression stderr.

INT registers Q355 under F-X349 and adopts keeping prepared accepted field content as pieces with marks until the surrounding inline rendering step. Preserve owner boundaries, inherited properties, hyperlink behavior, current child/parent authority and special-versus-literal semantics. Preserve all4642existing expected results and the seven-case guard. No public API, parser broadening or baseline update. Source repair, fresh compilation, the exact affected regressions and independent review remain due. F349 stays draft and formal111states are unchanged. NextQ356.


## Field hyperlink adjacency, Q-S961-INT-356

Independent F349 Markdown composition pass1 reports1defect,0smells,0nitpicks. The proposed ordered-owner path renders each hyperlink into an empty buffer at markdown.rs:1333, losing the preceding literal exclamation from the existing guard at:895. Source inspection predicts that field text ! followed by a hyperlink becomes image syntax. This is a source finding, not an independently executed case.

INT registers Q356 under F-X349 and adopts preserving the hyperlink rendering context across accepted field segments while retaining Q355 marked-piece composition. Add a real ordered simple/complex field discriminator with literal exclamation followed by a relationship-backed link. Preserve literal text, links, code and mark semantics, all existing expectations and owner boundaries. Do not escape code contents indiscriminately or flatten links. Current source181e37e1 remains frozen until its actual build and affected body results are saved, then apply a distinct repair and obtain a new independent pass. No formal111status changes. NextQ357.


## INT design approval, 2026-11-20

INT adopts the independent F-X349-contract-pass-1 recommendation,0defects,0smells,0nitpicks. Approval uses the current source contract plus bounded actual evidence, not inferred whole-feature acceptance. The lower identical-body baseline fails at the missing simple-field no-break hyphen and the corrected eight cases pass. The two existing affected lower tests pass. Current corrected HTML has four passing focused tests. Native public visibility/save-reopen, the exact seven-character guard and the complete4642composition body pass. The Q356 ordered complex-field link discriminator and four inside/outside/code adjacency controls pass. Independent source corrections have clean focused reviews.

Retain the original failed observations and independent nonzero review. Source8dae4acf is a private representative, not an integrated implementation. F-X395 separately owns the imported simple-field inner hyperlink loss. Both field forms and every original A1-A7 promise remain in the sprint acceptance union. The all-design barrier prevents a new formal claim now. Full state, consumer, reader, mutation, scoped gate, independent implementation microscope, HLD work and final integrated riders remain due. No hash baseline, public API, main, remote ref or release tag changes.

## INT read-only GitHub refresh69

The initial eleven gh GET requests failed with connection errors and remain preserved without intake credit. The separately retained network-retry completed all eleven requests with exit0 and empty stderr. Complete parsed recursive objects equal refresh68 for issues, all237 PR records, comments and six open-PR review sets. No new issue, PR, comment or review requires a sprint addition. The91-member packet manifest is f13f5b7cf2b424b65b8a6f133c64a138117ee23bbbfe518b932865e0382d6fe8, all members checked after sealing. No remote mutation, final push or dispatch occurred.

## INT read-only GitHub refresh70

Root fully read HND228b77678077e3e3fe2c29c339be89006951b55f0a7a69a8c1e19760e1d08315, authenticated all108 direct members against manifest3cdae51a3c83776502a0898728ee0ac14247c705b503bb77881e18206a32741a and independently compared all11 successful retry JSON datasets with exact recursive types to refresh69. Every complete dataset matches, with18 open entries and237 all-state PRs, no new or changed item/head/comment/review/criteria. The initial11 network failures stay preserved without intake credit, then authorized retry11all0/empty stderr supplies the actual snapshot. Existing issue455 per-block criteria stay separate from437/445 document criteria. No registration/mapping/status or remote mutation is needed.


## Read-only GitHub refresh71 using gh CLI

The same eleven bounded paginated GET datasets were refreshed at2026-11-23T01:28:11UTC to01:28:14UTC. Initial connection failures remain preserved, followed by the authorized normal network retry with all11 exit0 and empty stderr. Full recursively typed objects equal refresh70 successful retry across18 open entries,12 issues/six PRs, all237 PR records and the existing comment/review sets. No added, removed or changed body/head/comment/review/criterion was found. Existing mappings and issue455 per-block criteria remain unchanged. Packet .claude/scratch/F-X349-current-api-20261121/github-refresh71-20261123 awaits Root authentication/adoption. No new F-ID/Q, formal status or external mutation follows.


## INT GitHub refresh71 adoption

Root fully read the finite handover, authenticated all106 manifest members and baseline pins, and independently compared all eleven complete raw successful-retry datasets recursively with exact scalar types and nested order against refresh70. They are equal, including heads, bodies, issue comments and review data. Initial connection failures remain failed and preserved, with eleven successful authorized retry GETs separately retained. No new or changed issue, PR, comment, review or acceptance criterion is identified within this bounded snapshot. Existing issue455 per-block and437/445 document contracts stay distinct. No remote mutation, new ID, contributor acceptance, source, lifecycle or final gate follows.


## Read-only GitHub refresh72 using gh CLI

The same eleven complete paginated GET datasets were refreshed at2026-11-23T02:22:21UTC to02:22:26UTC under scoped authorized read-only network permission, with at most three requests in parallel. All11 exit0 with empty stderr. Full recursively typed objects equal refresh71's successful retry across18 open entries,12 issues/six PRs, all237 PR records and the existing comment/review sets. No added, removed or changed body/head/comment/review/criterion requires new sprint intake or mapping. Issue455 per-block criteria remain distinct from437/445 document criteria. Packet .claude/scratch/F-X349-current-api-20261121/github-refresh72-20261123 awaits Root authentication/adoption. No new F-ID/Q, formal status, contributor acceptance or external mutation follows.


## INT GitHub refresh72 adoption

Root fully read the handover, authenticated all61 finite members and eleven baseline pins, and independently compared all eleven complete raw datasets recursively with exact scalar types and nested order against refresh71 successful retry. They are equal, including page boundaries, bodies, heads and criteria-bearing comments/reviews. All eleven current authorized gh GETs pass with empty stderr. No new or changed issue, PR, comment, review or acceptance criterion is identified within this snapshot. Existing issue455 per-block and437/445 document criteria remain distinct. No new ID, remote mutation, contributor acceptance, source or formal/final gate follows.


## INT GitHub refresh73 consumption

Root read the full normal-author HND and authenticated all61 sealed members, all11 baseline pins and all11 exact requested GET argument arrays, actual durable exits0 and empty stderr. Complete raw responses are byte exact to refresh72, including every nested value and page/order boundary. No new or changed issue, PR, head, comment, review or criterion appears in this bounded snapshot. Existing18 open entries and237 all-state PR records remain. No new ID, remote mutation or formal acceptance follows. Issue455 per-block criteria remain separate from437/445 document criteria.


## INT GitHub refresh74 consumption

Root fully read the normal-author HND and authenticated all61 members, all11 baseline pins and all11 exact GET argument arrays with actual0 exits and empty stderr. Complete raw responses are byte exact to refresh73, preserving all nested values and page/order boundaries. No new issue, PR, head, comment, review or criterion appears within this bounded snapshot. Existing18 open entries and237 all-state PR records remain. Issue455 per-block criteria remain separate from437/445 document criteria. No new ID, remote mutation or formal acceptance follows.


## INT GitHub refresh75 consumption

Root fully read the normal-author HND and authenticated all61 members, all11 baseline pins and exact actual GET argument arrays/exits0/empty stderr. Complete raw responses are byte exact to refresh74, preserving every nested value and page/order boundary. No new or changed issue, PR, head, comment, review or criterion appears in this bounded snapshot. Existing18 open entries and237 all-state PR records remain. Issue455 per-block criteria remain separate from437/445 document criteria. No new ID, remote mutation or formal acceptance follows.


## INT GitHub refresh76 bounded adoption

Root read the complete normal HND and authenticated all61 direct manifest members. All11 complete raw paginated responses are byte exact to refresh75 and independently parse, with exact GET command arrays, actual exit0 and empty stderr. Baseline raw sizes and hashes verify. Open18 remains12 issues plus PR448,449,450,451,452,454, with237 all-state PRs. No changed record, comment, review or acceptance criterion requires allocation. The finite snapshot retains its original since/domain limits. No remote mutation or local acceptance credit. Manifest SHA256 db8112f20986fc214f802eec3800105b401958eb83ad56e59cbfe4cf2bbe641f. Formal state unchanged.


## INT GitHub refresh77 bounded adoption

Root fully read the normal HND, authenticated all61 direct members and complete baseline pins, and independently parsed/compared all11 full raw responses against refresh76. Every response is byte exact, with exact GET arrays, actual exit0 and empty stderr. No new or changed issue, PR, comment, review or acceptance criterion needs allocation. Open18 and all-state PR237 remain unchanged. Original endpoint/since/pagination limits remain explicit. No personal response data was printed, remote mutation performed or local acceptance credit granted. Formal state unchanged.


## Q-S961-INT-883, qualify the actual lower baseline selector

Register under S96.1 F-X349. The first exact lower catalogue used tests::fx349_field_only_special_projection_keeps_source_and_ordinary_runs and discovered zero tests because the existing carrier is nested under text::tests. The current scoped CHECK and fresh lower/HTML build passed, but no lower body ran. Preserve the failed catalogue request, raw output, result and recorder assertion. Zero discovery is failed invocation setup and supplies no semantic RED or coverage.

INT adopts only the execution selector correction to text::tests::fx349_field_only_special_projection_keeps_source_and_ordinary_runs. Require positive exact discovery before running that body from the already fresh source-bound artifact. The frozen three test insertions and every production byte remain unchanged. HTML keeps its existing tests:: prefix and Native its top-level selector. The other independent baseline bodies may proceed under the finite compiler grant. No additional source review, compilation or feature acceptance follows a command spelling correction. Full A1-A7 and final debt remain due. NextQ884.


## Q-S961-INT-884, retain the existing literal-tab HTML spelling

Register under S96.1 F-X349. The fresh initial exporter baseline reaches all twelve rows and reports the actual complex-special omissions. Its complex literal-tab control also fails because the test expects a literal tab in HTML while the existing semantic field emitter writes &emsp;. That lexical expectation is a fixture issue, not evidence that the literal tab was lost. Markdown's literal-tab control remains exact U+0009. Preserve the original frozen source and failed body with each genuine omission separate from this control mismatch.

INT adopts a minimal test-only successor after the active frozen Native batch ends. Reconcile only the complex literal-tab HTML expectation with the actual existing emitter route, retaining the simple-form expectation, literal character provenance, both exact Markdown tab controls and all other assertions. Do not broaden product behavior, globally substitute characters or repin actual special-kind requirements. Freeze the exact source change and inverse for independent affected assessment before the targeted exporter rerun. Compilation, genuine RED qualification and every later A1-A7 obligation remain required at their actual scope. NextQ885.


## Q-S961-INT-886, preserve prepared field Text HTML escaping

Register under S96.1 F-X349 from the first coherent product runtime. The lower baseline and both affected existing visibility controls pass. The exporter reaches its final collector with the complex literal-tab HTML control now writing a literal tab instead of the preserved &emsp; spelling. All actual-special HTML/Markdown and other literal/code/source assertions pass. Prepared typed Text takes ordinary escape_html and bypasses the existing semantic field text escaping. Preserve that actual failed product epoch, without changing Q884's correct compatibility expectation.

INT adopts routing Text through existing emit_field_display with no additional properties only when the existing prepared_fields mode is active. Keep outer formatting, ordinary and unprepared simple Text, all actual Special arms, current semantic authority and source invariance unchanged. This retains the field text tab/newline escaping at its real consumer. Wait for the active frozen Native batch to end before editing, then run only the fresh affected HTML build, positive exact catalogue and body. Reuse unchanged lower/Native observations at their actual source scope. Full remaining A1-A7, independent implementation microscope and final gates stay due. NextQ887.


## Q-S961-INT-889, admit a real nested child before testing locked fallback

Register under S96.1 F-X349 from state batch1. CHECK and fresh builds pass. Five bodies pass, including all23 authority states and five cached-only preparation shapes. The locked ordered-owner fallback fixture instead stops at child cardinality zero versus one before locking, scalar assignment, preparation or fallback. The accepted ordered owner flattened its inner Simple field. Preserve that actual fixture-premise failure with no fallback qualification or product defect inferred.

INT adopts replacing only the inner Simple-field literal with the balanced Complex begin/instruction/separator/result/end run shape already supported by the actual parser and existing nested-Complex fixture. Keep the same outer Simple field and revision owner, ordered projection Some, actual child-count one before any edits, and every lock/current scalar/literal fallback/no-publication assertion. Runtime must establish that hierarchy, not infer it from source. Change no parser, product, count expectation or source authority. Freeze the exact test-only successor and inverse for different affected source assessment before targeted fresh HTML execution. Reuse the five unchanged passing bodies at their finite source scope. Full remaining acceptance and final debt stay due. NextQ890.


## Q-S961-INT-892, align actual reader timing with WORKFLOW

Register under S96.1 F-X349 from reader-timing-alignment pass1 D1, one process-contract defect, zero smells and zero nitpicks. WORKFLOW and canonical differential-testing require external oracle campaigns once at the final integrated union. The actual production-importer pulldown dependency remains the named local regression reader. Independently packaged actual cmark is an external oracle. This normal amendment corrects only A2/A7 and checklist timing. It preserves both actual reader acceptance, same inputs and versions, original composition/mark/code matrix, seven-character guard, raw and qualified losses, all e/s/r cases, literal controls and exact tab evidence. No external comparison is called passed or replaced by modeled classes. The current4618 source plus prospective24 extension is not a performed4642 result.

The exact amendment and explicit provider gate below are frozen for a different affected assessment before INT adopts them for prefix use. Existing product implementation authority and all behavior criteria remain. No source, runtime, external installation, completed status or final ledger result follows this normal amendment. NextQ893.

## Genuine LOCAL349 provider gate

LOCAL349 is a genuine implementation provider checkpoint for F-X395 under WORKFLOW, with every conjunct actually required:

1. All applicable unique local A1 and A3 to A6 behavior, cache/owner/current-state, refusal/fallback, ordinary compatibility and consumer assertions pass on the current source. Each acceptance row retains its concrete observation and any separately named final rider. Internal consumer agreement is not external parity.
2. Local A7 runs the actual in-repo production parser against original4618 plus restored24 composition cases, actual total4642, the unchanged seven exact-character guard and independent positional/literal tab counts/order before whitespace filtering. Original expectations remain, with no lost mark/code or literal-special distinction.
3. A6 meaningful compiled sensitivity, exact restoration and all required source/owner/authority discriminators are fulfilled. Any uncredited survivor or equivalence disposition remains explicit and independently justified, never forced into false credit.
4. The two bounded HLD10 paragraphs are implemented before the actual F-ID scoped checks. All applicable scoped lint, formatting, prose, adapter and source-diff checks pass. Mandatory status-policy runs keep their actual outcome, with no failed or unperformed global gate relabeled passed.
5. The full independent implementation microscope on the applicable current diff ends with zero defects, zero smells and zero nitpicks. Normal feature preparation and structured handoff validation pass, followed by reviewed local integration and focused reconciliation only where actually affected.
6. The integrated F349 source and genuine passed gate are actual ancestors of F395's Base before its claim. Reviewed status, plan approval, a modeled reader or an unperformed oracle-only gate cannot qualify. Use WORKFLOW's provider completion route and retain named final debt. AS_BUILT, SPRINT_TRACKER and final plan completion wait for actual final acceptance.

Actual external two-reader A2 qualification, complete suites, native/application/installed/Word/schema/hash49/seven-sample/F286/hosted-CI/SemVer/version and final sprint gates remain pending in the same plan, progress and handoff. The final actual reader union uses both real readers on the same final source/input/configuration, retains raw and qualified e/s/r and character/mark/code/tab outcomes, and consumes local evidence only when its exact source/tool/input/configuration remains applicable. No duplicate external campaign is required per worker, preparation or completion subcommand. LOCAL349 satisfies none of that unperformed final debt by naming it.


## Q-S961-INT-893, preserve explicit scalar authority in the parsed test

Register under S96.1 F-X349 from parsed-native-frontiers pass1 D1. The first parent-scalar row correctly proves its assigned current literal scalar, but then incorrectly demands typed preparation. The approved contract permits scalar-authority literal fallback. INT adopts making preparation optional only for the explicit parent-scalar and both operations. If a candidate exists its effective display must equal that real scalar. Real HTML and Markdown must still prove literal U+2011 plus parent, no stale child suffix, no guessed Special-to-ASCII conversion, no publication, checked serialization and reopen. Every unchanged, child-literal, child-special and empty-child typed-authority row keeps mandatory Some, accepted owner and kind-aware output. The precise internal None cause remains unknown and is not needed to settle this existing exception. No product guard or source authority is changed.

## Q-S961-INT-894, assign the existing RTF reader loss to F-X396

Register from the same ended independent review D2. The unchanged RTF reader discards the writer's optional-hyphen control without its promised loss reporting. No specific exception was found in the existing RTF contracts. INT registers separate S96.1 F-X396 to preserve U+00AD through the existing Unicode append route and retain the same destination/fallback/error/diagnostic policy as neighboring mapped controls. F349 changes no importer or ordinary text rule.

Evidence is split by actual owner rather than reducing the expected character. F349 retains full decoded Complex characters and adds actual paragraph-local Simple no-break, optional-hyphen and tab controls from a normally produced Simple-field RTF stream. Save that operation's input/output and actual imported result/diagnostics with the reader divergence explicitly open under F396. Preserve the old failed mixed-document body and its missing-stream limit. Do not label the partial imported result full acceptance or make the missing U+00AD desirable.

The unconditional Simple RTF import equality belongs to F396's A4 and final joint F349/F396 replay, with the full original expected U+00AD retained. This transfers that shared-reader obligation, not the export or Native field character contract. F396's regression must import the same genuine producer shape and require all three exact characters and appropriate diagnostics before it can complete. Registration, an encoded witness or source inspection cannot close the reader finding. There is no formal F349 implementation dependency on a new importer API, since the export path and existing reader signatures are unchanged. The registered reader repair and final joint replay are mandatory before sprint closure.

LOCAL349 qualifies F349-owned local behavior and the actual Simple export witness while the distinct F396 importer obligation remains unperformed linked sprint debt. It must not claim the importer repaired, final RTF round-trip parity, actual external-reader success or final delivery. All existing typed/source/current-state/consumer and actual local reader, mutation, HLD, scoped and independent microscope conjuncts remain. This exact timing and ownership amendment awaits different affected assessment before INT adopts it for provider prefix use. No source or runtime outcome is supplied by the amendment. NextQ895.

## INT shared amendment adoption

INT fully read shared contract pass2, zero defects, zero smells and zero nitpicks, and adopts Q892 timing and LOCAL349, Q893 scalar-only preparation exception and Q894 reader ownership decomposition. The unchanged15-member prospective test candidate is authenticated. Require fresh targeted compilation, exact discovery, both corrected bodies and all four actual RTF capture artifacts. Full F396 A4 and final joint replay remain mandatory debt. No runtime or prefix completion follows approval.

## Q-S961-INT-900, qualify the named serialization frontier

Register under S96.1 F-X349 from Q893 serialization-frontier pass1 D1, one test/evidence qualification defect, zero smells and zero nitpicks. The new snapshot serializer failure lacks the actual loop row and lifecycle stage. Its source-fact mismatch does not establish a product cause or justify a lifecycle waiver. Preserve the complete failed epoch, Native passing checks and four actual RTF captures with F396 preservation still open.

INT adopts only a diagnostic successor in the same HTML test: name the actual row and snapshot stage, retain the first serializer Result as the deciding failure, and record separately the live post-export and untouched original parsed fixture serializer Results from those real models. Keep all inputs, expectations, current source/child/value/model equality and success-only serialization/reopen predicates. Do not invent an allowed error category, relax the guard, alter product normalization or force source. Freeze the bounded test-only change for affected assessment before a separately granted single-body run. If these observations remain insufficient, return the actual missing fact for a distinct decision before adding any guard diagnostic. Valid typed persistence and scalar fallback remain distinct obligations. NextQ901.

## Q-S961-INT-901, repair the review citation punctuation

Register the prose-check finding at F-X349-Q893-serialization-frontier-pass-1.md:29 under S96.1 F-X349. INT replaces only the citation separator semicolon with and. Reviewer findings, evidence, recommendation and source remain unchanged. Rerun the actual prose gate before committing. NextQ902.

## Continued Q900, observe the exact normalizer relation

INT fully read the named-frontier assessment. The actual parent-scalar snapshot and live serializer both refuse while the untouched parsed original succeeds. The exact first unequal form, instruction or display relation remains unknown, so no product repair or accepted-refusal policy is adopted.

Authorize a source-only bounded reproduction in the existing lower text::tests carrier using the byte-identical named HTML fixture and the same actual parse, owner/child selection, parent assignment, clone and CT_Document::to_xml operations. Original success and pending refusal must actually qualify the same boundary. This lower case is diagnostic evidence, not a replacement HTML observation or persistence acceptance. The separately reviewed cfg(test) guard observation must evaluate each original operand once in the original short-circuit order, print only the actual first unequal pair and retain the same Err and ordinary non-test behavior. No extra getter, source forcing, feature, API, file or tracing framework. Freeze exact full inverse and input correspondence for independent affected assessment before one separately granted lower build and body.

## Q-S961-INT-905, replace stale textual specials in Complex cached text

Register under S96.1 F-X349 from Q900 lower-observation pass1 D1, one source-policy defect, zero smells and zero nitpicks. The existing update_complex_field_source changed-cache Start and Empty predicates replace text, tabs and breaks but omit noBreakHyphen, softHyphen and ptab. This is a concrete Field scalar-override publication omission within F349. The diagnostic directly observed empty versus U+2011 display and the strict Err, while the sole-child writer explanation is source-derived. Preserve that distinction and all failed epochs.

INT adopts extending only those existing namespace-qualified direct-result/depth/phase textual replacement predicates for the three supported special kinds, with the existing emit-once and checked paired-end handling. Empty replacement removes the old characters and nonempty replacement retains only the requested current scalar. Preserve foreign lookalikes, opaque metadata, field shell/instruction/markers/formatting, all other special kinds and ordinary CT_R.content_text. Keep the strict source-identity guard and its error unchanged. No feature, API, file, module, source authority or unrelated reader repair is introduced.

Freeze a bounded coherent production/test successor with complete inverses and normal empty/nonempty, three-kind, Start/Empty and foreign-preservation controls. Require actual old/fixed semantic evidence using identical affected tests, actual current HTML120 publication/reopen completion, affected scoped checks and full independent implementation review. A source-policy recommendation is not a GREEN result. Existing retained-kind, fallback, no-mutation, LOCAL349 and final obligations remain unchanged, including F396 full readback and final joint replay. NextQ906.

## Q-S961-INT-907, preserve unmodelled Word special payloads

Register under S96.1 F-X349 from Q905 complex-special source pass1 D1, one production admission defect in the unrun candidate. QName-only replacement would consume Word special elements with opaque attributes, malformed positional-tab attributes or unmodelled paired contents. The existing admission deliberately preserves those states as raw source. Preserve the failed candidate as source-only evidence, not an executed loss.

INT adopts restricting the newly supported replacement to the existing concrete special attribute/value admission and complete supported empty-element representation. A paired form must qualify its actual content before consumption. Reuse the existing checked reader and admission policy, preserving original raw events/bytes for unknown attributes, invalid/missing tab attributes or opaque contents. Keep namespace, direct/nested depth, field phase, emit-once, ordinary tab/break policy and strict identity guard unchanged. Add actual Word-namespace opaque/malformed preservation controls. Do not invent a new public grammar, broaden source authority or drop unknown XML to obtain the scalar.

## Q-S961-INT-908, qualify actual positional-tab test inputs

Register under S96.1 F-X349 from the same ended review D2. Eight prospective positive rows omit alignment, relativeTo and leader, so they represent raw-invalid positional tabs. INT adopts accepted real tokens for all three required attributes in both forms, with an actual supported-source/value premise before scalar replacement and an explicit distinction between typed projection and checked paired-source admission. Keep direct/nested and empty/nonempty coverage, no-stale-character and exact current-scalar assertions. Move missing/invalid attributes to separate preservation negatives. Do not change parser acceptance or count an invalid fixture as a valid positional tab. Freeze a coherent successor and inverse for affected assessment before any baseline/fixed execution. NextQ909.

## Q-S961-INT-913, select the actual parsed outer Field owner

Register under S96.1 F-X349 from Q905 HTML-owner frontier pass1 D1, one fixture-selection defect, zero smells and zero nitpicks. The actual fixed lower controls pass, and 96 named HTML rows complete publication/reopen. The next row fails a direct-root run ordinal before its Field premises. The remaining 24 hyperlink rows are unqualified, and the intended next combination is source-derived rather than printed runtime attribution. No product defect is inferred.

INT adopts enumerating actual public accepted_run_paths and resolving accepted_run to require one real outer Field content slot at the paragraph-owner level, with named lookup, outer form/instruction and child premises. Clone only that actual selected run for edits and require the existing replace_accepted_run at its actual retained path, skipping unchanged writeback. No invented path, Field, flattened projection, stale owner or inner-child substitution. Re-discover the actual unique owner after edits and reopen, and retain every current authority, kind, link/code, no-mutation, byte and 120-row lifecycle assertion.

This checked recursive replacement is a distinct publisher. Direct-path installation can retain pending assignment, while admitted revision replacement may check, emit and reparse before installation. Report that operation honestly, qualify its real Result and source/link context, and retain the separate 96-row direct pending-state evidence. Do not use crate-private segment mutation or metadata-only projection mutation to bypass raw serializer authority. If no unique owner or supported replacement exists, preserve that named actual frontier for disposition. Freeze the coherent selector/edit/writeback/read/reopen successor and inverse for independent affected assessment before a targeted run. NextQ914.

## Continued Q913, observe the failed original storage frame

INT fully read the actual zero-candidate storage reassessment. The accepted-run-only repair qualified 96 rows and 80 direct writebacks, but still finds zero outer candidates at the named Complex/hyperlink/no-break/unchanged frame. No recursive publisher or missing typed carrier is qualified. The complete source census establishes no separate hidden paragraph Field collection, and does not justify another selector-only patch or product fallback.

Authorize only a failure-frame diagnostic in the existing test before its unchanged cardinality assertion. Retain the already evaluated accepted paths and candidate slots and print them with the actual stored CT_P derived Debug, exact original XML and row name, explicitly bound to the original pre-edit selection stage. Distinguish current/reopened stages so they cannot be labelled original. No new parse, view, preparation, getter, serializer, scanner, Field/path construction, raw mutation or tracing framework. Freeze the bounded inverse for independent affected assessment before one separately granted same-body run. All 24 remaining rows and the exact 120 denominator, source/context/no-mutation/persistence obligations and separate F395 debt remain unchanged.

## Q-S961-INT-914, compare the actual diagnostic text payload

Register under S96.1 F-X349 from independent Q913 admission diagnostic pass1 D1 at worker crates/rdocx-oxml/src/text.rs:32020. The unrun test binds CT_Text payloads and compares them directly with strings. INT adopts only a.text.as_str() and b.text.as_str() for those two literal comparisons. Preserve the exact831-byte input, run shape, special character, every other frame premise and all parser observation code. No new trait, wrapper, parser behavior or expected-state change. Freeze a bounded successor and whole inverse for affected-only independent assessment, then actual compilation and the separately granted diagnostic. No semantic RED or runtime cause is claimed. NextQ915.

## Continued Q913, observe actual lower admission

INT authenticated all22 ordinary original-storage runtime members and read the complete19956-byte frame and exact831-byte XML join. The recorded paragraph has eleven runs and no stored Field. Historical root-vector-empty wording is superseded by the independent storage observation report. Actual first promotion decline remains unknown.

Adopt the ended storage recommendation and the independently assessed source correspondence for one temporary lower text::tests reproduction through CT_Document::from_xml over those exact bytes. Record only same-attempt already evaluated validity, child association, geometry Result and first reached declined predicate, preserving source reads, short circuit, ok conversions, errors and preservation continuations. No additional reader, getter, selector, Field construction or source forcing. Correct Q914 first and require a clean affected assessment before one finite compiler/build/catalogue/body observation. Restore the entire lower4a685 source on every exit after the observation. A passing reproduction qualifies only that lower stored frame and reached decision. All24 Complex-inner-hyperlink lifecycle rows, the120 denominator, LOCAL349, F395 Simple debt, F396 and final gates remain pending.

## Q-S961-INT-915, carry actual hyperlink run projection ends

Register under S96.1 F-X349 from independent Q914 admission observation pass1 D1 at worker crates/rdocx-oxml/src/text.rs:11504, :21735 and :29133. The exact lower observation records valid outer and child spans, successful outer geometry and child association, then a missing child separator projection-end lookup. Source inspection identifies the ordinary hyperlink return/merge omission, distinct from the directly observed lookup. This is one product metadata-flow defect, zero smells and zero nitpicks.

INT adopts the existing single-pass producer repair. accepted_hyperlink_bookmark_projection returns its current AcceptedBookmarkProjection alongside local Vec<(usize, usize, usize)> physical-run end records. Capture each triple immediately after that traversal's existing physical-run counter increments, using its actual independent accepted/tracked counters. Carry this vector through the existing private ParsedHyperlinkChildren. At its sole CT_P merge, capture physical run_start plus the pre-append parent accepted/tracked offsets, rebase each axis independently and append genuine records to run_projection_ends. Keep aggregate totals, bookmark/raw/revision order, map/source merges, grammar, first errors and every complete-result guard unchanged. Revision-only/raw-only input creates no invented physical record. No second traversal, parser, public API, module, fallback lookup, Field construction or source forcing. Existing resource limits remain unchanged.

Freeze a coherent producer/consumer and existing-carrier regression successor with exact inverse before independent affected review. Require the exact831-byte input to produce the actual outer REF and Complex PAGE child with retained link/deletion source, zero/one/many physical-run and nonzero independent parent-offset/revision controls, genuine identical-test old/fixed outcomes, and all120 HTML lifecycle rows without weakening their24 Complex-inner-hyperlink obligations. F395 Simple debt remains separate. No further diagnostic campaign is needed for this omission, and no product GREEN or completed LOCAL gate follows this disposition. Q916 separately records F389 test placement, next unusedQ917.

## Q-S961-INT-917, reopen emitted paragraphs under their real namespace parent

Register under S96.1 F-X349 from independent Q915 old-frontier pass1 D1 at frozen text.rs:31953 and :32035, with writer helper :41053 and standalone-reader contract :21263. Two new paragraph tests feed a context-dependent emitted paragraph into a reader requiring declarations on its standalone root. Preserve the actual old promotion REDs and the unknown old Case3 matrix row. This is one test-carrier defect, zero smells and zero nitpicks.

INT adopts only the two reopen arrangements. Keep each actual emitted paragraph byte-for-byte inside an ordinary document/body parent carrying that fixture's real original w/r bindings and, for the opaque fixture, its actual x=urn:foreign binding. Use CT_Document::from_xml and its actual single paragraph for every unchanged reopened-owner/value assertion. No loose parse helper, guessed binding, paragraph rewrite, new Field, grammar change or accepted-error waiver. The exact831-byte whole-document test remains unchanged. Freeze the bounded test-only delta and full inverse, retaining identical corrected tests on old production for applicable controls. Obtain affected independent assessment and actual corrected lifecycle results. This carrier repair does not explain or waive the separate HTML empty-anchor frontier. NextQ918 remains reserved for that actual frontier's independent classification.

## Q-S961-INT-918, defer Field-result links until actual HTML payload

Register under S96.1 F-X349 from independent Q915 HTML-frontier pass1 D1 at emitter.rs:500-523 and actual lib.rs:724. The fixed metadata producer qualifies99 lifecycle rows, then the named parent-scalar row emits an empty anchor after its authoritative scalar. Preserve the scalar-only expectation and21 unqualified rows. This is one Field-result HTML emission defect, zero smells and zero nitpicks.

INT adopts only local deferred wrapper emission in emit_prepared_field. Render each selected run exactly once into one reused HTML buffer through existing emit_run. Transition/open/close the actual safe link and append only when that buffer has emitted payload. Empty output does not transition the active link. Keep normal final closing, preparation, selection, scalar fallback, URL/escaping policy and real nonempty text/style/code/special/image/break/whitespace output. No text-emptiness heuristic, skipped getter, second preparation, global anchor removal, source mutation or parent-authority change. Freeze the bounded emitter and existing-carrier controls with exact inverse for independent assessment and genuine old/fixed evidence, then complete the unchanged120 lifecycle body. Q917 remains separate test-carrier work. No further diagnostic is required for this observed wrapper defect.

## Q-S961-INT-923, qualify the real locked-descendant fallback relationship

Register under S96.1 F-X349 from independent A6 qualification pass1 D1 at frozen HTML fixed.rs:1159 and :1179-1182. Actual normalization returns Ok for the child-refresh fixture, invalidating its assumed refusal premise. A lock does not unconditionally forbid that Field's own refresh. The existing locked-owner guard is reached by explicit ordered display replacement encountering a locked nested Field. No product defect or M13 kill is established.

INT adopts a normal parsed three-level fixture from existing lower deep-ownership shapes: Complex root, ordered Complex child and retained Simple grandchild. Assert those actual owners and the child's ordered projection before editing. Preserve the root scalar, override only the actual child's current scalar and lock its actual grandchild. Root normalization descends into the child's explicit replacement and must produce the precise existing locked-descendant error. Preparation must return None, then unchanged current child-derived HTML/Markdown, stale-root discrimination and no-mutation assertions must pass. No fabricated Source/geometry, source flag, stubbed fallback, root scalar override or product change. Keep the failed epoch and passing four DeletedText controls unchanged. Freeze the bounded fixture replacement and qualify its real premises before granting M13 mutation credit. NextQ924.


## Q-S961-INT-926, overlay accepted Field properties before HTML markup

Register under S96.1 F-X349 from full independent implementation pass1 D1 at frozen emitter.rs:341-363, :403-418 and :488-502. Outer strong, emphasis and strike wrappers remain open around prepared children and fallback segments, so an explicit child false cannot clear inherited formatting. Markdown overlays that value correctly. The source establishes the defect, while a new runtime regression remains due.

INT adopts resolving one effective property set from inherited outer properties and each selected child or fallback segment before emitting its markup. Do not enclose the whole Field in semantic wrappers its descendants must undo. Preserve unspecified inheritance, true overrides, ordinary adjacent content, current prepared/scalar/refused fallback, code and link boundaries. Use existing private module placement and concrete properties, with no public API or global ordinary-Run policy change. Add genuine accepted Simple/Complex and fallback controls for inherited true, explicit false, nesting and surrounding ordinary text. Record actual old-source RED before the bounded repair, then fixed GREEN and affected exporter checks. Existing lower/Native/reader and mutation evidence remains reusable only with explicit applicability.

## Q-S961-INT-927, keep the paragraph hyperlink context through Field HTML

Register under S96.1 F-X349 from full independent implementation pass1 D2 at frozen emitter.rs:282-325, :403-414 and :488-529. The paragraph opens its real hyperlink before Field dispatch, while the Field helper independently opens an accepted inner hyperlink. Their composition can emit nested anchors. The current lifecycle matrix has no enclosing paragraph href and does not qualify this combination. No executed fixture or F395 resolution is inferred.

INT adopts carrying the actual active outer target through Field emission. Preserve the paragraph-owned target when it already owns the emitted content, and permit the selected inner target when no enclosing target exists. Keep deferred nonempty emission, safe URL and escaping policy, current owner order and no input mutation. Qualify a real current Field owner combined with the actual enclosing paragraph hyperlink through the existing normal carrier. Assert exactly one effective anchor layer, literal target/label, empty children, adjacent boundaries and the existing no-outer inner-link control. Do not remove all Field links or fabricate a qualified owner. Remediate in the same bounded HTML phase as Q926, retaining both old-source failures and independently reviewing the final complete implementation again. NextQ928.


## Q-S961-INT-929, clear the earned scoped lint gate without changing Field policy

Register under S96.1 F-X349 from the actual combined strict three-package Clippy failure after all ten affected HTML bodies and M12 replay passed. Lower text.rs:6819 and :6830 have needless double borrows. The typed-cache predicate at :26893-26905 is an equivalent match-like-matches lint. Full microscope pass2 is clean on its recorded source, while the scoped gate remains failed.

INT adopts only the two needless-borrow removals and an equivalent matches expression retaining all ten true content patterns, including SpecialCharacter, with the existing properties and iterator short-circuit behavior. No lint suppression, semantic change or expectation reduction. Reuse unchanged HTML, Native, Markdown, reader and mutation evidence by source applicability. Requalify the affected lower predicate controls and soft-only exclusion mutant on the new expression where its old literal scope changed, then the strict gate. Obtain an independent affected pass3 for these subsequent source edits while retaining pass2's complete unchanged assessment. Prepare remains forbidden until actual scoped checks pass. NextQ930.


Q929's later strict attempt reached three repeated Markdown collector return-type warnings and three test-only lower borrow warnings. INT adopts one private nongeneric MarkedPieces alias for the existing Vec<(String, Marks)> type and removes only those test double borrows. Exact alias expansion/inverse and unchanged body/expectation proofs preserve the concrete types and policy. No suppression, new API, source file or behavior is added. The following combined strict three-package attempt actually passes on the frozen corrected source. Its final ordinary format/prose/adapter/diff refresh and independent affected review still require their actual records before prepare.


## Q927 reopened Markdown enclosing-target precedence at integration

INT adopts independent integration-link-context pass1, one defect and zero smells/nitpicks. Retain Q927. The actual paragraph collector has both targets but field_link.or(outer_link) prefers the inner Field target. The genuine four-case Complex typed-model composition checked HTML only, so the prepared handoff overstates Markdown ownership. F395 A3 preserves existing enclosing precedence and assumes F349 context support. Its separate Simple ingress repair is not this current exporter defect. Earlier clean lint review remains valid within its affected scope, while integration is held.

Adopt only outer_link.or(field_link) at the common segment join. Keep accepted ownership, marks/code, reference lookahead, escaping, empty handling and no-outer inner links unchanged. Extend the existing same-input four-case Q927 body with exact Markdown target/label/boundary and no-mutation assertions, preserving all HTML and current owner/child premises. Record genuine old-source failure and fixed success, then affected lint/format and independent changed-source review. No new parser dependency or module is needed for the HTML crate. Actual production-reader target events remain part of the existing Native/final reader union and F395 A3 cases, without replacing them by a modeled reader or claiming new local reader execution. Original local A7 reader evidence retains its actual source applicability.

The first prepared source987e03c4 and handoff3341ebfd remain immutable historical receipts, not integrated or consumed acceptance. Do not rewrite them. Append normal correction and refreshed handoff commits, update the actual Head and source-sensitive proofs, validate the handoff again and preserve all named final debt before integration. No new finding ID, F395 waiver, public API or baseline change is granted. NextQ930 remains unused.


## Reopened Q927 actual qualification and refreshed preparation

Independent affected implementation pass4 reports zero defects, zero smells and zero nitpicks on Markdown2bf63316 and HTML tests d9072a18. The genuine old four-case collector fails only the nonempty outer-covered Markdown target. Fixed same-input Markdown/HTML and five affected context bodies pass, followed by strict three-package Clippy and final format/prose/adapter/diff checks. Root authenticated all108 ordinary members of the final packet, manifest86096814974b062895751aa12833cd0de272be6aea035c317e741b3edf04bc94. Five peer sources and all fourteen qualified mutant fault scopes remain applicable. No new actual-reader run, F395 ingress repair or final acceptance is claimed.

Normal append-only correction and refreshed handoff commits may now proceed with the actual new Head and validated source identities. The earlier prepared commits remain unconsumed historical evidence. Integration, genuine LOCAL349 completion/ancestry, cleanup and all final union debt remain separate actual steps.


The first worker preparation section below is preserved verbatim as the historical987e03c4/3341ebfd attempt. The current refreshed preparation follows it and supersedes its source-sensitive claims.

## Current worker preparation, 2026-11-25

The worker retains claimed Base3b19904b2fabfdc0d60dd668deb91ebf8a1be499 on work/f-x349-codex. The current canonical approved contract through Q929 and its later equivalent lint-tail adoption is copied exactly before the six fulfilled local checklist ticks and this preparation note. Earlier design/read-time source and all-design-barrier statements remain historical. Current WORKFLOW and INT approved-story implementation ruling govern this preparation. No final acceptance or provider-consumer ancestry is inferred from approval.

Actual local A1 and A3 to A6 cache/source-kind, accepted owner, scalar/current state, ordinary compatibility, Native consumer/visibility and unchanged-source/refusal/save-reopen controls pass within their recorded scopes. Local A2/A7 observes the actual in-repo parser on4618 plus restored24, total4642, the exact seven-character guard,36 positional/literal Tab rows and four additional reader-context controls. No independently packaged actual cmark or final two-reader union is claimed. Fourteen distinct compiled semantic variants have named failures and exact restorations. Initial M05/M07 selector survivors remain uncredited. Actual final M07 and M12 changed-path sensitivities and exact inverses carry their qualifications through the equivalent lint corrections.

The two bounded HLD10 paragraphs implement current intent. Strict changed-crate all-target/all-feature Clippy, formatting, prose, adapter drift and source diff checks pass on final seven source pins. Full implementation pass1 identified Q926/Q927, which are repaired and qualified by actual old-source failures and ten fixed affected HTML bodies. Full implementation pass2 and affected pass3 end with0defects,0smells,0nitpicks. Their exact canonical records are included in the worker. The earlier actual failed qualifier/lint epochs remain retained, without false GREEN or kill credit.

Evidence is retained in the existing F-X349-progress.md and immutable packets: mutation-campaign-20261125 manifest4f8f4496, local-reader-run1-20261125 e6aec47c, Q917-Q918-run1-20261125 ecde3b66, Q923-fallback-run1-20261125 6c5e5f9a, Q926-Q927-remediation-20261125 runtime0a7a6c70, Q929-lint-repair-20261125 869d40ba and Q929-lint-tail2-20261125 ae8fb5ac. Full packet names use the F-X349 prefix. Detailed exact requests, input/source/artifact guards, raw streams, first failures and applicability are preserved there, without executing saved artifacts.

This is sprint-final-acceptance preparation only. LOCAL349 conjuncts1-4 are qualified locally. Conjunct5 includes the clean source microscope and remains incomplete until normal validated handoff and reviewed integration occur. Conjunct6 requires the integrated source and genuine gate to be actual ancestors of F395 Base before its claim. Plan status remains approved and shared execution remains in-progress. F395 imported Simple metadata and F396 RTF importer AD preservation remain separate. Actual external two-reader A2 raw/qualified e/s/r and character/mark/code/tab union, complete suites, native/application/installed/Word/schema/hash49/seven-sample/F286/hosted-CI/SemVer/version/binding/WASM/package/fullverify/policy/review/close debt remains pending. The global policy gate retains its known environment failures and no waiver. Existing49 baselines are unchanged and final harness is deferred, expected unchanged. No delivery ledger, final acceptance, push or completed feature is claimed.


## Current refreshed worker preparation after reopened Q927

The first source987e03c4 and handoff3341ebfd remain immutable, unconsumed historical commits. Root held integration after the actual enclosing-target precedence defect was identified in Markdown. The same genuine four-case typed-model composition now asserts exact raw Markdown target, complete current label, adjacent boundary, empty-child and no-mutation behavior in addition to unchanged HTML and real owner/source/child premises. Actual old-source collector fails only the nonempty outer-covered target, splitting L/label/R into outer/inner/outer targets.

Only the common join changes to outer_link.or(field_link). Current Markdown2bf63316 and HTML tests d9072a18 pass the same four-case body and five affected context bodies, including full120 lifecycle, special/literal, both fallback controls and DeletedText4. Combined strict three-crate all-target/all-feature Clippy and final fmt/prose/adapters/diff all pass. Independent affected pass4 reports0defects,0smells,0nitpicks. Its exact record and the integration concern record are included. Root authenticated the complete108-member runtime/source packet manifest86096814974b062895751aa12833cd0de272be6aea035c317e741b3edf04bc94. All five peers and all fourteen qualified mutant families retain their documented source applicability, with no unnecessary native/reader/mutant replay.

This qualifies current raw Markdown and HTML exporter ownership, not a new actual-reader target-event execution or combined-XML ingress. Existing Native/final actual-reader union and F395 A3 target events remain required. F395 Simple ingress and F396 RTF AD importer debt stay separate. Append-only correction and refreshed handoff commits follow normal validation. No earlier commit is rewritten and no source code changes after the correction Head. Local checklist ticks remain actual, status remains approved and all integration/ancestry and named final gates remain pending. Shared execution, ledgers, totals, push, tags and completed status are not worker-owned and are unchanged.


## F-X349 genuine LOCAL349 provider completion, 2026-11-25

The reviewed implementation is integrated at8772dec0 from source5f7f0c44 and validated refreshed handoff50bb9b95, consumed with exact custody. All six product/test files equal the independently reviewed worker. The canonical19 HLD10 comparison lines and the two approved Field paragraphs are preserved. The sole conflict was delivery checkmarks and preparation notes, with byte-exact reconstruction proving the complete current canonical contract retained. No semantic source conflict or affected product re-execution was earned.

Actual LOCAL349 cache/owner/consumer/ordinary/refusal assertions, local4642 in-repo reader and seven/36/context controls, fourteen meaningful mutation families with current M07/M12, full and affected zero-finding reviews, scoped gates and validated preparation/integration satisfy the approved implementation checkpoint. Record provider implementation completed to unblock F395 only when its claimed Base descends from this source and checkpoint. Plan remains approved. AS_BUILT, SPRINT_TRACKER and final plan completion wait for the actual final union. All actual external two-reader, native/Word/schema/installed/workspace/hash49/seven-sample/F286/hostedCI/SemVer/version/fullverify/policy/review/close debt stays pending. Mandatory policy remains unpassed with the existing seven environment errors and two skips, without waiver or a false successful global gate.
