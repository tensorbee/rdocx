# F-X345, Write ruby base and annotation in Markdown

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: F-X337, F-X349, F-X358
**Test gate**: regression

Design approved on 2026-12-04 after the actual Source6 representative and independent design closure pass2. Root15859/ccfc7c observed four complete HTML PASS, with Source5 Native1PASS explicitly reused under fresh input equivalence and zero fresh Native executions. The earlier read-time reconciliations and failures below remain historical evidence. Approval does not claim provider completion, formal implementation, final reader acceptance or sprint completion.

## Problem

Historical Native authoring writes LBASER for a ruby whose base is BASE and annotation is omitted. Schema-valid run-owned import writes LR and has no typed ruby under the current incorrect core representation. Custody s961-f345-feasibility-1/run.log retains both actual observations. These are two distinct failures. F358 owns actual run parentage, required properties, base projection and editing. F345 consumes the actual corrected typed owner and adds a readable annotation to Markdown. It must not hide a core import repair inside an exporter or claim the old schema-valid base-loss fix as its own.

Current Markdown has no ruby dispatch. Its complete RunContent match in reference_text and ordinary collect_run_pieces and the wildcard early code branch all need a disposition when F358 adds RunContent::Ruby. The accepted paragraph projection must retain actual ruby ownership instead of flattening away its annotation.

## Spec reference

- HLD14 F-X345, base-plus-annotation CommonMark output, pinned pulldown-cmark/cmark-gfm neighbors and actual F337/F358 dependencies.
- HLD10 Word Markdown conversion around5254-5298, visible text, literal escaping, emphasis/code/hyperlink behavior and line/heading/table normalization.
- HLD04 ruby publication and actual source preservation. F358 must correct the current paragraph-owned representation before this consumer is implemented.
- F337 approved contract and actual LOCAL checkpoint2b941326, separate physical code-run boundaries and both-reader exact character expectations.
- F358 sole approved plan1545633B0d9d19e3459ccfd821da856589816e3a9e2fbf206521da4dbb0157988c4dc488, Approach, private COW accessors and adopted G1/G2 contracts: selected RunContent::Ruby(CT_Ruby) under CT_R.content, borrowed base_runs()/ruby_text()/properties(), physical outer run ownership and supported typed/raw boundary. Approval selects the contract, not integrated provider availability. Its old private checkpoint and direct-field notation remain historical.
- F349 approved sole plan, Exporter algorithm and precise fallback: exact prepare_field_display(&Field) -> Option<Field>, one current candidate per request, authoritative ordered/nonordered selection and original effective semantic fallback. Q446 makes this an actual formal provider.

## Dependency readiness

Current BACKLOG/CURRENT retain F337 done, F349 done and F358 in-progress. F349's shared Field-display implementation is integrated and callable. F358 has an approved operative contract and a distinct working implementation, with incomplete LOCAL qualification and integration. Its actual current borrowed Ruby readers exist in that worker. These facts are not F345 annotation evidence or a claim of integrated Ruby availability. Historical read-time sections below retain their original source and status. No dependency status is changed here.

Q446 selects ALL three providers in the header and HLD14. F358 now has the approved typed-owner/getter/factory contract identified above. Before F345 approval, require its composition with F349's approved current-selection contract, the mandatory source-pinned representative callability and valid-typed preparation/projection discriminators below, and different-agent assessment. Before claim, ALL three must be genuinely complete with required integrated ancestry. F349's actual prepare_field_display implementation and existing Markdown selection path are available. Integrated Root lower source and F358's dedicated working implementation are distinct epochs, as recorded in the current-provider reconciliation below. Missing integrated provider completion is not F345 semantic RED or permission to create a local substitute.

Do not apply a private full lower source image, restore flat paragraph ranges, add a public Field getter, clone/reparse a replacement owner or invent a Source operation. F349 owns shared emitter.rs preparation and HTML wiring. F345 consumes it in Markdown and retains every valid typed Ruby and exact scalar/failure fallback criterion. Any demonstrated interface or scope change returns to Root before implementation rather than silently narrowing A1/A4/A6.

## Approach

Edit existing crates/rdocx-html/src/markdown.rs and tests in its existing module and existing Native regression entrypoint. No new public API, file, module, trait, generic, dependency or feature. Product scope is Markdown only. F358 owns core schema, HTML ruby representation, plain text and editing/layout/defaults.

Adopt a literal reading form: BASE followed by one ASCII space and parenthesized ANNOTATION. The plain example is BASE (READING). Empty annotation emits BASE alone, with no separator or parentheses. Empty visible base with a nonempty annotation emits (READING), without a fabricated leading space. Both empty emit nothing. The annotation's actual whitespace is not trimmed by this ruby projection. Existing enclosing heading/table/code normalization still applies and is tested separately. These are visible reading delimiters, not native ruby layout or an HTML ruby promise.

Use the current concrete formatted-piece pipeline. Emit actual accepted base runs once, in their owned order, then the separator/opening parenthesis, actual accepted annotation runs once, then closing parenthesis. Preserve actual inner run marks over inherited outer marks under the existing overlay rules. Delimiters inherit the outer ruby run's ordinary marks. Do not flatten base/annotation into one Markdown string that loses differing formatting, and do not reuse paragraph flat base_start/base_end indices removed by F358.

Reuse the existing substantive collector and its actual private argument order below. Its current segmented ordinary and prepared-Field callers already pass inherited marks. Recursive Ruby children receive effective containing marks through that same existing parameter, without adding a forwarding layer or reordering current callers:

```rust
fn collect_run_pieces(
    run: &CT_R,
    styles: &CT_Styles,
    images: &mut crate::emitter::InlineImageEncoding<'_>,
    pieces: &mut Vec<(String, Marks)>,
    following: &str,
    inherited: Marks,
);
```

Use inherited.overlay(run.properties.as_ref()) for ordinary marks, including explicit false overrides. Code-style selection remains the actual physical run/style decision. This changes one substantive policy owner rather than adding a forwarding wrapper. Keep actual physical child-code boundaries and source kinds through collection as F337 requires. The existing renderer may join adjacent code runs when nothing is emitted between them, exactly as F337 selects, rather than forcing separate reader Code nodes. An outer run in the code style still emits one code span for its physical content, including the ruby reading form. Its projection uses existing code rules for tabs, breaks, specials and cached display, rather than feeding escaped Markdown back into code. Ordinary ruby child code runs retain their own code semantics. Exact code/source-kind and field-cache controls must prove this design before approval.

Update reference_text and bounded reference_ahead to see the same actually emitted ruby reading form. An ampersand before, within or after the base/annotation must not accidentally create an entity across an item boundary. Keep REFERENCE_REACH bounded and actual source traversal accounted, without building unrelated paragraph text repeatedly. Ordinary emission uses push_escaped_text for literal content and the existing image/link/mark paths, never raw unescaped annotation HTML. The reading parentheses cannot authorize a link destination, raw tag, image or new container from input text.

Do not duplicate annotation in accepted_view_with_field_owners, hyperlink segments, related stories or alias projections. Use the actual accepted F358 Ruby owner once. Imported raw/unsupported ruby stays under F358's preservation boundary and is not parsed again by this Markdown consumer. Do not traverse an opaque raw subtree to recover annotation text outside that contract.

## Consumer map

| Consumer | Existing operation and ownership | Required lifecycle evidence |
|---|---|---|
| Native | Document::to_markdown(&self)->String and to_markdown_with_diagnostics(&self)->(String,Vec<String>) | Current authored/imported owner, mutate, save/reopen, unchanged diagnostics except existing chart policy |
| Lower exporter | to_markdown and to_markdown_with_charts through HtmlInput | Same typed base/annotation source as Native, no duplicate flat runs |
| Formatted pieces | Ordinary run, outer code early branch, field display and reference lookahead | Exact text/marks/order and source-kind semantics, A1-A6 |
| Containers | Paragraph, heading, list/quote, body table cell, admitted accepted owners and both existing preformatted paragraph styles | Existing paragraph/cell and one_line policies, raw block source kinds, fence and quote rules, A4/A7 |
| Python | Existing Document.to_markdown(self) -> str, binding document.rs:13705 and _rdocx.pyi:1098 | Same current body through Native, actual installed 3.9/3.12 same-input final qualification, no method/option/stub change |
| WASM | Existing Rust to_markdown(&self) -> String, JavaScript toMarkdown(), rdocx-wasm/src/lib.rs:102-104 | Same Native body delegation, final WASM check and same-input body comparison, no new export |
| CLI | Existing convert md/markdown arm, commands.rs:909-919, Native to_markdown_with_diagnostics then push_markdown_stories | Compare the same body separately from the unchanged readable-story suffix and chart diagnostics, not whole CLI/Native String equality |
| HTML/plain text/layout | Existing distinct consumers, owned by provider or unchanged | No F345 annotation insertion or geometry changes outside Markdown |

## Behavior contracts and evidence

| Contract | Required behavior | Evidence and limit |
|---|---|---|
| Reading notation | BASE (READING), absent annotation suppresses delimiters, empty base has no leading spacer | INT recommendation, no prototype/judge outcome yet |
| Ownership | Actual owned base/rt runs once and physical source order | Current loss proven historically, F358 approved model/projection pending |
| Mark/code/literal policy | Current mark overlays, separate source code boundaries, exact escaped text and code normalization | Actual current emitter inspected, representative Ruby branch unbuilt |
| Imported preservation | Supported typed ruby emitted, unsupported opaque ruby left to provider boundary | No new raw XML admission or schema/native proof |
| Publication state | Read current actual model, no stale cached projection or mutation from export | No new cache, actual mutation/read/reopen test pending |

## Acceptance criteria

A1 Actual F358 Native add_ruby and schema-valid imported run-owned Ruby produce exact visible base plus annotation, once, in reading order. For surrounding L/R, plain BASE/READING gives LBASE (READING)R. Any core base loss remains owned by F358. Provider Base without only F345 annotation logic must compile and fail the annotation assertion, then fixed passes the identical assertion.

A2 Mixed outer run L/Ruby1/M/Ruby2/R and multiple base/annotation runs preserve physical order, each annotation once, no old flat-range duplicate. Empty annotation/base/both and whitespace-only content use the declared notation and existing container normalization. Two neighboring ruby owners never share an annotation accidentally.

A3 All existing applicable F335 fourteen neighbor-space vectors and punctuation classes, ordinary/bold/italic/bold-italic/strike/code, empty inline owners and hyperlinks. Both judges must agree on expected visible text and marks, with exact tabs and line tokens kept separately from whitespace-normalized comparisons. No raw HTML ruby fallback is introduced.

A4 Code outer run, code base/annotation child, both existing HTMLPreformatted and HTMLQuotedPreformatted paragraph styles, literal backticks/brackets/ampersand/entity-looking sequences/raw-tag text, Unicode and specials. Escaping and source kind remain correct before/inside/after Ruby. Existing field cached display in admitted Ruby children stays visible through its actual provider projection. No code-path wildcard silently drops Ruby or field text.

A5 Literal boundary adversaries include ampersand before Ruby, annotation beginning a named/numeric reference continuation, trailing ampersand and following ordinary run, marker punctuation split between base/annotation, link label and link-adjacent punctuation. Expected original characters and annotation notation remain literal in both readers, with no generated link/image/raw HTML.

A6 Fresh output after actual approved Ruby mutable annotation/property/base edits, including checked child base replacement/split, and held fresh Native handles plus save/reopen. Export is read-only and has no persistent ruby cache. Invalid provider edit leaves document unchanged and export agrees with the prior value. Do not invent a Ruby mutation API before F358 approval.

A7 Paragraph, heading1..6, quote/list, table cells and both existing preformatted paragraph styles use the existing container transformations. Breaks and tabs follow current Word Markdown policy, including exact br where one_line already writes it. No promise of Markdown reimport preserving native Ruby geometry or creating a Ruby node. Literal base/annotation remains readable after ordinary Markdown import where its existing scope permits, without making F344/F351 implementation prerequisites implicitly.

A8 Existing non-Ruby F335/F337 expectations and seven sample exports remain unchanged, with applicability checked by source. Current typed Ruby sample output changes, if any, must be enumerated from actual provider source before commit. No speculative baseline repin or claim that native render geometry changed through this exporter. Final binding, hash and three-host compatibility remain due.

## Test matrix

| Combination | Decisive assertion | Wrong implementation rejected |
|---|---|---|
| Authored/imported, simple/mixed/multiple owner | A1/A2 exact sequence and multiplicity | Annotation omission, old flat-range duplicate |
| Fourteen neighbor-space vectors and marks | A3 both reader semantics | Raw concatenation causing emphasis/link activation |
| Outer/inner code, literal/field/special content | A4 exact chars, source kinds and code tokens under F337's actual join law | Early return omission, forced wrong code split or double escaping |
| Cross-boundary ampersands and markup punctuation | A5 literal input text with no synthesized link/image/tag. Existing writer-owned emphasis/br tags and actual link context keep their selected behavior | Stale/inconsistent reference lookahead or treating annotation literals as markup |
| Actual child edit/split, fresh and reopened output | A6 | Snapshot projection or wrong physical owner |
| Heading/list/quote/table | A7 | Paragraph-only annotation or container-normalization bypass |

## Test plan

The source-qualified annotation representative is complete for the preapproval boundary. Source6 Root15859/ccfc7c passed all four complete HTML bodies, including both-side checked Complex children, Simple/Complex outer Fields, noncontiguous ordered current owners, annotation-only edits, held state, scalar override, real optional refusal and the full28-row context tail. Source5 Root58370/af218a supplies its explicitly reused Native lifecycle PASS. Independent source pass6 and design closure pass2 each report0defects0smells0nitpicks. Both-reader calls, finite inputs and independent tokens are prepared, while actual external comparisons remain final-integrated-only. This does not supply actual claim-Base RED or full implementation acceptance.

Implementation tests belong in the existing Markdown module and Native regression entrypoint, no new test binary. At actual claim add assertions first and run unchanged provider Base semantic RED. Fixed GREEN must use the same assertions and exact artifact/input guards. Preserve already-passing base projection, ordinary code and literal controls as controls. Add no new tests for the unchanged layout implementation.

Pinned judges are pulldown-cmark0.13.6 and cmark-gfm0.29.0.gfm.13 via cmarkgfm2025.10.22. Use pulldown_cmark::Parser::new_ext with Options::ENABLE_TABLES | Options::ENABLE_STRIKETHROUGH. Use cmarkgfm.cmark.markdown_to_html_with_extensions with extensions=["table", "strikethrough"] and options=Options.CMARK_OPT_UNSAFE to retain the writer's existing raw inline formatting. The inspected cmarkgfm wrapper exposes these callables. Do not use github_flavored_markdown_to_html, whose extra autolink, tagfilter and tasklist extensions exceed this target. Retain raw writer HTML, without adding those unrelated dialect extensions or treating input annotation text as raw HTML. Authenticate exact versions/artifacts before execution. Prepare exact inputs and independent visible-character, mark/code and inline-token expectations during design. Actual two-reader comparisons run once in the final integrated union. Importer roundtrip is not its own oracle, and F335 whitespace-blind judgment cannot prove tabs/breaks. No reader run is claimed here.

Required precise mutants: drop annotation, drop base, emit annotation twice, restore old paragraph span addressing, omit Ruby from outer code projection, omit Ruby from reference lookahead, treat literal annotation as raw Markdown/HTML, merge separate physical code child owners, lose inherited or explicit child marks, stale snapshot after edit, and emit delimiters for empty annotation. Each must compile and fail a concrete named assertion or judge vector. Retain exact restored sources and fixed rerun. A fixture that the provider does not admit is not a semantic kill.

Earned local checks are the named in-repo Ruby assertions, affected F337 exact code boundary guards, source-applicable F335 focused neighbor controls, formatting, strict changed-crate Clippy, prose/adapters and independent microscope. Both pinned external readers remain mandatory once in the final integrated union with whole/lower/Native/Python/CLI/hash/risk/three-host gates. No native Word, geometry, timing/RSS or external layout claim follows from Markdown success.

## HLD impact

- docs/hld/14-development-backlog.md: retain the actual shared field-display provider dependency and implemented Ruby consumer scope with registered S size and regression gate.
- docs/hld/10-bindings-spec.md Word Markdown paragraph: document the literal base plus parenthesized annotation, empty cases, current formatting/code/container/literal policy and unchanged non-Markdown projection boundaries.

F358 owns HLD04 actual schema/representation/default changes. F345 does not duplicate or reverse that provider contract. If prototype reveals an additional required HLD intent change, revise this file list before implementation.

## Risk routing

Shared semantic behavior: Native/lower/Python/CLI delegate to one emitter, compare the same owned Ruby through source, accepted projection, output and reopen. Parser/serializer output: both actual pinned readers, literal markup/entity boundary and retained unsupported owners. Cached read projection: actual annotation/base fact-changing edits and current physical owner, no persistent exporter cache. Public behavior: intentional Ruby output correction with no new signature, actual sample delta inventory and final compatibility union. No layout/font/unit/crate-edge/module/trait/generic/feature change in this consumer.

## Hash harness

Expected unchanged only if the actual provider's harness samples contain no emitted Ruby. Check generate_all_samples and actual produced model before adopting that expectation. If an existing Ruby sample changes, state its exact output delta separately and review it. The49entry baseline is never re-recorded. No new harness execution or result is claimed by this design. F358's declared newly visible/required-property deltas remain its own behavior commit.

## Implementation checklist

- [x] Reconcile the approved F358 typed-owner/getter/factory contract through mandatory source-pinned F349/F358 representative composition, then obtain different-agent review/INT approval.
- [ ] Claim only after genuine F337/F349/F358 completion and required integrated ancestry, re-pin source/config/callers and use exclusive own target.
- [ ] Actual provider-Base semantic RED and fixed GREEN, no missing API or core import failure called F345 RED.
- [ ] Local base/annotation/code/reference/literal/container and current mutable/reopened assertions. Prepare independent reader vectors during design and retain actual both-reader qualification once in the final integrated union.
- [ ] Exact meaningful mutants, source restoration and source-applicable existing controls.
- [ ] Both listed HLD10 and HLD14 intent updates, scoped checks and independent microscope until0defects0smells0nitpicks.
- [ ] Workflow prepare/integrate, final union and delivery records remain pending.

## Contract closure

The reading notation, actual consumer callables and minimum current-owner composition are approved after Source6 and independent design closure pass2. Actual four HTML PASS and explicitly reused Source5 Native lifecycle PASS qualify the bounded preapproval representative. Native checked-Field composition, complete source-applicable F335 neighbors/marks, actual claim-Base RED/GREEN, eleven meaningful mutants, seven-sample model/delta inventory, HLD10/HLD14 intent, scoped checks and implementation microscope remain due. Genuine completed F337/F349/F358 providers and integrated ancestry still precede claim. Both readers and all final union riders remain unperformed. Historical Source3 and failed later prototypes retain their actual source-bound outcomes.

## Adopted decisions and outstanding evidence

| ID | Scope | Recommendation and adopted direction | Status |
|---|---|---|---|
| Q-F345-1 | Visible annotation notation | Literal base plus ASCII space and parenthesized annotation, not raw ruby HTML. Empty annotation emits no added punctuation | INT recommendation adopted. Source6 representative qualified and independently assessed, actual final judges pending |
| Q-F345-2 | Marks and code | Preserve actual child marks over outer marks, keep physical code boundaries and outer-code reading form | INT direction adopted. Source6 representative and independent assessment complete. Both-reader inputs/invocations/independent tokens prepared, actual comparison retained once in the final integrated union |
| Q-F345-3 | Core imports and geometry | Consume F358, never repair core owner/default/layout here or promote its base fix as F345 evidence | Selected ownership boundary. Genuine provider completion and ancestry remain mandatory before claim |
| Q-F345-4 | Sample deltas | Inspect actual provider samples, enumerate any Ruby export delta, never re-record49baseline | Unverified implementation/final inventory |

No user question or self-review is requested. The independent reviewer must be a different actual agent. No product source slot is held by this draft.


## Current proposed F358 consumer reconciliation

This appendix governs interpretation of the earlier provisional CANDIDATE-CHECKPOINT and direct-field spelling for F345. It consumes the ONE current F358 draft c7cb0dc9e557b224188f523f844a69a627484f96ee972fe1852f7c899e3515f6, not an approved or shipped provider. The earlier historical source and custody observations remain unchanged. No reading notation, empty-case policy, acceptance criterion, public exporter API, dependency or implementation is added by this reconciliation. Root selection and independent assessment remain due.

### Borrow the actual current owner

The proposed provider places RunContent::Ruby(CT_Ruby) in actual CT_R.content. CT_P.rubies and Ruby base_start/base_end/base_range are removed. The exporter matches the actual content item in its accepted containing run, borrows that CT_Ruby for the synchronous traversal and reads ruby.base_runs() -> &[CT_R] and ruby.ruby_text() -> &[CT_R]. ruby.properties() -> Option<&CT_RubyPr> is current geometry/property data, not a source or text authority. The four COW state values are private. No direct struct literal, public Vec field, baseline/source_fact access, raw source getter, extra model clone or Arc address is required for reading annotation text.

The qualified current base/rt run slices carry the real child properties and mixed content. Descend those runs in owned order, dispatch nested RunContent::Ruby recursively, and emit each supported current annotation once. Nested Field content uses its actual current selected display policy before descent, never stored physical cache or captured Ruby bytes as current output. Do not append CT_R::text or cached_display_segments for the entire Ruby and then append its base again. F358's ordinary text and borrowed Field display APIs deliberately remain base-only. They cannot substitute for this structural Ruby reading form.

Native Paragraph.rubies/ruby and ParagraphRef.rubies/ruby enumerate direct annotations in physical run/content order only. They are not the exporter traversal for accepted revision/control/Field paragraphs. RunItemRef::Ruby carries the actual content_index, not an index into the interleaved Run.items enumeration. F345 requires neither RubyPosition nor a mutable Native factory merely to read. Existing accepted paragraph projection and hyperlink segmentation must carry the actual typed Ruby content and outer run properties once. If that provider projection loses the owner, return the exact provider seam for disposition rather than recovering it by parsing raw XML or recreating a flat range.

### Concrete existing callables and formatting

| Boundary | Actual callable or selected concrete private adaptation | Required interpretation |
| --- | --- | --- |
| Native entry | Document::to_markdown(&self) -> String and to_markdown_with_diagnostics(&self) -> (String, Vec<String>) | Build HtmlInput from the actual current document as before. Existing model/style/media copies and chart diagnostics remain real. Do not claim a new zero-copy Native path. |
| Lower entry | rdocx_html::to_markdown(&HtmlInput) -> String and to_markdown_with_charts(&HtmlInput, &HashMap<String, ChartTable>) -> String | Same existing emitter, no Result or Ruby option added. |
| Paragraph projection | CT_P::accepted_view_with_field_owners(&self) -> (Cow<'_, CT_P>, Vec<usize>) | Preserve accepted owner and existing code/hyperlink boundaries. It is not a mutable handle or new Source read. |
| Ruby read | CT_Ruby::base_runs(&self) -> &[CT_R], ruby_text(&self) -> &[CT_R], properties(&self) -> Option<&CT_RubyPr> | Proposed F358 public borrowed getters only. No COW detach or reset during export. |
| Formatted pieces | Existing collect_run_pieces, with concrete inherited: Marks argument added alongside its existing run/styles/images/pieces/following arguments | Existing ordinary caller passes Marks::default(). Ruby children receive effective containing marks. Use inherited.overlay(child.properties.as_ref()), preserving explicit false. No forwarding wrapper, trait or generic parameter. |
| Raw outer-code branch | Factor the actual early code content walk within markdown.rs if needed | Append raw child text and the same reading delimiters once, then the existing physical outer code span. Do not feed formatted/escaped Markdown back into code_span. Preserve existing special/break/tab/Field policy and physical ordinary child-code boundaries. |
| Reference boundaries | Existing reference_text, reference_ahead and run_has_ampersand | Observe the same visible reading delimiters and selected child text. Keep REFERENCE_REACH and real traversal/allocation bounded to the queried source, not repeated whole-paragraph construction. |

Current canonical source anchors are markdown.rs:703/724 for Marks and overlay, :762 for accepted projection, :817 for the sole present collector caller, :1018/:1046/:1058 for reference text/lookahead/ampersand, :1066 for the collector and :1074 for the code branch. Native document.rs:55600 delegates through build_html_input and :55699 constructs the existing owned HtmlInput. rdocx-html/lib.rs:128/:133 delegate to the one emitter. Provider getter and physical-owner contracts are F358-design.md:55/:59/:213, not available canonical Ruby definitions.

The only selected production consumer file is existing crates/rdocx-html/src/markdown.rs. Existing crates/rdocx/tests/regression_test.rs supplies Native integration assertions in the existing binary, so the prospective consumer source footprint is TWO existing files including tests. Native document.rs, rdocx-html/lib.rs and lower text/ruby files are read-only caller/provider references for this consumer proposal, not additional F345 product edits. If actual provider composition needs another changed file, name that exact caller and reconcile scope before broadening. Shared F349 changes must compose by intent, without whole-file replacement or silently declaring a new dependency.

Keep BASE (READING), all existing empty/whitespace rules, marks, outer-code precedence and container normalization exactly as already specified. Delimiters inherit outer ordinary marks. Child explicit bold/italic/strike false overrides outer true under Marks::overlay. Explicit or inherited Ruby numeric geometry does not alter the notation and is not converted into Markdown font units. Images, links, breaks, specials and cached Field text retain their actual existing emitter paths and diagnostics. No HTML Ruby fallback, unescaped annotation, duplicated flat projection or new container is selected.

### Field selection boundary remains substantive

This is the historical pre-Q446 callable stop. The selected shared-request section below supersedes this paragraph's old cached_display_segments direction for BOTH Field children within Ruby and Ruby within Field results. No independent Field-selection rule remains selected here.

At that read time, an actual Field child inside a Ruby line used cached_display_segments and current override semantics as the existing Markdown policy owner. For a Ruby contained in a selected Field result, cached_result_runs may expose only a current contiguous result slice, while stored_ordered_result is explicitly a stored-owner getter without currentness proof. A None current slice is not permission to traverse that stored owner. cached_result_owner_projection is a fallible owned normalization/admission path, not a borrowed getter or an automatic exporter fallback. Do not suppress its error, perform a hidden preparation/serialization, or change String-returning public APIs to obtain annotation text.

Actual existing lower text.rs:7331/:7359 expose current cache slices with their selection filters, :7323 explicitly exposes only stored ordered data, :6670 constructs a fallible normalized owned projection, and :8157/:8166 expose display segments. Current Markdown uses the last channel at markdown.rs:1154. F358-design.md:318/:320 requires base-only segments and parent override selection before descendant traversal.

Consequently the complete admitted Field-contained Ruby surface still requires actual provider/projection qualification: identify the already-selected current typed owner that reaches Markdown, including noncontiguous ordered owners and scalar overrides, before claiming A1/A4/A6 coverage there. If no existing public current-selection route supplies that owner under the unchanged exporter surface, that is an exact bounded callable stop for Root/provider disposition, not an acceptance waiver or a selected new getter. This appendix solves no unrelated F349 display loss and introduces no parallel Field selection algorithm.

### COW, clears and current output

Immutable getters borrow current state and must not detach, mutate baseline, mark dirty, complete properties or obtain writer permission. Existing HtmlInput/accepted-view ownership work remains as before and carries no new Source authority. Read/no-op, actual edit, explicit reset and checked refusal remain F358's distinct policies. An ordinary equal-value assignment or a no-op mutable borrow is not reset intent. Clearing properties through properties_mut, annotation/base vector edits through the provider accessors and contextual set_ruby_properties reset remain provider operations, not calls made by export.

After a successful approved edit, reacquire the current paragraph/run/Ruby and export those actual getters. Do not retain a projection across edits or use a COW baseline, source comparator, raw bytes or allocation equality as current output. A cleared annotation is observed as the actual empty current rt sequence and uses the existing no-delimiter rule. A property-only change/reset does not fabricate annotation text or change notation. Failed checked provider edits preserve the previous live model, so fresh export must retain its prior semantic result. Held cloned owners remain their own historical generations. Save/reopen is a separate real producer/read sequence, followed by fresh export and actual current owner checks. No persistent exporter cache or Source operation is introduced.

F358's B4 Native setter coordination is separate and currently under design. F345 neither specifies those evolving signatures nor manufactures a mutable reference into a Field projection. Its read-only getters do not authorize clearing an immutable Field cache or rescuing an incomplete authored Ruby that failed its checked constructor. Ordinary authored/imported supported typing, mandatory Ruby properties, legacy p-owned whole-raw preservation and existing typed missing/valueless-property states retain F358's exact boundary. Do not demote an already typed owner to whole raw or parse an opaque owner to make Markdown pass.

### Qualification and unchanged barriers

All A1-A8, both pinned readers, exact literals/marks/code boundaries, current after-edit/reopen assertions, meaningful mutants and unchanged non-Ruby controls remain binding. Core base visibility is F358 evidence, not F345 annotation RED. Missing getters/variant/projection, failed construction or unsupported fixture is its actual setup/provider stage, never semantic omission RED. Public String/diagnostic returns, existing panic/allocation behavior and chart diagnostics are unchanged. No new exporter error, normalization retry, font manager, serialization warmup or silent error fallback is selected.

The original HLD10 work-list entry, sample-delta inventory, immutable49 baseline and all local/formal/final riders remain exact. This supporting reconciliation supplies no new prototype, compiler, reader vector, SourceReady, P1, defaults/layout or lifecycle acceptance. F358 remains draft with B1-B4 and current source/type/resource/ownership qualification open. F345 cannot approve until the actual provider contract and this consumer's required representative callability/projection are reconciled, or claim before genuine F337/F358 completion and required integrated ancestry. Return concrete unresolved callables for explicit disposition rather than inventing another exporter API.


## Root current-provider reconciliation disposition

Root fully read and adopts the exact current-provider appendix after independent reconciliation pass1 reported zero defects, smells and nitpicks. Field-contained current Ruby projection remains the named material stop. F349 approved shared field-display preparation is the next concrete policy-owner reconciliation input, with no new public getter selected. Provider availability, any formal dependency amendment, representative qualification and formal approval remain pending.


## Shared Field display policy selected, Q-S961-INT-446

Root selects reuse of F349 approved concrete emitter.rs prepare_field_display(&Field) -> Option<Field> and its actual current owner/accepted projection and effective semantic fallback policy. This replaces the named unresolved Field-contained Ruby route with an exact provider direction, not an implemented helper or a new public Field getter. A valid admitted typed Ruby required by F345 must use the actual prepared typed path. Invalid/unpreparable low-level states and authoritative scalar-only overrides retain the exact F349 fallback without claiming typed annotation coverage. No new normalization/selection algorithm, error channel, parser, writer or Source authority is selected.

Add F349 as an actual formal prerequisite alongside F337/F358. Its contract is approved, implementation completion still precedes F345 claim. Exact shared ordinary/code/reference request factoring, projection costs and required valid-state composition need separate consumer reconciliation and independent assessment before approval. F358 remains draft. Root updates the actual plan header, HLD14 dependency and governing impact list now, preserving notation, every A1-A8 and formal status.

## Copied prose correction, Q-S961-INT-447

Root registers the actual prose-check failures at this plan167 and195 from the copied reconciliation. Replace only the two prose semicolons with full stops. Earlier immutable packets and ended reviews remain their actual source. This is punctuation-only correction with no product or algorithm change. The aggregate shell command ended0 because its final adapter check passed, while prose_check reported two violations. Do not treat that aggregate exit as a prose pass. Run prose_check separately after this correction and preserve its actual terminal. NextQ448.


## Shared F349 current Field display request wiring, proposed

Root has already selected Q446 and reconciled the actual F337/F349/F358 dependency header, HLD14 story intent/dependency and governing HLD14 work-list entry. Q447 corrected only the copied prose punctuation. This focused proposed append is against current sole plan3b4fa46eca5185b27c5e1b0d082306511c196f640176ca5009b90858f0ebe8b3 and HLD141bba571b19c4054dc9f9b782040068064965dc4c53672659e7ff06743d0f4a31. It supplies only the remaining shared consuming-request/typed/fallback/cost wiring. It neither reapplies an older conditional dependency patch nor allocates an ID. Status remains draft, actual helper completion remains pending, and all A1-A8/notation/public signatures remain unchanged. Earlier neighbor-only language is historical under the governing Q446 disposition.

F349's sole plan2c8b131ae53b89b9c33945d9ce956ffcf10305093e2f98cf564fbf4452a4eac6 is APPROVED design, not completed product. Its Exporter algorithm and precise fallback section owns current Field selection/preparation for both HTML and Markdown. Reuse its exact private coordination signature in existing emitter.rs:

```rust
pub(crate) fn prepare_field_display(field: &Field) -> Option<Field>;
```

The current canonical emitter has no implementation of this proposed helper. F345's consumer may call it from markdown.rs in the SAME crate once the actual F349 provider supplies it. No public Field getter, new exporter Result, module, carrier, separate normalizer, parse/save/reparse or Field-selection copy is selected. F3589d08f277 remains draft, providing the separate proposed typed RunContent::Ruby/COW/getter domain. Its B4 mutation protocol is not an exporter reader and is not independently reapproved by this amendment.

### One approved selection policy in every display request

Use F349's actual read-only prewalk, checked cached-field/depth bound256, one owned root Field clone, current cached-result postorder preparation, captured original effective_display, conditional refresh preserving explicit parent overrides and existing normalize_cached_result_owner. These are explicit approved read-only candidate effects, not hidden live mutation. F345 must not replicate that algorithm, independently refresh every child, parse captured raw Ruby or read stale physical caches to obtain annotation. The original Field/model/source remains unchanged on success and fallback.

A prepared candidate must preserve the original selected effective_display and actual source/owner checks. That base-only semantic equality is necessary for F349's policy, not sufficient by itself to prove Ruby annotation preservation. F358's real typed owner/current-state preservation and F345's structural/reopen/held assertions must demonstrate annotation survives actual candidate preparation and projection. No equality, raw match or stored-owner shortcut creates a Ruby.

For an authoritative ordered candidate use the approved cached_result_owner_projection and ONLY its accepted_run_paths/accepted_run order. Consume that actual accepted current owned projection synchronously and dispatch its actual typed RunContent::Ruby, borrowing base_runs/ruby_text. Do not replace it with stored_ordered_result. For nonordered candidate use cached_result_runs only when its selected concatenated semantic display agrees with current effective_display under F349's exact policy, including nested current selection. No scalar override revives superseded Ruby, child Field, property or source-kind facts. A genuinely scalar/string-only result retains semantic scalar authority instead.

The common policy owner remains F349. Within ONE consuming display request call prepare_field_display once for its owned current Field preparation. After Some, perform the approved step4 ordered projection/nonordered selected-run branch once at the actual consuming boundary and use that selected owner through that whole synchronous request. In the ordered case keep the returned owned CT_P local and iterate accepted_run_paths/accepted_run there, with no borrowed temporary escaping. Projection failure selects the original semantic fallback. Do not first project/discard solely for helper validation and then project again per renderer/leaf. This is explicit private placement of the approved step4, keeping the exact Option<Field> signature and all authority/fallback predicates. It does not return a new carrier or change the public exporter. Both existing HTML and Markdown consume that approved F349 policy. If actual provider code cannot supply this factoring with its existing APIs, preserve the concrete blocker before changing any signature or source policy. Ordinary formatted emission, inherited outer-code emission and reference_text/reference_ahead/run_has_ampersand use that same selected current policy. Separate existing lookahead and rendering calls are separate actual requests and may repeat the real approved work, not one hidden global memo or claimed zero-copy pass.

### Structural Ruby output and exact fallback

Within the authoritative typed route, traverse actual current accepted content, retain result-run/containing formatting and source kinds and dispatch Ruby structurally exactly once. Emit its base and annotation under the unchanged F345 BASE (READING), empty and whitespace rules. Field content inside a Ruby line itself reuses this SAME F349 current selection policy, not stored cached_display_segments. Stop unwrapped DeletedText according to the approved Field projection policy, without changing ordinary non-Field DeletedText semantics.

Ordinary formatted pieces inherit outer Marks and child explicit false overrides. Outer-code Field dispatch must precede or be explicitly handled inside the existing code early return, as F349 already requires. Its actual kind-aware selected content uses the approved Special-versus-literal code rules and raw Ruby reading form before the physical code span. Do not pass already escaped Markdown through code_span or drop Ruby/Field through the old wildcard. Child code boundaries remain F337's. Reference lookahead uses the SAME selected current visible reading text/delimiters and current override, with REFERENCE_REACH and actual queried-source bounds. No rendered typed child branch may coexist with stale stored-segment lookahead.

On optional preparation, missing child, normalization, owner projection or authority failure use the ORIGINAL effective_display_field_segments, exactly F349's approved fallback. Never cached_display_segments, stored cached_result or the failed clone. Preserve its selected nested/current scalar semantics, parent override and actual segment properties. Markdown applies existing text/code escaping to those semantic segments. Unknown kind provenance remains literal: fallback U+2011 in code remains U+2011, not guessed NoBreakHyphen. This is a deliberately specified Option fallback, not a newly swallowed public exporter error or a new error channel. There is no second preparation/normalization retry, panic-based success or quiet deletion of the Field.

An explicit scalar override or genuinely string-only current result legitimately uses semantic fallback, without reconstructing old Ruby annotation from source. Invalid/unpreparable low-level states retain the approved exact current semantic fallback and no-mutation witness. These cases are distinct from admitted valid states with authoritative typed Ruby content: those mandatory A1/A4/A6 inputs MUST succeed through typed preparation/current projection and structural annotation output. Their fallback is a failed prototype discriminator and concrete provider/consumer finding, never an acceptance waiver, blanket unsupported classification or requirement to alter the literal. No B3 incomplete/valueless owner is demoted to whole raw to evade that obligation.

### Cost, ownership and exact scope

One helper request counts its checked prewalk and actual cached-tree visits, root Field clone and all existing normalization/source buffers. Ordered cached_result_owner_projection has its own real current implementation at lower text.rs:6670: it may clone/stage a Field, project revisions and Arc::unwrap_or_clone an owned paragraph. Count those real internal clones/allocations/copy work. Do not call them free, claim the helper's one explicit root clone means one total allocation, or add a second custom semantic tree. The actual implementation must avoid projecting the same owner repeatedly within one consuming request. Different read/lookahead requests retain their real repeated cost, bounded by actual selected tree size/depth and existing normalization guards, not an asserted linear improvement.

This is read-only export preparation on independently owned candidates. It is not the effectful F358 B4 setter, a live current-model normalization, a Source operation/input/grant, writer permission or publication/warmup factory. Preserve actual failure effects confined to owned candidates and the original live/held owner on every branch. Public String/diagnostic methods and existing allocation/panic behavior remain unchanged, with no invented recoverable global OOM contract. Both HTML and Markdown keep the same F349 selected policy, while F345 changes annotation notation only in Markdown.

F345 product edits remain existing crates/rdocx-html/src/markdown.rs, with existing Markdown unit controls and crates/rdocx/tests/regression_test.rs Native tests: TWO existing consumer files including tests. Shared emitter.rs preparation and its HTML caller belong to the F349 provider implementation, not an undisclosed third F345 file. Native document.rs/lower text/ruby remain caller/provider references. If actual composition requires a further F345 file or changed shared private signature, reconcile that exact scope before implementation. No whole-file overwrite of F349 work is permitted.

### Readiness and acceptance

F349 is already the genuine formal dependency selected by RootQ446 because F345 needs its shared current structural Field route and exact scalar/failure fallback. F337/F358 dependencies remain. F349 now has actual integrated helper availability and completed provider status. Reconcile actual approved F358 typing/getters with that existing shared algorithm and F345 consumer callability/representative data before F345 approval. Claim still waits for actual genuine provider completion/integrated ancestry for ALL three. F349 depends on F337 and has no F345 completion prerequisite, so this addition creates no formal cycle.

Keep all A1-A8 and both pinned readers, exact ordinary/code/reference/marks/literals/containers, scalar parent overrides, nested current child changes, valid typed Simple/Complex and noncontiguous ordered Ruby, current edit/clear/reset/read-only/held/reopen and invalid preparation fallback witnesses. Actual F349 special-versus-literal controls remain its policy, not a second F345 repair. Missing helper/variant/getter, construction/projection failure or invalid fixture stays its actual provider/setup stage, not semantic annotation RED. A valid typed fallback is explicitly a failed qualification. Provider Base must already preserve corrected base and shared current Field behavior before omission of only F345 annotation counts as its RED.

No test, reader, compiler, SourceReady, funding/default/reset/layout or formal result follows from this proposal. Preserve HLD10 notation plus the actual HLD14 dependency work list, sample-delta inventory and immutable49 baseline, scoped/strict/mutants/independent microscope, and final Native/Python/CLI/hash/risk/three-host SemVer/F321/sprint gates. Different-agent independent assessment and Root disposition are required before applying this remaining consumer-wiring amendment or selecting source work.


## Root shared request disposition

Root fully read the current-base proposal and independent shared-field-display pass1 zero defects, smells and nitpicks, and adopts the exact shared request/typed/fallback/cost appendix. Original interrupted-base records remain historical and were not applied. Q446 dependencies and Q447 punctuation stay exact. Actual provider completion and representative composition remain required, with no formal approval or runtime credit.

## Current bounded closure, 2026-11-24

This continuation reconciles the main contract to the already adopted Q446 policy. It changes no reading notation, A1-A8, required mutant, provider semantics, public signature, product/test carrier or HLD impact list. The earlier clean reviews assessed their stated read-time proposals, not this new main-text reconciliation or a running implementation. No new finding ID is allocated. Historical statements that F349 was merely neighboring work, or that a Field child should use stored cached_display_segments, are superseded by the current dependency section and selected shared-request rule.

### Current source and caller evidence

The following are read-time ordinary source identities, not source availability for the proposed Ruby variant or helper. Re-pin before any implementation, especially after the separately owned F354 Document/Field work integrates. No running worker source is changed by this design.

| Input | SHA256 | Exact relevant boundary |
| --- | --- | --- |
| crates/rdocx-html/src/markdown.rs | 9cbd2e4ee8f7e07fbbd0911783c7c339bdee6012eeb23138a69e7ac2407f164d | Marks703/overlay722, accepted paragraph762, sole ordinary collector caller817, reference_text1018/reference_ahead1046/run_has_ampersand1058, collector1066/outer code1074/Field1152 |
| crates/rdocx-html/src/emitter.rs | 0eaceb150dad5b326dc9f8da62dfa8a13c20719d833e801b834ade17cddfb386 | Existing HTML Field consumer, no implementation of proposed prepare_field_display |
| crates/rdocx-html/src/lib.rs | ca7f8bc99bf44828b9f667091589d53480499a7b5201454a53afe78bd5886d99 | HtmlInput36 and existing public delegates128/133 |
| crates/rdocx-oxml/src/text.rs | c90347e665386f4fe8f0960fe8f9f5ab6e074d6df207619a4457d958b5ea15c8 | Owned fallible cached_result_owner_projection6686, stored-only7339, current selected runs7347, original effective segments8449, RunContent9143 without Ruby, accepted paragraph18565 |
| crates/rdocx-oxml/src/ruby.rs | 5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21 | Actual old CT_Ruby386 properties/ruby_text/base_start/base_end, not proposed private-state getters |
| crates/rdocx/src/paragraph.rs | 0346648860ff22a0f37f6ab830ead67379ac903069a2e4d46af2fa73ea9c4b7a | Current add_ruby1081 and direct ruby/ruby_mut1095-1105, immutable direct readers3112-3117, still old representation |
| crates/rdocx/src/document.rs | cb4feadb06f1b42bf8931a66cdbe9ea0d0c47f4fef011a4b125afa5f7a278b02 | Public Markdown methods55634-55645 and actual owned HtmlInput builder55650, current snapshot rather than whole-file immutability promise |
| crates/rdocx-py/src/document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 | Existing detached Native delegation13705-13706 |
| crates/rdocx-py/python/rdocx/_rdocx.pyi | 84a884a2db8f94d80c164ae6f02a5f5e04a2e376573fa80bddb712ddeea09ff3 | Existing to_markdown(self) -> str at1098 |
| crates/rdocx-wasm/src/lib.rs | b19a8468953fb90e07f7a10e40ceb9ebfe2bb2bd76ed8d918672962fbb4427af | Existing toMarkdown103 delegation |
| crates/rdocx-cli/src/commands.rs | a101c8e349fdb825c3145b60d07e524a8d95b705a9563b6a254fc2cd1cc8fe95 | Body conversion909-919, separate story suffix377 onward |

The governing F349 plan is approved at read-time fe6b8ba079128e08d46835999261701d8ff3014739c07a254131c6745b74b3c8. Only its shared Field-display contract is consumed here. F358 remains draft at read-time f25f6cc0cda1f7f0802980e681a089513718e10321d1e5a705924a563a43d717. This continuation reads its Ruby owner/accessor/base-display clauses only and selects none of its separate Source or resource witness work. Whole-plan hashes identify read time, not an expanded semantic audit or immutable future provider.

### One current request and concrete evidence grouping

Keep the prepared Field owned for the entire synchronous request. If the approved ordered branch yields Some(CT_P), keep that actual paragraph local while traversing its accepted paths and actual current runs. No run or Ruby borrow escapes it. If there is no ordered owner, borrow selected runs from the still-owned prepared Field only under F349's current semantic authority predicate. A scalar parent override is selected before descendant traversal. Never obtain a mutable reference to an owned projection temporary or return borrowed children after dropping it.

The structural Ruby branch reads base_runs()/ruby_text() on its actual owner. Ordinary formatted output and raw physical outer-code output are distinct sinks of this same selected content policy. Formatting cannot recover text from stale physical caches. Reference requests observe the same reading delimiters and selected current content, with actual traversal and candidate/projection copies counted. REFERENCE_REACH bounds the retained continuation, not a claim that preparing an entire Field or inspecting a Ruby is constant work. No fresh global cache, performance threshold or measured improvement is selected.

The following are proposed test names in the existing consumer files, not new test modules or executed cases. Combine related states in these substantive bodies and retain each case's exact input and first failing assertion.

| Proposed body and current carrier | Required distinguishing state | Exact evidence required |
| --- | --- | --- |
| ruby_markdown_keeps_owned_reading_pieces, existing markdown.rs tests | A1-A5 authored/imported run owner, multiple actual base/annotation runs, all empty cases, outer true/child false marks, outer code and distinct child code, literal entity/punctuation boundaries | Independently expected text and mark/code tokens in both pinned readers, exact tabs/break tokens, no new link/image/raw tag, annotation once and unchanged neighbors |
| ruby_markdown_exports_current_field_owners, existing regression_test.rs | Admitted Simple and Complex Field results containing a typed Ruby, including noncontiguous ordered runs, a Field child inside base and annotation, derived nested current display versus explicit parent override, and invalid optional preparation versus a valid typed candidate | Provider-qualified input and actual typed owner before export, selected prepared owner containing that SAME current Ruby structure through the complete request, LBASE (READING)R once for visible current state, authoritative override text alone otherwise, no live model/package mutation |
| ruby_markdown_follows_current_edits_and_reopen, existing regression_test.rs | A6 actual approved provider add_ruby, ruby_mut accessors and checked base replacement/split, held clone versus freshly reacquired owner, annotation clear, property-only change/reset and actual checked refusal | Changed live annotation/base reflected in fresh output, cleared annotation emits no delimiters, held clone retains its own prior generation, refusal preserves prior model/output, separately saved/reopened owner gives the declared current reading |
| Same semantic fixtures through existing consumers | A7/A8 paragraph/heading/list/quote/body table, Native/lower body, installed Python, WASM and CLI body plus unchanged story suffix | Local Native/lower agreement on identical qualified model/input. Pinned-reader results are separate semantic qualification. Installed, WASM and CLI final union retains actual same-input identity and diagnostics, with no claim of Ruby geometry or annotation in the CLI's separate plain story-text suffix |

For the mandatory valid typed Field rows, provider Base must already admit correct run-owned Ruby, preserve its base and current Field authority, and expose the actual proposed accessors before omission of annotation can count as F345 RED. Demonstrate a valid prepared candidate and selected owner, not merely base-only effective-display equality. A valid Ruby that disappears during preparation/projection is a failed required composition discriminator, not a string fallback waiver. Missing provider APIs, invalid fixture admission and old core base loss remain their actual earlier stage. No exact runtime or compiler outcome is supplied here.

### Readiness and remaining decisions

The old Field route choice is answered by Q446 and the ended shared-field-display review. There is no new public getter or competing selection algorithm to decide in F345. The remaining preapproval gates are the F358 approved callable contract and actual representative source/current-owner composition under the already adopted rules, followed by different-agent assessment of this revised draft. They are not discharged by its headings, source hashes or prior bounded zero findings. The current F358 provider code lacks the required Ruby variant/getters, while F349's helper and Field consumer path already exist. This task cannot establish representative Ruby composition without a separately authorized, source-bound representative of the approved F358 provider interfaces. This is distinct from requiring formal provider completion before drafting or from the genuine completion barrier before claim.

Keep status draft and every implementation/local/final checklist item unticked. Claim waits for genuine completion of F337/F349/F358 and required integrated ancestry. Product scope remains exactly markdown.rs and existing Native regression_test.rs, with tests inside those existing carriers. Shared emitter.rs changes remain F349-owned, all core Ruby/editing/schema/layout changes remain F358-owned, and F354's running Document/Field ownership is untouched.

Risk routing retains shared-semantic, cached/current read projection, grammar/empty-state, formatted serialization/reader and public-behavior concerns under the canonical risk-routing and differential-testing skills. Required local discriminators remain exact old/fixed annotation behavior, F335 neighbor/marks and F337 source-kind controls, meaningful restored mutants and scoped/independent checks. Both pinned external readers retain prepared inputs and independent expectations during design, with actual comparison once in the final integrated union. Final package/read-preservation, installed binding/WASM/CLI, immutable49/seven samples, actual sample-delta inventory and three-host SemVer/F321 remain pending in the existing final union. No oracle, native Word, geometry, timing or runtime threshold result follows this design-only continuation.


## F349 completed-provider factual reconciliation, 2026-11-27

This bounded continuation updates current availability and the existing collector call structure only. Prior read-time source tables, Root dispositions and ended reviews retain their original provenance. In particular, earlier statements that F349 lacked an implementation describe their original read time and are superseded as present availability claims by this section. Q446/Q447, reading notation, every A1-A8, all representative composition gates, product/test scope and HLD impact remain unchanged. F345 stays draft. No approval, claim, new public interface or provider-policy change follows.

Current BACKLOG and CURRENT_SPRINT name F337 and F349 done, with F358 pending. The actual emitter.rs:19 implements pub(crate) prepare_field_display(&Field) -> Option<Field> in the same crate. Existing Markdown collect_run_segments at1089 calls that helper at1136 and sends the actual selected candidate to collect_field_segments at1166. Its current ordered owner projection at1176, nonordered current semantic guard at1187 and original effective fallback remain the actual F349 policy. F345 adds Ruby dispatch within this existing current-content selection. It does not restore the earlier stored-segment route or duplicate preparation.

The current collect_run_pieces signature at markdown.rs:1293 already has inherited Marks as its last operand. Its actual callers at1118,1120 and1159 retain that argument order. collect_paragraph_segments at769 carries the selected owned paragraph and prepared context, while collect_run_segments at1089 preserves actual Field and hyperlink segmentation. Reuse those substantive paths for Ruby recursion, current marks, outer-code and reference policy. No otherwise unnecessary signature reorder, extra wrapper or second selection algorithm is selected.

Read-time current SHA256 values are markdown.rs2bf6331679feb229257edb612603acc2620ba8180137522c638593b3fc59042c and emitter.rs192a41f85e63e3b6d40a906706db9209983dfc3710cfe5a5a03eadd04e89cc84. Lower text.rs8c359ae9e9cdf317c265ad8bad86024d97444217825cc7606f56d85c44f38344 still has RunContent at9394 without Ruby. ruby.rs5b8e46db8906c8a40b99fbb4c4a759a56867ae43ffb5ba534ef820d4ad6a2e21 retains old CT_Ruby range fields at386. These are ordinary read-time identities, not runtime qualification.

The remaining preapproval boundary is the actual approved F358 owner/accessor/factory/editing contract and the mandatory valid typed Ruby preparation/projection composition, including Simple/Complex and noncontiguous ordered owners, nested current changes, scalar overrides and invalid optional preparation. F349 completion does not prove annotation survives a provider not yet implemented. Do not use base-only equality or scalar fallback as valid typed Ruby coverage. Claim still waits for genuine completed F358 and all required integrated provider ancestry. No stopped resource-witness work is resumed by this factual reconciliation.


## Current F358 contract and working-source reconciliation, 2026-12-02

This section supersedes present availability or approval claims in earlier read-time sections only. Their historical inputs, source tables and ended reviews remain unchanged. F345 stays draft and pending. F337 and F349 are complete providers, while F358 is in-progress under its approved1545633B0d9 contract. Latest F345 current contract pass3, report2ffca51ac5d083a8fac8c687d499fd1462b00b4416f83c0d54738f7cbea550f0, found0defects0smells0nitpicks in its historical scope without approving F345. Q446 shared selection and Q447 punctuation remain adopted. There is no new getter, competing Field policy or unanswered notation decision.

Integrated Root still has its older lower representation. Distinct sealed F358 working packets Source1 and Source6 contain real Run-owned Ruby/COW borrowed getters and lower coordination source, rather than an invented enum used only by F345. Source5's actual four-crate CHECK0, author33598/waitb6662d, qualifies only that source epoch's compilation. Source6's independent affected review reports Q1968 for the new current-raw property preinstall gate, and its Source7 repair remains separately pending. Neither design approval, working source nor that earlier CHECK establishes full G1, provider LOCAL completion, integrated availability, contextual lifecycle/REF/evaluator completion or current repaired runtime success. Re-pin the actual later qualified provider source before representative work. Do not transplant an old full lower image or resume any stopped witness.

The actual prospective Markdown seats in the F358 working composition are reference_text at1051, segmented collect_run_segments Ruby dispatch at1141, collect_run_pieces outer-code Ruby branch at1346 and ordinary Ruby branch at1432. These Source1 adaptations emit base only. They are concrete F345 annotation adaptation points, not implemented reading notation or annotation RED. The current shared F349 emitter preparation, selected Field lifetime, ordered projection, authoritative nonordered route and exact original fallback remain governing. Reuse the existing inherited Marks operand in its actual last position. Preserve physical code boundaries and make ordinary, outer-code and bounded reference requests observe the same selected base-plus-annotation reading form.

The remaining preapproval step is the already required separately authorized, source-pinned representative composition on a genuine qualified F358 provider epoch. Prove actual typed annotation survives F349 preparation/current projection in BOTH directions: Field children inside Ruby and Ruby inside selected Field results, with Simple/Complex OUTER Fields, noncontiguous ordered owners, nested current edits, scalar override suppression and invalid optional preparation contrasts. Typed Fields inside Ruby retain F358's actual admitted form boundary. The in-repo representative must also exercise ordinary/code/reference reading text, inherited/explicit-false marks, empty cases and literal/entity boundaries against independently specified expectations. During design pin the corresponding both-reader inputs/invocations/tokens, with actual external comparison once in the final integrated union. A valid typed fallback is failed qualification, never a waiver. Missing API, invalid fixture, construction/projection failure or old core base loss remains its real earlier stage. Only omission of F345 annotation on an otherwise qualified provider Base can establish semantic RED.

This amendment supplies no prototype, source change, compiler, reader or runtime result. Every A1-A8, exactly two existing consumer/test carriers, both pinned readers, HLD10/HLD14 work list and all LOCAL/final riders remain unchanged. Genuine F358 completion and required integrated ancestry with completed F337/F349 remain mandatory before F345 claim or implementation. No status, approval, dependency, public surface, Source input, allowance, hash baseline or provider completion changes. Different-agent assessment and Root disposition follow this bounded design-author phase.


## Current draft design closure and representative qualification, 2026-12-02

This bounded operative amendment supersedes present-tense availability claims in earlier dated sections, without changing their historical source/read-time statements or ended reports. F345 remains draft, pending and unclaimed. F337/F349 are done, F358 is in-progress. Latest bounded provider-amendment review assessed c19bd80a6501f2ca7c8dbe4ca4fd4073d68d7b9f501f47f8067145f366d2fe14 with0defects0smells0nitpicks and explicitly withheld design approval. The reading form, marks, Field-selection policy, public signatures, A1-A8, two-file scope, HLD impact and local/final duties remain selected. There is no unresolved user preference, proposed getter or alternative normalization policy.

### Actual callable contract, separate from completion

The operative F358 approved contract at this read time is 1643342B SHA568416fe5724aaee91f7850ff1b354324f7bba68923073e754931ef9ae907454. Its stable current-read boundary is RunContent::Ruby in the actual CT_R content, CT_Ruby::base_runs/ruby_text/properties borrowed getters, current COW mutable accessors and physical accepted-owner selection. Current worker ruby.rs641-660 implements those methods. They read actual current state, not its baseline/source snapshot. Paragraph::add_ruby1084, ruby_mut1116, ruby_position1130 and split_ruby_base_run1137 are actual working public entrypoints. Their presence and current source compilation do not establish every lifecycle/default/REF/evaluator/LOCAL obligation. Native selected property reset and fresh cached-Field factory remain separately pending and are not fictitiously invoked by this consumer.

F358 Source23's actual ordinary batch Root71507/wait2853b has26 complete bodies:23PASS and3FAIL. Its endpoint/fallback/raw-block positives do not qualify the failing Minimal-package fixture, original revision Ruby identity or unrelated anchor count. The follow-up contracts and repairs remain separate. This is working-source history, not completed provider or an annotation prototype. Re-pin the actual later qualified complete source before any representative lease. Integrated Root and the dedicated F358 worker are still different compositions.

Current worker Markdown already has base-only Ruby dispatch at reference_text1051, collect_run_segments1141, outer-code collect_run_pieces1346 and ordinary Ruby1432. These are the existing F345 adaptation seats. Its existing collect_field_segments1191 keeps the prepared candidate alive, retains an owned ordered CT_P through collect_paragraph_segments or selected nonordered runs under F349's authority predicate, and falls back through original effective scalar pieces. Keep that actual signature and existing inherited-last Marks operand. No new request carrier, public reader or F345 emitter.rs edit is selected.

### Qualified finite representative and retained contract

The preapproval representative and different-agent assessment are now satisfied by actual Source6 evidence and independent design closure pass2. This qualified isolated composition does not complete F358. Claim and product implementation still require genuine completed F337/F349/F358 and integrated ancestry. The following table remains the discriminating representative contract and the actual latest evidence section records its bounded fulfillment.

Use one expressly granted new isolated composition/own target, existing Markdown module and Native regression carrier only. Authenticate complete source/config/dependency identities, including actual integrated F349 selection and the chosen qualified F358 source. Do not overlay guessed whole files or create a toy Ruby enum. The minimum prototype consumes these already selected states in substantive existing-module families:

| Actual input and preparation | Decisive required observation | Earlier failure disposition |
| --- | --- | --- |
| Independently authored run-owned Ruby with complete explicit CT_RubyPr and independently schema-valid imported run Ruby, direct/mixed/multiple/empty base and annotation | Actual borrowed owner holds expected base/annotation before export. Provider Base preserves base. Only absent reading annotation is F345 RED. Fixed ordinary/code/reference sinks emit the exact independently specified reading form | Missing typing, invalid properties/import or base loss is its genuine provider/setup failure, never annotation RED |
| Complex Field children in BOTH base and rt, with actual typed operands/cache and complete enclosing Ruby properties | Existing F349 preparation/selected projection preserves each actual current typed child and annotation through synchronous traversal | Authored Simple inner Field or unsupported opaque input is not a positive fixture. Do not classify a valid admitted complex child as fallback-only |
| Ruby in Simple and Complex OUTER Field results, including real noncontiguous ordered owner and nested current change | prepare_field_display succeeds. The selected owner retains actual Ruby structure and current annotation, then Markdown emits it once | Scalar-only or lost valid typed content cannot pass by base-only semantic equality |
| Independent explicit parent scalar override, plus actual invalid optional preparation partner | Exact original effective fallback and marks, no resurrected cached Ruby/annotation, no model/package mutation | The invalid partner is separate from valid typed success and cannot waive it |
| Actual current annotation/base accessor edits, direct checked base split, held prior generation, empty annotation and refused checked edit, separately saved/reopened owner | Fresh export sees current owner, held clone retains prior state, failed edit preserves old output, no exporter mutation/cache | Pending contextual None reset remains a genuine later provider lifecycle qualification, not a fabricated callable |
| Literal/entity boundaries, outer/child code and explicit false marks in the same actual owners | Both pinned readers see expected text and code/mark tokens, no new links/images/raw tags, exact tab/break evidence | Neither importer roundtrip nor whitespace-blind normalization proves these characters |

Existing ordinary lower source gives a concrete valid Field-inside-Ruby construction at text.rs46756-46805: complete explicit properties, an actual checked Complex child, and owned base/rt run vectors. Reuse its actual construction law with independent F345 literal expectations, not a copied generated result as Source authority or any historical observer executable. Simple/Complex outer Field inputs must pass their real checked constructor or independently valid parser before the F349 request. Noncontiguous/current-override inputs must come from the real existing ordered-owner paths, not a hand-built impossible mutable cache. No fresh contextual factory is required merely to construct an explicit complete positive.

The existing proposed three body names and A1-A8 remain the qualification map. Provider scope must not expand to repair a composition failure covertly. If a valid required owner cannot reach existing preparation/projection, record the exact current provider/consumer failure for Root disposition. This amendment does not assume which pending source repair or version will qualify it.

### Errors, costs, readers and delivery

Public exporter return signatures remain String or the existing diagnostics tuple. Invalid optional Field preparation uses the exact Q446/F349 original effective semantic fallback. No new Result, retry, parser, font manager, publication warmup or live mutation is selected. Each actual read/lookahead request retains its existing preparation/projection clone, traversal and allocation work. REFERENCE_REACH bounds the requested continuation, not the whole Field preparation cost. No constant-work, new input or Source permission claim is added.

Both exact pinned readers remain mandatory: pulldown-cmark0.13.6 and cmarkgfm2025.10.22 with cmark-gfm0.29.0.gfm.13. Their exact table/strikethrough-only calls and retained writer HTML are specified in Test plan. A policy Python executable is not evidence of the second reader's installed distribution. Acquisition now supplies its separately authenticated package/extension/linked-version evidence below. Pin the inputs/invocations and independent expected tokens during design. A source-qualified in-repo representative precedes approval, while actual external two-reader comparison runs once in the final integrated union. No reader or source result is supplied here.

The HLD10/HLD14 file list and risk riders remain exact. No core HLD04 rewrite, layout/oracle/geometry promise, new binding surface or baseline rerecord is introduced. The minimum source-qualified representative and independent assessment are complete, while actual sample model/delta inventory, unticked implementation controls, installed Python/WASM/CLI, both external readers, hash, three-host SemVer/F321 and final sprint gates remain pending. No additional user preference is needed. Approval retains all these implementation and final obligations.


## INT Q2076 exact reader acquisition evidence

The initial offline resolution failure is retained. A separately authorized Root acquisition now supplies the exact pinned second reader in its existing isolated Python3.12.13 environment. Actual wheel-only hash-locked resolve/install exit0, with cmarkgfm2025.10.22 and locked cffi2.1.1/pycparser3.12. The real inspected cffi version API reports linked cmark-gfm0.29.0.gfm.13 exactly. The package wrapper's stale constant is not linked-version evidence. No source build, global environment change, Markdown parse or Ruby/F349 prototype occurred.

Durable .claude/scratch/F-X345-reader-acquisition1-20261202/HANDOVER.md and27-member manifest011ff9591a760953baaffdfadf960efdabf1a1c62c60cd7f073af922ce7c928b retain actual tools, lock, installed file identities, metadata/linkage/version query and all three exact wheel archives. Every archive matches its package metadata, lock hash and installed contents. The approved-prefix environment remains explicitly in use. Restore only that owned environment from these durable wheels and lock after restart, authenticating the same real linked version before any representative execution.

Q2076 acquisition is resolved on that bounded evidence. F345 remains draft. Actual source-bound private Ruby/F349 representative and both-reader outcomes, different assessment and integrated completed-provider ancestry remain mandatory. Pulldown-cmark0.13.6 retains its separate source/lock identity. No implementation, status, acceptance, version substitution or49-baseline change is authorized by reader installation.


## Current reader and representative timing clarification, Q2149-Q2151

This operative clarification retains the reading notation, all A1-A8, the three
existing proposed body families, two existing product/test carriers, HLD10/HLD14
impact list, all three provider dependencies, complete mutants and immutable49
baselines. F345 remains draft/pending/unclaimed. Earlier dated source identities,
ended reviews and reader-acquisition receipts retain their historical meanings.
No product, prototype, reader execution or approval is supplied by this revision.

### Exact target dialect and literal versus writer markup

HLD10 Word Markdown selects CommonMark with GFM tables and strikethrough. The
existing cmarkgfm2025.10.22 wheel wrapper cmark.py:45 supplies
markdown_to_html_with_extensions(text, options=0, extensions=None). Use exactly
table and strikethrough extensions. Preserve raw inline writer HTML through its
existing Options.CMARK_OPT_UNSAFE at wrapper:13. Match this with pulldown-cmark
0.13.6 Parser::new_ext and Options::ENABLE_TABLES | Options::ENABLE_STRIKETHROUGH.
The convenience github_flavored_markdown_to_html wrapper at :94-118 additionally
enables autolink, tagfilter and tasklist and is not the selected dialect call.
Do not substitute its extra syntax or its wrapper version constant for the actual
linked-version proof. This is a reader configuration, with no dependency or API
addition. Source-established callability is not an executed dialect result.

Literal annotation text that resembles an HTML tag, link, image or character
reference stays document text through the existing escaping policy. It cannot
create a new semantic node. Separately, the existing renderer may legitimately
write strong/em/del emphasis fallback and one_line br under HLD10. Plain literal
controls require no synthesized markup. Marked/container controls require the
actual expected writer tags and marks, not a blanket ban on inline HTML events.
A real containing hyperlink or selected Field-result link keeps its actual label
and inherited context once, including Ruby reading delimiters. Empty owners do
not acquire an empty link. No unsupported raw Ruby subtree is parsed by F345.

Keep the same exact independently authored expected characters under both readers,
including tabs, breaks, backticks, brackets and split entity-looking text. Do not
remove whitespace or compare only normalized plain text to establish mark/code/
link correctness. Reader adapter/token handling remains prospective until actual
execution establishes its outcome. Acquisition27MF011ff959 proves package and
linked implementation identity only.

### Empty visible output and physical code boundaries

The empty cases mean actual empty emitted base/annotation content, not merely
zero entries in a child Vec. Include zero rt runs, an rt run with empty Text,
empty formatting-only runs, whitespace-only rt, breaks, and the existing present/
missing image and actual hyperlink paths. Empty visible annotation adds no
punctuation. Whitespace is not trimmed by this Ruby projection. Empty visible
base with nonempty annotation has no leading spacer. Both empty emit nothing.
Use the existing substantive piece/segment pipeline and actual selected current
content. CT_R::text or physical vector length alone cannot decide these cases.
Do not add another parser, Source operation, reader API or annotation cache.

Ordinary, raw outer-code and reference requests retain the selected reading form
and existing Field authority. Keep the current reference helper's conservative
image treatment with literal-boundary controls, rather than inventing image
output from a missing relationship. A qualified prototype must establish actual
behavior for those paths before any annotation omission is called semantic RED.

Physical code-run/source-kind boundaries remain real through collection. F337's
existing renderer can join adjacent code runs when nothing is emitted between
them. This contract does not demand separate reader Code nodes in that joined
case. A physical outer-code run reads raw base plus annotation notation once,
without feeding escaped Markdown back into code_span. Ordinary child code keeps
its current source kinds and existing final joining rules.

### One explicit local and final schedule

WORKFLOW:35-36 wins on process. Differential-testing execution timing:227-232
requires external oracle inputs pinned/prepared during design and actual external
comparison once in the final integrated union. Apply that schedule to every
repeated reader/prototype sentence and table in this sole plan, including earlier
dated appendices and the acquisition disposition. Those references preserve the
mandatory readers, not a second preapproval or per-story external run.

Before design approval, complete the separately authorized source-qualified
in-repo representative and actual callable/current-owner composition, then obtain
different-agent assessment. It must prove correct typed Ruby survives F349 in
both directions, with the already selected valid/override/refusal/current-edit
contrasts. Prepare exact reader invocations, finite inputs and independent text/
mark/code/inline-token expectations during design. Keep real external outcomes
pending. Acquisition, successful input construction and internal consumer
agreement cannot substitute for those outcomes.

At implementation use the existing named local RED/GREEN regressions, scoped
checks and independent microscope. Actual both-reader qualification runs once
on the final integrated source/tools/inputs/configuration union with the existing
external riders. Installed Python/WASM/CLI body, hash/seven-sample inventory,
actual output-delta review, three-host SemVer/F321 and final sprint gates remain
mandatory. No global suite or oracle replay is selected per story.

Before claim or product implementation, all F337/F349/F358 providers must be
genuinely complete with their required integrated ancestry. An expressly granted
isolated design representative can precede full F358 completion only on its
actual coherent and qualified callable source epoch. Missing typing/API, failed
construction or core base loss stays its real earlier failure. A valid typed
owner lost in preparation is failed composition, not a permitted scalar fallback
or annotation RED. No provider gate or scope is waived.

The existing three bodies remain ruby_markdown_keeps_owned_reading_pieces,
ruby_markdown_exports_current_field_owners and
ruby_markdown_follows_current_edits_and_reopen in their already selected existing
carriers. No new body bank, product file/module/API or dependency is granted.
Status stays draft and implementation checklists stay unticked. END.


## 2026-12-03 current representative evidence and Q2305 reconciliation

This addendum supplies current evidence and the operative next isolated representative contract. Earlier unperformed or core-loss statements describe their historical epochs. The plan remains draft, pending and unclaimed. This is not design approval, provider completion or permission to bypass genuine F337/F349/F358 completion and integrated ancestry before claim or product implementation. A separately granted isolated design representative remains subject to the existing source-qualified exception and two-writer limit.

Root70950/cbebbb completed the exact Source3 six-child gate. Both builds and both nonzero exact catalogs passed, with zero compiler errors and twelve reported warnings. The complete checked-Field body passed both Simple and Complex outer forms, fresh and edited Complex child Fields in both Ruby sides, actual Some preparation and the same selected typed owner, synchronous collection and held tails. The direct imported and Native bodies reached their final annotation-only omissions after the preceding typed and lifecycle assertions. The actual result is one complete PASS and two complete FAIL, not annotation GREEN or full representative closure. Rootca4d51/96cfff authenticated all source, method, input and artifact records. Final manifest is4f592354d9910f9ca8270f364a6170f82a8c24b2937f1749e86d55bf36386e74.

Independent next-representative contract pass1 is zero defects, smells and nitpicks. Its tracked report is `.claude/reviews/F-X345-next-representative-contract-pass-1.md`,11955 bytes SHA256 bcb9a4b42a2dcf8eeb4c1efa30417b3d85d274838b2278a5bd8882dd71397cba. Root read the full24948-byte supporting notes and report, then authenticated all eleven packet members and24 input pins before this reconciliation. Those notes, four independently authored XML fixtures,28 independent vectors and exact prepared final-reader calls remain immutable supporting evidence under NEXT-DELTA-NOTES-20261203. They do not form another canonical plan or claim executed outcomes.

### Adopted complete Markdown consumer coverage

Q-S961-INT-2305 includes the existing HTMLPreformatted and HTMLQuotedPreformatted paragraph consumers in this Markdown-only scope. Frozen source markdown.rs268-278 overwrites collected pieces with accepted.text, and lower text.rs19110-19121 projects Ruby base only. Ordinary Ruby changes cannot reach that overwrite. Use raw current base plus annotation through the same actual F349 selected owner and exact original fallback, before the existing paragraph fence algorithm. Preserve old non-Ruby output, quote nesting, one trailing newline removal, fence length at least three and one longer than the longest backtick run, raw content and outer framing. Never put already Markdown-escaped annotation into a raw code block.

Preserve the existing block source-kind law independently of inline F337 code. Block raw Text and DeletedText retain their old bytes after the actual accepted view, Tab remains tab, Break and CarriageReturn remain newline, custom footnote/endnote marks retain their existing text and the other old no-text variants remain no-text. Inline code retains its different existing typed no-break hyphen, soft, positional and break rules. Add both styles with direct and admitted Field-contained Ruby, both outer forms, annotation-only current edit, scalar CURRENT override and genuine preparation refusal. Require normal CodeBlock and Quote plus CodeBlock structure, actual typed-owner premises and old non-Ruby partner outputs. These new expectations remain unrun.

### Adopted private current-owner and context mechanism

The actual four Ruby dispatches serve ordinary, raw code and reference roles at source3 markdown.rs1051,1141,1346 and1432. The reference Field scalar branch at1047 and the fenced overwrite are included. Keep F349 prepare_field_display as the sole normalization policy. An original Field request prepares once at its actual boundary. Its Some candidate and any ordered CT_P projection stay alive for the whole synchronous traversal. Nonordered selection retains its current cached-result authority predicate. None or error ends that typed route and uses original effective-display segments, with no failed-candidate retry or stored-Ruby resurrection after scalar override.

Propagate the actual existing prepared-fields Boolean and borrowed style, URL and mutable image context through the existing private reference_text, reference_ahead, run_has_ampersand, collect_run_segments, collect_field_segments and collect_run_pieces callsites. Original entry is unprepared and selected candidate traversal is prepared. Do not introduce a public getter, request carrier, trait, generic, new product module or copied normalizer. Some paragraph code marks currently also mean prepared-fields, so they cannot stand in for an original fenced Field request. A substantive in-file raw content walk may be factored while retaining these distinct operands and original block laws.

Collect each actual Ruby side once per rendering request through the existing substantive current collector. Decide annotation presence from emitted pieces, not source vector length. Empty boundaries and unresolved image-only content cannot create delimiters. Whitespace remains payload before existing container normalization. Keep only base if annotation emits nothing. Otherwise use a space only after emitted base, then parentheses around actual annotation pieces. Delimiters use the containing run marks and side pieces retain their actual overlays. Preserve real Field and physical code boundaries without fabricated empty boundaries. Code renders once from raw source-kind content.

Reference lookahead includes the same current reading text and delimiter boundaries, including Ruby within selected Field results. Its reach remains32. Separate existing lookahead, ampersand and rendering requests are real separate work. One selected request must not normalize its children again per leaf or discard and recreate the ordered projection. Additional emitted-side vectors, traversal, owner preparation/projection, image resolution/base64 and optional image cache work are material. Existing F301 fallback remains intact. No constant-work, zero-copy, hidden cache or Source allowance is claimed.

### Next finite representative and retained obligations

Reconcile only the new pre-feature Base-only sink expectation with intentional annotation-positive `BASE (READING)` and edited `BASE\_EDIT (READING\_EDIT)`. Keep every raw core/current/Some/owner/held assertion and frozen Source3 history. The next five-body composition extends that setup with actual annotation-only edits, a genuinely noncontiguous revision-owned Ruby and accepted-path traversal, separate valid scalar override and real locked normalization refusal, ordinary/code/reference/mark/literal/empty/container vectors and Native split/clear/reopen. Use `set_locked(Some(true))`, the actual callable optional setter. The four combined ordered XML fixtures must first pass their real constructors and preparation stages. A different actual stage is reported, never turned into an invented refusal or semantic RED.

The28 independently authored vectors, exact token/mark/code/block expectations and final-only reader calls are prepared evidence, not learned exporter outputs or executed external judgments. Keep the fourteen F335 neighbors, all remaining cross combinations and containers, Native checked-Field composition, samples, mutants, local scoped checks, HLD10/HLD14 intent work, bindings/CLI/WASM/hash49/three-host/SemVer/resource/Word/full sprint obligations explicit. This finite next grant does not reduce A1-A8 or approve the plan.

Risk routing remains the existing shared-consumer, serializer, cached-current and public-behavior rows. The complete consumer and same-input lifecycle checks now include the two paragraph styles and real additional image/context work. External readers and complete riders still execute once in the final integrated union. No new layout/font/unit/crate/feature/public-signature or hash baseline change is selected.

## Q-S961-INT-2310, fenced Ruby dispatch changes unrelated Simple Field visibility

Independent Source4 applied pass4 cites markdown.rs:270 and1125-1140 against lower text.rs:14599-14612 and19096-19101. The new raw route emits TEXT for a no-Ruby New Simple Field whose old accepted.text() intentionally emits nothing. Changed Parsed Simple owners can have the same visibility mismatch. INT adopts preserving the existing non-Ruby block contract, including each unrelated Field in a paragraph that also contains Ruby. The Ruby annotation scope does not authorize broadening Simple Field visibility. Reconcile actual current Ruby selection with the original fenced raw source-kind and Field visibility laws, retaining current typed Some ownership, original None/error fallback, context lifetimes and all valid Ruby/current/override/refusal behavior. Add independently expected New Simple and changed Parsed Simple no-Ruby partners in BOTH HTMLPreformatted and HTMLQuotedPreformatted, plus a mixed Ruby and unrelated Field paragraph so a blanket paragraph-has-Ruby test cannot change that Field. Preserve old bodies and raw-special output. Correct only newly authored prototype expectations that conflict with the old no-Ruby law, with their exact premise and correction disclosed. Do not amend production lower getters, Field APIs, preparation policy or broaden the feature. Source4 and its failed static review remain immutable. Separate normal remediation, genuinely different affected review and actual five-body execution remain due. F345 stays draft/pending/unclaimed, with provider and ancestry gates unchanged. No runtime outcome or formal story status changed.

## Q-S961-INT-2316, marked vector expects one span across the existing formatter gap

Actual Source5 Root58370/af218a completes4PASS1FAIL0ignored, with the four other whole bodies passing and context row19 failing at markdown.rs:2691. The unchanged renderer8505B9a0d8a89 closes marks at every nonempty gap. INT adopts only test-oracle corrections after independent marked-vector contract pass1 reached0defects,0smells,0nitpicks. Preserve the whole normal implementation and every other359source/config/caller member. Keep literal row19 output **BASE** **(READING)** plus two newlines, independently derived from actual four marked pieces and the existing gap rule. Add exact nonempty piece/mark/multiplicity premises for all-bold. Preserve row22's correct raw pieces and strengthen its negative-only final assertion to independently derived **BASE** <strong>(</strong>READING<strong>)</strong> plus two newlines. Keep the separator plain in final tokens while BASE and each parenthesis stay bold and READING stays explicitly not bold. Row22 is predicted from unchanged gap/flank/HTML-escalation rules, not an observed outcome. Keep row20 BASE (**READING**) and every other literal/current/owner/Some/refusal/held predicate unchanged. This does not authorize a formatter, source policy, projection, whitespace normalization or visible-text-only oracle change.

Prepared final reader expectations for only rows19/22 adopt the exact literal source and independent final plain-gap/glyph marks in Q2316 PROPOSED-MARKED-EXPECTATIONS.json. All prior prepared notes and actual failures stay immutable. Both external readers remain final-integrated-only, unrun. Actual rows1to18 completed, row19 stopped before its tail, rows20to28 and ten new Q2310 context cases remain unvisited. The four Q2310 ordered scalar/refusal partners passed in the separate whole body. No full matrix completion is inferred.

For the actual successor only, permit the affected max3 BUILD-HTML/CATexact4/BODYcomplete4 gate IF independent affected source review proves its entire Rust delta is within the cfg(test)-compiled-out top-level context test item and all production, other359files, manifest/feature, Native carrier/caller/dependency/tool/ENV inputs remain equivalent. Carry actual Source5 Native1PASS from Root58370/af218a with its original artifact/config/final-manifest provenance as unaffected evidence. Never claim a fresh successor Native run or five fresh bodies. A relevant production or input change invalidates reuse and requires its affected Native gate. A per-row rerun cannot replace the whole context body or later tail. Every other local/scoped/provider/HLD/ancestry/final gate remains. F345 stays draft/pending/unclaimed. Separate normal new test-only successor, genuinely different applied review and actual whole HTML outcomes remain due.


## Actual Source6 approval evidence and residual implementation work

On 2026-12-04 Root15859 personally waited ccfc7c outer0 and postauthenticated1ebb4b. BUILD0 took21.173928seconds, catalogue0 discovered exactly four selectors, and the whole body returned4PASS0FAIL0ignored. All28 context rows and the entire later container/image/reference/Q2310 tail completed. Source6 source360 manifest is a6824923e5c2e076496e62c3a7b66ffaf49cb9292c71b298eccad0d6945e7611. Its actual Root final manifest is c5f109f53217778fd519c93133ccd972a1e9fb1e4028d459109602fbb51700f6. Root verified source, modes, actual compiler/SDK/dependencies/environment/configuration and artifact pairs. Source5 Native1PASS remains explicitly reused Source5 evidence under the test-only normal-input equivalence boundary. Source6 executed zero fresh Native bodies. All earlier failed source/runtime packets remain immutable.

Independent Source6 source pass6 is0defects0smells0nitpicks. Independent source6-design-closure-contract-pass2 is0defects0smells0nitpicks, SHA256440aa32c32fb8e4a5d94ed929cbbe8effe7f14a4ac40be98b6a66eedc02069aa, fully read by Root570fde. That distinct assessment establishes the minimum preapproval callable/current-owner composition. INT approves the design under the standing adopt-recommendation ruling. Older missing-prototype/unvisited/draft statements describe their named historical epochs and do not override this current disposition. No clean confirmation pass is required.

Carry all actual complete HTML and reused Native outcomes forward where their inputs remain applicable. Preserve the prepared final reader bank, with only adopted rows19/22 superseded by Source6 FINAL-MARKED-EXPECTATIONS. Actual external readers remain final-only and unrun. Remaining implementation work includes real Native checked-Field attachment/current/scalar/refusal/reopen coverage, the complete source-applicable fourteen-space F335 neighbor/mark campaign, meaningful actual provider-Base RED/GREEN, eleven compilable mutant mechanisms with restoration, seven actual generated sample models and Markdown deltas, HLD10/HLD14 intent, earned local checks and independent implementation microscope. No source7 continuation is granted by approval itself.

F337 and F349 are completed prerequisites. F358 remains an approved running implementation with LOCAL/integration and ancestry outstanding. F345 stays pending and unclaimed until that genuine completion barrier is met. All final installed bindings/CLI/WASM, both readers, hash49, resources/Word, three-host SemVer/F321, full verification, sprint review and close remain due. Approval is not implementation completion or provider unblocking.
