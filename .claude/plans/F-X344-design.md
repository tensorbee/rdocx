# F-X344, Import the writer's inline emphasis

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X335
**Test gate**: regression

Normal design revision5 organized by INT after independent documentary S1 closure and current-Base readiness4. It reconciles specific citations, normal local-versus-final execution and a proposed genuine LOCAL provider gate for F351. INT now approves this contract and the exact genuine LOCAL provider gate after independent full and affected closure0defects0smells0nitpicks. No product edit, execution or acceptance is inferred. A coordinated Source lease in the selected normal or explicitly bounded prototype route precedes executable work. This designer cannot independently review this design or implementation.

## Contract and source pin

The original acceptance is unchanged: import exactly the inline emphasis elements emitted by Word Markdown, nested and beside delimiters, diagnose all other raw HTML, and prove the F-X335 neighbour-space round trip through both converters. Current F-X335 and F-X337 are done in BACKLOG. The source pin is current importer crates/rdocx/src/html.rs sha1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579 and current writer crates/rdocx-html/src/markdown.rs shab6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429. F-X337 current code semantics must survive unchanged. Re-authenticate actual claim Base and all relevant source/config inputs before the prototype or implementation.

Custody HANDOVER was read first. Its old 5acc504e plus old F335 candidate pin is historical, not current composition. Its html.fix.rs, f344-fix.diff, contract-test-block.rs and body-test diff have never compiled. No old incomplete writer dumps or interrupted oracle runs count as evidence. The earlier 8-space requirement now means all 14 adopted F335 spaces, with current writer. The original N1..N10 checklist was inconsistent with the nine intended mutant slots. This candidate names nine concrete controls below instead of implying a tenth executed case.

## Spec reference

- docs/hld/10-bindings-spec.md:2207-2237, Native Word facade stability HTML/Markdown import return values, bounded UTF8/resource refusal, ordered diagnostics, template atomicity and binding surfaces.
- docs/hld/10-bindings-spec.md:5305-5345, Word chart text export/Markdown, exact strong/em/del fallback and current F337 code semantics.
- docs/hld/12-testing-strategy.md:5525-5531, Presentation semantic export qualification textual anchor HTML parser errors and strict nesting checks must both be empty, pinned cmark-gfm Markdown qualification.
- docs/hld/14-development-backlog.md F-X344 heading, Q-S961-INT-55, exact writer inline tags and both-converter neighbour-space acceptance. F-X351 separately owns br import.
- Current actual F335 and F337 approved plans supply the adopted14space and exact code acceptance, rather than the custody's old provider candidate.

## Public behavior

No new public signature, Rust type, binding, module, dependency or feature. Document::from_markdown, from_markdown_with_options, open_markdown and open_markdown_with_local_images retain existing signatures and return HtmlReadResult or Error::Html as today. Python from_markdown/open_markdown and CLI Markdown conversion reach the same shared projection. WASM and rpptx gain no Markdown import API. Direct HTML import is unchanged. This is an intentional behavioral repair for the six exact raw inline spellings, including a new refusal where admitted tags cause existing HTML nesting limits to be exceeded. Final SemVer classification remains part of the sprint three-host union and F-X321, not an approval made by this draft.

Only Event::InlineHtml whose complete text is exactly <strong>, </strong>, <em>, </em>, <del> or </del> is a pairing candidate. Case, attributes, extra whitespace, aliases b/i/s, comments and block Event::Html remain dropped with the existing diagnostic message and original exact byte range. Escaped text and code events remain literal. Zero or empty paired tags are allowed, contribute no characters and no raw-HTML diagnostic. A standalone opening tag line is block HTML under the pinned parser and remains diagnosed, even when its spelling is one of the six. This is not general inline HTML admission.

Pair candidates within the same pulldown container and in stack order. An opening candidate matches only a closing candidate of the same mark at the top of the live stack at the same container depth. Do not search down the stack. Leaving a container discards unmatched openings from that container. A matched pair is converted to the corresponding existing pulldown Start/End event, never passed raw through to HTML5 recovery. Unmatched tags are diagnosed independently. A closing mismatch does not pop another mark: <strong><em>a</strong></em> retains italic a and diagnoses the two strong tags. *<strong>a*</strong> stays italic a with two diagnostics. No pairing across a paragraph, link or delimiter-parent boundary, including sibling containers with equal numeric depth. A pair spanning nested delimiter children inside its own parent is valid.

Existing input bytes, event count, retained-text, output bytes, combined diagnostic count and nested DOM limits remain active. Every raw HTML event still counts before filtering. Matched tags consume the DOM node/depth budgets as ordinary emphasis does. Deep admitted nesting returns Error::Html without a partial document or template mutation. No weakening of diagnostics or a raw HTML passthrough fallback.

## Consumer map

| Caller/consumer | Existing context and lifecycle | Local evidence | Final evidence | A-IDs |
| --- | --- | --- | --- | --- |
| Document::from_markdown | Defaults, no supplied template/images, same private projection | Core23, pairing, marks and ordinary errors | Current full14space import/reexport | A1-A6 |
| Document::from_markdown_with_options | Optional borrowed template and explicit image resources, projection before HTML/template work | Real combined default-limit, image and atomic template controls | Same-input installed Python/CLI union | A4-A5,A8 |
| Document::open_markdown | Bounded file/read/UTF8 before shared projection | Actual temporary file, marks/source ranges and read refusals | Final file/CLI/binding coverage | A3-A5,A8 |
| Document::open_markdown_with_local_images | Projection before DOM/image discovery, then existing options route | Valid relative image, missing image and traversal refusal | Final CLI import and local-resource controls | A3-A5,A8 |
| Current Word Markdown writer | Actual335/337 inline/document producers and cached field/display projection | Existing writer assertions, exact F337 guards and bounded14label witnesses | All14full spaces, both readers, Native import/reexport, exclusion inventory | A2,A6-A7,A9 |
| Python from_markdown/open_markdown | Existing imported_text delegation, no new surface or defaults | Native callable contract, no duplicate installed suite | Fresh installed same-input priority/marks/refusal | A1-A5,A8 |
| CLI Markdown conversion | Existing local-image import, template/output atomicity | Existing Native/file controls, no broad CLI rerun | Existing CLI importer and same-input options | A8-A9 |
| Direct HTML import and other surfaces | Existing HTML order/limits remain, WASM/rpptx gain no Markdown import | Affected old HTML/template controls | Applicable schema/Word/API/whole union | A5,A8-A9 |

## Behavior contracts and evidence

| Boundary | Required behavior, including omission/defaults | Concrete evidence | Pending proof |
| --- | --- | --- | --- |
| Exact grammar | Only six byte-identical InlineHtml candidates, no attribute/case/space aliases or block HTML, code/escapes literal | Exact core23 and parser event/range premises | Actual Base/fix A1/A3/A4 |
| Pairing and empty | Same actual container/top stack, mismatch does not pop/search, real End retires, empty pair has no characters/drops | M1-M4 below and unchanged priority rule | Native marks, drop ranges and original offsets |
| Limits and units | Existing64MiB input/retained,100000original events,256original depth,10000diagnostics, existing bounded HTML output | Existing Limits and P1-P15 | Actual before/at/after and downstream DOM controls |
| Failure priority | Existing scan checks before same-event diagnostics, streaming unaffected path, bounded segment and explicit cut exception | Exact protected Original-event failure priority plus P1-P15 | Actual helper/public default-limit assertions |
| Source locations and diagnostics | Original UTF8 byte ranges, stable dropped message/source order, actual public combined cap and stable merge | Mixed raw/paired/link/image tests and real9999/10000comment partner | Native/file/binding outcomes |
| Template/None/images | None uses existing fresh document, supplied template is staged and unchanged on failure, explicit/local images use existing policy | Direct/options/file/template real fixtures | Full bytes/handles/non-body graphs and resource refusal |
| XML/API/output | No OOXML serializer/signature/default change, no raw HTML pass-through, preserved writer/code contract | Current source pins, old controls, HLD10 and scoped review | Full samples/hash49/schema/Word/API/SemVer union |

## Dependency readiness

F335 is the declared formal dependency and is done in BACKLOG/CURRENT_SPRINT through its actual reviewed integrated LOCAL provider checkpoint. F337 is the already-done current composition provider for code-span semantics. Its unchanged current writer b6398b97 is pinned and its exact guards remain required. Claim only on a current Base that contains those actual provider sources, with their applicable progress and final rider debt read. Approved provider text alone is not implementation completion.

F351 is the downstream formal consumer, not a provider this implementation may assume. Its exact br repair and F349's separate field projection repair remain independently owned. The proposed LOCAL gate below requires genuine integrated six-tag Native success before recording the F344 dependency edge done. Full14space/reader/Native import-reexport qualification remains required on the final union containing the separate repairs. No reviewed-only or unperformed-oracle exception is substituted.

## Concrete implementation route

Use existing crates/rdocx/src/html.rs only. Retain source ranges alongside bounded unresolved pulldown segments in project_markdown, using the exact streaming, flush and failure arbitration rule below. Pair online with a per-container stack of (depth, event index, mark) and explicit per-event decisions. Emit existing emphasis Start/End only for proved pairs. Diagnose every definite dropped Html/InlineHtml at its original range, respecting the cumulative diagnostic cap and original event ordering. Keep source_elements link/image ordering and final diagnostic merge unchanged. A private helper mapping exactly the six strings to (TagEnd, opening) has six semantic cases and is justified by the two pairing/emission callers. No general DOM sanitizer or grammar abstraction.

### Original-event failure priority, Q-S961-INT-102

Keep project_markdown(markdown: &str, limits: Limits) -> Result<MarkdownHtmlProjection> and its actual direct/file callers. Whole-input bytes are checked before constructing the parser. On each original event retain the exact checked event-count guard, then the original depth or retained-text guard, then source-element bookkeeping, then raw diagnostic handling. A failing event never contributes a later diagnostic. Converted emphasis events add no original parser events or raw-byte exemptions.

Use ordinary streaming checks and immediate raw diagnostics until an exact supported InlineHtml opening requires lookahead. An unmatched exact closer cannot match a future opener and drops immediately. Buffer only the unresolved segment, with original event/range/decision metadata and the concrete live opening stack. Continue the SAME parser iterator under all original guards. Pair only actual admitted events under the existing same-container top-stack rule. A real admitted container End retires its unmatched openings. When no live opening remains, replay definite drops in original EVENT ordinal, checking the actual cumulative diagnostic cap before each diagnostic, then append converted/ordinary events and release the segment BEFORE requesting another event. Each event enters at most one segment and no flushed prefix is rescanned.

If an original event check fails inside an unresolved segment, save its exact existing static message, exclude that failing event and request no later event. Replay only already definite drops from the admitted segment, beginning with diagnostics already retained. Completed pairs contribute zero drops. Mismatched/unmatched closers, unsupported events and openings retired by real container Ends are definite drops at their original positions. A still-live exact opening at the hard cut is UNRESOLVED and contributes no diagnostic for arbitration. Return an earlier definite-drop diagnostic-cap error if reached, otherwise the saved original scan error. No HTML emission or later import/template/image work follows failure. At natural EOF, finalize remaining unmatched openings and preserve the existing final depth check, with earlier definite diagnostics first. Never treat a hard resource cut as natural EOF.

Inputs with no exact supported opening retain the predecessor's diagnostic priority and early exit, including unsupported spellings, block HTML, comments, escaped/code forms and unmatched exact closers. Completed pairs intentionally remove old raw diagnostics and can expose later existing failures. A live exact opening at a hard cut intentionally may change failure priority even if the complete input would eventually leave it unmatched. Do not look beyond the bound to resolve it and do not promise original priority for every unpaired six-tag input. Mixed-segment diagnostics retain source order over the new definite-drop set. This is an explicit accepted compatibility consequence, with final SemVer classification still due.

Retained segment/status/opening metadata is bounded by the existing100000original-event limit. Added segment work is linear in admitted events, without another parser or suffix scan. Candidate inputs may require bounded lookahead beyond an old raw-diagnostic exit and additional ordinary allocation. This is not a promise of unchanged allocation-failure behavior, panic timing or universal runtime, and does not bound pulldown's existing internal preprocessing more tightly. Keep64MiB input/retained and256original-depth defaults unchanged. No new quota, recoverable allocation policy, Source/Field allowance, public API, file or module.

Actual Base/fix assertions must first verify parser membership and exact events/ranges. Required priority controls include unsupported b before later retained/event/depth exhaustion, same-event retention before diagnostics, unmatched exact closers, a completed pair before a later resource failure, real-End retirement and equal-depth siblings, and two inputs sharing an admitted unresolved prefix with or without a later closer beyond the bound. Assert Error::Html location input and exact existing messages. In particular b with diagnostics0/retained_text8 in `<b>x</b>abcdefghij` retains diagnostic-limit priority. `<b>x` with diagnostics0/retained_text2 retains retained-text priority. `<em><b>abcdefghij` with diagnostics1/retained_text7 intentionally changes the predecessor diagnostic-limit result to retained-text limit if actual parser premises match. `<em>abcdefghij` and the same prefix followed by `</em>` with diagnostics0/retained_text4 share the proposed retained-text failure and no suffix classification. All these rows remain UNEXECUTED. The complete15-row static matrix and actual source-order citations are preserved in priority-readiness1 note b5a40f1d, manifest1de6c658.

After successful event processing, preserve the same bounded HTML writer/UTF8 check, existing HTML preflight/DOM/relationship/template order, public combined-diagnostic check and stable source-location sort. New paired markup can reach an existing output/node/depth failure that old diagnostics blocked. Actual public/shared combined-limit and template atomicity assertions remain required. F344 owns every runtime test and product change. F368 owns only this narrow documented contract closure and independent review. No Source implementation or product gate is approved here.

The custody proposed code is a candidate, not proof. Compilation, strict lints, exact nesting behavior, same-depth sibling invalidation, resource refusal and all-space import have to discriminate this approach before contract closure. Any failure requires a coordinated source lease before modification.

## Actual read-only observations

READONLY-INPUTS.json authenticates current product files, producer library and parser artifact. The producer Native library is F331 fixed-review-artifacts/librdocx-fb5ec1e73ba73b5e.rlib sha d012e16b184ee1328f0f5f4cbd577f7802839238ef7b8092776ca871166cf610, with its 358-input receipt. The importer is unchanged by F331, verified against current source hash1239c9bd. This proves the current importer behavior only, not current writer composition or a fixed product.

base-contract.rs is the retained 23-case contract adapted into a standalone observation program, linked with rustc1.97.1 against read-only libraries. Compilation and execution returned0. It reports 11 contract mismatches, including all three marks, nested and adjacent marks, link and heading marks, and the deliberately partial misnesting repair. Both file APIs also reproduce fallback bold loss. The remaining 12 cases match the proposed preservation/refusal baseline. Deep300 nested em tags are currently accepted, so the proposed Error::Html assertion is an intentional changed behavior, not an existing resource proof. The observation program prints mismatches instead of asserting product GREEN.

events.rs uses the actual pinned pulldown library. Compilation/execution returned0. events.log records exact event classes and ranges for eight forms. Ordinary inline pairs, link and malformed cross-parent cases produce InlineHtml. A standalone <strong> line and <del> followed by a blank line produce HtmlBlock/Html events. These are parser classification observations only. Final post-probe authentication succeeded for both current source files, the retained Native fixed-review library and the 358-input receipt. The parser rlib disappeared during the post-check because the completed F331 target was retired concurrently. Its exact pre-probe hash is retained in READONLY-INPUTS.json, both linked binaries and executed logs are retained, but no post-execution dependency identity is asserted. This qualification does not become product GREEN. No target rebuild or reused target was attempted. The Python used to construct the first scratch sources was host3.14, not an oracle or test runner. This final metadata/checkpoint step uses pinned3.12.

## Acceptance criteria

A1. Exact three marks, their nested combinations and adjacent delimiter transitions preserve every visible character and all three per-character direct marks. Paired writer tags produce zero dropped-HTML diagnostics.
A2. Extend existing markdown_emphasis_reads_as_emphasis_beside_every_neighbour in crates/rdocx/tests/regression_test.rs:406387. Import every existing case through Native Document::from_markdown and compare direct marks. Change only the labelled F335 A12 trade pin from lost second bold a/two diagnostics to correctly bold aa/zero diagnostics. Keep all current writer assertions and F337 exact special-character guard at :407264 unchanged.
A3. Add the 23-case contract and resource/API controls to the existing regression_test.rs, not a new integration file. Retain from_markdown plus both file APIs, zero/one/many marks, nested links/headings, code and escaped lookalikes.
A4. Exact refusals: unsupported aliases/case/attributes/whitespace, comments, block HTML, unmatched and crossed tags, cross-parent and same-depth sibling pairs. Assert per-event byte range, stable message, output character marks and diagnostic order. Include multibyte prefix and mixed image/link diagnostics to protect original source mapping and combined limits.
A5. Use existing html.rs unit-test module for configurable small Limits controls, covering input bytes, original raw event and retained-text counts, output bytes, admitted depth and diagnostics. Prove combined diagnostics through the actual public/shared default-limit path, not a copied private merge. Prove permitted near-boundary pair succeeds and one-over-boundary refuses, plus the retained 300-pair default refusal. Template identity and package bytes stay unchanged on refusal. No hardcoded claim that 255 tags equal the default DOM boundary, since root nodes contribute depth.
A6. Complete the full current-writer 14-space round trip below once in the final integrated union. Feed exact same generated Markdown and expected per-character marks to Native import, inventory every historical code-span exclusion separately and require zero unexplained mismatches. F337 now repairs adjacent code spans, so a historical exclusion is not a current waiver: replay each excluded class against current writer and admit an exclusion only with a precise still-applicable contract reason. Importer is not an independent CommonMark oracle. Independently judge writer output with both pinned readers before/after and compare imported-and-reexported output against the same expected characters/marks through both readers. Do not treat a consumer agreeing with itself as external parity.
A7. Current F337 ordinary/simple/complex-field code controls retain special NoBreak=>ASCII hyphen and literal U2011 unchanged. Preserve code-run joining, soft-hyphen/positional-tab exact guards and current cache behavior. F349 owns the declared complex-field special projection omissions. Keep the actual loss and its existing bounded disposition visible separately from emphasis success, without qualifying away a new F344 failure. No waiver of unexpected non-emphasis loss.
A8. Existing Native fx217 importer controls and fx203/F330 template/fragment controls, relevant CLI Markdown import and installed Python same-input import must keep their outcomes. Final binding riders belong to the integrated gate, not duplicated per private prototype. Prove explicit image map, local-image file and template paths still reach shared projection and preserve accepted links/images and source locations.
A9. Seven real sample Markdown outputs and 49 hash baselines remain byte-identical. No baseline rerecord. Any actual delta is explained and reviewed before acceptance, never silently repinned. Writer-only output should be unchanged because shipping markdown.rs is not edited.

## Test matrix

All rows below name actual expected observations, not execution credit. Existing core23 literals and all15priority rows remain unchanged. Original/fixed cases use the same fixture/config and real membership.

| Row | Input/combination | Required result or refusal | Wrong implementation rejected | A-IDs | Local/final |
| --- | --- | --- | --- | --- | --- |
| M1 | Each strong/em/del, nested triple plus plain suffix, current A12 delimiter fallback | Exact complete chars/three direct marks, zero paired-tag drops | Ignore one/all tag mappings or lose suffix/delimiter marks | A1-A3 | Local |
| M2 | Zero/empty pairs, code and escaped lookalikes, upper/attribute/space/alias/block forms | Empty contributes nothing, literals exact, unsupported per-event message/ranges retained | General HTML admission, literal decoding or case folding | A1,A3-A4 | Local |
| M3 | *<strong>a*</strong> and <strong><em>a</strong></em> | First italic only with two drops, second italic a with strong drops in source order | Search below stack top, pop mismatch or cross parent | A1,A4 | Local |
| M4 | Sibling paragraphs/links and a parent pair spanning nested delimiter child | No equal-depth sibling pair, valid parent pair preserved, exact UTF8 ranges | Reuse numeric depth without actual retirement | A3-A4 | Local |
| M5 | P1-P5 unsupported/same-event count/depth/text conflicts | Exact predecessor errors and input location, no later-event request after decisive exit | All-input deferred diagnostics or reordered same-event guard | A5 | Local |
| M6 | P6-P12 completed/unresolved/real-End/cut variants | Exact new priority and equal admitted-prefix result, real End is not hard cut | Guess unpaired at cut or inspect suffix past failure | A4-A5 | Local |
| M7 | P13-P15 output/input limits, near-boundary pair and300nested pairs | Correct byte failure, actual allowed near-boundary, public downstream depth refusal | Disable output/DOM guard or count converted events as original | A5 | Local |
| M8 | Real public9999/10000 separated inline comments plus one unresolved image | Qualify event/diagnostic premises first, boundary partner succeeds and combined error is exact | Copied private merge, wrong cumulative count or premature HTML error | A4-A5,A8 | Local |
| M9 | Direct/options and both actual files with explicit/relative/missing/traversing image and UTF8 cases | Same marks/source order, existing resource/refusal/file stage | Bypass shared projection or change local-image/read order | A3-A5,A8 | Local |
| M10 | Supplied template body/style/link/image/non-body parts, real combined/depth/later refusal | Exact template bytes and live owners unchanged where supported | Publish partial candidate or mutate supplied template | A5,A8 | Local |
| M11 | Existing F337 literal/special hyphens, tabs/code joining, bounded real generator cases from all14labels | Exact current code and full chars/marks, known separate losses disclosed | Whitespace-filtered equality, old blanket exclusions or cache-only parity | A2,A6-A7 | Local witnesses |
| M12 | Every full14space row, both pinned readers, Native import/reexport, seven samples and49hash | Authenticated full counts and no unexplained char/mark/output loss, no baseline recording | Subset as full corpus, same consumer as oracle or hidden skipped class | A6-A9 | Final union once |
| M13 | Nine compiled mutants, affected strict checks, HLD10, independent review and integrated source | Actual assertion kills/restoration and clean applicable gates before F351 prefix | Compilation failure as kill, reviewed-only completion or pending oracle as LOCAL | A1-A9 | Local plus final debt |

### Priority rows P1-P15

D is Markdown exceeds its diagnostic limit. R is Markdown exceeds its retained text limit. E is Markdown exceeds its event limit. N is Markdown exceeds its nesting limit. O is Markdown HTML projection exceeds its byte limit. I is Markdown input exceeds its byte limit. All resource error locations are input. Unspecified limits are comfortably admitted. Parser event/range and first-failing-event premises must execute before the outcome comparison.

| Row | Literal/configuration | Original expected | Fixed expected | Discriminator |
| --- | --- | --- | --- | --- |
| P1 | <b>x</b>abcdefghij, diagnostics0/retained_text8 | D | D | Unsupported early priority |
| P2 | P1 with diagnostics1 | D | D | Cumulative earlier drops |
| P3 | <b>x, diagnostics0/retained_text2 | R | R | Same-event retention before diagnostics |
| P4 | <b>x, diagnostics0/nodes1 | E | E | Same-event count before raw work |
| P5 | <b>x</b> *y*, diagnostics0/depth1 | D | D | Early drop before later nesting |
| P6 | <em>x</em>abcdefghij, diagnostics0/retained_text10 | D | R | Completed pair removes drops |
| P7 | <em>abcdefghij, diagnostics0/retained_text4 | D | R | Live opener at cut unresolved |
| P8 | <em>abcdefghij</em>, P7 limits | D | R | Same admitted prefix, suffix not visited |
| P9 | <em><b>abcdefghij, diagnostics1/retained_text7 | D | R | Only definite b counts at cut |
| P10 | <em>x, diagnostics0/nodes2 | D | E | Unresolved opener before event cut |
| P11 | <em>x, diagnostics0/generous scan bounds | D | D | Real paragraph End retires opener |
| P12 | <em>x then blank line then y</em>, diagnostics1 | D | D | Equal-depth sibling retirement |
| P13 | <b>x</b>, input_bytes8/diagnostics2/retained_text8 | O | O | Existing output byte guard |
| P14 | <em>x</em>, input_bytes10/diagnostics0/retained_text10 | D | O | New paired output still bounded |
| P15 | <em>x</em>, input_bytes9/diagnostics0 | I | I | Whole input before recognition |

Every row is UNEXECUTED beyond its exact separately retained old observations. These are discriminating planned assertions, not a fabricated RED/GREEN table.

## All14-space composition inventory

Counts below are authenticated historical F335 final writer judgments from SWEEPS-VERIFIED.json. They are not new F344 executions and do not prove current F337 composition. Complete this campaign once against the final integrated writer/importer union, hash-pin all producer/input/configs, and retain both judge outputs plus Native import/reexport outcomes. Bounded local witnesses are separate and cannot claim full-space or external parity.

| Space | Historical checked per reader | F344 final integrated composition |
|---|---:|---|
| a | 1775282 | pending |
| b | 4260880 | pending |
| r | 1993224 | pending |
| s | 996585 | pending |
| u | 1232000 | pending |
| v | 1990656 | pending |
| w | 999676 | pending |
| ze | 731710 | pending |
| zg | 219510 | pending |
| zl | 170310 | pending |
| zr | 400000 | pending |
| zu | 1357220 | pending |
| zv | 130500 | pending |
| zw | 400000 | pending |

The original internal writer probe initializes Marks without the new code field and therefore needs a mechanical code:false adaptation to compile against current F337. This is instrumentation provenance, not a shipping writer modification. Authenticate each updated probe and restore product source after any test-only instrumentation. The document spaces exercise physical owner boundaries, not only render_inline. Reuse current valid F335 writer evidence only where exact producer source/config applicability is demonstrated. Old partial dumps were not retained, so fresh actual dumps or a proven equivalent streaming execution are due.

Both judges are the custody pinned pulldown-cmark0.13.6 and cmark-gfm oracle, with exact wheel/native artifact hashes verified before use. Copying judge.py/zjudge.py is not execution. Preserve historical code adjacency exclusion flags in provenance, but do not skip current cases merely because old harnesses flagged x or a double backtick. F337 changes the applicability of the old adjacency exclusion. Count and replay historical excluded cases under current writer, and show imported/reexported judging adds no hidden skips. Do not erase F337 known F349 losses by dropping special characters from expectations.

## Nine discriminating mutants

N1 stop all six candidates being recognized, N2 omit one mark mapping, N3 accept an attribute or case variant, N4 permit an unmatched tag to pass raw, N5 search below stack top for a closer, N6 allow pairing across a delimiter/container exit, N7 retain openings across same-depth sibling containers, N8 omit newly admitted nesting-budget enforcement, N9 corrupt original byte-range/diagnostic accounting. Each must compile and fail a named semantic assertion. If N8 cannot be mutated locally because unchanged HTML machinery supplies the guard, use a precise test-only bypass in its existing source rather than claiming the projection mutation killed it. Equivalent mutants are reported as equivalent, not killed. Every mutation uses the same own tree/target sequentially with exact source restore and no concurrent compiler. No execution yet.

## Test plan

After independent design closure and explicit INT approval, claim the actual current Base normally and use one fresh worker with its exclusive target for sequential original/fixed Source. A separate physical Base export and target is not required merely for test-only changes. Never reuse a retired tree/target or the read-only F331 target. Before product changes add existing html.rs unit tests and existing regression_test.rs public controls, freeze exact Source/config/cwd/manifest/target and execute the actual original artifact. Require genuine semantic RED for six-tag marks/admission with unrelated positive/priority controls retained. A compiler or parser-premise failure supplies no semantic RED.

Implement the adopted segmented rule in html.rs only, then execute the same declared local corpus without expectation repins: core23, zero/empty and parent/sibling/misnesting cases, all15priority rows with real parser premises, near-boundary and deep300 limits, actual direct/file/image/template/combined-diagnostic paths and exact current F337 code guards. The real default10000 combined-diagnostic limit may use10000inline comments separated by ordinary text plus one unresolved image, after independently proving actual event and diagnostic counts.9999+1 is the boundary partner. Do not add a budget callback/API merely to avoid that real path. If its premises fail, preserve and route the actual result.

Select and identify bounded native current-writer witnesses from every14space label, recording actual generator/seed/index and full text/marks, including physical owner and known exclusion classes. These are local composition controls, not the full spaces or independent oracle campaign. Known F349 projection or F351br losses retain their separate existing owners and exact evidence. They cannot hide an unexpected F344 loss or remove a final expected character. The full all14campaign, both pinned readers, Native import/reexport, all historical exclusions, seven sample comparisons, immutable49hash, complete suites/bindings/CLI/Word/schema/SemVer/F286/CI/risk riders run once in the final integrated union. Neither source approval nor local success claims those final observations.

Run the nine precise mutations sequentially with successful compiler, named actual assertion and exact restoration. A wrong delayed-priority/flush-at-cut variant may be the concrete N9 discriminator. N8's unchanged HTML depth machinery requires its real named bypass when needed, never a fictitious projection kill. Preserve equivalent/unrepresentable mutants honestly. Use pinned Rust/UV, locked/offline/jobs2, stack8388608 and Source-frozen supervised runtime with actual membership/artifact receipts. Semantic opt1 is allowed only with exact equal configuration and no final timing claim.

After Source is stable, affected fmt/check/strict Clippy, Native/local cases, prose/adapters/diff, HLD10 and actual independent implementation microscope until0D0S0N supply scoped evidence. Consume applicable passing observations, do not repeat broad/native/oracle checks for paperwork. Final delivery still requires the actual final union.

### INT-approved genuine LOCAL provider gate before F351

F351 formally depends on F344 and must inherit its actual integrated source. The INT-approved genuine LOCAL gate is the current claimed six-tag implementation's complete local mark/drop/pairing/priority/resource/direct-file-template contract above, exact current F337 guards, bounded current-writer native composition, nine meaningful mutations, affected strict scoped checks, HLD10 and actual independent clean contract/microscope. This gate is an actual Native regression gate and contains no unperformed external oracle. It must pass and be integrated before a provider checkpoint can record done/completed for the formal F351 edge. Reviewed-only status is insufficient. INT explicitly approves this exact gate after independent full and affected contract closure. Its actual execution and integrated qualification are recorded below, while final acceptance remains pending.

At that explicitly approved prefix exception, plan stays approved and all named final riders stay pending, with no AS_BUILT or SPRINT_TRACKER entry. The complete14space/both-reader/Native import-reexport campaign can then run once on final Source containing the separately labelled F351br and F349 projection repairs. This ordering removes no acceptance: every14space row, expected character/mark, code exclusion and sample/hash result remains due. F344 does not implement br. Any later changed expectation belongs to F351's intentional reviewed change and final composition, not a silent F344 repin. No oracle-only dependency gate or new quota is substituted.

## HLD impact

Update only docs/hld/10-bindings-spec.md Word chart text export/Markdown paragraph and its import section with the exact six inline tags, same-container top-stack pairing, dropped unsupported/unpaired events and bounded refusal. Say top-stack matching, not ambiguous next closing tag. HLD14 story requirements remain unchanged. Use HLD12 textual anchor HTML parser errors and strict nesting checks must both be empty (current5525 onward), not obsolete5511 citations. Test invocation identifiers and source locations must be repinned to actual implementation Base.

## Risk routing

Shared semantic behavior: same-input Native/Python/CLI contract and current writer composition. Parser/grammar: HLD04 and HLD06 parser preservation rules read, exact supported event grammar and refusal controls, no OOXML serializer change. Resource limits: before/at/after limits and atomic template preservation. External oracle: differential-testing provenance and two pinned independent readers. Public behavior: intentional behavioral repair and depth refusal in final SemVer union, no new public surface, final package/binding/WASM riders remain the sprint union. No fonts/layout/unit/dependency/feature/module change. Preserve unmodelled OOXML and package parts by retaining existing template importer path.

## Open questions

Q1 exact tags only: recommend six byte-identical InlineHtml forms, accepted consequences are aliases/attributes/block forms still diagnosed. Q2 pairing: recommend top-stack within same pulldown container, accepted consequence is partial recovery of independently matched inner marks in crossed input, never HTML5 repair. Q3 limits: recommend existing budgets apply to newly admitted semantics, accepted consequence is deliberate Error::Html for deeply nested previously dropped tags. Q4 current providers: recommend current done335/337 content pins and all14 current composition, no old candidate promotion. Q5 diagnostics: recommend existing original byte ranges and sorted order, no swallowed unsupported diagnostic. These recommendations were adopted through the independent contract and INT approval records below. No product choice remains open. Actual local qualification is recorded below, while the named final integrated checks remain pending.

## Implementation checklist

- [x] Authenticate current done335/337 source and claim Base, inputs/config/cwd/manifests and one exclusive normal worker target after source lease.
- [x] Actual contract Base semantic RED and fixed GREEN, with exact diagnostic and bounded-resource assertions.
- [ ] Final integrated all14 current-writer spaces, actual Native import/reexport and both judges, historical exclusions replayed under current F337.
- [x] Actual nine discriminating mutations with compiled outcomes and exact restore, ordinary code guards preserved.
- [x] Existing-file tests/HLD10 change, earned local checks, independent design and microscope reviews until0D0S0N.
- [ ] Integrated final sample/hash/risk riders retained, no baseline recording or implied full gate.

- [x] Integrate reviewed Source and confirm the explicit genuine LOCAL provider gate before F351 claim.

## Contract closure

The actual claimed implementation now has genuine original-source semantic RED, applicable fixed and composed Native GREEN, nine meaningful compiled mutation kills with exact restoration, strict scoped checks and an independent full implementation microscope reporting0D0S0N. The final qualification and preparation record below identifies exact sources and evidence. Full14 actual generators, both external readers, full Native import-reexport, samples/hash and final riders remain pending at the integrated sprint gate. Historical design/prototype and partial-result sections retain their original observations without relabelling them as current execution. F351 still owns br import, and no new outside finding or final acceptance is asserted here.

## Revision3 closure evidence and remaining work

Independent readiness pass1 report8fb9df5d recorded0defects1smell0nitpicks. The read-only priority note b5a40f1d is the author's mechanism recommendation, not independent approval. INT adopts the segmented admitted-prefix and unresolved-at-cut rule above under the standing ruling. Actual independent334 affected pass2 under F368 now records0defects0smells0nitpicks for the priority rule. Full F344 contract approval and runtime qualification remain due. Every proposed priority case is unexecuted. The old custody all-input diagnostic deferral is superseded as a design candidate and remains preserved as historical evidence.

No Source lease is granted by this revision. Existing Base/fix, all14current spaces, nine mutants, current consumers, strict scoped/HLD, samples/hash49 and every final rider remain pending. No new shipping defect is asserted by S1. It is the registered F368 documentation contract gap, with F344 actual product and qualification unchanged in ownership.

## Revision4 evidence and pending decision

INT read complete normal readiness4 handover6e880bae and recipe, manifestb2ad7530, as author advice rather than independent closure. Current citations and normal test placement are repinned, the independent F368 priority closure remains exact, and all14counts/criteria remain unchanged. The real public combined-limit fixture is proposed and unexecuted, with no new API seam selected. The original old custody candidate and all prior observations remain preserved.

Q-F344-6 recommends the proposed genuine LOCAL native provider gate plus once-final full oracle/corpus routing, so F351 can follow an actually completed six-tag provider without a circular requirement for its own br repair first. INT adopts this direction for independent contract review. The independent closure and INT approval are recorded below. Actual original/fixed/scoped/integrated provider qualification remains pending. No Source lease, claim or product success is supplied by revision4. Every runtime row, mutant, full campaign and final rider remains pending beyond its exact earlier evidence.

## Revision5 canonical contract mapping

Independent full revision4 reviewf195dc26 reports0defects0smells1nitpick, N1 requiring canonical machine-consumed sections and explicit mappings. Revision5 organizes the already reviewed consumers/behavior/dependencies/A1-A9 and core/priority/resource/corpus evidence under those headings. All A1-A9 text, protected priority rule,14space rows/counts, nine mutants and proposed LOCAL/final gate requirements remain unchanged. The canonical P1-P15 table mirrors the existing static priority note and its wrong-implementation obligations, with no executed result or new API. Actual affected closure and INT approval are recorded below. Runtime and provider qualification remain pending.

## INT design and genuine LOCAL approval

INT approval consumes independent full pass2 f195dc26,0defects0smells1nitpick, and actual affected pass3 ae8e9afa,0defects0smells0nitpicks. Required consumer/behavior/dependency/acceptance/matrix mappings are closed. Exact A1-A9, priority rule, full14space inventory, nine mutants and local/final gate remain unchanged across the mapping correction. Earlier F368 documentary closure is not runtime evidence. The proposed real public combined-limit fixture remains unexecuted with explicit premises, and no new API seam is selected.

Normal current-Base claim may proceed only with actual done335 and current337 source ancestry, a fresh worktree/exclusive target and an available product Source slot. Production remains html.rs's exact six-tag segmented implementation. Tests stay in existing html.rs unit module and regression entrypoint. Execute actual original/fixed unique local controls and meaningful mutations, scoped strict checks/HLD10 and independent clean microscope. Do not port uncompiled custody fixes, change writer output, admit F351br, waive Source/resource/template/offset rules or substitute old library evidence.

Only after this exact genuine LOCAL gate actually passes on the integrated source may the normal approved provider-prefix exception set F344done/completed for F351. Plan remains approved with every final14space/two-reader/Native import-reexport/sample/hash49/binding/CLI/Word/schema/Source/SemVer/CI/F286/fullverify/review/delivery rider pending, no delivery ledgers. No Source grant or provider completion is supplied by this approval record alone.

## Actual fixed1 composition triage and bounded corpus classification

Actual formal fixed1 compiles and passes16selected tests, including core23, all15priority rows with parser premises, exact projection/UTF8/container behavior, real combined producers/public cap, DOM near/over/deep300, actual options/file/image/template controls and current F337 guards. Two newly extended composition groups fail and remain incomplete. Independent report24814633 authenticates all5036inputs and attributes the s seed335/index0 plain gap0-to6 to unchanged writerb639, now Q104/F370. Native14a/b/r pass, s fails and ten later labels are unreached. Preserve every expected gap0 and full character/mark vector. Compose the separately approved actual writer repair before strict current-writer LOCAL qualification, no importer-side mark erasure or gate waiver.

The all335 importer extension completes111chunks/22200NON-WHITESPACE character/mark comparisons, then actual InvalidXmlCharacter11 at the existing Word target boundary. Current original test explicitly adds VT cases only in memory because XML1.0 cannot store them. The complete22800rows comprise22260package-origin and540VT-labelled appended rows.90of the latter contain no VT in their original items, and450source-VT candidates require actual-written per-row classification. At least60package-origin plus90VT-free rows remain accepted candidates without execution credit. The failed mixed chunk and later A12 are not successes.

Authorize a bounded TESTS-ONLY correction in existing regression_test.rs on the frozen worker. Preserve every original writer fixture, expected non-whitespace vector and all unaffected original assertions. Classify ACTUAL written inputs, not the VT family label. Batch ordinary admitted rows efficiently, independently observe actual-written VT candidates, and retain each accepted/refused row identity and exact input/result. A successful candidate still must satisfy its original semantic expectation. A refusal is accepted only as the existing exact target code_point11/part error with actual forbidden code-point provenance from the written or projected input, no broad error catch. Written VT alone is not a claim that refusal must occur, since the real parser may remove insignificant whitespace. Unexpected refusal or unexplained output returns to INT. Never skip540rows, replace a character, weaken XML admission or call a refused row a Native roundtrip success.

The same test-only phase may collect every Native14row independently before the final aggregate assertion, retaining all original full expected vectors. A known F370 mismatch remains an actual semantic failure, not expected gap6 or filtered whitespace. This allows the ten unreached labels and any independent failures to be observed without silently accepting them. No product html/writer/HLD10 change, new parser/API/module/file, Source credit, quota or other repair is granted. Correct only observation/classification control flow, freeze Source before one affected regression build and these two groups, preserve fixed1 artifacts and every failed log. This supplies no complete14space/two-reader/current-writer LOCAL or final credit. F370 Source must actually compose and every final/native/Word/binding/hash49/risk obligation remains pending.

## Actual scoped qualification and final-acceptance preparation

This current record supersedes earlier present-tense readiness statements, while every historical source pin, failed attempt and partial observation above remains immutable provenance. Original claim Base116b688c924f7f6114961320d9efe57944e3cb99 is retained. Separate composition Base5f1c82145ab908edfe7724d7eb83722ce4229ba0 contains reviewed F370 writer9cbd2e4e. The historical b639 writer pin describes the original claim and discovery, not the current composed writer. No reviewed acceptance criterion or provider edge changes.

Actual original Base compiler0 and semantic RED discriminate the six-tag rule, paired-resource refusal and A12 formatting. Fixed/composed observations preserve all core23 and P1-P15 parser/range/error premises, original bytes/diagnostics, DOM near/over/deep refusal, actual public combined cap, files/images/options/template atomicity, all14 bounded Native labels and F337/F203 guards. Current22800 writer cases retain every fixture/vector and all18 approved form pins:22380 qualified accepts,420 exact actual-provenanced code_point11/document-part refusals, unexpected0. These are not full14 generator or external-reader passes.

Nine promised mutation mechanisms have actual compiler0 and named semantic101 with exact5048 Gold1 restoration. Original N4 EOF-only attempt survives and has zero kill credit. Actual N4B at the exercised retired-segment flush supplies that slot. N7 has an actual shipping-GREEN parser-qualified retirement/resource-cut control before mutation. Final shipping is restored. Strict1's two test-only Clippy errors remain preserved, then only a no-op non-Drop removal and concrete same-type local alias correct them. Production, all assertions/fixtures/vectors, nine killer bodies and inherited F370 remain unchanged.

Final source htmlc38ac70d, regressionfd09eddf and HLDbc7c2394 is bound by FINAL-TRACKED04a64c7f and full238-member evidence manifest0f5368328a2f0c00efb02dc2c789ea9ba58aa430834a6dc5110f37bfc20cb519 under /private/tmp/rdocx-s961-f344-codex-evidence/implementation-final1. Current native artifacts and copied source, old Base/fixed/corpus/composition evidence, all actual PID/argv/artifact/source/log/restore receipts and precise unchanged-function applicability are retained. Strict2 fmt/check-all-targets-all-features/strict Clippy/prose/26 adapters/diff all pass. A fresh final lib/regression build and options/file/template, retirement-cut and core23 assertions pass on final Source. No repeated full suite or oracle was substituted.

Actual independent FULL microscope .claude/reviews/F-X344-microscope-pass-1.md SHA256bdf5300a98512779482030fe56b77d5b50988499faf153a3e894b521512f66ad reports0defects0smells0nitpicks. HLD10 is the complete approved impact and already reviewed. /verify --scoped F-X344 local checks pass, final sprint checks pending. The explicitly approved genuine LOCAL provider regression gate has actually passed locally. Actual reviewed integration and integrated genuine LOCAL qualification now pass as recorded below. Completed-status policy must pass before the consumer claim. The worker does not set done, clear ownership or complete the plan.

Keep Status approved and final checklist items unticked. Full14 ACTUAL producer spaces, both external readers, Native import-reexport and exclusion replay, seven samples/hash49, whole suites, installed bindings/Python/WASM/CLI, Word/schema/Source/resources, three-host SemVer/hostedCI/F286/RSS/fullverify/sprint-review/delivery remain pending. Hash49 is expected unchanged for this importer repair but is not run locally and never re-recorded. F370's separately reviewed intentional writer delta remains its owner. No final gate or full mark-parity claim is waived by this preparation.

## Actual integrated genuine LOCAL six-tag provider

Actual source integration04c9697ec8d1845a3e68d67a8095f30e18ee649e consumes behavior8695596e and preparede7988a8a. Original claim Base116b688c remains distinct from ordinary reviewed composition prefix5f1c8214. Handoff9789068c is durably consumed in s961-f344-formal-integration and absent from the source commit. All358 integrated compiler inputs, listed HLD10, acknowledged plan and actual independent full microscopebdf5300a match the reviewed worker. Canonical neighbors changed planning/review metadata only. The squash had no conflict or semantic reconciliation, so exact scoped evidence remains applicable without another product run.

Actual Base semantic RED discriminates six-tag marked import, A12 and newly admitted depth refusal. Applicable current core23/priority15/resource/byte-range/container/file/image/template cases pass. Composed Native14 all14, current22800 rows with22380qualified accepts plus420exact provenanced XML11/document-part refusals, all18form pins/A12, F370Native7 and F337/F203 controls pass. Nine planned mutation mechanisms compile0 and fail named semantic assertions101 with exact restores. Original N4 survivor0 is preserved without credit, N4B supplies its real slot. Final fmt/all-target/all-feature check/strict Clippy/prose/26adapters/diff pass. Two test-only lints and their first failure remain preserved. Final Source receives actual fresh options/file/template, retirement-cut and core23 success. Root authenticated all238explicit-evidence-root members and all5048 final worker inputs. Actual full independent microscope reports0defects0smells0nitpicks.

Reviewed-state policy actually passes256tests2skipped in the unchanged escalated retry, log4ac4ab0c. The first sandboxed attempt remains a failed environment execution: six blocked ps process checks and one DNS failure, not product findings. No expectation or policy code changed. The original retry receipt's shorthand reason is corrected by the separate factual note without replacing its actual exit/log identity.

INT confirms the explicitly approved genuine LOCAL six-tag provider gate actually passes on the integrated source. Dependency status may now be completed/done with owner cleared, while the plan stays approved. Formal F351 must inherit actual04c9697esource and this completed provider checkpoint before implementation. Reviewed status alone was not treated as completion, and no pending oracle-only gate was substituted.

Full14actual producer spaces through BOTH external readers, fullNative import-reexport and exclusions, seven samples/hash49, workspace suites, installed Python/WASM/CLI/bindings, Word/schema/Source/resources, three-hostSemVer/hostedCI/F286NativeAllPythonAll/quietRSS-timing/fullverify/sprintreview/delivery remain pending. Baseline49a15fbb00 is unchanged and never re-recorded. No AS_BUILT/SPRINT_TRACKER entry, final plan completion, application/oracle acceptance, push, main merge or tag. Completed-status policy must pass against these exact metadata changes before F351 claim.
