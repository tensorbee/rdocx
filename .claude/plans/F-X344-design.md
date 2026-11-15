# F-X344, Import the writer's inline emphasis

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X335
**Test gate**: regression

Normal design revision3 revised by INT after independent readiness S1 and the actual source-order audit under Q-S961-INT-102/F368. It remains draft, not approved. No product edits or Cargo execution in this drafting phase. Source prototype lease required before executable closure. This designer cannot independently review this design or implementation.

## Contract and source pin

The original acceptance is unchanged: import exactly the inline emphasis elements emitted by Word Markdown, nested and beside delimiters, diagnose all other raw HTML, and prove the F-X335 neighbour-space round trip through both converters. Current F-X335 and F-X337 are done in BACKLOG. The source pin is current importer crates/rdocx/src/html.rs sha1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579 and current writer crates/rdocx-html/src/markdown.rs shab6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429. F-X337 current code semantics must survive unchanged. Re-authenticate actual claim Base and all relevant source/config inputs before the prototype or implementation.

Custody HANDOVER was read first. Its old 5acc504e plus old F335 candidate pin is historical, not current composition. Its html.fix.rs, f344-fix.diff, contract-test-block.rs and body-test diff have never compiled. No old incomplete writer dumps or interrupted oracle runs count as evidence. The earlier 8-space requirement now means all 14 adopted F335 spaces, with current writer. The original N1..N10 checklist was inconsistent with the nine intended mutant slots. This candidate names nine concrete controls below instead of implying a tenth executed case.

## Spec reference

- docs/hld/10-bindings-spec.md:2183-2203, HTML/Markdown import return values, bounded UTF8/resource refusal, ordered diagnostics, template atomicity and binding surfaces.
- docs/hld/10-bindings-spec.md:5254-5298, Word chart text export/Markdown, exact strong/em/del fallback and current F337 code semantics.
- docs/hld/12-testing-strategy.md:5525-5529, textual anchor HTML parser errors and strict nesting checks must both be empty, pinned cmark-gfm Markdown qualification.
- docs/hld/14-development-backlog.md F-X344 heading, Q-S961-INT-55, exact writer inline tags and both-converter neighbour-space acceptance. F-X351 separately owns br import.
- Current actual F335 and F337 approved plans supply the adopted14space and exact code acceptance, rather than the custody's old provider candidate.

## Public behavior

No new public signature, Rust type, binding, module, dependency or feature. Document::from_markdown, from_markdown_with_options, open_markdown and open_markdown_with_local_images retain existing signatures and return HtmlReadResult or Error::Html as today. Python from_markdown/open_markdown and CLI Markdown conversion reach the same shared projection. WASM and rpptx gain no Markdown import API. Direct HTML import is unchanged. This is an intentional behavioral repair for the six exact raw inline spellings, including a new refusal where admitted tags cause existing HTML nesting limits to be exceeded. Final SemVer classification remains part of the sprint three-host union and F-X321, not an approval made by this draft.

Only Event::InlineHtml whose complete text is exactly <strong>, </strong>, <em>, </em>, <del> or </del> is a pairing candidate. Case, attributes, extra whitespace, aliases b/i/s, comments and block Event::Html remain dropped with the existing diagnostic message and original exact byte range. Escaped text and code events remain literal. Zero or empty paired tags are allowed, contribute no characters and no raw-HTML diagnostic. A standalone opening tag line is block HTML under the pinned parser and remains diagnosed, even when its spelling is one of the six. This is not general inline HTML admission.

Pair candidates within the same pulldown container and in stack order. An opening candidate matches only a closing candidate of the same mark at the top of the live stack at the same container depth. Do not search down the stack. Leaving a container discards unmatched openings from that container. A matched pair is converted to the corresponding existing pulldown Start/End event, never passed raw through to HTML5 recovery. Unmatched tags are diagnosed independently. A closing mismatch does not pop another mark: <strong><em>a</strong></em> retains italic a and diagnoses the two strong tags. *<strong>a*</strong> stays italic a with two diagnostics. No pairing across a paragraph, link or delimiter-parent boundary, including sibling containers with equal numeric depth. A pair spanning nested delimiter children inside its own parent is valid.

Existing input bytes, event count, retained-text, output bytes, combined diagnostic count and nested DOM limits remain active. Every raw HTML event still counts before filtering. Matched tags consume the DOM node/depth budgets as ordinary emphasis does. Deep admitted nesting returns Error::Html without a partial document or template mutation. No weakening of diagnostics or a raw HTML passthrough fallback.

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

## Acceptance and test placement

A1. Exact three marks, their nested combinations and adjacent delimiter transitions preserve every visible character and all three per-character direct marks. Paired writer tags produce zero dropped-HTML diagnostics.
A2. Extend existing markdown_emphasis_reads_as_emphasis_beside_every_neighbour in crates/rdocx/tests/regression_test.rs:404598. Import every existing case through Native Document::from_markdown and compare direct marks. Change only the labelled F335 A12 trade pin from lost second bold a/two diagnostics to correctly bold aa/zero diagnostics. Keep all current writer assertions and F337 exact special-character guard at :405475 unchanged.
A3. Add the 23-case contract and resource/API controls to the existing regression_test.rs, not a new integration file. Retain from_markdown plus both file APIs, zero/one/many marks, nested links/headings, code and escaped lookalikes.
A4. Exact refusals: unsupported aliases/case/attributes/whitespace, comments, block HTML, unmatched and crossed tags, cross-parent and same-depth sibling pairs. Assert per-event byte range, stable message, output character marks and diagnostic order. Include multibyte prefix and mixed image/link diagnostics to protect original source mapping and combined limits.
A5. Use existing html.rs unit-test module for configurable small Limits controls, covering input bytes, original raw event and retained-text counts, output bytes, admitted depth, diagnostics and combined diagnostics. Prove permitted near-boundary pair succeeds and one-over-boundary refuses, plus the retained 300-pair default refusal. Template identity and package bytes stay unchanged on refusal. No hardcoded claim that 255 tags equal the default DOM boundary, since root nodes contribute depth.
A6. Complete current-writer 14-space round trip below. Feed exact same generated Markdown and expected per-character marks to Native import, inventory every historical code-span exclusion separately and require zero unexplained mismatches. F337 now repairs adjacent code spans, so a historical exclusion is not a current waiver: replay each excluded class against current writer and admit an exclusion only with a precise still-applicable contract reason. Importer is not an independent CommonMark oracle. Independently judge writer output with both pinned readers before/after and compare imported-and-reexported output against the same expected characters/marks through both readers. Do not treat a consumer agreeing with itself as external parity.
A7. Current F337 ordinary/simple/complex-field code controls retain special NoBreak=>ASCII hyphen and literal U2011 unchanged. Preserve code-run joining, soft-hyphen/positional-tab exact guards and current cache behavior. F349 owns the declared complex-field special projection omissions. Keep the actual loss and its existing bounded disposition visible separately from emphasis success, without qualifying away a new F344 failure. No waiver of unexpected non-emphasis loss.
A8. Existing Native fx217 importer controls and fx203/F330 template/fragment controls, relevant CLI Markdown import and installed Python same-input import must keep their outcomes. Final binding riders belong to the integrated gate, not duplicated per private prototype. Prove explicit image map, local-image file and template paths still reach shared projection and preserve accepted links/images and source locations.
A9. Seven real sample Markdown outputs and 49 hash baselines remain byte-identical. No baseline rerecord. Any actual delta is explained and reviewed before acceptance, never silently repinned. Writer-only output should be unchanged because shipping markdown.rs is not edited.

## All14-space composition inventory

Counts below are authenticated historical F335 final writer judgments from SWEEPS-VERIFIED.json. They are not new F344 executions and do not prove current F337 composition. Generate against exact current writer after source lease, hash-pin all producer/input/configs, and retain both judge outputs plus Native import outcomes.

| Space | Historical checked per reader | F344 current composition |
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

Before changing source, obtain the second product lease, freeze exact source/config inputs and create Base/fix exports with separate exclusive targets. Never reuse the read-only F331 target. Base test-only contract must compile and fail semantic assertions, with unrelated controls passing. Fixed prototype must compile and pass the same named contract, all14 composition, resource and control assertions. Run the nine precise mutations sequentially with source and binary receipts. Capture actual exit codes and semantic results, not wrapper status alone. Use pinned toolchain/Python and offline locked jobs2 commands in authenticated explicit cwd/manifest, logs in own scratch. Semantic opt1 is permitted only with exact equal configuration and no timing claim.

After real fixes are stable, scoped fmt, strict clippy, Native affected tests and existing regression entrypoint, prose/adapters and hash check are due. Do not restart valid broad suites solely to make a summary look fresh. Independent design contract review, independent code microscope until0D0S0N, /verify scoped and all integrated final riders remain due. This checkpoint is not implementation completion or evidence adoption approval.

## HLD impact

Update only docs/hld/10-bindings-spec.md Word chart text export/Markdown paragraph and its import section with the exact six inline tags, same-container top-stack pairing, dropped unsupported/unpaired events and bounded refusal. Say top-stack matching, not ambiguous next closing tag. HLD14 story requirements remain unchanged. Use HLD12 textual anchor HTML parser errors and strict nesting checks must both be empty (current5525 onward), not obsolete5511 citations. Test invocation identifiers and source locations must be repinned to actual implementation Base.

## Risk routing

Shared semantic behavior: same-input Native/Python/CLI contract and current writer composition. Parser/grammar: HLD04 and HLD06 parser preservation rules read, exact supported event grammar and refusal controls, no OOXML serializer change. Resource limits: before/at/after limits and atomic template preservation. External oracle: differential-testing provenance and two pinned independent readers. Public behavior: intentional behavioral repair and depth refusal in final SemVer union, no new public surface, final package/binding/WASM riders remain the sprint union. No fonts/layout/unit/dependency/feature/module change. Preserve unmodelled OOXML and package parts by retaining existing template importer path.

## Open questions

Q1 exact tags only: recommend six byte-identical InlineHtml forms, accepted consequences are aliases/attributes/block forms still diagnosed. Q2 pairing: recommend top-stack within same pulldown container, accepted consequence is partial recovery of independently matched inner marks in crossed input, never HTML5 repair. Q3 limits: recommend existing budgets apply to newly admitted semantics, accepted consequence is deliberate Error::Html for deeply nested previously dropped tags. Q4 current providers: recommend current done335/337 content pins and all14 current composition, no old candidate promotion. Q5 diagnostics: recommend existing original byte ranges and sorted order, no swallowed unsupported diagnostic. These are stated candidate recommendations under standing INT ruling, not approved decisions. No genuine unanswered product choice is needed to begin the bounded prototype once a source lease exists.

## Implementation checklist

- [ ] Authenticate current done335/337 source and claim Base, inputs/config/cwd/manifests and exclusive Base/fix targets after source lease.
- [ ] Actual contract Base semantic RED and fixed GREEN, with exact diagnostic and bounded-resource assertions.
- [ ] All14 current-writer spaces, actual Native import/reexport and both judges, historical exclusions replayed under current F337.
- [ ] Actual nine discriminating mutations with compiled outcomes and exact restore, ordinary code guards preserved.
- [ ] Existing-file tests/HLD10 change, earned local checks, independent design and microscope reviews until0D0S0N.
- [ ] Integrated final sample/hash/risk riders retained, no baseline recording or implied full gate.

## Contract closure

No fixed product compilation, GREEN, actual new mutant kill, all14 current writer/import/reexport matrix, current sample comparison or hash gate has run. Existing Base observations and parser traces are factual. Independent affected contract closure and a Source lease are prerequisites, not requests to the user or claims of infeasibility. Once a lease is granted, complete those discriminators and preserve append-only old evidence. New confirmed outside findings go to INT, F351 already owns br import and no new outside finding is asserted here.

## Revision3 closure evidence and remaining work

Independent readiness pass1 report8fb9df5d recorded0defects1smell0nitpicks. The read-only priority note b5a40f1d is the author's mechanism recommendation, not independent approval. INT adopts the segmented admitted-prefix and unresolved-at-cut rule above under the standing ruling. The revised draft still needs a genuinely independent affected contract pass with0defects0smells0nitpicks. Every proposed priority case is unexecuted. The old custody all-input diagnostic deferral is superseded as a design candidate and remains preserved as historical evidence.

No Source lease is granted by this revision. Existing Base/fix, all14current spaces, nine mutants, current consumers, strict scoped/HLD, samples/hash49 and every final rider remain pending. No new shipping defect is asserted by S1. It is the registered F368 documentation contract gap, with F344 actual product and qualification unchanged in ownership.
