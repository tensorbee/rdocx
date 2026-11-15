# F-X351, Import the line breaks emitted in Markdown headings and cells

**Status**: approved
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X344
**Test gate**: regression

Normal design drafted by Codex agent `/root/contract_337`, adopted as canonical draft by the INT after the full candidate and relevant handovers were read. The private phase wrote no product, Cargo, canonical status or commit. The INT supplies explicit machine-template tables below. Neither author may independently review this contract. Independent full and affected closure plus INT approval are recorded below. Actual first tests-first and fixed subset evidence is recorded below, with remaining feature acceptance pending.

## Problem

Current Word Markdown writes one-line headings and pipe-table cells with exact lowercase <br> for internal hard breaks and text CR/LF forms. Native project_markdown at html.rs:636 drops every raw HTML event, so heading/cell break characters disappear with diagnostics. Existing HTML importer already maps a br element to a native line break. F344's proposed exact paired emphasis admission does not fix br and must remain composed without broadening this story to arbitrary raw HTML.

## Spec reference

- docs/hld/10-bindings-spec.md:5305-5345, Word chart text export/Markdown, code spans normalize line endings to spaces, headings/body/chart table cells use br, exact emphasis fallback.
- docs/hld/10-bindings-spec.md:2207-2237, Native HTML/Markdown import HtmlReadResult/ordered diagnostics, bounded input/resource refusal and template atomicity.
- docs/hld/12-testing-strategy.md:5525-5529, HTML parser errors and strict nesting checks both empty and pinned cmark-gfm Markdown validation.
- docs/hld/14-development-backlog.md F-X351 heading/Q-S961-INT-63, exact writer br in headings/table cells, all other raw HTML diagnosed, dependencyF344.
- Approved canonical F344 revision5, plan46fbf475, independent fullpass2f195dc26 and affectedpass3ae8e9afa. Its exact six-tag segmented admitted-prefix/definite-drop/unresolved-at-cut rule and genuine LOCAL provider gate are approved. Actual implementation and genuine LOCAL provider checkpoint are complete as recorded below. Final integrated qualification remains pending.
- Pinned parser source pulldown-cmark0.13.6 and Cargo.lock checksum3db2be46835f013dd3f4fa7f5f7402c537787b54ebb6fe2b94bbdd7e2669bb7b, Event/Tag definitions and actual event traces below.

## Dependency readiness

F344 is actually integrated at04c9697ec8d1845a3e68d67a8095f30e18ee649e and genuinely LOCAL completed atcc7358e225d4965445a2f4f4257a65574fbe955b. Both mandatory status policies passed256tests with2skipped. Current html.rs c38ac70db561887f715e631abd9267725e807953a461bd688bf971e0e20e759a includes its reviewed six-tag policy. Current writer9cbd2e4ee8f7e07fbbd0911783c7c339bdee6012eeb23138a69e7ac2407f164d includes integrated F370 span repair. Its one_line and heading_line helpers remain byte-identical to the approved writer premise, hashes8b90024f and09590369 respectively. This satisfies the actual dependency edge and unblocks a fresh F351 claim. Compose against this actual shared parser and current writer. Historical parser observations retain their original pins. Initial claim readiness supplied no F351 execution. Actual later Base and first fixed subset evidence is recorded below, with complete feature and final acceptance pending.

Writer source: markdown.rs:639 LINE_BREAK is two spaces plus LF. one_line:645-650 replaces page-break sentinel by space, trims edge whitespace, then turns hard-break sentinel and CRLF/CR/LF into exact <br>. heading_line:657 uses that and protects trailing heading hashes. Heading emitter:374-383 writes that single line, body table collect_cell_text:1745-1771 uses one_line then pipe escaping, chart table escaping:1776-1788 maps its textual line endings to exact <br>. It joins multiple cell paragraphs with spaces as before, not a promise to recover their paragraph structure. Outside heading/cell, ordinary body hard breaks use CommonMark hard-break syntax, not this new raw-HTML permission.

HTML importer html.rs:3872-3874 maps br to InlinePiece::Break, publication at4181-4186 bumps run budget then adds native paragraph.add_line_break. Native line break serializes as w:br of line kind, text extraction contributes LF. A source CRLF/CR/text LF already normalized by writer becomes a line break on import, not original lexical CR spelling. Column/line distinctions and original run boundaries that writer collapses are not reconstructed. Page breaks converted to spaces by writer remain spaces. Code-span line endings remain F337 spaces and literal tag-like text remains text. Adjacent text formatting remains asserted. no new promise of direct formatting on the separately created break run beyond existing HTML importer behavior.

Chart table cells are table context and included. A chart title emitted as ordinary paragraph remains outside this heading/cell-only admission, as does arbitrary raw br in body paragraphs. This is a stated scope boundary, not general br syntax support or an inferred policy for every raw HTML element. No product finding beyond existing registered scope is asserted from an unperformed chart-title round trip.

## Actual parser observations and provenance

Own events.rs compiled using rustc1.97.1, edition2024, against read-only pulldown-cmark rlib from the frozen F343 fix target. no Cargo/source/target mutation. Parent was informed before dependency use and retained it through explicit postguard. Compiler exit0, actual child exit0,21 input cases. All9 pre/post source/dependency hashes match in PREFLIGHT.json/POSTGUARD.json, including parser/transitives and current writer/importer. Root received explicit dependency release. These are parser observations, not F343shipping credit, importer repair or productGREEN.

Exact br under Heading or TableCell is Event::InlineHtml with its own source range, even inside emphasis/link and quoted heading. Two consecutive tags are two events. A standalone br line produces HtmlBlock/Html and remains dropped. Uppercase BR, brslash, brspaceslash, trailing-space and attribute variants also parse as InlineHtml, but parser classification does not grant admission. Escaped and code lookalikes are Text/Code. Image-alt content in a heading can also contain InlineHtml br, so heading ancestry alone is insufficient. events.log retains actual event/source ranges and pulldown-generated HTML for all21. The cmark-gfm reader and Native importer were not executed in this phase.

An initial tool launch specified the not-yet-created private cwd and failed before creating a shell/process or files. Then the directory was created and actual commands ran there. No compile/test outcome is attributed to that failed launch. Command provenance is recorded separately. No retiredF331target dependency used.

## Approach

Shipping changes only existing crates/rdocx/src/html.rs. Keep F344's event ranges, six-tag pairing and diagnostic logic. In project_markdown's existing bounded original event loop, track enclosing Heading/TableCell context and existing image_depth. Admit only Event::InlineHtml whose whole text is byte-identical <br>, with an enclosing actual Heading or TableCell and image_depth==0. Replace that event with Event::HardBreak before the final HTML emission, retaining its source range in F344's existing event tuple. No raw HTML passthrough.

Count original Markdown bytes/events/depth/retained text BEFORE conversion, including the four source tag bytes. HardBreak adds no container nesting and must not change F344's tag-pair stack or create a fabricated container boundary. Track context from real Start(Tag::Heading/TableCell)/End equivalents, including nesting under links/emphasis/quotes. Clear context at the matching exit so a following body paragraph does not inherit permission. Use existing bounded event/depth guard and checked counters, no new AST/carrier/public API/helper abstraction required. Image-depth exclusion prevents a break masquerading as image alternate text/resource location.

Converted HardBreak follows the current pulldown HTML writer and existing HTML importer's br handler, producing native BreakType::Line. Do not manually concatenate raw br strings or add a second HTML parsing route. Every other Html/InlineHtml remains in F344's exact drop/pair policy with original stable diagnostic message and byte range. Only six F344 tags plus this exact scoped br form gain their specific promised semantics. Preserve event/node/retained-text/output/diagnostic/combined-diagnostic caps and final original-byte diagnostic ordering. Link/image source_elements mapping is unchanged. a break creates neither element-location entry nor phantom image resource.

## Public compatibility

Existing from_markdown, from_markdown_with_options, open_markdown and open_markdown_with_local_images signatures/results stay. Python from/open delegates same implementation, no new binding surface. CLI Markdown convert delegates Native import, WASM/rpptx gain no Markdown import. Direct HTML import already admits br and is unchanged. Explicit options None/default/image maps/template paths keep their current semantics. No external fetch or new feature/dependency/module/file.

Intentional behavioral change: exact admitted raw br in heading/cell becomes a line break with zero dropped-HTML diagnostic, rather than dropped bytes/plain joined text plus a diagnostic. Source input is immutable. import does not promise storing Markdown lexical bytes for later verbatim regeneration. Existing output normalization is the contract. Final SemVer union/F321 records actual behavioral repair, no version choice by this draft.

## Consumer map

| Consumer | Actual path and context | Required evidence |
|---|---|---|
| Word Markdown writer | one_line from heading and body/chart table-cell output | Exact emitted lowercase br and independent break-aware expectations, A1/A7 |
| Four Native Markdown import routes | project_markdown, existing HTML import and typed Line break publication | Scoped Heading/TableCell and image-depth admission, A1-A6 |
| Shared F344 parser policy | Existing paired-emphasis, source ranges, diagnostics and original budgets | No tag-stack disruption or charging bypass, A2-A5 |
| Python/CLI | Existing delegated Native import | Final same-input installed binding/CLI rider, no new surface |
| Direct HTML and code/body Markdown | Existing unchanged admission/emission paths | Explicit negative and literal controls, A3 |

## Behavior contracts and evidence

| Contract | Exact boundary | Evidence status |
|---|---|---|
| Accepted form | Whole InlineHtml text equals lowercase br, actual Heading/TableCell, image_depth0 | Actual21 parser cases, current importer fixed proof pending |
| Native result | Existing HardBreak through HTML importer to native Line break | Existing importer source trace, typed/save/reopen assertion pending |
| Other raw HTML | Preserve F344 diagnostics and image/body/block exclusions | Actual event classifications, new context/diagnostic controls pending |
| Limits/atomicity | Charge original bytes/events/text before conversion, retain all final caps | No new resource policy, actual boundary/mutant checks pending |
| Reader agreement | Both pinned readers compare ordered breaks, visible text and owner/marks | Old whitespace-blind judge insufficient, new actual judgments pending |

## Test matrix

| Combination | Decisive rows | Wrong implementation rejected |
|---|---|---|
|0/1/many heading/table breaks and inline marks/link | A1/A2 | Drop breaks, soft-break conversion, broad HTML admission |
| Image alt/code/escaped/body/block variants | A3/A4 | Heading-only predicate or leaked context |
| Original byte ranges, near/at/over budgets and dense breaks | A4/A5 | Converted-range diagnostics or skipped charging |
| Four APIs, writer/import/reexport and both readers | A6/A7/A8 | Native-only or whitespace-blind agreement |

## Acceptance criteria

A1 current Native-authored heading and body/chart-table cell fixtures, zero/one/many internal line breaks, CRLF/CR/LF and SpecialCharacter::CarriageReturn where writer emits br, normal/code runs and code-like literal <br> distinguish source kind. Assert exact current emitted spelling/context BEFORE import, then typed line Break count/kind, paragraph/cell text LF sequence/order and reexport. Do not count whitespace-blind reader equality as a break test. Writer-trimmed leading/trailing whitespace/breaks are not credited as loss caused by importer.
A2 exact <br> inside each heading1..6 and table head/body cell, quote/list-contained heading, delimiter and F344 HTML fallback emphasis, hyperlink label, escaped pipe/entity/multibyte text. Adjacent marks/link identity and break count/order independently asserted. F344's malformed/partial emphasis tag semantics remain unchanged by breaks.
A3 rejected forms BR/brslash/brspaceslash/brspace/attributes/endtag, block Html, ordinary paragraph/list body br, code/escaped literals, image alternate text and href destination. Each keeps its prior text/diagnostic/error policy, no broad case-folding or void-tag sanitizer. A link within admitted context remains eligible but imagealt does not. Following paragraph/cell/heading context is not leaked.
A4 raw HTML diagnostic ranges and stable messages/order before/after admitted break, including multibyte prefix, link/image resource diagnostics, unsupported elements between repeated breaks, no diagnostic for admitted exact tags. Original source byte range accounting remains, not converted HTML byte positions.
A5 all original resource limits: near/at/over input bytes, event nodes, retained text including raw tag bytes, HTML output bytes, published run/DOM limits and combined diagnostics. Dense br does not bypass node/run charging and does not consume paired-tag depth. Malformed Markdown follows parser's existing accepted/text/drop behavior, never claims a general syntax error for CommonMark-valid raw HTML. Malformed HTML/template/resource refusal is atomic with no published partial document or changed template/held handles.
A6 all four Native import routes and same-input options template/images/local-image file plus Python/CLI delegation as integrated rider. No-op source template bytes unchanged, refused related graph/image/id exhaustion maintains existing behavior. F34423cases and its current fourteen-space emphasis contract remain unchanged where applicable, not rerun as an unrelated broad campaign. Current F3377codeguard and4618body expected writer output stay unchanged, reuse authenticated source applicability rather than reexecute solely for a summary.
A7 same actual writer Markdown inputs through pinned pulldown-cmark0.13.6 and cmark-gfm0.29.0.gfm.13/cmarkgfm2025.10.22, tables+strike+rawHTMLkept. Compare semantic heading/cell owner and ordered visible text/break tokens, marks/link roles, not only chars stripped of whitespace. Importer is not an independent oracle. Judge original output and Native-imported/reexported output against explicit source expectations with both readers. Code/escaped br lookalikes stay literal in both. Reexported body newline normalization is judged semantically, not by assuming byte identity.
A8 expected49hash and seven sample writer outputs unchanged, no baseline rerecord. Source importer diff cannot excuse unexplained writer/export delta. Exact intentional imported output delta gets labelled/reviewed. No nativeWord/render/schema-validator or final-source gate inferred from a successful parser observation.

## Test plan

After F344 actualdone and a normal current-Base claim, use one fresh worker and its exclusive target sequentially for authenticated original/fixed source, with explicit cwd/manifest/config. A second Base tree/target is not required for tests-only RED. Use pinned toolchain/offline locked jobs2/stack, background logs. Base compiles test-only assertions and fails typed-break/text/diagnostic assertions on heading/cells, while code/escaped/body/html controls pass. Fixed compiles same assertions and passes. Parent-provided current binaries can only be adopted with exact producer/source/assertion applicability, not a byte-compatible Native rlib assumption.

Add asserting tests to existing regression_test.rs, resource/context tests to html.rs's current unit module. No new tests directory binary. Existing heading/cell writer tests and fx217_markdown_diagnostics_use_original_source_order_and_byte_spans and image_alt source-location controls are relevant local controls. Native line-break save/reopen type assertions compare w:br qualified Line semantics and public text after reopen. File routes use task-unique permitted temp files only.

External judges run once on the final integrated union, retaining all A7 break-aware acceptance. They reuse pinned custody provenance but require fresh version/artifact checks before actual execution. Original F335 judge.py discards whitespace and recognizes emphasis only, so it is NOT sufficient unchanged: augment scratch judgment with explicit ordered break tokens and owner roles using parsed reader HTML, independently expected Native source projection. Count every zero/one/many case and failure. Do not strip br markup as ordinary text or convert every HTML whitespace to a line break. cmark's raw HTML output is a reader interpretation, not importer proof. Native typed Break assertions supply the independent consumer leg.

Meaningful mutants: disablebrconversion. admit anyInlineHtml underheading. recognizeuppercase/slash bynormalization. omitheadingcontext. omittablecontext. omitimage-depth guard. leakcontext afterend. convert toSoftBreak/Text instead ofHardBreak. skiporiginalrawtag retained-text/event accounting. lose diagnostic original byte range/order or create a phantom source_elements entry. Every mutant compiles then fails a named semantic/resource control and restores exact source hash. Source that merely changes irrelevant formatting is not a killed mutant.

Local earned checks are these focused product/regression/resource/context/composition assertions plus scoped fmt/clippy/prose/adapters after actual diff. Unaffected whole binaries/workspace/bindings/native/49hash final risk union belongs to final integrated verification, no repetitive broad campaign. Final qualified gates remain due. No product/fixedGREEN/actualmutation executed in this phase.

## HLD impact

Update docs/hld/10-bindings-spec.md Markdown paragraph under Word chart text export: from/open_markdown accept only exact lowercase inline br emitted in a heading/tablecell, yielding native line break, other raw HTML retains F344 diagnostics. Update import paragraph at2207-2237 with same context/imagealt/resource boundary and unchanged template atomicity. Do not imply all raw br spellings, bodyparagraph/charttitle, imagealt or blockHTML are newly supported. HLD14 scope/dependency remains, no source-file/module addition.

## Risk routing

Parser/grammar/shared semantics: exact event text plus actual container/image context, Native/Python/CLI routes, zero/one/many and malformed/preservation controls. Resource limits: originalsource charging and actual published DOM/run budgets, atomic template refusal. External oracle: pinned two actual readers with break-aware same-input judgment, importer notselforacle. Public behavior: new exact scoped break admission and diagnostic change, final SemVer union. Existing HTML and OOXML serialization path retained, HLD04 preservation and HLD06 childorder apply to typed break save/reopen, no new placement API. No font/layout/unit/performance/newcrate/module/trait/generic/flag/binding feature.

## Implementation checklist

- [ ] F344 independently approved and actualdone, repin actual shared importer/currentwriter and exclusive Base/fix targets after lease.
- [ ] Actual BaseRED/fixedGREEN on heading/tablecell typed breaks, all four APIs, accepted/emphasis/link and rejected/imagealt cases.
- [ ] Original-byte/resource/diagnostic/atomictemplate controls, meaningful compiled mutations and exact restore.
- [ ] Both pinned readers originalwriter/import-reexport with explicitbreak/owner tokens, no whitespace-blind credit.
- [ ] Existing-file tests/HLD10 bounded edits, earned scoped checks, independent contract/microscope until0D0S0N.
- [ ] Final integrated49/sample/binding/native/risk union pending, no rerecord or premature completion.

## Contract closure

Actual21parser cases and nine pre/post identity checks are complete. Writer/source/importer lifecycle is inspected and cited. F344 contract is approved and its formal implementation is running. Actual completed provider and351Base/fix/prototype/mutants/judges/lifecycle remain pending. Exact scoped form/imagealt exclusion recommendation is concrete, no public API addition or silent allbr syntax expansion. No Source authority or template error weakening. Independent closure and INT approval are recorded below. Claim remains blocked on actual F344 completion.

## Open questions

Q1 exactform/context: recommend only byteidenticalInlineHtml br inside actualHeading/TableCell, image_depth0, no aliases/attrs/body/blockHTML. Q2 Native representation: existingHardBreak->HTMLbr->nativeLineBreak, no new output/refusal path. Q3 diagnostics/resources: consumeoriginal source budgets thenconvert, preserveallotherdiagnostics/sourceorder/F344pairing. Q4 providerreadiness: use the independently approved canonical F344 contract, actual integrated genuine LOCALdone required before claim. Q5 judges: break-aware two-reader expectation, no whitespace-blind loss waiver. INT adopts these recommendations after the independent closure recorded below, with no user question or selfapproval.

## Current provider and local-final reconciliation

INT adopts the exact scoped br/context/image-alt/HardBreak/original-budget recommendations under the standing ruling. This is a normal draft revision, not independent closure or Source authorization. The F344 protected priority rule now requires admission of an eligible br to produce no definite dropped-HTML diagnostic, including inside its unresolved segment, while its original raw event bytes/counts and source range remain charged. Conversion neither retires an emphasis opener nor creates a parser container. At an original-event failure, exclude the failing br event exactly as any other failing event, visit no suffix and retain only already definite drops. No independent F351 all-input pass or diagnostic deferral is selected. F344 original/core/priority controls remain applicable unless this exact admitted br changes their input semantics.

Actual native local acceptance includes typed breaks, original-byte/context/resource/template/file/image controls, source-pinned current F344/F337 preservation and meaningful compiled mutations, affected strict scoped checks/HLD10 and independent microscope. Both pinned break-aware external readers, same-input original/import-reexport parity, seven samples/hash49, installed Python/CLI, Word/schema/Source/SemVer/CI/F286/fullverification/review/delivery remain final integrated riders. No criterion or expected character is removed by this execution timing. There is no downstream LOCAL dependency exception requested by F351. It remains draft and cannot be claimed before independent contract approval and actual F344 completion.

## Composed break and unresolved-segment discriminators, Q-S961-INT-103

Independent full contract pass1 report70bbc68a records0defects1smell0nitpicks. INT adopts S1's recommendation and registers its narrow documentation closure as F369. Actual runtime remains F351-owned. The following new local A4/A5 rows are proposed and UNEXECUTED. They supplement every existing row and do not change F344's protected priority rule or numeric limits.

| Row | Concrete input and mandatory premise | Desired result | Wrong implementation |
| --- | --- | --- | --- |
| BRP1 | Heading `# <em>x<br>abcdefghij`, diagnostics0, retained_text9, generous other bounds. Prove actual Heading/InlineHtml/Text events and ranges, admitted raw charges4+1+4 before failing text | Retained-text error at input, no eligible-break drop, live opener unresolved, no HTML/template work | Eligible buffered break classified as a definite raw drop gives diagnostic-limit error |
| BRP2 | BRP1 with an exact closer beyond the failing text event. Prove the identical admitted prefix and first failing event | Same error and admitted visit boundary as BRP1, suffix closer unvisited | Look past the cut to retire or match the opener |
| BRP3 | BRP1 retained_text5 so the original br event itself fails after admitted em and x | Retained-text error, br excluded from conversion/drop, no later event requested | Convert or diagnose the failing current event before its original charge |
| BRP4 | GFM table-cell counterpart containing em/x/br/text, plus its later-closer and cut-on-br partners. Independently qualify actual TableCell events/ranges, cumulative charges and first failure rather than copying heading ordinals | Same admitted-prefix arbitration and exclusion under the actual table container | Heading-only fix, guessed table event counts or container retirement at br |
| BRP5 | Completed em pair enclosing x/br/y in heading and cell with generous original bounds and diagnostics0 | Native line break with correct text/marks and zero candidate drops | Mark all original raw events as definite drops or retire opener at the break |
| BRP6 | Replace br by uppercase/attribute form, and separately place exact br inside image alt, with parser/source-location premises and a later cut | Existing noneligible diagnostic behavior and original source range/charge order | Suppress all buffered raw diagnostics or ignore image-depth exclusion |

Actual implementation first proves these pinned-parser premises. A failed event classification or charge premise is retained and corrected as a fixture premise, never called desired semantic RED. Observe actual original-event visitation in local unit instrumentation if required to distinguish suffix scanning, using only the existing html.rs test/loop locations, no new public API, parser, callback or changed production policy. Record the entered ordinal/range and first failing event before returning, with no full-input preliminary classification credited as early-exit proof. Whole-input bytes remain checked first. Exact instrumentation and restoration are retained for review.

Add a distinct compiled mutant that marks only admitted eligible buffered br events as definite drops during hard-cut arbitration. BRP1/BRP2/BRP4 must reject it with the diagnostic-versus-retained-error discriminator. Keep the completed-pair and noneligible/image-alt controls so a global diagnostic suppression cannot pass. A second targeted variant may process the failing br before its original guard or visit the suffix. Every claimed kill needs actual compiler0, named semantic assertion and exact restoration, not a failed compile or an ordinary missing-break mutant. All existing mutants and A1-A8 remain due. No proposed result or static ordinal is execution credit.

## INT scoped-break design approval

Actual independent fullpass1 report70bbc68a records0defects1smell0nitpicks. S1 is registered as Q103/F369 and the sole plan adds BRP1-BRP6 plus the dedicated cut-arbitration mutant without changing its original137line contract. Actual affectedpass2 reporta9c9083a records0defects0smells0nitpicks, statically closing S1 while preserving every A1-A8, parser premise, mutant and final reader/native obligation. INT read both full reports and authenticates exact reviewed input82a29b77 and unchanged approved F34446fbf475/current writerb639. Approve this scoped contract under the standing ruling. Documentary F369 approval is separate and supplies no runtime result.

No source implementation or actual parser/BRP suffix observation is inferred by approval. Claim still requires actual integrated genuine LOCAL F344 completion, a fresh current Base/exclusive target, normal tests-first semantic RED/GREEN and independent implementation microscope. F344 is now an actually integrated genuine LOCAL completed provider as recorded in Dependency readiness. Preserve all original resource/template/source-location/current-F337 contracts and the exact scoped six-tag/br division. Both break-aware readers, Native import/reexport and every final union rider remain pending. No LOCAL exception, done status, ledger, baseline repin, push or tag is authorized by this design approval.

## INT actual first fix and remaining local batch

INT read complete Base handoveree80547c and fixed1ac7a0168, authenticated all414and401members, all5051actual frozen Base worker inputs and both actual Base/fixed executable pairs. Base compiler0/zero warnings,2positive listings0,4qualified semanticRED and3PASS groups. Fixed1compiler0/zero warnings,2listings0 and SAME7semantic groups0 with unchanged fixtures/assertions/expected values. All12Native import/reopen legs preserve typedLine and LF, six reexports pass, BRP original charges/cut traces/noneligible priority and F344P15/core23 pass. Fixed production is htmlcb1f269d with13added lines and exact inverse to Base tests, reg88ef/writer9cbd/HLD10bc7unchanged. This is actual first repaired subset, not all A1-A8, strict/mutant/microscope, reader or final acceptance.

INT read complete remaining-readiness1 handover2e4aae3a/recipe02739a8d/counterd61b1490 and authenticated all7membersb77bc14c. Adopt one remaining scoped batch with eight proposed existing-module functions: typed completed-pair marks/link lifecycle, Unicode raw diagnostics/source-element maps, original Markdown budgets, separate DOM/publication budgets, four actual routes/options/images/files/template atomicity, current Native normalized breaks/code, genuine chart-table/scoped title controls, and public combined diagnostics/original-event priority. Every actual parser/charge/DOM/typed/image/chart/owner premise precedes its desired assertion. Preserve failed premises as failures, not modified expectations or inferred GREEN. All full14reader/Native parity/binding/sample/hash49/Word/schema/Source/CI/SemVer/F286 and final union obligations remain pending.

For literal checked-counter conformance adopt ONLY two checked assignments at the current post-original-guard context match, reusing existing nesting-overflow and unbalanced-nesting errors. The proved invariant already bounds context by successfully checked global depth and balanced pulldown events, so no new reachable panic or failure-priority change was found. Keep original guards first, every source charge, image/parent/opening/segment operation and exact br eligibility unchanged. Do not modify the existing F344 image counter. Re-execute SAME7fixed functions with the new eight and named fx217byte-order/phantom and F344DOM controls in the one actual remaining artifact batch. No new counter error string, quota, parser seam or unsupported custom iterator.

Native observations compare every content character including whitespace, exact typedLine order, adjacent text marks and actual link targets. They do not impose direct formatting/link membership on the separately generated break run. ChartData has no title field, so any optional title negative uses a genuine existing chart package and qualified existing title ingress with an actual admission premise. Code/CR/page/column expectations follow the actual current writer and declared normalization, without filtering characters, changing VT policy or widening raw-body/chart-title admission. Four routes preserve real PNG/local-path/UTF8/unsafe-path behavior and source-template/held state, with exact owned-file cleanup only. No external fetch or new API.

Limits are independently qualified near/at/over input, original events/text/depth, generated HTML, preflight versus isolated real DOM, runs/blocks/table rows/columns/cells and public combined diagnostics. Input/output share a byte field, so use the independently padded input fixture rather than claiming an expanding13byte source passes a13byte output cap. Qualify actual DOM topology and real unresolved-image producer before cap credit. Default10000combined cap can be reached without a new seam. Original failing events stay excluded and suffix unvisited. Preserve original template atomicity and actual resource first errors, without new allowance or synthetic authority.

A separate normal Source grant may add only these tests in existing html.rs/regression entrypoint, the two conformance assignments and the listed HLD10paragraphs. Preserve all old non-F351 production/test bodies and every existing F351 literal/assertion/vector. Mechanical formatting may affect OWN F351syntax only, with exact semantic/token and formatting-aware inverse proof, never unrelated code or fixture contents. Synchronize this exact canonical approved plan to the worker and record its instruction/plan ACK without resetting original claim Base3d055915. Update actual5051/358catalogs honestly. HLD10describes exactly scopedHeading/TableCell image-excluded br to existingLine, with original F344stack/cut/source/budget/template behavior, no new grammar or API.

Before Cargo freeze and return Source. Use one explicit scoped cargo check for the affected lib/reg targets first, then only if it succeeds one batched test no-run build and positively listed independent selected runtime groups on the same exclusive target. Check metadata is not a runnable artifact. Preserve each actual check/build/artifact/semantic/wait/source outcome independently. Any compile/setup/premise/unexpected semantic failure stops dependent credit and returns before Source repair. No automatically launched mutants, strict gate, behavior commit, prepare or next Source phase follows. Meaningful mutation map remains due, especially the source-range-qualified buffered-eligible-br definite-drop variant at hard cut, distinct from normal omission. Preserve all survivors and rebuild restored current shipping Source before eventual independent microscope.
