# F-X305, Render and export pages in parallel behind a feature

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Canonical design approved by Root after the independent whole-stage review and affected successor review. Delivery remains pending and unclaimed. No source edit or execution follows. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

The inspected PDF content/compression and raster page loops are sequential at oxml-pdf/src/writer.rs846 and raster.rs123/139. PowerPoint layout_presentation lowers slides with one mutable FontManager. Parallelizing that layout would contradict the registered sequential-layout boundary. No render scaling or peak-memory benefit is measured. Ordered collection alone does not preserve object numbering, first error, callbacks or resource use.

## Spec reference

- docs/hld/08-rendering-spec.md, The PDF backend and The rasteriser.
- docs/hld/15-build-and-toolchain.md, Feature flags and Deterministic rendering.
- docs/hld/12-testing-strategy.md, hash and bounded rendering/resource rules.
- Existing oxml_pdf public checked render/raster APIs and rpptx_render layout entrypoints.

## Approach

Add an additive `parallel` Cargo feature, default-off in neutral libraries. Propagate it through rdocx/rpptx and the existing CLI/Python manifests as the explicit named consumers. Proposed named opt-in CLI/wheel recipes enable it, with the exact feature list in their producer receipts. Q-S961-09 approves explicit opt-in recipes and retains standard distribution defaults. wasm32 always takes the sequential route even if transitive feature unification enables the name. No Python keyword, environment tuning knob or new module is added.

Keep all layout, pagination, font discovery/resolution, field evaluation and PowerPoint slide lowering sequential. After the existing validation and deterministic resource planning, parallelize pure independent jobs: page content creation/deflate, per-font subset preparation, qualified image decode/encode and raster page encode. Each stage stays in its existing writer/raster owner. Use a bounded scoped worker window of at most two jobs, capped by available host parallelism, with stable source-index result slots. Unsupported pure-job domains use the complete ordinary sequential implementation without a new refusal. The resource contract is max2 active jobs, max1 later pending result, unchanged existing request limits, actual workspace accounting and qualified final memory, without a new portable per-job heap ceiling. Preserve real existing per-image/page and request limits, and account actual two-job temporary capacity explicitly in final memory qualification.

Allocate PDF object IDs, font/image resource identities and output order on the calling thread exactly as before. Workers never share the Pdf writer, mutable FontManager, Source operation, decoder state, mutable document or Python object. Collect results in input order and publish only after the existing stage succeeds. Choose the earliest existing sequential outcome through its original serial consumer/publication frontier, not first thread completion or computation alone. Use fallible scoped thread creation and take the complete sequential path if a worker cannot be created before its job starts. After joining owned work, select outcomes by original job order. Resume a later panic payload only after every earlier computation AND original serial consumer frontier succeeded, join before resuming any earlier panic. Ordinary input errors retain their exact existing checked render channel and publish no file. Unchecked Option/Vec wrappers retain their current behavior. No successful later job may mask an earlier failure.

`render_pages` preserves caller page order and rejects duplicate page indices during its existing request validation. Combined TIFF/container encoding remains sequential. `render_all_pages` preserves its current filter_map omissions and page ordering. Feature-on and feature-off output must match. F306 owns PDF resource changes separately. The proposed two-job bound remains subject to the actual memory proof.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| PDF | render_to_pdf_checked(&LayoutResult)->Result<Vec<u8>,PdfError>, with_options | Sequential validate/plan/allocate/write, pure jobs only | Complete layout, feature on/off, path atomic export |
| Raster | render_pages(&LayoutResult,&[usize],RasterOptions)->Result<RasterOutput,RasterError> | Validate first, ordered selected pages/duplicates, sequential final container | PNG/JPEG/TIFF, page errors |
| Legacy wrappers | render_page_to_png->Option<Vec<u8>>, render_all_pages->Vec<Vec<u8>> | Existing omission semantics | zero/one/many and invalid pages |
| Named public clients | Word/PPT Native exports, CLIs render, installed Python to_pdf/render_pages | Actual feature recipe and detached native operation, no Python worker callbacks | Fresh/held complete layout, same bytes |
| Layout | Word Engine and PPT layout_presentation* | Sequential unchanged | Font/field/note/reflow controls |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Feature | Default-off library, explicit CLI/wheel enable, wasm sequential | Cargo feature propagation in existing manifests | A305-1/5 |
| Determinism | All output bytes, first errors and pages identical on/off | writer.rs506/846, raster.rs133 | A305-2/3 |
| Resource | At most two active pure jobs, bounded in-flight results, existing validation before work | Existing raster limits and neutral output owners | A305-4 |
| Unsupported | Callback/mutable/source-sensitive stages remain sequential | Native and binding callers | A305-5 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A305-1 | 0/1/many independent completed pages/fonts/images | Actual worker activation for multi-job input, same full outputs | PDF/raster plus CLI/Python | fx305_real_jobs_activate_after_layout | Both-feature ordinary build/installed union |
| A305-2 | Same deterministic layout on/off, out-of-order task completion | Exact bytes, IDs/resources/page order including duplicates | All exporters | fx305_parallel_order_is_serial_order | All49hashes/7pixels/corpus |
| A305-3 | Earlier malformed font/image and later different error | Exact old earliest error, no partial path | Checked exporters/CLIs | fx305_error_index_and_atomic_output | Applicable image/font/native corpus |
| A305-4 | Slow early job, many later large jobs | In-flight count<=2, accounted temporary bytes, no unbounded collection | Neutral scheduler stages | fx305_bounded_jobs_and_pending_results | Calibrated F286 memory plus final scaling |
| A305-5 | wasm feature-unified, caller fonts, Python callbacks/held result | Sequential wasm, no unsafe sharing or alias mutation | Both families/bindings | fx305_feature_target_and_held | WASM, no-default, concurrency/typing |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Race order | Two pages complete in reverse order | Serial bytes/error order | Ordered collect after nondeterministic resource IDs |
| Refusal | Font0 invalid, image1 invalid | Same old first cause | First-completed error wins |
| Retention | Many pages, one blocked task | Only bounded pending work and identical held layout | Whole-document parallel intermediates retained |
| Selection | [2,0] then [2,0,2] and empty page list | Caller order for valid selection, duplicate and empty refusal before encoding | Sorting requests or accepting duplicates |
| Target | Feature on host and wasm, on/off default recipes | No native thread dependency on wasm | Broken transitive feature unification |

## Rejected alternatives

- Parallel layout/slide lowering shares mutable semantic state and is excluded.
- Rayon/global pools or unbounded spawn are unnecessary for a two-job initial implementation.
- Reordering object allocation or reducing error reporting is not output-neutral.
- Layout assertions alone cannot prove raster/PDF identity.

## Test plan

**Test gate, verbatim**: regression with the hash harness unchanged and the feature on and off.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Count/regression | Existing writer/raster modules and F305 controls | Actual old serial max-active1 after semantic success versus fixed parallel activation, no clock threshold |
| Local | Public | Existing Native/Python/CLI carriers on/off | Same bytes/refusal/held behavior |
| Final | Deterministic oracle/risk | Full integrated on/off hash49/pixel7 and affected image/font corpus | Exact structural bytes plus unchanged visible output |
| Final | Consolidated performance/memory | Authenticated on/off optimized artifacts and bounded multi-page cohort | All raw samples, real work/peak capacities, no guessed speedup |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/08-rendering-spec.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/15-build-and-toolchain.md

## Risk routing

Layout/shaping, new feature/default, public bindings, shared-consumer, bounded-resource and WASM rows apply. Explicit existing consumers are both CLIs and both wheels. Final on/off all output/error checks, archive/package metadata and wasm/no-default builds required. Own-state work counters do not satisfy actual parallel memory or numerical criteria.

Any new retained cache or work owner must be reconciled with the existing F286 ordinary/private equivalence, omission, calibration/history and capacity accounting before implementation of that representation. It is not renamed mandatory, omitted from census or granted Source credit by this draft. Transient parallel work must be released at public return. Root owns any necessary closed F286 composition amendment, preserving every failed receipt and the user-required repair-before-close decision.

## Hash harness

All49 keys and7 pixels must be byte-identical with feature on/off and versus the integrated predecessor, after separately attributed F306/F307 deltas. No baseline update is permitted merely for scheduling. F306 resource numbering is applied before comparing F305 on/off.

## Implementation checklist

- [x] Root reconciled the selected source contract and answered design decisions. Actual implementation and final qualification are still pending.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim. Claimed at 7d950f5a with no shared active source file.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair. Predecessor off GREEN and on activation RED.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately. Recorded in `../reviews/F-X305-scoped-verification.md`.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope. Pass 3 clean.
- [x] Adopt accurate feature-local metadata, pass affected cheap checks and validate the actual scoped final-acceptance handoff against source Head `dc822d4510c46b989e3c02382c552595ce79acf0`.
- [ ] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-09 | F305 A1/A4/A5, named standard CLI/wheel consumers | Recommend library-default off and wasm sequential. Provide explicit parallel CLI/wheel recipes first. Enabling the standard distributed recipes requires the bounded-memory and deterministic/error evidence, without adding a runtime environment switch | Approved by the user in the consolidated answer. Technical closure remains required. |

Q-S961-09 decision. Keep library defaults off and WASM sequential. Provide explicit opt-in CLI and wheel recipes. Standard distribution enablement remains outside this approval.

The proposed local CLI recipe selects exactly one of `rdocx-cli` or
`rpptx-cli` with `cargo build --release --locked --package <package>
--target <target> --features parallel`. Keep each package's existing default
feature policy. The current musl CLI route additionally uses
`--no-default-features`. Its opt-in counterpart explicitly enables
`parallel` while retaining that switch. Freeze the target and the complete
feature graph for each ordinary and opt-in artifact.

For local wheel production, use the selected existing binding directory
and its existing Python interpreter with the pinned maturin producer.
The opt-in build explicitly enables both `extension-module` and
`parallel`. The ordinary build keeps the existing pyproject feature list.
Record effective Cargo features and wheel identity before installing into
separate comparison environments. The Word and PPT cdylibs keep their
existing module names and ABI policies. Review the exact target-specific
invocations and feature propagation before approving the plan.

For the two-job window, worker creation failure must happen before any
job in that window starts if the implementation replays the window
sequentially. A start gate, if used, must release or cancel every owned
worker and join it on failure. Review exact error and panic precedence
when an earlier job fails and a later worker panics. The final observable
outcome must match the earlier sequential outcome.

The raster validator at `oxml-pdf/src/raster.rs:175` orders failures as
invalid DPI, empty page selection, invalid JPEG quality, then the first
out-of-range or duplicate index in caller order. Run it once before
starting any selected-page job. PNG and JPEG jobs can use the actual
`render_selected_pixmap` and their existing encoders. TIFF keeps its
existing encoder and sequential page loop. The single-page Option wrapper
and all-pages filter_map retain their existing invalid-page and omission
behavior.

## Selected whole-stage implementation contract

Root selects the complete ordered two-job contract in
`.claude/scratch/S96.1-design-inputs/f-x305/whole-stage-contract-2`,
REPORT SHA256
`6ef9982303a4e13386bee5f071db628b0c2643624400e0750db8f16d8b8cf991`.
Original independent review1 found D305-W1, the actual mutable FontUsage loan.
Affected review2 `../reviews/F-X305-whole-stage-contract-pass-2.md` closes it
with zero defects, smells and nits. The original failed review and packet are
preserved. The unchanged broader review scope is inherited under exact delta
and source authentication, not presented as a repeated full review.

This selection supersedes earlier selected fixed-deflate/fixed-JPEG sink and
JPEG-only/source-derived portable heap-allowance wording. Those authenticated
studies and actual failed/corrected reviews remain evidence of unchosen
alternatives. Do not implement their extra kernels. No original promised stage,
request limit, numerical or memory gate is dropped. The following exact existing
callees, concrete loans, ordered consumer frontiers, finite eligible domains and
real transient ledger are the whole selected contract. Their author proposal
wording is selected by this paragraph. Actual typechecking and qualification
remain implementation evidence.

## Resource contract and disposition of earlier studies

The resource promise is at most two active pure jobs, bounded pending results, unchanged existing request/input limits, explicit real transient ownership/capacity accounting and actual qualified memory evidence. It is not a new portable mathematical per-job heap ceiling. No new document/font/image/page threshold, quota or refusal is added. All ordinary arithmetic, allocation, decoder/subsetter/request checks remain at their real operation position. A failed optional host/thread/domain qualification runs the full old sequential path. Actual memory qualification still gates feature qualification/completion before any standard distribution enablement.

The earlier fixed-deflate, fixed-JPEG-output, static-font-output and FilledRect preallocation packets remain preserved source studies. They are NOT required implementation kernels in this successor. In particular do not write a new codec/sink, change default compression/filter settings, impose a simple-glyph-only subset policy or serially prerender content solely to fit an invented storage allowance. Source-derived output formulas may help instrumentation, but output length is not total live capacity or RSS. Root must explicitly reconcile the current canonical fixed-kernel and stage-size wording with this successor. No earlier failed evidence is relabelled.

## Common exact window and outcome rule

Use the existing concrete font/writer/raster owners, no new public API, trait, generic scheduler, module, global pool or retained cache. The same concrete two-job algorithm may be written in these existing stage functions. Worker owns only its own workspace and borrows immutable already laid-out inputs, except each font-preparation job takes its OWN exclusive FontUsage value loan from the existing usage BTreeMap. That loan is neither shared nor cloned. It cannot touch a FontManager, document, Python object, Source operation, mutable PDF/ZIP writer or mutable shared registry. Future compilation must establish the actual borrowed/captured types are Send/Sync without unsafe claims or copied shadow models.

For a qualified pair create ONLY the later job with fallible scoped thread creation, requested stack2MiB. Before creation neither job has executed. On creation failure run the original pair sequentially. On success run the earlier job on the caller, capture any unwind, join the worker exactly once, then choose outcomes in old source order. No second worker and no next pair may begin while a current result is pending. A last unpaired job runs on the caller. Host parallelism unavailable or at most1, feature off and all wasm32 builds take the original complete sequential path. Do not spawn nested font/image/compression windows inside an active window.

The earlier operation's frontier includes its ORIGINAL serial consumer after compute, not just the worker result. An earlier ordinary error wins over every later error/panic. An earlier panic is resumed only after owned join. A later panic is resumed only after all earlier computation AND original consumer/publication frontiers succeeded and the old program would actually reach that later job. An earlier skipped Option is normal progress, not an error. On an earlier failure, drop the later owned result without publication or later work. This requires guarding the earlier serial consumer as well as its compute when joining a speculative worker. Do not eagerly raise later missing-font errors, writer allocation panics or postcompute checks.

Actual allocation failure retains its current panic/abort channel. Thread scheduling is not a portable allocator/OOM equivalence promise. No custom allocator, global panic-hook manipulation or new error conversion is selected. The complete ordinary user-input error/panic-selection controls and final memory criterion remain mandatory. No result is externally published until the existing exporter/path boundary says it is.

## Full stage map

| Stage and actual owner | Concrete unchanged job | Serial state and original frontier |
|---|---|---|
| Per-font subset preparation, font.rs403 | Actual missing-font lookup then complete prepare_font429 with its disjoint &mut FontUsage and last matching FontData | Usage collection and lookup HashMap remain before jobs. Traverse used FontIds in the current BTree order. Insert each successful PreparedFont in the same order before selecting next result. All preparation finishes before PDF allocation. |
| PDF font stream deflate, writer.rs782/789 | Existing compress_to_vec_zlib(input,6) for actual prepared subset and CMap | Pair these TWO streams of one font after its original dictionary/descriptor work. Consume subset stream at its old point before selecting CMap outcome. Continue the existing font traversal and object order afterward. No second font prelude runs early. |
| Qualified image decode, writer.rs524 and image.rs62 | Complete existing decode_image on the actual borrowed encoded data/MIME | Actual occurrence/skip indices and XObject/mask allocation remain on caller. Each successful Option is inserted into image_entries/image_map only at its old source position. Unknown domain uses old walk/decode. |
| PDF pixel/mask deflate, writer.rs810/824 | Exact old level6 compression of actual RGB/gray data and, when present, actual alpha | JPEG pass-through unchanged. Pair color and alpha of ONE entry only. Publish the earlier color XObject and all its old fields before selecting later mask result. No mask job when no actual mask is required. |
| PDF page content construction plus deflate, writer.rs846/1171 | COMPLETE build_page_content with the same PageContentResources, then old level6 compression | All references, image/font maps, alpha/gradient/tag resources allocated in old order first. Only caller writes Pdf. Consume content stream, page dictionary, resources and annotation-reference work through old page_dict.finish before selecting next page outcome. |
| PNG raster output, raster.rs143 | COMPLETE existing render_selected_pixmap, then pixmap.encode_png and same EncodeFailed mapping | validate_request once first. Preserve requested order, dimensions, background and checked-error frontier. Worker performs real rendering/encoding, not an empty job over a serially created PNG. |
| JPEG raster output, raster.rs160/218 | COMPLETE existing render_selected_pixmap, then unchanged encode_jpeg with actual requested quality | Same validation and caller order. Preserve u16 dimension checks, opaque_rgb, default encoder tables/sampling and error mapping. No fixed sink or quality90-only restriction. |
| Legacy PNG wrappers, raster.rs123/133 | Exact old per-page pixmap+PNG Option operation | Single-page remains one caller job. All-pages retains filter_map skip order. Later results never shift source page selection. |
| TIFF/container output | Existing entire old encode_tiff230 | Remains sequential as required. No parallel mutable TiffEncoder. |

All listed promised stages are retained. This is not a compression-only implementation masquerading as parallel construction/subsetting/PNG. Actual font/image/page job activation must be demonstrated independently. Layout, pagination, shaping, field evaluation, discovery/resolution and PPT slide lowering remain sequential before these jobs.

## Font and writer details

`crates/oxml-pdf/src/font.rs:403` builds usage, then actual last-FontData-by-ID HashMap, then walks used FontIds in BTree order. Keep that duplicate selection and each job's actual lookup. No batch preselection of missing-font errors. prepare_font invokes instanced_face, real requested variations, subsetter subset/subset_with_variations, exact ToUnicode mapping, compute_glyph_widths and existing clones. Static, variable, composite/TTC and current error cases remain on their actual functions. No new per-font acceptance rule or cached font model supplies missing proof. The ACTUAL unchanged callable is `prepare_font(&FontData, &mut FontUsage)->Option<PreparedFont>` at font.rs427. Obtain at most two distinct value loans from the existing BTreeMap.iter_mut traversal, preserving their BTree ID order. Each job receives its own exclusive value loan. The later loan is reborrowed into the later scoped worker capture, it is not copied, put behind a Mutex, converted to shared mutation, cloned as FontUsage or held past its join. The earlier job uses only the distinct earlier mutable value loan on the caller. Actual input source and both usage values remain alive throughout the scoped pair. Do not advance the iterator while those loans are in flight.

Keep the original references available outside the scoped creation attempt through bounded reborrows. If thread creation fails, neither prepare body ran. Return a decline from that scope, end its capture/reborrow lifetimes, THEN execute the same two real jobs sequentially on the original disjoint loans. Do not attempt to recover a moved closure or reborrow its live scoped loan inside the failure branch. On success capture both actual outcomes and join, end the scope and both job loans, then perform the existing earlier PreparedFont insertion before selecting/publishing the later outcome. Advance the usage iterator only after this ordered consumption. A later panic remains captured until earlier insertion succeeds. Actual scoped lifetime/creation-failure compilation is implementation evidence still due, not a claimed typecheck. No public signature, ownership representation, unsafe alias or new synchronization primitive is introduced.

`writer.rs:505` allocates font references by current layout.fonts order, not the font-preparation BTree order. Preserve both distinct orders. Image references are allocated only after actual successful decode, including alpha masks, so a failed decode consumes no IDs. Alpha/gradient/outline/tagged metadata retain their current serial planners and later writer order. Workers see immutable prepared resources and create separate Content/EmitState. They never allocate Ref IDs or write Pdf objects.

The page job's real Content::new, operators and finish().to_vec remain unchanged. This keeps its ordinary buffer growth and real finishing copy. The old later stream/page/resource/annotation work at writer.rs865-966 belongs to the earlier page's outcome frontier. Ordered collection which raises page1's panic before completing page0's dictionary/resources is incorrect even when PDF object IDs were allocated serially.

Font deflate pairs within one font, not across a later font whose original instanced-face/descriptor branch has not executed. Likewise color/mask deflate pairs within the actual one non-JPEG image. These concrete pair choices avoid moving mutable writer prelude work or conditional job existence across the original frontier. The old miniz version, level6 flags and byte sequence remain exact. F308 dependency changes require affected requalification rather than relabelling old compression proof.

## Real decoder qualification without a new parser policy

The initial PDF decode scheduling domain is actual sniffed JPEG or PNG. Call the full real decode_image in each job. Invalid members retain the same None/skip. MIME fallback, EMF/WMF and unknown types remain on their complete old sequential path. This is scheduling eligibility only, not a new image admission/refusal, compressed-size or dimension limit.

The current public `oxml_layout::walk` at output.rs483 does NOT tie callback references to the input lifetime. Do not collect escaped borrowed callback values into a pending job Vec, clone every encoded payload just to escape the callback or change that public walk signature. A concrete initial no-extra-payload-copy route is a direct page.elements slice traversal ONLY when that page contains neither Group nor MarkedContent and every actual image occurrence to be paired is sniffed PNG/JPEG. Its real leaf sequence equals walk's identity-transformed direct-leaf order. Preserve writer's specific empty Text skip and elem_idx updates before assigning page/element keys. Empty images retain their old skip. Keep fixed bounded lookahead indices/references for at most a pair, not a whole-deck job inventory. Flush any pending job before an unqualified boundary. A nested/unknown page takes its whole old walker route. This gives a genuine nonempty two-image domain without a new API or representation. It does not claim all imported image occurrences are parallel.

For raster pages the full existing job may use the page and immutable FontData slice directly. Initial parallel eligibility can exclude pages containing EMF/WMF, unknown/MIME-fallback images or a future unsupported enum variant. Recognized PNG/JPEG images still call actual render_image1200, real decode and, for JPEG pixels, the existing zune decoder. Groups/paths/effects remain the same local raster functions if their source/capture audit establishes purely local owned workspace. Until that exact implementation inventory is closed, use the substantive direct FilledRect/Line/Text/MultilingualText/PNG-JPEG domain, with Group/MarkedContent/unknown fallback. No page is refused for missing this optional domain. Existing behavior of malformed glyph data, images, dimensions and geometry remains inside the real job.

This finite qualification is based on actual immutability/callables, not a speculative portable heap formula. Retain every original Source, Field and resource check in the layout/native/binding stage before handing off the completed layout. No decoder path is renamed pure merely to gain scheduling. Any actual global/caller-state dependency found during implementation stays sequential until a source contract closes it.

## Actual two-job workspace and drop ledger

The ledger distinguishes immutable borrowed input owners, each active job's owned workspace, later completed result, the old final output and extra scheduler metadata. No fixed State size, allocator header or RSS is invented. Record source-defined capacities at meaningful actual allocation/ownership points during qualified implementation controls, and account transitive opaque allocations in the mandatory final memory experiment.

| Real stage | Storage requiring accounting |
|---|---|
| Font preparation | Existing FontUsage/map/string capacities, subsetter remapper clone, parsed table/closure/Cow/table Vecs, actual generated glyph/loca/name/post buffers, final subset, ToUnicode main/mapping buffers and finish copy, widths, cloned FontData family/variations/remapper. Raw font Arc edge is not a second payload. Completed later PreparedFont stays live until ordered insert/drop. |
| PDF construction/deflate | Each Content backing/finish copy, EmitState and any glyph/path/operator scratch, uncompressed content, actual compressor state/output, later result, old Pdf backing and preallocated reference/resource registries. Same-font subset/CMap or same-image RGB/alpha inputs remain borrowed, compressed outputs owned. Do not count raw source bytes as reclaimed while still held. |
| Image decode | Encoded input borrowed. JPEG result data copy, PNG IDAT/palette/alpha/decompressed/unfiltered/pass-row/output buffers, decoded data/alpha and any decoder state. Later successful decoded entry is held before insertion. Original image_entries accumulation remains a real old owner, not scheduler-only memory. |
| PNG raster | Per-job pixmap, render path/mask/layer/glyph/image workspaces, demultiplied pixmap copy, two PNG rows, flate2 staging and selected backend state, INTERNAL complete zlib Vec plus final PNG Vec. Backend remains actual old feature graph. Fixed outer storage never bounds the hidden internal buffer. |
| JPEG raster | Pixmap and render scratch, opaque RGB, real jpeg_encoder row/component/Huffman/output workspace, returned Vec. No sink/subsampling/quality change. |
| Scheduler | Requested2MiB worker stack, actual job capture/result/JoinHandle and unwind storage, plus platform allocator/OS stack metadata observed separately. One caller plus one worker. No unbounded pending queue or second active window. |

Drop worker scratch and speculative later results on failure after join. Do not return before join, cache workspaces across calls or retain a result from one pair while starting the next pair. Moving completed earlier results into the original final output is normal old output retention, not hidden pending work. Account the full growing final output separately from the max-one pending later result. Existing archive/cache32MiB and any64MiB/input/request bounds elsewhere are untouched. The two-job rule does not turn those into per-job allowances or permit a larger default budget.

## Concrete local semantic and work controls

Use the existing font.rs, writer.rs and raster.rs tests, plus existing Native/Python/CLI carriers. No new test binary/module/corpus. The following distinct real jobs are required, with complete functional/byte assertions BEFORE actual activation/work predicates:

- Two real font IDs in a deterministic text layout, ordinary and variable/compound neighbor cases, exact subset/CMap/widths/full PDF output. Duplicate FontId retains last selection. Earlier failed preparation versus later different failure/panic retains old checked and empty-Vec legacy channels. Count actual completed prepare_font/subsetter work, not a function-entry token.
- Same-font subset+CMap deflate and non-JPEG RGB+alpha compression, exact bytes and operator/resources before max2/completed-job assertions. A later compression panic cannot precede the earlier stream consumer. JPEG pass-through remains pass-through.
- Two nonempty real pages with direct content, plus tags/gradients/nested fallback controls, exact full PDF including object/resource/annotation order. Inject a later compute panic and earlier postcompute serial-consumer panic to detect the whole-frontier error. Public output stays unreturned on failure.
- Two distinct real PNG/JPEG occurrences in one direct page, actual failed sniffed PNG beside a valid image, nested/EMF/unknown fallback. Correct image leaf indices, skips, XObject/mask allocation and complete bytes precede observed decode activation. No escape from walk or encoded payload clone is needed for the direct positive.
- PNG and JPEG render_pages on two nonempty actual pages at existing ordinary test dimensions/quality, reverse caller order, alpha modes, invalid DPI/empty/duplicate/out-of-range order, failed earlier encoding versus later panic, thread-create failure and zero/one jobs. Entire unchanged renderer and encoder must run as jobs. Old render_all filter_map omissions remain a distinct control. TIFF is sequential.
- One stalled earlier job with many later inputs proves max2 active and max1 later pending, no scheduling the rest. Observe real capacities/results/drop edges rather than a guessed observed maximum. A test-only synchronization hook must not introduce a shipping callback or change user error policy. No count control is a timing/RSS pass.

Preserve standard default-off neutral feature, explicit opt-in CLI/wheel recipes, wasm sequential and existing public API/default exports. F305 has no authority to change F306 resources, F307 container policy or F308 compression/allocator/dependency selection. Actual source/config/feature/artifact/route/child receipts, on/off49hash+7pixel, installed/CLI/concurrency/typing, no-default/WASM, schema/archive/Native/font/image corpus, F286 all-mode/omission/history/calibration and consolidated elapsed/RSS gates remain. Root owns final qualifying runs. This proposal is ready for bounded independent source-contract review, not execution.

Whole A305-1 through A305-5 design is approved. No formal edge, private
retained cache, extra LOCAL provider gate or standard distribution enablement
is introduced. Every actual scoped check, meaningful predecessor semantic/work
control, independent implementation microscope and original final union rider
remains pending. Consolidated elapsed and RSS qualification follow composition.

## INT engineering clarification, flat-page content pairing

On 2026-11-12 Claude INT resolved an implementation fact found during the
first local GREEN. Page content construction recurses through nested groups
and the approved worker uses a 2 MiB stack, so a caller-built layout with
extreme nesting could overflow on the worker where the caller would render.
The parallel feature must never turn an input that renders sequentially into
an abort. The content construction plus compression window therefore pairs
only pages whose top-level content has no group or marked-content container,
since content emission recurses through both, mirroring the raster rule. Such
pages stay sequential on the caller. Tagged pages wrapped in marked content
therefore build on the caller. The 2 MiB bound, ordering, error and output
contracts are unchanged. This narrows activation only and changes no output.
