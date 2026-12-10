# F-X306, Dedup PDF images and renumber fonts for a reusable deterministic engine

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X300

Canonical design approved by Root after the actual whole-contract and affected successor reviews and semantic closure. Delivery remains pending and unclaimed. No source edit or execution follows. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

Deterministic Word layout caches a completed Arc and creates a fresh engine only on an invalidated cache miss, not every call (document.rs27874-27892). PDF font objects allocate in layout.fonts order, while names use FontId. Engine already conditionally canonicalizes result-local fonts at6234/8013. Images still allocate one XObject per placement at writer.rs525. JPEG DctDecode pass-through already exists at799. That refuted subproposal is retired, not F306 as a whole.

## Spec reference

- docs/hld/08-rendering-spec.md, The PDF backend and result font identity.
- docs/hld/15-build-and-toolchain.md, Deterministic rendering.
- docs/hld/12-testing-strategy.md, The hash harness.
- F300 exact immutable font/database/cache proposal and F301 media representation boundary.
- F284 F306 disposition and current writer.rs/image.rs facts.

## Approach

Use three explicit stages in this one story. First name PDF fonts densely from the actual layout.fonts order through a private FontId-to-resource-name map in writer.rs. Resource objects, Tf operators and page resources must use that map consistently. Layout FontIds remain references into that layout's FontData, not raw PDF names. Retain actual prepare_fonts source selection/error order before output, including last duplicate source and unused-invalid behavior. Do not add eager validation ahead of the old preparation.

Second retain one private deterministic Engine per Word document across edits, distinct from normal/system/caller-font engines. Keep the existing completed result cache and return its exact Arc on an unchanged hit. Reuse the existing canonicalize_layout_fonts helper at publication to ensure current result-local font IDs/order are independent of prior resolutions, with the existing full loaded-order reversal guard retained as already-correct behavior. The additional exact final result-font-map guard qualifies reuse of old published pages after actual current replay and remapping. Do not rewrite retained internal cache font IDs or mutate held PageFrame Arcs. Use Arc::make_mut for result publication. Preserve F290 permission/configuration, caller/embedded font roster, diagnostics, fields/note/restart, complete source and invalidation rules. Tracked views and nonempty caller fonts remain their existing separate routes. Clone/drop/transfer behavior must explicitly exclude cross-policy or incompatible deterministic state. Final cold versus warm-history outputs must agree before engine reuse is accepted.

Third dedup PDF images by exact actual encoded bytes plus authoritative MIME/decode/color/alpha interpretation. A digest may bucket candidates, but exact byte equality resolves collisions. Do not dedup by relationship ID, dimensions or a lossy MediaId alone. Allocate the first occurrence's XObject/SMask once, map every placement to it, and preserve placement transforms/order and decode-invalid omission behavior. PNG IDAT reuse is limited to fully qualified noninterlaced8-bit grayscale/RGB without alpha/palette/transparency/unknown transformations, actual validated zlib/image stream and exact predictor semantics. All other PNG/format cases use existing decode/encode, not a new rejection. JPEG already passes through and only dedup changes its object multiplicity.

F301 may improve private storage but no public Vec-to-Arc change is needed here. All retained engines/media/job buffers count in F286 ordinary/private footprints/history. No CPU/RSS benefit, public-layout ID stability or unchanged first-error claim is inferred without the named controls.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| PDF resources | render_to_pdf_checked/with_options and writer FontId map | Dense current layout order, one consistent map | Arbitrary FontIds, holes, subsets and repeated exports |
| Word engine | cached_deterministic_layout, layout_deterministic*, to_pdf_deterministic* | Per-document deterministic engine and completed Arc, same current input checks | Read, edit, held result, clone, drop, return to original |
| Result IDs | Engine canonicalize_layout_fonts6239/8013 | Current publication remap, original cache IDs untouched | A/B to B/A with both fonts still used |
| Images | image::decode_image plus PDF image map | First exact media identity, alpha/colorspace and collision-safe equality | Same media/different IDs, different bytes/same dimensions |
| Shared backend clients | Word/PPT exporters, caller-constructed LayoutResult | Same qualified PDF behavior, no PPT layout cache promise | Native/binding/CLI plus standalone layout |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Current APIs | Public function signatures and Python flags unchanged. FontId stays layout-local, no new public media type | output.rs69/552 and oxml_pdf APIs | A306-1/2 |
| Engine lifetime | Unchanged layout returns held Arc, edits never mutate held output. No normal/caller/tracked cache leakage | document.rs27874. Engine retained context | A306-2 |
| Encoding | PNG predictor only in qualified exact domain, alpha/interlaced/palette fallback remains | image.rs62/96, writer.rs799-830 | A306-3/4 |
| Refuted claim | Existing JPEG pass-through is retained, no fake old RED for it | writer.rs802, existing decode_jpeg_pass_through | A306-3 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. F-X300 remains pending and requires its actual approved contract and completed provider checkpoint before this story starts. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A306-1 | Arbitrary layout FontIds9/42, same font order and all text variants | Dense consistent resource names, exact glyph/source/paint output | Shared PDF clients | fx306_dense_names_bind_every_text_carrier | Declared harness delta plus PDF/native corpus |
| A306-2 | A/B then B/A, unrelated edits, font/permission changes, clone and last-owner drop | Warm/cold public layout/PDF equal, old held output unchanged, real compatible cache reuse | Word/installed/CLI | fx306_deterministic_engine_history_is_local | F286 calibrated memory/history and final union |
| A306-3 | Repeated logo with same bytes/different IDs, alpha, collision bucket, invalid image | One exact XObject per identity, same placement/decode/refusal | Word/PPT/PDF | fx306_image_dedup_is_exact | PDF render/schema/archives |
| A306-4 | Qualified PNG plus palette/alpha/Adam7/unsupported neighbor | Qualified actual pass-through, all others old route, exact pixels/color | Shared backend | fx306_png_passthrough_qualifies_complete_stream | Existing format corpus/native representative union |
| A306-5 | Repeated-logo and repeated-edit fixed cohort | Actual decode/encode/XObject/engine-construction counts reduce without skipped readers | Full public exports | fx306_count_real_completed_work | Consolidated numerical/RSS and output review |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| History | Both fonts remain used but first occurrence reverses | Same current output as cold | Conditional all-fonts-current shortcut keeps historical IDs |
| Media | Same geometry, different alpha or bytes, forced hash collision | Distinct correct resources | Dimensions/digest-only dedup |
| PNG | RGB noninterlaced beside palette/alpha/Adam7 | Exact qualified route and full fallback | Header-only predictor admission |
| Held | Old layout after edit/reuse/restore | Old fonts/pages/pixels immutable | Remapping shared cached PageFrames in place |

## Rejected alternatives

- JPEG pass-through is already implemented, so its old absence cannot be claimed.
- A fresh deterministic engine on every hit is not current behavior.
- PDF-only renaming without current public result/history controls is insufficient.
- MediaId/digest/dimensions alone are not exact byte identity.
- Generic PNG IDAT copying skips color/alpha/interlace/validation semantics.

## Test plan

**Test gate, verbatim**: regression with a declared and reviewed hash-harness delta.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Regression/count | Existing writer/image/Engine/Native modules | Genuine per-occurrence XObject/decode and cache-miss construction work RED after semantic success |
| Local | Public | Existing Native/installed Python/CLI render carriers | Same current/history/held/font-source behavior |
| Before baseline | Expected delta declaration | Exact source-linked key manifest and independent review | Label F306 PDF resource/history change separately, no normalization |
| Final | Oracle/risk | Deterministic49/7 plus existing image/font/Word/PPT representatives and calibrated memory | Real output correctness and actual integrated reuse |
| Final | Consolidated performance | Repeated logo/edit cohort fixed before old artifact collection | Full public cost, all raw samples and no unmeasured multiplier |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/08-rendering-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/15-build-and-toolchain.md

## Risk routing

Layout/shaping, image decoder/serializer, cached facts/held lifetime, public shared backend, bundled/caller fonts and bounded memory rows apply. The ordinary PNG decoder remains acceptance authority, with its existing checked arithmetic and actual permissive behavior. The optional predictor proof adds no general decoded-byte cap and declines to the already-decoded old writer. Final package/corpus/font licensing/WASM and actual installed consumers are earned. No new native campaign replaces existing representative obligations.

Any new retained cache or work owner must be reconciled with the existing F286 ordinary/private equivalence, omission, calibration/history and capacity accounting before implementation of that representation. It is not renamed mandatory, omitted from census or granted Source credit by this draft. Transient parallel work must be released at public return. Root owns any necessary closed F286 composition amendment, preserving every failed receipt and the user-required repair-before-close decision.

## Hash harness

Intentional PDF resource/font-name/stream dedup and PNG encoding delta must be declared in its own labeled commit BEFORE recording a new baseline. Potential affected set is the21 PDF keys (pages/resources/bytes for7samples). Exact changed subset must be source-mapped and independently reviewed after code, never presumed all21. The21 OOXML-part keys,7PNG hashes and7pixel controls must remain unchanged. Existing conditional result canonicalization is reused, not falsely called new. PDF changes are output behavior, not a neutral file move.

## Implementation checklist

- [x] Root reconciled the selected source contract and answered design decisions. Actual implementation and final qualification are still pending.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [x] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

None. Engineering assumptions above are proposed for Root technical review, not separate user policy decisions.


## Whole-contract approval and exact selected mechanisms

Root selects the complete contract in
`.claude/scratch/S96.1-design-inputs/f-x306/finite-whole-contract-preparation-2`,
REPORT SHA256
`f9a85d9e9245dec1f30bcb8fc79fdf2aae3c022287887195d98528cfd24d6d00`.
The actual whole-contract review1 found D306-I1: optional index decline could
violate one-resource identity. Actual affected review2
`../reviews/F-X306-finite-whole-contract-pass-2.md` has zero defects, smells and
nits after the complete owned-key/linear-fallback correction. Original author
packet, failure and metadata drift remain preserved. The following complete
finite callable, lifecycle, accounting and test clauses are normative. Their
proposal language is selected by this paragraph, without execution credit.

## D: dense PDF resource names, unchanged source/ref semantics

Actual font::prepare_fonts, crates/oxml-pdf/src/font.rs:403, builds its source lookup with last-duplicate FontId winning. It prepares contributing IDs in sorted glyph-use order. A missing or invalid selected source fails before the writer emits output. An unused invalid source or an earlier invalid duplicate shadowed by a valid last source is not a new error. Keep this code's source selection and first-error order.

The actual ref loop at writer.rs:506 allocates five references for EACH contributing occurrence in layout.fonts order and overwrites font_refs[id]. Preserve that exact loop, including duplicate allocation and last-overwrite behavior. Do not reject duplicates or deduplicate ref allocation under the name-change story.

Within write_pdf_impl, construct a private BTreeMap<FontId, String> of names by first distinct contributing ID encountered in actual layout.fonts order, assigning F0, F1, and so on. Names use usize decimal ordinal, not the numeric FontId, font family or hash traversal order. Membership is prepared_fonts.contains_key(id). Thus arbitrary input IDs9/42 and duplicate IDs preserve old effective fonts while names are dense. Only actual prepared IDs get names.

Borrow that map through existing PageContentResources and EmitState, writer.rs:1162 and :1240. The page font dictionary at :886 and both text emitters at :1339 and :1419 use the SAME map lookup. Text, MultilingualText, nested Group and MarkedContent keep current recursive traversal. Do not alter glyph/source/face/variation/synthesis/positions or content-string construction. Font object writing still uses prepared data and the final actual ref at :674. Dense names change PDF resources and content bytes intentionally. They change no OOXML or paint.

Future controls must include contributing ID9/42, repeated ID with differing source and last-source validity, unused invalid source, missing used ID, empty and rich text, nested groups/marks, both emitters and exact dictionary/Tf consistency. Test old errors rather than obtaining a new error from validation added ahead of prepare_fonts.

## E: retain one deterministic Engine with exact lifecycle

Actual deterministic completed-result hit returns the same Arc. A miss at document.rs:27873 builds the real input, constructs a fresh deterministic Engine, applies actual Word pair permission, calls the same reusable-engine facade, annotates undrawable images and publishes the completed result. Preserve that full schedule. Default bundled mode and empty caller-font mode share it through layout_with_font_policy at :27899. Tracked and nonempty caller-font layouts are distinct existing routes.

Add one private deterministic_layout_engine: Mutex<Option<Engine>> beside actual fields at :8128. All actual new, clone/staging and opened-package constructors at :25106, :25270 and :27758 initialize it None. It is not an Arc-shared Engine and no clone inherits another document's engine. The current completed-result Arc cache stays separate.

On a real completed-cache miss, retain the completed-cache lock ordering and build_layout_input error order. Only AFTER successful input preparation, take the engine from its slot into a local attempt, or construct cold using Engine::new_deterministic. Apply the actual pair permission before layout. Run the same layout/provenance and annotation work. Only after successful final result Arc construction put the engine back, then publish the completed result. Any returned layout error or unwinding drops the local engine and leaves its slot None. Do not retain failed-input history that the old fresh-engine path could not retain. An earlier input-preparation failure has not taken the previous successful engine and may leave it present. There is no retry, error rewriting or panic-to-success conversion.

The extra engine lock is acquired only after the existing completed-result lock. Mutation and transfer require the existing exclusive mutable Document access. No inverse lock acquisition is introduced. Public render and layout signatures, mutation/readers and return values stay unchanged.

| Actual lifecycle owner/callable | Proposed exact addition |
|---|---|
| invalidate_layout, document.rs:27771 | Clear completed result as now. Keep this reusable engine as current normal engine is kept. Every later attempt still runs actual input/context/policy checks. |
| StagedCommitOrigin, :8136 and take_staged_commit_origin :27158 | Move the new engine along with the actual same-document staged origin. No borrowed Source or extra history key. |
| finish_staged_candidate :27177 and commit_staged_mutation :27203 | Swap it into the successful actual candidate under the same signature/commit condition as the existing engines. |
| Actual finish callers :33728, :33771, :49358, :49845 | Thread the one concrete slot. Audit all callers by compilation/source roster. Do not silently lose it on one successful route. |
| Owned consumed staging that takes the origin | A real failure drops its moved origin as before. Do not invent rollback to a consumed receiver. Nonconsuming failed staging has never taken the live receiver engine. |
| save :27994 and to_bytes :28199 | Normalized publication assigns the actual reopened candidate, whose new field is None. Unnormalized output leaves the original owner. Preserve existing normalization/write/reread/error order. |
| transfer_reusable_layout_from :51143 and bundled variants :51175/:51211 | Leave these role-specific public transfers unchanged. They do NOT transfer the new deterministic slot. No new public transfer API. |
| new/open/clone/reopen/drop | Actual constructors are cold. Ownership drops naturally with the containing Document or local failed attempt. Held WordLayoutResult/PageFrame Arcs remain independent immutable results. |
| tracked/caller-only/bundled-caller/one-shot measurement | Existing separate engine roles and full gates remain, not redirected to the new slot. |

F290 pair permission, aliases, embedded/caller fonts, section/style/notes and Source context are still current Engine inputs. No family-name special case or source-policy reconstruction. F300 sidecar/backing charges and F301 registry owner policies must compose through these real constructors and successful stage moves.

## R: final font remap and compatible cached-page reuse

The alleged full-font reversal gap is already covered. FontManager::every_loaded_font_is_current at oxml-layout/src/font.rs:2199 requires equality of loaded ID order and current resolution order as well as dense IDs. Engine's existing warm_relayout_canonicalizes_the_same_fonts_in_new_resolution_order at engine.rs:23141 covers A/B then B/A. Retain it as existing behavior. It is not a new F306 RED.

Use the actual canonicalize_layout_fonts at engine.rs:8013. It seeds local IDs from current resolution order, appends actually referenced positioned IDs, loads the same font_data with the same error order, and rewrites only new result pages through Arc::make_mut. Internal manager IDs and old held output are untouched.

RestartCache distinguishes persistent-ID raw_pages and result-local-ID pages, engine.rs:3486. The reuse flags and early font_trace guard at :5237 are important and remain. They are not a substitute for the actual final mapping after carrier-font replay at :6230. The proposed extra compatibility proof before :6242 restores old published page Arcs is the exact FINAL local-index-to-persistent-ID sequence produced by this same call.

Private signature change: canonicalize_layout_fonts returns Result<(Vec<FontData>, Vec<FontId>)>. It iterates the existing order by reference to prepare fonts, then returns that same owned order. No new selection or fallible font lookup is inserted before the existing lookups. In the existing every_loaded_font_is_current fast route, preserve all_font_data and obtain its actual identity mapping under that already-proved dense/order guard. Do not force all calls through the slower helper.

Add result_font_ids: Vec<FontId> to the existing RestartCache constructor at :6309. Restore cache.pages[i] only if ALL existing reuse/source/policy/index conditions hold AND cache.result_font_ids equals the current final mapping. Mismatch keeps the newly remapped page. It does not edit either old final pages or raw cached pages. Save the current map in the new restart candidate. This is a conservative safety refinement, not a claim that a wrong-font runtime case has been observed.

Retain actual retained_context_matches and embedded/additional/alias invalidation at engine.rs:4508/:5237. Numeric ID sequence equality is never sufficient across a font-context change. Existing aggregate entry/capacity admission and full cold fallback remain. Include new vector capacity times size_of::<FontId> in restart_cache_bytes at :8164, and the actual changed inline RestartCache representation wherever charged. Saturation/unknown must decline retention under the same caps, not receive a new allowance. Compose the F301 registry's actual cached request scalars/headroom and F300 sidecar charge at the integrated source.

Discriminating future proof: unchanged raw pages genuinely eligible for reuse, changes in final font order through real layout, and held old output, all compared to fresh cold output. Exercise actual A/B reversal first using the existing test and real multi-page producer where eligible. If the real final-mapping mismatch cannot be reached under the preserved restart guards, record the extra guard as defensive and do not manufacture a seeded cache or claim a new bug. Compatible actual page reuse must still occur, the added guard must not be implemented as unconditional disablement.

## I: exact image identity and occurrence ownership

Collection is currently writer.rs:525. It walks each physical occurrence, skips empty Text under the current collection rule, decodes nonempty image data, then allocates one image ref plus optional alpha ref. Preserve the current collection ordinals, walk, image_map keys and paint transforms. The existing collection/emitter empty-Multilingual ordinal asymmetry is not repaired incidentally in this story. It must not be hidden by replacing traversal rules during deduplication.

After F301, its selected ImageDecodeMemo supplies an Arc<DecodedImage> with owned encoded Arc/MIME/route facts at the old occurrence decode point. That memo is optional, caches successful results only and drops at collection end. F306 adds a call-local successful XObject identity index in the EXISTING writer collection, not an exported media type or persistent cache. EVERY successful image_entries entry owns its complete exact identity key: actual encoded Arc, owned MIME and selected actual ImageDecodeRoute. These keys are retained independently of whether optional bucket acceleration is available. The bucket index contains only candidate entry indices, not the sole copy of a key. Short walk callback loans MUST NOT escape. Without the F301 migration present, an implementation must explicitly retain a safe current owned source transport rather than store a callback loan or claim no encoded copy.

At every nonempty occurrence evaluate the same selected decoder route. Identity requires exact MIME, route and actual encoded byte equality. Arc identity may short-circuit equality only for that same immutable payload. A digest is a bucket hint and deliberate collisions must still compare full bytes. Different MIME values conservatively remain different identities even if pixels happen to match. Never use dimensions, MediaId, relationship ID or decoded geometry alone. First successful occurrence owns one image entry/XObject and, when applicable, its one alpha SMask. Every later exact occurrence maps to that entry. Invalid/unsupported None retains actual per-occurrence old decode/skip behavior and does not install a successful identity.

Keep image entries and allocated refs in FIRST successful physical occurrence order. Dedup changes later image/ref counts intentionally, but never font preparation/error order, image acceptance, placement order, transform or alpha interpretation. Resolve a prior successful identity before repeated decode work only from those complete immutable facts. F301 may already remove some decoder calls. Report genuine incremental savings as fewer object/SMask emissions and raw compressions, and only additional actual decoder savings where its bucket has missed. Do not attribute the same decode reduction twice.

Use the complete owned entry keys and a private call-local optional bucket index. The index is either Some(complete buckets for EVERY currently published successful entry) or None. None means linear exact search of ALL existing image_entries keys in original first-success order, with the SAME MIME/route/byte equality predicate. A missing or declined acceleration index never means an identity miss. Lookup finds the FIRST matching entry before any new decoder/ref/SMask/entry publication. Reuse its actual entry index and refs, preserving the one-XObject/one-optional-SMask criterion. No new temporary key or payload copy is needed for the linear search, and no public walk callback loan escapes.

On a genuine complete-search miss run the SAME ordinary decoder or actual F301 memo once. A successful new entry retains its key in the ordinary owning entry construction with its decoded result and refs. Only bucket acceleration enrollment is optional. After publishing that actual entry, try to enroll its index. If any map/bucket reservation declines, discard the ENTIRE optional index before the next occurrence, so no partial Some index can produce a false miss. Keep all complete entry keys and entries. A later occurrence searches them linearly and reuses the exact first owner. Do not return a new error, rerun the successful decoder for enrollment, reemit a duplicate XObject or allocate a new SMask merely because acceleration declined. Empty/invalid ordinary decode still installs no entry/key. The mandatory successful-entry key storage is not an optional metadata admission which can waive multiplicity. Its real Arc/MIME/route representation and allocations are charged as actual writer ownership, with the existing ordinary allocation/error policy rather than a new resource gate or claim that allocations cannot fail.

Count actual complete linear candidates, bucket probes, full-byte comparisons and successful/declined index enrollment separately from decoding and emission. Linear fallback can do more work and is not a constant-time claim. No new cache quota or earlier user-visible refusal is introduced. Every placement and selected output multiplicity stays identical with acceleration enabled or declined. Index and key holders drop before public return. The intentional PDF delta remains the selected dense naming/dedup/encoding delta, not a new allocation-dependent per-occurrence output policy.

## P: ordinary validation first, exact qualified PNG stream

Actual image::decode_image at image.rs:62 and decode_png at :96 remain the acceptance authority. The PNG decoder currently ignores CRC, accepts some loose chunk structure, treats unknown noninterlaced filters as filter0, and accepts at least the expected decompressed byte length. The convenience inflater does not expose full compressed input consumption. No new arbitrary PNG byte/dimension/codec cap is introduced. Existing checked dimensions/overflow and any existing resource policies remain. A statement that this backend already has a general PNG decoded-byte ceiling is unsupported. Its distinct EMF ceiling is not imported into PNG.

Keep the SAME successful ordinary decode before the optional stream proof. Add only private existing-image-module function try_pdf_png_stream(encoded: &[u8], decoded: &DecodedImage) -> Option<PngPredictorStream>. The private concrete result owns concatenated IDAT Vec and actual width/height/colors. Existing writer ImageEntry may retain Arc<DecodedImage> plus Option<PngPredictorStream>. Keeping decoded pixels alive is honest and compatible with F301 memo ownership. Do not claim raw buffers were moved out of a shared Arc. The optional proof scratch drops before emission, IDAT drops with the entry. No product API or new file.

Qualification is the following COMPLETE conjunction, evaluated with checked arithmetic and bounds. Failure returns None to the SAME already-decoded raw writer, not a new image refusal:

1. Exact PNG signature. One first IHDR of exactly13 bytes, positive dimensions matching ordinary decoded width/height, bit depth8, color0 gray or2 RGB, compression/filter methods0, interlace0. Dimensions must fit existing PDF signed width/height/Columns representation without cast wrap. No palette, tRNS, color-profile/transform, APNG, unknown or ancillary chunks. Accept only IHDR, one or more consecutive IDAT, and zero-length terminal IEND with no trailing container bytes. Chunk-length arithmetic and CRC-slot bounds are checked. This narrow predictor qualifier does not claim CRC validation that the ordinary decoder never performed. Invalid CRC alone does not reject the ordinary image.
2. Concatenate ALL IDAT in order using fallible optional reservations. Checked expected bytes = height * (1 + width * channels). Allocate expected+1 filtered bytes with checked arithmetic and fallible reserve/resize. This is a size-derived sentinel, not a cap. On allocation decline use old writer. Do not alter the old decoder's own allocations or invent recoverability from their OOM.
3. Use the LOCKED miniz_oxide0.9.1 core::decompress, core.rs:1400, with fresh real DecompressorOxide, out_pos0, all IDAT input, PARSE_ZLIB_HEADER | USING_NON_WRAPPING_OUTPUT_BUF | COMPUTE_ADLER32, without HAS_MORE_INPUT or IGNORE_ADLER32. Require TINFLStatus::Done, consumed input exactly IDAT length, and output bytes exactly expected. The extra output slot detects a stream with extra decoded bytes. No incomplete or trailing compressed stream is passed through. Any failure declines only this optional proof. Preserve ordinary decode success/None and original errors.
4. Ordinary decoded result must be non-JPEG, alpha None, correct DeviceGray/RGB, exact checked raw data length and dimensions. Every row has filter0..4. Reuse actual unfilter_png_row at image.rs:351 with checked row slices and fallibly prepared previous/current row buffers. Compare every reconstructed row byte to the actual ordinary decoded row. This establishes the exact old pixel result rather than inferring it from the header. Do not accept a CRC/profile/decode mismatch from metadata alone.
5. On Some only, emit its unchanged concatenated IDAT using FlateDecode and DecodeParms Predictor::PngOptimum(15), Colors1/3, BitsPerComponent8, Columns actual width. Existing pdf-writer0.15.0 object.rs:1230/:1239/:1254/:1268/:1426 provides these callables. Width/height/color dictionary remains the actual accepted image. Qualified images have no SMask. All alpha/palette/Adam7/16-bit/unsupported/profile/loose-valid-old cases remain the original raw pixel compression path. JPEG DctDecode path at writer.rs:800 remains existing behavior and earns no new RED.

The additional inflater/unfilter validation is real work, not removed decoding. Count its input/output/row bytes and the avoided raw compression separately. This finite first implementation is safe to falsify on final performance. It does not promise improvement on every unique PNG. No new PNG semantic policy replaces Word/PPT validation. Complete source reader work and accepted error ordering precede all optional emission choices.

## M: real retained owner, omission and census before implementation

Name the new Native private endpoint DeterministicEngine, separately from original normal/bundled engines, completed result Arc cache, F301 EngineMediaRegistry and all original25. Endpoint spelling is a registry decision, not permission to omit any existing endpoint. The new field, constructor, miss attempt, successful seed/retain, staged carry and drop form its complete ownership roster above. No private diagnostic code enters ordinary shipping source.

The private overlay must use the existing sole immutable Native startup policy. An isolated DeterministicEngine omission and NativeAll/PythonAll suppress every retained slot/seed/carry. On a real completed-cache MISS run the same mandatory fresh operation-local deterministic Engine and drop it at return, preserving output, Source, first errors, IDs and held scope. A completed result-cache HIT remains a hit: do not clear an independent endpoint just to manufacture activation. No environment policy, lower mutable global, hidden sentinel, retained surrogate bit, fake parent or manual cache seed.

F301's EngineMediaRegistry constructor-bound retain flag is transported from the same Native authority on every actual Engine construction, including new retained deterministic cold construction and the mandatory omission temporary. Registry-isolated/All behavior remains its own endpoint. Under only DeterministicEngine omission an otherwise allowed operation-local registry may exist until that temporary Engine drops, but it cannot be called retained document engine saving. NativeAll/PythonAll must suppress their independently selected roots as required. No separate EngineAll selector is introduced.

A genuine Normal positive must first execute the actual default and empty-caller route, invalidate the completed result through a real edit, and observe the successful engine owner/caches populated. Omitted companion must have equal mandatory results, first errors, Source callbacks, full raw/Field/private identity and held results while proving no constructor/carry retention, not merely None at final return. Same-source Normal/omit, constructor hooks and actual allocation/retained graph observations are distinct. Do not call an unactivated path zero-cost. Clone, save/reopen, stage success/failure, wrong-role public transfer, policy/font change and last-owner/drop are explicit graph controls.

Enroll the new payload and actual inline/Vec storage in the existing census and calibration/history at final composition, including nested font/paragraph/table/header/restart/registry owners and shared edges. Include new result_font_ids in logical restart charge. Preserve existing capacity limits and original endpoint identities. No new resource allowance, arbitrary observed cap, universal allocator proof or new deciding RSS subject. Original font-only subjects and their work protocol stay, with nonactivation stated where true. Original25 are not waived. LocalCell302-byte and BindingPieces28-ID failures remain separate unresolved debt, NativeAll/PythonAll held. F306 cannot grant F286 completion.

## Acceptance, actual work and finite implementation tests

All names below are FUTURE tests in existing modules, not observed membership or execution. Keep ordinary successful setup/read/paint before intended predecessor assertions. Additive private map/owner tests cannot claim RED from missing symbols. Existing already-correct reversal and JPEG paths are controls, not new defects.

| Original row | Complete finite implementation cohort | Actual predicates and fallback |
|---|---|---|
| A306-1 | writer::tests::fx306_dense_names_bind_every_text_carrier | IDs9/42, both Text/Multilingual, recursive carriers, duplicate last-source/ref-overwrite, unused and selected-invalid cases. All Tf/dictionary bindings agree and paint/glyphs unchanged. |
| A306-2 | document::tests::fx306_deterministic_engine_history_is_local, engine::tests::fx306_cached_pages_require_final_font_map | Real default/empty hits and edits, cold/warm, new/open/clone/reopen, same-origin stage/failed stage/consumed failure, untouched caller/tracked roles, permission/font/alias changes, held result immutability. Existing reversal test reused by actual applicability. Compatible restart remains positive, different final mapping cannot restore incompatible final Arc. |
| A306-3 | writer::tests::fx306_image_dedup_is_exact | Same encoded bytes/different MediaIds, alpha/SMask, distinct bytes/same dimensions, MIME/route discriminator, forced digest collision, invalid/empty occurrence and every placement. Force optional bucket enrollment decline after a successful owner, then interleave other identities and repeat the first identity. Compare complete emitted PDF/placements/first owner/XObject/SMask multiplicity to acceleration-enabled execution after ordinary semantic success. Assert actual linear complete-search work and no repeat decode merely for enrollment. First-occurrence order and existing ordinal rules preserved. |
| A306-4 | image::tests::fx306_png_passthrough_qualifies_complete_stream | Real RGB and gray filters0..4/multi-IDAT. Truncated/bad-Adler/trailing compressed or decoded stream, loose old filter, ancillary/profile, alpha/palette/Adam7 and invalid ordinary decode. Ordinary result first and exact qualified row equality, unsupported uses unchanged writer. Existing png_chunk/indexed_png/fx281_png helpers at image.rs:1488/:1498/:1587 are reusable, including their zero-CRC behavior without claiming validity. |
| A306-5 | document/writer existing tests::fx306_count_real_completed_work | Count actual successful cold constructors, cache hits, decoded route/misses/full-byte equality, XObject/SMask emissions, raw compressions and predictor-proof bytes/rows. Fixed repeated-logo and real repeated-edit inputs. F301 already-saved decode work is not credited twice. Existing record_layout_invocation :8906 counts layout calls, NOT cold Engine constructions, so use actual constructor observation separately in existing test carrier. |

Meaningful sensitivity includes restoring old sparse-name expression, omitting Multilingual name use, ignoring exact collision comparison, accepting only a PNG header, skipping zlib consumption or row Eq, suppressing actual cold retention, and allowing cached page reuse without actual final mapping equality. Source mutations are implementation/scoped-test debt, not executed here. A defensive remap guard without a reachable mismatch must be reported that way, not as invented output RED.

Existing PDF writer tests/page_with at writer.rs:2059 and image helper fixtures suffice. Reuse existing Native paragraph/table/document edit fixtures and actual F290 permission controls, keeping their selected semantics unchanged. Use deterministic bundled/caller inputs, never system-font baselines. No new native campaign is prescribed. Final tests still include actual shared Word/PPT/PDF consumers, installed/CLI/WASM/package and applicable differential/native union, through the ordinary approved routing. F306 has no new provider frontier for another story. Scoped implementation evidence precedes final integrated qualification without claiming final delivery.


Root semantic closure covers all A306-1 through A306-5, actual source/ref
order, exact identity and PNG fallback domains, held output, complete proposed
constructors and stage movement, F300 actual twelve-case provider dependency,
HLD03/08/12/15 and risk riders. No new formal dependency or F306 LOCAL provider
gate is added. All actual source/type/borrow checks, work controls, reachable
restart qualification, implementation microscope and original final union
numerical/native/hash/pixel/package/typing/WASM/calibration/history/RSS remain
due. A defensive guard without a reachable old mismatch receives no fake RED.

## INT clarification, composition with F-X305, F-X300 and F-X301, 2026-11-13

Recorded by the claude INT from the implementation start checks at claim Base 2107127b (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/F-X306-progress.md`, sha256 b2ff1a7b). Revision 4 answers the independent reviews `F-X306-composition-clarification-pass-1.md` (sha256 7d422ba3, 3 defects, 5 smells, 3 nitpicks), `-pass-2.md` (sha256 1d367c15, 1 defect, 2 smells, 3 nitpicks) and `-pass-3.md` (sha256 e3c58a8f, 1 defect, 3 smells, 2 nitpicks) in `~/rdocx-temp-custody-20261112/s961-f306-impl-1/reviews/`, and records the INT ordering decision for F-X301. This text replaces the whole first version committed at 853a168c. Revisions 2 (`CLARIFICATION-r2.md`, sha256 fb9e723b) and 3 (`CLARIFICATION-r3.md`, sha256 58a13027) are kept unchanged beside this file as history. No user decision changes and no A305 row, no A301 row and no Q-S961-03, Q-S961-04, Q-S961-05, Q-S961-08 or Q-S961-09 answer changes. Source lines are at Base 2107127b, which carries the same product source as 853a168c.

### C1, image identity and the F-X305 pair windows

The F-X305 schedule stays exactly as it is, as for F-X301 (bfb11dfe). Pair formation, the pair jobs, the probe records and the order of every serial consumer are unchanged. `record` (`writer.rs:527` to 546) still runs, with its `fx305_consumed("image-decode", ...)` call, for every nonempty occurrence, including an identity hit.

**Modes.** The window is on when `two_job_window` (`lib.rs:92`) returns true: the opt-in `parallel` feature, a non-WASM target, more than one host thread and no `force_sequential` probe. Three modes follow.

- Window off. Feature off, WASM, a one-thread host and the `force_sequential` probe all take this one route, the serial walk on every page.
- Window on. The default probe with the feature on and more than one thread. Direct pages (`direct_decode_page`, `writer.rs:1406`) take the window route and every other page takes the serial walk.
- `fail_spawn`. The window is on and `worker_builder` (`lib.rs:110` to 114) declines, so every pair takes the creation-failure fallback.

**Decode sites.** Every site keeps its old decoder call. Only the position of the identity lookup is fixed here.

| Site | Source | Identity lookup | Decoder on an identity hit |
|---|---|---|---|
| Serial walk | `writer.rs:595` to 611 | Before `decode_job` | None |
| Window pair, earlier on the caller and later on the worker | `writer.rs:574` to 581, `decode_pair` at 1449 | In `record`, after both decodes, earlier then later | Both members still decode as Base. A hit drops its decoded value |
| Window creation-failure fallback | `writer.rs:582` to 586 | Before each `decode_job`, earlier then later | None |
| Window last unpaired occurrence | `writer.rs:589` to 590 | Before `decode_job` | None |

On every site an identity hit publishes no entry, allocates no reference or SMask and maps the occurrence to the first successful owner. A miss publishes in first successful occurrence order, so entries, references, SMasks and the PDF are the same in every mode. That identity holds whenever the C2 proof's fallible reservations (`F-X306-design.md:225`) succeed in every mode compared. An allocation decline takes the existing raw writer, as line 225 already permits. An invalid or unsupported decode installs no identity on any site.

**Superseded approved text.**

| Plan line | Approved text | Replacement |
|---|---|---|
| 55 | F-X300 "remains pending" | F-X300 is done at its provider checkpoint 77e10d34, an ancestor of claim Base 2107127b |
| 65 | A306-5 "Actual decode/encode/XObject/engine-construction counts reduce" | XObject, SMask, raw compression and engine-construction counts reduce in every mode. Decode counts reduce on the serial walk, the fallback and the last unpaired site, and stay at Base on window pairs. Values below |
| 90 | "Genuine per-occurrence XObject/decode ... work RED" | Per-occurrence XObject and engine-construction work is RED in every mode. Per-occurrence decode work is RED with the window off and under `fail_spawn` |
| 204 | The F-X301 memo "at the old occurrence decode point" | Applies only until F-X306 composes, at the serial walk decode point (F-X301 line 376 is already superseded). The composition removes the PDF decode memo (Composition with F-X301 below), so no memo position remains afterwards |
| 208 | "Resolve a prior successful identity before repeated decode work" | Before repeated decode work on the serial walk, the fallback and the last unpaired site. On a window pair, before any repeated entry, reference or SMask publication |
| 210 | "Lookup finds the FIRST matching entry before any new decoder/ref/SMask/entry publication" | Unchanged for reference, SMask and entry publication on every site. Unchanged for the decoder on the serial walk, the fallback and the last unpaired site. On a window pair only the decoder may precede the lookup |
| 212 | "On a genuine complete-search miss run the SAME ordinary decoder or actual F301 memo once" | On a genuine complete-search miss run the ordinary decoder once. The "actual F301 memo" alternative applies only until F-X306 composes and is removed by the composition. On a window pair each member decodes once as Base before its lookup |
| 254 | A306-5 cohort "decoded route/misses" | Counted per mode against the fixtures and values below |

### C1 values on named fixtures

**F-X305 fixture.** `fx305_layout` (`lib.rs:1090` to 1254) has eight nonempty image occurrences. Page 0 leaves 4 (A, `fx305_rgba_png(5, 4, 3)`), 5 (a broken PNG), 6 (`fx305_jpeg(9)`) and 7 (B, `fx305_rgba_png(3, 6, 101)`). Page 1 leaves 2 (B) and 3 (`fx305_jpeg(40)`). Page 2 leaf 0 (A, nested in a group, serial walk). Page 3 leaf 2 (A, alone on a direct page, last unpaired). Completed `image-decode` jobs:

| Mode | Base | F-X306 | Sites that decode under F-X306 |
|---|---|---|---|
| Window off | 8 | 5 | Page 0 leaves 4, 5, 6 and 7, page 1 leaf 3 |
| Window on | 8 | 6 | Both pairs of page 0, the page 1 pair (B decodes and is dropped), none on page 2 or page 3 |
| `fail_spawn` | 8 | 5 | As window off |

In every mode F-X306 writes 4 image XObjects (A, the two JPEGs and B), 2 SMasks (A and B) and 4 raw image compressions (colour and alpha of A and B). This fixture carries text, and font subset and CMap compression share the `deflate` probe stage and its ordinals 0 and 1 (`writer.rs:852`, 863, 905 and 923). Raw image compressions are therefore counted structurally, as image XObject and SMask objects whose dictionary declares `/FlateDecode` without `/DecodeParms`. Base writes 7 image XObjects, 5 SMasks and 10 raw image compressions. The `/Subtype /Image` count, which includes SMask objects, falls from 12 to 6.

**A306-5 repeated logo.** One qualified 8-bit RGB noninterlaced PNG L with no ancillary chunk. Pages 0 to 3 are direct and each draws L twice. Page 4 nests L once in a group. Nine occurrences.

| Mode | Base decodes | F-X306 decodes | F-X306 XObjects | F-X306 SMasks | F-X306 raw image compressions | F-X306 predictor proofs |
|---|---|---|---|---|---|---|
| Window off | 9 | 1 | 1 | 0 | 0 | 1 |
| Window on | 9 | 8 | 1 | 0 | 0 | 1 |
| `fail_spawn` | 9 | 1 | 1 | 0 | 0 | 1 |

Base writes 9 XObjects, no SMask, 9 raw image compressions and no predictor proof in every mode. The logo fixture carries no text, so no font compression enters the `deflate` stage and page content compression records the `page` stage. The test reads raw image compressions from the `deflate` records and also checks them structurally as above. A predictor proof is counted where `try_pdf_png_stream` returns `Some`. The equal XObject, SMask, compression and proof counts across the three modes are themselves asserted.

**A306-5 repeated edit.** A Word document laid out through the default bundled route, then edited three times through a public body edit, with a deterministic layout after each edit. Base constructs 4 deterministic Engines and F-X306 constructs 1. Both record 4 layout invocations (`record_layout_invocation`, `document.rs:9453`). The construction count comes from a `#[cfg(test)]` counter at the deterministic miss constructor in `cached_deterministic_layout` (`document.rs:30092`), compiled out of shipping builds like the F-X305 probes. A counter inside `Engine::new_deterministic` would compile out of rdocx's test build, and the other `new_deterministic` callers (`document.rs:30157`, 54308, 54381 and 54423) are not counted.

### Changed F-X305 assertions under F-X306 alone

- `writer.rs:4298` to 4301 in `fx305_error_index_and_atomic_output`. Page 2 leaf 0 repeats A, which `record` publishes at page 0 leaf 4 on every route, so the serial walk resolves it as an identity hit and starts no decode job. The new value is false in every mode, `assert!(!decoded(2 << 16, false), "the nested walker resolves page 0 leaf 4's identity without decoding")`. This is not the entry token that `F-X305-design.md:94` rejects. `decoded` reads `completed`, which only `Fx305Job::done` writes after a real decode.
- `lib.rs:1441` in `fx305_real_jobs_activate_after_layout`. `assert_eq!(text.matches("/SMask").count(), 5, "alpha masks")` becomes 2 in every mode, the masks of identities A and B. The message names the two identities.

The remaining `image-decode` controls keep their values: `writer.rs:4296` and 4297 (page 0 leaves 5 and 7 on the worker, both first occurrences), the decode leg of the frontier cases at `writer.rs:4305` (leaves 4 and 5, both first occurrences), and `lib.rs:1695` to 1708 (per-page distinct images). The names checked at `writer.rs:4279` to 4286, every output equality across modes, the worker stage set at `lib.rs:1452` to 1463 and every raster, font and page control keep their values.

### Composition with F-X301

**Order, an INT decision.** F-X301 integrates first. It is in remediation, so its source and line numbers below are read-only pins of the F-X301 worktree `rdocx-s961-f-x301-claude` (claim Base 983d8b4e, uncommitted `crates/oxml-pdf/src/writer.rs` sha256 5d81304b, `image.rs` sha256 5806d628) and are re-pinned against its integrated source before F-X306 composes. F-X306 composes after it and waits while F-X301 has not integrated. A line re-pin carries these values over only when the F-X301 fixture and control are unchanged. If F-X301's remediation changes `fx301_repeated_image_layout`, adds or changes an assertion of `fx301_decoded_images_share_records_keep_occurrence_objects`, or changes the memo or its route, this composition reopens for review before F-X306 composes.

**The F-X301 PDF decode memo is subsumed.** The F-X301 memo key is exact MIME, route and Arc identity or full bytes (`F-X301-design.md:377` to 378). The F-X306 identity uses the same equality (`F-X306-design.md:206`), publishes every successful decode as a mandatory entry and runs first. Every row the memo could enroll therefore already has a matching F-X306 entry, so the memo can never hit and saves no decode. F-X306's composition removes it and its charge as subsumed work: `ImageDecodeMemo`, its rows and its `decode_memo` call and drop in `write_pdf_impl`, the `FX301_DECODE_MEMO_ROWS`, `FX301_DECODE_BYTE_COMPARISONS` and `FX301_DECODE_DECLINE_RESERVE` test cells, and the memo legs of `fx301_decoder_key_is_current_and_policy_specific`. Its `image_decode_route` legs stay, because `ImageDecodeRoute` and `image_decode_route` stay as the route of the F-X306 identity key. The F-X286 composed census counts no PDF decode memo row and credits it no saving. Every decode avoided on a repeat is credited to F-X306 alone. The F-X301 raster memo (D2) is unaffected and stays, with every raster control and value. Nothing else in F-X301 changes.

**A306-3 carries the PDF evidence of F-X301 A2 and A3.** The removed memo legs covered F-X301 rows A2 and A3 (`F-X301-design.md:62` to 63) on the PDF backend and killed its mutant M7 `decode-memo-media-id-only`. After composition `writer::tests::fx306_image_dedup_is_exact` carries that evidence. Besides its approved legs (MIME and route discriminator, forced digest collision, invalid and empty occurrences, enrollment decline), it adds:
- a forced same-`MediaId`, different-bytes leg. Two occurrences share one `MediaId` and differ in encoded bytes. Each decodes, each owns its own XObject and pixels, and a later repeat of the first maps to the first owner. This kills the F-X306 analogue of F-X301's M7, an identity that admits `MediaId` equality.
- an Arc identity leg. A repeat that shares the first occurrence's encoded `Arc` hits with no full byte comparison, and equal bytes in a new allocation hit after exactly one full comparison. Comparisons are counted by a `#[cfg(test)]` counter at the comparison site.
- a repeated first-invalid leg. An invalid occurrence decodes again at every repeat and installs no identity.

**Composed values.** F-X306 carries every value below in its own composition diff.

- `writer.rs:4298` to 4301 is false in every mode, the F-X306-alone value above, replacing F-X301's `fx305_expect_parallel()` (`F-X301-design.md:760`).
- `lib.rs:1441` is 2 in every mode.
- `fx301_decoded_images_share_records_keep_occurrence_objects` (F-X301 worktree `writer.rs:3818` to 3882). Pages 0 to 2 are direct with A (`fx305_rgba_png(6, 5, 41)`, RGBA) twice, page 3 nests A in a group and page 4 is direct with A once.
  - Completed `image-decode` jobs: window off 1, the default probe with the window on 6 (the three page pairs, no decode on page 3 or page 4), `fail_spawn` with the window on 1. Where `fx305_expect_parallel()` is false every mode is 1. This replaces `if window_on { 8 } else { 1 }` at `:3871`.
  - `text.matches("/SMask ").count()` is 1 in every mode, replacing 8 at `:3862`.
  - The `FX301_DECODE_MEMO_ROWS` assertion at `:3872` to 3876 is removed with the memo.
  - The eight `/Im` name checks at `:3856` to 3861, the cross-mode byte equality at `:3878` and `Arc::strong_count(&png) == 9` at `:3881` keep their values. The last holds because F-X306's entry keys drop before public return (`F-X306-design.md:214`).
  - The exact PDF digest at `:3863` to 3867, constant `FX301_REPEATED_IMAGE_PDF_DIGEST` at `:3815`, is derived independently. F-X301 is output-neutral (`F-X301-design.md:30` and 110), so the composed PDF must be byte-equal to the same fixture rendered by F-X306's own head before it rebases onto F-X301. On that head the fixture is built with the same PNG bytes, `MediaId`s, rectangles, pages and font list in the head's own `Vec` field representation, and rendered with `render_to_pdf_checked` in each of the three modes. The new constant is the digest of that F-X306-alone output. The composed output in every mode must be byte-equal to it, so the shared XObject and SMask dictionaries and streams, every page's `/Resources` and every other object are pinned by an independent build. The structural predicates stay as additional checks: cross-mode byte equality, the eight `/Im` names, 1 SMask, a `/Subtype /Image` count of 2, 2 raw image compressions counted structurally, the decode counts above, and every page's inflated content stream equal to the integrated F-X301 output without F-X306. The F-X306 receipt records the old constant 12577948115270441739, the new constant, both source identities (the F-X306 head before rebase and the composed tree) and both exact commands.
  - The comments stating that every occurrence keeps its own XObject and soft mask, and that the window decodes every occurrence, are rewritten to the shared XObject and the per-site lookup above. This replaces "every occurrence keeps its own XObject, references and paint" (`F-X301-design.md:745`). Every occurrence keeps its own `/Im` name and paint and maps to the one A XObject and its one SMask.
- `fx301_recent_pixels_keep_each_paint_context` is a raster control and keeps its values. F-X306 changes no raster route.

**Superseded F-X301 plan text, each item until F-X306 composes.** The matching F-X301 note carries this identical list.

| F-X301 plan line | Approved text | After F-X306 composes |
|---|---|---|
| 366 to 391 | The selected PDF `ImageDecodeMemo`, its key, owned source edge, enrollment and decline | Removed as subsumed by the F-X306 identity index. `ImageDecodeRoute` and `image_decode_route` stay as the route of the F-X306 key |
| 472 to 475 | PDF key Arc and MIME costs and post-collection drop as D1 controls, and the PDF half of "actual decoder preparations are 1" | Removed with the memo. A306-3 and A306-5 carry the PDF decode and identity controls. The raster half stays |
| 745 | "every occurrence keeps its own XObject, references and paint" | Every occurrence keeps its own `/Im` name and paint and maps to its identity's one XObject and optional SMask |
| 749 to 754 | The F-X301 D1 decode route table | The F-X306 per-site table governs |
| 760 | `writer.rs:4298` becomes `fx305_expect_parallel()` | False in every mode |
| 764 | `fx301_decoded_images_share_records_keep_occurrence_objects` totals "Window off: one ... Window on: 8 ... `fail_spawn` with the window on: 8" | Window off 1, window on 6, `fail_spawn` 1, one XObject and one SMask, with the digest rule above |

**HLD.** F-X306's HLD 08 update rewrites F-X301's "Output-neutral decoded image reuse" paragraph to describe the F-X306 identity index in place of the PDF decode memo, keeping its raster memo text. F-X306's AS_BUILT entry records the memo removal as subsumed F-X301 work.

The matching note in the F-X301 plan records the same subsumption, values and supersession list. Both are adopted in one commit. At composition the F-X306 writer applies these fixed values to the integrated F-X301 test text after the re-pin, and changes no value beyond them.

### Composition with F-X300 L8

`document::tests::fx300_native_projection_preserves_actual_plain_owners`, row L8 of the approved F-X300 LOCAL roster (`F-X300-design.md:475`), pins Weak counts on the four body owners (plain paragraph, plain table, nonplain paragraph, edited plain paragraph). F-X300 wrote the pin while the Native deterministic miss built a fresh Engine on every call, so the only engine holding restart owner rows across calls was the retained normal-font engine.

- `bound_first` is read after one normal layout and stays `[1, 1, 0, 1]`.
- `bound_after_edit` is read after the warm normal layout and one deterministic layout (Base `document.rs:83787`). F-X306 retains the deterministic engine in the `Document`, and its restart record binds the same production `Weak` to each plain owner (`restart_owner_rows_for_replacement`, F-X300 owner rows). Each plain owner therefore holds one `Weak` from each retained engine and the nonplain paragraph none. The composed value is `[2, 2, 0, 2]`. The edited slot's new owner is bound by both engines after its writer ran.
- The assertion at Base `document.rs:83837` to 83840, `assert_eq!((bound_first, bound_after_edit), (vec![1, 1, 0, 1], vec![1, 1, 0, 1]))`, becomes `(vec![1, 1, 0, 1], vec![2, 2, 0, 2])`. Its comment at 83834 to 83836 names both retained engines. Every other assertion of the test is unchanged and passes on the F-X306 source, since this pin is its final assertion and every earlier one is reached.
- F-X306 carries the change in its own diff. No other F-X300 or F-X298 test moves on the F-X306 source.
- Discrimination. The F-X306 mutant that does not put the deterministic engine back after a successful miss restores `[1, 1, 0, 1]`: it passes the old pin (custody `logs/mut-M9-on-L8.log`) and so fails the new value. The unmutated F-X306 source gives `[2, 2, 0, 2]` (custody `logs/041-scoped-layout-rdocx.log`, the only failure among 1,210 rdocx lib tests, with all 439 rdocx-layout lib tests passing).

The matching F-X300 plan note records the same values, adopted in the same commit as this revision.

### C2, PNG predictor proof

`try_pdf_png_stream` runs on the caller when a new image entry is published after an identity miss, once per identity on every site, and the F-X305 decode jobs stay the complete `decode_image` call. A qualifying image has no alpha and no raw compression, so it forms no colour and alpha deflate pair, runs no `deflate_job` and records no `fx305_consumed("deflate", ...)` call (`writer.rs:905` and 923 stay on the raw branch only).

On a window pair `record` is the earlier occurrence's serial consumer, so a qualifying earlier image's concatenated IDAT, expected plus one filtered buffer and row buffers are live beside the held later decoded result. That peak and the retained IDAT, which lives with its entry until the writer returns, belong to the F-X306 writer work count (A306-5 predictor bytes and rows) and to the F-X286 composed census as F-X306 writer ownership. The F-X305 decode ledger (`F-X305-design.md:254`) does not cover them.

### C6, private overlay pieces

The DeterministicEngine omission endpoint, its Native policy and census bindings and the section M controls (`F-X306-design.md:236` to 240) stay out of ordinary source and are owned by the F-X286 private overlay, which carries the composition amendment "S96.1 F306 DeterministicEngine", as for F-X308 (f95fa0d8). The overlay places its retention guard at the three shipping lifecycle points of section E: the put-back of the engine after the successful result Arc (`F-X306-design.md:166`), the staged-origin carry in `take_staged_commit_origin` and the swap in `finish_staged_candidate` (`:173` and 174). Under omission the slot therefore stays empty and every miss runs a cold Engine. For the DeterministicEngine endpoint, shipping source adds only the engine slot and its lifecycle. The dense name map, the image identity index, the predictor proof and the `result_font_ids` charge remain ordinary F-X306 source. A `#[cfg(test)]` work counter in the existing test carrier, such as the A306-5 constructor count, is ordinary F-X306 test code and not an overlay hook. F-X306's completion records the overlay pieces and the section M controls as pending in the F-X286 overlay, not as delivered.

Adopted by the claude INT on 2026-11-13 after design review passes 1 to 4 (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/reviews/F-X306-composition-clarification-pass-1.md` to `-pass-4.md`, the last sha256 178ae04e, 0 defects, 0 smells, 3 nitpicks). This text replaces the first version of this section committed at 853a168c. Pass 4 nitpicks applied here. The second engine's owner row charge is counted under the DeterministicEngine endpoint in the F-X286 census. Mutant M9 is rerun against the new L8 pin once it lands and its kill is recorded. Under F-X286 DeterministicEngine omission, and in NativeAll and PythonAll, the L8 second reading is the old `[1,1,0,1]`, which is the expected absence value and not a regression.

## INT composition note 2, retained deterministic registry, 2026-11-13

Recorded by the claude INT from the F-X306 writer's composition stop (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/F-X306-progress.md`, session 2, logs 118 to 120). On the composed tree the F-X301 control `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes` fails at `!Arc::ptr_eq(&d1, &d2)`, because F-X306 now retains one deterministic Engine per Document and that Engine keeps its F-X301 media registry. This is the composition this plan already requires at line 182, where F-X301 registry owner policies compose through the real constructors, so the F-X301 value changes and nothing else does.

- The two deterministic legs assert `Arc::ptr_eq(&d1, &d2)`, with a comment that the retained deterministic Engine reuses its own registry base.
- `!Arc::ptr_eq(&d, &b1)` stays, so the deterministic Engine is still separate from the bundled base, and the one-shot caller legs stay cold.
- Mutant M9, no retention, restores the old value and must be RED on the new one.
- A deterministic same-length image replacement leg is added beside the existing normal Engine leg. After a warm deterministic layout, replacing a picture with different bytes of the same length must give the new bytes in the next deterministic layout while a held earlier result keeps the old bytes. A test-only mutant keying the registry on length only must be RED on that leg.

This adds to revision 4 of the composition clarification and changes no other F-X301 or F-X306 value.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f306-impl-1`. Microscope pass 1 found 0 defects and 3 smells, remediated in behaviour commit cfcdd9eb with a real Base observation of the repeated logo leg and five lifecycle legs whose mutants E1 to E5 are RED. Pass 2 ended at 0 defects and 0 smells. The worker then composed canonical at f58b5f6b under revision 4 of the composition clarification and composition note 2, removing the F-X301 decode memo in favour of the identity index, setting the F-X301 and F-X305 values the clarification lists, and adding the deterministic same-length replacement leg with M9 and L1 RED. Composition review pass 1 reproduced the F-X306-alone digest and the integrated page contents independently and ended at 0 defects and 0 smells. The writer amended the unpushed merge commit message to name its real second parent, and the review confirmed only the message changed. Final numerical, memory, public, typing, schema, WASM, archive, hash and pixel debt stays with the final sprint gate.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the F-X323 claim and the F-X286 composition, under the run-sprint dependency-prefix route. It actually passed the A306 controls RED before and GREEN after, mutants M1 to M11, D1 to D7, E1 to E5 and L1, the F-X305, F-X301 and F-X300 L8 controls on the composed tree, strict lint, format and prose, the WASM check, a hash harness with 49 entries matching, independent microscope passes 1 and 2 ending at 0 defects and 0 smells, and composition review pass 1 at 0 defects and 0 smells. The source is integrated at `6736fab4`, the squash of the reviewed worker head `4a96ae79`. The retained deterministic Engine slot that F-X323 clears and the F-X286 overlay composes with is in that source. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
