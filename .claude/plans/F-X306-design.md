# F-X306, Dedup PDF images and renumber fonts for a reusable deterministic engine

**Status**: approved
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
- [ ] Revalidate source pins, actual dependencies and shared file leases before claim.
- [ ] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [ ] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [ ] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [ ] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [ ] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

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

Recorded by the claude INT from the implementation start checks at claim Base 2107127b (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/F-X306-progress.md`, sha256 b2ff1a7b). No user decision changes. F-X300 is done at its provider checkpoint 77e10d34, so the plan's Dependency readiness note that it is pending is superseded.

**C1, image dedup and the F-X305 pair windows.** The F-X305 schedule stays unchanged, as for F-X301 (bfb11dfe). On the serial walk the identity lookup runs before any new decoder, reference, SMask or entry publication, as section I requires. On the F-X305 window route both members of a pair are decoded in `decode_pair` before `record` sees them, so the identity lookup runs in `record` after the decode and a repeated image still decodes there. Output is identical in every mode. Section I's lookup-before-decode wording and the A306-5 decode savings apply to the serial walk only, and A306-5 asserts its counts per mode: feature off, `force_sequential` and the window route. The F-X305 assertion at `crates/oxml-pdf/src/writer.rs:4298` to 4301 changes under both F-X301 and F-X306, because page 2 repeats an image from page 0. Whichever of the two integrates second reconciles the composed value against both clarifications and records it in its composition review. No decode saving is credited twice.

**C2, PNG predictor proof.** `try_pdf_png_stream` runs on the caller when a new image entry is published, once per identity, and the F-X305 decode jobs stay unchanged. A qualifying image has no alpha and no raw compression, so it forms no colour and alpha deflate pair.

**C6, private overlay pieces.** The DeterministicEngine omission endpoint, its constructor hooks and its census stay out of ordinary source and are owned by the F-X286 private overlay, which carries the composition amendment "S96.1 F306 DeterministicEngine", as for F-X308 (f95fa0d8). Shipping source adds only the engine slot and its lifecycle.
