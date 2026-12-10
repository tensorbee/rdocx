# F-X301, Share media and caller-font bytes through layout, export and output

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284

Canonical design approved by Root after the bounded independent reviews and whole-contract semantic closure. Delivery remains pending and unclaimed. No production lease or completion follows. The frozen proposal input is retained as nonauthoritative evidence under `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1`. Q-S961-03 keeps all26 stories in S96.1, Q04 keeps the original four TOC subjects and proof recovery, and Q05 requires F286 repair before close. No deferral or carry is selected.

F284's actual report is ranking/confidence evidence. Its old later-sprint scheduling recommendations are superseded by Q03, but its source refutations remain. Static loops and clone sites are not measured allocation counts, speedups or universal complexity proofs. Focused count/function diagnostics require a separate reviewed lease. Deciding timings and RSS run after composition, once under the original protocols. No product, native, compiler or oracle execution occurred during drafting.

## Problem

ImageData.data is public Vec<u8> at rdocx-layout/input.rs:52. PositionedElement::Image.data is public Vec at oxml-layout/output.rs:370, and paginator placement3770 clones it. FontFile.data is public Vec at font.rs:22, while output FontData.data already uses Arc at output.rs:558. EmbeddedFontSource already shares Arc and MediaRegistry64 already shares its media map across registry clones. ReusableEngineContext3150 retains images/fonts, so per-call repeated-copy claims require actual cache-state qualification.

Word HTML emitter444 base64-encodes an occurrence. PPT semantic export html.rs:638 validates physical image/type, hashes at662 even for inline mode and encodes again. Native lib.rs:411 has actual bitwise PNG CRC validation. Raster image painting1208 decodes per placement. These are work sites, not a measured4-to-6x/RSS benefit.

## Spec reference

HLD08 The PDF backend, The rasteriser, Shared picture decoding and Native Office font consumption. HLD04 Presentation semantic export resources and picture/package ownership. HLD10 Python API shape/font policy. HLD12 Embedded font acceptance and F286 full memory/mandatory-equivalence contract.

## Approach

Separate representation from reusable derived work. The full end-to-end sharing goal requires an explicit public choice: ImageData.data, PositionedElement::Image.data and FontFile.data becoming Arc<[u8]> changes existing Rust literals, mutation and return patterns. Q08 authorizes that migration direction. The exact declarations, caller migration and tests are selected below. A compatible private-only stage may share authentic selected bytes internally, but cannot claim to remove public per-placement Vec copies or finish the whole goal.

The approved full migration uses immutable Arc<[u8]> in those existing fields with unchanged names and semantics. Existing Vec constructors migrate explicitly through .into(), and edits replace the bytes rather than mutate shared payload. Do not add a forwarding wrapper, parallel AST or alternative public enum. Caller/embedded font order, exact byte/face/index/variation/synthesis, source aliases and F290 permission invalidation remain unchanged. Engine context equality can short-circuit equal allocation before actual byte equality only for immutable actual payloads. Public altered vectors/objects must not reuse a stale registry. Media registry identity includes current complete relationship mapping and bytes, not only stable MediaId.

Positive derived decode/hash/encoding results can be reused within an operation or the existing current engine resource owner. Keys require actual immutable byte identity plus content type and complete decoder/export policy. MediaId FNV is not collision-free. On unequal/unknown identity use exact bytes before reuse. No global unbounded memo, negative error cache, old-version root chain or omitted source/relationship/validation work. Decode once may avoid backend pixel work, but every mandatory current owner/type/admission/resource/first-error check and ordered diagnostic still runs before the same output point.

Reuse decoded pixels while emitting identical per-occurrence PDF objects/streams in existing order. PDF XObject dedup/resource renumbering/PNG pass-through are F306 output changes, not this story. Word HTML/PPT export can memoize the SAME successful bytes/encoding and exact asset hash/name after current validation. Inline mode may omit an unused SHA computation only after proving it has no validation/error/resource role and produces identical output. A faster CRC must retain the exact polynomial, range, mismatch cause and check order, with a real corrupt-CRC discriminator.

Every cache/registry retains only current resources, is invalidated on actual image/font/alias/type/relationship replacement and drops with its owner. Record key/Arc/index/decoded-buffer capacities, live alias graphs and last-owner/loan effects in F286, without renaming an optional endpoint mandatory. The unchanged failed LocalCell/BindingPieces and held All modes cannot be waived by media savings. Media/font nonactivation on the original F286 subjects is not zero cost or improvement. Existing repeated-resource subjects are separate functional/ownership companions. No new deciding RSS subject, cache endpoint or budget is added without a precise reviewed F286 amendment.

## Consumer map

| Rule | Entry points/outputs | Provider | Lifecycle |
|---|---|---|---|
| Bytes | Native Word/PPT layout inputs, Engine retained context, revision layout, positioned images | Actual package/shared caller/embedded payload | Same/new allocation, replacement, held result and reopen |
| Fonts | FontFile loading and manager additions/alias resolution | Actual physical selected face, F300 immutable base | Different caller overlays, same-byte replacement, F290 permission |
| Backend | PDF writer, raster image painter, Word HTML emitter | Same checked resource and ordered output | Repeated logo/alpha/crop/clip and invalid image |
| Export | PPT semantic HTML/Markdown picture, asset/inline modes | Actual owner relationship/type plus successful decode/hash/encoding | Repeated source, collisions, broken relationship and resource failure |

## Behavior contracts and evidence

| Surface | Exact boundary | Source | Discriminator |
|---|---|---|---|
| Public fields | Selected Arc<[u8]> migration at the documented minor-version boundary. No Python keyword/default change | input.rs52, output.rs370, font.rs22 | Existing Rust literal/mutation compile examples |
| Media identity | FNV MediaId plus full byte/type/policy qualification, collision-safe | output.rs:72, MediaRegistry64 | Same forced ID with different bytes/format |
| Font policy | Same physical font bytes/face/axes/synthesis and caller priority | FontFile/FontData, F290 keys/setters | Same label different font, alias/context changes |
| Errors/output | Same admission, source, resource, diagnostic order and output bytes | PPT html638-676, raster1208, Word emitter444 | First invalid repeated image, corrupt CRC, alpha/type mismatch |
| Lifetime | Only current resource payload/memo, actual held result retains what it owns | Engine3150 and existing F286 graph controls | Drop document before held result, replace image/font, N/4N |

## Dependency readiness

Formal dependency is completed F284. F286 memory comparison is a required test provider with actual failures, not assumed completion or a new formal edge. F300 shares font-source ownership, F305 consumes immutable prepared resources, F306 owns intentional PDF changes and F308 owns compressed font representation. Their source leases/assumptions must compose before claim and final gate.

## Acceptance criteria

| ID | Setup | Expected | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A1 | Repeated logo/selected caller font | Fewer actual payload copies with exact output/physical face | Native/Python/CLI | media_bytes_share_without_output_change | Hash/font/corpus |
| A2 | Forced identity collision and byte/type/policy change | No wrong cached content or stale result | Registry/backend/export | media_memo_requires_complete_current_key | Schema/consumer union |
| A3 | Repeated valid and first invalid media | Same current checks/errors/diagnostics, positive work reuse only | All outputs | media_memo_keeps_validation_and_first_error | Installed exports/decoders |
| A4 | Held/clone/edit/revision/reopen | Same actual payload ownership and values | Native/Python | shared_resources_preserve_held_results | F286 loan/COW/history |
| A5 | Inline/assets and CRC corrupt control | Exact hash filenames/base64/order/refusal with reduced work | PPT/Word export | encoded_resource_reuse_keeps_all_bytes | Full semantic export |
| A6 | Public types/API | Explicit approved migration or unchanged current signatures, no accidental break | Rust/bindings/wasm | Literal/typed/runtime consumers | Native compatibility/package/typing |
| A7 | Final composed source | Complete equivalence before calibrated memory/RSS, no hidden retaining replacement | F286 | Existing full comparator/activation controls | Unchanged F286 protocol |

## Test matrix

| Case | Modes | Expected | Rejects |
|---|---|---|---|
| C1 | One/many logo placements, RGB/alpha, crop/clip/revision | Identical pixels/PDF bytes and real copy/decoder counts | Per-placement copies hidden by entry counter |
| C2 | Same ID different bytes and same bytes new Arc | Collision-safe current output | MediaId or pointer alone as authority |
| C3 | Different physical face under same label, aliases and policy | Same selected face and invalidation | Label-based font sharing |
| C4 | Inline versus assets, invalid CRC/type/relationship | Exact old error and asset order/name | Skipped mandatory decode/validation |
| C5 | Held result and final root drop/replace | Same live values and honest capacity graph | Global memo/history retaining old payloads |

## Rejected alternatives

No silent public Vec migration, wrapper-only API, unbounded global media memo, MediaId-only hit, cached failure, decoder-as-Source substitute, whole-endpoint mandatory rename, PDF object dedup/renumbering or universal copy/RSS reduction claim.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Named repeated-resource/collision/error/held cases in existing modules | Actual old copy/processing work and complete semantic GREEN |
| local scoped | regression | Existing image/alpha/font and semantic export controls | Same bytes, selected physical faces and first errors |
| final sprint | regression | Native/Python/CLI output/hash/pixel/typed consumers | Full ordinary artifact applicability |
| final sprint | regression | F286 final composition | Exact all-mode equivalence, calibration/history then RSS |

**Test gate**: regression with the hash harness unchanged, plus F-X286 memory comparison.

## HLD impact

- docs/hld/03-architecture.md: actual resource ownership and current engine lifetime.
- docs/hld/04-opc-and-packaging.md: semantic export validation and source/resource keys.
- docs/hld/08-rendering-spec.md: byte/derived sharing without output object changes.
- docs/hld/10-bindings-spec.md: chosen public field migration/defaults and held values.
- docs/hld/12-testing-strategy.md: real copy/processing/memory and exact output checks.

A public migration would additionally update existing API documentation and caller code under an explicit amended worklist, not an unreviewed mechanical sweep.

## Risk routing

Layout, public API, cached facts, parser/serializer, binding and performance rows add exact physical font/media/collision/error provenance, all actual publishers, immutable/mutable owner agreement and held/fresh/reopen. Public migration earns strict native compatibility, external literals, typing/wasm/package. F286 calibrated/history/RSS and deterministic hash/pixels remain final once.

## Hash harness

Expected unchanged, including PDF object ordering/names, raster, HTML/Markdown text and asset names. Any delta is unexplained and blocks this neutral story. F306/F307 intentional output deltas remain separate.

## Implementation checklist

- [x] Select exactly three public Arc<[u8]> fields and the explicit minor-version migration boundary.
- [x] Pin every actual copy and processing consumer with current-state diagnostics.
- [x] Close complete positive memo keys, invalidators, capacity and error schedules.
- [x] Implement no duplicate AST/history or mandatory-read skip.
- [x] Prove same bytes/physical fonts/held behavior with actual work sensitivity.
- [ ] Reconcile F286 final-source overlay/accounting and all final gates.

## Open questions

| ID | Affected rows | Recommendation | Status |
|---|---|---|---|
| Q-S961-08 | A1/A6 | Full sharing needs an explicit pre-1.0 owned-field compatibility choice. Preserve current fields unless an Arc<[u8]> migration with existing-caller updates is expressly approved. Private-only sharing cannot claim full per-placement savings | Approved by the user in the consolidated answer. Technical closure remains required. |
| FACT-A301-1 | A2/A3/A7 | Close actual decoder/export key and resource/first-error schedule, retained capacities and F286 applicability | Source-closed by the selected sharing, derived-work and registry contracts. Actual implementation/final controls remain due |
| FACT-A301-2 | A5 | Prove unused inline hash and CRC optimization preserve the actual validator and byte range | Source-closed by selected exact unused-hash and CRC contracts. Actual controls remain due |

## Draft closure and source custody

Backlog test gate, verbatim: regression with the hash harness unchanged, plus F-X286 memory comparison.

Actual current source paths and SHA256 values are in `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1/SOURCE_PINS.json`. Revalidate at claim. The original11 contracts, F291 Equal-output and F294 comparison ownership, F285 numerical protocols and F286 all-mode memory/mandatory-authority obligations remain unchanged. No missing factual discriminator is a user mechanism preference. The selected later closure sections approve the finite design. Actual implementation readiness, proving controls and final acceptance remain required without dropping registered scope.

Q-S961-08 decision. Authorize immutable Arc byte storage for the public image and caller-font fields, subject to exact caller migration and compatibility tests.

The field at `oxml-layout/src/output.rs:558` is the PDF embedding
`FontData.data`, which already uses Arc. Distinguish it from the caller's
`FontFile.data` at `oxml-layout/src/font.rs:26`. The image inputs and
positioned image variant are distinct boundaries. Charge the initial
Vec-to-Arc conversion and any retained original bytes separately from
later Arc clones. Use actual owner identity and byte equality to show
reuse through rendering, export and held layout output.

Restart admission currently charges image Vec capacity through
`rdocx-layout/src/engine.rs:8355`. Groups also charge the capacity of their
element vectors times the element's target size. An Arc slice exposes
length, and the enum's layout can change. Before migration approval,
reconcile these changes with F-X300's logical restart quota and F-X286's
physical ownership accounting. Cover an old Vec with spare capacity and
an aliased image held in multiple layout positions. A shorter charge must
have an explicit contract and a boundary control because it can change
which restart payloads are admitted.

The bounded declaration and consumer proposal has an independent clean
source review in `../reviews/F-X301-public-arc-contract-pass-1.md`.
Its authenticated packet is
`.claude/scratch/S96.1-design-inputs/f-x301/public-arc-contract-1`.
The exact migrated declarations are Word layout ImageData.data,
PositionedElement::Image.data and FontFile.data, each Arc<[u8]>.
The separate PPT renderer MediaData.bytes and Word HTML ImageData.data
remain their own owned-byte boundaries.

At borrowed package and Python byte ingress, construct the Arc slice
directly from the selected bytes at the existing validated insertion.
For a tiled PPT picture, convert once after its current probe and tile
budget checks, then clone that owner for its actual tiles. Cross-picture
reuse and selected-face owner recovery need their own complete identity
and lifetime contracts.

The private caller-font loader can register the selected Arc slice using
fontdb Source::Binary with an outer Arc that owns the existing slice
handle. Preserve face registration order, aliases, source priority and
the real additional-font rebuild. Keep new_with_fonts' existing public
owned-Vec signature and convert those values once in their original order.
The existing font_data_for_face materialization copy remains visible until
an exact current-source-to-owner bridge closes. No erased trait object can
recover that payload owner implicitly.


## Selected sharing and accounting contract

Root adopts the following finite technical contract under Q-S961-08. The
complete source proposal, callable details and discriminators are retained in
`.claude/scratch/S96.1-design-inputs/f-x301/sharing-accounting-closure-1/REPORT.md`
(SHA256 `c32a1329568b1251cd464045dec2be10aecbb0c22ce7a6f2d1f257de3c176d0d`).
The actual independent review is
`../reviews/F-X301-sharing-accounting-contract-pass-1.md`, with zero defects,
smells and nits. This selection supersedes the earlier open accounting and
cross-picture/source-owner alternatives. The later whole-contract approval below includes derived work and the separate
Engine registry. Nothing ran during this selection.

### Restart charge and compatibility

Select the three public Arc slice fields already specified. Replace each
retained image occurrence's old Vec capacity charge by its pinned Arc backing
allocation request reservation A(len). Preserve content_type capacity and all
actual page, element, Group and MarkedContent vector capacity terms using the
new compiled target type sizes. Do not count the inline Arc handle twice.
Charge each occurrence even for shared owners. Physical unique-allocation
accounting separately records one backing and every actual edge.

This is an intentional internal logical admission policy amendment. Historical
Vec spare capacity is unavailable and will not be reconstructed. Either lower
or higher admission can result. Keep the same64MiB aggregate byte limit,
5,216 aggregate entries,1,024 restart entries, all other limits, admission and
error ordering, and cold fallback. A boundary witness must label any changed
admission as expected under this policy. Both ordinary and F286 omission paths
use the same final policy. This does not normalize the28 mandatory ID failures,
302-byte failure or held All modes.

In existing engine.rs, private
`pub(crate) fn shared_image_request_bytes(len: usize) -> Option<usize>` computes the
checked layout of the pinned Arc counter prefix extended by
`Layout::array::<u8>(len)`, then padded to alignment. Derive the prefix from
two actual AtomicUsize layouts and the pinned repr(C,align(2)) layout.
The authenticated current target prefix is16 bytes aligned8. Do not guess
PositionedElement size. Overflow maps to unfit via usize::MAX, never a new
document error or understated charge. This reserves a logical constructor
request, not allocator usable bytes or RSS. Other constructor/compiler domains
need applicable source before an exact request claim. F300 consumes the stored
restart scalar plus its separate owner metadata reservation, without repeated
deep census or subtraction of shared image payloads.

A1/A4/A6/A7 controls include actual old capacity=L versus capacity>L, empty
and aliased image owners, nested Group/MarkedContent, actual old/new type sizes,
exact byte and entry boundaries, overflow, cold/retained equality, held roots
and unchanged ordinary/private equivalence. Actual implementation and layouts
remain pending.

### PPT picture conversion lifetime

Select a private `PictureByteOwners<'a>` in existing rpptx-render/src/lib.rs,
with `media: &'a HashMap<MediaId, MediaData>` and
`owners: HashMap<MediaId, Arc<[u8]>>`. It owns real conversion reuse across
background, stretch, tile and image-fill consumers within one immutable
layout_resolved_slide_with_diagnostics call. Construct it after existing group
graph admission. Pass it through the existing private lower_shape,
lower_picture, lower_tiled_picture and picture_image functions.

Its `fn image_bytes(&mut self, id: MediaId, selected: &MediaData) -> Arc<[u8]>`
requires the same selected borrowed map object before a hit. A foreign selected
object gets an uncached conversion. At the original copy demand, create one
Arc from actual selected bytes. Optional try_reserve failure returns that
required output owner without caching or introducing an error. The map has
at most demanded distinct map slots, drops with the call and retains no prior
input history. Returned pages own their payloads independently.

Every original media lookup, source/type, crop, geometry, opacity, clip and
per-occurrence error remains in place. Tile probing, overflow,4,096 element
and64MiB logical tile-byte guards precede conversion. Zero emission does no
conversion. Stretch invalid bytes retain their old backend boundary. This
memo certifies byte conversion only. It does not certify decoder success,
merge output elements or deduplicate PDF objects. Equal IDs across maps or
mutable sources are not identity proof.

A1-A4 controls compare complete ordered output before real copied-byte work,
including one selected media across background/stretch/fill/tile, second
invalid crop/budget after a valid hit, foreign same-ID source, new maps,
zero tiles, optional reservation decline, input drop with held page and final
payload release. Old Vec literal compilation failure is compatibility evidence,
not the intended semantic-before-work RED.

### Caller font registration and lifetime

Select this private existing helper signature in font.rs:

```rust
fn load_caller_font(
    db: &mut fontdb::Database,
    aliases: &mut HashMap<String, Vec<fontdb::ID>>,
    families: &mut HashMap<String, Vec<fontdb::ID>>,
    memory: &mut HashMap<fontdb::ID, Arc<[u8]>>,
    family: &str,
    data: Arc<[u8]>,
)
```

Register once through actual fontdb Source::Binary owning an Arc clone of the
slice handle. Capture actual returned registration IDs only for byte ownership.
Keep the original before/faces().skip(before) enumeration and alias/priority
order. Seed existing memory_face_data only for returned IDs with the actual
registered Binary source. Invalid associations decline to the old materializer.
No family label, hash, unrelated numeric ID or downcast supplies authority.

Keep public new_with_fonts' owned Vec signature and convert once per original
ordered input. Transfer constructor associations after actual base construction.
Rebuild uses a local new map and commits it at the same successful database
publication point. Preserve constructor rows only for actual base-caller
membership, matching old/base Binary source allocation and face index and exact
source byte-owner address/length. Additional rows use actual new registration
IDs. Earlier failure leaves the old manager untouched. Embedded loading stays
its existing distinct policy.

Use private `fn binary_source_owns_bytes(db: &fontdb::Database,
id: fontdb::ID, owner: &Arc<[u8]>) -> bool`, requiring actual current Binary
source, nonempty owner, same data address and length, with the registration
provenance above. Retain_current_fonts still performs all old LoadedFont,
FontId, shaping and coverage work. Additionally retain only producer-linked
current caller byte-owner rows. Derive the current ID set once from actual
caller family/alias maps, without a persistent registry or per-row family scan.
Font_data_for_face keeps its selected face/index and old unseeded fallbacks.

Equal-value new Arc inputs retain existing no-op behavior without promising
ptr_eq with the new caller allocation. Byte/order/source replacement rebuilds
and drops stale rows. Alias-only updates and F290 permission invalidation keep
their old semantics. No association crosses managers. Held FontData retains
its own owner. A1-A4/A7 controls cover actual priority, TTC index sharing,
unused caller across pruning, constructor across rebuild, changed/recycled IDs,
invalid source, aliases, held results and final root release. Real ingress,
source-wrapper and map costs remain visible.

The later selected derived-work and registry contracts close FACT-A301-1/2
with exact callables, policy, error and omission schedules.
No implementation, source lease, provider completion or final memory/timing
credit follows from this finite technical selection.


## Rust compatibility and release-version boundary

The selected migration is a deliberate Rust source break under the user's
answered compatibility choice. It must not be described as a compatible patch
or published under the currently tagged minor line. Local tag inventory
contains v0.17.0 and rpptx-v0.15.0. These local refs establish version identities,
not remote publication or final release approval.

The next compatible release boundary for this selected source break is at
least stable-family0.18.0 and, for the affected shared public neutral types,
incubating-family0.16.0 under the existing family release policy. Preserve the
current package-family membership and minimum Rust1.93. No MSRV increase is
justified by this representation. The later authorized release preparation
must reconcile every actual package/dependency/Python carrier and archive
against its exact reviewed selected family version. No package version, tag,
push or publication is changed by this design paragraph.

Native compatibility controls deliberately include both old source usages
which cease to compile at the documented boundary and updated concrete
construction/read/mutation/owned-return examples which must compile. Compile
failure of an old Vec literal is expected migration evidence, never functional
RED. Python argument/default/return types and visible Word/PPT output remain
unchanged and require their own runtime/typing tests. Existing WASM exports,
CLI operations and downstream native clients must compile in their actual
recipes after explicit migration, without a parallel compatibility AST.

The release holds, privacy qualifications and separate final approval at the
reviewed release SHA remain in force. This version policy neither completes
implementation nor supplies archive/SemVer/publication evidence.


## Selected output-neutral derived work

Root selects the concrete derived-work contract in
`.claude/scratch/S96.1-design-inputs/f-x301/derived-work-contract-closure-2`,
REPORT SHA256
`b9052b3cbe06bb56e30d32fbf3adf0ca20c7a69d00b97f6d9c31475a31b736b0`.
Actual independent review1 found the PDF callback-loan gap. Affected review2
`../reviews/F-X301-derived-work-contract-pass-2.md` closes it with zero defects,
smells and nits. Unaffected raster/text/CRC conclusions keep their original
review scope. Original packets, failed review and metadata applicability are
retained. FACT-A301-1/2 are source-closed for these finite mechanisms. The
separate Engine media-registry reuse contract is selected in the whole
closure below. No code, decoder, exporter or test ran during this adoption.

### PDF decode result sharing

Select existing image.rs private ImageDecodeMemo, with one HashMap row per
MediaId bucket. Each row OWNS source Arc<[u8]>, MIME String, selected
ImageDecodeRoute and Arc<DecodedImage>. The enum is Png/Jpeg/Emf/Other.
Factor current decode_image branches into exact private
`image_decode_route(&[u8], &str) -> ImageDecodeRoute` and
`decode_selected_image(&[u8], ImageDecodeRoute) -> Option<DecodedImage>`.
Keep decode_image's public/current signature and compose those same functions.
Other retains decode_png_or_other. Do not add probes or validators in factoring.

Memo::get_or_decode(&mut self, MediaId, &Arc<[u8]>, &str)
returns Option<Arc<DecodedImage>>. At EVERY actual nonempty occurrence evaluate
the current route at the old decode point. A hit additionally requires exact
MIME/route and actual immutable Arc identity or complete byte equality.
MediaId alone is not authority. A miss runs the complete old decoder.
None is never cached. Some moves the old RGB/alpha buffers into an Arc.
Only after success may optional map/MIME reservations enroll the owned key.
Decline returns the successful result uncached. A positive collision replaces
only its bucket. Count exact byte comparisons and all actual misses.

The unchanged public walk supplies only short callback loans. Capture no such
loan in the memo or ImageEntry. The key's Arc clone and owned MIME are the
complete concrete transport. Each occurrence entry retains only its decoded
Arc and old refs/index/SMask data. Preserve empty-text ordinal skip, old alloc
calls and image_map insertion after decode success. Explicitly drop the memo
when collection ends, before later emission. Occurrence entries retain their
own decoded edges until the old vector drops. The input owns encoded bytes
throughout, and the memo adds no encoded payload copy or historical source.

Preserve each original PDF image/ref/SMask/compression/placement/order.
No XObject dedup, resource renumber or PNG passthrough is attributed to F301.
Current backend PNG's CRC/filter/palette/gray/alpha behavior stays distinct
from strict semantic validation. A decode memo is never Source, Field or
resource admission for another layer.

### Bounded raster preparation reuse

Use one private RasterImageMemo<'a> per actual public raster operation, with
one recent successful source Arc/MIME borrow, route and Arc<Pixmap>. Factor
only the actual current image decode/conversion block into
`prepare_image_pixmap(&[u8], ImageDecodeRoute) -> Option<Pixmap>`.
Memo::image(&mut self, &'a Arc<[u8]>, &'a str) returns Option<Arc<Pixmap>>.
Recompute route and require exact MIME/route/Arc-or-byte equality before hit.
Preserve the original zune JPEG RGBA/dimension, premultiplication, DeviceGray
and zero-dimension order. Do not silently repair old gray-alpha behavior.

Thread one explicit input lifetime and mutable memo through existing private
render_selected_pixmap, render_page_to_pixmap_with_background,
render_elements, render_image and encode_tiff, as defined in the packet.
Create it after existing request/page admission, never by a pre-scan.
Recursive groups/marked content share only this call's memo. Preserve all
opacity/layer/mask/empty-data short circuits and EVERY actual occurrence's
geometry, clip, transform, bilinear painting and background. Reused pixels
stay immutable. F305 encoders do not share this mutable owner across workers.

A success replaces the single slot. A,B,A may prepare three times.
A,invalid,A prepares A and attempts invalid, then hits A. Invalid is retried
every time. Old retained pixels coexist with new preparation until success,
and that real peak/scratch is charged. Drop the memo at public return/error.
Returned output retains only its normal encoded buffers, no decoded cache.

### Word and PPT encoding

In existing Word emitter.rs select private InlineImageEncoding<'a> owning an
immutable actual image-map borrow and HashMap<&'a str,String> encoded text.
Its image<'m>(&'m mut self, relationship: &str) returns
Option<(&'a ImageData,Cow<'m,str>)>. Select the actual get_key_value row and
borrow that MAP key, never temporary accepted-view text. Encode first demand
with the existing base64 primitive, optional storage decline returns its
actual owned text. Scope HTML and Markdown to their separate public calls.
Thread through each actual paragraph/run/table traversal. Preserve their
independent escaping, field/accepted/deleted/control, inline-before-anchor,
inline_images=false and Markdown HTMLCode/omission policies. Every occurrence
still writes its complete output text. Native source/chart/relationship and
MHTML/EPUB/SVG downstream work remains unchanged.

In existing PPT SemanticExporter select a private current-part text map.
Each row has actual borrowed bytes, owned MIME, inline mode and produced text.
Keep picture_image_at and its real owner/multiplicity/type/relationship/part
checks, extension/sniff/MIME and FULL validate_semantic_picture on EVERY
occurrence. Only then call private picture_derived_text, requiring exact
part/mode/MIME and actual immutable byte identity or complete equality.
Optional storage decline returns actual text uncached. No failure or
cross-export history is retained.

Inline text remains the original base64. Move SHA256 and64-hex formatting to
ASSET mode because their inline result is unused and supplies no admission.
Assets retain the exact hash bytes, name construction, contains/insert/push
first-winner and original Vec output copy at every old demand point.
Do not replace existing resource collision policy with a new digest rule.
Keep per-occurrence HTML/Markdown escaping, diagnostics/traversal and atomic
no-overwrite publication. A previous valid picture never admits a later bad one.

### CRC and proving controls

Replace only the two existing bitwise PNG CRC folds, PPT semantic validation
and Word EPUB, by private compile-time256-entry reflected-polynomial tables.
Keep initialization/complement, exact chunk type+payload slices, stored CRC
comparison, APNG and IEND/trailing first-error order. Every original byte and
chunk check still executes. Each table is1KiB of static data, not a validation
memo or dynamic cache. Do not import this stricter policy into backend PNG.

Select the packet's finite existing-carrier controls and exact source work
predicates: complete outputs before decoder/encoding/SHA/CRC work assertions,
forced-ID/MIME/policy collisions, old permissive backend versus strict export,
positive/invalid/replacement sequences, raster A/B/A, all crop/alpha/mask/group
placements, optional reservation decline and real key/result drop edges.
PDF key Arc/MIME costs and post-collection drop are additional D1 controls.
For a stable admitted repeated source with storage success, actual decoder
preparations are1. Invalid repetitions execute H attempts. Other collision/
replacement histories count their actual misses, without a universal once claim.
Word encoding is once per demanded current map row, PPT asset SHA once per
stored successful association and inline SHA0 with full validation retained.
CRC performs one table fold per byte in place of eight bit iterations.

Charge all actual maps, key/MIME/text capacities, encoded-source Arc edges,
decoded Arc controls, unique pixels/RGB/alpha and pending replacement scratch.
Shared payload is counted once physically, with every edge. Operation memos
add no Engine endpoint or public resource limit. Actual implementation, scoped
semantic-before-work RED/GREEN, implementation microscope and every original
final hash/pixel/corpus/public/typing/WASM/package/F286/numerical gate remain.
The Engine registry retained-owner/omission extension is selected below.


## Whole-contract approval and Engine registry selection

Root selects the complete current Engine registry contract in
`.claude/scratch/S96.1-design-inputs/f-x301/engine-media-registry-contract-2`,
REPORT SHA256
`4ff6c6c4885da1ca8cf982d6833c649bba8b416a6452f36ea9ef729760b6e796`.
The original source contract review found D301-R1, a missing sibling-module
accounting callable. Its real affected successor review
`../reviews/F-X301-engine-media-registry-contract-pass-2.md` has zero defects,
smells and nits. Original packet/review1 remain unchanged. The following
selected technical clauses, including exact private APIs, sole Native policy
transport and final evidence boundary, are normative. Proposal wording in the
retained author packet is selected by this paragraph. It is not a runtime pass.
The matching F286 amendment below its existing plan is part of this selection.

## Actual remaining work

MediaRegistry::new at rdocx-layout/src/input.rs74 delegates to the actual with_hasher algorithm at161. It creates the missing-ID entry, sorts the complete input map by bytes/MIME/relationship key, hashes each supplied image, probes collisions and constructs relationship/media maps. Engine::measure_content calls it at engine.rs4333, and each layout_transaction calls it at4765. A whole layout can invoke the latter again for references and page-restarted notes at4570/4597/4628. None of those calls reuses the complete mapping currently retained by a prior call.

ReusableEngineContext retains input.images at engine.rs3173/3268 and compares the complete map at3378. It is not a retained MediaRegistry and does not remove the sorting/hashing above. More importantly, a successful measure_content can use another input without updating that whole-layout context. Registry admission therefore cannot use retained_context_matches_full or a paragraph-context match as its sole image key.

Propose one private last-successful registry owner per Engine, with an explicit complete image-map snapshot and immutable mapping base. Every actual layout transaction still gets its own fresh capture. No global source, public policy flag, retained layout model, history list or borrowed callback key is required. Native Document's uncached measurement creates a fresh Engine at document.rs51434, so it cannot gain cross-call reuse from this alone. Direct reused Engine measurement, reusable Native layout engines and within-operation retries are actual consumers. Do not report every Native measurement as a warm hit.

## Exact immutable base and result-local capture

In existing input.rs introduce one concrete crate-visible base, not a public replacement API:

```rust
pub(crate) struct MediaRegistryBase {
    relationship_ids: HashMap<String, MediaId>,
    media: HashMap<MediaId, ImageData>,
    missing_id: MediaId,
}

// Existing public type, private representation changed only:
pub struct MediaRegistry {
    pub(crate) base: Arc<MediaRegistryBase>,
    scoped_relationship_ids: Option<HashMap<String, MediaId>>,
    scope: Option<String>,
    picture_draw_owners: Arc<Mutex<PictureDrawOwners>>,
}

impl MediaRegistry {
    pub(crate) fn from_base(base: Arc<MediaRegistryBase>) -> Self
}
```

Move the existing with_hasher result maps and missing_id into this base. Keep the existing generic function, its actual production MediaId::from_bytes and existing forced-collision test callers. Its entire sort/hash/probe body and winner rules remain exact. No new hasher parameter, trait, generic definition, alternate algorithm or arbitrary registry installation is added to Engine.

Public new, Clone, id_for_relationship and media signatures remain unchanged. media returns the same borrowed HashMap type from base.media. Root already selected Arc<[u8]> for ImageData.data, which this proposal consumes. ImageData and its MIME remain actual current values. The base never contains scope, PictureDrawOwners, a Mutex, checkpoint, diagnostics or cached VML owner history.

from_base builds a ROOT wrapper with scoped_relationship_ids=None, scope=None and a BRAND NEW empty Arc<Mutex<PictureDrawOwners>>. It does not clone a prior wrapper or clear a shared capture. A normal registry Clone inside one transaction continues to share that transaction's capture, as before. scoped_to_part at input.rs109 filters the CURRENT effective relationship map, not unconditionally the global base. It produces the same stripped keys, overwrites scope with the same requested string, and shares the immutable base plus the CURRENT transaction capture. Preserve behavior even when scoped_to_part is called on an already scoped registry. No unrelated outer mapping is resurrected.

Preserve the existing public Debug field view with an explicit implementation if the private representation would otherwise expose new base wrappers or cached source data. Print the prior relationship_ids/media/missing_id/scope/picture_draw_owners fields in their original order, using the effective current relationship map. HashMap iteration order remains its existing unspecified property. No new raw source snapshot appears in Debug. Engine currently does not implement Clone, and this proposal does not add it.

### Cold algorithm and diagnostic invariants

- Hash the empty slice for missing_id, seed the empty-byte/empty-MIME record first, then perform the actual original sort by image bytes, MIME and full relationship key.
- Preserve collision probing with wrapping_add and actual equality of bytes. Equal bytes with different MIME still use the deterministic first selected media record's MIME. The missing empty-byte record can win for an empty image exactly as it does today. Do not change dedup to byte-plus-MIME equality or normalize MIME/key case.
- Preserve every full key, including story_id followed by NUL followed by relationship ID. Same numeric rId in another story is a different relationship mapping.
- Preserve id_for_relationship's missing sentinel, id_for_relationship_with_diagnostic's exact related-story wording/dedup, and every actual record/replay/checkpoint operation. The new base does not validate an image or replace any decoder, physical relationship lookup, Source, Field or XML authority.

### D301-R1 successor: concrete private-field accounting seam

Successor author: cell_picture_review, normal source-only remediation after the actual independent pass1 ended1defect/0smells/0nits. Original packet and review remain unchanged. This fixes only the missing sibling-module accounting callable. No source, runtime or canonical policy is changed.

MediaRegistryBase remains crate-visible with PRIVATE fields in input.rs. Add this substantive immutable method IN input.rs, where its real fields are accessible:

```rust
impl MediaRegistryBase {
    pub(crate) fn checked_retention_terms(&self) -> Option<(usize, usize)>
}
```

Return `(base_bytes, base_slots)` from the completed actual constructor-produced maps. No fresh wrapper/capture, map rebuild, mutable field getter, cached global scalar or guessed map layout. The byte scalar is the checked sum of:

1. The pinned-source logical Arc allocation REQUEST for this ACTUAL compiled MediaRegistryBase layout, using its own checked AtomicUsize-prefix/align2/extend/pad computation. That request includes Self's inline two HashMap controls and missing_id. Do not add those controls again.
2. `relationship_ids.capacity() * size_of::<(String, MediaId)>()`, plus each actual retained relationship key String.capacity().
3. `media.capacity() * size_of::<(MediaId, ImageData)>()`, plus each actual ImageData.content_type String.capacity() and `shared_image_request_bytes(image.data.len())` for EACH actual retained media occurrence, including the sentinel. Its Arc handle is already in ImageData's entry layout.

`base_slots = relationship_ids.len() + media.len()` with checked arithmetic. Lengths/capacities are actual private map values at optional enrollment. HashMap control/bucket allocator overhead beyond the declared logical capacity formula remains actual physical census, not fabricated into a request proof. The maps remain immutable after construction, so these returned scalars have no later mutation/invalidation epoch.

Close the helper's sibling visibility explicitly too: the already selected pure `shared_image_request_bytes(len:usize)->Option<usize>` remains in existing engine.rs, with identical checked request semantics, but is declared `pub(crate)`. input.rs calls `crate::engine::shared_image_request_bytes`. This is an internal free accounting function, not an Engine/registry constructor or a public Rust API. No Engine value, mutable borrow, initialization, global selector or callback is involved. Engine's preexisting selected image/page charge callers retain the same body and result. No new generic/trait/module/file or second request policy is added.

Engine's real `RetainedMediaRegistry::try_for_images` borrows the exact actual cold wrapper's Arc base and calls `base.checked_retention_terms()?` ONCE during optional retained-owner construction. Its own accessible snapshot contributes `size_of::<RetainedMediaRegistry>() + images.capacity()*size_of::<(String,ImageData)>()`, actual snapshot key/MIME capacities and the same image-data request per occurrence. Add returned base_bytes. Add images.len to returned base_slots. All sums/conversions are checked. No need for Engine to inspect either base map or create from_base solely for accounting.

This division avoids double counting: RetainedMediaRegistry inline includes its snapshot HashMap control, one base Arc HANDLE and stored bytes/slots. Base allocation request separately includes Self and its two map CONTROLS. Map entry allocations and String/data requests are separate declared terms. No Arc handle is added twice, and equal/aliased payloads remain deliberately reserved per occurrence under the previously selected logical policy. There is no new cap or different physical/RSS interpretation.

On overflow, unknown applicable request, or any existing optional snapshot reservation failure, return None and drop partial optional key state. The actual already constructed current MediaRegistry wrapper still supplies cold-correct rendering. No source/Field/parser/read/diagnostic/product error is introduced, suppressed or moved. Under EngineMediaRegistry omission never call this optional accounting method or build a retained snapshot. The actual ordinary cold registry remains necessary operation-local work.

Store only the completed combined bytes/slots in RetainedMediaRegistry. Every subsequent queue retirement, aggregate check, transfer, hit and success publication consumes those stored scalars. No base/snapshot map walk, formatting, data-byte scan, HashMap reconstruction or repeated request census occurs per queue insertion. Scalar retirement cannot resurrect a retired owner.

Affected controls extend the previously named registry carriers: actual constructed empty/sentinel and nonempty/collision maps return exact terms from their OWN actual capacities, Engine combined charge equals independently assembled declared scalar terms without reading private fields in Engine production, per-occurrence alias charges and distinct MIME capacities are preserved, checked failure declines retention while current output succeeds, full-cap exact/one-over retirement rules unchanged. Count exactly one actual base accounting pass for a cold optional enrollment and zero on a retained hit or queue-only scalar check. input.rs unit tests can inspect their own fields, while Engine tests call the crate-visible method. No test-only visibility across crates or mutable base escape is assumed. All are unexecuted.

## Exact Engine key and staging

Add these private concrete owners in existing engine.rs:

```rust
struct RetainedMediaRegistry {
    images: HashMap<String, ImageData>,
    base: Arc<MediaRegistryBase>,
    bytes: usize,
    slots: usize,
}

enum MediaRegistryStage {
    Unprepared,
    Retained,
    Prepared(RetainedMediaRegistry),
    Declined,
}

// New private Engine field:
retained_media_registry: Option<RetainedMediaRegistry>

impl RetainedMediaRegistry {
    fn matches_images(&self, images: &HashMap<String, ImageData>) -> bool
    fn try_for_images(images: &HashMap<String, ImageData>,
                      base: &Arc<MediaRegistryBase>) -> Option<Self>
}

impl Engine {
    fn registry_for_images(&self, images: &HashMap<String, ImageData>,
                          stage: &mut MediaRegistryStage) -> MediaRegistry
    fn publish_media_registry(&mut self, stage: MediaRegistryStage)
    fn retire_registry_over_budget(&mut self)
}
```

The complete key is exact map length, every full relationship key, current MIME and immutable bytes. matches_images performs actual map lookup for every retained key, exact MIME equality and either Arc::ptr_eq or full byte equality for data. It makes no source inference from pointer, hash, MediaId, model equality, paragraph context or input object address. New equal-byte allocations may match after equality. A changed relation, new/removed unused entry, same-length byte edit or MIME-only change cannot hit merely because the resulting drawn pixels happen to be equal. The fixed production hasher policy is the current constructor, not a captured function supplied by a caller.

try_for_images is called only with the base of the actual cold MediaRegistry::new(images) just built by registry_for_images. It is not a public constructor for arbitrary key/base pairs. Allocate the optional image-key map with try_reserve, copy each key and MIME through checked/fallible String reservations, and Arc::clone each actual selected immutable byte handle. Any failed optional reservation drops the partial snapshot and returns None. There is no encoded payload copy under the selected Arc representation. This explicit key duplicates metadata/edges already present in some whole-layout contexts, because measurement has no guaranteed current whole-layout context. It is an optional media snapshot, not another OOXML model or Source certificate.

registry_for_images behaves as follows at EACH old registry-construction point:

1. A Prepared stage may reuse its base only after matches_images against this actual input. It returns from_base with a new capture. A mismatch drops that stage and follows the cold path.
2. Otherwise the actual retained owner may be reused only after the same complete matches_images. Set stage=Retained and return from_base, again with fresh capture. If a previously Retained stage no longer matches, do not trust that label.
3. On a miss run MediaRegistry::new(images), including the complete old cold algorithm. Only after that successful actual construction attempt try_for_images on its exact base. Set Prepared or Declined accordingly, and return the actual current wrapper regardless of optional enrollment. An unknown/declined cache never changes layout error behavior.

The immutable key is owned. No source loan crosses a callback or public return. There is only one retained owner and at most one staged replacement. A collision does not append another version or retain the old owner through a successor link. No source pointer registry or scalar epoch is created.

## Exact operation placement and success/refusal

### Whole layout

Create a LOCAL stage=Unprepared in layout_inner when existing pending paragraph/table/header-footer work is established at engine.rs4548, after the existing semantic/sequence/font/line-number preparation. Add `stage: &mut MediaRegistryStage` as the final parameter of the existing private layout_transaction. Pass the SAME local stage at its three actual call sites4570/4597/4628. No public layout signature changes.

At layout_transaction4765 replace only MediaRegistry::new with self.registry_for_images. Keep note_labels and actual Source node registration BEFORE this call at4748-4764. A cache lookup may not run before those earlier errors. Every actual transaction, including reference projection and each note-label retry, gets a new root capture even when the mapping base hits. Its scoped wrappers share only that transaction's capture. Pending paragraph queues can be cleared between passes while the immutable image-key stage remains eligible through actual equality.

At the existing result.is_ok publication boundary4661, AFTER the existing successful pending-queue publication, publish_media_registry consumes the final stage. Retained leaves the owner only if it still exists and fits its aggregate reservation. Prepared installs that one replacement only if it fits the exact remaining old-work headroom. Declined/Unprepared or a rejected replacement clears the prior optional owner. No resource allocation or new returned error occurs in publication. On an Err do NOT publish a new stage. Drop its candidate and leave any previous last-successful owner that has not already been retired by the explicit quota hooks below. That is a bounded prior successful snapshot, not claimed to be the failed input's current registry. Legitimate quota retirement is recorded as retirement, not falsely described as unchanged ownership. The next call must run complete key comparison before reuse. Repeated failures cannot create a version chain.

Do not newly clear, replay or rewrite last_picture_draw_owners on failure. The existing layout_transaction assignment at6417 and outer WordLayoutResult take at lib.rs676 remain their actual observation policy. Only the registry mapping cache is new. The VML/header-footer cache hit at engine.rs15743 still rebinds actual source, replays its own retained picture owners into the NEW transaction capture and replays its actual font events. A base hit does not enable that cache or bypass its full current context/key.

### Detached/reused measurement

In measure_content preserve embedded-font load, additional-font load and begin_layout BEFORE the old registry point4333. Create a LOCAL stage there and call registry_for_images. Keep the actual scoped_to_part, grid/owner/singleton role and paragraph/table dispatch order. A successful height plus the original diagnostics commits the stage at the final Ok. Any returned error, including unsupported RawXml/control or a real layout error after registry construction, drops the stage without replacing the retained owner. Refactor only the existing result boundary enough to perform that success-only publication. Do not alter preceding font failure or promote an unsupported measurement to success.

Measurement's capture is local and drops as before. It never appends its records to the Engine's last completed whole-layout owner list. Its successful publication applies the same free-headroom admission. Repeated direct Engine measurement can reuse a mapping. Native Document::measure_content constructs a fresh deterministic Engine at document.rs51434, so its current one-shot API still builds once per actual call. The standalone deterministic helper at rdocx-layout/lib.rs731 is likewise fresh. No new persistent Native measurement engine is selected.

### Constructor, permission, transfer and destruction

All Engine constructors via with_font_manager initialize retained_media_registry=None. Engine has no Clone implementation at its actual declaration3077. Native Document staging/debug clones initialize their separate layout-engine slots as they do now, so this proposal does not smuggle a registry through an invented Engine clone. Existing explicit Engine moves/takes retain their real owner and count its edges.

In set_word_open_type_pair_permission4227, a REAL changed permission clears this new retained owner with the other owned work. Reapplying the identical permission keeps its current no-op and can keep the registry. Alias/font context changes do not themselves change this pure mapping's key. They retain all their actual paragraph/shaping invalidation and first-error work. Registry reuse cannot make those other caches compatible. Normal, deterministic and caller-only Engines own distinct slots, with no global media table.

Keep take_if_compatible_with_word_pair_permission4292's EXISTING complete admission: real permission, aliases, actual paragraph context and pending-queue checks. A registry match cannot authorize transfer. Only AFTER this old compatibility succeeds, drop a present retained registry if it does not match the receiver's actual image map, then move the Engine exactly as before. Do not turn an otherwise compatible Some into None because an optional media owner is stale. This matters after a successful measurement of another input while the whole-layout paragraph context remains older. A failed transfer leaves the donor unchanged, with no new key scan preceding its old guards.

On Engine drop the key/base drop normally. A held LayoutResult can still own selected encoded image Arcs, and ReusableEngineContext may retain its old image map. Those are real separate edges. Neither cache drop nor Weak expiry proves all source payload or allocator/RSS reclamation. No old source is appended to a new owner.

## Work and storage contract

For N current image-map rows with total input payload lengths B, each actual cold constructor hashes the empty sentinel once plus each of N actual images, offering B payload bytes to the real FNV loop. It runs the actual unstable-sort comparator and collision probes. No exact NlogN comparison count is invented. A complete registry hit performs key/MIME/owner-or-byte equality but NO new sort, FNV image hashing or collision-map construction. Building a fresh scope/capture remains real work. New equal allocations may require B actual byte equality input, and hashing savings are not a claim to skip that complete key check.

Count actual completed factory/hash calls, actual comparator invocations, input lengths passed through the completed real FNV function, key comparisons, optional snapshot copies/reservations and fresh capture construction separately. Do not call a constructor-entry token an observation of every internal byte comparison. The actual FNV loop is at oxml-layout/src/output.rs MediaId::from_bytes. Its completion over a given slice supplies the exact source-derived loop length, while library slice/sort comparisons remain their own attempts/extent bounds. Output/Source/diagnostic success precedes work assertions. No per-public-call throughput or clone-byte total is inferred.

The retained owner contains the complete key map, global relationship map, deduplicated media map including sentinel, actual String capacities, encoded Arc edges and the Arc base allocation. Under Q08 the key captures handles rather than payload copies, but each edge is real. Distinct equal-byte allocations in different input rows may all remain reachable through the key. A scoped wrapper can retain the complete immutable base while its local filtered relationship map lives. Record that co-retention rather than counting only filtered rows.

Peak includes the old retained owner, one new staged replacement, actual cold sort/hash/snapshot work and result-local scope/capture state. During failure the staged owner drops and at most the one previous owner survives, subject to truthful quota retirement. During success replacement releases the old owner unless another legitimate current operation still borrows its base. This is an explicit new optional resource owner. It is NOT silently charged as zero, omitted from census, or allowed to raise CACHE_MAX_BYTES64MiB/5,216 entries, restart1,024, existing key/index caps or any original F286 threshold.

### Explicit aggregate admission, without displacing old work

Propose the following additional logical reservation, not a physical HashMap/RSS formula. Store its checked bytes/slots scalars once with the completed optional owner. Never deep-census maps at each queue insertion.

- Slots are images.len plus base.relationship_ids.len plus base.media.len, including the missing-media record. Thus a large multi-map registry does not count as one invented free cache entry. Overflow declines retention.
- Bytes include actual RetainedMediaRegistry inline size, the pinned Arc allocation request for the concrete MediaRegistryBase layout, each of the three maps' actual capacity times its actual entry type size, every retained key/MIME String capacity, and the adopted shared_image_request_bytes(len) reservation for EACH image-data occurrence in the snapshot and media maps. This intentionally conservatively charges aliases by occurrence, without reconstructing Vec capacity or pretending that every logical occurrence is a distinct physical allocation. Do not double-charge the Arc handle already included in an entry type. Map control/bucket/allocator overhead beyond this declared logical slot reservation stays in actual physical census. No allocator layout is guessed from HashMap::capacity.
- Compute the base Arc request with the same pinned checked AtomicUsize-prefix/align2/extend/pad discipline already selected for image Arc requests, extending by the actual MediaRegistryBase layout. This is a concrete private calculation, not a new generic/trait, runtime allocator probe or compiler permission flag. Unknown applicable source/overflow cannot qualify a retained request claim. Actual compiler/constructor/layout applicability remains the existing accounting gate.
- New admission requires all old retained and pending queue byte/entry scalars plus the actual retained restart scalar plus this candidate reservation to fit64MiB/5,216. Replacement excludes the previous registry reservation from its new logical total, while the old-plus-new physical transient remains fully observed. Preserve each existing per-family and restart limit. A candidate too large or metadata enrollment failure is simply not retained.

At the actual publish/stage paragraph/table/header-footer methods6811/6868/6900/6925/6961/6995, preserve the original family admission, eviction and error schedule. Add only a post-mutation retire_registry_over_budget step using cached O(1) byte/slot terms, before any existing aggregate assertion extended to include the new owner. Existing early returns without a mutation need no retirement. If the new optional registry no longer fits, retire IT, never evict/reorder old work or increase its caps to accommodate the new owner. The retained registry may therefore disappear before an operation later returns Err. Do not claim it survived that event. A Retained stage label is not a hidden source snapshot: if its owner was retired, later registry demand performs the real cold fallback and final publication cannot resurrect it from a label. These hooks do not reinterpret the old pending/transient work as an already universal aggregate ceiling. They only prevent the new retained owner from claiming unavailable headroom.

Extend restart_candidate_fits_aggregate6833 and its caller before restart installation6342 with the new cached registry terms. If only those terms prevent an otherwise admitted old restart candidate, first retire the optional registry and reevaluate the exact old predicate, preserving that old work's priority. Include the same terms in actual existing aggregate assertions. Future reviewed F300 sidecar reservations compose in these same totals once implemented, not by assuming their owners already exist or spending their reserved headroom twice.

This is an explicit technical aggregate-policy amendment for the NEW owner. It creates no new numeric cap and does not claim that existing aggregate guards already covered it. Prepared-but-unpublished metadata, rejected snapshots and the old-plus-new construction peak remain real transient ledger costs, just as actual existing pending/source scratch is not a portable RSS ceiling. The new owner's complete retained/transient physical costs must still satisfy unchanged acceptance and F286 budgets. Actual boundary controls must cover exact-fit/one-over logical bytes and slots, queue/restart growth retiring the registry, failed-operation history and no accidental old-work eviction.

No new public media/input count or resource limit is added. Optional snapshot reservation failure declines retention. Current cold MediaRegistry allocation behavior and actual layout errors remain ordinary, without catching an old panic as success. No requirement to observe a maximum before design approval is added.

## Required precise F286 composition amendment, not a hidden exemption

The existing authoritative omission investigation explicitly keeps layout Engines/results OUTSIDE its original font-only workload at `.claude/reviews/S96-memory-omission-endpoint-design-investigation-2.md`, immediately after its Native endpoint table. This owner cannot be pretended to be one of the original25 operation endpoints or labelled already omitted by an unrelated context mode.

Propose a separately named OPTIONAL endpoint `EngineMediaRegistry`, with constructor/key/base/retain/clear/transfer/drop custody described above. Existing original25 Native endpoints and BindingPieces remain every original obligation, with all preserved failures. The proposed composed registry has the old25 plus this named layout retention boundary, while BindingPieces remains distinct. NativeAll/PythonAll must suppress this new retained owner wherever a layout Engine is actually reached, as well as their old closures. No earlier execution is relabelled as that new registry or All source. Original font-only deciding subjects remain unactivated by layout and cannot be warmed with image rendering to manufacture a memory benefit. No new RSS subject, threshold, order, aggregation or allowance is selected.

At the new omission boundary, NEVER build or retain the image-key snapshot, seed/carry the retained base, or use a cached base in place of ordinary construction. The Engine slot stays None. Every actual old construction point instead builds the complete operation-local MediaRegistry from current images, with original sort/missing-ID/collision/domain logic and a fresh capture. That temporary registry is necessary current rendering work and drops at operation end. Held PageFrame encoded image Arcs are real output payload, not a hidden replacement key/base. Record those mandatory outputs separately from omitted retained registry metadata. No shadow hash, history, pointer table, epoch or capture list substitutes for the missing owner.

### Sole Native policy authority and lower-Engine transport

Ordinary shipping source gains NO public retention flag, setter, selector or diagnostic export. The final private F286 overlay already has one Native immutable startup authority, memory_policy_install and memory_omits, in its held Source16 Native document.rs8156 onward. Extend that same authority to the named endpoint and All closures. Do not create a second lower-crate global policy or read environment variables.

A concrete PRIVATE-OVERLAY-ONLY transport in existing lower engine.rs is a constructor-bound field `memory_media_registry_retention: Option<bool>` and a consuming method:

```rust
// Private diagnostic source only, absent from shipping Rust API:
pub fn memory_bind_media_registry_retention(mut self, retain: bool) -> Self
```

The binding method requires a fresh/unbound Engine and empty retained registry, sets the one constructor fact, and returns that same Engine. Rebinding refuses as a private setup failure. Its source must not accept a populated Engine and clear it as fake omission. All actual Native fresh Engine expressions are wrapped ONCE by a private Native helper deriving retain solely from `!memory_omits(EngineMediaRegistry)` AFTER the existing successful Native policy installation. No caller chooses a second name/value. The field is carried by actual Engine moves/transfer and destroyed with it, and cannot be changed by permission/alias setters. Private registry construction requires the field to be bound, so a missed route fails qualification rather than silently becoming Normal.

The actual shipping Native constructor roster in document.rs is normal lazy27835/27958, temporary deterministic27885/27950/51434, caller-only51469, bundled fallback51507/51549 and temporary normal51653. Test-only construction and standalone lower-crate public convenience entry points at rdocx-layout/lib.rs610/615/691/723/731/747 are distinct. Their ordinary APIs stay unchanged. A private full consumer qualification must route a real Native constructor-bound Engine or explicitly bind the lower test subject from that same Native authority, never introduce another global selector. Standalone ordinary lower-crate unit controls can test the private substantive helper in its own module without claiming a Native/installed policy receipt. No reciprocal dependency from rdocx-layout to rdocx is added.

The private overlay must pin every touched source/config/constructor call and field census, record the new fixed diagnostic field cost, and prove its inverse equals final shipping source. Private Normal must calibrate to actual ordinary behavior under unchanged original rules. This concrete transport is a proposal requiring actual independent protocol/source review and implementation before any qualification. It is not an already present shipping API or executed private bridge.

The current census names the actual normal and bundled Engine slots plus all temporary/caller-only constructors above. Root's separate F306 proposal names a future third per-Document DeterministicEngine slot. That owner is not present in these shipping source pins. Before its implementation it requires an explicit constructor/clone/carry/transfer/destruction and omission census of its own, composed with this registry endpoint through the same sole Native authority. It is not silently covered by the original font-only25 or by naming bundled Engines here. This report does not author or approve the F306 owner, completed Arc cache or stage-carry policy.

## Finite actual-source controls

Extend existing input/Engine and Native carriers, not a new test binary or external source variant:

| Control | Required behavior and different wrong implementation |
|---|---|
| Existing input.rs related-story fixture around314 and Engine story_scoped_media_keeps_inline_and_anchored_image_bytes_distinct29436 | Cold base preserves original full-NUL keys, sentinel and actual forced-hasher collision algorithm. Nested scoped_to_part uses the current filtered map. Equal bytes/different MIME keep the old first winner, including empty-image/sentinel ties. A cached base cannot resolve an unrelated story by global lookup. |
| New `fx301_engine_registry_hits_only_complete_current_images` beside current registry tests | Genuine successful cold and repeated warm layout/measurement, then full output/diagnostic/registry equality to a fresh Engine. Old warm source repeats real sort/FNV work and fails the zero-repeat predicate only after semantic success. Actual new base hit skips only that work. Same keys/new equal Arcs may hit after equality. MIME-only, same-length bytes, remap/remove/add UNUSED entries must miss. Reordered HashMap insertion alone must not change output. |
| Existing fx281_picture_owners_follow_fresh_cache_and_transaction_custody18535 | Keep its real body/anchor/table/VML header, cached owner replay, REF retry, related owner changes, removal and no-picture successor. Assert actual ordered owner lists as well as existing sorted membership. Every transaction capture starts empty even with one reused base. Measure captures cannot leak into later layout or another registry scope. No cached Mutex/list is retained. |
| New `fx301_registry_stage_commits_only_success` | Successful A, then a real unsupported measurement/failed layout using B, then A and successful B. The error keeps its original first cause, staged B drops, old bounded A may remain, and each later call rechecks its full current key. Optional metadata reserve decline still gives cold-correct output and retires the old owner on a successful differing input. No failed-key history chain or silent source promotion. |
| Existing issue290_permission_change_invalidates_owned_work_and_transfer_is_conditional18150 plus a registry companion | Same permission preserves allowed cache, changed permission clears it, all old font/paragraph/refusal controls remain. A successful measurement of B does not update paragraph context A. A subsequent already-compatible transfer for A drops stale media B but still returns the old Some result. Incompatible permission/aliases/context keep original transfer refusal and donor state. |
| Native held/reopen/public controls through actual layout/render methods | New document/clone/one-shot caller engine starts cold, reused normal/bundled Engines stay separate, held LayoutResult bytes survive document/cache drop and source replacement. One-shot Native measurement is not reported as warm reuse. No registry hit bypasses Source/Field/provenance or image diagnostics. |
| Private EngineMediaRegistry Normal/omitted companion | Real nonempty images activate Normal retained key/base before absence credit. From the same final source/input, omission constructs actual local registries but retains no key/base/capture/history. Exact values, owners, diagnostics, full render outputs and actual counts agree where required. Old25 modes/All/public calibration subjects stay their original source/workload protocols. Engine-unactivated cases supply no saving claim. |

The retained owner/old-new transient graph, constructor/binding/transfer/destruction observations use the existing F286 composition process and source-bound local controls. No new qualifying native action, deciding measurement subject or platform allowance follows. Actual counter/producer/control execution is implementation validation, not a predesign prerequisite or evidence supplied by this packet.


The full A1-A7 design is approved. The selected byte fields, caller-font owner
bridge, per-call picture conversion, output-neutral derived work and complete
current registry key/capture/lifecycle compose without granting Source or Field
authority. No additional formal edge or LOCAL provider gate is introduced.
All actual code/type/borrow checks, semantic-before-work controls, implementation
microscope, original public/type/installed/typing/WASM/package/font/image/schema,
49 hashes/seven pixels and complete F286 equivalence/omission/history/calibrated
memory and final numerical gates remain due. Preserve every known failure.

## INT clarification, composition with F-X305 and F-X300, 2026-11-13

Recorded by the claude INT from the implementation start checks at claim Base 983d8b4e (`~/rdocx-temp-custody-20261112/s961-f301-impl-1`, progress and CONTINUATION). Revision 2 answers the independent review `F-X301-composition-clarification-pass-1.md` in the same directory, findings D1, S1 to S4, N1 and N2. No user decision changes and no acceptance row A1 to A7, no A305 row and no Q-S961-08 or Q-S961-09 answer changes. The plan predates two integrated providers, and its composition with them is fixed here. Source lines are at Base 983d8b4e, which carries the same product source as 4df09e1a.

### B1, F-X305 parallel pairs

The window is on when `two_job_window` returns true (`crates/oxml-pdf/src/lib.rs:92`): the opt-in `parallel` feature, a non-WASM target, more than one host thread and no `force_sequential` probe. The F-X305 schedule stays exactly as it is. No memo decision precedes pair formation, no worker touches a shared mutable memo, and every occurrence keeps its own XObject, references and paint. Output is identical in every mode.

**D1 routes and counts.**

| Route | Source | Memo | Expected completed decode jobs |
|---|---|---|---|
| Walker | `writer.rs:595` to 611 | Consulted and filled | Plan lines 473 to 475, counted per operation over all walker pages |
| Window pair, earlier on the caller and later on the worker | `writer.rs:574` to 581, `decode_pair` at 1449 | Neither | One per nonempty occurrence, as Base |
| Window creation-failure fallback | `writer.rs:583` to 585 | Neither | One per nonempty occurrence, as Base |
| Window last unpaired occurrence | `writer.rs:589` | Neither | One per nonempty occurrence, as Base |

Every page takes the walker when the window is off. That covers a feature-off build, WASM, a one-thread host and the `force_sequential` probe. With the window on, a page takes the walker when `direct_decode_page` (`writer.rs:1406`) refuses it. That covers a Group or MarkedContent page and a flat page holding an EMF, WMF, GIF or unsniffed MIME-fallback image or any other variant outside the direct domain. A walker miss calls the existing `decode_job`, so the F-X305 probe records a real completed decode. A walker hit calls no `decode_job` and records no job. `record`, with its `fx305_consumed` call, still runs for every occurrence. Only the walker fills the memo, so a window decode never primes a later walker occurrence.

**D2 routes and counts.** The operation memo is created by `render_pages` after `validate_request`, by `render_all_pages` at entry and by `render_page_to_png` after its page lookup. It serves every page job that runs on the calling thread: a serial page, a page outside `direct_raster_page` (`raster.rs:363`), the earlier page of a spawned pair, both pages of a creation-failure fallback (`raster.rs:149` and 257), the last unpaired page and every TIFF page. The later page of a spawned pair, inside the worker closure of `page_image_pair` or `legacy_png_pair`, creates a fresh memo and drops it when its job returns. Preparations follow the one-slot policy of plan lines 420 to 422 for each memo. With the window off a stable repeated source prepares once per operation. With the window on it prepares once in the operation memo and at most once more in each worker page that draws it. D2 changes no page job, consumer or probe record, so every raster F-X305 control keeps its value.

**The changed F-X305 assertion.** `writer.rs:4298` to 4301 asserts `decoded(2 << 16, false)` in every mode. The fixture repeats `fx305_rgba_png(5, 4, 3)` with one MIME and `MediaId::from_bytes` at page 0 leaf 4 (`lib.rs:1141`) and as page 2 leaf 0 (`lib.rs:1188`). It becomes `assert_eq!(decoded(2 << 16, false), fx305_expect_parallel())`, with the message "a window-off walker hits the D1 memo enrolled at page 0 leaf 4". With the window on, pages 0 and 1 take the window and fill nothing, so nested page 2 decodes leaf 0 on the caller. With the window off, page 0 leaf 4 decodes on the walker and enrolls, so page 2 leaf 0 is a D1 hit with no decode job. The exact PDF equality and the `/Im2_0 ` name check before it stay as they are. This is not the entry token that F-X305 plan line 94 rejects. `decoded` still reads `completed`, which `Fx305Job::done` writes only after the real `decode_image` returns. Each mode's value follows from whether a real decode ran. Recording a job for a memo hit would be that rejected token, and it is not done. This is the only F-X305 assertion affected. The fixture's other repeats, `fx305_rgba_png(3, 6, 101)` at `lib.rs:1144` and 1150 and the page 3 copy of leaf 4, are not pinned by any assertion. The assertions at `writer.rs:4296`, 4297 and 4305 and `lib.rs:1695` to 1708 use distinct or broken images and keep their values.

**Named F-X301 controls.** Each runs under the default probe, `force_sequential` and `fail_spawn`, and takes its window expectation from `fx305_expect_parallel`. Exact output equality across the three modes precedes every count.

- `fx301_decoded_images_share_records_keep_occurrence_objects`. Pages 0 to 2 are direct with one PNG A twice, page 3 nests A in a Group, and page 4 is direct with A once. Window off: one completed decode in total. Window on: 8, which is 6 pair decodes, 1 walker decode on page 3 and 1 last unpaired decode. `fail_spawn` with the window on: 8, which is 6 fallback decodes, 1 walker decode and 1 last unpaired decode.
- `fx301_recent_pixels_keep_each_paint_context`. Pages 0 to 4 are direct and each draws A twice. Through `render_pages` PNG and through `render_all_pages`: window off 1 preparation, window on 3 (pages 0, 2 and 4 share the operation memo, pages 1 and 3 each prepare in a worker memo), `fail_spawn` with the window on 1. TIFF: 1 in every mode.

**Superseded approved text.**

| Plan line | Approved text | Replacement |
|---|---|---|
| 376 to 377 | At every nonempty occurrence evaluate the route at the old decode point | At every nonempty walker-route occurrence. Window-route occurrences decode through `decode_job` as Base |
| 402 | One private RasterImageMemo per actual public raster operation | One operation memo per public raster operation, plus one job-local memo per spawned worker page when the window is on |
| 411 | Thread one explicit input lifetime and mutable memo | The operation memo threads through every calling-thread page job. A worker page threads its own job-local memo through the same private functions |
| 473 to 475 | Actual decoder preparations are 1 | Holds per operation on the walker route and per memo for raster. Each window-route occurrence decodes once, as Base |

**Parallel peak ledger.** During a spawned raster pair the operation memo's retained `Arc<Pixmap>` and the worker memo's slot are live together, beside both page pixmaps and their workspaces. That peak belongs to the F-X301 memo ledger of plan lines 422 to 423 and 480 to 482. `fx301_recent_pixels_keep_each_paint_context` records live memo pixel bytes and their concurrent maximum per mode. The F-X286 final composed census counts both slots as F-X301 operation memo state. The F-X305 ledger (`F-X305-design.md:255` to 256) and its probe records keep their per-job meaning and do not carry the memo slots.

### B2, the shared optional budget

F-X300 added two optional owners that charge bytes only against the 64MiB aggregate. The restart owner rows charge `Q`, from `restart_owner_rows_charge` (`engine.rs:4025`), and `enforce_restart_owner_rows_charge` (`engine.rs:7255`) passes the restart entry count unchanged. The paragraph lookup index charges its capacity times 16 bytes in `paragraph_lookup_index_fits` and adds no entries. The media registry charges bytes and slots. It is the lowest priority optional owner.

`cache_tier_bytes` and `cache_aggregate_bytes` keep their payload-only meaning. The registry's cached bytes and slots are added at each comparison that decides an aggregate admission: `restart_candidate_fits_aggregate` at the restart install and in owner-row enforcement, and the 64MiB comparison in `paragraph_lookup_index_fits`. The index's separate 50MiB paragraph tier comparison (`engine.rs:7297`) and every per-family tier check take no registry term. Wherever an F-X300 owner fails one of these comparisons only because of registry terms, the registry retires first and the exact old predicate is evaluated again, mirroring plan line 680. Every F-X300 owner therefore sees its pre-F-X301 outcome, in F-X286 Normal and in EngineMediaRegistry omission alike.

The converse is explicit. The registry admission at `publish_media_registry` and every `retire_registry_over_budget` hook compare the old retained and pending queue scalars, the retained restart scalar, the current `Q` when owner rows are present and the registry terms against 64MiB, and the old entries plus registry slots against 5,216. This adds `Q` to the totals enumerated at plan lines 676 and 678. The paragraph index needs no term there because it exists only inside `layout_inner`. Its tail discard at `engine.rs:4993` precedes the publication boundary at 5004. Every publish and stage method discards it before its queue mutation (`engine.rs:7352`, 7406, 7440, 7467, 7505 and 7541), and so does the restart install (`engine.rs:6619`). `measure_content` never builds it, because `paragraph_cache_reads_enabled` is false outside `layout_inner` (`engine.rs:4560` and 5000). No headroom is claimed twice.

**Expected hit-then-retire cycle.** A transaction can take the retained registry at `engine.rs:5108` and then build the index at 6914. If the index fits only without the registry, the registry retires, publication cannot resurrect it (plan line 678), the next layout runs cold and installs a Prepared registry after the tail discard, and the cycle repeats. The band is at most one index charge, 16 bytes times at most 4,096 rows. It is expected behaviour, never worse than the Base cold build, and not a regression.

**Named controls.**

- `fx301_registry_yields_to_f300_optional_owners`, four legs. I1: an index whose 64MiB fit fails only because of registry terms builds completely, and the registry is gone afterwards. I2: one more index byte fails even without the registry, the index is declined as in Base, and the registry is kept. R1: owner rows that fit only without the registry are kept, and the registry retires. R2: one more owner-row byte fails anyway, the rows drop as in Base, and the registry is kept.
- `fx301_registry_hit_then_index_retire_cycles` asserts the cycle above over three layouts: a Retained hit then retirement by the index, a cold Prepared install, and the same pair again.
- The F-X300 L5 `fx300_paragraph_index_preserves_eq_order_and_lifecycle`, L6 `fx300_restart_owner_success_fallback_and_sorted_storage` and L7 `fx300_restart_weak_charge_cow_and_lifecycle` keep every amendment 2 value with a retained registry present. An imageless input still retains one slot, the missing-media sentinel (plan lines 567 and 673), so these legs exercise the yield rule. L5's headroom at `engine.rs:19160` reads `cache_aggregate_bytes`, which keeps its payload-only meaning.

Old work, the registry yield, every existing limit and every original F-X286 obligation are unchanged.

Adopted by the claude INT on 2026-11-13 after design review passes 1 (`~/rdocx-temp-custody-20261112/s961-f301-impl-1/reviews/F-X301-composition-clarification-pass-1.md`, sha256 b5d9c3e9, 1 defect, 4 smells, 2 nitpicks) and 2 (`-pass-2.md`, sha256 85f64d9c, 0 defects, 0 smells, 3 nitpicks). This text replaces the first version of this section committed at 4df09e1a. Pass 2 nitpicks applied here. The existing aggregate `debug_assert!` sums in the publish and stage methods also carry the registry terms, as plan lines 678 and 680 require. The reads flag is set true only inside `layout_inner`. Registry retirement runs after `enforce_restart_owner_rows_charge`, and each yield leg names the mutant it kills, a registry that does not retire or one that retires an F-X300 owner first. The per-mode fixtures are added legs inside the selected derived-work controls, and their RED against the claim Base is recorded with the window off, because with the window on Base and the fix both decode eight times.

## INT note, F-X306 composition subsumes the PDF decode memo, 2026-11-13

Recorded by the claude INT with the F-X306 composition clarification revision 4 (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/CLARIFICATION-r4.md`), adopted in the same commit. This revision replaces the first note (`F-X301-NOTE.md`, sha256 4073b8aa), kept beside it as history. No user decision changes and no A301 row, no Q-S961-08 answer and no raster control changes. Line references to this story's test source are to the F-X301 worktree at claim Base 983d8b4e (uncommitted `crates/oxml-pdf/src/writer.rs` sha256 5d81304b, `image.rs` sha256 5806d628).

**Order.** F-X301 integrates first and keeps its approved D1 decode memo, its controls and its values as they are. F-X306 composes after it and waits while this story has not integrated. If this story's remediation changes `fx301_repeated_image_layout`, adds or changes an assertion of `fx301_decoded_images_share_records_keep_occurrence_objects`, or changes the memo or its route, the composition reopens for review before F-X306 composes.

**Subsumption.** The D1 memo key is exact MIME, route and Arc identity or full bytes (lines 377 to 378). The F-X306 image identity uses the same equality, publishes every successful decode as a mandatory entry and is looked up first on the serial walk. Once F-X306 is present, every row the memo could enroll already has a matching F-X306 entry, so the memo can never hit and saves no decode. F-X306's composition removes it and its charge as subsumed work: `ImageDecodeMemo`, its rows, the `decode_memo` call and drop in `write_pdf_impl`, the `FX301_DECODE_MEMO_ROWS`, `FX301_DECODE_BYTE_COMPARISONS` and `FX301_DECODE_DECLINE_RESERVE` test cells and the memo legs of `fx301_decoder_key_is_current_and_policy_specific`. Its `image_decode_route` legs stay, and `ImageDecodeRoute` and `image_decode_route` stay as the route of the F-X306 identity key. The F-X286 composed census counts no PDF decode memo row and credits it no saving. The D2 raster memo is unaffected and stays.

**Evidence carrier.** After composition, F-X306's `writer::tests::fx306_image_dedup_is_exact` (A306-3) carries the PDF-backend evidence of rows A2 and A3 (lines 62 to 63) that the removed memo legs held. It adds a forced same-`MediaId`, different-bytes leg, the analogue of this story's mutant M7, an Arc identity hit with no full comparison beside an equal new allocation that costs exactly one, and a repeated first-invalid occurrence that decodes at every repeat and installs no identity.

**Values F-X306 carries at composition.**

- `fx301_decoded_images_share_records_keep_occurrence_objects` (`writer.rs:3818` to 3882):
  - Completed `image-decode` jobs are 1 with the window off, 6 with the default probe and the window on, and 1 under `fail_spawn`, replacing `if window_on { 8 } else { 1 }` at `:3871`.
  - The `/SMask ` count is 1 in every mode, replacing 8 at `:3862`.
  - The `FX301_DECODE_MEMO_ROWS` assertion at `:3872` to 3876 is removed with the memo.
  - The eight `/Im` names, cross-mode byte equality and `Arc::strong_count(&png) == 9` keep their values.
  - The digest constant at `:3815` is derived independently. This story is output-neutral (lines 30 and 110), so the composed PDF must be byte-equal to the same fixture rendered by F-X306's own head before its rebase. The new constant is that F-X306-alone digest, and the composed output in every mode must byte-equal it. The structural predicates of the F-X306 clarification stay as additional checks. The F-X306 receipt records the old and new constants, both source identities and both commands.
- The F-X305 assertion at `writer.rs:4298` to 4301 becomes false in every mode.

**Superseded plan text, each item until F-X306 composes.** The F-X306 clarification carries this identical list.

| F-X301 plan line | Approved text | After F-X306 composes |
|---|---|---|
| 366 to 391 | The selected PDF `ImageDecodeMemo`, its key, owned source edge, enrollment and decline | Removed as subsumed by the F-X306 identity index. `ImageDecodeRoute` and `image_decode_route` stay as the route of the F-X306 key |
| 472 to 475 | PDF key Arc and MIME costs and post-collection drop as D1 controls, and the PDF half of "actual decoder preparations are 1" | Removed with the memo. A306-3 and A306-5 carry the PDF decode and identity controls. The raster half stays |
| 745 | "every occurrence keeps its own XObject, references and paint" | Every occurrence keeps its own `/Im` name and paint and maps to its identity's one XObject and optional SMask |
| 749 to 754 | The F-X301 D1 decode route table | The F-X306 per-site table governs |
| 760 | `writer.rs:4298` becomes `fx305_expect_parallel()` | False in every mode |
| 764 | `fx301_decoded_images_share_records_keep_occurrence_objects` totals "Window off: one ... Window on: 8 ... `fail_spawn` with the window on: 8" | Window off 1, window on 6, `fail_spawn` 1, one XObject and one SMask, with the digest rule above |

**HLD.** F-X306's HLD 08 update rewrites this story's "Output-neutral decoded image reuse" paragraph to describe the F-X306 identity index in place of the PDF decode memo, keeping the raster memo text. F-X306's AS_BUILT entry records the removal.

Nothing else in F-X301 changes.

Checklist note, 2026-11-13, claude INT at batch integration: the first four items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f301-impl-1`. Microscope pass 1 found 1 defect and 2 smells, all remediated, and pass 2 on product diff 001e29d2 ended at 0 defects and 0 smells. The writer then composed canonical 6283bf73 into the worker at bd166993, taking F-X308's registered bundled font source in the bundled branch of `font_data_for_face`, keeping `Cow` ungated beside F-X308's `html-import` gate, and migrating one F-X308 test literal to the shared byte field. Composition review pass 1 found that F-X301's caller face seeding made F-X308's caller-only registry leg vacuous, and the test-only fix bc6db5b9 restored it with F-X308 mutant M05 RED on the composed tree. Composition review pass 2 ended at 0 findings. The fifth item stays open for the F-X286 reconciliation and the final sprint gate.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X321 and for the F-X306 and F-X323 compositions, under the run-sprint dependency-prefix route. It actually passed the A-ID controls RED before and GREEN after, mutants M1 to M16 and R1 to R7, the four compile_fail migration doctests with their compiling twins, strict lint, format and prose, the feature, WASM and no-default-features checks, a hash harness with 49 entries matching, independent microscope passes 1 and 2 ending at 0 defects and 0 smells, and composition review passes 1 and 2 ending at 0 findings. The provider source is integrated at `f70055f6`, the squash of the reviewed worker head `bc6db5b9`. The shared byte fields and the retained media registry that F-X306, F-X323 and the F-X286 overlay compose with are in that source. The fifth checklist item and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.

## F-X306 composition note 2, 2026-11-13

Under the INT composition note 2 in `.claude/plans/F-X306-design.md`, the deterministic legs of `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes` change from cold to warm once F-X306 retains one deterministic Engine per Document, because that Engine keeps its own media registry. The bundled separation, the one-shot caller legs and the normal Engine legs are unchanged, and a deterministic same-length replacement leg is added.

## INT amendment, Q-S961-INT-3191

The raster control requires exact historical dimensions and opaque RGBA for the PNG cases across feature closures. Within one build, its page-window, legacy and single-page routes still require identical encoded PNG bytes. The TIFF byte expectation and the actual preparation, peak and live-byte counts remain mandatory.

The original scoped case passed its encoded expectations and supplied the pinned pixel references. The workspace selected a different PNG compression backend and failed its first encoded digest. Independent decoding established identical pixels for all five corresponding direct pages. The updated control passes the original complete case in both feature closures. No production encoder or baseline changes are required by this test amendment.
