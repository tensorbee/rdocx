# F-X301 finite sharing and accounting contract review, pass 1

Independent reviewer: Codex, scope_successor_design_review. Proposal author: cell_picture_review, as assigned by Root. I did not author this packet. My earlier review of the separate public-field declaration proposal is retained as prior bounded evidence, not a new review or qualification here.

Bounded verdict: **0 defects, 0 smells, 0 nits**. The explicit logical accounting amendment, per-slide-lowering selected-media owner and caller-registration byte bridge are source-closed proposals. This does not approve adoption, a quota, implementation, whole F301 completion or existing/future F286 memory equivalence.

## 1. Authenticated scope and method

Read the full184-line REPORT, SOURCE_PINS, DEPENDENCY_AUTH, PRIMARY_SOURCES, canonical F301 draft and actual affected Engine/render/font source. Inspected all constructor, rebuild, pruning and selected materializer boundaries and the locked fontdb producer/parser. All four sealed members and all20 source/contract/dependency pins match exact hashes and lengths at initial and final authentication.

- Input MANIFEST.json SHA256: `473b0909fedc3fdaeef96398e4f46299a36c66d31671a85c30fdbd200aefe3f3`.
- REPORT.md SHA256: `c32a1329568b1251cd464045dec2be10aecbb0c22ce7a6f2d1f257de3c176d0d`.
- SOURCE_PINS.json SHA256: `8670934533da250e3874a32ec354620ea1014e713f4f457c5074a471b6d0dcbb`.
- Canonical F301 at review: `c86f9560ffa004512534ab1e906634378d9a0c4f49f7601c16397f2fb1db68ba`.
- Current Engine: `ad3168433d28927f90f288a8bfed392fff80b8c9a6f806781d3a79172837417b`.
- Current font manager: `15bf435cc1c9765c1e0f94656d04e1d9f25a16e16f2df0dcc832104dbc6651b5`.
- Current PPT lowering: `b3492c114d2d99d0a33c93a280646bc0a6353c0a2eeb2079a26a2a1cdb421cbf`.

The actual locked fontdb0.23.0 archive hash is `457e789b3d1202543297a350643cf459f836cade38934e7a4cf6a39e7cde2905`. Read its source member with stdlib archive metadata access. The member equals the inspected extracted source byte-for-byte, SHA256 `af826863d14647bedd7aa1d1b8db14f57c543c1a37ffddb401008853e1d9f956`. No font data was parsed. The retained pinned rustc/liballoc/libstd files also match their existing provenance hashes. Their old version observation was not re-executed.

Read official Rust source at the exact retained compiler commit to check the slice constructor and request composition. No local full-source hash is fabricated from that web read. The proposal's historical failed checksum-file read and caught prose punctuation remain unchanged. An attempted optional HANDOFF read in this review found no such file. It is not a sealed member and supplies no finding or missing gate.

## 2. Findings

Defects:0.

Smells:0.

Nits:0.

## 3. Logical charge is an explicit policy change

Candidate `REPORT.md:13-27` correctly distinguishes the old Vec capacity term from the proposed Arc request reservation. Actual `crates/rdocx-layout/src/engine.rs:8308-8398` walks the fixed page, actual element-vector capacity, recursive Group/MarkedContent capacities and image data/content-type capacity. Changing PositionedElement's field representation also changes its actual target size. The candidate retains those vector terms with the NEW actual size and does not count an inline Arc handle twice. It charges each image occurrence independently even when positions share a backing. That is a logical admission policy, not a physical unique-allocation total.

Candidate `REPORT.md:21-27`, `:53-67` explicitly acknowledges admission can change in either direction and requires Root adoption. It preserves current64MiB aggregate,5,216 aggregate entries and1,024 restart entries at Engine:4068-4076, all other limits and admission ordering. Checked-layout failure maps to unfit, with the existing cold path, rather than a document error or lower charge. No old Vec spare capacity is reconstructed from length/history. Original boundary controls and F286 ordinary/private policy equality are still required, with changed admission labelled intentional.

The request formula in candidate `REPORT.md:31-53` matches the selected pinned standard-library constructor domain: ArcInner has a fixed ordered atomic-counter prefix and alignment, allocation extends that prefix by payload layout, and slice/Vec conversions allocate for actual length. The proposed helper derives target layouts, checks arithmetic and pads the combined request. These facts support a request reservation only. Allocator usable size, optimized allocation events, fragmentation and physical RSS remain unproved. See [pinned Rust source, record/layout](https://github.com/rust-lang/rust/blob/8bab26f4f68e0e26f0bb7960be334d5b520ea452/library/alloc/src/sync.rs#L371), [slice allocation](https://github.com/rust-lang/rust/blob/8bab26f4f68e0e26f0bb7960be334d5b520ea452/library/alloc/src/sync.rs#L2172) and [Vec conversion](https://github.com/rust-lang/rust/blob/8bab26f4f68e0e26f0bb7960be334d5b520ea452/library/alloc/src/sync.rs#L3853).

Actual target PageFrame/PositionedElement sizes and source-constructor applicability remain future observations, as candidate `REPORT.md:49`, `:63` says. No portable numeric physical ceiling or pre-existing memory equivalence is inferred. F300 may consume the actual stored restart payload scalar plus its separate sidecar charge, but cannot subtract shared payloads or repeat a deep census per insertion under candidate `REPORT.md:51`. Existing restart scalar production is Engine:8164 onward.

## 4. Selected PPT conversion sharing preserves occurrence admission

Candidate `REPORT.md:75-91` gives one substantive private owner of conversion reuse, bound to one actual immutable RenderInput.media map. It is created within layout_resolved_slide_with_diagnostics AFTER the current concrete group-depth admission at `crates/rpptx-render/src/lib.rs:751-785`, then passed through actual background and shape/image-fill/image-content lowering. This is one slide-lowering call, not cross-slide/global reuse. The candidate expressly excludes such broader lifetime at `REPORT.md:101`.

The map's ID is qualified by SAME selected borrowed object membership in that immutable source map, not by FNV/content label alone. A foreign selected MediaData under a forced equal ID gets an uncached conversion. The key cannot outlive its real source borrow, while returned page images own their Arc payloads. Current MediaData.bytes stays Vec and its upstream allocation/conversion still exists. The private type owns actual reuse and has current background/stretch/tile consumers, rather than merely forwarding a call. No public media field or API is added.

Actual lower_picture at render:1463-1514 still performs current map lookup, crop, stretch rectangle or tile dispatch and later opacity/clip transformations. Actual tile lowering at:1529-1604 probes metadata, validates size/translation/origin, calculates row/column count, checks overflow and applies4,096 elements/64MiB logical byte budget before each old picture_image demand. Candidate `REPORT.md:93-99` keeps all these occurrence guards, uses original media byte length for the tile budget and performs no conversion for zero emitted tiles. A successful byte owner is not decoder success. Stretch invalid bytes remain at the original backend boundary.

Actual picture_image at render:1711 clones only the selected bytes/MIME into its unchanged occurrence. Replacing that byte clone with the qualified Arc owner does not merge elements, PDF objects, order, MIME, masks or streams. Existing resolved Group clones become handle clones through the actual old traversal, without inventing a current-source conversion for already-positioned data. A failed optional map reservation declines reuse after producing the actual required output owner. No new rendering error or cached failure is proposed. Candidate `REPORT.md:89`, `:105-112` requires separate positive reservation and decline controls, actual conversion bytes rather than an entry marker, old semantic success before intended copy RED, and held input/page/drop proof. Those controls have not executed.

## 5. Font registration supplies authentic byte ownership

Candidate `REPORT.md:119-136` closes the real private callable instead of relying on family labels. Actual `FontManager::load_caller_font` at `crates/oxml-layout/src/font.rs:1746-1783` supplies one source and then derives family/alias priority from the original before/faces().skip(before) traversal. The proposed helper retains that traversal and ordering, while capturing actual returned registration IDs solely for byte ownership. Existing public new_with_fonts remains Vec<(String,Vec<u8>)>. Its consumed Vec-to-Arc ingress still has its actual copy/transient cost.

Locked fontdb::load_font_source at fontdb/src/lib.rs:203-234 inserts each successfully parsed face and returns those actual inserted IDs. Source::Binary at:864 is the existing erased Arc owner and preserves whole collection bytes. parse_face_info at:1034 and parse_names at:1056-1082 reject absent family names. Therefore actual successful caller IDs are in the existing family map even when no requested alias is added. Capturing returned IDs does not justify changing the pre-existing family enumeration, and the candidate explicitly forbids doing so.

The concrete registration-owned Arc wrapper and actual returned-ID/source check bind the seed to this manager's database and source. No generic ID from another manager, matching family name, arbitrary hash or trait-object downcast qualifies. TTC faces retain actual face indexes. The source-owner test at candidate `REPORT.md:146-156` requires current Binary source, nonempty owner, data address AND length. rebuild additionally requires actual old/base source allocation and face index. Its proof uses registration provenance, not that address test alone as a universal mutable byte-equality rule.

Actual font_data_for_face at font:4245-4277 first selects current db.face and its index, then memory_face_data or the original same-Binary-source sibling/materializer/File/unknown fallback. The candidate keeps that callable and fallbacks. Source guards qualify map production/retention. there is no global skip of physical face/index/variation/synthesis or F290 shaping permission. An unexpected association declines seed rather than introducing a load error.

## 6. Rebuild, prune and held owners remain separate

Candidate `REPORT.md:140-158` correctly addresses the two real invalidators: rebuild clears memory_face_data at font:1676, while retain_current_fonts at:2254 originally prunes to loaded current face IDs. Constructor-only seeding would not close either path.

The proposed constructor map is transferred only after actual database construction and retains first-loaded priority reversal. Rebuild retains its existing embedded preflight at font:1546-1611, local database/embedded registration at:1612-1643 and family priority work at:1644-1668. New associations remain LOCAL until the same final database/map assignment interval at:1671 onward. Base rows survive only an actual base-caller membership/source/index/byte-owner join. Old additional rows do not survive merely because a numeric ID is reused. Embedded copy/parse/error behavior stays its distinct path. Earlier failure leaves the old manager untouched.

Pruning retains all old active rows and only additionally retains authenticated CURRENT caller byte-owner rows. Current caller membership is derived once from existing family/alias ID maps, not from font names or a retained second ID registry. It does not retain unused LoadedFont/shaping records. Existing font pruning/index remap/cache/coverage/shaping invalidation at font:2215-2263 stays. Constructor base_db already owns its registered sources. Extra map entries and Arc edges are real costs, not a new payload-history chain or zero-memory claim.

Candidate `REPORT.md:160-178` preserves equal-byte/new-allocation no-op semantics, same-length changed-byte rebuild, alias-only invalidation, old held FontData bytes, manager isolation and source replacement. Actual load_additional_fonts at font:1519 compares the value set before rebuilding, and set_caller_aliases at:1729 clears only its existing resolution/coverage state. No new pointer-equality promise is made for an equal newly supplied Arc. F290's permission getter/setter and shaping invalidation at font:1437-1454 are not changed by these byte-owner rules.

## 7. Boundaries and execution record

The candidate is source-closed for these finite mechanisms only. The logical charge amendment needs explicit technical adoption. Public field/version migration remains its prior selected direction. No new public signature, quota, endpoint, package format or global cache is approved by this review. Derived decode/encoding/hash/CRC reuse, complete policy keys and remaining F301 consumers are still unclosed as candidate `REPORT.md:178-184` states.

Actual producer builds, target layouts, independent implementation review, semantic-before-work RED/GREEN, count/held/rebuild/fallback/error controls, full hash/pixel/ordinary consumers and F286 final graph/equivalence/loan/history/calibration/RSS remain pending. LocalCell302-byte and BindingPieces28-ID failures remain failures. NativeAll/PythonAll remain held, not newly observed failures. This review supplies no memory-equivalence result, numerical result or story/provider completion.

Only source/file/archive-member reads and hashes, plus the official exact-commit web source read, were performed. No font parsing, product imports, decoders, compiler/version command, build, test, runtime, allocator query, native or measurement occurred. Only this private review report was written. Candidate and canonical bytes remain unchanged. The review phase ends here.
