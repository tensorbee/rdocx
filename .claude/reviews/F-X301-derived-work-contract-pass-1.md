# F-X301 derived-work contract review, pass 1

Independent reviewer: s96_parallel_readiness. Packet author: cell_picture_review.

Verdict: 1 defect, 0 smells, 0 nits. The defect is an unclosed PDF borrowed-input transport, not an executed compiler failure or an observed output failure. Other checked mechanisms below have no additional source-contract finding. This is not whole-F301 approval.

## Custody

Read the complete REPORT.md and source pins at /private/tmp/s961-f301-derived-work-contract-closure-1 and the actual affected source. Manifest SHA256 8d4cd964c5821cfb13498f1e5acd3237afe87b80da2314935d58853e3442f00d, REPORT.md befb8bed377cd7d3ebc1c4595d84fc126947092ebf623aee15d85817a58bad08 and SOURCE_PINS.json 649ac179417542696e8c536b737f3f4ec91bbecdaad171d14617f598fce163aa authenticated by byte length and hash. All30 current pins matched. Public Arc fields remain proposed, as the packet itself records. Prior representation/accounting approval supplies only its original scope, not implementation evidence here.

## Defects

### D301-DW1, the PDF memo cannot retain the proposed borrowed key through the current walk callback contract

Citations: `/private/tmp/s961-f301-derived-work-contract-closure-1/REPORT.md:38-56`, `:63-67`. Actual caller: `crates/oxml-pdf/src/writer.rs:527-552`. Actual traversal: `crates/oxml-layout/src/output.rs:483-504`.

ImageDecodeEntry stores source:&'a Arc<[u8]> and content_type:&'a str across image occurrences, and get_or_decode requires those same input-lifetime loans. The proposal places it at the existing writer image walk. However, the actual public walk takes `f: &mut impl FnMut(&PositionedElement, &Transform)` with independently elided callback argument lifetimes. Its recursive visit likewise takes `&mut dyn FnMut(&PositionedElement, &Transform)`. Neither ties the element argument to the supplied input slice lifetime. The callback must work for the reference lifetime delivered by that call, rather than receiving the long LayoutResult loan that this retained memo requires. Storing those callback-derived loans in the outside memo would escape that argument lifetime.

The raster proposal explicitly closes its analogous private function lifetimes at REPORT.md:110-127, but no corresponding PDF traversal/capture adaptation appears. Dropping the memo only after collection does not supply the missing callable lifetime. Casting a pointer back to a longer reference, guessing the layout owner, or cloning the source/MIME silently is not the declared borrowed-owner contract.

Required closure: specify an actual input-lifetime-preserving traversal/sink or another exact current-owner lookup/storage mechanism and account any changed ownership. Preserve the current DFS Group/MarkedContent leaf order, current empty-text leaf ordinal rule, all decode points, object allocation and source/route checks. If the answer changes public walk's signature or visibility, make that API disposition explicit rather than relying on the packet's no-public-API-change statement. This is an engineering callable gap, not a new user-policy question. No fix was applied and no compiler was run.

## Smells

Zero.

## Nits

Zero.

## Checked without additional findings

- **Distinct validators and original readiness:** oxml-pdf/src/lib.rs:26-51 preserves font/profile preparation before writing. image.rs:31-69 has the actual sniff/MIME backend route, distinct from strict PPT semantic admission at rpptx/src/lib.rs:384-446 and Word EPUB structure checks at rdocx/src/epub.rs:3878-3996. The packet correctly preserves the neutral PNG decoder's lack of CRC checking, inflate-before-expected-length behavior and current filter/palette/gray behavior. A backend memo cannot stand in for those other validators.
- **Complete memo key and PDF occurrences, subject to D301-DW1:** MediaId is only a bucket. Exact current MIME/route and immutable owner or complete byte equality are required at the original decode point. None is not retained. Successful collisions replace only the bucket while earlier occurrence Arcs stay live. Existing writer.rs:525-556 allocates one XObject/SMask per success and indexes actual page/leaf occurrence. writer.rs:797-835 emits every occurrence separately. The proposed sharing changes no object numbering, compressed stream dedup or F306 policy and makes no universal public once-per-image claim.
- **Raster one-slot lifetime and painting:** raster.rs:135-203 validates the full selected request before rendering, while legacy wrappers at :115-132 retain their weaker Option/filter_map semantics. The explicit private lifetimes and same memo passed through Groups/MarkedContent correspond to actual recursive calls at :437/:445/:502. Decode/conversion at :1208-1253 is independent of per-occurrence transform/mask/paint at :1256-1279. Gray alpha behavior is explicitly retained. New successful preparation can coexist with the old recent pixels, and invalid attempts do not evict a success. A,B,A and A,invalid,A work sequences and repeated-invalid misses are stated accurately. F305 sharing of a mutable memo across workers is expressly excluded.
- **Word inline encoding:** actual emitter.rs:331-339 and :443-451 use current immutable image-map rows, current MIME attribute escaping and the existing base64 encoder at :615. markdown.rs:694-770 has the real HTMLCode early return, inline-before-anchor lookup and distinct description/MIME formatting. get_key_value supplies a stable map key rather than an accepted-view temporary embed string. Cow output must be consumed before the next mutable memo use, as the proposal requires. This is operation-local text reuse, not relationship/Source admission or an EPUB/MHTML encoder shortcut.
- **PPT validation before derived text:** PictureImage at rpptx/src/lib.rs:804 contains owned part/MIME Strings and an actual package byte loan. picture_image_at at :13063-13092 rechecks the physical owner, shape multiplicity, relationship kind/internal target and required part on each occurrence. html.rs:638-661 performs exact extension/sniff/MIME/full semantic body validation before its current hash. Inline mode never uses that current hash, so moving only that computation to the asset branch is source-real. Asset name/resources first-winner behavior at :673-680 remains outside the memo. The proposed map additionally checks bytes, MIME and mode and retains no prior export history.
- **CRC fold and original error order:** the proposed table is the exact eight-bit grouping of the existing reflected0xedb88320 folds. PPT lib.rs:403-432 checks its original type-plus-payload range after APNG rejection and before IEND/trailing decisions. EPUB png_crc32 at epub.rs:3980 retains its separate chained slices and structural caller order. No successful-validation memo or neutral-decoder CRC policy is introduced. Static tables and linker/RSS effects are distinguished from dynamic owners.
- **Capacity and retention:** the source bounds are one PDF bucket per encountered ID, one recent raster success, current Word map rows and successfully validated PPT selected parts. They are not portable byte ceilings or guarantees that HashMap/Vec/String/Arc slack disappears. Old/new raster pixels and decode scratch, each actual output occurrence, map capacities, private Arc controls and source loans remain real accounting. All memos are scoped to the public operation and do not silently enter Engine history. Optional reservation decline may repeat work but cannot turn an existing error into success or mask a panic.

## Remaining proof and review boundary

D301-DW1 blocks the claimed complete D1 callable/lifetime closure. The other source conclusions do not constitute compilation or product proof. Real old semantic/work RED, fixed bytes/objects/paint/asset outputs, corrupted-body and late-error controls, allocation/held/drop evidence, exact feature/artifact/installed/typing/package/WASM coverage,49 hashes/seven pixels and F286 full mandatory/equivalence/omission/history/calibrated-memory gates remain due. Keep prior302-byte/28-ID and held-All failures unchanged. F305/F306/F307 retain their separate scope and intentional-output contracts.

No product, parser, image decoder, encoder, checksum routine, renderer, compiler, test, controller, native action or measurement was executed. Only this private review file was written. Review pass ended.
