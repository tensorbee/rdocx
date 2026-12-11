# F-X305 remaining stage contract, pass 1

Independent reviewer: cell_picture_review. Preparation author: s96_parallel_readiness.

Reviewed the new 102-line source-only candidate at `/private/tmp/s961-f305-remaining-stage-contract-1/REPORT.md`. Both declared packet members and all 21 source pins authenticated. Manifest SHA256 `770d0d13b3287088ef5ab97651e658fb88830cc7cebeac707ec6db558e46873b`. Report SHA256 `e58b83a6d3ec789720b4a507fbbd499525f0a8c1872511aef0e7c1a19dacabff`. Source-pins SHA256 `3d0062d32d40bce7274f549abcf4e0c0b5966a6e4d9546b5931968ef1311d968`.

Verdict: 1 defect, 0 smells, 0 nitpicks. This is a technical contract review, not implementation approval, a runtime pass or whole-F305 closure.

## Defects

### D1, the fixed JPEG writer requires a dependency feature absent from neutral and Word producers

`/private/tmp/s961-f305-remaining-stage-contract-1/REPORT.md:75`

The proposed `Encoder<Cursor<&mut [u8]>>` relies on the dependency's `std::io::Write` blanket `JfifWrite` implementation. That implementation is guarded by `cfg(feature = "std")` at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/jpeg-encoder-0.6.0/src/writer.rs:58`. Without that feature, the actual implementations are only the dependency's Vec writer and references to an existing JfifWrite implementation at `:43` and `:50`. A Cursor does not become a JfifWrite merely because the consuming crate itself uses std.

The workspace explicitly disables jpeg-encoder default features at `Cargo.toml:138`. `crates/oxml-pdf/Cargo.toml:30` inherits that dependency without enabling std. The actual neutral/Word routes at `crates/rdocx/Cargo.toml:34` and `crates/rdocx-cli/Cargo.toml:45` do not supply another jpeg-encoder feature request. Thus the proposed fixed-output callable is not supported by those declared producer graphs as written. This is a source-proven missing trait implementation, not an observed compiler failure.

PPT rendering separately enables jpeg-encoder/std at `crates/rpptx/Cargo.toml:45`, so a workspace or PPT-enabled build could hide the gap through feature unification. It does not prove the neutral/Word or explicitly scoped feature recipes. The candidate needs an explicit supported dependency-feature disposition or another concrete bounded writer callable before its raster kernel is closed. Any feature adjustment must preserve the default, opt-in and wasm contracts rather than rely on unrelated packages being selected. No adjustment was made in this review.

## Smells

Zero.

## Nitpicks

Zero.

## Checked without additional findings

- **Miniz byte identity and fallback:** `/private/tmp/s961-f305-remaining-stage-contract-1/REPORT.md:23` to `:33` preserves the original flags, fresh state, Finish calls, input suffix progression and old logical output windows. This matches the exact adapter at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/miniz_oxide-0.9.1/src/deflate/mod.rs:149`. The larger backing must remain hidden behind the old logical slices, and completed output must retain the original truncation. Decline discards partial state and reruns the original adapter. No claim is made that one larger compression call produces the same bytes, that U is a universal zlib bound, or that a real panic is success.
- **Miniz storage:** the five native heap payload terms at candidate `:35` sum to 253,614 bytes. The actual CompressorOxide fields, Huffman arrays, boxed local buffer and dictionary chains support those terms at dependency `core.rs:370`, `:851`, `:1285`, `:1529` and `buffer.rs:28`. Native LZ code storage is inline at `core.rs:1583` and is therefore part of the actual CompressorOxide size. Wasm's separately boxed path remains sequential. Requested storage, actual capacity, stack request, allocation overhead and RSS remain distinct at candidate `:39` to `:43`.
- **JPEG algorithm and storage, conditional on D1 closure:** the quality90/default RGB path selects 1x1 sampling and interleaved encoding at dependency `encoder.rs:242` and `:519`. The three row requests follow actual padded width and eight rows at `:632` and `:677`. The four default Huffman value vectors contain 348 bytes at `huffman.rs:17`, `:25`, `:33`, `:49` and `:77`. The candidate explicitly leaves private Vec capacity slack and actual component/reference/fixed layouts for memory qualification. Its 4P output attempt is optional, with ordinary encoding after exhaustion, rather than a bound on every JPEG. Successful fixed and Vec writes follow the same encoder byte sequence once the required writer implementation exists.
- **Actual ordered callers:** PDF subset/CMap compression remains inside one already prepared font at `crates/oxml-pdf/src/writer.rs:779` and `:788`. The source's BTree preparation and last matching FontData selection remain at `crates/oxml-pdf/src/font.rs:403`. Page building and compression remain at `writer.rs:851` and `:865`, with private per-page Content/EmitState at `:1171`. Raster request validation precedes rendering/encoding at `crates/oxml-pdf/src/raster.rs:143`, with u16 conversion and RGB preparation in `:227`. The candidate preserves these boundaries and explicitly requires deferred later preparation outcomes to remain behind earlier ordinary operations. It does not authorize shared mutable Pdf, FontManager or Python state.
- **Workload discriminators and lifecycle:** candidate `:53`, `:63` and `:81` use actual existing page/font/raster carriers and require full semantic and byte equality before genuine worker/copy predicates. Small backing, arithmetic decline, first-error ordering, pending-result charge, mandatory join and actual max2 activation are stated. Source-level plausibility supplies no actual activation, successful constructor, byte equality, output artifact or physical memory observation.
- **Scope and structure:** the new candidates remain in existing writer/raster owners. No new trait, generic definition, module or public API is silently introduced by the miniz contract. The JPEG callable gap is D1. This review gives no renewed independent credit to the original batch design, generic pair scheduling or prior JPEG decode review.

## Explicit unresolved domains and retained gates

Candidate `/private/tmp/s961-f305-remaining-stage-contract-1/REPORT.md:83` to `:100` correctly leaves full page-content construction, font subsetting/preparation, PNG encoding and non-JPEG decoding unclosed. Those are named remaining engineering domains, not findings manufactured against an expressly partial candidate. Actual page integration ordering still requires the exact implementation promised at `:51`. Fixed compression activation cannot count as parallel Content construction or subsetter activation.

The source supports those limits: `Content::finish().to_vec()` is still the real page path at `crates/oxml-pdf/src/writer.rs:1203`. Font preparation retains its actual subsetter, CMap, widths and remapper work at `crates/oxml-pdf/src/font.rs:429`. PNG clones/demultiplies and writes a growable encoder result at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/tiny-skia-0.12.0/src/pixmap.rs:410`. Neither fixed miniz0.9 output nor JPEG storage proves those independent paths.

The canonical plan remains draft. No full-stage approval, F286 exception, resource cap, benchmark result or provider completion follows. Original on/off and default/opt-in/wasm controls, all 49 hashes and seven pixels, image/font corpus, installed/typing/package checks, actual memory qualification and consolidated qualifying timings remain pending. No encoder, product import, test, compiler, controller, native action or measurement was executed. Only this private review file was written. Review pass ended.

## Additional source identity

The packet's pinned files remained exact during this review. Additional actual manifest reads used for D1:

| Path | SHA256 |
|---|---|
| `Cargo.toml` | `c597660166215d14813213e1f40f12f3f08302be265470a9771a7e52228bf7c5` |
| `crates/rdocx/Cargo.toml` | `aec6aa815966402e04e1a67a1a26915adaeeafda97cf1c9492e7c7787b10d15c` |
| `crates/rdocx-cli/Cargo.toml` | `6c858d05e3664465cb6f9d70b81511858862ebb42a4020dbc051f69095da7c8c` |
| `crates/rpptx/Cargo.toml` | `11ed23ff0797a1987ae12855db740e41c6cb1ddc49c0c28e87f013839659df21` |
| Locked `jpeg-encoder-0.6.0/Cargo.toml` | `3a91bf2fc920e6f173d37de8b3e634b9dccd586128bec4dab484638c9a8d517b` |
