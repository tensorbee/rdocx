# F-X308 fixed-font wasm probe, pass 1

Preparation author: Root. Independent reviewer: cell_picture_review.

Reviewed the frozen source-only experiment at `/private/tmp/s961-fixed-font-wasm-probe-1`: four declared members, all 98 input/tool/dependency/sysroot pins and the literal 32-font roster authenticated. Manifest SHA256 `73a345398588d608646393659d45160a890b61c201112ad357f4c7337c09a81d`. Probe source SHA256 `a24c0a3bd3c8e6108cde4691bf8d4d7e86141050cf7be9c8c9f800c17af043c1`. Node source SHA256 `74a96400c1d68b5c4ac9d13af2507f30bf71160cfd11b5d849bf0fd4cf9270df`.

Verdict: 1 defect, 0 smells, 0 nitpicks. The defect is a small invalid-selector recorder guard outside the declared 128 valid calls. No actual cohort failure, compiler result, wasm execution or font-decode observation is claimed.

## Defects

### D1, the invalid-selector sentinel is compared in the wrong signed representation

`/private/tmp/s961-fixed-font-wasm-probe-1/run.js:13`

Rust returns u64::MAX for an invalid ordinal or kind at `/private/tmp/s961-fixed-font-wasm-probe-1/probe.rs:39` and `:40`. A WebAssembly i64 result is exposed to JavaScript as a signed BigInt, so that sentinel is -1n. Comparing it with positive0xffffffffffffffffn never recognizes it. Continuing to unpack -1n would yield status-1, consumed/produced0xffffff and accepted=true, instead of the intended immediate invalid-selector error.

All 32 literal pairs exist and the current loop supplies only ordinals0..31 and kinds0..3, so no invalid selector is reached by the declared 128-call roster. The known guard is nevertheless incorrect executable source and must be corrected before using it as selector/error admission. This finding does not impute an invalid current font input, a decoded-byte failure or a false pass for the unchanged full four-kind loop. No repair was made in this review.

## Smells

Zero.

## Nitpicks

Zero.

## Checked without additional findings

- **Inputs and bounds:** probe.rs3-36 contains exactly the 32 encoded/original pairs in INPUTS.tsv, in the same order. Every referenced file matches its preparation pin. Encoded inputs have more than one byte, and original/encoded-plus-one lengths fit the 24-bit observation fields. The corrupt-last-byte, truncate-one-byte and append-zero operations at probe.rs44-53 are valid on this finite inventory. This was byte-length and literal-path verification, not font parsing or decompression.
- **Real decoder call:** probe.rs57-63 constructs a fresh initialized output of exact original length, fresh DecompressorOxide, out_pos0 and the locked core decompress call. PARSE_ZLIB_HEADER plus USING_NON_WRAPPING_OUTPUT_BUF keep checksum verification enabled. Acceptance requires Done, complete actual input consumption, exact produced length and full original-byte equality. No checksum-ignore flag, growable decoder, expected-length-only result or host roundtrip substitutes for the actual wasm call.
- **Altered inputs:** all four kinds use fresh state and buffers. A damaged/truncated/appended stream is rejected only by its actual returned status/consumption/length/equality predicate. In particular Done alone cannot accept a trailing byte. Node records the raw packed status and counts as well as acceptance. A negative unexpectedly accepted by this predicate makes the cohort exit2 at run.js22, rather than being normalized into success. Whether the 32-bit implementation actually yields each expected observation remains unperformed.
- **Valid-result packing:** probe.rs64 bounds consumed/produced below2^24. Status occupies bits0..7, consumed8..31, produced32..55 and acceptance56. Every valid packed return is below2^57 and therefore has no signed-i64 ambiguity. run.js14-17 recovers the signed i8 status and exact counts using BigInt masks before Number conversion. Each field is below2^24, so Number precision is sufficient. The sentinel defect is separate from this valid-result layout.
- **Runtime boundary:** run.js4-8 checks the actual compiled module's import list before instantiation and requires probe to be exported. Any module/instantiation/trap exception produces exit3 and stderr. The two fixed loops yield exactly 128 rows if they complete. JSON contains only ordinary numbers, booleans and strings, not an unserializable BigInt. No external wasm imports, filesystem callback, font discovery or Node hook is supplied to the instance. The actual import list and compiler/child exits still need future receipts.
- **Producer identity:** PREPARATION.json explicitly names the pinned1.97.1 rustc, wasm32-unknown-unknown target, actual cached miniz0.9.1 rlib, dependency lookup directory, ThinLTO/bitcode/opt-level2 and exact output path. The cached fingerprint identifies default/with-alloc and the actual adler2 dependency. Dep-info names the current cached miniz0.9.1 sources. These are honest inspected cached artifacts, not fabricated original build exits or a shipping ordinary-profile proof. The Node binary, actual rlibs and sysroot inputs are pinned. Rustc/Node have not been invoked by this reviewer.

## Scope and pending qualification

This is a private functional experiment on these exact fixed assets and this explicit wasm32 producer. It cannot prove every target, font manager/trait-source integration, profile, deployment, package or arbitrary corrupted-input decoder behavior. Original host observations remain their actual separate scope. F308's fixed-byte/order/license, output/hash, current constructor/error, feature/API and final memory/provenance gates remain pending. No timing, size benefit or RSS result follows.

Root's actual future compiler wrapper must retain child exit/raw output and authenticate the generated wasm before Node. A failed compile is not a valid probe artifact and must not fall back to stale bytes. This review inspected the declared compile plan, not an unprovided or executed wrapper. No runtime authorization, successful producer or product pass is recorded here.

Additional dependency source identities read for the core contract:

| Actual file | SHA256 |
|---|---|
| `miniz_oxide-0.9.1/src/inflate/core.rs` | `41a52ea2145885701df41e77b4427aecfa0669971bbc7abb7c90bfe2cfe9fd74` |
| `miniz_oxide-0.9.1/src/inflate/mod.rs` | `24a041eeb9404079395fd8ac5a51b8e2494fdf46a511681bb727e0b2b7017b57` |
| Actual wasm miniz dep-info | `f0d3d9950c271a3fba33f42ea773a45e7e718c905be092dbfa94af6ace63acf2` |

No compiler, Node, wasm, product, decoder, parser, test or measurement was executed. Only this private review file was written. Original candidate bytes remain unchanged. Review pass ended.
