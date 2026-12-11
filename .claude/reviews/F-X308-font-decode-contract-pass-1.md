# F-X308 font decode contract review, pass 1

Independent source-only review. Verdict: **0 defects, 0 smells, 0 nits in the bounded source-preparation contract**. This is not whole F308 design approval, an infallibility proof, permission to generate assets, a dependency decision or an implementation gate.

## Authorship and reviewed identity

I did not author this packet. Scope (`scope_successor_design_review`) explicitly confirmed authorship of REPORT.md and its manifest members in the review handback, including REPORT SHA256 `4c656252b4a4857c74232de5f0a5bbbbcd171d2b1af0e41a00244d81aff80d19`. Root's earlier contrary attribution is not used as independence evidence.

Reviewed packet: `/private/tmp/s961-f308-font-decode-contract-closure-1`.

- MANIFEST.json SHA256 `471c7d39646d39c39d95d7a84b01941a2a808017b9452a02a2e294ba8e4dd1cb`.
- REPORT.md SHA256 `4c656252b4a4857c74232de5f0a5bbbbcd171d2b1af0e41a00244d81aff80d19`.
- SOURCE_PINS.json SHA256 `971d4b1465fa71208c7f6082c848416166b7bada1c7ae9a52c8a025ec8718fd7`.
- All five manifest members and all 29 pinned source/contract/dependency files matched their exact hashes and lengths at this pass.
- All 32 original TTF hashes and lengths, in the actual `include_bytes!` source order, matched. Sum: 9,344,052 original bytes. All 14 pinned license, notice and subset files matched. This was byte custody inspection, not font parsing or decoding.
- Canonical F308 draft SHA256 `ed024a9e8d9d4063b08420f5553f868cb8fd51ec555d4c9bd7daa9b7c33a6bf6` matched its packet pin.

No product, parser, decoder, import, compiler, test, install, renderer, native application or measurement ran. Only source reads and metadata/hash authentication were used. No canonical, product or packet member was changed. This review file is the only output written.

## Findings

Defects: 0.

Smells: 0.

Nits: 0.

## Source and contract assessment

| Boundary | Source checked and conclusion |
|---|---|
| Infallible versus fallible surfaces | `crates/oxml-layout/src/bundled_fonts.rs:36` returns static slices. `font.rs:1429`, `font.rs:1488` and `font.rs:1697` are infallible construction paths. Only `font.rs:1509` supplies the deterministic constructor Result. REPORT.md:7-11 and 79-85 correctly refuse to treat that one Result as a solution to all existing surfaces. |
| Actual byte-request boundary | Locked `fontdb-0.23.0/src/lib.rs:864` uses the existing Binary trait object. Its `Source::Debug` at 881 accesses AsRef, and `with_data` at 900 accesses AsRef without a decoder error channel. REPORT.md:41 and 81 explicitly include these consumers. Lazy means first actual byte request, including Debug, rather than an assumed first shape. |
| Metadata registration and ordering | Locked fontdb `load_font_source` at 203 parses the real collection count and accepts/skips faces in index order. `parse_face_info` at 1034 includes names, OS/2 and post-derived style. `push_face_info` at 587 skips parsing and replaces the dummy ID with the actual insertion key. REPORT.md:35-39 requires exact complete metadata, accepted/skipped indices, defaults, insertion order and old query comparison. Generated metadata is correctly pending, not inferred from family labels or original byte custody. |
| Existing selected-font failures | `font.rs:2941` retrieves actual bytes/index, and 2954 parses and applies selected variation values through the existing Result. Coverage fallback at 2721 continues after resolve errors. REPORT.md:24 and 29 therefore correctly distinguishes preserved selected-font policy from a new decode error that could disappear into a fallback. |
| Ownership and caller isolation | Current selected Binary conversion at `font.rs:4245` recognizes actual Arc source identity for within-manager collection sharing. REPORT.md:45-51 requires an authentic source-owner construction link, one decoded Arc per original source, exact face index and no second selected-byte materialization. Its outer OnceLock `get` requirement preserves caller-only construction at `font.rs:1697`. It does not treat equal IDs, labels or bytes as global source identity. The public all-source API explicitly materializes all 32, rather than secretly doing so at manager startup. |
| Real consumers and held outputs | Word constructors at `crates/rdocx-layout/src/engine.rs:4210` and 4222 and PPT constructors at `crates/rpptx-render/src/lib.rs:247`, 257 and 384 use the actual manager paths. Current `font.rs:3983` and 3999 clone selected payload Arcs into output. REPORT.md:25-27 and 49-51 retain those actual owner/lifetime edges. The static construction inventory labels itself lexical, not an executed call graph. |
| Decoder result and framing proof | Locked miniz 0.9.1 `inflate/core.rs:1400` returns status, input consumed and output written. The iterable wrapper at `inflate/mod.rs:318` discards input-consumption information. The exact output-size/out-position preconditions are at core.rs:1428-1442. REPORT.md:59-71 correctly requires fresh state, fixed complete stream, initialized exact-size output, nonwrapping and zlib flags, checksum enabled, Done, exact input consumption, exact output length and original bytes. Done alone does not satisfy the proposed proof. |
| Target and configuration scope | Miniz core.rs:200 selects distinct 32/64-bit buffers and 567/579 distinct fill paths. Its checksum branch at 2076 also depends on cfg(fuzzing). REPORT.md:75 requires the actual version, unified features, target/endian/alignment paths and release/test configurations, covered by a reviewed source argument or bounded target evidence. It explicitly rejects a host-only roundtrip as universal proof. The future artifact recipe must identify relevant cfg as well as Cargo features. No such proof is claimed here. |
| Dependency boundary | Workspace `Cargo.toml:134` already names miniz 0.9, while the layout crate manifest has no direct decoder dependency. Cargo.lock retains both miniz 0.8.9 and 0.9.1 and both fontdb versions. REPORT.md:33 and 57 keeps the locked 0.23 parser separate and requires explicit adoption of any new direct edge. It does not infer authorization from an existing transitive package. |
| Original assets and packaging | `crates/oxml-layout/Cargo.toml:13` includes TTFs and license/notice/subset files, not proposed zlib siblings. `docs/hld/15-build-and-toolchain.md:403` specifies explicit archive inventory, and 485-500 preserves licensing and added asset provenance. REPORT.md:89-93 correctly keeps encoded hashes/lengths and metadata null until an actual producer, preserves originals and notices, identifies Q12 as unanswered, and separates archive growth from measured linked-artifact size. |
| Memory and composition | REPORT.md:93 includes compressed constants, source/trait/control owners, metadata, decoded slots/buffers, selected manager/output edges and transient decode work. It explicitly retains process-global decoded lifetime. F308 draft:114 and F286 plan:324-326, 382-394 require actual omission/equivalence, history, capacity and failure reconciliation. This candidate does not silently add an omission selector, call the new roots mandatory, or turn this source review into F286 memory proof. |

## Remaining technical prerequisites, not findings against this preparation

The packet deliberately stops before supplying the exact future encoded assets, complete generated FaceInfo producer output and the same-decoder/flags/state/buffer/target proof. REPORT.md:9, 39, 75-85 and 97-99 retains those gaps. That is consistent with canonical F308 draft:28 and 143, where lazy AsRef/error closure blocks approval.

Before any actual lazy infallible Source can be admitted, independent review must discharge that fixed tuple and its target/configuration domain. A real reachable valid-ordinal error cannot be converted to panic, an empty payload, None, another decoder or another font. If the proof fails, the report's eager or API/representation alternatives remain unselected and need their own closed contract. Source inspection here neither proves all fixed streams infallible nor proves lazy decoding universally impossible.

F300's immutable base/source-owner link is a proposed provider contract, not implemented authority. F308 must reconcile the exact same decoded owner rather than retaining a duplicate F300 selected-byte owner. F301 caller/public representation choices remain separate. Actual old parser metadata/error behavior, caller-only noninitialization, malformed caller/embedded behavior, selected metrics/glyph/render equality and held output lifetime still require their declared functional controls. No current performance, memory, artifact-size or final hash/pixel pass follows.

Q12, the proposed 32 new asset files and crate inclusion, the direct decoder dependency, feature/profile choices and eventual implementation are not approved by this review. The original F308 final gates remain pending. End of this bounded review pass.
