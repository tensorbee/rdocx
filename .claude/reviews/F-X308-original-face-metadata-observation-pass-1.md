# F-X308 original-face metadata observation audit, pass 1

Verdict: 0 defects, 0 smells, 0 nits within this host diagnostic and its retained custody. The observed 32 metadata rows and 32 original-byte/face-index joins are supported. This is not approval of shipping generated constants, a complete dependency producer chain, or all-target behavior.

## Scope and method

Read only the helper, actual receipts, raw streams, original inputs, current library/source metadata and archive. No probe, compiler, parser, font load or other product operation was rerun. The archive remains unchanged with its historical pending-review label. The actual execution paths are the original private paths, not archive relocation paths.

Original packet: `/private/tmp/s961-fontdb-metadata-probe-1`. Archive: `.claude/scratch/S96.1-design-inputs/f-x308/original-face-metadata-1`.

## Actual execution and custody

| Child | PID | UTC start | UTC finish | Actual exit |
| --- | --- | --- | --- | --- |
| compile | 30350 | 2026-11-11 07:27:19.980320 | 2026-11-11 07:27:20.632573 | 0 |
| run | 30370 | 2026-11-11 07:27:20.633401 | 2026-11-11 07:27:20.933902 | 0 |

The recorded compiler is the absolute pinned Rust 1.97.1 toolchain binary. Its command uses edition 2024, the selected existing fontdb rlib, its dependency search directory, ThinLTO and embedded bitcode. The run consumes the exact original TSV. These are the actual two children, not inferred exits from later output. Source: `/private/tmp/s961-fontdb-metadata-probe-1/EXECUTION.json:136`.

| Retained item | SHA-256 |
| --- | --- |
| helper source | `0e1d362a30ed82cb2df502e1f3842cadc74bd73abfacf50576ba4b8c698714e1` |
| execution receipt | `806e6ab8537f4b5dab117c93e7749bb2a40f441b9c778668d332c81f228f8d11` |
| executed binary | `ed76b702b2cb6a90b71469e6adde9db47d1db9781a575718a5779359d36d0117` |
| both compile streams, each empty | `e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855` |
| run stdout, 3617 bytes | `1db683435c00509906af7e9a5cb01f644e06922b28f173f388802cd8fad3c5c5` |
| run stderr, 9 bytes, faces=32 plus newline | `ab251492324f8a7051e8818a37b44a16ea09881b1816098d57a37cbd5c3f17d1` |
| archive manifest | `a650e8b361eb6b86abb0436106d7c69c1eabdc1744ce981a6757767f1fef5b7f` |
| original TSV | `4d46761764f95bc5713e15e752bff02584224b7302e494c71e05b598587667e6` |

Independently matched all seven archive members by hash, length and exact original bytes. Both complete 86-entry before/after SHA maps are equal, and every current named file independently matches its recorded SHA. They cover 32 originals, 32 encoded companions, 14 legal files and eight helper/tool/library/metadata inputs. The binary and four raw stream hashes also match. The maps are hashes, not a separately recorded full file-length inventory. Sources: `EXECUTION.json:3`, `EXECUTION.json:181`, `EXECUTION.json:269`, archive `MANIFEST.json:3`.

The audit's first production-roster assertion used a whole-file include_bytes scan and encountered two additional cfg(test) includes. Restricting that read to the production section before cfg(test) gave the actual 32-entry roster. This was an audit utility premise correction, not a diagnostic or product failure. No file was changed.

## What the diagnostic actually establishes

The helper creates one fresh database, reads original files in TSV order and loads each original Vec through load_font_data. It checks added faces and iterates only the new tail. For each face it obtains the selected source bytes and index through with_face_data, asserts exact equality with that original and the face index, and prints the metadata. No system-font discovery is invoked. The encoded TSV column is not decoded or loaded by this helper. Source: `probe.rs:4`, `probe.rs:9`, `probe.rs:11`, `probe.rs:14`, `probe.rs:15`.

The production include_bytes section has the same 32 originals in the same order. The ordinary deterministic database builder also creates a fresh database and loads that roster in order. This is an order/source correspondence, not execution of FontManager construction, aliases, queries, shaping or layout. Sources: `crates/oxml-layout/src/bundled_fonts.rs:36`, `crates/oxml-layout/src/bundled_fonts.rs:176`, `crates/oxml-layout/src/font.rs:4237`, `crates/oxml-layout/src/font.rs:1509`.

All 32 raw rows have ten columns, unique ordinal 0 through 31 in that order, index 0 and source equality true. The printed IDs are the actual local database IDs InnerId(1v1) through InnerId(32v1). They are not durable shipping identities. The helper prints families including language, PostScript name, style, weight, stretch and monospaced. Together with separately checked source and printed ID/index this covers every FaceInfo field. Sources: `probe.rs:18`, `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/fontdb-0.23.0/src/lib.rs:811`.

The four Liberation Mono rows, ordinals 21 through 24, are the only monospaced rows. Every stretch is Normal. CJK/Hebrew subset originals at ordinals 28 through 31 actually report Thin names and weight 100. These values must not be silently replaced with expected Regular/400 labels. Exact per-face family/language strings and metadata remain in `run.stdout:1` through `run.stdout:32`.

The actual fontdb path wraps loaded data in Binary source and derives the selected index/bytes from the stored source. The join therefore checks the selected face data, not merely a separate caller-side original hash. Sources: fontdb `src/lib.rs:195`, `src/lib.rs:203`, `src/lib.rs:685`, `src/lib.rs:698`, `src/lib.rs:721`, `src/lib.rs:864`.

## Dependency provenance limits

The selected existing rlib is `target/release/deps/libfontdb-8241a035e3ba9002.rlib`, SHA `abe720cf2d5af90420af6fe6a094ab3ee0396110a826687c4987710d4e3c8a05`. Its matching fingerprint JSON SHA is `95827094599a4b4b69f7146cde5f88c5f66042e44692be4773d4466a46d0b488`. Dep-info names fontdb 0.23.0. The receipt's copied fingerprint agrees with the current sidecar. It records fontconfig/fontconfig-parser/fs/std features, empty rustflags, host compile kind and four dependency fingerprints. These are metadata facts, not a newly authenticated historical producer exit or an all-target feature proof. Source: `EXECUTION.json:91` and `target/release/.fingerprint/fontdb-8241a035e3ba9002/lib-fontdb.json:1`.

The locked fontdb 0.23.0 crate checksum is `457e789b3d1202543297a350643cf459f836cade38934e7a4cf6a39e7cde2905`. A later read-only audit matches the cached crate SHA and all 14 extracted file members to current registry source. This authenticates the primary source read during this review, not retrospectively the full selected rlib build. Source: `Cargo.lock:596`.

The recorded 86-entry maps do not cover the full transitive compiled dependency graph, toolchain sysroot or historical producer source/config receipts. Current late lookup associates the four fontdb dependency fingerprints with existing slotmap, tinyvec, log and ttf-parser libraries. The matching ttf-parser fingerprint is `ttf-parser-fe1d6afda3a96b5e`, with current rlib SHA `22fc9092d2666ca664ee4766167156736ca88f096703bee97f5c10013335b638`. This is a late current lookup, not an original before/after guard. Its own core_maths dependency confirms the graph extends further. Do not infer a fully retained transitive producer chain from successful linking. Source: `target/release/.fingerprint/ttf-parser-fe1d6afda3a96b5e/lib-ttf_parser.json:1`.

The experiment establishes host observations for this exact helper, actual selected library and original 32 assets. It does not generate shipping constants or qualify a generated metadata table, encoded decoder integration, platform-dependent selection, malformed-font errors, concurrency, footprint, all-target behavior or F308 completion. Those remain separate design and implementation proof obligations. The original diagnostic provides no time or memory result, despite having child journal timestamps.
