# Fixed-font host observation audit, pass 1

The actual recovered host experiment has32 positive exact decodes and96 rejected controls, with complete32-row membership and128 calls. The first attempt remains a failed compiler/linker child. No decoder execution happened in that attempt. This audit finds no result or fixed-input mismatch. The receipt limitations below retain their actual scope.

The reviewed files are under /private/tmp/s961-fixed-font-miniz-probe-1. Source is still a0387a036add9e5a475a46c75b4a9e8328f229c0c6aa5831b13650eb533329ee and INPUTS.tsv is still4d46761764f95bc5713e15e752bff02584224b7302e494c71e05b598587667e6. The earlier source review c92660e1bf3158a341f7bc8ced1c75a8c1b2410dc07fef7c5afe578571ccce1e retains its API/artifact/asset reasoning.

## Actual child and result custody

- EXECUTION.json records PID23681, actual rustc child exit1,07:18:50.856158 through07:18:51.334206 UTC. The raw error reaches native cc and reports an LLVM22 bitcode attribute unsupported by Apple's LLVM21 reader for the explicitly named selected miniz rlib. The source reached linking. It has no successful compiler exit and no decode result. The retained object files corroborate the reached stage, without becoming a passed artifact. Source is EXECUTION.json children and compile.stderr:1-9.
- EXECUTION-2.json records the exact prior receipt SHA057fe954889181196ef2e4d5c6f3b510579738360ecc802ddb2e68abc2bcd4e5. Its compile argv uses the same source/extern/dependency paths, a distinct probe-2 output and the added -C lto=thin -C embed-bitcode=yes. PID24249 actually exited0,07:19:33.184925 through07:19:33.562874 UTC. Compile2 stdout and stderr are empty. These code-generation/link settings recover this private host tool. They do not claim an eventual shipping profile. No decoder feature, source or fixed font was changed. Source is EXECUTION-2.json children[0].
- PID24269 ran the actual newly produced probe-2 and exact INPUTS.tsv, exiting0,07:19:33.564876 through07:19:34.169607 UTC. Its binary currently matches recorded SHA62b1d136e1fa55df8de71f740ea50df80b0ea7afdf28c03f6665160111180ec4, length810,232. Runtime stderr is empty. Source is EXECUTION-2.json children[1] and probe_sha256.
- The two before-pin maps are equal and contain85 entries. Every currently retained source, TSV, selected library, compiler, original font, encoded candidate and legal-source file matches its recorded hash. The recovered receipt records pins_after_equal true. The original input and source manifest is8663ae7a43060a59c7e2f4a1ab3f616c0adbd5798ebe56114c07b2a8f030919e. This audit independently reauthenticated actual retained bytes at its later read. It does not backdate a new source guard or historical library producer receipt.
- Actual run-2.stdout has exactly32 unique sequential ordinals0 through31 and six columns per row, with every row_okay true. Independently comparing its four status/count tuples against actual pinned input lengths gives, for every row, positive Done with consumed encoded length and produced original length, checksum Adler32Mismatch with the same lengths, truncation FailedCannotMakeProgress with consumed encoded length minus one and full produced original length, and trailing Done with consumed original encoded length. The trailing input has one extra byte, so it fails complete consumption. The reviewed source's row_okay expression also proves its positive output equality and rejects each control. These are all128 actual calls. Source is probe.rs:5-15,27-40 and run-2.stdout:1-32.

## Receipt limits and inference boundary

The execution JSON records child PID, argv, actual wait exit and times, but omits raw file paths and hashes in the original child rows. Attempt1 also lacks its own recorded immediate postguard field. Its pins are independently equal to attempt2's subsequent pre-compile map and to the current files. Attempt2 records a boolean pins_after_equal, rather than a serialized second map. The raw files still exist and this audit hashes them below as a later custody observation. Do not claim those digests were captured in the original child journal. No repeat is required to restate the existing evidence honestly.

The selected library and adler bytes match the reviewed artifact hashes. Their original producer invocation and successful historical build exit are not supplied by these receipts. The bounded experiment compiled and linked against those actual bytes, and exact0.9.1 source/sidecar provenance remains as previously reviewed. No ordinary artifact, all-target, no-default, WASM, shipping decoder error contract, packaging result or native-font/render outcome follows. The32 successful output byte comparisons cover the fixed supplied assets and their actual mutations only.

## Later raw custody observation

| File | SHA256 |
|---|---|
| EXECUTION.json | 057fe954889181196ef2e4d5c6f3b510579738360ecc802ddb2e68abc2bcd4e5 |
| EXECUTION-2.json | 7d72078fb99290b8c30cbe0f6fed9a0156fcd979d2e1bbd5b293f87a8dbdd4a8 |
| compile.stderr | f5fb26110e278af04917e6abac30c410e9c68e099222e2d4722af4642e544c3c |
| compile.stdout | e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855 |
| compile-2.stderr | e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855 |
| compile-2.stdout | e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855 |
| run-2.stderr | e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855 |
| run-2.stdout | 01121ebe8d8126a952d83759b90059c0a7697a9c443559a82bead7af4784e1ce |
| probe-2 | 62b1d136e1fa55df8de71f740ea50df80b0ea7afdf28c03f6665160111180ec4 |

This read-only audit invoked no compiler, probe, product, font parser or decoder. The observation review ends here.
