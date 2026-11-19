# F-X354 residual application and runtime review, pass 1

Independent reviewer: Codex. Review mode only. Defects: 0. Smells: 0. Nitpicks: 0.

## Subject and limits

This pass audits the actual private residual application, fresh compilation, two exact discoveries and two Native test bodies. It does not rerun any helper, compiler, candidate function or test. It does not approve the whole F-X354 contract, semantic mutant coverage, provider behavior, resource acceptance or final feature acceptance. Regression was compiled and preserved, but was not executed in this phase.

The reviewed application preparation is `/private/tmp/s961-f354-residual-application-preparation3`, with helper SHA-256 `185c8a0283130086d9446d641e4e245d2ac64e8fc6a88668cc587059ae2ef9d8`. Its source-only review remains separate at `.claude/reviews/F-X354-residual-application-source-pass-2.md:1`. The source proposal is `/private/tmp/s961-f354-residual-contract-source-proposal4`, independently reviewed at `.claude/reviews/F-X354-residual-contract-source-pass-4.md:1`. Their complete physical packets and the actual grant's packet bindings matched independently. The current pass does not replace those source reviews.

## Actual application

The actual authority is `/private/tmp/s961-f354-residual-application-auth3/ROOT-RESIDUAL-APPLICATION-GRANT1.json:1`, SHA-256 `aeed7f050ba7c4d0c6baa29db595586d08214bf21129796f036a2c8992d5996e`. Its issuer, permitted operations, denied operations, helper, source reviews, proposal, physical packets and all referenced rows matched the actual files. I checked 37 unique referenced files and the complete closed packet inventories.

The actual receipt is `/private/tmp/s961-f354-residual-application-auth3/RESIDUAL-APPLICATION-METADATA-RECEIPT1.json:1`, SHA-256 `4eb2fd35173502d1d1293f37e5bdb402819f330d1bc626dc04656d14694b97d1`. Native changed from SHA-256 `4e804f2d86b1ea8e2865abe0b07ef4841c02a4e62c2b871bf542f86f1759de87` to `843a76125d3c92239fabab1f583d5357b25ac772740534d2767b6d7d5b3f4e5a`, 4685757 bytes. Its actual bytes equal the complete reviewed proposal. The beforeimage equals the complete reviewed before source. Device, inode, ownership and mode stayed fixed across the single write. The receipt records the full write, fsync and successful close, with no later close errors.

I independently matched all 5338 actual source file rows and all 146 directory rows against the after catalogs. All 5337 peer files and all directories match their before rows. The after file catalog SHA-256 is `90d239e6c99c693c8daa3bfbea4548090cfdfab5d2e67765f2bb2b203678f35d`, and the directory catalog is `f53944f6b37e43675b763eb11339f427ff8e5e355be977f899e76daaf60b8be0`. Evidence: `/private/tmp/s961-f354-residual-application-auth3/RESIDUAL-after-application-source-catalog1.json:1` and `/private/tmp/s961-f354-residual-application-auth3/RESIDUAL-after-application-source-directories1.json:1`.

The Native beforeimage and both previous executable copies were preserved before the source write. The three actual `/bin/cp -c -p` children waited successfully with empty streams. Their preserved bytes, mode and mtime match the originals, with distinct inodes. The previous executable pair totals 439719240 bytes. The application stdout contains one complete receipt frame and its stderr is empty. `/private/tmp/s961-f354-residual-application-auth3/TOOL-TRANSCRIPT1.json:1` correctly binds the actual external tool session.

The later source epoch is explicitly data only, with separate runtime authority required. Evidence: `/private/tmp/s961-f354-restart68-root-decisions1/ROOT-RESIDUAL-SOURCE-ADOPTION1.json:1`, SHA-256 `7d79f924f9a7cf7da69a6e11f73428f89befa88e0491a98aa5c7d9e827801bea`.

## Actual compilation and execution

The application, check, build, discovery and body journals contain durable launch records before their ordered waits and terminal observations. I matched the raw launch, every intermediate wait and final records, session identities, exit codes, request bindings and file ordering. The actual terminal joins are application `e03cb3/session29083/c81b81`, check `2df582/session83497/e44512`, build `4d883e/session7302/0804d9`, discovery `71b8c8/session65232/a97b18` and body `b780ac/session26559/e20036`. Each terminated with exit 0. Evidence: `/private/tmp/s961-f354-residual-application-auth3/APPLICATION-TOOL-JOURNAL1/OBSERVATION.json:1` and the four `RESIDUAL-{CHECK,BUILD,DISCOVERY,BODY}-TOOL-JOURNAL1/OBSERVATION.json` files under `/private/tmp/s961-f354-restart68-root-decisions1`.

The actual check and combined build use the pinned Rust toolchain, private target, locked offline dependencies, two jobs and stack setting. Cargo's JSON contains no compiler diagnostics and ends with successful build completion. Both recorded executable rows occur verbatim as actual compiler artifacts with `fresh: false`. Native is `fc9d5b49d7f44e3a08a3dec45766d8125b8f1040348a67818c8dcef046c34816`, 203766088 bytes. Regression is `d36c41c58b318dc67be37bd3ca1cbc25fac7956a29409f0a4f396283df5d5f7e`, 236011024 bytes. I read and matched only those selected actual Target files, with no Target census. Evidence: `/private/tmp/s961-f354-restart68-root-decisions1/RESIDUAL-ARTIFACTS1.json:1`.

Both fresh executables were subsequently cloned and independently rehashed. Their bytes, mode and mtime match the selected artifacts, their inodes differ, and the actual copy children returned 0. The preserved pair totals 439777112 bytes. Evidence: `/private/tmp/s961-f354-restart68-root-decisions1/RESIDUAL-ARTIFACT-PRESERVATION1.json:1`, SHA-256 `30f884a175c4054cc5129cd0690c07eceac098084e7c1e41636fb6beb27cc2a2`.

The separate body grant binds the exact successful discovery result SHA-256 `80b97f471703236e4fc1512930cdd2a5f46a9ab459e1b77546bc3b0b267afa47`, recorded before that grant. Both discoveries list exactly one named test. Both bodies actually report the selected test as successful, with one passed and no failures. The runner authenticates all source rows, directories and both artifact rows before, between and after children. It uses exact selectors, waits each child and records raw streams. Evidence: `/private/tmp/s961-f354-restart68-root-decisions1/RUN-RESIDUAL-SELECTORS1.py:10`, `:23` and `:30`, plus `/private/tmp/s961-f354-restart68-root-decisions1/RESIDUAL-BODY-RESULT1.json:1`, SHA-256 `080cfaec0ca9f53e77c2f77650b92664992bfb27bcb195e6ca69305615d938ea`.

## Assertion meaning and stderr

The destination test covers both note families and nine independent absent, matching or rebound v/o destination pairs, through ordinary and scoped routes. It checks exact retained bytes, only the two canonical w/r removals, unchanged held inputs, parsed note identity and text, and actual resolved VML and Office attribute namespaces. Evidence: `/private/tmp/s961-f354-restart68-m6-source1/crates/rdocx/src/document.rs:108425`.

The generic producer test covers both families, append and replacement, and ordinary and scoped publication. It checks complete producer and retained payload bytes, real save/reopen, exact ordered note facts, producer owner bytes and identity, a real public addition with both missing special notes and the new Normal note, unchanged properties and held storage, actual body reference and new owner text, then a second save/reopen. Evidence: `/private/tmp/s961-f354-restart68-m6-source1/crates/rdocx/src/document.rs:109010` and `:109054`.

The v/o body stderr is empty. The generic body stderr is not empty: 50104 bytes and 1328 lines, all existing `FX211_PREPARE_STAGE`, `FX211_DRAWING_STAGE` or `FX211_FLUSH_STAGE` output. Its SHA-256 is `9088defd5dde3e73752c07f09216b3937a5712270618775d4174906d7f787474`. Both controller stderr files are empty. The recorded 8.59 second check and 22.28 second build durations are historical outputs, not performance qualification. Evidence: `/private/tmp/s961-f354-restart68-root-decisions1/RESIDUAL-BODY-NATIVE-2-STDERR1.log:1` and the actual check and build journal observations cited above.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

This is a finite acceptance of the reviewed private application and the two actual residual bodies only. No observed attack, universal race immunity, whole-contract completion or final acceptance is asserted. Review pass ended without remediation or shared-state changes.
