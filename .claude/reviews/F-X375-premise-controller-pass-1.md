# F-X375 integration premise controller, pass 1

## Verdict

1 defect, 0 smells, 0 nitpicks. The frozen proposal is not ready for execution. The observation parser rejects the normal libtest preamble on the first emitted marker line. No remediation was performed in this review.

W denotes `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex`. P denotes `W/.claude/scratch/F-X375-premise-controller4`. This is an actual different-author static protocol assessment. The reviewer authored neither this controller nor Source5's observation. P/HANDOVER was read first. The review covered current approved plan d655b309, Source5 HANDOVER/assessment/full-authentication provenance, actual partial Base3 seal/log, complete937-line controller and full predecessor delta, preserved reference, AST comparison claims, selectors, historical mappings, guards, output union and supervision/finalization paths.

Only this canonical report was written. No Source, progress, plan, status, packet, other report or evidence changed. No controller/helper/project import, AST execution, control, Cargo, compiler, formatter, runtime, process/target probe, cleanup, commit or network write occurred. Held worktrees were not accessed. No execution grant is supplied.

Direct SHA-256 reads confirm controller `79f861a61a642337d99590b0fa7bb2085c7a6b65892429f5a5ff48c70b5ae82c`, manifest `aabfcca5f5b9e8d5380767b27f0bda8ff60003979da5f3b2782425f2b448495f`, HANDOVER `fa25ffdbe63a741aa851fe0e2302d39d4455974a317a886246e684a1be8e8835` and INPUT-PINS `4983bfadea8c9ddce2cf6368bdbfc3047e7af7d59ba8f4253a87618a00f3d73b`. REFERENCE-controller3.txt directly compares equal to actual reviewed controller3. These bounded checks do not impersonate Root's full packet, source, archive, tool or target admission authentication.

## Defects

### D1. The first valid observation can share the libtest status line and is rejected before buffer preservation

**Severity**: blocking protocol defect.

**Location**: `P/controller.py:529`, with marker discovery at :520 and JSON slicing at :530.

The selected command at `P/controller.py:547` uses the pretty libtest harness with `--nocapture --test-threads=1`. That harness writes `test row_boundary_public_edits_survive_saved_reopen ... ` before the test's uncaptured output, without a terminating newline. The actual previous execution retains this exact preamble at `W/.claude/scratch/F-X375-base-run3/inner/case-integration.log:3`. Direct hexadecimal inspection places its56 bytes at zero-based byte offsets16 through71. The newline at offset72 precedes the old panic on line4. The panic path can begin with a newline, so that prior newline is not evidence that a subsequent println begins a fresh line.

Source5's first println at `W/crates/rdocx/tests/integration_test.rs:53600` has no leading newline. Its format string at :53601 starts directly with F375_SAVED_CONTROL_MAIN_ROW. Consequently valid uncaptured output can be a single physical line containing the exact libtest preamble followed by the marker and valid JSON, beginning the marker at offset56 within that line. This is normal harness framing, not malformed source output.

The controller deliberately discovers the marker anywhere in the physical line at :520, then asserts that the same line starts with it at :529. A correctly emitted first observation with the harness preamble therefore raises before :530 to :540 can decode or persist its JSON/binary buffer. The full raw log and line binding remain retained, but the proposal fails its central requirement to retain the actual raw buffer before classification and cannot collect the expected premise observation. The later classifier cannot correct this earlier rejection.

Accept the exact optional libtest preamble followed by the exact marker, while continuing to reject arbitrary prefixes, duplicate markers and malformed JSON. Retain the original physical line and both line/marker byte offsets, then decode the suffix after the authenticated marker boundary. This can be repaired in the controller alone without changing frozen Source5, its assertions or fixture. Preserve this proposal as the reviewed failed predecessor and obtain a fresh independent pass before execution. This is a static finding, not a claim that Source5 has already emitted output.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other protocol assessment

The four-primary schedule at `P/controller.py:632` is appropriately narrowed to integration check, one conditional existing integration no-run build, one positive list and one exact integration case. It has no lib test binary build, Native/atomicity rerun, whole suite, retry or version-only child. Maximum child time9420 plus80cleanup grace fits15000inner and16200outer. Unique actual integration target/source/test executable admission at :467 and :644 requires exact opt1/debug2/assertions/overflow/test profile, fresh:false, owned-target containment, X_OK and a separate retained copy. Membership at :655 requires the existing exact selector once and rejects benchmark substitution.

Grant at `P/controller.py:147` binds readonly Source5 purpose, actual controller/manifest/catalog, tree/target, existing-target reuse, latest partial Base3 seal and Root's separate exact device/inode/UID/full-mode identity. Root must supply a distinct fresh empty owned fixture directory. Target initial admission at :269 rejects identity/ownership/symlink drift and verifies all1113archives plus587current originals before work. Inner seeds these unions at :364 before compiler overwrite. The controller contains no target reset/create/delete or Source mutation/restoration path.

`P/controller.py:210` preserves all three runtime seals and original Base1 exclusive ownership plus Base2/Base3 reuse identity. Base1/2 compiler failures stay failed setup evidence. Actual Base3 session89004 has10clean waits, check/build/lists/atomicity0 and three limited Native RED observations. Its source-cited scopes remain controlled span growth, controlled leading increase and first helper raw coalescing. Integration remains unqualified before its setter and complete Base stays false. The source guards and PRIOR-NATIVE-APPLICABILITY retain unchanged Native/Python and the other5130 tracked inputs without rerunning or extending those prior observations.

`P/controller.py:248` merges actual Base3 check then build reports, binds every current original to its latest retained copy and preserves the entire older archive union. The unchanged archiver at :425 preserves all reported filenames/executables, including safe partial compiler outputs, before advancing current witnesses. Unreported prior originals remain guarded at :456. Missing reported paths disqualify compilation. Later stages and finalization guard both unions, with no hardlink or cleanup path.

The full5131 Source5 map remains required at `P/controller.py:288`. Input guard at :178 retains all Source1-5 and controller1-3 packets and the separate progress checkpoint. Only the original Source4 central runstate path maps to exact frozen d5c04 reference at :195. Only the Source5 historical progress path maps to exact86d700d5 BEFORE reference at :201. All other input pins check original paths. Direct reference hashes agree with those historical identities. Current approved plan, Source5 assessment/authentication and future exact grant remain separate current authority. The live progress/runstate are not silently substituted for historical pins.

Apart from D1's line-boundary failure, raw preservation is correctly placed before semantic predicates at `P/controller.py:512`. The whole raw log and exact line bytes/offsets/hashes persist before decoding. Actual decoded JSON persists before schema checks, valid nonempty integer byte arrays become separate byte-compared binary files, and RAW-BUFFERS precedes classifier admission. Wrong panic, extra observations, unexpected exit0, wrong owner or intended setter53716 cannot qualify the initial53604 observation at :577. Classification explicitly retains semantic_RED=false, full_Base_collection=false and setter_reached=false. Successful observation collection itself returns101 at :678 and requires Root raw adjudication, not feature/provider/bridge success.

The new record_bytes at `P/controller.py:101` preserves Q127 full-write/fsync versus close first-error object/trace semantics. observed_case at :543 retains an earlier stage/wait exception while independently attempting raw preservation, artifact guard and fixture snapshot. The ordinary pinned helper4c supervisor and stage/safe checks remain inherited, with primary-before-observer provenance, actual finally waits and owned fresh TERM20 without KILL. Current tool/profile/environment guards stay in force. No actual wait or Source5 result is supplied by this static proposal.

Main/outer Q126 finalization at `P/controller.py:684` and :806 retains the TERM capturer through guards and bounded exclusive persistence attempts, checks original masks, retains pending stop once and restores handlers last. Existing primary/completion/fallback/terminal records distinguish actual preceding write returns from unknown future persistence. First exceptions remain primary and later faults supplemental. The outer returns the actual inner exit only after supervision and persistence attempts. Separate idle/resource adjudication remains Root's responsibility.

## Handback

D1 requires a separately owned controller remediation and fresh independent review. No execution should be granted for the current frozen proposal. Root authentication and exact execution authority remain separate even after a clean successor review.

Actual Source5 typing/observation, premise explanation, integration semantic RED and complete Base remain open. Product repair is not authorized. Fixed six-direction/installed/mutant/scoped/HLD/product microscope/integration and original schema/Word/typing/Source/resource/hash49/CI/SemVer/F286/full verification/sprint review/final obligations remain pending. Review ends and control returns to INT.
