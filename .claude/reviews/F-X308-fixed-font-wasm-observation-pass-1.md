# F-X308 completed fixed-font WASM observation custody audit, pass 1

Independent reviewer: s96_parallel_readiness. This is read-only audit of an actual private experiment, not a rerun, product implementation review or all-target approval.

Verdict: 1 custody/metadata defect, 0 smells, 0 nits. No product-output defect is established. The bounded32/96/2 observation remains usable with the stage-specific provenance and limitations below. No rerun is justified by this journal-label defect.

## Audited custody

Canonical archive: .claude/scratch/S96.1-design-inputs/f-x308/fixed-font-wasm-probe-2. OBSERVATION_MANIFEST SHA256 e9795e7510c9e548e301fb9ee419505b426bcefb0a897f17eaecf2213d21d5e4 authenticates all11 files. Every member byte length/hash matched, and every archived byte matched the corresponding retained original under /private/tmp/s961-fixed-font-wasm-probe-2. The four-member source MANIFEST remains1688f88d7b3631eed557e1a823fc6a702372363a861635f3ce79457031adf074. Original EXECUTION.json SHA256 is1a4263a958ecfe07defa83f1a8bc0b1d204e62e78bc6e5cac3a7b462f058f16b.

The final105 journal paths currently match their recorded SHA256 values. This current rehash is not a reconstructed historical before/after snapshot. The receipt records each post_guard_equal and final pins_after_equal as true. Stage-specific interpretation is limited by D308-W1 below.

## Defects

### D308-W1, a mutable journal aliases the expected-pin map and retroactively mislabels the generated artifact as a before pin

Citations: canonical fixed-font-wasm-probe-2/EXECUTION.json:5, :110, :112-158 and PREPARATION.json pins_before_execution. The final pins_before map contains the newly generated probe.wasm at line110, although that digest is a post-compile artifact binding, not a precompile source pin.

Root supplied the actual orchestration sequencing from retained tool transcript chunk4b1ff2/session20247 and completion34f741 during this audit. The journal's pins_before references the SAME mutable dict used by the controller. The compile child guarded104 paths before/after. AFTER compile0, the controller recorded the actual WASM hash/stat and inserted it into that dict. The Node child guarded105 paths before/after and the final guard used105. No immutable per-stage snapshot was retained. Therefore the final JSON label cannot substantiate a105-file precompile guard, nor a pre-existing expected WASM digest.

Required custody disposition: retain the original JSON unchanged and append a separate explicitly retrospective exact-controller/stage erratum tied to those actual tool receipts. Distinguish104 compile inputs from the post-compile artifact addition and105 run inputs. Do not backdate a new snapshot or call the generated hash an admission pin before production. This correction does not alter the actual source, binary, child exits or raw observations and does not require recompilation or execution. The actual sequencing above is attributed to Root's tool-transcript account, not an independently retained pre-stage dictionary reconstructed by this reviewer.

## Smells

Zero.

## Nits

Zero.

## Actual child and artifact observations

- Compile PID10733 ran the pinned rustc at 2026-11-11T09:09:55.041730+00:00 to09:09:56.204169+00:00, actual exit0. Exact argv selects edition2024, wasm32-unknown-unknown cdylib, existing selected miniz rlib/dependency directory, ThinLTO, embed-bitcode=yes and opt-level2. This is a standalone private experiment, not a Cargo/shipping producer.
- Node PID10748 ran at09:09:56.336184+00:00 to09:09:56.475326+00:00, actual exit0. Raw metadata reports Nodev24.16.0, darwin/arm64 host and no WASM imports. Node executes the emitted WASM through its reviewed loader, not native decoder code.
- Actual WASM is14,263,142 bytes, SHA256417583ed05862d1c7e9dd8d1219d4b806e0bb03cc6a33b53e66ff703d67bc5bb. Compile stdout/stderr and run stderr are empty. Raw run.stdout is11,311 bytes, SHA2567b88d1d3322e991b16ea7195103fe1c889c04b3515f795c3d102d2efa5d1543a. The observation manifest binds these raw streams even though their paths/hashes are not repeated in each child row.

These are actual recorded outcomes, not expected codes inferred from source. No tool or decoder was rerun in this audit.

## Exact32-face and negative-predicate joins

Read complete probe.rs/run.js and parsed the existing raw JSON/TSV as metadata. INPUTS.tsv contains exactly32 unique ordinal rows0..31. All64 include_bytes paths match each row's encoded/original pair in exact order. All actual current source/encoded hashes match the recorded input map. Each positive result's consumed count equals its exact encoded file length and produced count equals its original TTF length.

The probe creates a fresh DecompressorOxide and a zeroed output of the exact original length on every valid invocation. It uses PARSE_ZLIB_HEADER and USING_NON_WRAPPING_OUTPUT_BUF, offset0. Acceptance is the conjunction of Done, FULL actual input consumption, exact output length and byte equality to the original included TTF. It retains no decoder between calls. The u64 packing checks both counters fit24 bits and the Node loader correctly sign-decodes the status byte. These source paths are actual probe.rs after the32 input declarations and run.js:10-25.

All128 unique ordinal/kind pairs are present, with no missing or duplicated row:

| Kind | Actual32-row result | Meaning retained |
|---|---|---|
|0 original | status0/Done, accepted=true32 | Exact completed bytes and full input consumption for every included asset |
|1 last checksum byte XOR1 | status-2, accepted=false32 | Actual Adler mismatch path for this exact corruption |
|2 last byte truncated | status-4, accepted=false32 | Actual failure-to-progress path for this exact truncation |
|3 one trailing zero | status0/Done, accepted=false32 | Decoder itself completes and consumes the original encoded length. The FULL-input predicate rejects the extra byte. Do not call these32 decoder errors. |

The invalid selectors(32,0) and(0,4) both return the actual signed WASM i64 sentinel-1n and are refused BEFORE a decode. Thus130 probe invocations comprise128 valid-selector decode paths plus2 selector controls. The first source/loader sentinel premise and its actual prior review/failure history remain separate. This successful successor does not relabel that old premise.

These finite controls establish their exact predicates, not arbitrary malformed-stream tolerance, panic impossibility, a decoder resource ceiling or product-wide lazy-failure policy. No fontdb metadata or shaping/layout constructor was invoked by this experiment.

## Dependency provenance and inference limits

Selected actual miniz rlib SHA256 is3f9383c11db326403264c6d11e5337c629f7b63f4ff9bc10e071387b769d18c0. Its pinned fingerprint declares default+with-alloc, rustflags[] and an adler2 dependency. The currently inspected dep-info names miniz_oxide0.9.1 source. That dep-info inspection is late source navigation, not a newly invented original producer receipt. The preparation already says producer transitive provenance is not fabricated.

The journal binds the selected miniz/adler rlibs, fingerprint, exact compiler/Node executable and target sysroot rlibs. It does NOT contain a complete actual original Cargo producer/source/config/transitive tool-dynamic-library chain for those pre-existing rlibs. Do not equate a matching fingerprint/path with authenticated final shipping compilation from all locked sources. Any future dependency downgrade to0.8.9, feature/config/compiler/target change invalidates the corresponding decoder proof scope and needs its own actual artifact/evidence. Retain this0.9.1 result unchanged.

This is actual wasm32 execution hosted by the recorded Node on ARM macOS, not a complete shipped WASM package/browser result, x86 target, allocator calibration, memory observation, infallible lazy-source product implementation or all-target qualification. Source/API compatibility, exact asset producer/legal/metadata contracts, lazy AsRef failure boundary, default exports/features/profiles, native/installed/font/render/hash/package/WASM union and F286/consolidated numerical gates remain pending. No timing or memory credit is granted.

Only this private review file was written. No product, canonical file or original receipt was modified, and no compiler/Node/WASM/decoder action was executed. Audit pass ended.
