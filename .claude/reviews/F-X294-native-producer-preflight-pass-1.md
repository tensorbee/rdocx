# F-X294 Native producer preflight, pass1

Independent reviewer: scope_successor_design_review, Codex. Controller author: Root Codex. This is a distinct read-only controller review, not the prior instrumentation review or a formal counter reset.

**Verdict:2 defects,0 smells,0 nits.** Both findings are admission/custody issues in the new unexecuted producer. No source instrumentation or product logic finding is made by this bounded pass.

## Scope and actual authentication

Read all123 lines of `/private/tmp/rdocx-s961-f294-count-native-producer-preparation-1/run_native.py`, its complete INPUTS/MANIFEST, operative F294 count-only/timing-order contract, prior source preflight3, retained build/admission contract, actual synthetic ROOT_RESULT and all five actual child receipts. Inspected the selected Native primitive and its real cfg(test) module in the frozen source.

Authenticated these supplied identities:

| Input | SHA256 |
|---|---|
| run_native.py | 357d22fae8484cefccbe0043686449a228a10b4d50e27dc48bc063b654117ab3 |
| INPUTS.json | 03fda30f94356427158295e53194e9e7a0fe0dbcc7e7128137adfb8c21cf93a5 |
| MANIFEST.json | 77c5920c2446dbce0daf4112d64c5e666d422246eb8b83c9877bcb7c5fc7703a |
| Prior source preflight3 | 8fc45a81bd72b5257253014350b448979fc2b8d4eee5dc1333b3361ab47fdd04 |
| Actual synthetic ROOT_RESULT | a357d564f4205756bc964641d8957ee1e91e71c78548940274e284836902a373 |

All4557 declared packet members and all4505 copied source files match actual hashes, with lengths checked for packet members. INPUTS packet membership equals the original packet manifest. All declared tool/config pins match. Effective cargo/rustc resolve to the pinned1.97.1 toolchain paths. The new target and output are absent. These are read-only custody observations, not a launch admission or compiler result.

The five old synthetic child receipt hashes match. They preserve genuine exits7/0 for the two invalid custody cases and three valid0 children. ROOT_RESULT's11-method batch is actual prior synthetic protocol evidence. It does not execute this new producer or prove its new artifact/formatter admission.

No controller, product, Cargo, formatter, test, oracle or native application was executed here. No source, input or script was changed. Only this review report was written.

## D1, emitted/retained executable checks do not retain the successful producer's expected digest

**Locations:** `/private/tmp/rdocx-s961-f294-count-native-producer-preparation-1/run_native.py:43-54`, `:108-109`, `:113`, `:117`.

The successful build's binary digest is written to ACTUAL_ARTIFACT.json, but it is not retained as an immutable expected value for subsequent guards. The common guards contain no emitted/retained artifact check. Later checks compare the two current copies only: `sha(retained) == sha(binary)`.

Consequently, if both copies change to the same different bytes after the build copy, every source/tool/config guard and every binary equality check can still pass. The list and primitive can execute bytes different from the successful producer's recorded SHA, while ACTUAL_ARTIFACT still names the earlier digest. Even a post-case coherent change would be accepted despite contradicting the recorded producer association. The original and retained paths are outside the fixed source/packet hash sets, so those sets do not supply the missing check.

Retain the actual successful selection/copy digest as the expected artifact identity and compare **both** executable paths to it in the relevant common pre/post/final guards, including after list and around the primitive. Persist any actual mismatch as failed, with the original producer identity and completed-child receipt retained. This is an artifact-binding correction, not permission to use an old binary or rerun a product. No actual tampering or execution is claimed by this finding.

## D2, the format-check producer's actual tools and override route are not admitted

**Locations:** `/private/tmp/rdocx-s961-f294-count-native-producer-preparation-1/run_native.py:50`, `:56-57`, `:87`, `:93`. `/private/tmp/rdocx-s961-f294-count-native-producer-preparation-1/INPUTS.json:22742-22752`, `:22778-22809`.

The first required phase invokes `cargo fmt --all --check`, but the frozen tool set pins cargo/rustc, Python, uv and maturin only. Neither cargo-fmt nor rustfmt is pinned, and the common effective-tool guards check only cargo and rustc. Read-only path resolution finds both formatter tools in the toolchain bin directory, but their bytes are not guarded. A changed formatter can therefore supply a successful format-check child while all declared tool/source guards remain true.

The controller also copies the inherited environment and does not reject or explicitly admit RUSTFMT. Its override rejection covers CARGO_/RUSTUP_ names and the enumerated list, which omits that formatter selector. RUSTFMT was absent in the review environment, so this is not a claim that the current host supplied an override or that a false format pass occurred. It is a missing admission boundary for the newly selected format phase.

Pin/admit the actual formatter executables used by this phase and their effective selection, and reject or explicitly pin any permitted formatter override. Preserve the same exact source and read-only format-check behavior. This does not require a new product test campaign, semantic source change or any timing run.

## Other reviewed categories

| Category | Result |
|---|---|
| Actual child/result custody | 0 additional findings. The real Popen PID and actual wait exit are atomically journaled at:70-75 before stream hashing or postguards. Raw paths and earlier receipts survive a later guard/hash exception. This finding is not repeated from the prior control mechanism. |
| Failure control flow | 0 additional findings. Nonzero build/list/test or failed guard stops dependent stages. FAIL/COMPLETE retain actual prefix. No existing target or earlier executable fallback is selected. |
| Build/artifact selection apart from D1 | 0 additional findings. Fresh target, offline/locked default Native libtest, jobs2, exact source target, one Cargo JSON executable event and selected debug/deps path are checked. No fresh successful binary exists yet. |
| Environment/configuration apart from D2 | 0 additional findings in the selected scope. Nonempty CARGO_/RUSTUP_ and declared compiler/linker/profile overrides fail before children. Stack8MiB and PATH are explicit. Actual admitted config locations and tool hashes match. |
| Selected Native membership/result | 0 additional findings. Frozen source has `comparison::tests::f294_count_observer_records_actual_reader_and_alignment_work` at comparison.rs:25280. Listing requires one exact test member, then a fresh case checks1PASS/0FAIL/0IGNORE. Actual listing/runtime membership is still unobserved. |
| Source/Field/public semantics | 0 new findings. The reviewed primitive directly exercises actual body-reader and alignment counters. It is not the full public compare, a wheel/binding producer or an ordinary count calibration. No Source/resource/private identity policy is changed by this controller. |
| Structure and scope | 0 findings. One bounded producer script, persistent owned outputs and one selected primitive. No product API, module, feature, cache, comparison repair or timing consumer is added. |

The primitive's assertions inspect actual reader consumed bytes/attempts, error return and alignment/backtracking cells, rather than an entry marker alone. Its earlier source review remains distinct from this transport review. No rerun of the11 prior synthetic controls is requested just to restate their valid result.

## Handback

This pass ends with this report. D1/D2 require separate author remediation and affected review before the new producer is leased. No fixes were performed during review.

The Native primitive, public count/wheel/source adoption, all four original default/sparse consumer outcomes and the consolidated original48 plus later24 elapsed calls remain unexecuted by this producer. Existing ordinary/privacy/source/held/error/identity/final union obligations remain unchanged. No F294 completion, provider credit, causal repair or speedup is inferred.
