# F-X303 public controller preflight, pass1

Independent reviewer: cell_picture_review. Reviewed ONLY the frozen public regression controller and its source/admission inputs. This reviewer did not author this controller or the current implementation. The older batch B draft is outside this independent credit. Product implementation and the separately assigned full/affected microscope are not reviewed again.

**Verdict**:2 defects,0 smells,0 nits. Runtime admission is blocked by the two controller custody gaps below. No compile, import, install, controller, test, Native application or measurement ran.

## Reviewed identity and static admission

- Controller `/private/tmp/rdocx-s961-f303-implementation-1/run-public.py`,88 lines, SHA256 `0a75dc07f3eae352428d7d17614325ac959516b88b766a341b633230b60e4c80`.
- PUBLIC_INPUTS.json SHA256 `567c1a952fbf4a9834ed541d6338ac9f2ea5d02be98535b9d9d288efe77b27f0`,759314 bytes. All4618 declared actual worker files match their byte counts and hashes. No mismatch was found.
- Actual worker diff is11 paths,687 insertions/30 deletions. These are4 neutral production files,4 public test carriers and3 HLD files. This authenticates the declared current inputs, not a fresh verdict on their implementation.
- All7 declared tool hashes,4 external instruction/plan pins and14 known Cargo config absences match. The output root public-1 was absent at review. Controller source parses with Python ast.parse only.
- Read full current approved F303 plan SHA256 `0bba22fb934bbbd8f63c93fd53f7f1412c55063a0295b66068b60ee74c03c7d6`, current microscope and verify build/artifact/semantic outcome contract. Planned public results are all UNEXECUTED.

## Defects

### D303-PC1, admitted wheel and installed Python/RECORD payloads are not kept under child guards

Citations: `/private/tmp/rdocx-s961-f303-implementation-1/run-public.py:12`,`:64`,`:67`,`:70`,`:74`,`:76`,`:79` and`:80`.

Wheel RECORD and its Python/stub/native members are authenticated at55-64. Installed payloads and installed RECORD are authenticated at67-73. Only the installed NATIVE extension is then added to the shared artifacts guard at74. The wheel itself, all installed Python/stub/py.typed payloads and installed RECORD are never added to that guard. WHEEL_AUTH.json records the earlier wheel hash but run() does not consume that hash before/after installation or the actual import/pytest children. The source guard protects worker source files, not the installed copies.

Therefore a changed wheel between authentication and installation, or changed installed Python/stub/RECORD input after its one-time check, is outside every later common guard. The separate successful import proves package/native paths and the native bytes for THAT child, but does not close custody of the other admitted runtime files through the following collection/test process. Original Native executable and extension guards remain useful but do not cover this gap. No such change or contamination was observed and no test result is alleged false.

Bind the actual admitted wheel and complete selected installed runtime/stub/RECORD identities as immutable phase inputs, then require their appropriate guards before/after dependent install/import/pytest/final phases. Preserve the existing fresh output/environment, successful producer and native import-path checks. This is the already promised source-to-installed-artifact chain, not a new product test or a requirement to import unused modules. Dependent input/guard failure must stop rather than leave a qualifying public result, consistent with `.claude/commands/verify.md:36` and`:48`.

### D303-PC2, planned strict Clippy tool roles are outside the authenticated tool set

Citations: `/private/tmp/rdocx-s961-f303-implementation-1/run-public.py:12`,`:33` and`:83`, `/private/tmp/rdocx-s961-f303-implementation-1/PUBLIC_INPUTS.json:2` and`:4` to`:12`.

The controller plans `cargo clippy` over the3 public crates, but tools contains cargo/rustc/rustfmt/cargo-fmt/maturin/Python/uv only. It does not bind the selected cargo-clippy subcommand or clippy-driver. The child PATH selects the pinned toolchain directory first, and both actual named files exist there, but neither is among the entries hashed by guards(). The Cargo executable hash and fixed directory name do not authenticate those separate tool payloads.

Actual source-only inspection found cargo-clippy SHA256 `f3858d1218f0ebccb23bf1945ed6a2f672b386dbe244ec6c9f82493d99fb5719` and clippy-driver SHA256 `ca34521c9c61e5570ad5f07b303b00fbb60756fedcb62b9f1529f85971256ecf` in the chosen1.97.1 toolchain directory. These are current read/hash facts, not an execution/version receipt or automatically adopted new pins. No alternate driver execution or modified tool was observed.

Admit the actual subcommand/driver roles selected for that planned lint and preserve their identities through the batch, as the existing cargo-fmt/rustfmt pair already does for formatting. This changes no lint scope, compiler feature, product source or test threshold. Without it, a future strict-Clippy outcome is not covered by the controller's asserted tool set.

## Zero additional findings in the bounded scope

Output ownership:0 findings. O.mkdir must succeed before owned becomes true. A preexisting output causes failure without writing FAILURE.json into that unowned directory. Wheel and venv destinations are under the newly owned output. No old wheel selection or permissive existing-environment reuse occurs.

Native producer/collection/case binding:0 additional findings. Three exact roster rows name Word integration_test, PPT integration and CLI integration. Each Cargo command is locked/offline with the actual package and test target. A successful current Cargo JSON producer must identify its expected source path, test profile/debug assertions and one emitted test executable. CLI bin is captured from that CLI producer and guarded with the harness. Emitted and retained binaries are both hash guarded before/after list and case. Exact one-test collection precedes real one-passed/zero-failed output checks. Build failure stops before artifact selection. No stale executable fallback is implemented.

Wait/raw/failure handling:0 additional findings. A started child has its PID/argv/cwd/raw paths saved, and actual wait exit is saved inside finally before post-child hashes or guards can fail. Only its new session group is terminated on an interrupted active child. Nonzero child or a recorded post-child false guard stops dependent stages. Errors are retained without deleting the owned output or changing earlier receipts. This is not a claimed deadline/timeout or full process-monitor qualification.

Wheel generation/initial authentication:0 additional findings apart from D303-PC1. A fresh actual successful dev/locked/offline extension build precedes wheel selection, exactly one fresh wheel is required, archive names and wheel RECORD coverage are checked, per-entry SHA256/base64/size checks are real, one native member is required, and observed Python/stub bytes are compared to current source. Fresh offline venv/pytest/wheel install precedes the actual isolated import. Missing wheel, failed build/install or wrong native import fails. These are genuine initial checks but require continuing custody as recorded in D1.

Exact Python case and public scope:0 additional findings. The controller selects the unparameterized actual test_core.py::test_fx303_open_reopen_keeps_opaque_source_and_payload and requires one collected then one passed. Its source uses ordinary `import rdocx`, public Document/from_bytes/to_bytes and opaque/payload assertions. No private diagnostic export or alternate module fallback is used by that selected body. This is one focused installed case, not full binding coverage or typing. No new whole-product assertion audit or independent credit to prior test repairs is claimed.

Configuration/source/ordinary boundary:0 additional findings apart from D303-PC2. Current source/tools/instruction/config inputs authenticate. Nonempty listed compiler/linker/profile overrides are refused. The child HOME/PATH/target/8MiB stack and isolated Python settings are explicit. Known config candidates cover the actual worker Cargo cwd and ancestors/default home. Dev public runtime, release OPC test compilation check, format check and strict3-public-crate lint are distinct labelled roles. None is a release-wheel, elapsed, RSS, native Office, complete SDK, full suite, hash, pixel, WASM or typing pass.

The fresh final_guards dictionary in COMPLETE.json is not asserted separately at84. No extra defect is manufactured from that alone here: its child-exit statement is separate from the recorded guard values, and the immediately preceding actual run() postguard is checked. A future false final guard would still be unqualified evidence, never permission to infer that outer0 means all criteria passed. No final outcome exists now.

OOXML product correctness, Source/Field implementation, numeric-helper lifetimes and the11-file feature closure are outside this controller-only pass and remain with the actual product reviewers. Structural concerns:0 in this bounded infrastructure. No new trait/module/API is reviewed or approved.

## Handback

Return to Root for separate controller remediation and affected review. Preserve this original controller/input pair and actual product reviews. Do not launch public runtime on the basis of this pass. All original F303 A1-A5/public/source/archive/hash49/pixel7/typing/WASM/memory/final gates remain. Only this private review file was written. End the pass with no remediation.
