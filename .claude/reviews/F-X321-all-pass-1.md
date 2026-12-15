# F-X321, all, pass 1

**Reviewed**: `git diff HEAD` on `sprint/s96.2` (HEAD `2aeecadd6`), 58 files changed, 287 insertions(+), 285 deletions(-)
**Verdict**: 1 defect, 0 smells, 2 nitpicks

## Defects

### D1, leftover F-X321 ad hoc temporary directories in `/private/tmp/`
`/private/tmp/s962-f321-k13-final/pass-1.md:1`
`/private/tmp/s962-f321-archive.1AvOKv/preview-bump.py:1`
`/private/tmp/s962-f321-current-audit.tZE7GflG/readiness.md:1`
`/private/tmp/s962-f321-recovery.BdnHnvVS/resume.md:1`
`.claude/plans/F-X321-design.md:108-109`

Four F-X321 temporary directories remain on disk in `/private/tmp/` after the working-tree bump and K13 recording:

- `/private/tmp/s962-f321-k13-final/` (`pass-1.md`, `pass-1.stderr`, `pass-2.md`, `pass-2.stderr`), written during the 2026-12-15 K13 run without automatic cleanup, whereas the plan's K13 script cleans its temporary directory via `trap 'rm -r "$WORK"' EXIT` (`.claude/plans/F-X321-design.md:108-109`).
- `/private/tmp/s962-f321-archive.1AvOKv/` (`fixture/`, `preview-bump.py`, `record-k13.py`, `reference-rows.md`, `transcribe.py`, `version-preview.patch`), pre-claim preview and transcriber scratch artifacts.
- `/private/tmp/s962-f321-current-audit.tZE7GflG/` (`current-preview.error`, `current-preview.patch`, `old-apply.log`, `post-f352-preview.patch`, `readiness.md`), pre-claim audit scratch artifacts.
- `/private/tmp/s962-f321-recovery.BdnHnvVS/` (`resume.md`, `version-preview.patch`), pre-claim recovery scratch artifacts.

Under `.claude/commands/microscope.md:91-104`, leftover ad hoc feature artifacts in `/tmp` not required as active sprint state or approved evidence are a hygiene defect. Remediation must remove all four directories before pass 2. (Note that `target/package` was absent prior to this review, and `.claude/scratch/F-X321-progress.md` is a preserved active checkpoint.)

## Smells

None found.

## Nitpicks

- `docs/hld/10-bindings-spec.md:4800-4801`, "Preparation covers local metadata and artifact verification." condenses `.claude/plans/F-X321-design.md:335`, which also states "without registry publication or tag authority" (that boundary remains explicit in `docs/hld/15-build-and-toolchain.md:737-738` and `:782`).
- `docs/hld/15-build-and-toolchain.md:778-781`, "The patched local packaging dry run verifies the package graph using local dependencies." softens `.claude/plans/F-X321-design.md:338` ("The patched packaging dry run cannot show that order.") and omits "verified internal pins" from that sentence, though line 728 and `docs/hld/10-bindings-spec.md:4798-4800` state the pin requirement.

## Not found

- `correctness`: Verified every stable (`v0.18.0`) and incubating (`rpptx-v0.16.0`) carrier across all 58 changed files. `[workspace.package].version` (`Cargo.toml:34`), all 8 stable workspace pins (`Cargo.toml:56`, `:72-78`), all 10 stable crate manifests inheriting `version.workspace = true`, `crates/rdocx-py/pyproject.toml:7`, `.github/workflows/ci.yml:713`, all 16 explicit incubating `Cargo.toml` manifests, all 16 incubating workspace pins (`Cargo.toml:55`, `:57-71`), and `crates/rpptx-py/pyproject.toml:7` are consistent. `Cargo.lock` updates exactly 26 workspace entries (52 version lines: 10 stable to `0.18.0`, 16 incubating to `0.16.0`), leaves `imagesize` (`Cargo.lock:859`) and `pdf-writer` (`Cargo.lock:1242`) at `0.15.0`, and passes `cargo metadata --format-version 1 --locked --offline`. `rpptx-wasm` stays `0.12.1` (`crates/rpptx-wasm/Cargo.toml:5`, `.github/workflows/ci.yml:714`). `wasm-pack` `0.15.0` pins and `CHANGELOG.md` are untouched. K13 transcription matches `/private/tmp/s962-f321-k13-final/pass-1.md` across `scripts/readme_doctests.py` (`ARCHIVE_MEASUREMENTS`, `ARCHIVE_REMEASUREMENT_DATES`, `ARCHIVE_PLATFORM_BY_MEASUREMENT_DATE`, `PACKAGE_VERSIONS`, `README_REQUIRED_TEXT`) and all 22 README archive rows, with member bytes and counts fixed between `pass-1.md` and `pass-2.md` and `oxml-layout` compressed bytes (`9,724,520`) plus headroom (`761,240`) summing to `10,485,760` in `docs/hld/15-build-and-toolchain.md:1580-1581`. Zero remaining non-excluded `0.15.0` or `0.17.0` carriers appear under `git grep`.
- `contract`: Every K1 to K18 inventory item, HLD impact target (`docs/hld/10-bindings-spec.md`, `docs/hld/15-build-and-toolchain.md`), `CLAUDE.md` K17 update (preserving the `prepared at\n  0.18.0` wrap and the v0.11.0 sentence), `BACKLOG.md` and `CURRENT_SPRINT.md` `in-progress` status updates, and `.claude/plans/F-X321-design.md` (`**Status**: approved` retained, checklist items 1 to 6 checked, items 7 to 8 unchecked) conform to the approved plan. Pre-F-X321 commit `2aeecadd6` (`F-X355, scope paragraph handle in root README example`) cleanly separated the F-X355 `Paragraph: Drop` README example repair from this diff, and the F-X298 README repair commit is an ancestor of HEAD. No product behavior lines changed under `crates/*/src` or `crates/*/tests`.
- `panics`: No production runtime code paths were modified.
- `ooxml`: No XML parser, serializer, schema child order, or namespace handling code changed. Hash harness inputs are unaffected (`AppVersion` in `docProps/app.xml` derives from `CARGO_PKG_VERSION*` as specified in K18).
- `tests`: All 7 K10 Rust manifest-contract test edits (`crates/oxml-chart/src/lib.rs:19100`, `crates/oxml-drawing/src/lib.rs:235`, `crates/rdocx-wasm/src/lib.rs:318-320`, `crates/rpptx-oxml/tests/integration.rs:1857`, `crates/rpptx-render/src/lib.rs:5506`, `crates/rpptx-wasm/src/lib.rs:529`, `crates/rpptx/tests/integration.rs:22143,22146`) are confined to `#[test]` assertions. All 21 F-X321 policy tests in `scripts/test_sprint_workflow.py` (T1 to T15 plus derived and published-history controls) pass (`Ran 21 tests in 3.122s, OK`), and `unified-release-family` accepts `v0.18.0` and `rpptx-v0.16.0` while refusing `v0.17.0` and `rpptx-v0.15.0` with the exact contracted messages. `python3 scripts/prose_check.py` (0 violations) and `python3 scripts/sync_agent_skills.py --check` (26 skills in sync) pass.
- `structure`: No new crate, module, file, trait, generic, wrapper, or feature flag was introduced.
