# F-X321, Move the stable family to 0.18.0 and the incubating family to 0.16.0

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: F-X298, F-X301
**Test gate**: regression

Draft revision 5 of 2026-11-13 answers design contract pass 4 (`DESIGN/F-X321-design-contract-pass-4.md`, sha256 571732d7, 0 defects, 1 smell, 2 nitpicks) by finding ID, and records the INT answer to Q-F321-4. Revision 4 is kept as `DESIGN/F-X321-design.rev4.md` (sha256 b9a205ec) with its finding table for pass 3, revision 3 as `DESIGN/F-X321-design.rev3.md` (sha256 e2e4cb98), revision 2 as `DESIGN/F-X321-design.rev2.md` (sha256 2d0ef5eb) and revision 1 as `DESIGN/F-X321-design.rev1.md` (sha256 33a87e64). Pass 4 closed every pass 3 finding and reran `k13_record.sh` unchanged to a fixed point at pass 3, with N equal to the README row and to `ARCHIVE_MEASUREMENTS`.

| Finding | Where answered | How |
|---|---|---|
| S1 | Dependency readiness, K13 procedure handoff paragraph, checklist, Open questions Q-F321-4 | Q-F321-4 is answered: at 2fa1bdd6 the INT routed the repair as an F-X298 documentation fix landing before the F-X321 claim, implemented on `work/f-x298-readme-claude` as 47155e41 (README) and ba3eac8c (HLD 10 signature), to integrate as one squash commit "F-X298, migrate the rdocx-oxml README body example to shared content". That landed commit joins the claim gate beside 82d55a77 and the first checklist item. A README doctest failure inside the script is a claim gate failure, not a K13 handoff case |
| N1 | Pins, Problem, K10, K17, K18, exclusions, Output changes, Dependency readiness, HLD impact | Re-pinned at 12242c37 by content. F-X301 integrated at f70055f6 and is `done` at its provider checkpoint 12242c37, which closes the plan's F-X301 claim dependency. Moved lines are re-cited |
| N2 | K13 procedure item 3 | "Is not committed" now also covers a non-zero exit after the fixed point |

Pins: canonical `sprint/s96.1` at 12242c37. Since f32b593f it gained plans, reviews and trackers, the F-X301 integration f70055f6 (crates and HLD 03, 04, 08, 10 and 12) and the F-X301 provider checkpoint 12242c37. Every line below was re-read at 12242c37 by content, because F-X301 edited files the plan cites. `git grep -n -I -E "0\.1[57]\.0"` outside the history classes returns the same hits at f32b593f and 12242c37, and an in-memory dry run of `DESIGN/probes/f321_bump_rev3.py` against `git show 12242c37:` applies with `106 edits` and every count unchanged. Earlier revisions pinned f32b593f (revision 3 and 4), d1d597b7 (revision 2, after F-X308 integrated at e7cc614b) and 38ba5ee8. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f321-f323-design-1` (called `DESIGN` below). The revision 2 prototype ran in one `git archive 1d0cd644` export at `/private/tmp/s961-f323-design-export` with its target at `/private/tmp/s961-f323-design-target`, toolchain 1.97.1, `--locked --offline`, `CARGO_NET_OFFLINE=true`, both removed after the runs. Four policy tests shell out to `git ls-files`, so the export received a throwaway git index of its own content before the module runs. The carrier edit is `DESIGN/probes/f321_bump_rev2.py`, 106 exact edits each with an asserted count, nine of them `edit_method` calls confined to one test method, followed by `cargo update --workspace --offline`. Revision 3 renames it `DESIGN/probes/f321_bump_rev3.py` (sha256 8aae8acb) with the same edits and comments numbered T1 to T14 as the plan does. A dry run of it in memory against `git show f32b593f:` applies with every count unchanged (`DESIGN/logs/f321r3-dryrun-f32b593f.log`, `106 edits`, nine `::` lines). Revision 3 needed no export, because no source or test it reads moved. The K13 transcription is `DESIGN/probes/f321_transcribe.py`. Diffs: `DESIGN/logs/f321r2-proto.diff` (51 files, sha256 ee66fd41) and, with K13, `f321r2-proto-with-k13.diff` (53 files, sha256 6a4aa530). Logs are named `f321r2-*` below. Revision 1 logs (`f321-*`) are kept as history. The prototype is evidence only and is not a product change.

## Problem

Two S96.1 stories make deliberate Rust source breaks:

- F-X298 (integrated) makes `CT_Body.content` a `Vec<Arc<BodyContent>>` (`crates/rdocx-oxml/src/document.rs:13400-13406`). `rdocx-oxml` is in the stable family.
- F-X301 (integrated at f70055f6, `done` at 12242c37) makes `FontFile.data` (`crates/oxml-layout/src/font.rs:44-49`, field at `:48`, incubating family), `ImageData.data` (`crates/rdocx-layout/src/input.rs:86-92`, field at `:88`, stable family) and the `data` of `PositionedElement::Image` (`crates/oxml-layout/src/output.rs:394-400`, field at `:397`, incubating family) `Arc<[u8]>`.

Both plans require the next boundary to be at least stable 0.18.0 and incubating 0.16.0 (`.claude/plans/F-X298-design.md:300-328`, `.claude/plans/F-X301-design.md:319-347`). The carriers still read 0.17.0 (`Cargo.toml:34`) and 0.15.0 (line 5 of sixteen explicit manifests, `crates/oxml-opc/Cargo.toml:5` among them), and both lines are published: tags `v0.17.0` and `rpptx-v0.15.0` point at eb980e94, and the local crates.io index cache, whose age is unknown, lists `rdocx` 0.17.0 and `oxml-opc` and `rpptx` 0.15.0 as their newest versions. The refreshed registry is U158's evidence, not this design's. The strict SemVer union therefore compares the current source against the published 0.17.0 and 0.15.0 archives and reports the breaks (U007, U158). Observed with the repository's own selector, `select_semver_inventory` (`scripts/sprint_workflow.py:1152-1189`), over that inventory (`DESIGN/logs/f321-semver-inventory-probe.log`):

| Crate, candidate | API rows | Release candidate preflight |
|---|---|---|
| `rdocx` 0.17.0 | `compatible-baselines ['0.17.0']` | `ValueError selected candidate is already published` |
| `rdocx` 0.18.0 | `empty-compatible-line []` | `empty-compatible-line`, accepted |
| `oxml-opc` 0.15.0 | `compatible-baselines ['0.15.0']` | `ValueError selected candidate is already published` |
| `oxml-opc` 0.16.0 | `empty-compatible-line []` | `empty-compatible-line`, accepted |

The current-identity prose is also stale. `CLAUDE.md:14-16`, `docs/hld/10-bindings-spec.md:4188-4196` and `docs/hld/15-build-and-toolchain.md:714-718`, `:735-740` and `:761-762` still say 0.17.0 and 0.15.0 are prepared and that v0.16.4 and rpptx-v0.14.4 are the previous complete releases.

## Spec reference

- `docs/hld/15-build-and-toolchain.md`, "Release process", lines 703 to 767, in particular "Version changes are targeted F-ID edits to `[workspace.package]`, the internal pins in `[workspace.dependencies]`, and `Cargo.lock`. They are reviewed before a tag is possible and never rewrite README prose by pattern." (`:705-708`) and "The shared0.15.0 family publishes before Word0.17.0 where the verified internal pins require it, each with its own approval at reviewed main." (`:761-762`). The v0.11.0 partial publication that published two stable packages before verification failed against the published shared API is at `:725-727`.
- `docs/hld/15-build-and-toolchain.md`, "Publishing", lines 547 to 607, for the dependency order.
- `docs/hld/15-build-and-toolchain.md`, "Compressed built-in fonts and build profiles", lines 1500 to 1536, for the `oxml-layout` archive headroom.
- `docs/hld/04-opc-and-packaging.md`, lines 275 to 279, for the AppVersion stamp.
- `docs/hld/10-bindings-spec.md`, "Packaging", lines 4183 to 4202.
- `.claude/commands/release.md`, "Family contract", lines 13 to 26.
- `.claude/commands/verify.md`, step 9 Docs (`:179-180`), step 10 Packaging (`:182-224`) and "Strict native compatibility evidence" (`:251-289`).
- `docs/hld/14-development-backlog.md`, F-X321, lines 9460 to 9468.

## Approach

### Family membership

Membership is read from the release tooling, not chosen here. `RELEASE_CRATES` (`scripts/sprint_workflow.py:813-823`) is the sole owner (comment at `:826`).

| Family | Tag | Published crates.io set | Non-published carriers that must match | Carrier kind |
|---|---|---|---|---|
| Stable | `v0.18.0` | `rdocx-opc`, `rdocx-oxml`, `rdocx-layout`, `rdocx-html`, `rdocx-pdf`, `rdocx`, `rdocx-cli` | `rdocx-py` and its `pyproject.toml` (checked by `validate_unified_release_family`, `:3776-3792`), `rdocx-wasm`, `oxml-py-support` | All ten manifests use `version.workspace = true`, so `Cargo.toml:34` carries them |
| Incubating | `rpptx-v0.16.0` | `oxml-core`, `oxml-opc`, `oxml-media`, `oxml-layout`, `oxml-drawing`, `oxml-pdf`, `oxml-sml`, `oxml-cli-support`, `oxml-chart`, `rpptx-oxml`, `rpptx-chart`, `rpptx-layout`, `rpptx-render`, `rpptx`, `rpptx-cli` | `rpptx-py` and its `pyproject.toml` | Explicit `version = "0.15.0"` at line 5 of each of the sixteen manifests |
| Separate | none | none | `rpptx-wasm` stays 0.12.1 (`crates/rpptx-wasm/Cargo.toml:5`) | Explicit, unchanged |

`validate_unified_release_family` (`:3749-3793`) refuses a tag unless every publishable member whose version equals the tag is exactly the family set, every family crate and `{family}-py` carry the version, `Cargo.lock` holds each family crate at it, every workspace pin of a family crate equals it and the family's `pyproject.toml` equals it. The whole incubating family moves, including crates with no break, because the validator and `/release` (`.claude/commands/release.md:13-26`) publish families whole.

### Version carrier inventory

Every carrier, found by `git grep -n -E "0\.1[57]\.0"` over tracked files and by reading the release tooling. "Edit" means an exact substring edit with an asserted count, as `DESIGN/probes/f321_bump_rev2.py` does. No pattern replacement is used anywhere, because `Cargo.lock` also holds unrelated `imagesize` 0.15.0 and `pdf-writer` 0.15.0, which must not move.

| # | Carrier | Lines at 12242c37 | Change | Prototype |
|---|---|---|---|---|
| K1 | `[workspace.package].version` | `Cargo.toml:34` | 0.17.0 to 0.18.0 | Edited |
| K2 | Stable workspace pins | `Cargo.toml:56` (`oxml-py-support`), `:72-78` | 0.17.0 to 0.18.0, 8 lines | Edited |
| K3 | Incubating workspace pins | `Cargo.toml:55`, `:57-71` | 0.15.0 to 0.16.0, 16 lines | Edited |
| K4 | Incubating manifests | line 5 of `crates/{oxml-core,oxml-drawing,oxml-layout,oxml-media,oxml-opc,oxml-pdf,oxml-sml,oxml-cli-support,oxml-chart,rpptx,rpptx-cli,rpptx-chart,rpptx-layout,rpptx-oxml,rpptx-render,rpptx-py}/Cargo.toml` | 0.15.0 to 0.16.0, 16 files | Edited |
| K5 | Path dependency versions in crate manifests | None. Every internal dependency uses `.workspace = true`. `grep -n "path *=" crates/*/Cargo.toml` finds only the `[[bin]]` paths in `rdocx-cli` and `rpptx-cli` | None | Confirmed |
| K6 | `Cargo.lock` | 26 workspace entries, 10 at 0.17.0 and 16 at 0.15.0. `rpptx-wasm` 0.12.1 unchanged | `cargo update --workspace --offline` | Observed 26 `Updating` lines and exactly 52 changed `version` lines. `imagesize` and `pdf-writer` stay 0.15.0. `cargo metadata --locked --offline` passes |
| K7 | Python distributions | `crates/rdocx-py/pyproject.toml:7`, `crates/rpptx-py/pyproject.toml:7` | 0.18.0, 0.16.0 | Edited |
| K8 | WASM npm identity | No tracked `package.json`. wasm-pack derives the npm version from the manifest. CI asserts it at `.github/workflows/ci.yml:697` | `"0.17.0"` to `"0.18.0"`. Line 698, `rpptx-wasm` `"0.12.1"`, unchanged | Edited |
| K9 | Release workflow tag derivation and order guard | `.github/workflows/wheels.yml:360-377`, `:778`, `:913` read the manifests. `:915-935` checks every shared pin of the stable crates with `cargo info` before publication | None | By source |
| K10 | Rust manifest-contract tests | `crates/oxml-chart/src/lib.rs:17422` (`oxml_chart_is_an_explicit_publication_candidate`, `:17419`), `crates/oxml-drawing/src/lib.rs:235` (`:233`), `crates/rpptx-render/src/lib.rs:5507` (`rpptx_render_dependency_direction_is_one_way`, `:5466`), `crates/rpptx-oxml/tests/integration.rs:1857` (`:1854`), `crates/rpptx/tests/integration.rs:21963` and `:21966` (`rpptx_is_an_explicit_publication_candidate`, `:21958`), `crates/rpptx-wasm/src/lib.rs:529` (`native_defaults_and_wasm_profiles_are_manifest_contracts`, `:523`), `crates/rdocx-wasm/src/lib.rs:318-320` (`word_native_defaults_and_wasm_isolation_are_manifest_contracts`, `:311`). The same literals are pinned again as source text by `test_incubating_release_family_is_prepared_at_0_13_1` (K14), so a K10 edit without the matching K14 edit is RED | 0.15.0 to 0.16.0 and 0.17.0 to 0.18.0 in the asserted literals | Edited. The five lib tests passed on the bump (`f321r2-k10-rust.log`) |
| K11 | README install snippets | `README.md:147`, `:156`, `:163`, `:173`. `crates/rdocx-cli/README.md:67`, `rdocx-html:50`, `rdocx-layout:65`, `rdocx-opc:48`, `rdocx-oxml:49`, `rdocx-pdf:46`. `crates/oxml-chart/README.md:48`, `oxml-core:45`, `oxml-drawing:48`, `oxml-layout:50`, `oxml-media:46`, `oxml-opc:50`, `oxml-pdf:51` (two pins), `rpptx-chart:47`, `rpptx-cli:64`, `rpptx-layout:42`, `rpptx-oxml:50`, `rpptx-render:47`, `rpptx:70` and `:77` | Edited one by one | Edited |
| K12 | README gate constants | `scripts/readme_doctests.py:180-201` and `:236` (`README_REQUIRED_TEXT`), `:420-423` (`PACKAGE_VERSIONS`), `:369-392` (`ARCHIVE_REMEASUREMENT_DATES`), `:395-418` (`ARCHIVE_MEASUREMENTS`) | The first two are edited. The last two are transcribed by K13 | Edited and transcribed |
| K13 | README archive measurement rows | 22 rows, `README.md:44` and one row near the top of each publishable crate README. The gate compares each table to `MEASUREMENT_ROWS`, built by `archive_row` (`:438-451`) from the K12 constants, and the packaged archive to the same constants (`validate_archive_measurement`, `:1337-1365`). The row version must equal the manifest (`:673-680`, `:752`) | Transcribed from recorder output by the procedure below. Never typed by hand | Prototyped, fixed point after two passes, `validate_inventory` passes |
| K14 | Policy assertions | `scripts/test_sprint_workflow.py`, sixteen test methods through rows T1 to T15, listed below | Edited | Edited, RED and GREEN observed |
| K15 | Release tooling | `scripts/sprint_workflow.py` has no carrier literal. `validate_unified_release_family` (`:3749-3793`), `_semver_scope` (`:2075-2092`), the shared version at `:2770` and `:3701`, and `release-candidate` all read the manifests | None | Preflights observed |
| K16 | `CHANGELOG.md` | Published sections `## v0.17.0` (`:3`), `## rpptx-v0.15.0` (`:67`) and earlier, `## Unreleased` (`:516`) | No edit. Notes for `v0.18.0` and `rpptx-v0.16.0` belong to `/release-notes` (U163, U164, U168 to U171). The byte pins of published history (`test_s96_release_notes_preserve_published_s954_history`, `:1252-1257`, and `test_s954_release_notes_preserve_published_history`) stay valid | Untouched |
| K17 | Current-identity prose | `CLAUDE.md:15` and `:16`, `docs/hld/10-bindings-spec.md:4188-4196`, `docs/hld/15-build-and-toolchain.md:714-718`, `:735-740`, `:761-762`, and the F-X308 archive sentence at `:1516-1519`. `CLAUDE.md` is guarded by `assert_agent_facing_repository_claims` (`scripts/test_sprint_workflow.py:10465-10474`), which requires its "prepared at X across the exact seven-package stable family" to equal the workspace version and keeps the v0.11.0 sentence, and by the mutation at `:10573`, which keys on the wrap `"prepared at\n  0.17.0"` | `CLAUDE.md`: two in-place edits, `  0.17.0 across` to `  0.18.0 across` on line 15 and `release was 0.16.4.` to `release was 0.17.0.` on line 16, keeping the wrap and the v0.11.0 sentence. HLD text in HLD impact | `CLAUDE.md` edited. HLD not prototyped |
| K18 | Runtime version stamps | `rdocx_app_version` (`crates/rdocx/src/document.rs:9561-9567`) builds `AppVersion` from `CARGO_PKG_VERSION_MAJOR` and `_MINOR`, as `docs/hld/04-opc-and-packaging.md:275-279` specifies. clap prints the package version for `rdocx --version` and `rpptx --version` (`crates/rdocx-cli/src/main.rs:14`, `crates/rpptx-cli/src/main.rs:12`), and `.github/workflows/ci.yml:319` asserts `rdocx --version` equals the installed wheel's version. `rpptx` derives no version stamp from its crate version: `CARGO_PKG_VERSION` appears only in `rdocx_app_version` (`git grep CARGO_PKG_VERSION -- crates`), and `crates/rpptx/src/lib.rs:41164` is a test fixture that sets `"1"` and expects a refusal | Follow K1 and K4, no edit | `AppVersion` observed `00.0017` before and `00.0018` after (`f321-appversion-{base,proto}.log`, revision 1) |

Not carriers, unchanged, with the class each hit belongs to:

- Tool pins: wasm-pack 0.15.0 in `.github/workflows/ci.yml`, `crates/rpptx-wasm/src/lib.rs:269-270` and `:338`, `docs/hld/12-testing-strategy.md:4207` and `:4687`, `docs/hld/15-build-and-toolchain.md` CI job matrix, and `scripts/test_sprint_workflow.py:1551`, `:4740`, `:4795`, `:4811`, `:5068-5072`.
- History: published CHANGELOG sections, `docs/hld/14-development-backlog.md` prose, `docs/sprints/{AS_BUILT,SPRINT_TRACKER,SPRINT_PLAN,BACKLOG,CURRENT_SPRINT}.md`, `.claude/plans/` and `.claude/reviews/` (183 hits at d1d597b7, more as plans and reviews grow), and the issue text in `crates/rdocx-py/tests/test_core.py:25069-25115`.
- Fixtures: synthetic SemVer fixtures in the test file (`:415-540`, `:723-782`, `:1094-1106`), the published-history and S73 release tests (`S73_RELEASE_INVENTORY` and its users), and the AppVersion input fixture `00.0015` at `crates/rdocx/tests/regression_test.rs:299034`.
- Skipped history: `test_prepared_rdocx_0_14_0_requires_published_shared_0_12_1` (`:6791`, gated by `RDOCX_VERIFY_PUBLISHED_SHARED=1`), whose `-0.15.0.crate` and `0.12.1` literals are already historical.
- A tag used only for its syntax: `test_release_semver_cli_invalid_modes_do_not_create_output` (`:1185-1201`) uses `v0.17.0` at `:1192` in a mode refusal that precedes carrier validation. It passes on the bump.

### K13 procedure

`python3 scripts/readme_doctests.py --record-measurements` only prints a table (`:1545-1590`). It writes nothing, and its rows carry the dates already in `ARCHIVE_REMEASUREMENT_DATES`. The README rows are part of each crate archive, so a row change can change that archive's member bytes. Every transcription also rewrites compressed digits inside the archived README, so compressed bytes never settle and are never part of the stopping rule. They only have to stay inside `ARCHIVE_COMPRESSION_TOLERANCE_BYTES` (`:394`, 64 bytes, under the pinned toolchain).

The procedure is one script, `DESIGN/probes/k13_record.sh` (sha256 9a8f4733), used unchanged by the F-X321 worker and by the INT. It calls the transcriber `DESIGN/probes/f321_transcribe.py` (sha256 3bfdf288), which does what af9d7042 did by hand for F-X275. Run it with `bash` at the root of the tree being recorded:

```bash
#!/usr/bin/env bash
set -euo pipefail
unset CARGO_TARGET_DIR
export CARGO_NET_OFFLINE=true
K13=~/rdocx-temp-custody-20261112/s961-f321-f323-design-1/probes/f321_transcribe.py
DATE=${1:?recording date}
WORK=$(mktemp -d)
trap 'rm -r "$WORK"' EXIT
members() {
  grep 'Crates.io archive' "$1" | sed -E 's/[0-9,]+ compressed bytes, //' | cut -d'|' -f2,3
}
python3 scripts/readme_doctests.py --record-measurements > "$WORK/pass1.md"
fixed=0
for pass in 2 3 4; do
  python3 -I "$K13" . "$WORK/pass$((pass - 1)).md" "$DATE"
  python3 scripts/readme_doctests.py --record-measurements > "$WORK/pass$pass.md"
  if diff <(members "$WORK/pass$((pass - 1)).md") <(members "$WORK/pass$pass.md") > /dev/null; then
    echo "k13: member bytes and counts fixed at pass $pass"
    fixed=1
    break
  fi
  echo "k13: pass $pass still moved member bytes or counts"
done
if [ "$fixed" != 1 ]; then
  echo "k13: no fixed point after 4 passes, stop and investigate" >&2
  exit 1
fi
python3 -I -c '
import sys
sys.path.insert(0, "scripts")
import readme_doctests as r
ok = r.validate_inventory() and r.validate_measurement_evidence()
compressed = r.ARCHIVE_MEASUREMENTS["oxml-layout"][0]
print(f"k13: oxml-layout N {compressed:,}, headroom {10_485_760 - compressed:,}")
sys.exit(0 if ok else 1)
'
python3 scripts/readme_doctests.py
rm -r target/package
```

What it does:

1. `CARGO_TARGET_DIR` is unset and `CARGO_NET_OFFLINE=true` is exported once, so every recorder run, including the one inside the transcriber (`f321_transcribe.py:41-44`), uses the tree's own `target/` and stays offline. `build_package_archive` runs `cargo package` and reads `REPO_ROOT/target/package/{name}-{version}.crate` (`scripts/readme_doctests.py:1252-1289`, path at `:1282`). A `README doctest error: missing generated archive` means a wrong target directory, not an offline failure.
2. Pass 1 records. Each later pass transcribes the previous pass into `ARCHIVE_MEASUREMENTS`, the recording date into `ARCHIVE_REMEASUREMENT_DATES`, and the regenerated rows into the 22 READMEs, then records again.
3. Stopping rule: member bytes and member counts of two consecutive passes are equal, with the compressed figure cut by `sed -E 's/[0-9,]+ compressed bytes, //'`. At most four passes, so at most three transcriptions. A fourth pass that still moves member bytes or counts exits 1. The tree then needs investigation, for example a figure crossing a digit boundary back and forth, and is not committed. The same holds for any non-zero exit after the fixed point, from a validator or from the README gate: the transcribed files and `target/package` stay in the tree for diagnosis, and nothing is committed until the cause is fixed and the script exits 0.
4. After the fixed point, `validate_inventory` and `validate_measurement_evidence` must both pass. The transcribed values stay in the tree. No further transcription follows, because the transcribed constants already validate.
5. N for HLD 15 is the compressed bytes of the transcribed `oxml-layout` entry of `ARCHIVE_MEASUREMENTS`, which equals the README row. The script prints it with its headroom against 10,485,760 bytes. N is never taken from the last recorder run, whose compressed figure differs by a few bytes.
6. `python3 scripts/readme_doctests.py` runs the whole README gate, including the README doctest compilation, in the tree's own `target/`.
7. Only `target/package` is removed, which K13 and verify step 10 both regenerate. The rest of `target/` stays. Removing it would be a `cargo clean` in effect, which `CLAUDE.md` forbids, and on the canonical tree it would discard the final gate's own build tree.

Observed in revision 4 with the exact script on a `git archive f32b593f` export at `/private/tmp/s961-f321-rev4-export` with a throwaway git index and the bump committed, called from a shell with `CARGO_TARGET_DIR=/private/tmp/s961-f321-rev4-target` set, so the `unset` was exercised. Both paths were removed afterwards.

- First run (`DESIGN/logs/f321r4-k13-record.log`, script sha256 6a2d1b18 before the `trap` line was added): pass 2 still moved member bytes, pass 3 reached the fixed point, the validators passed, and `k13: oxml-layout N 9,719,055, headroom 766,705`. The README gate then failed in one README doctest, `crates/rdocx-oxml/README.md` line 42, `expected Arc<BodyContent>, found BodyContent`. Every other README example compiled (`f321r4-readme-cases.log`, 20 of 21 cases `True`). That example predates F-X321. The README is unchanged since af9d7042, and `CT_Body.content` became `Vec<Arc<BodyContent>>` with F-X298. The full README gate therefore fails at canonical f32b593f today, with or without this story. See Q-F321-4.
- Second run, from a clean reset of the same export with a design-only stand-in for that example, `.push(BodyContent::Paragraph(Box::new(paragraph)).into())`, committed first (`f321r4-k13-record-run2.log`, script sha256 9a8f4733): `k13: pass 2 still moved member bytes or counts`, `k13: member bytes and counts fixed at pass 3`, `k13: oxml-layout N 9,719,064, headroom 766,696`, all 21 README example cases compiled, exit 0, 43.9 seconds. The `oxml-layout` README row reads `9,719,064 compressed bytes, 14,842,126 member bytes, 92 members`, the same N. `target/` kept only `debug` and `CACHEDIR.TAG`, and the temporary directory was gone. 23 files changed: `scripts/readme_doctests.py` and the 22 READMEs.

Earlier evidence agrees. Revision 2 reached a fixed point after two transcriptions at 1d0cd644, and pass 2 at e1118639 did the same. The measured values are design evidence only. F-X321 runs the script on its own claim Base, which by Q-F321-1 holds every other story's source change and every INT repair landed before the claim.

If the offline record fails with a dependency resolution error on the claim Base, and only then, F-X321 lands without K13, `python3 scripts/readme_doctests.py` rejects the stale version column, and `--scoped` verification does not show it, because step 9 runs only under `--full` (`.claude/commands/verify.md:179-180`). The INT then runs the script at the final gate, as the next section says. A missing archive is not this case. It means the script ran with the wrong target directory, and it is run again correctly. A README doctest failure at the script's `python3 scripts/readme_doctests.py` line is not this case either. It is a claim gate failure: the claim Base lacks a repair the claim gate requires, such as the F-X298 README example repair, and the claim does not proceed until that repair has landed.

### INT decision on K13 ownership

Recorded from the INT's message of 2026-11-13 routing design contract pass 2 (`DESIGN/F-X321-design-contract-pass-2.md`, S1). Every archive packages its crate's sources, tests and `Cargo.lock`, and `validate_archive_measurement` compares member bytes exactly (`scripts/readme_doctests.py:1348-1349`), so a K13 record is valid only for the packaged source it measured.

- INT repairs that land before the F-X321 claim are part of the claim Base, and F-X321's K13 record covers them. Example: 82d55a77, the F-X307 test-only pin in `crates/rpptx/tests/integration.rs`, which the `rpptx` archive packages.
- Any packaged source change integrated after F-X321 is owned by the INT. That covers sprint-review fixes, F-X286 composition and any other story or repair. At the final gate, under Q-S961-INT-36, the INT reruns the K13 script and commits its result before `/verify --full`.
- The INT also owns the dependency resolution failure case above, with the same steps.

The INT's steps, at the root of the integrated canonical tree on the final source:

1. `bash ~/rdocx-temp-custody-20261112/s961-f321-f323-design-1/probes/k13_record.sh "$(date +%F)"`. The script exports `CARGO_NET_OFFLINE=true` once. Under Q-S961-INT-36 the INT may delete that line from a copy when the local index cache cannot resolve, and then records which copy it ran.
2. In `docs/hld/15-build-and-toolchain.md`, set N and the headroom in the `oxml-layout` sentence (HLD impact) to the two figures the script printed.
3. `git add scripts/readme_doctests.py README.md crates/*/README.md docs/hld/15-build-and-toolchain.md`, then `python3 scripts/prose_check.py --staged`, which must report 0 violations.
4. Write the commit message below to a file, run `python3 scripts/prose_check.py --commit-msg FILE`, which must report 0 violations, and commit with `git commit -F FILE` as a labelled INT commit. The tree is then clean, so `/verify --full` step 10 runs without `--allow-dirty` (`.claude/commands/verify.md:225-226`).
5. `/verify --full`.

The commit message, also kept as `DESIGN/probes/k13_int_commit_message.txt`:

```text
S96.1, re-record README archive measurements

Re-record the 22 crates.io archive measurements to a fixed point after packaged source changed since F-X321, and state the oxml-layout 0.16.0 archive size in HLD 15.

Tests, README inventory, measurement and example checks pass, prose
Harness, unchanged
```

Steps 2 to 4 were run on the same export after the second script run (`f321r4-int-commit.log`): `prose_check --staged` and `prose_check --commit-msg` each reported 0 violations, the commit held 24 files, `git status --short` was empty afterwards, and `validate_inventory` and `validate_measurement_evidence` still returned True on the committed tree.

### Policy assertions

Sixteen test methods in `scripts/test_sprint_workflow.py` reach current carriers through rows T1 to T15. T3 is a helper reached by two methods. The fifteen methods of T1 to T14 need a test edit and are RED on the predecessor. T15 needs no test edit and is GREEN on both, because it reads `CLAUDE.md` and the workspace together. Two more tests derive the current tag from the manifests and pass unchanged. The exact replacement text is in `DESIGN/probes/f321_bump_rev3.py` sections 8 and 9 and in `DESIGN/logs/f321r2-proto.diff`.

| # | Test | Lines at 12242c37 | Change |
|---|---|---|---|
| T1 | `test_s96_release_targets_match_exact_prepared_families` | `:1203-1224` | Carrier rows move to `("rdocx", "0.18.0", "v0.18.0", 7)` and `("rpptx", "0.16.0", "rpptx-v0.16.0", 15)`. The stale tag list gains `v0.17.0` and `rpptx-v0.15.0`. The release-notes leg leaves the carrier loop, see below |
| T2 | `test_s95_patch_release_families_match_reviewed_targets` | `:1384-1413` | `targets` and the workspace version move. Its notes checks render the historical `v0.16.2` and `rpptx-v0.14.2` and stay |
| T3 | `assert_wasm_pr_job_contract` literal, run by `test_wasm_pr_job_checks_both_targets_and_runs_node_tests` (`:4933`) and `test_wasm_pr_job_rejects_skipped_or_weakened_gates` (`:5021`) | `:4858-4859` | `"0.18.0" "rdocx_wasm"` |
| T4 | `test_stable_release_family_is_prepared_at_0_15_0` | `:6376-6553` | `expected_version` (`:6377`), the `rpptx` pyproject (`:6472`), `readme_requirements` (`:6507-6513`) and the incubating version (`:6533`). The method name is historical and stays, as F-X275 left it |
| T5 | `test_s73_release_contract_requires_four_version_aligned_families` | `:6642-6646` | `stable_version` and `incubating_version` |
| T6 | `test_root_readme_versions_match_workspace_manifests` | `:7360-7377` | The three README requirements and the mutation source literal |
| T7 | `test_measurement_rows_require_complete_dated_provenance` | `:7535` | Mutation `"| 0.17.0 |"` to `"| 0.18.0 |"`. With stale rows every mutation fails anyway, so this test discriminates only after K13 |
| T8 | `test_incubating_release_family_is_prepared_at_0_13_1` | `:7723-7849`, literals `:7742`, `:7744`, `:7777-7791`, `:7800-7822` | Within the method, 22 `0.15.0` to `0.16.0` and the workspace `0.17.0` to `0.18.0`. Its source requirements double-pin the K10 Rust literals |
| T9 | `test_python_release_contract_keeps_distribution_versions_independent` | `:8255-8256` | Both rows move to the new versions and tags |
| T10 | `test_rdocx_v0_15_0_unified_family_contract` | `:8381`, `:8383`, `:8394` | Three `0.17.0` to `0.18.0`, including the tag |
| T11 | `test_rpptx_v0_13_1_unified_family_contract` | `:8458`, `:8460` | Two `0.15.0` to `0.16.0`, including the tag |
| T12 | `test_chart_ownership_uses_shared_crate_and_exact_legacy_shim` | `:9472` | The `oxml-chart` workspace pin |
| T13 | `test_rpptx_0_13_1_recovery_is_version_aligned_and_line_ending_safe` | `:9572` | `expected_version` |
| T14 | `test_agent_facing_claim_contract_rejects_stale_mutations` | `:10573` | Mutation source `"prepared at\n  0.18.0"` |
| T15 | `test_agent_facing_repository_claims_resolve_against_the_workspace` | `:10528`, through `assert_agent_facing_repository_claims` (`:10465-10474`) | No test edit. It requires the K17 `CLAUDE.md` edit |
| none | `test_s91_release_families_match_reviewed_versions` (`:1456`), `test_s90_release_families_match_reviewed_versions` (`:1488`) | | None, they read the current tag from the manifests |

The release-notes leg of T1 rendered the current tag. After the bump the new tags have no notes until `/release-notes` writes them after close, and `/release` checks them itself (`.github/workflows/wheels.yml:938`, `:1008-1010`). Asserting them here would make F-X321 write release notes, which U168 assigns to `/release-notes`. The leg is therefore moved out of the carrier loop into a separate block that renders `v0.17.0` and `rpptx-v0.15.0`, with a comment that it is a published-history control, not a prepared-family check. It is kept because it still discriminates something no other test does. `test_s96_release_notes_keep_exact_family_contribution_inventory` (`:1259`) checks only the contribution inventory of those two sections, and the published-suffix byte pin starts at `## v0.16.4`, so the five section headings of the last published notes are pinned only here.

### Shipping order

`oxml-opc` and `oxml-core` ship only in the incubating family. Since F-X307, rdocx calls `OpcPackage::from_reader_with_limits_unretained` (`crates/rdocx/src/document.rs:29422`, `crates/rdocx/src/redaction.rs:1746`) and `OpcPackage::write_to_buffer` (`document.rs:29453`, `:30227` and later sites), defined at `crates/oxml-opc/src/package.rs:558` and `:873` and absent from every tag (`git tag --contains 03701b9c` is empty). After this story the stable packages require `oxml-*` 0.16.0 through K3. A crates.io `v0.18.0` publication therefore cannot verify until `rpptx-v0.16.0` is on crates.io, and the patched dry run of verify step 10 cannot show it, because its `patch.crates-io` entries resolve the unpublished pins locally (`.claude/commands/verify.md:210-213`). The order the final gate union found (U164) is:

1. `/release-notes` for both tags, covering U163 and U168 to U171.
2. `/release rpptx-v0.16.0`, with its own final approval at the reviewed main SHA.
3. `/release v0.18.0`, after the incubating crates are visible on crates.io, with its own final approval.

F-X321 prepares the carriers for that order and changes no release command. The release workflow already enforces it: "Verify published shared dependencies for stable release" (`.github/workflows/wheels.yml:915-935`) runs `cargo info` for every shared pin of the seven stable crates before "Publish stable allowlist". A `v*` release before the incubating one would risk a repeat of the partial v0.11.0 publication (`docs/hld/15-build-and-toolchain.md:725-727`). The Python wheels build from source and do not depend on the order, but `/release` publishes crates and wheels per tag, so the order applies to the whole family.

### Output changes

AppVersion is a version carrier by specification. `docs/hld/04-opc-and-packaging.md:275-279` defines it as the crate major and minor in `XX.YYYY`, so its move from `00.0017` to `00.0018` follows K1 and is consistent with the backlog's "No product behaviour changes". It changes the bytes of `docProps/app.xml` in every saved Word package whose `rdocx` properties are fresh or repaired, through Rust, Python, WASM and the CLI. No test pins `00.0017` (`git grep "00\.0017" -- crates scripts` finds nothing), and the only stored AppVersion literal is the input fixture `00.0015` at `crates/rdocx/tests/regression_test.rs:299034`. The CLIs report the new version, and `.github/workflows/ci.yml:319` derives its expectation from the wheel. PDF producer strings are fixed text (`crates/oxml-pdf/src/writer.rs:3376`, `conformance.rs:230`). The commit body states the `docProps/app.xml` change.

### Semver

This story changes no public item. It is the version boundary that the F-X298 and F-X301 breaks need. The expected union at the bumped source: every stable crate is selected at 0.18.0 and every incubating crate at 0.16.0, and with a refreshed registry every API row has `empty-compatible-line` applicability, because neither line is published. That is not a claim that the old contracts remain compatible (`.claude/commands/verify.md:286-288`). The compile canaries `declared-arc` and `word-nominal` at `current-candidate` (`scripts/sprint_workflow.py:1736-1744`) and the historical `published-0.14.x` witnesses keep their outcomes. MSRV stays 1.93.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| One version per family across every carrier | `Cargo.toml`, 16 explicit manifests, `Cargo.lock`, two `pyproject.toml`, CI WASM literal, READMEs, README gate, `CLAUDE.md` | `RELEASE_CRATES` membership, `validate_unified_release_family` | Preflight for the new and old tags, policy tests, `cargo metadata --locked` |
| The SemVer union sees an unpublished minor | `release-semver all` and `release-semver TAG --release-candidate` | `_semver_scope`, `select_semver_inventory` | API rows and release-candidate preflight |
| Packaging uses the new identities | `cargo publish --workspace --dry-run` with the 22 patches, `validate_release_package_inventory` | Verify step 10 | Archive names `*-0.18.0` and `*-0.16.0`, sizes |
| README measurements describe the packaged version | `readme_doctests.py` | K13 procedure | Version column, member bytes and count, fixed point |
| Runtime identity | `AppVersion`, CLI `--version`, npm package version | `CARGO_PKG_VERSION*`, wasm-pack | Fresh package, CLI output, CI WASM and CLI assertions |
| Published history untouched | `CHANGELOG.md`, release-note tests | `/release-notes` owns new notes | Byte pins of published suffixes, T1 published-history control |
| Excluded | Product code, Python API, WASM API | No change | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `unified-release-family TAG` | On the bump, `v0.18.0` and `rpptx-v0.16.0` print `ok`, `v0.17.0` exits 1 with `stable workspace version differs from release tag` and `rpptx-v0.15.0` exits 1 with `selected publishable crates differ: missing=[...15 crates...], extra=[]`. On the predecessor the reverse: `v0.17.0` and `rpptx-v0.15.0` print `ok`, `v0.18.0` and `rpptx-v0.16.0` exit 1 with the same two messages | `scripts/sprint_workflow.py:3749-3793` | Observed (`f321r2-family-preflight.log`, `f321r2-base-family-preflight.log`) |
| `Cargo.lock` | 26 workspace versions move, nothing else | `cargo update --workspace` | Observed (`f321r2-cargo-update.log`, lock section of `f321r2-proto.diff`) |
| SemVer inventory | `empty-compatible-line` for 0.18.0 and 0.16.0, a published-candidate refusal for 0.17.0 and 0.15.0 | `scripts/sprint_workflow.py:1152-1189` | Observed over the local index cache inventory. The fresh registry rows are U158 |
| `AppVersion` | `XX.YYYY` from the crate major and minor, `00.0018` after the bump | `document.rs:9561-9567`, HLD 04 `:275-279` | Probe only, revision 1 |
| README rows | Version column equals the manifest, member bytes and count equal the archive | `scripts/readme_doctests.py:673-757`, `:1337-1365` | Fixed point and `validate_inventory` observed on the design export |

## Dependency readiness

The backlog declares `**Depends on**: F-X298, F-X301` (`docs/hld/14-development-backlog.md:9464`). That edge stays as the semantic dependency: the version boundary exists because of their breaks.

The INT answered Q-F321-1 (Open questions): F-X321 is claimed last. The claim gate is F-X308, F-X301, F-X306, F-X286, F-X318, F-X319, F-X322 and F-X323, plus the declared F-X298, each `done` or covered by an approved dependency-prefix checkpoint. Actual status at 12242c37 (`docs/sprints/BACKLOG.md`): F-X301 and F-X319 `done`, F-X286, F-X298, F-X306, F-X308 and F-X318 `in-progress`, F-X322 and F-X323 `pending`. F-X301's `done` closes the plan's declared F-X301 dependency. F-X298 and F-X308 are integrated in source but not `done`. Approval of this plan marks none of them done.

F-X301 is integrated. It touched no carrier file, and it moved the K10 lines in `crates/rpptx/tests/integration.rs` and `crates/rpptx-render/src/lib.rs`, which K10 cites at their 12242c37 positions.

INT repairs outside the F-ID list belong to the claim Base when they land before the claim. 82d55a77, the F-X307 test-only pin in `crates/rpptx/tests/integration.rs`, is one. It changed no K10 line, and the K10 pins read as before, now at `:21963` and `:21966` after F-X301. Packaged source changes after the F-X321 integration are the INT's under the INT decision on K13 ownership.

The F-X298 README example repair is the second such repair and is part of the claim gate. Under the INT answer to Q-F321-4 (2fa1bdd6, `docs/sprints/CURRENT_SPRINT.md` section "F-X298 README example repair"), it lands before the F-X321 claim as one squash commit with the subject "F-X298, migrate the rdocx-oxml README body example to shared content", made from 47155e41 (`crates/rdocx-oxml/README.md`) and ba3eac8c (the HLD 10 body content signatures) on `work/f-x298-readme-claude`, after its independent review. The claim checks that this commit is an ancestor of the claim Base and that `crates/rdocx-oxml/README.md` no longer pushes a bare `BodyContent`. Without it, `k13_record.sh` stops at its README gate line after transcribing, as the revision 4 first run and pass 4 run 1 show.

F-X308 integrated at e7cc614b. Because F-X321 always integrates after it, F-X321 re-pins and re-applies against F-X308's integrated source, never the reverse. Done for this revision: the only new carrier hit F-X308 brought is the `oxml-layout` archive sentence at `docs/hld/15-build-and-toolchain.md:1516-1519`, classified in K17 and HLD impact, and `f321_bump_rev3.py` applies at 12242c37 with every count unchanged.

Re-pin at the claim Base: rerun `git grep -n -E "0\.1[57]\.0"` over tracked files and reconcile every hit with K1 to K18 and the exclusion classes. A new hit is classified before editing. `f321_bump_rev3.py` fails on any count that differs from 12242c37, which is the intended alarm.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | K1 to K4, K7, K8, K10 to K12, K14 and the `CLAUDE.md` part of K17 edited | Every family carrier reads 0.18.0 or 0.16.0. `rpptx-wasm` and its CI literal read 0.12.1. No other version moves | All carriers | The K14 policy tests and the K10 Rust tests | none |
| A2 | `cargo update --workspace --offline` | Exactly 26 workspace entries change in `Cargo.lock`, `imagesize` and `pdf-writer` stay 0.15.0, `cargo metadata --format-version 1 --locked --offline` exits 0 | Lock | Diff review and the command | none |
| A3 | Family preflight | Contract rows of Behavior contracts, for all four tags on both sources | Release preflight | `python3 scripts/sprint_workflow.py unified-release-family` for `v0.18.0`, `rpptx-v0.16.0`, `v0.17.0`, `rpptx-v0.15.0` | `/release` reruns it at the reviewed main SHA |
| A4 | Policy suite, the 21 tests in `DESIGN/logs/f321r2-policy-tests.txt` | On the bump, all 21 GREEN, and the whole module `Ran 251 tests`, `OK (skipped=2)`, with and without K13. With predecessor carriers and the new tests, exactly the 15 methods of T1 to T14 are RED with 17 failures and errors, where T6 fails in three subtests and T10 and T11 raise. The other six, T15, both derived tests, the mode refusal and the two published-history tests, are GREEN on both. With predecessor carriers and predecessor tests, the whole module `OK (skipped=2)` | Policy | Named runs, then `python3 -m unittest scripts.test_sprint_workflow` | none |
| A5 | K10 | The seven manifest-contract tests pass | Rust policy | `cargo test -p oxml-chart --lib oxml_chart_is_an_explicit_publication_candidate`, `-p oxml-drawing --lib oxml_drawing_is_an_explicit_publication_candidate`, `-p rpptx-render --lib rpptx_render_dependency_direction_is_one_way`, `-p rpptx-oxml --test integration rpptx_oxml_is_an_explicit_publication_candidate`, `-p rpptx --test integration rpptx_is_an_explicit_publication_candidate`, `-p rdocx-wasm --lib word_native_defaults_and_wasm_isolation_are_manifest_contracts`, `-p rpptx-wasm --lib native_defaults_and_wasm_profiles_are_manifest_contracts`. The five lib tests passed on the bump | none |
| A6 | K13 procedure | `bash k13_record.sh DATE` exits 0: member bytes and counts fixed within four passes, both validators pass, N printed, and `python3 scripts/readme_doctests.py` passes with all 21 README example cases compiled. The last needs the `rdocx-oxml` README example migrated first (Q-F321-4) | README gate | The script on the claim Base | The INT reruns the script and makes its labelled commit under Q-S961-INT-36 before `/verify --full` if any packaged source changed after F-X321 integrated, or if F-X321 landed without K13 after a dependency resolution failure. U032 then reruns the gate on the final source |
| A7 | K18 carrier check | The AppVersion shape tests `word_compatible_profiles_stamp_an_app_version_word_opens` and `saving_repairs_only_an_app_version_word_refuses` (`crates/rdocx/tests/integration_test.rs:1772`, `:1796`) pass. They check `XX.YYYY` and are GREEN on both sources. The value `00.0018` is probe evidence, not a test expectation | Runtime identity | `cargo test -p rdocx --test integration_test app_version` | none |
| A8 | SemVer expectation | `release-semver all` selects 7 stable crates at 0.18.0 and 15 incubating crates at 0.16.0, every API row `empty-compatible-line`, the two `current-candidate` canaries `compile-pass` | Strict union | Selection observed on the cached inventory (`f321-semver-inventory-probe.log`) | U158, three hosts with `--refresh-registry` |
| A9 | Packaging | `cargo publish --workspace --dry-run` with the 22 patches passes, archives named `*-0.18.0` and `*-0.16.0`, each below 10 MiB, and `validate_release_package_inventory` passes for both tags. `oxml-layout` is the closest to the limit: F-X308 records 9,718,737 bytes at 0.15.0, 767,023 bytes under it (`docs/hld/15-build-and-toolchain.md:1516-1519`). Pass 2 measured 9,719,044 bytes at 0.16.0 on e1118639, 766,716 bytes under it, and K13 records the value on the claim Base | Verify step 10 | none locally | `/verify --full` step 10 |
| A10 | Release preconditions | `release-semver rpptx-v0.16.0 --check-evidence DIR --release-candidate` and then `v0.18.0` find neither candidate published and each above every same-line version. `rpptx-v0.16.0` is released before `v0.18.0`, which `.github/workflows/wheels.yml:915-935` enforces at publication | `/release` | none | `/release`, after `/close-sprint` and separate approval |
| A11 | Neutrality | Hash harness unchanged, `CHANGELOG.md` byte-identical, no product source line changed | All outputs | Diff review: `CHANGELOG.md` absent from the diff, and every changed line under `crates/*/src` and `crates/*/tests` is a K10 literal inside a test | `/verify --full` step 5 |

Semantic predecessor RED: A1 and A4 (observed in `f321r2-red-carriers-old-tests-new.log`) and A3 (observed in `f321r2-base-family-preflight.log`), and A5 by source. A7 is a carrier check GREEN on both. A2, A6, A8 and A9 are checks of the new state with no predecessor meaning. A10 is a release-time obligation. A11 is a control.

Backlog promises: every version carrier moves (A1, A2, A6, inventory K1 to K18), the release family preflights and pinned assertions are updated (A3, A4, A5), the strict SemVer union passes (A8, pending U158), no product behaviour changes beyond the specified version stamp (A11, K18). The brief adds family membership (Family membership), shipping order (Shipping order, A10), the dry run with patches (A9) and the dependency on F-X301 (Dependency readiness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | New carriers with new tests, old carriers with new tests, old with old | GREEN, RED in the 15 methods of T1 to T14 with T15 GREEN, GREEN | A test edit that still passes on old carriers, or a carrier edit the tests cannot see |
| C2 | Stable, incubating and the separate `rpptx-wasm` | Two families move, `rpptx-wasm` stays 0.12.1 | A blanket replace that moves `rpptx-wasm`, `imagesize` or `pdf-writer` |
| C3 | Old and new tags through the family preflight, on both sources | New pass and old refuse on the bump, the reverse on the predecessor | A partial bump, for example manifests without `Cargo.lock` or without a `pyproject.toml` |
| C4 | Published, current and unpublished candidates through the SemVer selector | Published candidate compares against its own archive, unpublished one is an empty line | Keeping 0.17.0 and relying on the union to pass |
| C5 | README install snippet, README gate literal, archive row, archive bytes | All agree with the manifest and the archive at a fixed point | Hand-editing the archive row version without re-measuring, or stopping after one pass when the README is inside the archive |
| C6 | `CLAUDE.md` claim, workspace version, mutation source | Claim equals the workspace version, the mutation still applies | Rewrapping the line, dropping the v0.11.0 sentence, or moving the workspace without `CLAUDE.md` |
| C7 | Release order | Incubating before stable | A `v*` release first, which the patched dry run cannot catch |

Omitted axes: Python and WASM APIs do not change. Product output changes only in the specified version stamp of K18.

## Rejected alternatives

- Pattern replacement of `0.17.0` and `0.15.0`. It would move `imagesize` and `pdf-writer` in `Cargo.lock`, historical CHANGELOG text and tool pins, and HLD 15 forbids it (`:705-708`).
- Keep 0.17.0 and 0.15.0 and accept the union failure, or describe the breaks as a patch. Refused by F-X298 and F-X301 (`F-X298-design.md:302-304`) and by Q-S961-INT-33.
- Move only the stable family. F-X301 changes `oxml-layout` public fields, which are in the incubating family, and the validator moves families whole.
- Write the `v0.18.0` and `rpptx-v0.16.0` release notes here. U168 assigns them to `/release-notes` after close, when the reviewed content is final.
- Hand-edit the version column of the README archive rows. The validator binds the row to a measured archive. A row that names a version it was not measured at is a false measurement.
- Retire the T1 release-notes leg. The headings of the last published notes are pinned nowhere else.
- A new test or script for carriers. The existing policy tests already own every current carrier.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor: the claim Base with only the K14 test edits, `python3 -m unittest` over `DESIGN/logs/f321r2-policy-tests.txt` | RED in the 15 methods of T1 to T14, 17 failures and errors, T15 GREEN, as observed |
| local scoped | regression | Fixed: all edits, same command, then the whole `scripts.test_sprint_workflow` module | GREEN, `OK (skipped=2)` |
| local scoped | regression | A3 preflights for four tags on both sources | Exact outputs of Behavior contracts |
| local scoped | regression | A2 lock check and `cargo metadata --locked --offline` | 26 entries, exit 0 |
| local scoped | regression | A5 seven Rust manifest-contract tests | Pass |
| local scoped | regression | A7 `cargo test -p rdocx --test integration_test app_version` | Pass on both |
| local scoped | risk rider | `bash ~/rdocx-temp-custody-20261112/s961-f321-f323-design-1/probes/k13_record.sh "$(date +%F)"` at the worker tree root | A6, or on a dependency resolution failure only, the INT handoff |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check --workspace --all-targets --locked`, `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm`, `python3 scripts/prose_check.py`, `python3 scripts/sync_agent_skills.py --check` | Pass |
| final sprint | risk rider | The INT's K13 rerun when the INT decision requires it, then `/verify --full`, including step 9 docs, step 10 packaging and the hash harness | A6, A9, A11 |
| final sprint | oracle or risk rider | U158 three-host strict SemVer union with `--refresh-registry` | A8 |
| release | risk rider | `/release-notes`, then `/release rpptx-v0.16.0`, then `/release v0.18.0` | A10 |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, "Packaging", lines 4188 to 4196 become: "Current source prepares the exact seven-package Word Rust family, `rdocx` Python distribution, `rdocx-wasm` and inherited support carriers at0.18.0. The exact fifteen-package shared OOXML and PowerPoint family plus `rpptx-py` and its Python distribution are prepared at0.16.0. The separate unpublished `rpptx-wasm` npm carrier remains0.12.1. Word's current dependency pins require shared0.16.0, and Word calls shared OPC functions that no published shared release carries, so the shared family precedes Word publication. Preparation is local metadata and artifact verification, without registry publication or tag authority. The previous unified v0.17.0 and rpptx-v0.15.0 releases remain immutable at reviewed maineb980e94c8ae1f8b42612f918482bc627e0141a0."
- `docs/hld/15-build-and-toolchain.md`, "Release process", lines 715 to 718, from "contract literals are prepared at0.17.0" to "at24af95d3d94c25e95f61a75e7e21f18fa95b6363.", become: "contract literals are prepared at0.18.0, together with the exact seven-package stable family. Its `v0.18.0` release notes are written by `/release-notes`. The prepared stable packages require shared OOXML0.16.0. The previous complete unified stable release is immutable `v0.17.0` ateb980e94c8ae1f8b42612f918482bc627e0141a0."
- Same section, line 736: "explicit version0.15.0" becomes "explicit version0.16.0". Lines 739 to 740: "The previous complete unified family is immutable `rpptx-v0.14.4` at24af95d3d94c25e95f61a75e7e21f18fa95b6363." becomes "The previous complete unified family is immutable `rpptx-v0.15.0` ateb980e94c8ae1f8b42612f918482bc627e0141a0."
- Same section, lines 761 to 762: "The shared0.15.0 family publishes before Word0.17.0 where the verified internal pins require it, each with its own approval at reviewed main." becomes "The shared0.16.0 family publishes before Word0.18.0, because the verified internal pins and Word's calls to new shared OPC functions require it, each with its own approval at reviewed main. The patched packaging dry run cannot show that order."
- Same section, lines 753 to 754: "Preparation changes release carriers, assertions, and selected-family notes without changing runtime behavior." becomes "Preparation changes release carriers and assertions. Selected-family notes come from `/release-notes`. The only runtime effects are the version-derived AppVersion stamp and the CLI version." The old sentence would be false for this preparation, which writes no notes and moves the AppVersion stamp.
- Same file, "Compressed built-in fonts and build profiles", lines 1516 to 1519, the F-X308 measurement: "Keeping the original TTF files beside the encoded assets raises the verified `oxml-layout` 0.15.0 crate archive from 4,936,099 to 9,718,737 bytes, which leaves 767,023 bytes under the 10,485,760-byte crates.io limit." becomes "With the original TTF files kept beside the encoded assets, the verified `oxml-layout` 0.16.0 crate archive is N bytes, against 4,936,099 bytes at 0.15.0 before the encoded assets, which leaves 10,485,760 minus N bytes under the 10,485,760-byte crates.io limit.", with N the compressed bytes of the transcribed `oxml-layout` entry of `ARCHIVE_MEASUREMENTS`, equal to its README row, and the difference written out. `k13_record.sh` prints both. N covers the version move, the README growth and every other S96.1 change to `oxml-layout`, not the TTF files alone. When the INT reruns K13 at the final gate, it updates N in its labelled commit. On the revision 4 export N was 9,719,064, leaving 766,696 bytes.
- `docs/hld/14-development-backlog.md`: none.

The existing joined-number spelling (`at0.17.0`) is kept so the edit changes only identities. Outside `docs/hld`, K17 edits `CLAUDE.md` in place as stated there.

## Risk routing

- **Release scripting, version strings** (`.claude/commands/release.md`, `docs/hld/15-build-and-toolchain.md`): inspect every manifest, lockfile and README version diff (A1, A2, A6, the prototype diffs), and require a clean full gate and a separate final approval before tagging (A9, A10).
- **Public API of a published crate**: semver impact stated in Semver. `cargo publish --dry-run` and the `.crate` size assertion are A9, with the `oxml-layout` headroom named.
- **Completion status, capability ownership or evidence adoption**: the bump changes the metadata inputs of the policy suite, so the whole `scripts.test_sprint_workflow` module reruns after integration and again at completion.
- **WASM or PyO3 bindings**: the WASM manifest-contract tests (A5) and `cargo check --target wasm32-unknown-unknown`.
- Not triggered: no parser, serializer, unit, layout, crate edge, trait, generic, module, file or flag.

## Hash harness

Unchanged. The harness hashes `word/document.xml`, `word/styles.xml`, `word/numbering.xml`, the PNG and three PDF entries (`scripts/hash_harness.py:42-48`). The only version-derived output, `AppVersion`, lives in `docProps/app.xml`, which it does not hash, and the PDF producer is fixed text. The `docProps/app.xml` bytes of every saved Word package with fresh or repaired `rdocx` properties do change, as Output changes states, and the commit body says so.

## Implementation checklist

- [x] Confirm the Q-F321-1 claim gate, every story in it done or checkpointed, and that the landed commit "F-X298, migrate the rdocx-oxml README body example to shared content" is an ancestor of the claim Base, then the re-pin grep of Dependency readiness
- [x] Predecessor RED with only the K14 test edits
- [x] K1 to K4, K7, K8, K10 to K12, K14 and the `CLAUDE.md` edits of K17, exact and counted, then `cargo update --workspace --offline`
- [x] A2 to A5 and A7 GREEN, the whole policy module GREEN
- [x] `k13_record.sh` to a fixed point and A6. It removes only `target/package`. Hand off to the INT only on a dependency resolution failure
- [x] HLD 10 and HLD 15 text, including the `oxml-layout` sentence from the final K13 row
- [x] Independent `/microscope` review of the full diff
- [x] Labelled commit `F-X321, move the stable family to 0.18.0 and the incubating family to 0.16.0`, with `Tests,` and `Harness, unchanged` trailer lines, and a body line for the `docProps/app.xml` AppVersion change

## Contract closure

Every carrier found by the repository-wide grep and by reading the release tooling is either edited (K1 to K4, K7, K8, K10, K11, K14, K17 and the first two K12 constants), transcribed from recorder output (`ARCHIVE_MEASUREMENTS`, `ARCHIVE_REMEASUREMENT_DATES` and the 22 README rows of K13), regenerated (K6), derived with no edit (K9, K15, K18) or excluded by a named class. Each edit has a proving A-ID. The fifteen methods of T1 to T14 are RED on the predecessor, and T15, which needs no test edit, proves the `CLAUDE.md` edit. Family membership comes from `RELEASE_CRATES`, and the validator's rules are the acceptance for A3. The release order is stated once, in Shipping order, and is a release-time obligation (A10) already guarded by the release workflow. The one runtime effect, the version stamp, is a specified carrier and is disclosed. The INT answers are recorded once, in Open questions, and the claim gate follows them. No cached projection, XML placement, numeric conversion or performance budget is involved. No public item changes, so no binding disposition is needed. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F321-1 | F-X321 claim gate, A6, U032, F-X286, F-X301, F-X306, F-X308, F-X318, F-X319, F-X322, F-X323 | The README archive rows bind member bytes to the packaged source, so a re-record is valid only until the next packaged source change. Claim F-X321 last, or let the final gate re-record | Answered by the INT on 2026-11-13 in its message routing contract pass 1 to the drafter: F-X321 is claimed last, after F-X308, F-X301, F-X306, F-X286, F-X318, F-X319, F-X322 and F-X323. The INT records it on canonical at approval |
| Q-F321-2 | F-X321 A6 | `--record-measurements` may contact the registry index | Answered by the INT on 2026-11-13: record offline first, then use the Q-S961-INT-36 final gate network allowance. If the offline record fails, the INT records and transcribes at the final gate. The offline record worked on the design export |
| Q-F321-3 | F-X321 K17 | `CLAUDE.md` is outside `docs/hld` | Answered by the INT on 2026-11-13: F-X321 edits `CLAUDE.md`, as F-X275 did in 0c7c62f0 |
| Q-F321-4 | F-X321 A6, claim gate, U032, F-X298 | `crates/rdocx-oxml/README.md:42` pushed `BodyContent::Paragraph(...)` into `document.body.content`, which F-X298 made `Vec<Arc<BodyContent>>`, so the README doctest failed to compile and `python3 scripts/readme_doctests.py` failed at canonical f32b593f with or without F-X321. Who repairs it, and when | Answered by the INT at 2fa1bdd6 (`docs/sprints/CURRENT_SPRINT.md`, "F-X298 README example repair"): an F-X298 documentation fix that lands before the F-X321 claim. Implemented on `work/f-x298-readme-claude` as 47155e41 (README) and ba3eac8c (HLD 10 signatures), under independent review, to integrate as one squash commit "F-X298, migrate the rdocx-oxml README body example to shared content". That landed commit is in the F-X321 claim gate |

## INT approval, 2026-11-13

The claude INT approves revision 5 (sha256 b6d1b114) after design contract passes 1 to 5, the last with 0 defects, 0 smells and 1 nitpick (`.claude/reviews/F-X321-design-contract-pass-5.md`). Q-F321-1 to Q-F321-4 and the K13 ownership decision are answered in the plan. Following the pass 5 nitpick, the claim gate's two README repair conditions are checked at the claim Base with `git log --format=%s BASE | grep -Fx 'F-X298, migrate the rdocx-oxml README body example to shared content'` and `! git grep -nF 'content.push(BodyContent::' BASE -- crates/rdocx-oxml/README.md`. The README gate inside `k13_record.sh` stays the final authority. Q-S961-INT-33 put the bump in S96.1, and the INT sequences F-X321 last, after every other S96.1 product story has integrated, so its K13 re-record covers the final packaged source except INT repairs recorded at the final gate.

## INT adoption of explicit native Paragraph Drop compatibility decision

Root fully read the complete compatibility proposal, policy/consumer matrix, exact policy sections and ended independent report. All39 members,6 direct prior pins and32 exact finite source/policy export equations authenticate. At pre-adoption authentication15 whole inputs were exact, while the F355 whole-plan identity was historical read-time. Governing exports remain exact. This adoption appends to F321 too, so its earlier whole-plan pin becomes historical without changing those exports. Independent pass1 reports0 defects,0 smells and0 nitpicks, SHA25695a5050a80bb342b43447300bf79588c457f41218119b767ab6e7ef19165435d. Evidence .claude/scratch/F-X355-paragraph-drop-compatibility-design-20261124 manifest6e0a01c147582ffc442d9adc6dec90e4551b567278b6a8eed31f74520d62a7e5.

INT adopts retaining the substantive Q559/Q566 Drop and explicitly treating its effective native Rust borrowing change as a source-compatibility break. Unchanged method heads do not preserve old last-use/NLL behavior, including Borrowed variants and containers of Paragraph. Migrate actual named owners with lexical scope or owned-handle drop before parent reuse, after descendant loans end. Preserve existing edits/assertions, narrow handback and no-early-stamp behavior. Do not add a drop-only public finish wrapper or unsafe/model-clone escape.

Account for this F355 break alongside the existing F298/F301 breaks at F321's planned stable0.18.0 boundary. This does not demand a second minor bump beyond that same qualified boundary, choose an incubating version or authorize any version/tag/publication/push. Required old/candidate and migrated native compiler evidence, actual typed/cfg/auto-trait/MSRV/binding compatibility, all three native-host SemVer results and migration documentation remain UNRUN and mandatory. Path-based Python/WASM public handle APIs remain their existing contracts, with actual Rust binding compilation still required. The lower61 callable inventory is a different scope and cannot stand in for facade Drop compatibility. Whole F355, group constructor/receiver/source/runtime/provider/formal/final acceptance remain OPEN. NextQ798.

## INT adoption of additive inner-owner namespace API and full62 public recipe

Root fully read the complete API declaration, ownership/producer proposal, inventories, read account, full public positive use sequence, ninth-method recipe, static obligations and ended independent report. All35 API and10 consumer members authenticate, with5 ordinary source identities/28 exact numbered exports,10 direct pins and exact35+9 finite predecessor member seals. Retained53 and8 recipes/type names remain byte-exact. The62-key union has no duplicates and preserves every governing53 owner/name/id association and retained8 id association. Independent joint pass1 reports0 defects,0 smells and0 nitpicks, SHA256ae345f18b5e6c6f4ffc0a92c7302d7c1efdc124e2688dbc65c5747e255cb0ddd.

INT adopts the prospective additive contract: fourth opaque WordNamespacePublicationTarget with model/read loans, and ninth substantive source_model_body_item_from_read_with_namespace_declarations method. Existing8 signatures and returns stay unchanged. New actual Arc<ScopedWordSource> plus paragraph envelopes and explicit owner-kind/output envelopes avoid hidden getters and coverage-metadata identity. Final seventh payload carries that actual conservative Source owner and real borrowed plans. Weak liveness alone is not origin or active-attempt authority. Typed, retained and derived receipts must be issued by actual current emission/copy transformations, with actual frame/item/read/ancestor/producer validation. Generic namespace p receipts do not grant certified row authority.

The selected current design total is4 public types/9 lower methods/62 known method-accessor keys. This supersedes earlier3/8/61 descriptions only as a TOTAL, preserving their unchanged8 APIs and bounded historical evidence. The complete frozen full62 public-use recipe is selected with exact model/read/request/target/declaration lifetimes and legal repeat/finish consumption. No Rust client or compiler/runtime outcome is supplied. Actual final public-source inventory may differ and must reconcile by key/full signature.

HLD03/04/10/14 implementation updates, actual raw/derived constructor and caller union, Arc cache/active-attempt adaptation, ordinary/non-read counterpart, larger receiver/refusal/error chronology, full client qualification and three-host SemVer/F321 remain mandatory OPEN. New owner allocation/lifetime behavior is unqualified, with no stopped work resumed or decided. Canonical new API availability, source readiness, B1/B2/provider/formal/final acceptance are not claimed. F355 stays draft. No version/tag/publication/push is authorized. NextQ798.
