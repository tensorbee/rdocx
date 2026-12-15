# F-X413e, Qualify rdocx-cli compare, accept and reject on redline_1000 and bombs_2612

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: F-X413a, F-X413b, F-X384, F-X387

## Problem

`rdocx` is currently absent from the `neurotic_docx_bench` 2026-12 Redlines (`redline_1000`), Accept/Reject (`107`/`105` compares) and Hostile Redline (`bombs_2612` redline) leaderboards, even though `rdocx-cli` already implements `compare`, `accept` and `reject` (and S96.1 plus carried S96.2 stories `F-X384` and `F-X387` substantially hardened Word comparison). Reaching top rank across the entire `neurotic_docx_bench` board requires qualifying `rdocx-cli compare`, `accept` and `reject` against `redline_1000` (beating `#1` Rust `wordcraft` `46.13`, `#1` eligible `docxodus` `71.46`, and targeting `#1` overall `jubarte` `75.69` plus `90+` accept/reject) and achieving `100.0` on `bombs_2612` redline, then preparing the exact CLI invocation specification for upstream lane submission.

## Spec reference

- `docs/hld/03-architecture.md`, "Comparison custody".
- `docs/hld/10-bindings-spec.md`, "CLI comparison and revision commands".
- `docs/hld/12-testing-strategy.md`, "The Word corpus" and "Word document-operation parity controls".

## Approach

No new crate, module or speculative abstraction is introduced:
1. **Local qualification harness execution**:
   - Download `redline_1000` fixtures via `neurotic_docx_bench` into `/tmp/neurotic_docx_bench` (deleting intermediate outputs immediately after scoring per disk hygiene).
   - Run `rdocx-cli compare <base> <next> -o <out>` (with default and word-granularity options) across all `1,000` pairs in `redline_1000`, measuring:
     - Generation success rate (target `1,000/1,000` valid DOCX accepted cleanly by Microsoft Word).
     - Neutral semantic Accept-All / Reject-All score (`989` text-changing pairs, target `>= 90%` semantic ok, exceeding `docxodus` `63.9%` and `jubarte` `77.7%`).
     - Visual score printed by Microsoft Word on macOS (when Word is available locally, otherwise via `--no-score` DOCX verification + `rdocx-cli` accept/reject parity).
   - Run `rdocx-cli compare` on all `48` public `bombs_2612` hostile cases in both directions (`bomb -> C1` and `C1 -> bomb`) using `F-X413b`'s CLI bounded admission limits so `rdocx-cli compare` targets `100.0` on hostile redlines as well.
2. **Targeted comparison, accept and reject repairs (`crates/rdocx/src/comparison.rs`, `crates/rdocx/src/revision.rs`, `crates/rdocx-cli/src/commands.rs`)**:
   - Classify and fix every generate failure, Word-open refusal, semantic accept/reject mismatch or hostile-redline failure discovered on `redline_1000` and `bombs_2612`, adding minimal synthetic in-code regressions for every root cause.
3. **Upstream adapter specification**:
   - Document the exact `rdocx-cli compare` / `accept` / `reject` flags and version contract in `docs/hld/12-testing-strategy.md` so an upstream `neurotic_docx_bench` lane can be added cleanly after `0.18.0` releases.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word document comparison & revision resolution | `Document::compare_with_options`, `Document::accept_all_revisions`, `Document::reject_all_revisions`, `rdocx-cli compare`, `rdocx-cli accept`, `rdocx-cli reject` | `rdocx::comparison` and `rdocx::revision` own comparison diffing, custody and resolution. `rdocx-cli` applies `F-X413b` bounded admission limits to both `base` and `next` inputs | Compare, Word open, neutral accept/reject semantic check, `rdocx-cli` accept/reject, hostile `bombs_2612` both directions |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `rdocx-cli compare <base> <next> -o <out>` | Produces schema-valid DOCX accepted by Word across `redline_1000` pairs. accepting all changes reproduces `next` text and rejecting all changes reproduces `base` text | `neurotic_docx_bench` `results/sets/redline_1000.csv` and `results/edition_2612/FUNCTIONAL.md` | Synthetic in-code regressions per discovered failure cluster plus local `redline_1000` semantic + Word-rendered visual run |
| `rdocx-cli compare` on hostile pairs (`bombs_2612`) | Both directions (`hostile -> C1` and `C1 -> hostile`) apply `F-X413b` bounded admission limits to both operands and refuse cleanly in `< 1s` and `< 64 MiB` RSS | `neurotic_docx_bench` `results/bombs_2612/RESULTS.md` redline track | Local CLI tests passing hostile input as operand 1 and operand 2, plus full `bombs_2612` redline run |

## Dependency readiness

- `Depends on`: `F-X413a` (approved), `F-X413b` (approved), `F-X384` (approved), `F-X387` (approved).
- Implementation waits for all four prerequisites to complete so `redline_1000` measures the integrated comparison engine and bounded CLI admission path.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `rdocx-cli compare` on all `1,000` pairs of `redline_1000` | High generate completion (`>= 995/1000`, target `1,000/1,000`) and top-tier neutral semantic Accept/Reject ok % (`>= 85%`, targeting `#1`) with synthetic regressions for every fixed defect | `rdocx`, `rdocx-cli` | Synthetic regressions in `crates/rdocx/tests/regression_test.rs` | Local `redline_1000` semantic and Word-oracle visual scores recorded |
| A2 | `rdocx-cli compare` on `bombs_2612` redline (`48` cases x `2` directions) | Both `hostile -> C1` and `C1 -> hostile` enforce bounded limits with zero crashes, timeouts or memory-guard hits (target `100.0`) | `rdocx`, `rdocx-cli` | `cli_compare_enforces_admission_limits_on_both_operands` | Full `bombs_2612` redline run recorded, temporary files cleaned up |
| A3 | `rdocx-cli accept` and `rdocx-cli reject` on generated redlines | Matches Word / neutral accept-all and reject-all text parity cleanly across `redline_1000` | `rdocx`, `rdocx-cli` | Synthetic regressions + `redline_1000` check | Upstream adapter CLI spec documented in `docs/hld/12-testing-strategy.md` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Hostile bomb as `base` (`bomb -> C1`) vs hostile bomb as `next` (`C1 -> bomb`) | Both directions refuse identically with named limit error in `< 1s` | Applying `open_with_limits` only to the first argument of `rdocx-cli compare` |
| C2 | Neutral `docx-revisions` accept/reject vs `rdocx-cli accept`/`reject` on generated redline | Both produce identical text matching `next` (accept) and `base` (reject) | Producing custom revision markup that only `rdocx` understands while neutral accept/reject drops or duplicates text |

## Rejected alternatives

- **Only running `rdocx-cli` internal self-tests without running the neutral `neurotic_docx_bench` semantic scorer**: rejected because internal accept/reject parity does not catch XML quirks that Word or neutral `docx-revisions` interpret differently.

## Test plan

**Test gate**: `differential` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `cli_compare_enforces_admission_limits_on_both_operands` (`crates/rdocx-cli/tests/`) | Both compare operand positions enforce bounded admission |
| local scoped | regression | Per-root-cause synthetic comparison regressions in `crates/rdocx/tests/regression_test.rs` | Each `redline_1000` failure/mismatch fixed and pinned |
| final sprint | differential / oracle | Full `redline_1000` semantic + Word-rendered visual evaluation and `bombs_2612` redline run | Recorded scores, zero regressions, temporary `/tmp` outputs cleaned up |

## HLD impact

- `docs/hld/12-testing-strategy.md` (record `redline_1000` and `bombs_2612` redline qualification evidence and upstream CLI invocation spec)

## Risk routing

- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` edition `2026-12` `redline_1000.csv` and local Microsoft Word build version.
- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`): compare `rdocx` native, `rdocx-cli`, neutral `docx-revisions` and Word accept/reject on the same generated redlines.

## Hash harness

Expected to be unchanged across all 49 entries.

## Implementation checklist

- [x] Ensure `rdocx-cli compare`, `accept` and `reject` apply `F-X413b` bounded admission limits to all input operands.
- [x] Run `redline_1000` and `bombs_2612` redline locally (cleaning up intermediate outputs after each pass).
- [x] Fix discovered generation, semantic accept/reject and visual comparison defects with synthetic in-code regressions.
- [x] Document upstream lane CLI spec and evidence in `docs/hld/12-testing-strategy.md`.
- [x] Run `/microscope F-X413e --working` (including `hygiene`) and `/verify --scoped F-X413e`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | - | No separate blocking choices beyond `F-X413b`'s `Q-S962-03` (already answered). Note: upstream PR/issue submission to `jandira-tech/neurotic_docx_bench` occurs only after `0.18.0` release approval, never implicitly during `/run-sprint`. | Closed |
