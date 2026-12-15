# F-X419, Accelerate Word and PowerPoint document creation, Python editing, read and accept hot paths

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: none

## Problem

On `hadim/rdocx-skills/benchmark`, speed on realistic 52-page Word reports (`docx-M`) and 60-slide decks (`pptx-M`) is the largest remaining gap against `docx-js`, `pptxgenjs`, `python-docx`, `python-pptx` and LibreOffice:
- `docx.create` (52-page report with headings, lists and tables): `13 s` vs `0.29 s` (`docx-js`) and `0.48 s` (`python-docx`) -> target **>= 25x faster** (`< 0.50 s`).
- `docx.replace` and `docx.comment` via Python (`Document.open + try_replace_text/comment + save`, upstream open gap `#445 case 2`): `3.07 s` vs `0.44 s` (built-in) and `0.19 s` (`python-docx`), and 3x to 4x slower than CLI (`0.69 s`) -> target **>= 10x faster** (`< 0.25 s`).
- `docx.accept` (52-page report): `1.23 s` vs `0.78 s` (LibreOffice) -> target **>= 3x faster** (`< 0.40 s`).
- `docx.read` (`rdocx text --json`, 52 to 66p reports): `0.48 s` (up to `3.95 s`) vs `0.12 s` (`python-docx`) -> target **>= 4x faster** (`< 0.12 s`).
- `pptx.create` (60-slide deck): `2.34 s` vs `0.28 s` (`pptxgenjs`) and `0.29 s` (`python-pptx`) -> target **>= 8x faster** (`< 0.30 s`).
- `pptx.replace` and `pptx.duplicate` (60-slide deck): `0.24 s` / `0.14 s` vs `0.12 s` / `0.10 s` -> target **>= 2x faster** (`< 0.10 s`).

## Spec reference

- `docs/hld/03-architecture.md`, "Ownership, caching and bounded hot paths".
- `docs/hld/10-bindings-spec.md`, "Python binding open, mutate and save lifecycle".
- `docs/hld/12-testing-strategy.md`, "Performance budgets and release benchmarks".

## Approach

Profile first using a tiny self-contained local synthetic benchmark (52-page `docx-M` with headings, paragraphs, lists, tables, comments and tracked changes, and 60-slide `pptx-M` with shapes, tables and notes, built in milliseconds with zero external tools) before modifying code, then eliminate the measured top hot spots without weakening any validation, atomicity or preservation invariant:
1. **Python `Document.open` / `try_replace_text` / `comment` / `save` (`#445 case 2`, `crates/rdocx-py/src/document.rs`, `crates/rdocx/src/`)**:
   - Eliminate redundant eager story validation/hydration and repeated full-body XML serialization/re-parsing between `rdocx-py` open, mutation and save so Python `open + replace/comment + save` matches or beats `rdocx` CLI and approaches `0.15-0.25 s` on 52-page reports.
2. **Word creation (`docx.create`, `crates/rdocx/src/`, `crates/rdocx-py/src/`)**:
   - Eliminate per-call O(N) or redundant full-package / owner-inventory rebuilds during batch authoring (`add_paragraph`, `add_heading`, `add_table`, cell text/shading/vertical_alignment/paragraph style setters, `insert_document`) so building a 52-page report takes `< 0.50 s` (matching `docx-js` / `python-docx`).
3. **Word read and revision accept (`docx.read`, `docx.accept`, `crates/rdocx/src/revision.rs`, `crates/rdocx-cli/src/commands.rs`)**:
   - Avoid redundant full-document XML re-serialization and repeated story scans in `rdocx text --json` and `rdocx revision accept`, bringing 52-page read to `< 0.12 s` and accept to `< 0.40 s`.
4. **PowerPoint creation, replace and duplicate (`pptx.create`, `pptx.replace`, `pptx.duplicate`, `crates/rpptx/src/`, `crates/rpptx-py/src/`)**:
   - Eliminate per-slide or per-shape repeated presentation XML/package scans and unnecessary clone/reparse passes during `add_slide`, shape/table authoring, `replace` and `duplicate_slide`, bringing 60-slide creation from `2.34 s` to `< 0.30 s` and replace/duplicate to `< 0.10 s`.

Complements `F-X394` (which specifically bounds Issue #455 saved-body edit work across unchanged blocks), while `F-X419` targets the creation, Python open/edit/save, read and accept hot paths.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word and PowerPoint hot paths | `rdocx`, `rdocx-py`, `rdocx-cli`, `rpptx`, `rpptx-py`, `rpptx-cli` | Shared native Rust optimizations benefit CLI, Rust and Python together | Release-profile local synthetic 52p DOCX and 60-slide PPTX timing |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Semantic invariance | All outputs byte-equivalent or semantically identical and pass `rdocx validate` / `rpptx validate` and `49/49` hash harness | `crates/rdocx`, `crates/rdocx-py`, `crates/rpptx`, `crates/rpptx-py` | Full existing test suite plus new timing/scaling assertions |
| Measured speedups | Release before/after table recorded in `docs/hld/12-testing-strategy.md` hitting target multipliers | Synthetic 52-page DOCX and 60-slide PPTX micro-benchmark | Release timings before and after changes |

## Dependency readiness

- Independent of `F-X394`. Any shared edits in `crates/rdocx/src/document.rs` will serialize cleanly through the wave scheduler (`--max-workers 2`).

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Synthetic 52-page Word report built via Python/native API (`headings + paragraphs + 10 tables`) | Release wall time drops by `>= 10x` from pre-fix baseline and reaches `< 0.50 s` (output valid) | `rdocx`, `rdocx-py` | Release micro-bench + structural regression | Recorded in HLD12 |
| A2 | Python `Document.open + try_replace_text + save` and `add_comment` on 52-page report (`#445 case 2`) | Within `1.3x` of CLI `rdocx replace` and `< 0.25 s` in release mode | `rdocx`, `rdocx-py`, `rdocx-cli` | Release micro-bench + Python parity test | Recorded in HLD12 |
| A3 | `rdocx text --json` and `rdocx revision accept` on 52-page report with revisions | `text --json < 0.12 s` and `revision accept < 0.40 s` in release mode | `rdocx`, `rdocx-cli` | Release micro-bench + semantic regression | Recorded in HLD12 |
| A4 | Synthetic 60-slide deck creation, `replace` and `duplicate` | Release `pptx.create < 0.30 s`, `replace < 0.10 s`, `duplicate < 0.10 s` (all valid) | `rpptx`, `rpptx-py`, `rpptx-cli` | Release micro-bench + structural regression | Recorded in HLD12 |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Created/edited DOCX and PPTX opened and validated | `0` validation errors, exact paragraph/table/slide/comment/revision counts | Skipping XML validation or corrupting package relationships |
| C2 | Stale handle / invalid input / refusal paths | Every existing refusal error still triggers identically | Bypassing safety checks for speed |

## Rejected alternatives

- **Running `hadim/rdocx-skills`'s 90-minute external benchmark suite locally**: rejected because we know the exact baseline timings and speedup multipliers needed, and self-contained release micro-benchmarks verify the exact speedups in seconds with zero extra disk footprint.

## Test plan

**Test gate**: `benchmark` (before/after release measurements on synthetic 52p DOCX and 60-slide PPTX plus full regression tests).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | benchmark | Release synthetic 52p DOCX + 60-slide PPTX benchmark (deleted or kept tiny in unit bench) | Before/after speedup multipliers meet targets |
| local scoped | regression | `rdocx`, `rpptx`, `rdocx-cli`, `rpptx-cli`, `hash_harness.py --check` | Zero semantic regressions, `49/49` hashes unchanged |

## HLD impact

- `docs/hld/03-architecture.md` (document any eliminated redundant passes or lazy hydration contracts)
- `docs/hld/12-testing-strategy.md` (record before/after release timing measurements)

## Risk routing

- **Performance optimization**: never trade away XML safety, handle staleness detection or atomic save guarantees. Verify all `rdocx-py` / `rpptx-py` contract tests pass.

## Hash harness

Expected unchanged (`49/49` hashes identical).

## Implementation checklist

- [x] Capture pre-fix release baseline timings on synthetic 52p DOCX and 60-slide PPTX.
- [x] Profile and optimize Python `Document.open + replace/comment + save` (`#445 case 2`) and `docx.create`.
- [x] Profile and optimize `docx.read`, `docx.accept`, `pptx.create`, `pptx.replace` and `pptx.duplicate`.
- [x] Verify post-fix release timings meet targets and all tests + `49/49` hashes pass.
- [x] Update HLD03 and HLD12, run `/microscope F-X419 --working` (including `hygiene`) to `0/0/0` and `/verify --scoped F-X419`.

## Open questions

None.

## Hosted Word owner fingerprint correction

Hosted S96.2 run `49523837537` exposed a cell fingerprint mismatch before the
F-X376 merge fixture reached its edit. The standalone cell writer added a
generated Word namespace declaration to a retained paragraph-mark revision.
The plain-table qualification now declines paragraph-mark revision children,
changes and opaque XML. These cells use the existing document-scoped owner
writer. Keep the exact piece and whole-source fingerprint check and verify
the existing merge fixture and clean direct-read controls.
