# F-X421, Support Word comparison across renumbered heading bookmarks and shifted footnote IDs

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

`hadim/rdocx-skills/tests/gaps.py` tracks only three remaining open upstream gaps on `v0.17.0`, two of which are strict `Document::compare` refusals:
1. **`#453` (`docx-compare-renumbered-bookmarks`)**: `Document::compare` refuses two versions of a document whose generated heading bookmarks (`_Toc1`, `_Toc2`, ...) were renumbered so a bookmark name moves to another heading (for example after inserting a new heading and rebuilding the TOC).
2. **`#430` (`docx-compare-moved-footnote-reference`)**: `Document::compare` refuses two versions where inserting a new footnote before an existing one shifts the numeric `w:id` of the existing footnote reference so an ID moves to another reference.

Closing both alongside `F-X419` (`#445 case 2`) reduces `hadim/rdocx-skills/tests/gaps.py` to **0 open gaps**.

## Spec reference

- `docs/hld/03-architecture.md`, "Word comparison custody and identity remapping".
- `docs/hld/12-testing-strategy.md`, "Word comparison regression gates".

## Approach

1. **Renumbered generated heading bookmarks (`#453`, `crates/rdocx/src/comparison.rs`)**:
   - Recognize generated TOC/heading bookmark names (`_Toc...` / `_Ref...` when paired with headings whose text/identity is preserved) during bookmark reconciliation in `Document::compare`.
   - When the same bookmark name (`_Toc1`, `_Toc2`, ...) is reassigned across versions because a heading was inserted or removed, normalize/remap colliding edited bookmark IDs and names safely without refusing the comparison, ensuring both `accept_all` and `reject_all` reproduce the edited and original visible document text and valid bookmark ranges with zero dangling or duplicate bookmark IDs.
2. **Shifted footnote IDs (`#430`, `crates/rdocx/src/comparison.rs`)**:
   - When comparing two documents where inserting (or deleting) a footnote before an existing footnote causes Word/LibreOffice/authoring tools to renumber footnote IDs (`1 -> 2` while a new footnote takes ID `1`), match footnotes by their semantic body content and reference anchor order rather than treating raw numeric `w:id` reuse as an illegal move of a common footnote.
   - Allocate fresh non-colliding `w:id` values for the newly inserted footnote in the redline package, preserving the original footnote's ID and text under `reject_all` and both footnotes with exact text and valid `word/footnotes.xml` entries under `accept_all`.
3. **Preserve strict refusal on genuinely malformed/corrupt graphs**:
   - Retain all existing refusals for dangling footnote references, duplicate footnote IDs within a single document, corrupt XML and unsupported foreign/ambiguous ownership.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Renumbered heading bookmarks and shifted footnote IDs | `Document::compare`, `compare_with_options`, `rdocx compare`, `rdocx-py` `compare` | Single shared `crates/rdocx/src/comparison.rs` engine | Compare, save, reopen, `accept_all` and `reject_all` |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Renumbered `_Toc` bookmarks | Inserting a new heading before an existing one and rebuilding TOC so `_Toc1`/`_Toc2` shift compares cleanly and resolves via `accept_all` and `reject_all` | `crates/rdocx/src/comparison.rs` | `fx421_compare_handles_renumbered_toc_bookmarks` |
| Shifted footnote IDs | Inserting a new footnote before an existing footnote (shifting original ID `1 -> 2`, new footnote gets ID `1`) compares cleanly and resolves via `accept_all` and `reject_all` | `crates/rdocx/src/comparison.rs` | `fx421_compare_handles_shifted_footnote_ids` |

## Dependency readiness

- Independent of other S96.2 stories. Builds cleanly on completed `F-X384`, `F-X387` and `F-X413e`.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Doc A has Heading "Alpha" (`_Toc1`) and "Beta" (`_Toc2`), while Doc B inserts Heading "Intro" (`_Toc1`), shifting "Alpha" to `_Toc2` and "Beta" to `_Toc3` | `Document::compare` succeeds, output passes `rdocx validate`, `accept_all` matches Doc B text and `reject_all` matches Doc A text | `rdocx`, `rdocx-cli`, `rdocx-py` | `fx421_compare_handles_renumbered_toc_bookmarks` | Included in `/verify --full` |
| A2 | Doc A has footnote `id=1` ("Original note"), while Doc B inserts new footnote `id=1` ("First note") before original now at `id=2` ("Original note") | `Document::compare` succeeds, output passes `rdocx validate`, `accept_all` has both footnotes in order and `reject_all` retains only "Original note" | `rdocx`, `rdocx-cli`, `rdocx-py` | `fx421_compare_handles_shifted_footnote_ids` | Included in `/verify --full` |
| A3 | Negative controls: genuinely dangling footnote reference or duplicate bookmark ID inside one side | Existing strict refusal behavior preserved | `rdocx`, `rdocx-cli`, `rdocx-py` | Same regression suite + existing comparison tests | Included in `/verify --full` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Renumbered `_Toc` bookmarks across `Run`, `Word` and `Character` granularities | All 3 succeed, validate cleanly, accept/reject exact | Stripping all bookmarks or leaving duplicate bookmark IDs |
| C2 | Shifted footnote IDs (insert before existing, delete first shifting `2 -> 1`, and two new notes inserted before existing) | All 3 succeed, validate cleanly, accept/reject exact footnote texts and references | Refusing numeric ID reuse or swapping footnote bodies |

## Rejected alternatives

- **Only fixing `--best-effort` and leaving strict `Document::compare` refusing `#453` and `#430`**: rejected because `hadim/rdocx-skills` and normal callers invoke strict `Document::compare` / `rdocx compare --granularity word`.

## Test plan

**Test gate**: `regression` (in existing `crates/rdocx/tests/regression_test.rs`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `fx421_*` plus existing comparison tests (`RUST_MIN_STACK=16777216`) | `#453` bookmark renumbering, `#430` shifted footnote IDs, negative controls |
| local scoped | gate | `hash_harness.py --check`, `clippy -D warnings`, `wasm32` | Zero regressions, `49/49` hashes unchanged |

## HLD impact

- `docs/hld/03-architecture.md` (document renumbered generated bookmark and shifted footnote ID reconciliation in strict Word comparison)
- `docs/hld/12-testing-strategy.md` (record `#453` and `#430` comparison regression coverage)

## Risk routing

- **Comparison custody**: run existing footnote and bookmark comparison suites (`RUST_MIN_STACK=16777216`) to verify zero regressions on F-X390/F-X391/F-X392 custody contracts.

## Hash harness

Expected unchanged (`49/49` hashes identical).

## Implementation checklist

- [x] Implement renumbered generated heading bookmark reconciliation (`#453`) in `crates/rdocx/src/comparison.rs`.
- [x] Implement shifted footnote ID reconciliation (`#430`) in `crates/rdocx/src/comparison.rs`.
- [x] Add `fx421_*` tests covering both cases, all granularities, `accept_all`/`reject_all`, validation and negative controls.
- [x] Update HLD03 and HLD12, run `/microscope F-X421 --working` (including `hygiene`) to `0/0/0` and `/verify --scoped F-X421`.

## Open questions

None.
