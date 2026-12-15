# F-X286, all, pass 1

**Reviewed**: working-tree diff against `b8f3037ea98dfb24aef310ab9a685a4bf4931cc4` (5 files changed, 159 insertions, 8 deletions across `.claude/plans/F-X286-design.md` and `docs/hld/{03-architecture,04-opc-and-packaging,10-bindings-spec,12-testing-strategy}.md`), plus independent verification of the ordinary shipping boundary in `crates/` and all final-source evidence under `/private/tmp/s962-f286-final/`
**Verdict**: 3 defects, 0 smells, 2 nitpicks

## Defects

### D1, `unsavable_namespace` fallback disclosure failed on open-time XML parsing instead of exercising `unsavable_body_edit`
`.claude/plans/F-X286-design.md:1772-1776`, `/private/tmp/s962-f286-final/fallbacks/six-fallbacks-and-history.json:11-14`, `crates/rdocx/src/document.rs:6396-6398`

`.claude/plans/F-X286-design.md:1772-1776` claims that all six fallback disclosures, including `unsavable shadowed namespace`, agreed across `Ordinary`, `Normal`, `NativeAll` and `PythonAll` in `/private/tmp/s962-f286-final/fallbacks/six-fallbacks-and-history.json`. Inspecting that receipt (lines 11-14, 49-52, 87-90 and 125-128) shows that every mode's `unsavable_namespace` case failed with `"error": "XmlError: OXML parsing error: missing required element: w:body"` and was marked `"ok": true`.

That error is an open-time XML parse failure on malformed input lacking a WordprocessingML `w:body` element, not a shadowed-namespace modification refusal from `shadowed_namespace_diagnostic` (`cannot serialize a modified document with a shadowed ... namespace` at `crates/rdocx/src/document.rs:6396-6398`). As a result, the final-source fallback receipt never opened a valid shadowed-namespace document and never exercised `unsavable_body_edit`, `compute_unsavable_body_edit` or the `UnsavableMemo` omission path required by A286-7 (`.claude/plans/F-X286-design.md:75, 195, 316`). Re-run the `unsavable_namespace` case with a valid WordprocessingML document whose serializer prefix is shadowed (such as an alias-prefixed `<q:document xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:shadow"><q:body>...</q:body></q:document>`) that opens cleanly and refuses edits with the shadowed-namespace diagnostic across `Ordinary`, `Normal`, `NativeAll` and `PythonAll`, preserving the document atomically.

### D2, Design plan status was flipped to `completed` before `/microscope` and `/complete-feature` while trackers stay `pending` and active readiness prose still calls the plan an unexecuted draft
`.claude/plans/F-X286-design.md:3`, `.claude/plans/F-X286-design.md:8`, `.claude/plans/F-X286-design.md:59`, `.claude/plans/F-X286-design.md:133`, `.claude/plans/F-X286-design.md:137`, `docs/sprints/CURRENT_SPRINT.md:43`, `docs/sprints/BACKLOG.md:868`

The uncommitted diff changes `.claude/plans/F-X286-design.md:3` from `**Status**: approved` to `**Status**: completed` prior to a passing `/microscope` review and prior to `/complete-feature`, while `docs/sprints/CURRENT_SPRINT.md:43` and `docs/sprints/BACKLOG.md:868` still list `F-X286` as `pending` (and `.claude/scratch/S96.2-run.json` records `state: "approved"`). Under `.claude/commands/complete-feature.md:17-20, 53`, an F-ID must be `in-progress` during implementation and `/microscope`, and `**Status**: completed` is set in `/complete-feature` step 7 only after a clean microscope pass.

In addition, active top-level readiness prose in `.claude/plans/F-X286-design.md` still contradicts the claimed completion state: line 8 opens with `Preparation proposal. No overlay, calibration, equivalence, history, RSS or current admission pass is claimed. This design must be closed and reviewed before implementation.`, line 59 states `F-X284 remains pending...`, line 133 states `Technical readiness items stay open, and no worker is claimed.`, and line 137 states `Its actual semantic admission remains pending.` Under `.claude/skills/hld-discipline.md:83` and `.claude/commands/complete-feature.md:53-55`, active plan prose must match its readiness state before final freeze without rewriting the dated chronological subsections below. Keep line 3 at `approved` until `/complete-feature` step 7, set `F-X286` to `in-progress` during remediation and re-review, and reconcile the active top-level readiness paragraphs.

### D3, Leftover unreferenced build artifacts remain inside `/private/tmp/s962-f286-final/`
`.claude/plans/F-X286-design.md:1738-1739`, `.claude/plans/F-X286-design.md:1758`, `.claude/commands/microscope.md:91-104`, `/private/tmp/s962-f286-final/native-bins/bins.json:1-16`

Under `.claude/commands/microscope.md:91-104`, leftover ad hoc build artifacts not required as active sprint state or approved evidence are hygiene defects. Two unreferenced artifact sets remain inside `/private/tmp/s962-f286-final/`:

1. `/private/tmp/s962-f286-final/native-bins/ordinary-public.ordinary.2d7ccbfdeb374562-cgu.00.rcgu.o` through `cgu.15.rcgu.o` (16 intermediate compiler object files timestamped `2026-12-15 00:06:04` to `00:06:06`, prior to the final `ordinary-public` link at `00:09:44`). None are referenced in `/private/tmp/s962-f286-final/native-bins/bins.json`, and 16 CGU object files sit beside a release subject documented as `codegen-units=1` at `.claude/plans/F-X286-design.md:1758`.
2. `/private/tmp/s962-f286-final/private-py-wheel/rdocx-0.17.0-cp39-abi3-macosx_11_0_arm64.whl` (28,801,061 bytes), an unreferenced duplicate staging copy of the exact same wheel (`sha256: ba7d3d3019b9a13ffd037688d31a421c7b4adad16421c3ee4d5c7924a4c0a922`) already stored and verified at `/private/tmp/s962-f286-final/private-py/wheel/rdocx-0.17.0-cp39-abi3-macosx_11_0_arm64.whl`.

Remove the 16 stale `.rcgu.o` files and the duplicate `private-py-wheel/` directory while preserving all retained final receipts (`f286-final.patch`, `ordinary/`, `private/`, `owner-pair/`, `ordinary-py/`, `private-py/`, `native-bins/{bins.json,ordinary-public,private-normal-public,private-lifecycle}`, `semantics/`, `fallbacks/`, `history/`, `calibration/`, `native-private/` and `python-private/`).

## Smells

None.

## Nitpicks

- `.claude/plans/F-X286-design.md:1767-1770` and `docs/hld/12-testing-strategy.md:6967-6970`, clarify that `Ordinary` produces the matching saved archive (`prep_sha256` and `forced_sha256` are intentionally `null` in `semantics/admission-equivalence.json` because ordinary shipping builds exclude `_memory_reopen_copy`), while all six private modes match across saved, prepared-reopen and forced-ZIP-reopen.
- `docs/hld/03-architecture.md:4949-4951`, the parenthetical cache list mixes concrete Rust type and field names in `crates/` (`Parsed`, `MainBodyScans`, `MainPartBlocks`, `DocumentIdentifiers::scanned_parts`, `LocalCellSource`, `WordPieces`) with private policy selector names that are not Rust type names (`EngineMediaRegistry`, `DeterministicEngine`, `PackageCompressedEntries`, `BundledFontSources`).

## Not found

- `panics`: `git diff -- crates/` is empty, so no Rust or Python source code in the tracked repository changed and no panic surface was introduced.
- `structure`: no new crates, modules, traits, generics, feature flags or tracked source files were added. The tracked ordinary shipping boundary is intact: zero `memory_policy_install` or `_memory_policy_install` symbols exist in `crates/` or the ordinary release wheel (`rdocx/_rdocx.abi3.so`), and `crates/rdocx-py/src/paragraph.rs:565` retains the `!matches!(&location, ParagraphLocation::Related(_))` guard. `python3 scripts/prose_check.py` passes with 0 violations and `python3 scripts/sync_agent_skills.py --check` passes with 26 skills in sync.
- `ooxml`: `DocumentIdentifiers` in `crates/rdocx/src/document.rs` has the exact 31 fields (30 mandatory plus `scanned_parts`) documented in `docs/hld/04-opc-and-packaging.md:4451-4452`, and all 4 modified HLD files match the exact `## HLD impact` list in `.claude/plans/F-X286-design.md:98-103` with current-intent prose and no changelogs.
- **Receipt integrity outside D1 and D3**: all SHA-256 digests, sizes, forward and reverse `git apply --check` results on `f286-final.patch` (315,238 bytes, 17 files, verified against both `ordinary/`/`private/` and repo HEAD `b8f3037ea`), 13-owner positive and 4 adverse comparator receipts, ordinary and private wheel and extension hashes (14 members each), all 3 Native release binaries, the frozen 20,000 by 6 fixture (48,393,904-byte main XML) and 101-font schedule, all 7 saved `.docx` files in `semantics/`, Native N and 4N history logs and identical archives (`F286_HISTORY_WEAK` verified in the test binary), 18-child shared public calibration (3 alternating `LR`/`RL`/`LR` pairs per category, unique PIDs, timestamps, peaks and exact medians), 30-mode Native private lifecycle (180 deciding and 120 control children across 30 per-mode JSONs, all medians recomputed) and 32-mode installed Python private lifecycle (192 deciding and 128 control children across 32 per-mode JSONs, all medians recomputed) matched every claimed value in `.claude/plans/F-X286-design.md:1736-1817`.
