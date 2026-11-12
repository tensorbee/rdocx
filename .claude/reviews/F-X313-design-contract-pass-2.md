# F-X313, design contract, pass 2

**Reviewed**: `/private/tmp/s961-f313-design-1/F-X313-design.md`, draft revision 3, sha256 4ac09b50a8e979a50722265771002e0daecc9b6f69aac68b3c42e0050e7ec850, pinned at canonical 49753f76. Compared line by line with revision 2 (`F-X313-design.rev2.md`, 5f67a3d1).
**Reviewer**: claude, independent of the author. No build, test or probe was run.
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pins

- **972180c0 to 49753f76.** `git diff --quiet 972180c0 49753f76 -- crates docs/hld .claude/commands/verify.md` is clean.
- **F-X311 is `done` at 49753f76.**
  - `docs/sprints/CURRENT_SPRINT.md:51` and `docs/sprints/BACKLOG.md:893` list it `done`.
  - `.claude/plans/F-X311-design.md:330` holds the "Local provider checkpoint, 2026-11-12" section.
- **Canonical has moved on to e5632666** (F-X312 design approval). Between 49753f76 and e5632666, `crates`, HLD 04 and HLD 10 are unchanged, so every product and HLD pin in revision 3 still holds at the current canonical head.

## Pass 1 findings

| ID | Status | Evidence |
|---|---|---|
| S1, HLD 04 sentence claimed every identifier kind and "only infallible facades panic" | Closed | `F-X313-design.md:230` now reads "an exhausted relationship or numbering-instance identifier range", the two kinds the inventory covers. "Only ..." is replaced by "keep their panic". The bullet records why it makes no claim about every Native caller (rich mail merge until F-X315) |
| S2, A1 expected "held body" on an empty cell | Closed | `:173` takes the paragraph from the document `_fx313_exhausted` returns. Its `text` and `len(runs)` must equal the values read before the call: `"held body"` and one run for three placements, `""` and no run for `_fx310_cell_or_related("cell")` (`crates/rdocx-py/tests/test_core.py:14612-14620`) |
| N1, full `add_list_definition` payload unpinned | Closed | New A10 (`:182`) asserts both full `String` payloads, and H7 (`:220`) discriminates it. A8 (`:180`) now deliberately leaves the text to A10 |
| N2, second `0` sentinel and the remaining `merge_list_level` expect | Closed | Approach (`:121`) names both sentinels and the retained `.expect` with its reason. A8 adds the graph-failure fixture, and H6 discriminates it |
| N3, published-API routing row | Closed | `:240` routes "Public API of a published crate" as triggered, with the behaviour changes. `:224` names `/verify --full` step 10, Packaging, at `.claude/commands/verify.md:182-229`. Step 10 starts at line 182 at 49753f76 |

## Requested checks

### A10 is genuinely RED on the predecessor

**The test runs on the predecessor.** It uses only `add_list_definition`, `catch_unwind` and the existing fixture shape, so it compiles there.

**The relationship fixture.** The fixture of `image_facades_fail_before_mutating_on_relationship_exhaustion` (`crates/rdocx/src/document.rs:77681-77693`) is `Document::new()` plus `rId4294967295` in the main relationships. `Document::new()` has no numbering part: the Python probe's `insert_html` list on `Document()` panics in the numbering part allocation (`logs/exhaustion-inventory-fixed.json`). So `reserve_numbering_bundle` (`:44756`) has to reserve a main relationship and fails.

**The numbering-instance fixture.** The part is present and linked, so the bundle reserves nothing. `reserve_numbering_ids` (`:6374-6382`) then fails on the instance id, as `logs/numbering-id-probe-fixed.json` records.

**Old payloads, which A10's exact equality rejects:**
- `an in-memory document can allocate a numbering part: Other("numbering relationship allocation failed: relationship id range is exhausted")` from `:45343-45344`
- `an in-memory document cannot exhaust numbering identifiers: Other("numbering instance id range is exhausted")` from `:45352-45354`

Both are recorded verbatim in the probe logs. So A10 is RED for the right reason, the text, and not for a missing panic. GREEN follows from the single `.expect("an in-memory document can add a list definition")` over the propagated error.

### The H6 fixture reaches `:45370-45372` after staging succeeds

The fixture is the setup of `numbering_graph_rejects_each_one_sided_style_link` (`:87917-87928`): `Document::new()` with `Normal` given `CT_PPr { num_id: Some(99), .. }`. In `add_list_definition`, step by step:
- **Level validation passes** for `ListLevel::decimal()` (`:45333-45340`).
- **The bundle reservation succeeds.** The main relationships are not exhausted. `observe_package_graph` reads the package, not the in-memory styles, so the edited `Normal` does not affect it.
- **The id reservation succeeds.** `reserve_numbering_ids` starts instance ids at 1 (`:6378`), so it cannot create 99.
- **`add_list_with_ids` and the level merge succeed.**
- **The graph check then fails.** With a numbering part now present, `validate_numbering_graph` (`:45695`) walks style links (`:45802` onward). It returns `Err("style 'Normal' references missing numbering instance 99")`, because only instance 1 exists. That takes the `return 0` at `:45370-45372`.

So the sentinel is reached only after every staging step succeeds. On graph failure the candidate is dropped, so A8's unchanged package bytes and empty `numbering_definitions()` hold on both trees. H6 (`Err` there) turns the call into a panic through the wrapper's `.expect`, so A8 fails.

### The `merge_list_level` expect is unreachable

`merge_list_level` (`:56139-56201`) returns `Ok` on its `source_level` branch. Its only other fallible step is `ct_level_from_list(existing.ilvl, value)?` (`:56185`). That function:
- calls `validate_list_level(level, value)` first (`:56091-56092`)
- can otherwise fail only on the indentation overflow at `:56117-56121`, `(level + 1) * 720`, which fits in `i32` for every level 0 to 8

`add_list_with_ids` builds the definition with `for i in 0..9u32` and `build_level(i, ..)` (`crates/rdocx-oxml/src/numbering.rs:4873-4882`). So `definition.levels[level].ilvl` equals the enumerate index that `add_list_definition` validated at `:45333-45340` for the same `levels.iter().take(9)`. Every input that could make `merge_list_level` fail is therefore refused before staging. The `.expect` at `:45366-45367` is unreachable, as revision 3 states.

## New findings

None.
- **Changed lines only.** The revision 3 changes are confined to the lines listed above. The dependency readiness update and the pin paragraph are accurate.
- **Pass 1 verifications still stand.** The inventory, the binding placement and its pinned cell message, the importer helpers, the error class, the discrimination by P1 to P5 and H1 to H5, the HLD 10 and 14 text and the F-X312 overlap note are unchanged from revision 2.
