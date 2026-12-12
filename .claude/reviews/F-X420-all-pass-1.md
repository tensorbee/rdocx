# F-X420, all, pass 1

**Reviewed**: working tree diff (`10 files changed, 3474 insertions(+), 1317 deletions(-)`)
**Verdict**: 3 defects, 0 smells, 0 nitpicks

## Defects

### D1, Inline-textbox scanner omits nested anchored shapes when checking forward-dependent fields
`crates/rdocx-layout/src/engine.rs:16404-16454`

`input_has_forward_dependent_fields` initializes `stories` from `input_story_paragraphs(input)` (which expands `drawing.anchor` shapes from the main, header, footer and note stories) and then expands `drawing.inline` shapes inside its worklist loop. If an inline shape textbox contains a nested anchored shape (`drawing.anchor`) carrying a forward-dependent field such as `NUMPAGES` or `PAGEREF`, the worklist loop does not inspect `drawing.anchor` for newly queued inline-drawing stories (`owner >= initial_stories_len`), so the precheck could wrongly mark the document eligible for early-stop pagination.

### D2, Early-stop continuous multi-section group records page_sections for unreached trailing members
`crates/rdocx-layout/src/engine.rs:7656-7692`

When a continuous multi-section group stops early (`group_result.reached_max_pages == true`) before pagination reaches a later member section (`offset > 0`), `body_indices` and `occupied` are empty for that unreached member. The fallback `occupied.iter().min().copied().or_else(|| group_result.pages.first().map(|page| page.page_number))` then assigns that unreached member section to page 1 in `page_sections`. Unreached continuous member sections after early-stop must be skipped rather than attached to page 1.

### D3, Generated samples directory left on disk in worker worktree
`samples/`

Running `scripts/hash_harness.py --check` created a 17 MB gitignored `samples/` directory in the worker worktree. Remove the generated `samples/` outputs once verification completes so no ad hoc artifacts remain on disk at handoff.

## Smells

None.

## Nitpicks

None.

## Not found

- `contract`: A1, A2, A3 and test matrix C1, C2, C3 are covered across `rdocx-layout`, `rdocx`, `rdocx-cli`, `rdocx-py`, `docs/hld/08-rendering-spec.md` and `docs/hld/12-testing-strategy.md`. Full layout (`max_pages: None`) executes untouched (`49/49` hashes match).
- `panics`: Checked `checked_add(1)` on all user-supplied zero-based page indices (`max_page_limit_from_zero_based`, `requested_max_pages`, Python bindings), `saturating_sub` for remaining page budget, and bounds-checked neighbor lookups in `LazyGroupBlocks`.
- `ooxml`: No XML parser or serializer changes. Unmodelled XML and schema child order are untouched.
- `tests`: `fx420_` tests in `rdocx-layout` and `crates/rdocx/tests/regression_test.rs` verify lazy block preparation counts, byte-identical PNG parity, cache isolation, multi-section `PAGE`-only early stop, out-of-range refusals, and `NUMPAGES`/`PAGEREF`/`SECTIONPAGES` fallback, plus release-mode 200-page timing measurements. Add discriminating checks for D1 and D2 during remediation.
- `structure`: No new traits, no new generic parameters, no `Box<dyn>`, no new crates, modules or files, and no new feature flags.
