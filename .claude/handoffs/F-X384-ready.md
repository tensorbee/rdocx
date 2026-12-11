# F-X384 ready for integration

**F-ID**: F-X384
**Owner**: gemini
**Branch**: work/f-x384-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x384-gemini
**Base**: a360bfd91a0624bf4c78f29fbb054e543f05a64c
**Head**: 18cfacf7804c388eb6966340beec9b27b7930569
**Design plan**: .claude/plans/F-X384-design.md
**Microscope**: .claude/reviews/F-X384-all-pass-2.md, 0 defects, 0 smells
**Verify**: /verify --scoped F-X384, pass
**Hash harness**: unchanged, 49/49 hash entries and 7/7 golden PNG buffers match
**Test gate**: regression (all 5 owners across Run/Word/Character, negative controls for None vs self-closing rPr, opaque t, differing docDefaults and real edits, plus all 4 F-X387 regressions), pass

## Summary

Implemented source-qualified equivalent split-text preservation across all five protected owners (inline content controls, Complex Field results, Simple Field results, VML textboxes and DrawingML textboxes) in `crates/rdocx/src/comparison.rs`: added `Metadata.resplit_styles`, frame-local `SourceSnapshots` paragraph formatting with Q2593 `copy_format_owner_from`, `resplit_effective_properties` matching `document.rs` cascade order, namespace-aware `ResplitValue` profiles, three-phase `EquivalentResplit` textbox projection and independent `GuardField`/`GuardItem`/`GuardResplit` destination guards. Updated all five HLD files (`03-architecture.md`, `04-opc-and-packaging.md`, `10-bindings-spec.md`, `12-testing-strategy.md`, `14-development-backlog.md`) and remediated pass-1 microscope findings (D1 namespace-aware `NsReader` + safe slicing, S1 deduplicated `try_merge_plain_run` + concrete structs) to `0 defects, 0 smells, 0 nitpicks` in pass 2.
