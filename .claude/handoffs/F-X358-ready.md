# Handoff, F-X358

**F-ID**: F-X358
**Owner**: gemini
**Branch**: work/f-x358-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x358-gemini
**Base**: bcf558cdd7d81b406cdc4579d69d0af9cf200465
**Head**: 8d86fbf54b6ab1eb663951312f407dd206d4b189
**Design plan**: .claude/plans/F-X358-design.md
**Microscope**: .claude/reviews/F-X358-all-pass-2.md, 0 defects, 0 smells, 0 nitpicks
**Verify**: /verify --scoped F-X358, pass
**Hash harness**: 49 entries match, 0 deltas
**Test gate**: cargo fmt --all --check, cargo clippy (affected crates, rdocx-wasm, rdocx-py --lib), wasm32 check, rdocx-oxml ruby 32/32, rdocx-html 29 unit and 9 injection, rdocx-layout 460/460 and 4 doctests, rdocx integration ruby 7/7, rdocx regression ruby 6/6, prose_check 0 violations, sync_agent_skills 26 in sync, pass

## Summary

- Moved modeled `w:ruby` ownership from paragraph-level `CT_P.rubies` onto run-owned `RunContent::Ruby(CT_Ruby)` with copy-on-write state, private source facts, signed `hpsRaise` support (`-32768..=32767` publication domain with legacy `> 32767` read-only no-op retention), and required five-child `w:rubyPr` `xsd:sequence` validation.
- Implemented lazy staged property completion via `rdocx_layout::engine::complete_ruby_properties`, run and paragraph lifecycle APIs (`RubyPosition`, `Paragraph::ruby_position`, `ParagraphRef::ruby_position`, `Paragraph::split_ruby_base_run`, `RunItemRef::Ruby`, `RunRef::ruby_base_run`, `Run::ruby_base_run_mut`), and document lifecycle APIs (`Document::set_ruby_properties`, `Document::insert_field_with_cached_runs`, and `REF \f` destination-context ruby completion).
- Updated layout, HTML, Markdown, EPUB, ODT, RTF, comparison, template, and Python consumers, plus all five listed HLD documents (`docs/hld/03-architecture.md`, `04-opc-and-packaging.md`, `08-rendering-spec.md`, `10-bindings-spec.md`, `14-development-backlog.md`).
- Pre-existing base failures observed at `bcf558cdd` (unrelated to F-X358 and left untouched): `rdocx-oxml` `visibility_nontext_nested_graph_growth_and_clone_have_one_owned_child_axis` (from `F-X413c` `CT_Drawing` size growth) and `rdocx-cli` `compare_ignore_flags_keep_the_original_side` / `mixed_property_sources_keep_cli_projected_destinations` (from `F-X384` `resplit_effective_eq`).
