# F-X417 ready for integration

**F-ID**: F-X417
**Owner**: gemini
**Branch**: work/f-x417-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x417-gemini
**Base**: 7e81a983972405027cd7667cbee6273764e188a0
**Head**: f64c8b9de5a88ed42405c8d1ecba3115eb804fc5
**Design plan**: .claude/plans/F-X417-design.md
**Microscope**: .claude/reviews/F-X417-all-pass-2.md, 0 defects, 0 smells, 0 nitpicks
**Verify**: /verify --scoped F-X417, pass
**Hash harness**: unchanged, 49/49 hash entries match
**Test gate**: regression (`fx417_word_validation_catches_all_four_missed_rules_and_warns_undefined_style`, `fx417_pptx_validation_catches_bad_target_mode_and_undeclared_axis`, `fx417_pptx_authoring_refuses_xml10_control_characters`, `fx417_relationship_target_mode_validation_accepts_only_internal_external_or_omitted`, plus updated `rdocx`, `rdocx-cli`, `rpptx` and `rpptx-cli` validation suites, `clippy -D warnings`, `fmt --check`, `wasm32`, `prose_check.py` on F-X417 files, `sync_agent_skills.py --check`, `hash_harness.py --check`), pass

## Summary

Implemented all five F-X417 acceptance criteria (A1 to A5) across `oxml-opc`, `rdocx`, `rdocx-cli`, `rpptx`, `rpptx-cli`, and `rpptx-py`. Added `CT_ParaRPr` child-order checks, empty `w:tc` paragraph checks, document-wide duplicate bookmark and revision `w:id` validation errors (while keeping `Document::open` lenient on duplicate bookmarks), and downgraded undefined Word style ids to advisory warnings. Added shared OPC `Relationship/@TargetMode` validation (`"Internal"`, `"External"` or omitted), ChartML undeclared plot `c:axId` validation across Transitional and Strict namespaces, and XML 1.0 illegal control-character write refusal across `rpptx` and `rpptx-py` text setters without mutating state. Updated `docs/hld/04-opc-and-packaging.md` and `docs/hld/06-presentationml-model.md`, remediated Pass 1 smells and nitpick, and passed `/microscope F-X417 --working` Pass 2 with `0 defects, 0 smells, 0 nitpicks`.
