# F358 FULL24 ordered root microscope pass 10

Defects: 1. Smells: 0. Nitpicks: 0.

Independent affected review of the ended FULL24 Q2484/Q2487 normal source. Read HANDOVER and authenticated all94 PROJECT manifest members against SHA-256 `d41c247015493a9501d3d3d1ceb7e91b69d3bd722bdecad4972a89ce7e5e4859`. Reviewed the complete product patch, nested guard patch, added whole control, actual producer branches, selected read join, root validation, physical read helper and final publication commit. All source citations refer to the packet's immutable FINAL.text.rs. Only this review file was written during this pass.

## D1. Logical paragraph index is used as a physical Field read ordinal

The new check at `crates/rdocx-oxml/src/text.rs:112880` passes the logical paragraph Run index to `cache_read_run` together with the entire selected Field extent. That helper at `text.rs:113653` counts physical read references inside the extent and returns the ordinal match. These are different indexing domains.

A Complex Field read explicitly includes its opening marker Run: `RubyPublicationReadField::begin` calls `physical_run` at `text.rs:12622`. The ordered logical paragraph instead starts after the Separate marker at `text.rs:34105`, and its comment and construction at `text.rs:34107` onward exclude the marker shells. Consequently logical result Run zero need not be physical Field Run zero. The new `read_path_matches` check compares the result Run's logical path against the marker row selected by ordinal and refuses a valid unchanged result. Collapsed nested Fields introduce the same mismatch: `text.rs:34139` pushes a whole child Field as one logical Run, although its physical transcript may have multiple Runs. A later ordinary Run then has a logical index that is not its physical ordinal.

The requirement is genuine constructor/path/extent correspondence, not equality between those ordinals. Select the actual physical reference by the existing independently authenticated current read path within the selected Field's real extent, require uniqueness and the existing origin/header/root checks, and charge the actual reached search through the existing work loan. Do not replace or synthesize the current path or use a guessed offset for marker or child counts. Keep the old semantic Result priority and exact save/restore behavior.

The new control at `text.rs:64177` places its direct Ruby before two nested simple Fields, so it does not exercise a following ordinary Run after a collapsed child. Preserve all21 controls and add a genuine successful Complex marker case and a case with a physical Ruby or ordinary Run after a multi-Run nested child. The original revision M11 remains required.

## Other affected assessment and limits

The producer compares actual prepared paragraph and normalized-buffer Arc identities after the old normalizer succeeds. Only branches assembling the normalized buffer enable the receipt, and the existing final successful whole write commits it. The whole-raw bypass remains unavailable. No generated Root rows or graph holds are added. The consumer preserves the selected Field key/path/full extent and uses the retained constructor, current metadata, scoped attribute and raw-meaning checks. Q2487 clears both inherited operands before the local affirmative branch and restores the saved caller values. The new negative control checks actual borrowed caller DATA and restoration. Existing size-based accounting covers the enlarged pair and position, and the added reached comparisons use the current work loan.

Those source mechanisms do not close D1. All old20 bodies are preserved and one whole control is additive according to the authenticated packet. No compiler or runtime result is awarded for FULL24, and no provider, resource or final sprint acceptance is implied. Remediate separately and return for affected independent review before Root's current-source21 gate. Review phase ENDED.
