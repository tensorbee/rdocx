# F408 Q2559 four NoteProperties callers, affected pass1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent review of the ended different-author four-call delta. All142 PROJECT manifest members authenticated. Full forward/inverse independently recompute exactly from the complete before/after images. Only this review file was written, with no worker, runtime, source, scratch, state or target action.

The actual footnote_pr and endnote_pr receivers are Option<Box<CT_NoteProperties>> at `.claude/scratch/F-X408-WIP13-Q2559-NOTE-CALLERS-20261205/AFTER.document.rs:11046` and `:11048`. Their four calls resolve to the unchanged CT_NoteProperties helper at `:16897`, which accepts qualified_name: (&str, Option<&str>) and unpacks that pair at `:16906`. This confirms the corrected caller family rather than the earlier unrelated-helper classification.

The four argument lists at frozen Document `:15726`, `:15735`, `:15779` and `:15788` now pair the original footnote/endnote spelling with the same actual_publication_prefix. That prefix is an existing Copy Option<&str> computed at `:15580`. No allocation, fallible expression, observer operation or mutable loan is moved into the tuple. Writer, role, selected original context, emission and Styles operands retain their values and order. Source/publication branches, surrounding observer boundaries, raw-position ordering and question-mark Result propagation remain unchanged. The old trailing scalar argument is removed exactly once at each call. No Source policy, namespace rule, public API or helper implementation changes.

The complete suffix from impl CT_NoteProperties through the end of Document independently compares byte-exact before/after, including its helper and complete inline test module. Other8248 tracked paths/modes remain exact, with unchanged config30/HLD5/index/plan and authenticated progress. The current32 applicable case bodies retain their assertions. See `PRESERVATION.json:1` and the full authenticated source maps in the same packet.

This is a mechanical signature repair, not a new runtime pass. Actual29406/f4552f FMT0/Clippy101 and its four E0061 diagnostics remain preserved. Corrected WIP13 is uncompiled/unrun and requires the actual strict scoped gate. Existing semantic evidence retains source applicability without replaying32 cases solely for these argument migrations. No feature/provider/resource/final acceptance is inferred. Review ENDED.
