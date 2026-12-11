# F-X358 Q650 range-slice source pass 2

Independent affected source assessment. Review END.

Defects: 0. Smells: 0. Nitpicks: 0.

The reviewer assessed the original Q645/Q647 source but authored neither that implementation nor this correction. This pass covers only the two expression replacements and preservation of the prior assessment. It is not a new full source confirmation or a runtime review.

## Exact amendment and authentication

Authenticated all 19 direct ordinary correction members. Packet `.claude/scratch/F-X358-b3-lower-q650-range-slice-source-20261123` has manifest SHA-256 `69b8681772321ea9548459a5f8798668cf18e9e03949ae0ae0c224401bde207b`, HND SHA-256 `ad754f7febc45078d545c7d95d496ac0685ed3558593698285e1fa273c7964f5` and source-proof SHA-256 `2ea5cd226dfbe24fe4725fe8673f38714b914ee0d94f56f174bb6ca01dd5445d`.

The two full before images equal the corresponding immutable original diagnostic/fixed text files. Independently applied the four literal edits at their recorded decoded Unicode positions and reversed them to the entire before images. Each expression occurs once per phase, line count is unchanged and each file grows exactly 44 encoded bytes. Four complete diffs agree with this bounded change. No additional statement, formatting, lint suppression, collected indices, allocation or endpoint change is introduced, matching `SOURCE-PROOF.md:19`.

## Borrow and semantic equivalence

At diagnostic/text.rs:35984 and fixed/text.rs:35987, the selected argument changes from &[start..end] to std::slice::from_ref(&(start..end)). At diagnostic/text.rs:36093 and fixed/text.rs:36098, it changes from &[raw_cursor..end] to std::slice::from_ref(&(raw_cursor..end)). Each remains a one-element slice containing the same Range<usize>, not a sequence of individual indices.

DirectRubyOutputBatch::selected at fixed/text.rs:3779 accepts a borrowed Range slice and returns owned Option<Self>. Its translated positions and registrations retain no borrow of that supplied temporary. The new temporary Range lives through the immediate selected call, including the second call's synchronous closure. No returned batch, observer, mapped transport, input/output receipt or caller lease borrows it. std::slice::from_ref itself allocates nothing. Existing selected-buffer allocation and O(rows times pieces) inspection remain unchanged. This supports the exact lifetime/cost explanation at `SOURCE-PROOF.md:25` and `SOURCE-PROOF.md:27`.

The first expression remains after the same actual append/map work. The second remains after the same old map.slice and before the same source-record producer/copy. Short-circuit evaluation, selected-count update, Root/row clipping, refusal, Result priority and ownership acknowledgement do not move. No source or occurrence authority follows from the spelling change.

## Preserved source and pending execution

The complete 1047968-byte text test-module suffix has the same SHA-256 `d838d52ce5a9dc3402c29da28780164fb9cac9a3893fa08f3d36a7828cfe4270` in both before/after phases. All fixtures, assertions, original 28 common controls and four new controls remain exact. Original 1165 obligations and 1197 source attributes remain applicable, not a compiled catalogue. The other eleven image references per phase authenticate as their exact original source. These checks support `SOURCE-PROOF.md:33`.

The original three acknowledgement substitutions still reconstruct the complete diagnostic text from fixed text exactly. No diagnostic producer or test change is added. Both complete twelve-image apply maps authenticate. Both virtual rosters retain the same 5567 metadata and 220 compiler keys, with only text changed from the corresponding original phase. Other 219 compiler rows, 5566 metadata rows, signed Source160 engine and inherited 208 outside-source proof remain equal. No actual-tree or new content-inspection claim is inferred, consistent with `SOURCE-PROOF.md:35`.

The original source pass1 assessment remains applicable except for these two now-assessed expressions. Root's original run9 check0/strict101 history is retained authority. Corrected check/strict/LIB, saved artifact, own catalogue and all diagnostic/fixed bodies remain unperformed for this source. No corrected lint success, executable196 or semantic result is inferred. Actual new source/premise failure must retain its first frontier.

Only this assigned review file was written. No source was fixed/applied, and no actual tree, Cargo, parser/formatter, target, binary, Native, controller/process record, held/stopped path, canonical/status or remote operation occurred. No funding/provider, full B3, formal or final acceptance is supplied. Return to Root.
