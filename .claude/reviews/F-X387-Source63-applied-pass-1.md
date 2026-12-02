# F-X387, Source63 applied implementation, pass 1

**Reviewed**: Full six-path Source62 to Source63 applied diff,1536 added and120 removed lines. Independent reviewer from the Source63 author. All citations below refer to the frozen work/f-x387-codex source unless a different artifact is named.

**Verdict**: 3 defects,0 smells,0 nitpicks.

## Evidence and contract

Read the Source63 HANDOVER first, complete FORWARD.diff, relevant complete implementation scopes and tests, constructor/pair/recorder and Native enrollment/copy mechanisms, all43 numeric units, seven staging and four finalization expressions. Read the operative COMPLETE3 observation/receipt/Native/error/work contract and both full adopted Q1875/Q1878 supplements plus their independent reports. Source62's clean incremental c24ef996 remains its own observation, not Source63 qualification.

All75 members authenticate under manifest `d21ae0caa78367b39e6233c6305123a086d403c6682ce5bc5998b5828cee3c76`. All7109 current tracked byte identities and modes match the actual worker. Exactly the declared six product paths change from Source62, with7103 unchanged. The six frozen afterimages equal actual worker bytes. The two exact ACKs precede their affected source phases. The operative sole canonical1074343-byte plan authenticates as `5cf306a9dbdf055f976e7f8261974156e8ecb3dbba8a0d7a3f127becf29c0bb5`.

## Defects

### D1, the two-role existing carrier moves its sole read receiver twice

`crates/rdocx/src/comparison.rs:49821`

The test obtains one parser_read at49808, then passes it by value to attach_input_read inside the existing `for role in [0usize,1]` loop at49811. FieldInputReadObservation has Default only and contains private mutex/state ownership. It is neither Copy nor Clone. attach_input_read consumes that value at22216. The second role therefore uses a moved value and cannot compile. This is source-backed type analysis, not an executed compiler diagnosis. Preserve both original role assertions and provide genuine same-read receiver/enrollment custody for both role captures without cloning by equality, dropping a role or adding a reparse solely to fill metadata.

### D2, successful observed read work is lost on old later error paths

`crates/rdocx/src/comparison.rs:2789`

The first wrapper read at2787 already incurs a complete receiver before the second wrapper read at2789 uses question-mark propagation. If that second substantive read returns its old Err, story_document_with_input merges the failed second receiver but the successful first receiver is simply dropped without ever merging its incurred work. The same two-read pattern exists at4490-4492. Both successful receivers are also dropped on the following old owner-correlation refusal and on later HeldRevisions errors before compare_body receives them.

A second concrete gap remains after entry to compare_body: both reads have already executed, but first-side frame.body at26403 can return its unchanged Err before edited_read is attached or merged at26430. The first side's body wrapper reconciles its own receiver, but the already incurred second side is lost. guard_source_body_at likewise performs its fallible story_content_spans at20546 before attaching or otherwise reconciling the supplied receiver at20573.

The adopted contract requires actual failed prefixes and monotone per-receiver deltas, not only the receiver whose consumer was reached successfully. Retain ownership of each actually executed read's work through every old return path, merge its incurred prefix exactly once without replacing or reordering the old error, and retain the same baseline when an enrollment survives. Directed old second-reader, correlation and first-side-capture failures must distinguish these cases from a wholly unexecuted read. No extra read, reset or successful-path invoice can supply the missing observations.

### D3, the direct-read temporary copy-map allocation is unobserved

`crates/rdocx/src/comparison.rs:12226`

Every healthy original-part enrollment allocates a one-entry Vec in the parser_span map closure. It then passes this owned copied Vec to from_read_pieces, which consumes it while allocating a distinct placement Vec at12170-12188. Only the latter vector's actual capacity growth is charged to metadata_context_storage_bytes. The original one-entry copied allocation has no capacity observation at construction or consumption, and is not contained in the separately charged size_of<Self>.

The Q1875/COMPLETE3 contract explicitly requires actual copy-map Vec growth at incidence, including temporary work. This is a real extra allocation on the ordinary main-read path, independent of a later successful retained receipt. Observe its actual capacity in the existing meaningful Native storage unit, or avoid that allocation while preserving the genuine read/part displacement map. Preserve failed-prefix accounting and do not estimate it from final placement size or charge the same vector twice. Add a directed plain/BOM main-read storage control that distinguishes the temporary and retained buffers if both remain.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checked without an additional finding

The lower identity mechanism retains actual constructor/input Arcs and raw Weak membership rather than acquiring proof from equal bytes. Safe initial-Control selections use the already running reader after the existing producer. Stages preserve Weak-free timing before old source handoffs, and enrolls validate the actual binding/source identity after the old Results. Completion and failed metadata remain separate from product Results. The retained endpoint reuses the substantive recorder and checks ready read, completed constructor, actual source Weak, real slot and input membership before building a receipt.

All43 numeric fields have explicit checked delta subtraction/addition in Native. The same per-enrollment baseline prevents repeated complete root bills. Lower recorder incidence covers actual candidate scans, layout cloning, control matching, temporary structures and descriptor payload as distinct units. The direct-read temporary Vec in D3 is a specific uncovered Native allocation, not a claim that every named lower field needs a nonzero producer on every case.

The actual main lookup is replaced by its shared sibling rather than supplemented by another getter. The hash slot begins empty for main input and accepts only a supplied old qualified hash on the exact part Arc, with sticky mismatch and losing-set comparison. DocumentModel clone, kept same-part selection, hinted absence and scoped absence do not fabricate a new observation. No actual F405 contextual endpoint is invented.

The fifth child descriptor is produced from the same successful insertion-only event. The physical fourth result retains its independent meaning. The whole-child join binds the actual occurrence part/projection and same enrollment, carries ordered Input occurrences, validates generated intervals separately, and preserves original control/path/opening ownership. It does not create a physical recipe by treating a namespace-closed parent as identity. Old prepare_producer, field_metadata_origin and control_physical_proof remain unchanged. Generated-inner-opening support remains conservatively absent as adopted.

The five new existing-module tests contain substantive same-read/raw identity, foreign/COW, simple/complex/shared publisher, work-decline, lazy-hash/delta and whole-child/subrange assertions. They are uncompiled and unrun. Existing assertion lines are retained. D1 prevents present all-target type qualification and is not a semantic RED. The report does not infer runtime success from the source census.

## Remaining qualification

Remediate these findings in a separate source epoch and review the affected result independently. Then obtain actual compiler and directed runtime outcomes under a new Root grant. Genuine F405 same-parent provider composition, full44-cell/Q195 qualification, complete feature microscope, LOCAL, HLD/API/client/SemVer and all final gates remain due. No compiler, formatter, runtime, controller, process query, target or held-worktree operation was performed. Only this review report was written. END.
