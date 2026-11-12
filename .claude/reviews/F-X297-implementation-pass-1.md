# F-X297 implementation microscope, pass 1, incomplete handover

Independent reviewer: cell_picture_review. Implementation author: f296_independent_microscope.

**Status: incomplete, no verdict.** Review was stopped at Root's explicit user-directed transition to Claude Code. No defect, smell or nitpick has been established in the examined portion. This is not a zero-finding completed microscope, implementation approval, source qualification or execution permission. The remaining work below must be completed before a whole-feature verdict.

## Exact reviewed state

Worker: `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x297-codex`, branch `work/f-x297-codex`, immutable claim Base and reviewed HEAD `44d5c373ff1b2d1a4db605055349be20a6aaa6fb`.

The actual working diff comprises 14 Rust paths and four HLD paths, 1855 insertions and 671 deletions. No product file, module, feature or public API was added. The approved plan hash read for this review is `63ff2945b2821002a9ff3d43483334267b36ba29e85bf29d3cc5a1504f1bcb6f`.

Authenticated source packets:

- `/private/tmp/s961-f297-production-implementation-1/MANIFEST.json`, SHA-256 `ee0c0a16b8cd315da5960667b4976c000486478bdb03e19af5d8e1988b208392`. All 61 declared members and 150 external source pins were checked. Its source map is `b042fb379fc0ab130a76ccbdf242140f2a70d9216047ec2986f37cc0c06ec49c`.
- `/private/tmp/s961-f297-hld-completion-1/MANIFEST.json`, SHA-256 `d4533b2fbd98c2f2f290c5f4cfdb2e8d94a073928f924e88a25f968d84982b77`. All 18 declared members were checked. The actual current 4636-member worker map is `a446be5cbbeb850f18d1dbd656c48b99d3782ace3fe9ce2af9322960b18af6bb`. The 14 Rust paths remain byte-identical to the parent implementation packet. HLD03/04/10/12 are actual adopted successor changes, rather than the parent's still-pending HLD draft.

The canonical microscope command, approved plan, progress, packet handoffs/reports, full four-file HLD delta and substantial implementation diffs were read. No review process compiled, formatted, imported, executed or changed product code. Root separately notified an iteration CHECK in session 93120. No result of that process was received or incorporated before this checkpoint.

## Examined implementation boundaries

### Four same-operation metadata receipts

The four concrete slots and `saves_as` invocation ownership were examined in `crates/rdocx/src/document.rs`, including source allocation plus exact lookup spelling, successful complete parse storage, miss clearing, missing/failed parse nonretention, and the full current-model comparison. The custom writer-before-read order and separate disabled debug reference were examined in the diff. The receipt does not establish model equality or writer success merely from source identity.

The receipt miss/current-model and custom NaN control definitions were examined in part. Their intended distinctions include cold versus hit, equal bytes in another Arc, changed spelling on the same Arc, absent source, malformed source replay and changed current model. These are source definitions, not observed outcomes.

### Owned declined cell table

The substantive retaining helper in `crates/rdocx-py/src/document.rs:11762` through its return disposition was read. The candidate and boxed block occupy exclusive Option slots. The implementation returns the computed table by move on an old false result and propagates errors without callback replay. The successful branch retains the old native-table clone and staging/publication sequence.

The actual private consumer in `crates/rdocx-py/src/table.rs:2074` was read with its five callers at lines 2735, 2751, 2779, 2797 and 2823. The reuse gate requires the actual direct body slot, no Related owner and the same validated row/cell. The fallback first installs the returned table at line 2125 and then invokes the existing mutable `TableLocation::edit` access. `TableLocation` Body and Related read/edit/native-refresh behavior was examined at lines 59 through 140. The existing native direct candidate, resource validation, `commit_direct_body_table` and `content_index_of_table` were also read.

This examination has not yet independently completed the promised 24-disposition phase-by-phase crosswalk or all error/held/control evidence.

### Separate ordinary Body lookup-key policy

The new converter at `crates/rdocx-py/src/document.rs:5195` and its use after completed physical joins in `word_piece_owner_addresses` and `word_owner_addresses` were read. Successful body paragraph projection values are converted in `WordIndexProjections::of` at line 5392. Non-Body values, standalone cell stories, sections and numeric slots remain distinct in the examined code. Raw FormSources are captured before conversion in the full inventory producer.

The reviewed consumers include indexed paragraph/table/cell lookup around lines 10522 through 10631 and current owner refresh around lines 11067 through 11173. ParagraphLocation and TableLocation Native/read/edit boundaries refresh actual physical story identity. Paragraph text publication, cell text publication, and held table/cell route construction were traced in part. The new body-key history control was read, including direct fact mutation, reset/property publication, additions, reopening and actual physical standalone-cell comparison.

The complete consumer audit is not finished. No conclusion is made that every internal key stays out of every strict Native/end-selector boundary. No public Native fingerprint or mandatory comparator change was approved by this review. The existing debug checks that set aside fingerprints are not accepted as substitutes for the new literal exact-value controls.

## Required remaining review work

1. Finish the complete caller audit from `COMPLETE_CALLER_CLOSURE.json` and actual code. The packet records 196 baseline staging expressions and 202 current expressions, including six new cfgtest sites. The report and sample entries were read, but every expression and each of the 11 mechanically changed Native files still needs independent confirmation against the isolated None-plumbing patch. Confirm all nonparticipants and the independent debug reference use None.
2. Finish the four parser/writer source proof, especially commentsExtended relationship admission and custom-properties unconditional serialization before receipt access. Independently inspect the actual pinned custom-properties writer and locked quick-xml 0.41.0 Vec sink implementation rather than relying on the packet's static infallibility argument.
3. Complete all 24 owned-return false/error phase comparisons, all five fixed-property control bodies, Related/membership mismatch and first-refusal controls, carry/reset behavior, and exact comparison with the unchanged checked reference. Establish the full clone/commit/access/invalidation work contract from actual call sites.
4. Finish the Body-key producer/consumer roster, public physical/end-selector exposure checks and all original source/private/Field constraints. Complete the literal exact-value and changed-context control audit, including output/error/lifetime contracts beyond the already examined histories.
5. Read the actual six predecessor RED child receipts/assertions and three retained positive-control assertions and source applicability in full. External files were authenticated, but hash authentication and aggregate packet statements do not establish the semantic/error/work predicates. In particular distinguish the real six semantic-ready work REDs from earlier setup, ABI3 and clone-unit fixture failures.
6. Finish acceptance and six-aspect assessment over the complete new GREEN cohort and all original references. The current request names ten controls, eight LOCAL plus two key/amendment controls. These were unexecuted and uncompiled when assigned. Do not infer GREEN, type correctness, public parity or provider completion from this checkpoint.

## Preserved limits

No completed verdict exists for correctness, contract, panics, OOXML, tests or structure. There are no established findings to hand over, and no assertion that the remaining categories are clean.

All original F286 28-fingerprint and 302-byte failures, literal mandatory comparison, omission/equivalence, history/calibration and RSS gates remain intact and unqualified. This review does not complete F297's genuine LOCAL provider gate or unblock F298. Final public, numerical, hash, native, typing, CLI, WASM, package, font and memory obligations remain due under the approved contracts. The separately intentional Body-key behavior requires its own labelled reviewed behavioral change and cannot be described as performance-only.

The implementing worker and both packets remain frozen. This pass performs no remediation. Root receives the write-free handover after this private checkpoint is written.
