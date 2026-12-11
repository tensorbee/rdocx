# F287 final lint and settled Word affected check

Review phase ENDED. Defects: 0. Smells: 0. Nitpicks: 0.

## Source and lint

The actual repair-tree comparison source equals `comparison.LINT-FIXED.rs`, SHA-256 `44d7f40dbfac23fde65c3720195407aeed2b70db5e0492a628669b8f33862e6c`. Against reviewed formatted `f69f9042`, the complete delta is deletion of the unused `use super::*;` inside `issue430_word_saved_interval_keeps_all_shared_reference_selection_guards`, at candidate2 `comparison.LINT-FIXED.rs:45897`. No assertion, input, statement with runtime effect or production byte changed. The preceding source microscope and twelve actual affected passes remain applicable to this import-only successor.

The actual `STRICT-LINT-RUN2/RAW-CHILD-END.json:1` records exit 0 for strict Clippy over rdocx and rdocx-cli, all targets and features, locked/offline/jobs2, with `-D warnings`. Its stderr records both selected packages checked and finished. `STRICT-LINT-RUN2/FMT.json:1` records formatting exit 0 with empty stderr. These are inspected existing receipts, not checks run by this reviewer.

## Native outputs and Word resaves

I independently parsed all eight ZIP/XML packages under `Q3193-QUALIFICATION-PREPARATION1/WORD-SETTLED-FOUR-SESSION1`. All four native input whole-file hashes equal their PREFLIGHT entries. Each native and Word-saved package has an internally consistent footnotes content-type override and relationship, no dangling internal relationship target, no `_rdocxCmp` bookmark, and no remaining insertion/deletion/move or property-change element. All retain the seller/payment document text.

| Case | Native producer | Word resave |
| --- | --- | --- |
| create-accept | One current reference 1 and normal note 1, new note | Same normal note/reference graph |
| create-reject | No reference, footnotes part, footnotes relationship or footnotes override | No normal note/reference, but Word creates a valid special-only footnotes part |
| remove-accept | No normal note/reference, existing part retains separator and continuation separator | Same normal note/reference and special-note graph |
| remove-reject | One current reference 1 and normal note 1, original note | Same normal note/reference graph |

The create-reject Word addition is exactly separator id -1 and continuationSeparator id 0. It introduces no ordinary note or reference. Its relationship and content-type override resolve correctly. The native P01 absence obligation remains satisfied by the unmodified native output, SHA `994bebae6c8c5c1d152854fe00419f3a56c0b3bdb40be5c3f01064e04db3ffbb`. Word's later save is a distinct vendor observation and does not weaken or alter the producer obligation. I found no remaining note, marker or relationship graph mismatch. See `WORD-SETTLED-FOUR-SESSION1/PREFLIGHT.json:1`, `RAW-WORD-DOCUMENT-GRAPH-COMPARISON.json:1`, and the eight named packages.

## Actual vendor applicability

`WORD-SETTLED-FOUR-SESSION1/SESSION.json:1` records Word 16.115.3 (26112915), all four opened without repair, saved, reopened and closed, with saved hashes matching the packages I inspected. This reviewer did not operate or independently re-observe the UI. The session is the coordinator's actual UI receipt.

I checked the actual Office2019 and Office2021 SDK stdout records. Each validates the four Word resaves read-only with AutoSave false and NoProcess, zero errors, no exception, actual exit 0, and unchanged before/after hashes matching these exact packages. Both stderr files are empty. See `WORD-SETTLED-FOUR-SESSION1/Office2019.stdout:1` and `Office2021.stdout:1`.

This qualifies the bounded four settled outputs and the stated vendor behavior. It does not replace broader original marker/lifetime controls or integrated sprint verification. No source, package or runtime was modified by this review.
