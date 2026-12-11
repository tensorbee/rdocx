# F-X358 Source24 contract pass 12

Defects: 0. Smells: 0. Nitpicks: 0.

Independent review of proposed revision4.8 only. The reviewer did not author this proposal and did not independently review its own earlier crop proposal in this pass. No implementation, compiler, runtime, target or source-grant claim is made.

## Reviewed identity

The complete revision4.8 section at `.claude/plans/F-X358-design.md:9944` through line10042 is 6586 bytes, SHA-256 `f07900829c76f41c9b8ceff32a86000826eae3fd581b6acc4c4237a1bbb032c4`. The supplied whole-plan epoch was1816576B `1dfb2a4b7d946307cf7d7c86d80a51c87d38a94eb08525529b4b80c59365dcb4`. During this review Root appended only the separate crop adoption. The current complete plan is1817548B `2b8e92e99a8a74628c22d1188ed56e10eda02f37ebfef9b58bd7c6779a01a821`. Root confirmed revision4.8's reviewed section remained byte-exact and proposed. This review is bound to that explicit section hash, not a claim of independent approval for the entire plan.

Read the complete author's PRIOR-SOURCE-WORK-READINESS/HANDOVER.md and READ-PINS. Their later read identities are historical and were not treated as stable live source. Concrete source assessment used the authenticated immutable INTERFACE-CHECKPOINT5 images under `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT5/SOURCE/`. All source citations below refer to that prefix followed by the repository-relative path. Its25-member array manifest is `f63c4f76dc220a652df912393eacc43fe7c52a6e590e1f7080b8fe0643c73e07`.

## Findings

### Defects

0.

### Smells

0.

### Nitpicks

0.

## Assessment of the selected contract

The six-vector census is concrete. WordSourceMap has pieces, word_events, publication, publication_windows, publication_owned and ordinary_owned plus scalar length at `crates/rdocx-oxml/src/document.rs:324`. WordSourcePiece/WordOriginalRange own only numeric data at `crates/rdocx-oxml/src/document.rs:571`. TemplateWordEvent and its origin are numeric at `crates/rdocx-oxml/src/text.rs:4706` and `crates/rdocx-oxml/src/text.rs:4473`. The actual copied publication/window entries each own one Weak collector at `crates/rdocx-oxml/src/document.rs:684` and `crates/rdocx-oxml/src/document.rs:702`. Accordingly, initialized length times actual element size and actual completed destination capacity times that size are distinct truthful units. Counting Weak copies separately does not imply an additional backing allocation. Source spare capacity and shared collector payload are explicitly excluded.

The proposal selects two genuine required copy operations, the pre-writer old-entry snapshot and an actually copied retained-source forwarding map. A moved map is not another clone. Keeping one owner-local substantive clone/account implementation in document.rs leaves ordinary derived Clone unchanged and avoids an accounting replay. The private payload and handle units remain distinct from the property snapshot counters. Actual retained holder/path/row allocation and per-vector/element visits are also required, so the contract does not silently count only the six Vec backings while omitting its new container storage.

Actual source_map validation upgrades the selected entry's Weak and checks the held Field source Arc before map.clone at `crates/rdocx-oxml/src/text.rs:4039`. The related original-facts lookup also upgrades the source Weak and actually clones optional original facts at `crates/rdocx-oxml/src/text.rs:4098`. Thus a successful upgrade creates real temporary strong ownership even when a later identity predicate fails. Revision4.8 explicitly requires that copy to count, while an unsuccessful upgrade counts no created strong handle. Its catch-all executing-seat obligation covers additional actual handle operations in the selected paths without pretending that this finite source census proves the later implementation has no others.

Retaining the genuine OriginalFieldFacts Arc protects the actual allocation against registry replacement. Borrowing the already held prior Field.source Arc avoids introducing an unnecessary witness copy. Neither facts pointer equality without a live hold nor equal XML can replace these facts. Existing register_forwarded consumes a genuine map/facts handback at `crates/rdocx-oxml/src/text.rs:4150`, which supports the contract's separate move-versus-copy distinction. New source, positively admitted model absence and Some(empty) remain separate from a missing required origin. The proposal preserves those dispositions and old source/role/map/fact predicates rather than adding an unconditional registry requirement.

RubyPublicationWork's existing checked add and merge are substantive seats at `crates/rdocx-oxml/src/text.rs:6385` and `crates/rdocx-oxml/src/text.rs:6403`. Requiring all three new units at every actual merge/reset/carry seat, retaining sticky invalid and merging reached child/reader work before the already approved late refusal closes the proposed work transport. It does not permit overflow to skip old operations or replace an earlier writer/parser/resource error. None performs no new selected snapshot clone, upgrade or measuring walk. Ordinary existing source queries retain their own prior behavior.

The five prospective test groups discriminate actual six-vector storage and Weak copies, genuine retained facts and forwarding move/copy, no-source/None zero additional work, later old-error and replaced/expired/role-mismatch custody, and each new unit's overflow/merge behavior. Destination capacities and typed sizes are the oracle, not guessed numeric constants or source capacity. The genuine-origin prerequisite prevents a synthetic equal-byte map from satisfying the positive. The tests remain an implementation and execution obligation. No deterministic allocator-failure coverage is claimed.

## Limits

The selected operation-specific clone helper, new counters and complete retained-source snapshot/forwarding implementation were not claimed implemented by the readiness report. This pass approves the bounded contract, not hypothetical code. It gives no compile result, executed test credit, complete Source24 approval, source permission, resource acceptance or final sprint gate credit. Full applied review must check exact executing seats, allocation/handle counts and all real merges on the coherent implementation.

Only this review file was written. END.
