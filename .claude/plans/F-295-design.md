# F-295, Comparison output as complete revisions

**Status**: completed
**Sprint**: S99
**Size**: L
**Depends on**: F-234, F-235, F-291 through F-293

## Problem

`comparison.rs` already stages every supported story, checks physical custody and exposes strict `compare_with_options` and separate `compare_best_effort`. Some changes currently fall back to whole replacement, a diagnostic or refusal, and comments have a dedicated comparison replay payload. This story composes the approved revision and comment providers through the existing comparison routes.

## Spec reference

- HLD03, Comparison source and analysis ownership. HLD08, Word revision views. HLD12, External Word redline qualification. HLD14, F-295.
- [Word Application.CompareDocuments options](https://learn.microsoft.com/en-us/office/vba/api/word.application.comparedocuments).

## Approach

Keep `Document::compare(&mut self, edited: &Document, author: &str, timestamp: &str) -> Result<Vec<ComparisonDiagnostic>>`, `compare_with_options(&mut self, edited: &Document, author: &str, timestamp: &str, options: &ComparisonOptions) -> Result<Vec<ComparisonDiagnostic>>`, and the existing best-effort signature. Keep the existing Python `Document.compare` and CLI `rdocx compare` options. Stage both accepted projections as required by the existing route and reuse F-291/F-292 writers and F-293 comment custody wherever a native revision is representable. The existing ignored formatting, fields, comments, stories and granularity behavior continues to control each route. Word parity compares revision kind, owner, paired payload and both resolved views. Byte-for-byte equivalence to Word package serialization is outside the story gate.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Content and property diff | Strict and best-effort Rust and Python comparison, CLI, tracked revision list | Original physical snapshots own source facts. F-291/F-292 emit owned revision output. | Compare, stage, save, reopen, accept and reject |
| Related-story graph | Table/control/field/drawing aligners, note relationship adapters, F-293 comment plans | Preserve physical owner and graph identity. Existing options determine ignored areas before scheduling changes. | Pending namespace and relationship checks, both projections and unrelated bytes |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Source-built local witnesses and exact Word acceptance evidence are planned.

Word 16.115.3 build 26112915 compared an independent synthetic pair at word granularity into a new document, with formatting, moves, tables, fields, comments and related stories enabled. Input SHA-256 values are `5df8a7c6f58beb8074bc5264fab798d5a084ecda10dcbfb492b610ef3d6776e7` and `a0074c6eae4e2efb54132a3d66af158c8149c6530025049a88b32bc852af406d`. Word emitted a run property revision, one linked move name with paragraph-mark and run revisions, and structural insertion of the added table row. The move destination range ended in the following table cell. Output SHA-256 `d91ab836a7a086361baf868283817ef486b7f1a0d409fb2b88f4d218e03d234c`. Its separate acceptance and rejection copies matched their respective input for paragraph order, text, bold run content and table row/cell text, with no pending markers. Output SHA-256 `d7446edc2be59752114323c49f197abe5201bc7721a5b7b49b1fdb9f9de76120` and `33e4907d9c6fb730e4b7c3bfa804dc2f5bec3258c13ff9584471922df6bcab37`. Library-authored output, separate related-story controls and option comparisons remain due.

A second pinned native pair changes a header, footer, footnote, endnote, merge field, comment and content control. Input SHA-256 values are `8a4a39e5b5a7fa5a05d9a02f2e9832f88b6945360311579b87f72e9102eb262a` and `74b78e28d4b7a196e87358d8c165aaa2fbacbc2db79bd4e8cf0ddda702ed47e5`. Word emitted deletion and insertion revisions in each related story and paired full field instruction/cache changes in the body. It retained both comment definitions with nested body anchors and placed the old control text under deletion alongside the edited inline control in a paragraph. Output SHA-256 `feb49da75e38d5c51d1d2972fa5a66d0e612a1616a6e303f8d1bd4d643cf296a`. View resolution and the related-story and option gates still need to qualify the library output.

Word Accept All matched the edited visible text and all compared header, footer, footnote and endnote contents, with no tracked markers remaining. It kept both comment definitions and represented the original block control as an inline control in a paragraph. The merge field used complex field runs with the edited instruction. Native accepted SHA-256 `b996ea71d1c9338f5ad2b29b9e6415601d16738f3424e7a5f8d8670440e97458`.

Word Reject All restored the original header, footer, footnote, endnote and merge field instruction. It retained both comment definitions and left the original control text beside the edited inline control in the same paragraph. No tracked markers remained. Native rejected SHA-256 `24ca47c017618ed97483bc349b4965a4027bbdd4df8005bbd9ed85f8fa33865c`. The library's two resolved views still require qualification against the comparison contract.

An installed control from integrated F-291 compared two otherwise identical tables. The edited table disallowed the first row from breaking across pages and set the final cell to bottom alignment. Original and edited SHA-256 values are `f264071d18afdb0dce75b24498930a08df544a632cba91361bb7cb2c662d92cc` and `35e292aa3eab4981b0cf2cfb9c6fa412db64cff1ceae42a588f07c6882a08dcb`. Comparison reported two row and cell formatting diagnostics, emitted no revisions and kept the original properties in the accepted view. Compared package SHA-256 `78d445900f9177a4bdb22bf806f66b2868565fb3843440e62cb83c4b1f315977`. This control identifies an A295-1 discriminator. The mixed native pair already exercises existing run property and paragraph move output and remains a compatibility control.

Word Compare ran the same table pair at word granularity, with formatting, tables, moves, fields and comments enabled. The output kept the no-split row and bottom cell alignment and carried table, grid, row table-property exception, and cell property history. SHA-256 `9c83891a93e41526e1a354f6ff85f56bb144c66e6eea806bfae7182163863c0e`. Open XML SDK 3.0.1 found no errors for Office 2019 or 2021. The pending Word result provides a native structural control for A295-1.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| Structural and property deltas | Supported property-only edits produce the corresponding property revision. A source-proven move emits a paired change. Ambiguous candidate alignment keeps existing conservative interpretation or documented refusal. Validate both outputs before publish and retain byte custody for unchanged opaque owners. | Existing comparison.rs and Word CompareDocuments pinned options | `s99_compare_emits_property_and_paired_move_revisions` |
| Related owners and options | Cover tables, controls, fields, notes, drawings, comments and related stories with typed anchors and relationship graphs. Keep default strict and explicit best-effort behavior and all public argument defaults. Refusal leaves inputs and diagnostic request state unchanged. | Existing ComparisonOptions and scope providers | `s99_compare_related_stories_restore_both_source_graphs` |

## Dependency readiness

F-234 and F-235 are done. The canonical sprint records completed local provider checkpoints for F-291, F-292 and F-293. F-295 uses the committed provider interfaces and ordinary Word document comparison cases. Exclude security-specific tests and retain the existing stop rule. Issues #430 and #453 retain their approved S113 original-file acceptance under F-X424 and F-X426. Their existing reduced controls may guard compatibility without discharging the outstanding reporter evidence.

## Related issue intake

No open PR or issue is assigned to S99. [Issue #430](https://github.com/tensorbee/rdocx/issues/430), body SHA-256 `ff8ca2ab095034a393439958727c4442de821bf361bb398518e38d91f4fa2152`, has reduced note-insertion and deletion controls relevant to A295-2. [Issue #453](https://github.com/tensorbee/rdocx/issues/453), body SHA-256 `59463b80115a4ceb69eb16cf8fdf81a6f9347b6accf8d3daf4f3443d0f42c538`, has reduced table-cell, hyperlink and bookmark controls relevant to A295-2 and A295-3. Both original-evidence obligations remain scheduled in S113.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A295-1 | Same-text property edits, moved paragraphs and table structural mutations | Exact modeled change kind and related owner, paired moves, both resolved views agree with source semantics | Rust, Python, CLI and Word | s99_compare_emits_property_and_paired_move_revisions | Pinned Word CompareDocuments matching options |
| A295-2 | Changed nested controls, fields, footnotes, endnotes, drawings and comment threads across related parts | Accept recovers edited story graph and reject recovers original story graph, and the pending package validates | Comparison publishers, resolution and reopen | s99_compare_related_stories_restore_both_source_graphs | Word-native comparison and both resolved view checks |
| A295-3 | Ignore options, same visually equal inputs with different ownership, and invalid unsupported source | Correct existing policy, current immutable inputs, atomic refusal and retained unchanged source bytes | Strict and best effort, Python and CLI | s99_compare_preserves_ignore_and_source_authority_contracts | Word supported cases and prior exact regressions |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Same-text property edits, moved paragraphs and table structural mutations | Exact modeled change kind and related owner, paired moves, both resolved views agree with source semantics | Treating identical text as a no-op when properties or owner positions differ. |
| C2 | Changed nested controls, fields, footnotes, endnotes, drawings and comment threads across related parts | Accept recovers edited story graph and reject recovers original story graph, and the pending package validates | Restoring visible text while losing a note relationship, field instruction or comment custody graph. |
| C3 | Ignore options, same visually equal inputs with different ownership, and invalid unsupported source | Correct existing policy, current immutable inputs, atomic refusal and retained unchanged source bytes | Running authoring before ignore-policy and source-authority checks. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_compare_emits_property_and_paired_move_revisions --exact` | Exact modeled change kind and related owner, paired moves, both resolved views agree with source semantics |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_compare_related_stories_restore_both_source_graphs --exact` | Accept recovers edited story graph and reject recovers original story graph, and the pending package validates |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_compare_preserves_ignore_and_source_authority_contracts --exact` | Correct existing policy, current immutable inputs, atomic refusal and retained unchanged source bytes |
| Final sprint | differential | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **differential**. Word 16.115.3 build 26112915. Create independent native Word captures, retain input and output SHA-256, native build and operation settings, and inspect initial and resolved state. These captures are pending. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md` for the integrator to reconcile the capability row before recording delivery status.
- `docs/hld/03-architecture.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

- Public API, PyO3 and XML creation or relocation. Run installed runtime and typing, both WASM target checks, and workspace publication dry run with archive size assertions. Check qualified XML order, unchanged opaque subtree bytes and existing parent/owner refusals.
- External oracle, shared semantics and scope. Capture the pinned native controls, compare the accepted and original observations across named consumers, and check valid and invalid related-story ownership before and after authoring.

## Hash harness

Expect all existing deterministic harness entries to remain unchanged. Record intentional effects only if an existing fixture exercises the revised behavior and the exact difference is reviewed before recording a baseline.

## Implementation checklist

- [x] Reconcile the approved signatures, supported XML owners, and provider boundaries against the integrated Base.
- [x] Run the named local RED/GREEN regressions across native and installed Python callers where exposed.
- [x] Update the listed HLD sections, pass scoped verification and obtain independent microscope review.
- [ ] Retain the individual final acceptance evidence and verify the integrated sprint.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|----|--------------------------|-----------------------------|--------------------------|
| Q-S99-03 | F-293 A293-2, F-295 A295-1/A295-3, F-296 A296-1 to A296-3 | Recommend an explicit reusable collaboration context passed per operation, retaining existing explicit and undated APIs. A document-wide opt-in default would reduce call-site arguments but adds persistent runtime state and needs precedence rules and clone/reopen lifetime decisions. | Answered by the user in the S99 consolidated design round: pass a reusable caller-owned context per operation. |
