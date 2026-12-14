# F-X394, all aspects, pass 1

**Reviewed** `work/f-x394-codex` at `ac46bd2737408285248ece78968aaea4f5b0c20b`. Exact `git diff --binary --full-index` SHA-256 `3e47828429d6b8509aab9747509c9cc8ca6fc2e3a65a38d10c1af2fd0aa04385`. The working diff changes 31 files with 17,955 additions and 6,691 deletions. The approved plan SHA-256 is `956666fc471ef3ae5d42325caa79b24548ede19b1a4acc681f8148005290d752`.

**Verdict** 5 defects, 1 smell, 0 nitpicks. Lower findings were independently reviewed in `/private/tmp/s962-f394-lower-microscope.xVZaLfQu/.claude/reviews/F-X394-lower-pass-1.md`, SHA-256 `9a78a3ab71a36e476049fefd711cd4543d83dff54aa85099ff404153b0203639`, and are included once in these counts.

## Defects

### D1. The approved opening-validation contract differs from the actual producer

`.claude/plans/F-X394-design.md:3622`, `.claude/plans/F-X394-design.md:3969`, `.claude/plans/F-X394-design.md:4028`, `crates/rdocx/src/document.rs:41573`, `crates/rdocx/src/document.rs:53541`, `crates/rdocx-py/src/document.rs:14128`.

The plan names the new `validate_opening_story_owners` endpoint and one original snapshot followed by ordered paragraph reads. Both candidate consumers use the existing `validate_open_document_stories`. It reads related snapshots separately and keeps the current clean-main shortcut. That implementation was already on Base at Native `document.rs:50977`. Primary and reference use the same actual producer, which preserves the existing binding behavior. Record a narrow approved contract correction that names this producer and its reached branch schedule, and align the maintained API and HLD census with it. Adding a duplicate public opening route would not resolve which work governs the comparison.

### D2. The published Rust interface census omits additions the implementation actually uses

`.claude/plans/F-X394-design.md:178`, `.claude/plans/F-X394-design.md:3811`, `.claude/plans/F-X394-design.md:4028`, `.claude/plans/F-X394-design.md:4030`, `crates/rdocx/src/document.rs:10439`, `crates/rdocx/src/document.rs:14844`, `crates/rdocx/src/document.rs:25149`, `crates/rdocx-oxml/src/document.rs:23518`, `crates/rdocx-oxml/src/document.rs:23768`, `crates/rdocx-oxml/src/document.rs:24932`, `docs/hld/10-bindings-spec.md:6628`.

The two Native work-window functions were crate-private unit-test APIs on Base. The working diff makes both ordinary-debug public and doc hidden. Together with the three selected Native functions, five function exposures change. The plan requires both windows but its API and SemVer tally, repeated in HLD, only names three functions. The shipping lexical and namespace custody also adds a doc-hidden Lower `NamespacePartitionChild` trait and generic typed frame and retained-part interfaces across the Lower and Native boundary. Two Lower test implementations are real users of the trait. The late lexical-preservation plan records behavioral probes, while the governing API and structure directions leave this interface unselected. Reconcile the exact approved boundary, HLD, client and SemVer scope with actual product calls. The scratch `official-lower-shipping-api.tsv:13` also assigns unrelated `physical_position` coordinates or signatures to the different public declarations. Use the actual definitions for review. The reached debug external client covers both Native windows, the lower pause and all nine typed requests. It supplies no release absence check or direct Lower write-mode and new custody-interface union.

### D3. Retained correction can return a model whose raw property carrier differs from its saved bytes

`crates/rdocx-oxml/src/run_properties.rs:685`, `crates/rdocx-oxml/src/run_properties.rs:813`, `crates/rdocx-oxml/src/run_properties.rs:1473`, `crates/rdocx-oxml/src/run_properties.rs:3831`, `crates/rdocx-oxml/src/text.rs:44104`, `crates/rdocx-oxml/src/document.rs:8607`, `crates/rdocx-oxml/src/document.rs:34680`, `crates/rdocx/src/document.rs:25699`, `.claude/plans/F-X394-design.md:4535`.

An authored bold zero with a retained foreign attribute, for example `<w:b xmlns:x="urn:kept" x:flag="kept" w:val="0"/>`, can carry the typed zero mark and a raw property carrier at the same time. The writer emits canonical `false` while retaining the foreign attribute, as checked by the existing writer test at Lower `document.rs:37223`. The Lower retained setter reads that canonical spelling into the returned document and independently owned raw carrier. Its correction then changes the output token to `0` and updates namespace ranges, leaving the already read model unchanged. A fresh read of the corrected package copies `0` into the raw carrier and `CT_RPr` compares that byte-owned state. This is a source-derived counterexample to the Lower retained setter's model and package custody. Exercise the actual same-allocation retained setter with a marked carrier, compare the returned model against an independent reread, and retain the admitted foreign attributes and exact output. The current retained-reader tests exercise plain marks, and the existing foreign-attribute test stops at writer output. Review the Native rebuilt correction at `crates/rdocx/src/document.rs:25420` for the same model/publication distinction.

### D4. The changed-crate strict lint gate fails in Lower

`crates/rdocx-oxml/src/document.rs:23219`, `crates/rdocx-oxml/src/document.rs:25084`, `crates/rdocx-oxml/src/document.rs:34195`, `crates/rdocx-oxml/src/document.rs:34720`, `crates/rdocx-oxml/src/document.rs:34859`, `crates/rdocx-oxml/src/document.rs:35306`, `crates/rdocx-oxml/src/document.rs:35314`, `crates/rdocx-oxml/src/document.rs:35957`, `crates/rdocx-oxml/src/numbering.rs:1833`, `crates/rdocx-oxml/src/paragraph_properties.rs:1250`, `crates/rdocx-oxml/src/paragraph_properties.rs:2415`, `crates/rdocx-oxml/src/text.rs:12229`, `crates/rdocx-oxml/src/text.rs:17299`.

The official scoped Clippy run on the unchanged candidate reports 13 errors in `official-clippy.log:78` onward, including newly modified signatures and redundant expression paths. The run stops in Lower before reaching Native and binding. Clear the actual lint errors and run the affected lint gate on the next exact source.

### D5. An unexecuted historical prototype left a disposable installed runtime

`/private/tmp/s962-f394-combined.XW2xFGeD/tail-borrow-control/unexecuted-pre-isolation/runtime`, `/private/tmp/s962-f394-combined.XW2xFGeD/tail-borrow-control/source-pin.json:5`, `.claude/WORKFLOW.md:202`.

The abandoned pre-isolation attempt retains a 61 MB virtual environment that was never used for the reported control. Its beforeimage and wheel digest are separately pinned. Remove the unused runtime after the audit under normal cleanup. The official worker has no untracked items, samples or local target. Its progress note, exact active review snapshots, authenticated inputs, launcher assets and qualification receipts remain active.

## Smell

### S1. Ordinary lexical opening rescans earlier roles for each later run

`crates/rdocx-oxml/src/document.rs:23281`, `crates/rdocx-oxml/src/document.rs:23290`, `crates/rdocx-oxml/src/document.rs:33818`, `crates/rdocx-oxml/src/text.rs:30969`, `crates/rdocx-oxml/src/table.rs:3865`, `crates/rdocx-oxml/src/table.rs:4479`, `crates/rdocx-oxml/src/table.rs:5135`.

Every reached run scans all already accumulated roles in the direct child, even when there is no observed value. The same roster serves descendant cell paragraphs. A direct child containing N distinct marked runs or cells therefore performs at least N(N-1)/2 prior role checks. The marked-observer control covers two writer-side marks and leaves that new read-side growth unqualified. Preserve ambiguous and replaced-role behavior while avoiding a whole-roster scan at each new role. Measure reached checks on a growing marked child.

## Coverage and remaining evidence

- Native package comparison retains actual receiver-before-other sequencing, separate root-group carries and shared invocation-local numeric facts. The real cursor completions and typed refusal are exposed through the separately acquired debug windows. The public debug agreement still executes. The work-window guard and external pause controls pass on the recorded receipts.
- The binding keeps the production direct/local/general entry points and public Python names. The debug binding fixture independently produces and reopens each side's own archive and completes an isolated per-edit held/fresh trajectory. It is opt-in for authenticated inputs and disables bytecode writes. The recorded exact 60-pair sweep is the separately sealed predecessor qualification. It does not by itself prove all official candidate routes, full staged work bounds or all causal changes on these exact bytes.
- Actual Taylor A4 Base RED and official GREEN reached 0 versus 35 and then 35 preserved authored bold values. The official focused logs record 17 Native and 16 Lower passes, with the expected separately run Native fixture. The current external debug client reaches all nine request variants. The A4 witness proves the three real append operations and independent reopen, while D3 requires its own additional paired case.
- The five selected HLD files changed. The reviewed diff is free of whitespace errors and the official format and prose checks passed. No new runtime ABI for public Python or tests file was added. No separate panic, schema order or textual finding remains beyond the cited source/model discrepancy. Temp-file handling and build routing were checked without deleting evidence.
- Current-source complete binding evidence, whole staged work and semantic-first compiled sensitivity qualification remain due where the predecessor receipts do not apply. Final same-edit reference authentication and installed A12 timing, compatibility and release absence, Word/schema, F286, hash harness and sprint union retain their existing separate gates. No builds, tests, source edits or cleanup were performed in this review.
