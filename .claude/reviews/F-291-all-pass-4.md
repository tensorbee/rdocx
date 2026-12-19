# F-291, all aspects, pass 4

**Reviewed**: Working diff on `work/f-291-codex` at `6a900454a7505d3349de9a3f8e20c22409b9cb40`. Thirteen files, 3,025 insertions and 41 deletions. Diff SHA-256 `82ac35335635b27167e7ebe6d2778a6d02ffa3cc1a027d567706be11c78b84ee`.

**Implementer**: Codex, F-291 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, the shared cascade guard still misclassifies ownership of protected source

`crates/rdocx/src/revision.rs:9601`

The fallback attribute allowlist treats the same Word attribute names as owned across unrelated property kinds. On the exact installed build, an admitted previously imported fixed table used `w:tblW w:w="1100" w:type="dxa" w:themeFill="opaque"`. The unrelated attribute was present after save before revision resolution. Accepting the only cell's deletion reported success and discarded the attribute with the table. The guard accepted `themeFill` in a width slot even though it is shading metadata. Namespace identity alone does not establish ownership of the exact attribute in that slot.

There is also a refusal in the opposite direction at `crates/rdocx/src/revision.rs:6684`. I tested an explicitly deleted outer row containing a nested table whose last-cell deletion would drop a nested row with an opaque sibling. Selecting only the outer row revision succeeded and left the other outer row in place. Accepting both revisions refused and left bytes unchanged. The selected outer row already owned its disappearing payload. Descendant validation sets `state.discarded` at `crates/rdocx/src/revision.rs:8884`, but the nested guard still tries to retain payload already covered by the explicit selection. The result depends on whether the descendant's redundant revision is selected.

Use context-qualified property ownership rather than a shared fallback for every leaf and apply custody only at boundaries that actually publish. Preserve validation and resolution accounting for descendants of explicit removals. The same qualification should account for typed SDT properties. An additional probe with the modeled `w:dataBinding` property refused as opaque. Its typed owner is established at `crates/rdocx-oxml/src/content_control.rs:4835`. A related-part refusal can still be justified when that separate custody boundary actually applies.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- D1 and the direct and wrapped-cell geometry cases remain passing in the exact named Rust run. The previous D2 table and row probes and all six recorded foreign-subtree RED cases have matching named or installed GREEN evidence. The positive ordinary row and table removals and tagged SDT removal pass. The previous regression also confirms that resolving an unrelated paragraph revision retains the exact opaque XML and pending cell revision.
- The exact scoped Rust receipt `/private/tmp/rdocx-s99-f291/pass3-remediation-green.log` has three passes. Affected strict Clippy and the installed binding smoke passed. Independent probes above used the fresh wheel with SHA-256 `f9df589dc3e88dddf8c96aeebcd3b867adda7702ef05ab1e61d334887ebd395b`.
- Native Word completed the scalar and terminal text accept and reject controls. The retained structural results bind paragraph-delete acceptance with both neighboring paragraphs kept and generated cell-delete acceptance with grid 1100/1900, survivor span 2 and width 3000 twips. Both packages match their recorded SHA-256 digests and have no pending markers. The remaining authored native controls and ordinary integrated sprint gates remain pending.

## Not found

- Correctness and contract. No additional issue identified in the ordinary row/table closure, direct or wrapped cell geometry, or fresh and stale owner controls.
- Panics and OOXML. No additional reachable panic or child-order defect identified. D2 identifies a protection error for namespace-qualified XML and overlapping ownership.
- Tests and structure. The existing regressions discriminate the previous foreign sibling failures. Add the qualified wrong-slot attribute and explicit ancestor selection cases to cover the current defect.
- Hygiene. Only prior required review records were untracked before this report. The active temporary artifacts support open verification and Word gates.
