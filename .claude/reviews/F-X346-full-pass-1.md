# F-X346, full microscope, pass 1

**Reviewed** `work/f-x346-codex` working diff at claim `1174707b6`. The diff contains 11 files, 6,284 insertions and 322 deletions. All seven changed Rust files match the pinned source list for linked graph `e31e77454bd8189cd615e44ff6c997b38985db94568da792821d4a792153dd1e`.

**Verdict** 3 defects, 0 smells, 0 nitpicks.

## Defects

### D1, An accepted inline content-control form is absent from global name reservation

`../rdocx-s962-f-x346-codex/crates/rdocx-oxml/src/text.rs:26732`
`../rdocx-s962-f-x346-codex/crates/rdocx/src/document.rs:25775`
`../rdocx-s962-f-x346-codex/crates/rdocx/src/field.rs:1315`
`../rdocx-s962-f-x346-codex/crates/rdocx/src/field.rs:22735`
`.claude/plans/F-X346-design.md:169`

The template occupancy collector visits only direct paragraph runs. The template inventory skips non-block content-control items, while the existing public form inventory visits paragraph content controls and recognizes qualified inline form occurrences. The allocator seeds the form reservation only from the template occupancy collector. An admitted outside inline control containing a form-only `MailMerge1` therefore supplies no reservation for a later Main form copy whose first available target would otherwise be `MailMerge1`. This also affects global first-copy uniqueness when the same source name is present in an admitted inline owner. The current block-control and table-cell controls each contain a real paragraph owner and cannot discriminate this omission. Use an already accepted inline-control form occurrence and its plain inverse to compare successful save and reopen, exact outside occupancy, and the copied name and bookmark.

### D2, A disposable Python cache remains after the candidate was superseded

`/private/tmp/s962-f346-combined-regression.eKZCCUKL/__pycache__/verify-close-cases.cpython-314.pyc`

The interpreter cache is an ad hoc artifact. The retained scripts, source images and authenticated results supply the evidence, and the cache is outside the active source and evidence pins. Remove the generated cache while preserving the required evidence.

### D3, The amended HLD story still describes the fixed refusal as current behavior

`../rdocx-s962-f-x346-codex/docs/hld/14-development-backlog.md:9741`
`../rdocx-s962-f-x346-codex/docs/hld/14-development-backlog.md:9743`
`.claude/skills/hld-discipline.md:49`

The story body says in present tense that its admitted Main range refuses and that form fields refuse outside a range. The inserted paragraph immediately describes successful support for those same cases. Recast the discovery and failing Base as historical facts or replace the stale mechanism text with the current bounded behavior. Keep the recorded issue origin, dependencies and acceptance gate.

## Smells

None found.

## Nitpicks

None found.

## Not found

- Correctness and contract beyond D1 and D3. The exact physical Form and bookmark splices, original and retained field reservations, current Main read and raw text-box replay, Table Cell validation, and unchanged original notes preserve the examined ordinary scope and fallback order. The short, optional and duplicate-name controls and admitted mixed and plain routes substantiate these paths.
- Panics. The narrowed source ranges and model slots in the changed producer paths reviewed use checked selection or existing internal invariants. The added regression panics assert expected test outcomes.
- OOXML. The lexical insertion helper uses the ASCII opening-tag boundary, the checked Table fallback retains its old parser, and saved form controls keep their actual owner, bookmark pairing and qualified metadata. There is no claim of new Word admission.
- Tests beyond the missing inline occupancy discriminator in D1. The six public regressions have exact Base RED evidence. The exact candidate raw text-box archives show both successful edited routes, the expected formatter refusal with byte-identical rollback and zero callbacks, and all three dormant controls. Exact Name and related supplemental evidence and the completed Lower form control log were inspected. The worker-scoped commands, remaining acceptance and restored negatives, and the integrated Native, binding, Word and hash gates were active or due at review time.
- Structure. The public-hidden changes have concrete consumers in the current Core, Lower and Native paths. The latest ordered roster and selected range avoid the previously reported repeated scans.
- Hygiene beyond D2. The worker has no untracked files, new test files, generated sample directories or product diagnostics in the reviewed diff. Retained scratch records and the named manifests remain active evidence. No build or test was launched during this review.
