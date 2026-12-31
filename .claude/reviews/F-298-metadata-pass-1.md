# F-298, provider metadata, pass 1

**Reviewed**: Integrated `95861993d` and five-file working diff SHA-256 `99e564ba851fdced50f9e58597b9cf8666fc306250d6727bddda436bbd7b2935`.
**Verdict**: 0 product defects, 1 evidence mismatch, 0 smells, 0 nitpicks.

## Evidence mismatch

### H1, distinguish package reproducibility from the Word raster comparison

`.claude/plans/F-298-design.md:231`

The checkpoint groups the DOCX and raster byte identity together with the Word comparison. The named successor receipt records byte identity to the previous rdocx-authored DOCX and the previous rdocx raster. The earlier receipt records matching Word and rdocx color bounds for the three drawn objects and different raster digests. State the two results separately so the checkpoint does not imply a byte-identical Word raster.

## Verified metadata

- The integrated tree and reviewed worker source `7941025ef` differ only in the unrelated F-299 design plan. The local metadata edits cover the expected plan, capability row, sprint status, backlog, and owner policy test. The delivery ledger has no edits.
- DOCX-065 accurately describes additive checked drawing insertion, excludes comments and mutation and removal from that insertion API, and limits connector targets to sibling shapes. It supplies native, layout and binding references and leaves final Word and installed package qualification open. `docs/hld/02-scope-and-non-goals.md:332`.
- F-298 moves from in progress to done in the backlog and the current sprint, and the current sprint clears the owner. The milestone and overall counters each move one item from in progress to done. The expected active owner set excludes F-298 and retains its assertion for all incomplete rows. F-299 remains pending. `docs/sprints/BACKLOG.md:42`, `docs/sprints/BACKLOG.md:531`, `docs/sprints/CURRENT_SPRINT.md:34`, `scripts/test_sprint_workflow.py:13793`.
- The checkpoint distinguishes scoped local tests and independent source review from final integrated native, package, browser, workspace and hash verification. The integrator reported three focused metadata policy checks passed. The review confirmed the successor receipt identity and checked whitespace. `.claude/plans/F-298-design.md:223`, `.claude/plans/F-298-design.md:237`.
