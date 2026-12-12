# F-X353, Implementation microscope, pass 1

**Reviewed**. Working diff on `work/f-x353-codex` at `005454edbb7736f4de8b506a887ed507563a099c`. The binary diff SHA-256 is `a627a7ff4d21bfe33a184335221d7ddb081f3973c4d00c06144e7a101c05f094`. The full-index binary diff SHA-256 is `4c3cc96d656ca1b7ccbd2d63bb19d38771d8216f1c55d9d7ddeaac8e1ce5f3a3`. Both identify 19 files, with 7,838 inserted and 1,179 removed lines. I checked the approved design including `70bdca86d` and `821e50aac`, the four changed HLDs and the actual lower readers, copy paths and writers.

**Verdict**. Five defects, zero smells, zero nitpicks.

## Defects

### D1, The classified model-only note writer loses nested work failures

`crates/rdocx-oxml/src/document.rs:13189`, `crates/rdocx-oxml/src/text.rs:5917`, `crates/rdocx-oxml/src/text.rs:18307`, `crates/rdocx-oxml/src/text.rs:32743`

The model-only `source_model_notes_with_work_outcome` selects Classified on its final sink. Its capture carries no outcome setting. Nested Field header and ordered-result writers consult `note_output_outcome`, so this invocation selects Legacy at those actual reservation sites. For example, an admitted changed ordered Field can exhaust ordinary work on its nested `w:r` or `w:t` producer while the final note sink remains in its field-only mode. The nested producer erases the cause, and the public note root returns the original payload in the outer error channel. The paired tests at `crates/rdocx-oxml/src/document.rs:53517` pass through the read-backed writer that binds the mode with its collector. Qualify the model-only producer with actual early and nested reservations as well, preserving the old error payload and keeping parser, registry and external I/O failures in their existing channels. Classification should cover the writer invocation independently of the extra live read proof needed to spend scalar credit.

### D2, A stale ordinary clone can supply the initial live Field proof

`crates/rdocx-oxml/src/text.rs:3496`, `crates/rdocx-oxml/src/text.rs:4763`, `crates/rdocx-oxml/src/document.rs:14053`, `.claude/plans/F-X353-design.md:8018`

An ordinary Field clone retains the same `Arc<FieldSource>` and its parsed emitter witness. The initial offer matches the witness against that allocation, the operation, collector and original facts, then checks the offered value with `is_unchanged`. A caller can clone an unchanged Field from the actual note read, change the Field in the returned note model before any qualifying copy and offer the unchanged clone with that read Source. The stated checks still pass. The caller's slice provides no proof that the offered Field is the live occurrence from the actual installed model. The reference-copy test at `crates/rdocx-oxml/src/document.rs:53381` checks reoffering the changed value itself. Add the stale-clone schedule before the first copy and prove membership at the actual installed Field occurrence. Keep the existing Source-only positive after a genuine copy.

### D3, Wrap and W14 copies use the old reservation despite qualified copied ranges

`crates/rdocx-oxml/src/document.rs:13798`, `crates/rdocx-oxml/src/document.rs:13945`, `crates/rdocx-oxml/src/document.rs:14001`, `.claude/plans/F-X353-design.md:8026`

The wrap and actual root declaration branches build an assembly with the existing exact copied-range evidence. They then call the old-only reservation and materialize a new buffer after the real declaration writer. For a qualified immutable Source whose complete Field is outside the inserted prefix or declaration, the copy can refuse on ordinary budget even when the same Field has enough credit. A successful copy takes its existing reservation without earning for the eligible complete image. Keep the existing prefix reservation and declaration failure order where the old producer requires it, then account for the actual qualified successful copy without charging twice or awarding credit to a failed declaration. Exercise both real producers with an immutable receipt, a constrained budget and a later Body error.

### D4, The combined reader lacks the required optional-allocation failure control

`.claude/plans/F-X353-design.md:7999`, `crates/rdocx-oxml/src/document.rs:14721`, `crates/rdocx-oxml/src/document.rs:53748`

The named combined-read test checks successful roots and an installed identity. Its two refusals are foreign membership and normalized work on separate read calls. It does not force an actual nonzero namespace-row or rowless-entry reservation to fail after the successful combined read or prove that the installed identity survives. The adopted appendix calls out this case separately from a failed read and a successful empty root result. Keep the lower qualification on the provider, and retain the actual downstream Native error seat for the F-X333 composition under `821e50aac`.

### D5, Superseded edit and diagnostic scripts remain on disk

`/private/tmp/f353-format-compat.py:1`, `/private/tmp/f353-scalar-diagnostic.py:1`, `.claude/scratch/F-X353-progress.md:1`

The applied compatibility edit script and the superseded debug instrumentation script both remain in `/private/tmp`. The frozen progress checkpoint cites the actual diagnostic log and final review checks. Neither generator is needed to rerun a named check or interpret its retained result. Remove obsolete F-X353 generators and scratch copies and keep the active progress, evidence and qualification logs. The worker has no untracked Git files. I found no feature-generated `samples/` in that checkout and no new filesystem-writing test in the diff.

## Evidence and other lenses

The frozen named-test log records 14 passing tests, and the frozen scoped Clippy log completed successfully. I verified the diff identities and `git diff --check`. The scoped controls include physical quote and split edits, Simple and isolated Complex prepared measurement, mixed ownership, reservation and writer-error controls, same-key scalar debit, and an ordinary moved buffer. The passing tests do not resolve the four product and coverage findings above. I did not run Cargo or change source during this review.

I checked parser and writer operand bounds, prefix and attribute replay, optional capture, the preallocation and lock order of the main copy transaction, and the modeled and raw error boundaries for shading and math. I found no separate panic, OOXML, structural, or spelling issue in the checked paths. Native adoption, installed Python, the integrated hash harness and the full sprint gates remain outside this review result.
