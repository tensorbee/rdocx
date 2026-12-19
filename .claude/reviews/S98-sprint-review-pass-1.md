# S98 sprint review, pass 1

**Reviewed**: `sprint/s98` at `66bad736c29ea05936c651bd565ba1b060e3b6ea` against merge base `72ec7c18a417aea2dcec72dfdc046ab1af31f94f`. The delta has 46 files, 3,013 insertions and 195 deletions. Crates touched are `oxml-layout`, `oxml-pdf`, `rdocx`, `rdocx-layout`, `rdocx-oxml`, `rpptx`, `rpptx-layout` and `rpptx-render`.

**Implementer**: Codex, root integration session and feature workers.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 0 blocking, 1 should-fix, 1 nice-to-have.

## Blocking

Zero findings.

## Should-fix

### S1, align the published S98 goal with the approved carries

`docs/sprints/CURRENT_SPRINT.md:5`

The goal still calls for exact-input qualification of all three Word cases and reassessment of the deferred bibliography and watermark contracts. The approved definition of done at lines 32 through 42 closes four fixes and assigns the original-file work to S113. Readers can also find the original F-X423 criterion under its S98 heading in `docs/hld/14-development-backlog.md:19444` and `:19448`. The goal should describe the four retained fixes and explicitly direct readers to the S113 acceptance records for the original-file work. The amendments, evidence and current status already establish which gate controlled acceptance.

## Nice-to-have

### N1, make the approval-stage checkpoints easier to recognize

`.claude/plans/F-X428-design.md:43`

The completed plan's current checklist confirms final verification at line 89. Its design and dependency notes still say final comparison or verification is pending at lines 39, 43 and 93. Comparable approval-stage snapshots appear in `.claude/plans/F-X269-design.md:129` and `.claude/plans/F-X427-design.md:85`. The completed checklists and final AS_BUILT evidence resolve the chronology. A dated cross-reference in the delivery ledger can distinguish the snapshots from the completion gate while preserving them as review history.

## Milestone gate

S98 is cross-cutting milestone X work. The adopted sprint gate is the definition of done at `docs/sprints/CURRENT_SPRINT.md:36`: verify the regenerated PowerPoint shadow and wipe cases and rebuilt legacy Word frame flow, qualify signed grid pitch and both Chinese numbering formats, record the native build and inputs, and finish deterministic and independent verification. The individual backlog gates include regression for F-X269, F-X427 and F-X428, and a differential for F-X423. The S113 original-file differential gates are separately stated in `docs/hld/14-development-backlog.md:19496` and `:19504`.

- **F-X269, A269-1 through A269-3.** Reviewed the retained static and exact-time render comparison records from PowerPoint 16.115.3 build 26112915. The primary and expanded receipts cover 10 and 17 samples. Recomputed maximum cutoff 240 error of 0.96 pt and minimum SSIM of 0.9994380763 from their rows. The static receipts cover plain, transformed, overlapping and 0/6/12 pt shadow controls, with exact foreground matches and up to 0.48 pt shadow-bound difference. Cutoff 250 remains a sensitivity result and reaches 3.36 pt in the expanded data. The workspace log contains the SVG and raster equivalence checks, physical direct-leaf held ownership, explicit visibility, caller clip and rotated fallback tests. The original evidence stays with F-X429.
- **F-X423, A423-1 through A423-4.** The retained rebuilt frame comparison names the same inputs on both routes. Independently checked product PDF hashes for the settings-only pair, matching start coordinates of 72 pt and 216 pt in modes 14 and 15, and a footer entirely on the page. The 0.787291 pt right-edge residual belongs to the following text-box diagnostic and remains disclosed. The workspace pass checks round-trip story XML, warm versus fresh layout, stable body obstacle and footer placement, and the tall-header case. The installed Word binding receipt for two focused cases also passed. The original seven files, physical fonts and the full 0.5 pt differential stay with F-X430. Issue #424 remains open.
- **F-X427, A427-1 and A427-2.** The signed grid receipts compare the same 16-glyph sources and their run and paragraph controls. At negative and positive pitch the product spans differ by -3.0835 pt and +15 pt from the run opt-out. Native Word measured -3.083112 pt and +14.999520 pt. Zero and lines-only cases have zero horizontal pitch delta. The workspace logged exact raw round-trip, preserved line pitch, continued text visibility, independent paragraph and run settings, and linked, segmented and ruby controls.
- **F-X428, A428-1 through A428-4.** The exact-face receipt identifies Heiti SC collection index 1 and PostScript face STHeitiSC-Light with 19 identical tables and only a head checksum adjustment. Recomputed the archived receipt digest and checked all 38 main list rows, 11 boundary and template rows and eight note call/body rows for zero comparison differences. Workspace checks cover the empty Thousand numeral above 999,999 with preserved counter and literals, sibling format behavior, nested markers, linked heading/navigation numbering and custom note marks. The bundled-font repertoire limit remains recorded.
- **Integrated verification.** Recounted the full workspace retry log at 57 suites, 9,823 passes, 92 ignored and zero failures. The command pins LibreOffice 26.2.5.2 and Poppler 26.01.0. Read the terminal hash record for all 49 entries and the seven-sample pixel receipt with no differences. The product paths are identical between the local render producer `7d8572dd2adbf47d53445657115a8c6980b8ed81` and the final verified producer `cc5200c1de79b212f6160a8bf4449d0b038acb5e`. The intermediate README measurement edit has its own passing recovery gate. All 22 retained package archives match their recorded sizes and hashes and name the README recovery source. The largest is 9,725,230 bytes. The successor only adds F-X428 evidence. The initial policy execution's seven environment errors are retained alongside the four-method native retry and affected README policy receipt. The final local record also has passing format, Clippy, no-default, Rustdoc, WASM, template oracle and supply-chain results.
- **Hosted verification.** The terminal run record binds attempt 4 of `50356928017` to `cc5200c1de79b212f6160a8bf4449d0b038acb5e`. Aggregate gate `155580227348`, hosted workspace, publication dry run, both fidelity jobs, both installed binding jobs and all native and signing jobs report success. Release regressions job `155536164461` also passed the unfiltered workflow policy suite defined at `.github/workflows/ci.yml:727`. Binding logs give 1,706 Word passes and 1,052 PowerPoint passes. The strict evidence consumer receipt independently authenticates 47 current rows on each of Linux, macOS and Windows, 141 total, with refreshed authority catalog `1b72506064ca59c71c32d65e05c7f85308cbdc0f022f3cc542c039aebede0c05`. The evidence qualifies compatibility. The first three attempts remain recorded as macOS runner capacity cancellations.
- **Completion and carries.** The single delivery commit after the verified producer changes four plan statuses and checkmarks and four delivery ledgers. Each retained story has one AS_BUILT and tracker entry with the integration commit and cleared ownership. Four deferred stories remain pending in S113. F-X429 and F-X430 preserve original-source thresholds and authentication without completion credit. The tracker reconciles four deliveries in two worked dates and identifies individual effort as unrecorded. The post-ledger policy run passed the metadata reuse, owner-free close preflight and live capability classification tests.

## Not found

- **Interaction.** No conflicting Word placement, numbering, character pitch, or cache policy observed. Footer eligibility affects its own story flow and leaves body reservation active. Grid pitch and numbering reuse their separate established input paths. The direct PowerPoint shape shadow, raster and SVG consumers share the admitted paint policy.
- **Duplication.** No competing admission or numbering policy found. The raster and SVG consumers share the Gaussian interval response and admitted bounds.
- **Layering and dependencies.** No crate manifest or lockfile delta, new external dependency or reverse dependency edge from an `oxml-*` crate.
- **Harness.** Zero unexplained hash or pixel changes. The sprint keeps both baselines intact.
- **Gate.** No remaining deciding product or compatibility gate found for the retained, approved acceptance contract.
- **Docs.** The rendering and testing HLD changes describe the delivered effects, placement limits and signed units. The scope and chronology wording findings above cover the remaining documentation concerns.
- **Surface.** The additive non-exhaustive layout effect and the helper methods used across layout, raster and SVG match F-X269. No new Word, Python or CLI caller contract.
