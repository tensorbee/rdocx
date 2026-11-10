# Current Sprint, S96.1

**Milestone**: X contribution and issue repair, ahead of the remaining M24 and AcroForm feature work.

**Goal**: review actual performance and memory first, then implement the highest-value measured improvements and repair the separately carried Word-save note-comparison gaps and seven ordinary furniture-frame differences, resolve the separately carried historical native right-edge qualification, and repair the four measured legacy Word/line-number differences. Address the included Issue446 comparison, complete-thread movement and grid-span regressions, including the separate default/sparse comparison slowdown. Preserve existing API, output, Source/resource and ownership contracts. No implementation starts before the opening review and approved designs. All repair stories require completed design approval before claims. Estimates and any delivery split follow review, with no invented completion date or new RSS ceiling.

**Released baseline**: Word 0.17.0 and Shared/PowerPoint 0.15.0 at `eb980e94c8ae1f8b42612f918482bc627e0141a0`. Both approved publications, exact notes, registry contents, assets, provenance, fresh installed priority and typing checks, owner roles and 23 release notifications are complete. S96 closure reconciliation is complete: ten issues and nine superseded unmerged PRs are closed, four partially addressed issues stay open with follow-ups, and the unrelated open records are preserved. All eleven successor stories start pending.

**Sizing**: the 26 registered stories comprise one S, eleven M, thirteen L and one XL. Sizes remain provisional planning inputs. Estimates and any delivery split follow F-X284. No completion date or new RSS ceiling is committed.

## Spec references

- `docs/hld/03-architecture.md`, for ownership, caching, comparison custody, bounded operations and retained history.
- `docs/hld/04-opc-and-packaging.md`, for Source/resource limits and preserved package ownership.
- `docs/hld/08-rendering-spec.md`, for ordinary frames, source nominal fonts, effective Word shaping and generated line numbers.
- `docs/hld/10-bindings-spec.md`, for actual Native/Python/CLI consumers, held handles and note comparison or resolution.
- `docs/hld/12-testing-strategy.md`, for authenticated measurement, calibration, native evidence, original thresholds and explicit qualification limits.
- `docs/hld/14-development-backlog.md`, for the exact F-X284 through F-X294 scopes and provider edges.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X284 | Review performance and memory and rank optimization work | M | done | - |
| F-X285 | Complete carried numerical performance targets | L | in-progress | codex |
| F-X286 | Qualify and reduce memory footprint and retained history | L | in-progress | codex |
| F-X287 | Repair note comparison after Word-save normalization | L | in-progress | codex |
| F-X288 | Repair seven native ordinary furniture-frame differences | L | in-progress | codex |
| F-X289 | Requalify historical native kerning and right-edge coverage | L | pending | - |
| F-X290 | Repair measured legacy Word kerning and line-number edge differences | L | in-progress | codex |
| F-X291 | Preserve whole-word runs in word-granularity comparison | M | done | - |
| F-X292 | Move complete comment-thread anchors with their root | L | in-progress | codex |
| F-X293 | Align grid-span and cell-merge empty-cell handling | M | in-progress | codex |
| F-X294 | Repair default and sparse comparison throughput regression | L | in-progress | codex |
| F-X295 | Gate per-call work budgets and scaling ratios in tracked tests | M | pending | - |
| F-X296 | Linearize cell paragraph location and keyed package lookups | M | pending | - |
| F-X297 | Publish Word edits without save-twice proofs or re-parse change detection | L | pending | - |
| F-X298 | Share Word models copy-on-write and splice the owner inventory | XL | pending | - |
| F-X299 | Share PowerPoint package metadata copy-on-write and bound structural commits | L | pending | - |
| F-X300 | Reuse bundled fonts and index shaping and layout caches | M | pending | - |
| F-X301 | Share media and caller-font bytes through layout, export and output | L | pending | - |
| F-X302 | Prefilter and single-pass text replacement | M | pending | - |
| F-X303 | Reduce package open copies and XML capture allocations | M | pending | - |
| F-X304 | Release the GIL for open, save and structural edits | S | pending | - |
| F-X305 | Render and export pages in parallel behind a feature | M | pending | - |
| F-X306 | Dedup PDF images and renumber fonts for a reusable deterministic engine | L | pending | - |
| F-X307 | Store compressed media and raw-copy unchanged ZIP entries | M | pending | - |
| F-X308 | Reduce binary size and tune build profiles | L | pending | - |
| F-X309 | Preserve UTF-8 BOM story-part parsing and physical offsets | M | in-progress | codex |

## Sequencing note

Issue447 is owned by F-X309. Its reviewed source checkpoint is integrated locally at8ff003d8f68203f7272dd8ecdaa60ea50679c801 after actual Native10, integration1, installed Python11 and CLI3 plus a distinct fallback branch passed. It remains in-progress with codex ownership until final composition, schema, package, binding, WASM, hash and sprint acceptance. The eleven original contracts and14static performance registrations remain unchanged. The clean worker worktree was removed after evidence preservation, with its branch retained.

F-X295 through F-X308 register the 2026-11-09 static performance review at the user's request. On2026-11-10 the user answered Q-S961-03 by keeping all26 registered stories in S96.1. The14 registrations remain pending and unclaimed, with individual designs required before implementation. F-X284's ranked recommendations and source-fact corrections remain evidence, but its recommended deferrals are not adopted. Every existing dependency edge, original F-X285/F-X286 protocol and F-X291/F-X294 Issue446 ownership remains unchanged. Registration and scope retention create no timing, memory or completion credit.

Run F-X284 first against the released source and artifacts and retained failed or unqualified observations. F-X285 and F-X286 depend on that review. It must rank bottlenecks and memory costs and define bounded, reproducible candidate work before implementation. Preserve the original 79 flat checks, five linear checks, Issue 407 protocols, Issue 437/445 requirements and unfinished full seven-route Markdown export benchmark retained in the F-X276 design. Historical results and reconstructed recipes do not qualify a new artifact.

F-X287 depends on completed F-X272a. F-X288, F-X289 and F-X290 depend on completed F-X273. Their provider records stay completed. The review runs first, and the four repair stories keep their existing provider edges and need their own approved designs.

Coordinate exclusive Word source and native UI ownership. Separate claimed worktrees may run in parallel only where their resources do not overlap. Use one final integrated qualification. S97 AcroForms and later sprint numbers stay unchanged, and the remaining M24 gate is not closed here.

## Definition of done for this sprint

- Resolve the source-qualified Issue447 BOM failure through F-X309 with actual public regression, preserved raw parts and physical offsets, unchanged refusal/resource rules and affected integrated qualification. Registration supplies no pass.

- Finish the authenticated F-X284 review and ranked worklist, then approve bounded designs before optimization implementation. Keep elapsed timings, structural work, allocations, retained capacity, current/peak RSS and ownership history separate.
- Qualify F-X285 against every original carried numerical protocol and actual consumer, preserving raw observations, failed outcomes, cold/warm boundaries, clocks, aggregation and thresholds. Do not retry unchanged artifacts for favorable values or skip Source readers.
- Complete the approved F-X286 A7/Q18/Q22 equivalence, ordinary/private calibration, three fresh alternating RSS pairs and equal-terminal N/4N history or last-owner release proof. Identify the reconstructed memory input honestly and preserve all mandatory identifiers and provenance.
- Repair and qualify only the carried F-X287 note-plus-body-text and mixed-author Word-save cases, preserving the original 45 A and 14 G requirements, immediate-input atomic refusal and held ownership. Keep the independent unproved Q-A430-28 exception explicit.
- Restore the seven F-X288 ordinary furniture-frame cases with nominal fonts, authored offsets, coherent paint or obstacle geometry and the unchanged 0.5 pt metric. Do not broaden body-frame or drop-cap support or apply offset and font-size substitutions.
- Qualify the user-selected F-X28945-source replacement at its original per-case metrics and applicable0.5pt limits. Permanently disclose historical50 equivalence remains unproved. Fresh recipes never become historical-instance proof.
- Restore the four measured F-X290 legacy kerning, superscript and line-number cases under their actual mode 12/mode 15 distinctions and unchanged 0.5 pt metric. Keep the passing modern control distinct from failed legacy cases.
- Resolve all three Issue446 cases and its four-row performance follow-up through F-X291/F-X292/F-X293/F-X294. Whole-word output alone does not discharge default-run throughput. Keep accepted imported comment anchor shapes and the complete moved descendant graph, and align properties-only grid-span emptiness without consuming opaque or genuinely nonempty content.
- Preserve API, output, Source/resource, callbacks, saved bytes and ownership contracts. Follow the normal design, start, implementation, independent review, scoped checks and completion lifecycle, then one final integrated full verification and sprint review. Keep partially addressed public issues open until their actual remaining criteria pass.

## Design checkpoint, 2026-11-09

The user has invoked `/run-sprint`. All eleven canonical initial design contracts are approved. The four new Issue446 repair designs preserve its three body cases and the separate default/sparse comparison follow-up. Both consolidated scope choices are answered: Q-S961-01 selects named fresh coverage with permanent historical-gap disclosure, and Q-S961-02 selects future durable custody with operation-specific safe legacy handling. Neither answer will approve an unproved format or change numerical limits. The concrete F-X286 private signatures and bounded F-X287 physical carrier are now recorded, including actual native note renumbering. The finite initial qualification/diagnosis contracts are reconciled for F-X285/F-X294 and the F-X288/F-X290 factual tracks. Each precise production repair still requires a closed approved contract. These are engineering facts, not extra user policy questions. No product implementation, claim or performance benchmark result is recorded. Actual bounded native design facts are retained separately.

## All-open GitHub scope

The user includes all open issues and PRs except264,281and377, with381 parked in S97. Current selected issues are424,430,437,445and446. No open PR appears in the authenticated refresh. Issue446 has three separate pending repair owners: F-X291 for word-run fragmentation, F-X292 for complete comment-thread movement, and F-X293 for grid-span empty-cell parity. Its full three-case union and default/sparse timing follow-up gate closure. The sprint expands from seven to eleven pending stories under the explicit user capacity direction, without an ETA or implementation credit. The opening performance/memory review and all existing safety/native/numerical requirements remain required.

F-X294 separately owns the four dense/sparse default-run and word comparison timing rows in Issue446 comment6739409618. It depends on completed F-X284 and F-X291. The issue now has four repair owners across its three original cases. Coalescing alone does not qualify the default-run slowdown. All eleven designs require closure before implementation.

The exact selected/excluded acceptance map is in the existing S96.1 section of SPRINT_PLAN.md. Current selection covers all five non-excluded open issues and no open PR. No selected criterion lacks a story owner.

## Approved S96.1 scope decisions

The user explicitly selected the recommended approach for both on2026-11-09: “go ahead with receommended approach for both”.

Q-S961-01 is answered. Use the named45fresh-source contract in F-X289:34F273sources, fiveK1sources, five furniture/rotated sources and the exactA8source. Freeze physical occurrence/font/consumer applicability before qualification. Retain each original per-case criterion and applicable0.5pt bound. Existing F-X288/F-X290 failures still require repair. Permanently disclose that equivalence to the historical50measurements remains unproved. This approves replacement coverage, not a passed test or recovered historical identity.

Q-S961-02 is answered. Repair newly produced comparisons with durable versioned custody, subject to actual Word-save, positive physical binding, source, SDK and public-consumer qualification. Legacy naming or file age alone never causes refusal. Safe legacy read/list/no-op, accept and unrelated comparison remain required when their existing checks succeed. Retain atomic refusal only for destructive legacy operations whose necessary owner or baseline proof is absent. This explicitly amends the demand that every already-saved legacy failure resolve successfully. Preserve every old failed receipt, immediate-input atomicity, original45A/14G obligations except this narrow approved legacy disposition, and the independent Q-A430-28 exception. No candidate format, heuristic or implementation is approved by this scope answer.

These are scope decisions. Feature designs still require semantic closure before approval, claims and implementation. No completed provider or historical release record is reset.

## Opening-review local provider checkpoint, 2026-11-09

F-X284's authenticated local report gate passed and its reviewed source was integrated at `f04357ffc52b0b1e8b1383316f29f49741f0a4e2`. The independent microscope has zero defects and zero smells. Scoped verification consumed the actual D0-D3 observations and passed applicable format/prose checks. The opening report is the frozen pre-microscope record. Its subsequent review, scoped receipt and this checkpoint record actual local provider completion. The approved plan and final full/risk qualification debt remain open, with no AS_BUILT or SPRINT_TRACKER delivery entry yet.

The released-source baseline retains76/79 required flat passes,5/5linear and both407 protocols passing, plus all15finite Issue446 observations. Three required flat misses, the full original39failed/214passed catalogue and every failed receipt remain recorded. This supplies no final numerical, memory or native qualification. F-X295 through F-X308 remain pending and unclaimed. Q-S961-03 now retains all26 stories, and their individual designs remain required. Existing approved observations and source checkpoints are preserved.

## Word-emission local provider checkpoint, 2026-11-09

F-X291's reviewed source is integrated at `d0420652b6c8358f61e05c45a8f514fc436d2aa8`. Its actual local provider gate passed with two genuine predecessor shape failures, eleven unique Native, eighteen installed Python and one CLI passing cases, current scoped checks and a zero-defect/zero-smell independent microscope. The exact indexed twelve/fifteen200paragraph factory retains400revision records,600accepted public runs and800physical XML runs, with complete accept/reject destinations. Supplementary earlier200fixtures and failed test premises remain separate. The ordinary wheel retains its actual build-source hash with explicit applicability for excluded test-only changes.

This is local implementation completion before the F294 dependency, with the design still approved and final full/risk/schema/native/typing/packaging and alternating exact200 timing/output qualification pending. No elapsed improvement or final numerical pass is claimed. AS_BUILT and SPRINT_TRACKER wait for final acceptance. Issue446 remains open for the complete F291/F292/F293/F294 union. F-X295 through F-X308 remain pending under the user's all26 scope decision and their individual design requirements.

## User closure and timing decisions, 2026-11-10

Q-S961-03 retains all26 registered stories in this sprint. No recommended capacity deferral or archival is adopted. Scope retention does not approve an unspecified implementation, public API change, feature/profile choice or behavioral baseline delta. Draft and close the14 remaining designs, then reconcile their source leases and dependency waves before implementation.

Q-S961-04 retains the four exact reconstructed TOC sources already in F-X289's45-source roster. Recover their missing native and operation proof. Do not substitute the different public-route inputs or narrow the original metrics. All other41 selected sources, independent21 obligations and permanent historical50 disclosure remain intact. Missing or failed evidence stays unqualified.

Q-S961-05 requires F-X286 repair before sprint closure. No equivalence/RSS carry is authorized. The existing failed LocalCell and BindingPieces observations, full mode/mandatory-state contract, calibration, history and RSS requirements remain. Further repair needs a closed contract-preserving mechanism and actual evidence, not a changed comparator or renamed mandatory cache.

The user wants focused diagnostics first while other projects may compile, then consolidated qualifying measurements after all performance changes are integrated. Use deterministic work counts and functional controls for current diagnosis. They need no compiler-free host and supply no elapsed or RSS qualification. Preserve the authenticated pre-repair artifacts and fixtures for the original baseline pairs. Run every unchanged required timing/RSS protocol in the final consolidated campaign with actual source/artifact identity, fresh required processes, original sample orders and a verified compiler-free host. No old pause, loaded-host diagnostic or work-count reduction becomes a timing pass. No actual F-X294 deciding timing call has run at this checkpoint.
