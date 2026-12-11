# F-X294, implementation, pass 1

**Reviewed**: Actual independent full `/microscope F-X294 --working`, all three dirty paths in worker `work/f-x294-codex` against HEAD `cfc3b52407ddc9287157cf2e026ec79313e49521`. The diff is 950 insertions and 24 deletions in comparison.rs and HLD03/12. Immutable claim Base is `5c76435246e1f24318360ef0e72afb05db1489e7`, confirmed from canonical sprint run state. This is an implementation review, distinct from the earlier contract and preparation preflights.

**Verdict**: 0 defects, 0 smells, 0 nitpicks found. Static conformance is clean. Required local public-consumer proof and final timing/risk acceptance remain pending. This review does not complete F-X294 or Issue446.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Contract, scope and custody

Read repository AGENTS.md, CLAUDE.md, canonical WORKFLOW, microscope command and the applicable canonical risk-routing, HLD-discipline and differential-testing references. Read the full approved F294 design, existing ignored progress, measured-repair contract review, retained source/evidence packets and the actual changed code. Read the relevant architecture, packaging Source ownership, binding/publication and testing sections. CURRENT_SPRINT and BACKLOG identify F294 as in-progress. The approved plan SHA256 is `cdbfad1266fb688972ce5e3f1aa949604b3d6ccb5d9e0c58aeb79156591383a7`.

The operative R1/R2 amendment is the selected implementation contract. Earlier diagnosis-only and draft-barrier wording retains its historical scope. Canonical progress/run state records the later actual approval barrier resolution and source lease. F284/F291 provider checkpoints and their final debt remain distinct from this review.

Authenticated all 4,626 current worker inputs against `/private/tmp/s961-f294-scoped-lint-1/SOURCE.json`, SHA256 `c20636ac35519880bc263de958c7356d064a5d9093c756482730768dc67797fe`. Current comparison.rs is `35a833e8adef7a6a63093daa2404401ff33d1f0b68155c9a12150d35437cfdac`. No source mismatch was found. The current diff contains only the approved production mechanisms, test-only observations/controls and the exact two HLD files.

I did not author this product implementation. No compiler, test binary, product parser, oracle, native application, timing or memory operation was run by this reviewer. Only this private review file was written. Source hashes are custody checks, not runtime observations.

## R1, same-source body range

No correctness, panic, contract or OOXML finding identified.

`crates/rdocx/src/comparison.rs:8266` retains actual main-part lookup and the first UTF8 validation. Optional text-box masking still constructs its actual source and coordinate map before `main_body_source` at `comparison.rs:8286`. The new slice is borrowed from that exact successful range and the same immutable source. The real story_document parser at `comparison.rs:8296` and guard_source_body_at at `comparison.rs:8305` remain in order with unchanged bindings, document owner, part name, options, body location and physical base/coordinate arguments.

The removed production work is only the two repeated extract_body_inner calls. `comparison.rs:24730` shows that helper performing UTF8 validation and main_body_source on the same bytes before returning the same range. The actual scanner at `comparison.rs:24647` has local namespace/depth/reader state and no Field constructor, Source registry or publication effect. Once its first invocation and UTF8 validation succeed on immutable input, those repeated readers do not supply an independent source or error authority. The first actual scan, typed story parse and complete downstream guard remain mandatory.

No range cache, cross-document borrowing, model substitution, resource allowance or Field/source certificate was added. Offset/BOM policy is inherited unchanged. Indexing uses the existing reader's successful XML boundary range within the already valid UTF8 String, the same range previously applied by extract_body_inner.

The test-only legacy switch executes the real old extraction calls, rather than fabricated scan increments. Ordinary production uses the selected slice directly. The existing other extract_body_inner consumers remain unchanged.

## R2, deterministic alignment

No correctness, panic, contract or ordering finding identified.

At `crates/rdocx/src/comparison.rs:22115`, align removes only equal heads forced by the original trace. Equal heads always matched immediately in old DP/backtracking, including duplicate keys, so residual DP with restored prefix offsets retains its complete paired output. There is no suffix trim. The existing positional gap emitter at `comparison.rs:22176` retains every paired/deleted/inserted index, order, multiplicity and sentinel behavior. The separate kind-pairing matrix is unchanged.

The private helper at `comparison.rs:22206` builds borrowed sorted String/index views of both complete inputs. Adjacent full-input duplicate detection at `comparison.rs:22236` includes keys removed in the prefix. An exact complete String comparison remains the authority. No hash-only equality, normalized signature, String payload clone or model/pointer proof replaces it. Iterating edited keys in their original order and looking up their unique original indexes produces the exact common-pair sequence.

The reversed residual rank and reverse edited traversal at `comparison.rs:22283` compute each pair's exact increasing-chain suffix length. Query rank excludes the current original index. Ranks remain positive and within the residual tree, and checked rank/addition logic prevents wrap. An update that exceeds usize representation can only lie outside the representable tree domain and terminates rather than wrapping. Query and update use checked element access.

Greedy selection at `comparison.rs:22318` takes the earliest edited pair with an admissible original index whose suffix length equals the remaining optimum. This implements the old original-delete-first tie policy. It does not select an arbitrary optimal chain. Each chosen original successor boundary is checked, and the unchanged emitter receives the same match sequence with all original offsets restored.

Some(empty) remains qualified absence of common pairs. None remains duplicate, dimension or optional metadata decline. All six metadata vectors reserve fallibly before population at `comparison.rs:22218`, `:22226`, `:22248`, `:22269`, `:22277` and `:22314`. Checked residual/tree sizes and the unique-domain intersection bound cover their populations. Borrowed views, pair/suffix/tree scratch and chosen matches have invocation-local ownership. Decline drops helper metadata before the original residual DP at `comparison.rs:22141`. Its recurrence and delete-first backtracking remain exact. Existing infallible DP/output allocation behavior is not relabeled a new allocation guarantee.

The six vector capacities have distinct element types and can overlap before selection: two borrowed String/index views, pairs, suffix lengths, tree and matches. The local observer exposes their actual requests/capacities. It does not measure sort stack, allocator overhead, total transient heap or RSS. This source inspection and the logged capacities do not establish final memory acceptance.

## Shared consumers and private boundaries

Inventoried all production align callers in current worker comparison.rs: note-reference source-owner correlation at `:4330`, body/kind pairing at `:12105`, ordinary runs at `:15072`, shell-offset segments at `:16142`, grouped-word segments at `:16217`, typed projection slots at `:16700`, source-backed complex runs at `:18000`, table rows at `:18778` and content controls at `:19530`. The diagnostic call at `:15307` remains separate.

Each caller still prepares its real String signatures before alignment. Exact complete paired-output equivalence preserves its original physical owner/index selection. Shell and projection remapping remain with their callers. Field alignment validation, source spans, typed projection membership/omission checks, table/control grammar, original source emission and later publication remain independent and unchanged. No scalar, run, row or owner is declared equivalent merely because an index is found.

Input preparation still stages both actual operands, and normalized/resolved destination proof still consumes their actual current source. No early return bypasses a late Field, namespace, private-owner or resource check. The change does not alter public compare arguments/defaults, diagnostic conversion, conservative binding publication, CLI counts or output atomicity. Issue446's separate F291/F292/F293 responsibilities are not absorbed by this bounded repair.

## Tests, real sensitivity and observed evidence

No test-design finding identified. Runtime claims below are consumed from retained actual receipts, not new executions by this reviewer.

The old three controls share actual existing-symbol semantic-before-work bodies with the current cases. Retained `/private/tmp/s961-f294-local-preparation-3/local-3/OUTCOMES.json` classifies each actual exit101 after its complete semantic marker and intended work assertion. Raw old observations show body work `[3,66,2028]` versus the successful single reader `[1,22,676]`, unique DP cells 4096 versus required zero, and duplicate-prefix DP cells 4225 versus required one. These are actual old-work REDs, not missing-helper or setup failures.

The current first eight passes in that same packet are actual Source2 outcomes, artifact `29229f8a338413961297150bd2e415371b7ed6ab5a3581ff7ee96feae3b8b911`. Source4 changes only the affected prior-revision/destination test. The later `/private/tmp/s961-f294-local-continuation-5/continuation-5/OUTCOMES.json` records six additional distinct passes, including the repaired affected case, artifact `b7788cd8dc6aa49c2ad2c07d067da7dfcd741094c4b84bf239ad5aa183543d12`. Its COMPLETE records eight successful children and all final guards true. The result is fourteen distinct Native cases through explicitly limited source applicability, rather than fourteen executions of one new binary. Original compile, fixture-context and expected-destination failures remain retained.

The complete-output reference case at `comparison.rs:25351` compares every paired entry on exhaustive bounded unique and duplicate domains. It includes empty, one-sided, multiple-optimum, prefix and suffix-trim counterexamples. It directly rejects residual-only uniqueness and distinguishes Some(empty) from decline. The shell/kind control at `comparison.rs:25466` checks restored offsets and the unchanged kind pairing against the old reference.

Every real metadata reserve decline at `comparison.rs:25401` injects usize::MAX at the actual reserve statement, observes attempted without completed capacity, then requires exact old-DP output and residual DP work. The real forced-DP route at `comparison.rs:25430` distinguishes actual Fenwick work from actual matrix visits. Checked counter overflow marks the observation invalid, rather than saturating favorably. The RAII observer restores its local switches on exit and unwind. These local slots are not the historical V1 public diagnostic schema and do not rewrite its dpCells invariant.

R1 sensitivity at `comparison.rs:25501` compares complete normalized values, coordinates and raw/model state between selected and actual legacy extraction routes. It covers ordinary/aliased scopes, a shadowed canonical prefix, opaque payloads and masked text boxes. Malformed-root and mismatched-close controls compare the same error discriminant/message without mutating parts. Typed reading and all guard values are still real.

The revised prior-owner case at `comparison.rs:25592` preserves the original minimal-root input as an actual atomic refusal when preparation changes its owning namespace context. A separate ordinary-writer-context positive requires HeldRevisions source equality before each comparison mode. Default, explicit Run and Word retain diagnostics, eight newly selected IDs, old ID70/author/timestamp/text and exact prior source. Selected accept/reject removes only new records. Expected destinations are passed through the actual comparison_input helper before full normalization, and all eight reopened paragraph values are separately checked. This corrects the dirty-package expected operand without relaxing production postconditions.

Existing executed companions at `comparison.rs:26030`, `:29715`, `:30087` and `:27046` cover native default/run equality, Field source/conversion and opaque refusal across namespace/owner contexts, unwitnessed facts and staged failure preserving bytes/layout. A held Native snapshot is observed before and after applicable operations. Those Native observations do not imply installed Python handle or CLI execution.

The retained strict affected all-target/all-feature Clippy result in `/private/tmp/s961-f294-scoped-lint-1/RESULT.json` records actual exit0, exact source/tools/target guards and HLD-only metadata differences since LOCAL14. Canonical run state also records actual format-check0, prose0 and diff-check0. I did not rerun those checks. No current timing, RSS, total allocation or full-suite result is inferred.

## Acceptance and HLD assessment

A294-1 retains all four original dense/sparse Run/Word rows, their exact inputs, defaults, shape, source and ordinary-artifact obligations. The current bounded Native cases do not execute the full original campaign. Historical diagnostic count-cohort2 remains its actual prefix subject.

A294-2 has bounded native default/explicit Run agreement and the revised three-mode positive. The local Python and CLI carriers required at `.claude/plans/F-X294-design.md:119` are still unperformed in the reviewed state. Preparing a future six-case public request is not public proof.

A294-3 has substantive R1/R2 mechanisms, actual old-work sensitivity and the stated applicable Native GREEN cases. It does not yet have an interpreted ordinary repaired timing result. A294-4 has bounded selected destinations, prior-owner and Field preservation controls, while original workload/native acceptance remains due. A294-5 has source/error/atomicity controls and unchanged production authority, but installed held/fresh/error coverage remains pending. A294-6 is unfulfilled until the final four-row slowdown is explained and qualified. No unexplained residual may be declared repaired.

HLD03 and HLD12 are the exact definitive impact list. Their updates describe ephemeral range reuse, exact delete-first alignment, full duplicate/decline fallback and the distinction between local work observations and public/final qualification. No contradictory unlisted packaging or binding behavior change was identified. Architecture, source authority and test language remain consistent with the finite implementation.

## Not found and handback

Correctness: zero findings. Contract: zero source-conformance findings. Panics: zero findings in the added production paths. OOXML: zero findings. Tests: zero source-design findings, with unavailable acceptance explicit. Structure: zero findings. No new public API, trait, generic parameter, module, source file, feature flag or persistent cache is introduced.

Required local Python/CLI default/run/word, held/error/count/output proof remains pending. All original 48 pre-repair and 24 final M/repaired qualifying calls remain unperformed, with their four rows, three fresh alternating pairs, full public clock, min/median/max and semantic joins unchanged. Diagnostic artifacts do not become ordinary timing subjects. Final Source/private Field/resource/error/ownership/native/SDK/hash/pixel/typing/package/WASM/numerical/F286/memory/full-risk obligations remain. Static cleanliness and named work reduction alone do not complete the regression repair or close Issue446.

The review ends with this report and returns control to Root. No remediation was performed.
