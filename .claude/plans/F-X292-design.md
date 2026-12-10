# F-X292, Move complete comment-thread anchors with their root

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X279
**Test gate**: differential

This is a proposed canonical plan prepared outside the repository. It records no approval, implementation, completed gate or provider status change. Preparation Base M is `eb980e94c8ae1f8b42612f918482bc627e0141a0`. Source and intake hashes are in `.claude/scratch/S96.1-design-inputs/f-x292/PREPARATION_MANIFEST.json`. Revalidate the eventual claim against Root's integrated source.

## Problem

Issue446 case2 moves a root comment from `about 12 mm` to `bearing positions`, then removes the original source paragraph. The root follows the destination but the reply remains on the old text and is removed with that paragraph. The pinned body SHA256 is `c59b37f750d0b5309af6eef6e811641d6755cb24ef1a949f0d98a31e9c76541b`. Its full body and comments accompany this packet. Comment6739409618 concerns the separate default/sparse comparison performance follow-up, owned by F-X294 alongside F-X291 output repair. Case3 belongs to F-X293. Neither adds a performance or table-merge gate to this story.

Current `move_comment` and `move_comment_to_text` select a root only (`crates/rdocx/src/comments.rs:866`, `:880`, `:896`). The range route calls the single-ID mover through `move_story_range` (`:949`). Its helpers remove and restore only that selected ID (`crates/rdocx/src/document.rs:31584`, `:31799`, `:31822`). The existing regression explicitly expects replies to remain on `SOURCE` (`crates/rdocx/src/comments.rs:4872`). That historical expectation changes in F-X292, while the completed F-X279/F-X279d records and original review lineage remain intact. This is a new behavioral repair, not a reopening of those providers.

## Spec reference

- `docs/hld/14-development-backlog.md`, section “F-X292, Move complete comment-thread anchors with their root”, complete movement and final Word/SDK qualification.
- `docs/hld/03-architecture.md`, checked comment projections and root movement at2671. Replace the current root-only movement statement with complete-thread publication, retaining strict generic pairing.
- `docs/hld/04-opc-and-packaging.md`, existing comments relationship preservation and story-qualified marker publication at861-880.
- `docs/hld/10-bindings-spec.md`, Native/Python/CLI root movement at2449 and crossing reply lifecycle at2460.
- `docs/hld/12-testing-strategy.md`, oracle provenance and native evidence custody.
- Completed `.claude/plans/F-X279-design.md` and `.claude/plans/F-X279d-design.md`, graph linkage, imported shapes, crossing reply authoring and publication lineage.

## Approach

Keep all public signatures and existing source modules. Implement one checked thread relocation in the existing Native comments/document seam and have every comment move route use it. No cache, new format, trait, module, numeric-ID inference or definition recreation is needed.

1. Prepare one unpublished candidate and flush the current source. Resolve the actual review owner and complete qualified definition/companion graph with `comment_ownership_at` and `comment_owned_graph_at` (`comments.rs:4086`, `:3901`). Select the root with `checked_movable_comment`, preserving unknown-ID and reply-as-root refusals. Obtain the full transitive closure using `CommentOwnership::descendants` (`:3051`). Parent linkage comes from qualified `paraIdParent` and actual paragraph identities, not numeric IDs or XML adjacency (`:3920-4083`). Preserve deterministic physical order independently of the returned HashSet.
2. Freeze the closure's physical markers, resolved namespaces, story/paragraph identities, run-axis projections and reference payload before editing any source. Reuse one prepared `CommentAnchorRead` (`:3069`, `:3085`, `:3137`) rather than a generic all-range pairing pass. Generic pairing intentionally rejects crossing ranges and is not the thread graph authority. Validate every selected descendant and companion before any publication.
3. Preserve accepted imported cardinalities. Full ranged descendants transport their start/end and optional existing reference. Markerless replies remain markerless. Reference-only replies retain a single reference and receive no invented range. Ranged replies without a reference receive no invented reference. `CommentAnchorRead::project` explicitly admits `[0,0,0]`, `[0,0,1]` and `[1,1,0 or 1]` at3137-3150. Duplicate, unmatched, reversed, cross-owner, ambiguous or faithfully unprojectable selected sources refuse under existing checks. Retained opaque wrappers are not authority to bypass accepted-run projection. Do not reject all imported replies simply because they were not authored by the current library.
4. Preflight the exact caller destination using the existing accepted-run and story-owner validators. For the range route, both destination endpoints must be ordered in one story owner (`document.rs:31418-31437`). Reuse actual endpoint and source-offset rebasing, extended to all selected removals. A move from one supported owner to another can remain supported when that existing destination path admits it. It does not authorize endpoints spanning owners. The literal route keeps the recursive main-story finder, exact literal split, zero-based occurrence and exact displayed-text check (`comments.rs:1699`). Empty and absent literal errors remain checked.
5. Remove only the closure's physical atoms, not every marker inside the root interval. Preserve unrelated overlapping threads and mixed run neighbors. Existing `comment_move_source_edits` (`document.rs:13878`) captures a namespace-closed reference with its properties and raw attributes and retains unrelated mixed-run payload. Extend that mechanism with explicit multi-reference handling. Selected references may share a physical run or marker-only wrapper, so do not concatenate independent single-ID deletion spans or subtract their lengths twice. Derive nonoverlapping edits from the original physical inventory, partition a shared run once, and keep each transported reference's properties and all unselected children. Prune only the already admitted newly empty pure marker controls. Preserve namespace authority through the existing declaration replay (`document.rs:31840` onward).
6. Place the complete closure at the root's selected destination. Freeze physical source order, then partition selected atoms into destination-boundary groups: every existing range start goes at the destination start, and every existing range end and reference goes in the terminal/reference group at the destination end. Preserve original source-relative order within each group, including end/reference interleaving. Across source parts use the prepared reader's deterministic physical-source order and byte offsets, never HashSet iteration. Preserve authored parent-reference inclusion and intentional end/reference crossing order, complete parent graph, per-comment cardinalities, metadata and transported reference payload. Markerless replies insert nothing. Reference-only replies transport their existing reference into the terminal group, and pair-only replies gain no reference. Every ranged descendant, including imported noncoextensive ranges, covers the exact caller destination text. Original order between a start and an end/reference assigned to different destination-boundary groups is intentionally normalized for imported shapes. Do not infer old-text offsets, create definitions or IDs, or loop over the reply-refusing public mover. Revalidate each range's exact selected text and owner. These are logical accepted-run boundaries, not a new common XML parent. Existing destination grammar, namespace and transactional checks remain. Multi-paragraph ranges use the actual first and last accepted boundaries.
7. Revalidate every selected descendant, the remaining unselected graph, actual physical counts, selected text and destination ownership. Preserve definition and companion bytes when they are unchanged. Flush, reopen through the existing staged preparation and commit once. No-op detection must cover the complete selected closure. Equality of only the root's old and new range (`comments.rs:868`) cannot bypass descendant proof or leave an authored reply at another source.

The implementation should keep graph collection and policy in comments.rs, with source extraction/insertion in existing document.rs helpers. Use a small concrete internal representation only if it reduces the repeated cases. No second comment model or broad marker framework is proposed.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Complete selected root thread | Native `Document::move_comment(id: i32, range: StoryRunRange) -> Result<()>`.  `move_story_range(&StoryRangeRef, StoryRunRange) -> Result<()>` comment branch | Checked root and full parent closure, shared physical relocation. Generic non-comment movement remains unchanged | Prepare, relocate, validate, commit, query, save/reopen |
| Literal destination | Native `Document::move_comment_to_text(id: i32, anchor: &str, occurrence: usize) -> Result<()>` | Same closure, existing literal finder/split and exact shown-text proof | First and later occurrence, absent/empty, serialization/reopen |
| Python current owners | `Document.move_comment(id: int, range: StoryRunRange) -> None`.  `move_comment_to_text(id: int, anchor: str, *, occurrence: int = 0) -> None` | Existing PyO3 routes at `crates/rdocx-py/src/document.rs:16706`, `:16736`, Conservative publication. Stubs at `_rdocx.pyi:1470` unchanged | Held and fresh views, one successful revision, refused operation unchanged, reopened document |
| CLI publication | `rdocx comment move <file> <id> --text <anchor> [--occurrence <n>] -o <output> [--json]` | `main.rs:545`, dispatch989 and `commands.rs:1694`. Required output, occurrence0, existing atomic publisher/operation record | Immutable input, output reopen, JSON, refused output |
| Source deletion after move | Existing `remove_content(find_content_index(paragraph))` Python reproduction and Native equivalent | `reconcile_comment_removal_at` at comments.rs:4155 remains strict. No selected thread markers remain in the old source, so deleting it cannot retire the moved thread | Immediate deletion, held/fresh metadata, reopened result |
| Genuine thread cleanup | Existing remove_comment/resolve_comment and reply_to | No new signatures or changed ownership. Remove still uses transitive descendants at comments.rs:2154. Resolve preserves root policy. A reply still cannot be a movable root | Post-move reply, resolve, remove and unrelated thread survival |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Identity and metadata | Root/reply IDs, parent IDs, author, initials including absent/empty, text, dates, resolved state, paragraph/durable IDs and opaque companion data remain unchanged | M comments.rs3901-4083, HLD10 movement contract, pinned Issue446case2 | Full snapshots and untouched comments/companions bytes before/after, not count-only assertions |
| Destination axis | Existing run-index bounds, accepted view, one owner and current fingerprints. Literal matching is case-sensitive, zero-based nonoverlapping occurrence in existing recursive main-story traversal, Unicode character split and exact shown text. No new units, rounding, `None` or negative sentinel | M comments.rs1699, document.rs31418, CLI main.rs545 | First/second literal, multi-paragraph range, table/control owner and admitted cross-story move, reversed/stale/wrong-owner controls |
| Crossing topology | Within each destination-boundary group, parent and child physical event order and authored end/reference crossings remain valid. Across groups, exact-destination normalization follows step6. Generic story_ranges retains strict crossing refusal | M comments.rs2026,3225 and existing regression4833 | Root, two siblings and grandchild, sparse IDs, unrelated overlapping root and reference sharing a source run |
| Legacy variants | Preserve markerless, reference-only and pair-without-reference descendant shape. No invented pair/reference or comment definition | M comments.rs3137-3150.  HLD10 imported point/orphan/rangeless preservation | Imported raw package controls with exact physical counts and companion bytes |
| Refusal and publication | Unsupported/inconsistent source or destination returns existing checked Native error/Python conversion, with no document/package/ID/cache/owner or revision publication. Successful Python move publishes once and stales held conservative views | M comments.rs880-893,949. Binding16706/16736 | Held source/destination views remain usable on refusal, become stale on success, fresh and reopened values agree |
| Source preservation | All unselected payload, namespace aliases, opaque attributes/children, mixed run neighbors and unrelated comment markers remain in physical order | M document.rs13878,31584,31840.  `docs/hld/04-opc-and-packaging.md`:861 | Exact raw part/neighbor comparisons, mixed run, local aliases, transparent control and invalid qualified marker controls |

Python integers are already converted by the current bindings. Do not change bool/integer conversion or overflow policy as part of this repair. Native IDs remain i32 and occurrence/run indices remain usize. The existing snapshot collections remain owned values, not newly live views. No public API is added and no new semver surface is proposed.

## Dependency readiness

F-X279 is recorded done in `docs/sprints/BACKLOG.md:854`. F-X279d is completed and supplies crossing reply authoring and initials. Its operative adoption explicitly retained root-only movement, so F-X292 intentionally supersedes that behavior without editing or reopening the historical provider. F-X292 itself is pending (`BACKLOG.md:875`, `CURRENT_SPRINT.md:32`). No dependency on pending F-X291/F-X293 is introduced. Their Issue446 union is required for eventual issue closure, not for independent implementation readiness of this story. Recheck actual statuses at claim.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A292-1 | Exact unreduced Issue446case2 code | Both IDs remain, both anchored to `bearing positions`. Removing the original paragraph preserves reply, parent link and metadata | Installed Python plus Native same-input control | Extend existing test_core.py with `issue446_move_root_thread_then_remove_old_source` | Fresh current installed Python and actual Native result, final native/SDK A292-8 |
| A292-2 | Root, siblings, grandchild, nonconsecutive IDs. Unrelated overlapping thread at source | All transitive selected ranged descendants move, unselected thread stays, source-relative marker order within each destination-boundary group and authored parent-reference inclusion hold | Native range/literal/direct move_story_range comment branch | Extend existing comments.rs regression module | Same-input public Python and CLI composition, actual Word observation |
| A292-3 | Existing imported descendants with marker counts [0,0,0], [0,0,1], [1,1,0] and [1,1,1], including a noncoextensive old range | Markerless stays markerless, reference-only moves its single reference, pair-only moves its pair without inventing a reference, and full shape moves all three. Every ranged descendant re-anchors to the exact selected destination. Graph, metadata and physical order within destination-boundary groups remain intact. Cross-group old positions normalize to the exact destination | Native, public Python open/move/save/reopen | Existing comments.rs imported-fixture carrier and test_core.py | SDK on exact qualifying moved package, Word imported representative |
| A292-4 | Same story, body/control/table-cell destination, admitted source-to-destination story change, multi-paragraph range and destination before/after removed refs | Correct rebasing and no stale ordinal selection. Endpoints spanning owners refuse | Native range, Python range. Literal stays main-story | Existing comments.rs and test_core.py | Bounded named representative set, no Cartesian native campaign |
| A292-5 | Duplicate/unmatched descendant marker, cyclic/ambiguous companion, reply as root, unknown root, stale/invalid endpoint, empty/absent literal | All-or-nothing refusal with original bytes, held views, epochs and next-ID behavior unchanged | Native, Python, CLI | Existing refusal carriers plus descendant-specific corruption discriminator | Strict ownership validation and schema controls at integrated gate |
| A292-6 | Mixed reference run, selected/unselected shared wrapper, local namespace alias and opaque neighbors | Selected atoms move once, unselected children/source order and raw attributes survive, no duplicate/deleted shared-run bytes | Native and public binding reopen | Existing source-preserving move controls in comments.rs/document.rs | Actual moved XML all errors retained, no mere parser-reopen schema claim |
| A292-7 | Move then reply/resolve/remove selected thread. Exact destination root no-op with coherent and incoherent descendants | Full graph stays usable, unrelated thread survives, coherent no-op retains documented publication policy, incoherent closure cannot be bypassed | Native/Python/CLI where exposed | Existing lifecycle test carriers | Installed/reopen agreement and final integrated full gate |
| A292-8 | Exact moved output from current candidate with nested descendants plus bounded imported variant | Fresh actual Word open/save/reopen without repair, thread/anchor/order/metadata observed.  SDK all errors on exact produced and Word-saved bytes | Native Word and Open XML SDK | No local substitute | Pending actual Word version/build, custody, SHA, operation receipt and SDK version/file-format/full-error receipt |

A292-1 is the complete Issue446case2 criterion. F-X291/F-X293/F-X294 own the other issue rows and performance follow-up. No old failed receipt becomes a pass by changing the existing root-only assertion.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Reporter text, one ranged reply, delete old paragraph | Both anchors move and reply survives deletion | Root-only movement, changing cleanup to ignore leaked source anchors |
| C2 | Two siblings, grandchild, sparse IDs and unrelated overlapping root | Exactly actual parent closure moves with stable marker order | Direct children only, numeric adjacency, moving every atom inside root source span |
| C3 | Source shared reference run/control, target earlier in same paragraph or source part | One nonoverlapping source edit set, exact endpoint rebasing and mixed payload preservation | Sequential stale offsets, overlapping drains, shared-run payload loss |
| C4 | Imported [0,0,0], [0,0,1], [1,1,0], [1,1,1], with a ranged descendant on different old text and a valid child wholly before the root | Exact cardinality preserved, starts precede destination text and terminal events follow it, within-group order survives and every ranged descendant selects the exact new destination | Re-author every reply, invent missing atoms, retain noncoextensive old text or guess per-reply source offsets |
| C5 | Complete root but malformed grandchild or unsupported raw-only descendant projection | Full operation refuses with unchanged source/revision/held handles | Root-only validation, validating descendants after commit, accepting generic parser reopen as proof |
| C6 | Valid admitted cross-story or table/control range and invalid cross-owner endpoints | Existing destination support retained, invalid grammar refused before publication | Body-only shortcut or broadened cross-owner insertion |
| C7 | UTF-8 literal, occurrence1, namespace alias and opaque payload | Existing finder and exact literal text retain namespace semantics | Byte/character confusion, alias prefix spelling comparison |
| C8 | Native/Python/CLI same input and reopen, successful move then lifecycle edits | Full graph agrees and publication policy holds | Binding-only patch, CLI stale route, metadata reconstruction |

Noncoextensive imported ranges use the same exact destination, including a child whose old text differs from the root text. No unrelated comparison-performance or table-merge permutations are included. Generic range parsing remains a negative control rather than being weakened to accept all crossing ranges.

## Rejected alternatives

- Delete and recreate replies: changes IDs/metadata/custody and violates the issue contract.
- Move only direct replies or adjacent numeric IDs: misses transitive descendants and unrelated interleaved IDs.
- Move every marker physically inside the root range: captures unrelated overlapping threads.
- Call the public root mover on each reply: correctly refused today and would create multiple publication boundaries.
- Leave leaked source anchors and suppress deletion cleanup: corrupts actual source ownership and masks the original cause.
- Reuse strict generic paired-range nesting as graph proof: authored crossing replies intentionally fail it.
- Serialize or rebuild entire comment definitions: no definition change is needed and opaque companion bytes would be at risk.

## Test plan

**Test gate is differential.** Internal agreement is local regression evidence, not native application parity. No tests or native actions were executed during preparation.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing `comments.rs:4833 issue434_root_moves_keep_crossing_replies_and_generic_pairing_strict`, revised with A292 expectations and explicit historical behavior delta | Actual predecessor RED and candidate GREEN after full metadata/topology/source checks |
| local scoped | public Python | Existing `crates/rdocx-py/tests/test_core.py:5176 test_comment_moves_refuse_unknown_reply_and_invalid_ranges_atomically` plus exact Issue446case2 in that same file | Reporter case, nested/legacy/source corruption, held/fresh/reopen/publication |
| local scoped | CLI | Existing `crates/rdocx-cli/tests/integration.rs:5219 comment_move_outputs_reopen_with_unchanged_thread` | Root and every descendant anchor, metadata, old-source deletion survival, immutable input and failed-output atomicity |
| local scoped | Native lifecycle/source | Existing comments.rs/document.rs regression modules and existing integration_test.rs entrypoint if needed | Per-ID graph/order/counts, shared reference runs, aliases and post-move lifecycle |
| final sprint | differential/schema | Actual pinned Word open/save/reopen and SDK validation of exact current qualifying bytes under A292-8 | No repair, actual thread/anchor/metadata observation and complete schema results, with immutable input/output custody |
| final sprint | integrated | Canonical `/verify --full` union including installed Python, CLI, typing/stub, hash, packages and relevant WASM checks | Actual integrated source and public consumers, not per-worker whole-suite repetitions |

Reuse existing native/SDK evidence only after exact source/applicability/custody review. Historical F279 native passes do not prove a new complete-thread movement.

## HLD impact

- `docs/hld/03-architecture.md`: complete selected-thread closure and physical atom movement, strict generic pairing retained.
- `docs/hld/04-opc-and-packaging.md`: source-preserving multi-marker relocation, per-owner namespaces and nonoverlapping edits.
- `docs/hld/10-bindings-spec.md`: same public signatures, complete-thread semantics, legacy shapes and held-view publication.
- `docs/hld/12-testing-strategy.md`: bounded named moved-thread native/SDK qualification and custody.
- `docs/hld/14-development-backlog.md`: current F-X292 behavior and disposition at actual completion.

## Risk routing

- Shared semantic behavior and collection ordering: same exact graph through Native, Python, CLI, query/save/reopen and deletion/lifecycle composition.
- Parser/serializer and XML relocation: read HLD04/06 placement rules, preserve qualified marker identity, schema sequence and opaque subtree/neighbor bytes. Validate supported body/table/control/header/footer and other owner contexts through existing admission, not a new grammar.
- Public published API behavior and PyO3: preserve signatures, semver intent is a bug fix to complete-thread movement. Final union includes archive/size, installed typing/stub and applicable WASM checks. No new API.
- Compatibility, legacy/empty variants: full/optional/reference-only/markerless descendant controls, invalid-input atomicity, unchanged imported metadata.
- Contributed issue acceptance: pin Issue446 body/comment, map case2 only and preserve the other two providers' ownership.
- External comparison: actual pinned Word/SDK versions, exact input/output SHA, explicit operations and all raw failures. Self-authored round-trip is not native qualification.
- Cached/held projections: freeze actual source, validate before publication and compare held/fresh/reopened values on success and refusal. No new cache is introduced.

No unit conversion, font, layout algorithm, new source file/trait/feature flag or performance budget is proposed.

## Hash harness

Expected rendering baselines remain unchanged because comment markers are not visible document text. Relocated comment XML is an intentional labeled behavior delta limited to selected thread atoms. Do not update unrelated baselines to hide output changes. Any actual hash delta requires explanation/review at the integrated gate.

## Implementation checklist

- [x] Revalidate M/intake, actual provider completion and eventual claim source.
- [x] Implement exact selected-destination semantics for all four accepted descendant cardinalities, including noncoextensive imported ranges.
- [x] Freeze full parent closure, physical marker inventory and actual destination before source edits.
- [x] Implement one staged shared relocation in existing comments.rs/document.rs paths, including direct move_story_range comment consumer.
- [x] Preserve all accepted descendant cardinalities, references, destination-boundary ordering and authored crossing order, namespace authority and opaque neighbors.
- [x] Replace stale root-only regression expectation with actual prior RED/current GREEN evidence, retaining strict generic pairing controls.
- [x] Prove exact reporter case plus nested/unrelated/legacy/shared-run/atomicity discriminators through existing test carriers.
- [x] Update exact HLD impact list and retain historical F279/provider/review evidence unchanged.
- [ ] Complete scoped workflow, then actual consolidated differential/native/SDK and full sprint gates without premature completion claims.


## Open questions

No blocking product question is identified. Stated implementation assumption within the requested thread-move contract: every selected ranged descendant re-anchors to the caller's exact selected destination, even if its imported old range was noncoextensive. Existing Python stubs at `_rdocx.pyi:1470-1474` say "Move an existing root thread". HLD10 at2449 describes root-thread movement and the API has no per-reply destination or source-offset argument. The Issue446 expected result requires replies to follow that selected destination. Current projection APIs admit independently ranged descendants but do not promise preservation of their old character offsets. No contradictory relative-offset contract was found in the inspected callables, stubs or HLD. Root confirmed this routine interpretation during preparation. Do not introduce a new question, silently exclude the accepted imported case or infer an offset-mapping policy.

Implementation proof obligations, not product approvals: demonstrate that the frozen physical order within each destination-boundary group embeds the admitted closure without marker loss, including the child-wholly-before-root discriminator, that reference-only descendants preserve kind and that merged shared-run edits retain unselected payload. Report an actual contradictory contract if subsequently found. No speculative new format is proposed.

## Contract closure result

Draft preparation only. Actual entry points, signatures, defaults, caller publication, complete graph selection and existing lower source helpers are mapped. Exact case2, stale predecessor assertion, legacy variants, destination owner admission and different-discriminator fixtures are explicit. No execution, native/SDK proof or approval occurred. All four accepted descendant cardinalities and noncoextensive exact-destination semantics are explicit. No new material product choice is raised by the inspected contract. Root owns canonical adoption, workflow validation, any consolidated material choice and final implementation/qualification.

## Canonical adoption and current scope

Adopted by Codex as a draft on2026-11-09 under the user's all-open-issue direction. All eleven active designs require contract closure and approval before implementation. F-X284 opening review remains first. No claim, successful reproduction, build, timing/native observation or completion is recorded. Scope includes Issues424/430/437/445/446 and every open PR if one appears on refresh. Issues264/281/377 remain excluded,381 stays in S97, and the earlier Q-S961-01/Q-S961-02 are answered by the user, without approving unproved implementation. Issue446 closure requires F-X291/F-X292/F-X293/F-X294 actual acceptance.

## D292-1 design correction

The independent semantic advisory at `.claude/scratch/S96.1-design-inputs/design-closure/notes-thread-review-1/REPORT.md` identified an impossible global-order promise for independently ranged imported replies. Step6 and the repeated acceptance/test statements now define exact-destination boundary groups and preserve physical order within those groups. This is a technical contract correction, not an executed fixture or implementation fix. The original finding remains recorded. No public signature, imported cardinality or selected destination changes.

## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the concrete source repair and its exact local/final obligations. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.

## Local implementation checkpoint, 2026-11-10

The approved contract and Status remain approved. Local implementation items above are complete. The final mixed scoped/native/full item remains unticked because final acceptance has not run. Earlier draft and preparation wording is historical, not the current execution state.

Actual predecessor evidence retains ten Native semantic REDs, three installed Python semantic REDs and two CLI semantic REDs. The second CLI result is the explicitly reviewed direct companion on the successful old CLI producer, not a claimed run of the corrected Rust harness. The initial shared local-namespace fixture admission failure, CLI output-sentinel setup failure, compiler failures and initial Clippy failure remain recorded separately. A later ordinary DEV candidate exposed a real symbol-prefix no-op failure, which was corrected under A292-6/A292-7 without changing reader admission or the complete all-paragraph reference scan.

Current local evidence consists of eleven affected Native passes, including the two new physical-boundary cases and nine earlier controls, plus the explicit fourteen unchanged-path prior observations. It is not a fresh twenty-five-test run. Affected Native and binding checks, strict Native Clippy and formatting pass on the reviewed source. Fresh ordinary DEV wheel and complete installed RECORD, payload and actual import admission qualify fifteen installed Python passes. Two current CLI tests and scoped strict integration Clippy pass. The same frozen S0 produces identical twelve-member packages and marker, parent and metadata graphs across Native, Python and CLI. The current Native output was sealed at actual execution, without backdating the older late admission. Independent microscope pass1 reports zero defects, smells and nits.

Local observations and exact source, artifact, command, profile, result and failure custody are in `.claude/scratch/F-X292-scoped-verify.json` and the preserved implementation packet. The DEV wheel enables debug assertions and supplies functional evidence only. Public signatures, source budgets, destination rules, legacy shapes and D292-1 remain unchanged. The HLD worklist is implemented. Canonical F309 registration and other later append-only records must be preserved during integration.

Final debt remains A292-8 actual pinned Word open, Save As and reopen on the exact current qualifying thread bytes, imported representatives and complete SDK validation with all errors retained, including Word-saved bytes. Final integrated optimized ordinary artifacts, complete installed Python3.9 and3.12 suites, typing and stubs, hash and pixel corpora, archive and packaging checks, applicable WASM, security and supply chain, hosted CI, and the approved full regression and differential union remain pending. Original numerical/performance and memory obligations keep their existing owners and protocols. No final native/schema parity, rendering baseline, Issue446 closure, provider completion, Done status or delivery-ledger credit follows from this local checkpoint.
