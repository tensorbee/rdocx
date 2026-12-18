# F-X425, Resolve Word round-trip preservation for moved comment threads

**Status**: completed
**Sprint**: S97
**Size**: M
**Depends on**: F-X292

## Problem

On Word 16.115.3 the original root/reply pair survived. The S96.2 Issue #446 update says Word flattened a grandchild in the broader case and dropped a parent in an imported case, also in untouched controls. The current `comments.rs` already carries local source behavior.

## Spec reference

HLD10, comment-thread moves and anchor contract. HLD12, Checked Word comment moves. F-X292 A292-1, A292-3 and A292-8. Issue #446 body SHA-256 `c59b37f750d0b5309af6eef6e811641d6755cb24ef1a949f0d98a31e9c76541b`, comment `7754219905`.

## Approach

Recover the same original case, nested grandchild with siblings and full-range imported case. Freeze qualification artifacts using actual Word build, SDK version and byte hashes. Compare graph, anchors, physical range/ref markers and metadata before and after separate edited and untouched native saves. Preserve failed observations. Any move-specific difference requires a design revision and causal repair.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Move and source deletion | `Document::move_comment`, `move_comment_to_text`, Python APIs and `rdocx comment move` | F-X292 transitive root ownership, destination and anchor rebasing | Moved/untouched, fresh/reopened, native-saved |
| Graph custody | `word/comments.xml`, extensions, anchors, references and metadata | Compare parent relationships by stable identity | Before/after paired Word saves and exact SDK artifacts |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Original case | After moving to `bearing positions` and deleting the old source, the rdocx-emitted document preserves the anchor, edge and metadata. Word save and reopen must preserve the anchors and edge. Record Word's lexical metadata normalization as an observation. | Reporter case 2, F-X292 and HLD14 F-X425 | A425-1 |
| Imported/nested | Baseline rdocx output retains supported exact anchors and transitive edges. Any Word normalization needs observed equality with untouched control for the specific edge or marker and explicit acceptance. | HLD10 and Issue #446 follow-up | A425-2 through A425-4 |

## Dependency readiness

F-X292 done. The retained S96.2 producer used Word 16.115.3 build 26112915 and SDK 3.0.1. The ten file digests in `/tmp/rdocx-s962-moved-thread.doiUFS/native-comments.jsonl` match the files. Its receipt digest is `f931a718cbb18182ea78c7e8f3e519ff25bdd109258dd07d2ce296a146bb38bc`. Both moved and untouched nested documents change Cy's parent from A to R, and both imported copies change Ben's parent from Ada to no parent. Word writes empty initials where the reporter and nested inputs omitted them. Word renumbers the untouched imported pair differently from the moved pair. Match fixture comments across each save by their unique author and text and check that all range and reference IDs resolve to the matching comment after renumbering. The published observations are historical. The final acceptance needs the exact comparable outcome on S97 or an applicable evidence adoption under the approved contract.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A425-1 | Reporter two-comment move and remove-old-source | rdocx preserves both IDs and metadata. Word save preserves both logical comments, their parent edge and anchors, with all physical marker IDs resolving to the correct comment. | Native, Python, CLI, Word | `comments::tests::fx292_issue446_thread_move_then_delete_old_source`, `test_issue446_move_root_thread_then_remove_old_source` | Word and SDK |
| A425-2 | Grandchild and siblings, moved and untouched | Retain supported graph and anchors. The approved exception is Cy's parent changing from A to R in both copies, with each copy preserving its anchors and other parent edges. | Native graph, Word | `comments::tests::fx292_direct_story_move_selects_transitive_sparse_graph_only` | Word/SDK and exact matched control under Q-S97-07 |
| A425-3 | Imported full-range reply, moved and untouched | Retain complete supported range/reference and parent. The approved exception is Ben losing Ada as parent in both copies, with each copy preserving its anchors and physical marker resolution. | Native graph, Word | `comments::tests::fx292_full_child_wholly_before_root_keeps_boundary_group_order` | Word/SDK and exact matched control under Q-S97-07 |
| A425-4 | Word-edited and untouched outputs for all rows | All SDK errors retained, any move-specific loss fails | SDK, Word, Native | Validate marker inventories | Separate Office2019/2021 SDK and Word receipts |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Root/reply vs 3-level graph with siblings | Exact edge set and anchors preserved | Count-only smoke passes flattening |
| C2 | Moved and untouched imported full-range pair | Comparable exact normalization attribution | Product-specific loss hidden by only observing the changed file |

## Rejected alternatives

Excluding grandchildren or imported full-range replies would remove published acceptance criteria.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx --lib -- comments::tests::fx292_` and exact Python reporter case | Existing support and representative native controls |
| Final | differential | Word open/save/reopen for moved and untouched copies, SDK 3.0.1 Office2019/2021 `MaxErrors=0` before and after | Compare exact normalized edges, markers, anchors and package validity |

**Test gate**: differential.

## HLD impact

- `docs/hld/12-testing-strategy.md`

Revise the plan and HLD10 only if actual accepted preservation policy changes.

## Risk routing

External oracle, XML placement and consumer consistency, with issue/body pin. SDK, Word, installed Python and CLI tests and deterministic hash. No public signature change.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [x] Find and pin exact fixtures. Run current local cases. Preserve every output and explicit native acceptance decision. Remediate a genuine move-specific defect separately.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
| Q-S97-07 | F-X425 A425-2 and A425-3 | Accept only Cy changing parent from A to R and Ben losing Ada as parent when the same change occurs in the untouched controls and each copy retains its own expected anchors. All other edge and marker checks still apply. | Answered by the user on 2026-12-16, conditional on matching S97 evidence |
