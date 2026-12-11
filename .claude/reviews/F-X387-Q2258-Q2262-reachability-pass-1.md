# F-X387 Q2258 and Q2262 production reachability pass 1

## Result

1 defect, 0 smells and 0 nitpicks. Q-S961-INT-2271 is a factual contract-premise defect: the claimed selected publication-effects handback through paired textbox projection is unreachable in the frozen production call graph. This is not a failing product runtime claim. No source or contract remediation occurred in this review.

## Immutable basis and scope

Read first `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2270/HANDOVER.md`. All19 actual array-manifest members were authenticated. Manifest SHA-256 is `a974caec01b77850a0ea6719b864a914bb2dcc169ebec3aa39b616b8968e3ca7`.

All C citations expand to `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2270/comparison.FINAL.rs`, 4691285 bytes, SHA-256 `9c924488f3ddf6d4ee7451ce0fc24b21a5602dbf62e0581544edcc1afe471c4e`. The paired facade is the same packet's `revision.FINAL.rs`, SHA-256 `c7c202af076c48418d42e6d77fd2f6e2cc10b5c9fc416df5c5a0ec0b5b6f2488`.

The bounded audit covers production Metadata construction, all publication-effects mutation and transfer sites, all local ComparisonOptions construction/assignment, and the complete production entry and recursive edges into story/body and paired textbox projection. The production region ends before the test module at C:53768. Tests were examined only to distinguish a forced capture from a production counterexample. No moving source or newer contract was substituted.

## Q-S961-INT-2271: the required Some projection premise contradicts production activation

Primary citations are `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2270/comparison.FINAL.rs:48217` and `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2270/comparison.FINAL.rs:51711`.

The sole independent production creation of Some publication effects belongs to the cached-result Metadata whose options have just been forced to `ignore_formatting=false`. The sole production caller of `project_paired_textboxes` requires that same borrowed Metadata's options to have `ignore_formatting=true`. The frozen code has no production transition from the former state to the latter. Consequently a requirement to carry already selected Some effects through the latter cannot be satisfied by an existing production path without changing activation or option semantics.

### Complete construction and propagation proof

`Metadata` is private, with `options: &ComparisonOptions` and `field_publication_effects: Option<FieldPublicationEffects>` at C:2264 and C:2286. The option's formatting flag is an ordinary bool, not mutable shared state. There is no Metadata Default/Clone implementation or other production constructor.

| Production constructor | Option source | Publication-effects state |
|---|---|---|
| Comment compatibility probe, C:2828 | Original public options reference | Explicit None at C:2846 |
| Main and related-story operation, C:2974 | Original public options reference | Explicit None at C:2992 |
| Cached Field result, C:48218 | Local clone at C:48213, forced false at C:48217 | Fresh Some at C:48240 |

The complete publication-effects access scan finds no additional independent Some creation. `begin_output_batch` at C:30759 takes the existing parent and only creates a child Some inside `if parent.is_some()`. `finish_output_batch` at C:30769 restores that same parent. Append, bind, suffix transport, policy rollback and effect storage do not create capture from None.

Nested cached Fields do not provide a counterexample. They recursively create another local Some/false result operation. At C:48378 they transfer the completed execution to their caller through `record_field_execution`. That function returns immediately when the caller's destination is None at C:30880. It never promotes the true/None outer Metadata to Some. Where the caller is already Some, it is itself in the false-options cached-result class.

The complete production option scan finds one assignment to ignore_formatting, the false assignment at C:48217. The local ComparisonOptions literals at C:26141, C:34904 and C:37356 alter granularity and retain the rest of the source options. They are used by signatures or attributed units, not substituted into the Metadata of a selected projection. There is no assignment to metadata.options, inner.options, self.options or the whole borrowed Metadata that introduces a true/Some state.

### Projection and call graph

All five production callers of `paired_run_replacement` are C:36954, C:37798, C:40568, C:44835 and C:45184. They forward their executing Metadata. The function first routes a pair of actual Fields to `compared_run_xml` at C:51684. For other runs, the projection block requires ignore_formatting at C:51711 and both actual sources before its sole production `project_paired_textboxes` call at C:51721.

For a true-options public operation, that caller's capture starts None and remains None across output batching. The nested comparison in `project_paired_textboxes` at C:52465 receives this same true/None operation. Local cached-result comparisons reached inside it may independently create Some/false children, but they validate and transfer back to the unchanged true/None caller as described above.

For a false-options cached-result operation, its real capture can reach ordinary, complex, granular and inline-control publishers. The projection block is skipped. Neither clone operations on source facts nor leaf_capture and paired_field_story changes at C:52460 change its formatting flag or promote the projection caller's capture.

No concrete production counterexample was found. A test can explicitly construct true/Some Metadata through the helper at C:54266 and C:54276, or directly request a facade numeric receipt. Those remain useful helper controls. They do not establish the production activation premise or justify a forced Some whole-pipeline gate.

### Direct Q2258 consequence and limit

The two production compare_body calls are the main operation at C:3083 and compare_story_inner_impl at C:4777. The main root inherits None. All compare_story_inner entry calls are the public/related/owned/footnote routes at C:3023, C:4333, C:4475 and C:10373, plus recursive textbox handling at C:4681. Its implementation's recursive masked calls at C:4606 and C:4737 preserve the same Metadata. The only additional entry into that implementation is project_paired_textboxes at C:52465, already shown to have None. There is no call from the cached-result fresh Some entry into body/story traversal that bypasses the incompatible projection guard.

Thus the publication-effects Some handback at the body/story ancestor layer is also not a current production obligation arising from that proposed textbox route. This conclusion does not classify every table, row, cell or control helper as inactive. `compare_paragraph` can delegate to controls, and `compare_control_content` has real table/row/cell cases at C:44678. Any such helper reached from a supported cached owner needs its own real caller condition. No healthy cached paragraph, inline control, scalar, whole-field or nested execution route is waived by this finding.

### INT recommendation

Reconcile the Q2258/Q2262 contract and caller census with this actual activation proof before requiring further downstream Some handbacks. Require complete numeric/source handbacks at genuinely reachable selected production consumers. For the paired projection and normal body/story routes shown above, record the exact inactive observation reason while preserving their old output, source choices, options, errors and IDs. Independently determine which retained ancestor helpers are still needed by actual cached-owner descendants, rather than using the assumed drawing-host route as their justification.

Do not enable publication capture on main/related Metadata, change the cached-result formatting policy, add a new activation domain, or force Some in a test merely to make the old premise true. Those would be semantic or resource-scope changes, not evidence that this frozen contract premise was correct. Existing facade and transport helper controls can continue to establish their own bounded behavior, with their evidence kept separate from production gate coverage. Preserve historical source and runtime evidence. Any implementation or canonical adjustment belongs to a separate normal remediation step after this report ends.

## Findings and limits

- Defects: 1, Q-S961-INT-2271, contract premise and reachability classification.
- Smells: 0.
- Nitpicks: 0.

No Cargo, runtime, formatter, target, process, controller or held-tree action occurred. No source, progress, canonical or status file was changed. This audit provides no whole-feature acceptance and does not close unrelated Source/context, normalizer, provider, resource or final obligations.

END.
