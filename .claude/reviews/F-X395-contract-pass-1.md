# F-X395 design contract pass 1

## Verdict and disposition

1 defect, 0 smells, 0 nitpicks. Keep the design draft until the projection-shape compatibility contradiction below is resolved in a distinct normal design revision. Preserve the required nested-link and semantic coverage. Do not impose identical internal run shapes where the existing modes already differ.

Read the complete sole F-X395 plan, Q357 story, the actual diagnostic output, cited HLD10 text and link editing contracts, existing accepted projection and control/revision helpers, HTML paragraph joins, EPUB inventory/render paths and relevant layout join consumers. No candidate execution, build, test or source change occurred. Only this report was written. Held worktrees were not accessed.

## Defects

### D1. Required nested field expansion contradicts the unchanged run-shape promise and its risk rationale

The design requires direct SdtContent::Run items containing unchanged simple fields to use paragraph-style expansion at .claude/plans/F-X395-design.md:51. It also replaces the default mode's separate run-only path with the recursive projection policy at .claude/plans/F-X395-design.md:49. However, its consumer map promises no run-sequence or count changes at .claude/plans/F-X395-design.md:71, and its layout restriction is justified solely by link metadata not changing shaping inputs at .claude/plans/F-X395-design.md:128. Those promises cannot all hold for the specified mechanism.

Today the default-mode control collector retains SdtContent::Run as one run at crates/rdocx-oxml/src/text.rs:18097. The boundary-preserving collector does the same at crates/rdocx-oxml/src/text.rs:18299. A direct inline control holding one simple Field run with two result runs, such as literal `!` followed by linked `x`, therefore contributes one Field-containing run through those branches. The proposed per-run helper expands it into the two result runs so a hyperlink can cover only `x`. This is an intentional projection-shape change needed by the proposed nested-link repair, not merely a descriptor appended to an otherwise identical vector. Default-mode revision/control traversal can also gain wrapper expansion under the shared recursive policy.

The changed view has real consumers beyond HTML link syntax. Accepted layout paragraph joining takes accepted_view into its carried paragraph at crates/rdocx-layout/src/engine.rs:5289. Its content-offset policy distinguishes Field content from ordinary special-character content at crates/rdocx-layout/src/engine.rs:2875, and join insertion uses projected run positions at crates/rdocx-layout/src/engine.rs:159. These citations establish a compatibility concern, not a claim that a rendered layout regression has already been observed.

Before approval, acknowledge which accepted projection shapes may intentionally change and preserve the physical handle/path inventory separately. Specify compatibility observations for accepted characters, effective properties, field/current-cache semantics, drawings and the affected joined coordinate consumers on a nested inline-control or revision field whose result has multiple runs. Reconcile the consumer-map and layout-risk statements with that actual mechanism. Either qualify the expanded shapes with discriminating controls or choose a mechanism that satisfies the narrower promise. Keep both-mode link preservation and nested owner coverage. Do not solve this by waiving those inputs or demanding the same run count across the old modes.

## Other contract assessment

The link registry and child append mechanism are concrete and can preserve full HyperlinkSpan descriptors while rebasing ranges. The chosen first-covering-span and enclosing-link precedence is explicit and does not rely on label equality or claim external parity. Both projection modes, direct fields, wrappers, controls and accepted revisions are named. Empty children and invalid span indexing are addressed without adding fallible public getters. See .claude/plans/F-X395-design.md:31, :47, :49 and :53, and crates/rdocx-oxml/src/text.rs:11444.

The EPUB inventory correction is necessary and correctly scoped. referenced_hyperlink_ids currently reads original paragraph links, while render_paragraph_projection reads accepted-view links. The existing relationship map retains its external hyperlink kind and URL checks. HTML paragraph joins already offset child hyperlink ranges. See crates/rdocx/src/epub.rs:1901, :2519 and :460, and crates/rdocx-html/src/lib.rs:212.

The plan preserves source and scalar authority, existing physical run handles, read-only export and the explicit exclusion of simple-field inner links from story-link mutation. A1-A8 and C1-C9 include meaningful relationship-backed output, distinct destinations, outer precedence, deletion policy, joins, snapshots/current reads and save/reopen. Those remain valid implementation obligations. HLD10 confirms the editing exclusion at docs/hld/10-bindings-spec.md:1924 and the distinct text versus run-handle scope at docs/hld/10-bindings-spec.md:157. No additional product question was identified in the adopted preservation or enclosing-link policy.

## Counts and remaining evidence

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

F337 provider ancestry must be repinned at implementation. F349's bounded successes remain separate from F395. Actual F395 Base RED/fixed GREEN, both-mode owner and metadata tests, real EPUB output, source/read-only witnesses, mutants, full unchanged composition and exact character controls, scoped verification, independent microscope and final integrated riders remain unperformed. Their pending status is not an additional design finding.

Review ended after this report. No remediation or plan edits were performed.
