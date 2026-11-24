# F-X384 current contract, pass 2

**Reviewed**: Independent design-contract assessment of the sole revision3 draft, including its retained original acceptance contract and revision2 mechanism. This is not an implementation microscope or an approval.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The draft still has explicit factual prerequisites to contract closure.

## State and source

Read the latest normal handover in `.claude/scratch/F-X384-progress.md` first, then the complete sole plan, prior current-contract pass1, canonical guidance and applicable current source. The plan is 64671 bytes, SHA256 `8fd3aa228182e132c5a605bae16573cfbdbad4cf64357b6528f0515ca59548c4`. The progress record is 9279 bytes, SHA256 `df3b1ac0d7b28c1684a6887d2dea80a96d75f98ee66b667d16de57fd5cf1d0ce`. I did not author this revision.

The canonical branch is `sprint/s96.1`. Its pre-review status contains an unrelated untracked F349 review, which this pass neither changes nor adopts. F384 remains pending and unclaimed at `docs/sprints/CURRENT_SPRINT.md:124` and `docs/sprints/BACKLOG.md:984`. The plan explicitly remains draft at `.claude/plans/F-X384-design.md:3` and denies implementation or approval at `:8`.

Ordinary source bytes match the current handover pins:

| Canonical source | SHA256 |
| --- | --- |
| crates/rdocx/src/comparison.rs | `35e27199c76efec7b2690cd47aab7bc31fbfaa797f25b3281451add46e1b1d8c` |
| crates/rdocx/src/document.rs | `7e1abb0b5e5fd250d092a284e19a244c293e92741e30489574ec04d7c959f8a8` |
| crates/rdocx/src/style.rs | `b91c02d8dde42e45f1554ea80d71d835ee48e710d1bc82447df8f4e976cb265d` |
| crates/rdocx/src/revision.rs | `b6256e5506ef8026a78d50010d590dc549d7913a72078a6bb5b74dbfc5450c18` |

No compiler, test, executable helper, controller, saved binary, process investigation or historical mechanism was run or inspected. No held or retired worktree was accessed. Source inspection does not establish executed branch selection, measured storage or runtime first-error equivalence.

## B1 context and clone custody

The proposed borrowed styles pair has actual immutable owners: `Document.styles` is `Arc<CT_Styles>` at `crates/rdocx/src/document.rs:8439`, while `comparison_input` prepares staged inputs at `crates/rdocx/src/comparison.rs:3453`. The three production Metadata initializers are at `:1228`, `:1367` and `:22041`. The literal census also finds seven test constructions. Plan `:246` retains the inner options lifetime, role association, explicit test choice and dropping Metadata before replacing its owning documents. No borrowed frame reference or public signature is required by that design.

The owned paragraph-property slots and map-membership distinction at plan `:248` retain a real absent parent separately from unavailable context. Existing paragraph source admission at `crates/rdocx/src/comparison.rs:11130`, actual result-wrapper preparation at `:21968` and descendant preparation at `:10850` provide concrete places for the proposed inheritance. A synthetic wrapper must reuse the outer physical paragraph slot. A real nested paragraph establishes its own context. The proposal does not infer context from equal text or a default paragraph.

Plan `:250` preserves existing cardinality, kind and source-owner checks before binding context and requires reverse cleanup on error. Existing `FieldCloneBinding` at `crates/rdocx/src/comparison.rs:11884`, Field clone checks at `:11901`, selected-run binding at `:11954`, control clone binding at `:11997` and reverse unbinding at `:12047` support that concrete extension. Saving prior format membership can represent context-only run/control bindings without inventing Field occurrence facts. Actual implementation must preserve those existing error and cleanup boundaries.

The pure effective-property callable at plan `:252` follows the current cascade at `crates/rdocx/src/style.rs:1014` and paragraph-mark/direct merge order at `crates/rdocx/src/document.rs:48790`. Exact direct Option state and source residual facts remain separate from effective values. No alternative cascade, new public API or assumed equality of style IDs is selected.

## B2 value and independent guards

Plan `:256` and `:258` keep concrete owned value atoms, Unicode scalar positions, exact formatting/source keys and ordered barriers. Missing qualification returns the old continuation, while actual checked errors remain errors. The producer routes retain actual physical association before value comparison. The current inline-control publisher obtains real run/source vectors before clone work at `crates/rdocx/src/comparison.rs:19627`. The Field-result publisher prepares both models, verifies outer roles/story and admits both source paragraphs before its inner comparison at `:21968`.

The new private records and project_source_body operand/output at plan `:260` and `:275` are substantive storage for the legacy signature and an independently qualified value view. The exact current caller census agrees: guard at `crates/rdocx/src/comparison.rs:9538`, Alignment calls at `:9738` and `:9754`, and tests at `:28763` and `:28791`. Alignment receives None and retains its content/property observations. The design does not require a public facade, trait or generic parameter.

The existing guard first snapshots the real model, walks source/Field/graph facts, and projects its separate cleaned model at `crates/rdocx/src/comparison.rs:9434`. The current project_source_body performs its own properties-only snapshot, empty-property source observations and legacy projection at `:9884`. Plan `:277` preserves those original operations before optional value normalization and reuses the same empty-property identities. Qualification remains tied to actual input owners before analysis-clone changes. A cleaned or detached clone address alone cannot stand in for an actual source binding. No analysis clone becomes a publisher or source authority.

Plan `:279` requires typed-key agreement even when legacy strings match and retains exact hosts, Field facts, metadata and property markers. This addresses the current separate equality components at `crates/rdocx/src/comparison.rs:8883` and `:8943`. GuardField capture at plan `:281` uses the actual existing `graph_owner` preparation at `:10790` before that temporary paragraph drops, including its physical-run fallback. It explicitly retains the existing display-segment and recursive Field reads. This is a concrete capture boundary, not authorization for a second getter or a producer Boolean passed to the guards.

## B3 textbox policy and B4 errors

Current main comparison calls compare_body at `crates/rdocx/src/comparison.rs:1433`. The paired publisher enters project_paired_textboxes only inside ignore_formatting at `:24084`. Its eight operands and Result<bool> at `:24339` match the proposed final private enum operand at plan `:287`. The added policy has a named current consumer and does not alter public ComparisonOptions or overwrite edited formatting.

The existing paired helper supplies real raw/typed selections, boundaries, qualified host paths and metadata checks at `crates/rdocx/src/comparison.rs:24339`. Its nested comparison, temporary-ID transport, actual selected resolution, leaf restoration and held-state checks remain visible at `:24534` through `:24680`. Plan `:289` requires read-only admission before a new-domain decision and leaves unknown or unproved hosts on the old continuation. Plan `:291` retains the complete mandatory transport before selecting original bytes and relies on actual faithful-publisher equality at `crates/rdocx/src/comparison.rs:24119` for the no-op result.

The independent guard requirement includes complete selected-source bytes outside proved textbox intervals, rather than relying on a drawing signature that omits raw XML. Plan `:200` and `:287` retain that distinction and the guard's own Document/styles/source. The old IgnoreFormatting policy remains separate. No current default-host runtime admission or read/error characterization is established by these source facts.

## Acceptance and remaining closure

All original A384-1 through A384-12 remain present at plan `:99` through `:110`. The full five-owner denominator and default plus Run/Word/Character modes remain mandatory. The in-plan E1 through E11 matrix at `:301` through `:311` retains real text/direct-format edits, both exact destinations, independent guards, source/owner/namespace/Field barriers, imported empty states, ignore policy, atomic refusal, reopened lifecycle and actual reader obligations. Mutants at `:313` retain meaningful semantic failures and exact restoration. Actual revision membership remains independent of empty diagnostics.

The HLD impact still lists the five existing files at plan `:150` through `:154`, and the registered HLD14 scope at `docs/hld/14-development-backlog.md:10453` retains all five owners and source/read preservation. No new public API, module, flag, grammar, relocation permission or global Field equality is selected.

Plan `:240` reconciles current provider status while retaining formal Depends on none. Plan `:242` and `:323` require actual A3/A10 provider assessment before approval or claim if a genuine missing F385/F387 capability is needed. F388's pending same-file callable/publication changes must be reconciled against its integrated source, preserving its actual deleted-leaf and retained/later-owner records, as plan `:293` requires. This review does not grant a worker or compiler lease.

The unresolved facts at plan `:320` through `:323` are explicitly unobserved prerequisites: actual routing/effective parents/guards for literal fixtures, Field capture and cleanup feasibility, default-host admission versus old first errors, and required real-edit provider availability. Source/type/borrow implementation and its runtime qualification remain due. Their explicit pending status is not a newly observed product defect. The unticked closure/characterization/implementation steps at plan `:331` through `:333` remain appropriate.

Under `.claude/WORKFLOW.md:86`, design approval still requires callable and evidence closure. This clean source-contract assessment does not complete the missing characterization, approve the plan, establish genuine LOCAL provider readiness, or claim RED/GREEN or final acceptance. Final external oracles and full integrated gates remain pending under `.claude/WORKFLOW.md:29`.

## Categories and end

Defects: 0. Smells: 0. Nitpicks: 0. No additional contradiction was established in the reviewed private context, value, guard-output, caller, ownership, ordering, preservation or acceptance contract. Only this review file was written. The review pass ends here.
