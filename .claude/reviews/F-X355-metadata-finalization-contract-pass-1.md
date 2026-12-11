# F355 metadata finalization contract pass 1, Q573

Defects: 0. Smells: 0. Nitpicks: 0.

The finite Q573 policy consistently selects needed metadata failure after reached old fallible work and required cleanup, but before final live installation or success delivery. It preserves the explicit successful-file-write tradeoff and does not imply that private transport or caller wiring is implemented.

## Scope and independence

Root authored this finalization/reconciliation policy. I did not author it. My adjacent group/reborrow proposals and previous Q567 reviews remain disclosed context, not independent certification of their unimplemented source.

Read the current governing scope/A7/resource clauses, Q567 mirrors, Q573 and current progress, plus narrowly relevant ordinary save/to_bytes/template/control commit source. Ordinary Rust was read statically. No source, plan, progress, status or runtime changed. No Cargo, target, helper/script, controller, process evidence, held tree or stopped path was accessed. Only this report was written.

## Reconciliation and actual frontiers

The governing scope now distinguishes historical publication refusals from new observation/group metadata failure. A7 retains historical live-state guarantees while expressly preserving reached old work/I/O for the new metadata boundary. The resource row likewise states that distinction. Q573 supersedes the former reading that a live install must precede metadata selection merely because it followed the old successful Result. Sources: `.claude/plans/F-X355-design.md:32`, `.claude/plans/F-X355-design.md:77`, `.claude/plans/F-X355-design.md:87` and `.claude/plans/F-X355-design.md:818`.

The revised Q567 finalization paragraph is identical in the sole plan, progress and both shared mirrors. It requires old fallible work and cleanup first, then metadata before final install/success. It retains old package/writer/callback/I/O/reopen precedence and forbids treating preparation or intermediate reopen success as the public boundary. Sources: `.claude/plans/F-X355-design.md:764`, `.claude/scratch/F-X355-progress.md:588`, `docs/sprints/CURRENT_SPRINT.md:3781` and `docs/sprints/BACKLOG.md:3834`.

Actual save performs staging and optional reopen, then package.save, then conditionally assigns the candidate. Q573 places the new check after that old fallible I/O but before the assignment or final Ok. Thus the file may already be written when new metadata failure is returned, while the candidate is not finally installed into the live receiver. The policy explicitly disclaims file rollback and unchanged side effects. Sources: `crates/rdocx/src/document.rs:30744`, `crates/rdocx/src/document.rs:30748`, `crates/rdocx/src/document.rs:30750` and `.claude/plans/F-X355-design.md:816`.

Actual to_bytes similarly writes the package before conditional live installation and byte delivery. Its existing work observation also precedes that installation. The selected check can preserve those reached effects while withholding final candidate install and successful bytes. For normalized=false, there is no install to guard, but the same selected needed-fault decision still precedes the old Ok. Sources: `crates/rdocx/src/document.rs:30991` through line31003 and `.claude/plans/F-X355-design.md:816`.

The changed template path finishes fallible part publication and prepare/reopen, explicitly drops evaluation, then calls the infallible commit_template. That is a concrete cleanup-before-commit boundary matching Q573. The unchanged branch returns its count earlier and requires its own actual cleanup/metadata delivery wiring, rather than pretending the changed commit path was visited. Sources: `crates/rdocx/src/template.rs:3227`, `crates/rdocx/src/template.rs:3231`, `crates/rdocx/src/template.rs:3233`, `crates/rdocx/src/template.rs:3234` and `crates/rdocx/src/document.rs:54425`.

Control filling validates input, applies each requested change to a candidate, then prepares/reopens before final commit_staged_mutation. That commit performs the final receiver assignment. Nested setter calls inside the batch demonstrate why an internal helper must retain typed metadata until the larger old operation finishes: a premature metadata Err could otherwise skip a later old missing-tag or preparation error. Q573/Q567 expressly retain exact private carry as a gate and do not claim those helpers already exist. Sources: `crates/rdocx/src/content_control.rs:157`, `crates/rdocx/src/content_control.rs:173`, `crates/rdocx/src/content_control.rs:175`, `crates/rdocx/src/content_control.rs:179`, `crates/rdocx/src/document.rs:29889` and `.claude/plans/F-X355-design.md:766`.

No needed fault follows the old final commit/success path. A needed fault is selected before that final live action, without moving an old fallible error earlier or reclassifying callbacks. This changes the previously open infallible-install placement explicitly. Opening observation and outer producer boundaries remain separate. The actual needed/discharge facts, unchanged branches, lease lifetimes and typed carry on both old outcomes remain source qualification, not newly established defects merely because the policy leaves them open. Sources: `.claude/plans/F-X355-design.md:816` and `.claude/plans/F-X355-design.md:818`.

## Findings and limits

No defects, smells or nitpicks found in this finite policy. No full callgraph, private helper availability, source/runtime success, rollback guarantee, provider readiness or formal/final acceptance follows. End review without remediation.
