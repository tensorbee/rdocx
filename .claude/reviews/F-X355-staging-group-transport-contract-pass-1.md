# F355 staging group transport contract pass 1

Defects: 0. Smells: 0. Nitpicks: 1.

The finite Q567 owned-copy/deferred-failure policy is coherent at its stated scope. Correct the one source anchor below. Exact private caller/consumer/reset plumbing remains explicitly unqualified, not a newly demonstrated defect or full wrapper/provider acceptance.

## Scope and independence

Template/Root authored Q567. I did not author that policy. My adjacent root-group/reborrow proposals are disclosed context and are not independently reviewed or adopted by this report. Q566's private invariant policy is outside this pass.

Read the applicable scoped-birth HANDOVER, current Q567 progress, sole-plan final Q567 section and narrowly relevant canonical ordinary clone/reopen/save source. Ordinary Rust was read statically. No source, shared plan, progress, status or runtime changed. No Cargo, target, helper/script, controller, process evidence, held tree or stopped path was accessed. Only this report was written.

## Finding

### N1. The exact save I/O anchor points one line after the call

`.claude/plans/F-X355-design.md:758` attributes actual package I/O to Native document.rs30749. That line begins the normalized-state installation condition. The actual `candidate.package.save(path)?` is at `crates/rdocx/src/document.rs:30748`. The same source anchor is mirrored in `.claude/scratch/F-X355-progress.md:582`.

Correct the two numeric anchors to30748. The selected ordering and deliberate write-success-before-metadata-error tradeoff remain unchanged. This is a citation nit, not an observed I/O, state or runtime defect.

## Finite policy assessment

The actual clone_for_staging returns Self and shares the existing Parsed record, so adding a public error return or treating immutable Parsed sharing as mutable group transport would be wrong. The policy instead selects a fallible owned group copy, preserves current None and carries a scalar first-cause failure without sharing mutable links or adding a strong model snapshot. It explicitly counts traversal, reserve/capacity, Weak operations and simultaneous storage rather than treating new metadata as free. Sources: `crates/rdocx/src/document.rs:27842`, `crates/rdocx/src/document.rs:27853` and `.claude/plans/F-X355-design.md:760`.

Once copying fails, a document-wide debt is consistent with losing the per-root transport evidence. Removing one root is insufficient to prove all missing associations unnecessary. Keeping the actual-needed consumer observation allocation-free and forbidding automatic discharge/reindexing during replacement or reopen avoids manufacturing authority from a new graph. The exact needed/discharge producers remain required before approval. Sources: `.claude/plans/F-X355-design.md:762` and `.claude/plans/F-X355-design.md:766`.

The complete-old-public-root boundary is materially later than clone or preparation success. Actual save prepares, may reopen, writes the package, then may install the candidate. Actual to_bytes likewise may reopen, writes the ZIP and may install normalized state. Returning the new metadata error only after the complete old root deliberately permits those successful effects. The policy acknowledges this and does not promise rollback or unchanged side effects. Sources: `crates/rdocx/src/document.rs:30744`, `crates/rdocx/src/document.rs:30748`, `crates/rdocx/src/document.rs:30750`, `crates/rdocx/src/document.rs:30991` and `.claude/plans/F-X355-design.md:764`.

Consuming reopen constructs a different Document through actual reread or ZIP/read work before reinstalling carried scan/block state. The policy correctly requires typed debt transport or complete proved retirement across that boundary. Existing cache installation does not by itself transport the proposed groups or discharge their debt. Sources: `crates/rdocx/src/document.rs:31363`, `crates/rdocx/src/document.rs:31380`, `crates/rdocx/src/document.rs:31393`, `crates/rdocx/src/document.rs:31424` and `.claude/plans/F-X355-design.md:762`.

Internal helpers also cannot expose the new failure merely because their smaller work succeeded. saved_package currently extracts only the staged candidate's package, and larger public operations can contain serialization/reopen work. Q567 expressly requires substantive private typed transport through the actual larger old Result, forbids public-helper flattening and message recovery, and leaves exact signatures/callgraph qualification open. That is an honest implementation boundary rather than an available helper claim. Sources: `crates/rdocx/src/document.rs:30968`, `crates/rdocx/src/document.rs:30982` and `.claude/plans/F-X355-design.md:766`.

## Disposition

Return N1 for Root registration and separate correction. No other defect, smell or nitpick found in this finite policy. Public/provider/formal status, exact source plumbing, complete error characterization, full wrapper/COW/emission qualification and final gates remain unchanged. End review without remediation.
