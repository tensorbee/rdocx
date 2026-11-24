# F355 private group-copy carry contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed Template's bounded progress proposal and Root's selected Q575 reconciliation. I contributed earlier serialization callgraph analysis and adjacent lower read-root work, but did not author this carry proposal or Root's selection. Those earlier contributions are comparison inputs, not independently recertified here. Read ordinary source and current plan/progress. No source or shared record was changed. No Cargo, target, runtime, network, process inspection, helpers, controllers, scripts, held trees or stopped experiment were accessed.

Inputs at assessment: sole F355 plan `88c73581`, progress `3abe4338`, canonical Native document `6ba15d67`, template `fe5af81c` and content_control `153fa31e`. The selected final Q575 section governs over the progress table's earlier proposal-only wording.

## Bounded assessment

The concrete carry contains a first producer-tagged Size/Allocation cause and a separate monotone actual-needed fact. It contains no model, Weak, Source identity or public error classifier. Same-chain state is retained across caught old errors rather than being inferred from their payloads. This is coherent within the expressly bounded same-Document succession. See `.claude/scratch/F-X355-progress.md:733` and `.claude/plans/F-X355-design.md:935`.

The proposed private mutable out-parameter can survive both old outcomes without changing their Result types. The existing borrowed cores return owned values or scalar outcomes, so a local old-body closure can end its mutable work borrow before recording candidate state. staged_current_output must retain its local candidate until that recording, rather than moving it into an Ok tuple first. saved_package must record before extracting the package. These are substantive requirements in `.claude/scratch/F-X355-progress.md:790` through `:798`, grounded in the actual candidate creation and extraction at `crates/rdocx/src/document.rs:30968` and `:30986`. They do not require a generic wrapper or public callback.

Consuming reopen requires the caller-owned accumulator outside the consumed Document and input-state recording before consumption. Actual reread/write/open and subsequent identifier/numbering/cache operations remain old work with their original short circuits. Only a genuine same-chain successor may inherit the input debt. New-state capture on all internal open/reopen outcomes and exact replacement association remain source obligations, not supplied by a nominal scalar type. See `.claude/scratch/F-X355-progress.md:800` and `crates/rdocx/src/document.rs:31363` through `:31426`.

The Q575 byte-production factoring closes the concrete intermediate-finalization contradiction. Current save_as_package_class calls public to_bytes_as at `crates/rdocx/src/document.rs:29994` before later write_atomic_file. The selected substantive private core must contain the actual class preparation, package writing and byte validation already present at `:29963` through `:29984`, accept the carry and leave finalization to each actual public root. This retains both real consumers without copying the writer or skipping the later file error. The governing choice is explicit at `.claude/plans/F-X355-design.md:933`.

For saves_as, separate self and other accumulators avoid combining one Document's failure cause with another's needed fact. Actual self-first package preparation/reread or ZIP writing and subsequent other work remain ordered at `crates/rdocx/src/document.rs:30765` through `:30784`. The final selected section explicitly requires the first needed fault in self-then-other order only after complete old success, debug agreement and receipt cleanup. That resolves the earlier proposal's unselected ordering sentence without asserting universal cross-Document merging. See `.claude/plans/F-X355-design.md:935`.

The public finalization boundary matches Q573: old fallible work and required cleanup first, then needed metadata selection before final live installation or success. save may already have written the file at `crates/rdocx/src/document.rs:30748`. to_bytes writes and accounts bytes before the install at `:31001`. Template cleanup at `crates/rdocx/src/template.rs:3234` must precede new finalization, and the unchanged branch at `:3227` needs that cleanup before its own success boundary. The control transaction's combined prepare/commit expression at `crates/rdocx/src/content_control.rs:179` requires the stated separation before commit. No rollback or unchanged-file guarantee is implied.

## Explicit limits

This is a coherent bounded contract, not available source or full caller coverage. Exact crate visibility, template lifetimes, all internal serializer callers, consuming helper handbacks, debug-reference paths, recovered errors, sibling-chain selection and genuine needed/discharge producers remain open. In particular, current saves_as debug reference calls public to_bytes at `crates/rdocx/src/document.rs:30794`, so their eventual private routing/error policy must be reconciled rather than assumed solved. The proposal explicitly retains that work in `.claude/scratch/F-X355-progress.md:817` through `:823`.

Lower observation Pending and F353 producer metadata remain separately owned and must not be folded into this group-copy cause by error inspection. No allocator, full B1/B2, Source, funding, provider, public API availability or formal/final approval follows. No concrete finding in the selected finite contract.

Pass ended. No remediation performed.
