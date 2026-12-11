# F-X380 contract review pass 1

**Mode**: independent design contract review
**Verdict**: 1 defect, 0 smells, 0 nitpicks
**Recommendation**: revise D1 before approval

Reviewed the entire sole plan `.claude/plans/F-X380-design.md`, SHA256 `1766de085aee83bc2e2f6512912aa5d888426c0dcd2823808f1274694e102d17`, against current canonical importer source, registered F380 scope and the entire current F378 provider contract at SHA256 `5c72764ef54cae69baba43b2830e9b63d845bb20c5cb5e889266e4f1b21f79d3`. I did not author F380. F378 has a clean independent contract pass but remains unapproved and its LOCAL remains unexecuted. F380 remains pending at `docs/sprints/CURRENT_SPRINT.md:120` and `docs/sprints/BACKLOG.md:978`.

Applied the canonical workflow, design closure, risk-routing and composition requirements. Source inspection is not evidence of public admission, runtime behavior, semantic RED or provider completion. Existing unrelated working-tree changes were left untouched.

## Defects

### D1, Initial union seeding conflicts with the promised unchanged allocation prefix

**Contract citations**: `.claude/plans/F-X380-design.md:62`, `.claude/plans/F-X380-design.md:80`, `.claude/plans/F-X380-design.md:90` and `.claude/plans/F-X380-design.md:142`.

The proposed mechanism feeds H/F-only dependencies into the original pruning seed, preserves source definition order, and retains maps from the existing style and numbering allocators. It also promises unchanged old MergeN choices and no renumbering of the successful body/note/comment prefix. These requirements do not compose through the specified existing helpers. The missing decision is how to separate the previously selected allocation prefix from newly selected H/F-only definitions before invoking those helpers.

A concrete style case follows directly from current code. Let the old body select source style A, with a different destination A, and let a selected header exclusively use a nondefault source style AMerge1 that is absent from the destination. Before H/F seed expansion, pruning removes that header-only definition at `crates/rdocx/src/field.rs:7219`. The old collision helper's used set then contains retained source and destination IDs at `crates/rdocx/src/field.rs:7412`, so its first available replacement for A is AMerge1 at `crates/rdocx/src/field.rs:7448`. Under the proposed initial union seed, the retained header definition now occupies AMerge1 in that same used set. The unchanged helper therefore chooses AMerge2 for old A, even if the header definition is iterated after A. Retaining the resulting map does not preserve the old map. Nor can the header keep the raw AMerge1 identity if that identity is already owned by the preserved old A copy.

The analogous numbering boundary is also concrete. Pruning preserves the physical order of retained instances and abstract definitions at `crates/rdocx/src/field.rs:7222`. The merge allocator visits incoming abstract definitions in that order at `crates/rdocx/src/document.rs:52088` and incoming instances at `crates/rdocx/src/document.rs:52114`, reserving new IDs at `crates/rdocx/src/document.rs:52100` and `crates/rdocx/src/document.rs:52135`. A newly retained H/F-only definition occurring before an old selected definition can consume its next allocation first. The existing one-pass union map cannot itself establish the unchanged old allocation prefix promised by A2 and the ordered-work section.

**Required revision**: choose a concrete bounded prefix/suffix preparation and allocation sequence within the existing helpers. Retain the actual old selected closure, successful results, maps and allocated names/IDs, then add genuinely new H/F dependency work with its own collisions against those completed results. Define how the final single map is joined without rerunning old allocations, cascading source-name replacements or discarding transitive style/list dependencies. Preserve actual Source operations and first errors while doing so. Alternatively, explicitly adopt a same-owner compatibility change and reconcile the current F378 prefix contract before approval. A general instruction to stop for a later amendment when incompatibility is found at `.claude/plans/F-X380-design.md:151` does not resolve this already identifiable conflict.

Strengthen existing C-CONFLICT/C-CHAIN/C-NONCASCADE predicates at `.claude/plans/F-X380-design.md:236` with the AMerge1 case and a source-order-interleaved H/F-only abstract/instance case. Bind the old body map and resulting body references literally as well as correct new-owner references, so complete but differently renumbered output cannot satisfy the preserved-prefix promise. These can remain bounded subcases of the existing24rows. Qualify their actual integrated F378 Base admission and old Results before calling any failure semantic RED. No runtime result is claimed by this static counterexample.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other contract assessment

The F378 interface is otherwise concrete and matches current provider intent. F380 consumes the real StoryId/part/XML roster before pruning at `.claude/plans/F-X380-design.md:53`, rather than discovering owners again or inferring them from destination names. Q118 in `.claude/plans/F-X378-design.md:219` supplies that interface and its actual G/N/S proof obligations. The preparation pin in F380 predates the current Q120 extension, but is explicitly a preparation identity subject to current-Base reauthentication. No current provider completion is asserted.

Retaining the style helper's actual map and the existing returned numbering map is the appropriate dataflow once D1's allocation phases are resolved. The current style helper creates replacements at `crates/rdocx/src/field.rs:7411` and applies linked style/numbering references at `crates/rdocx/src/field.rs:7471` and `crates/rdocx/src/field.rs:7498`. The actual numbering result is obtained at `crates/rdocx/src/field.rs:6965`. Source-owned template numbering retains the checked identity/error path at `crates/rdocx/src/document.rs:52007`, rather than receiving new IDs or fabricated Generic None provenance.

The reuse contract explicitly includes owners considered for reuse, rather than only fresh copied_stories. Existing reuse selection is at `crates/rdocx/src/field.rs:6515` and fresh-story classification at `crates/rdocx/src/field.rs:6582`. The proposed final-reference comparison, immutable existing owners, appended fresh allocation, retargeting and final opaque-target check at `.claude/plans/F-X380-design.md:121` through `.claude/plans/F-X380-design.md:138` address that boundary. Own relationship authority, F318 bookmark precedence and F378 note/comment transformations remain separate from the style/list map.

The consumer table covers General, Python, independent/combined/nested rich operations and both actual template paths. The Some and None calls exist at `crates/rdocx/src/document.rs:54121` and `crates/rdocx/src/document.rs:54152`. Python's argument checks, staged import and publication remain at `crates/rdocx-py/src/document.rs:14498` through `crates/rdocx-py/src/document.rs:14520`. The plan retains real Source edit paths, single publication, held/source/unrelated-owner controls and original external/opaque policies. It does not take F378's newly selected note/comment dependency work, F381's modern metadata transport or F374's Native caller policy.

The matrix has exactly24named rows. It distinguishes both selected owners, definition conflict policies, transitive and simultaneous mappings, safe reuse versus fresh copy, repeated consumers, real Source branches, aliases, unrelated stories, existing refusals, late failure and first error. The planned graph/effective-property observations are correctly distinguished from application rendering, installed Python and final union evidence. D1 requires stronger literal allocation-prefix predicates within that matrix, not another test binary or expanded framework.

## Remaining gates

D1 requires sole-plan revision and another independent contract pass. F378 contract approval is also required before dependent approval. F380 implementation remains blocked on actual approved F378 LOCAL execution, scoped evidence, clean independent microscope and integrated provider ancestry. Base admission, fixed24rows, meaningful compiled mutations, installed binding lifecycle, schema/Word/rendering, original Source/resource budgets, immutable49baselines and final sprint gates remain pending.

Only this review report was written. No Source, plan, scratch, shared status or evidence was changed. No F348 worker or target was accessed. No scripts, tests, probes, Cargo, policy suite, formatter, cleanup, commit or remediation was run. Review pass ended.
