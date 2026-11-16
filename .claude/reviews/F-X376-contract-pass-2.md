# F-X376 contract review, pass2

## Verdict

0 defects, 0 smells, 0 nitpicks. The revised contract is suitable for INT
approval. This is an independent design review, not implementation acceptance,
a Source grant or completion of the F379 provider gate.

Reviewed the entire sole plan at SHA-256
`b0b00a49e48fb71de0049bf77b9270efb31ce213e95073880c279911b6652539`,
pass1 at SHA-256
`4c943b79d12b35c853c95c9679100ca8a123c7a73b6b967bad2c4a5989934ff3`
and Q-S961-INT-121 at
`docs/hld/14-development-backlog.md:10248`. All twelve preparation pins in
the revised plan match the current files. F376 remains pending in
`docs/sprints/CURRENT_SPRINT.md:116` and
`docs/sprints/BACKLOG.md:970`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Contract assessment

Pass1 D1 is addressed by a concrete selected-source/current-projection
conjunction, rather than typed equality or an unspecified future opacity
mechanism. The selected physical owners are rank20 `modeled_xml` records,
the whole `CT_DocDefaults::source_xml` wrapper and each selected conditional
`raw_xml` wrapper. Their real capture/projection paths are present at
`crates/rdocx-oxml/src/styles.rs:433`,
`crates/rdocx-oxml/src/styles.rs:696` and
`crates/rdocx-oxml/src/styles.rs:2253`. The plan's selection table at
`.claude/plans/F-X376-design.md:190` checks preserved source even after a
typed clear, distinguishes authored source absence from ambiguous source,
and rejects duplicate physical owners rather than borrowing the writer's
last-occurrence choice at `crates/rdocx-oxml/src/styles.rs:192`.

The finite source grammar at `.claude/plans/F-X376-design.md:205` defines
expanded namespace identity, actual local bindings, permitted wrapper
attributes/siblings, direct-child selection, duplicate owners/children,
order, Start/Empty parity and failure-to-retain behavior. It deliberately
allows namespace-only declarations without allowing arbitrary producer
attributes. Its selected sourced subset is narrower than the unchanged
direct typed helper, and that conservative boundary is explicit at
`.claude/plans/F-X376-design.md:240`. The justification aliases agree with
`crates/rdocx-oxml/src/shared.rs:18`. Boolean lexical forms are bounded rather
than inheriting the fallback for unknown strings at
`crates/rdocx-oxml/src/shared.rs:60`. Numeric uncertainty retains and adds no
conversion policy. Current typed properties remain independently required,
as specified at `.claude/plans/F-X376-design.md:262`, so neither stale clean
source nor a typed clear of opaque source authorizes destructive removal.

A8 and T9 to T11 at `.claude/plans/F-X376-design.md:355` and
`.claude/plans/F-X376-design.md:378` require actual equal-typed clean/opaque
sources, clean sourced positives for every selected layer, aliases,
duplicates and edits after import. The original combined F293 control uses
alignment, spacing, indent, keep, direction and bold at
`crates/rdocx/src/table.rs:3957`, all compatible with the chosen finite
ordinary source forms. These are future qualification requirements, not
observed GREEN results.

The context proposal at `.claude/plans/F-X376-design.md:87` uses existing
handle lifetimes and concrete readonly styles/settings borrows. Its
constructor inventory matches Document direct/related/local seams at
`crates/rdocx/src/document.rs:39446`,
`crates/rdocx/src/document.rs:42644`,
`crates/rdocx/src/document.rs:43056`,
`crates/rdocx/src/document.rs:43271` and
`crates/rdocx/src/document.rs:43338`, the HTML facade at
`crates/rdocx/src/html.rs:3869` and nested construction at
`crates/rdocx/src/table.rs:2952` and
`crates/rdocx/src/table.rs:2999`. Forwarding through Row/Cell preserves
document context while reading the selected inner table's own current style.
No public context API, cloned styles or cached decision is required.

Complete-chain proof is explicitly stronger than the truncated result of
`crates/rdocx/src/style.rs:1070`. Current defaults, selected paragraph/table
chains, conditional layers, missing/cyclic/ambiguous context and unused
styles have distinct dispositions at
`.claude/plans/F-X376-design.md:141`. Explicit style and numbering state,
including cancellation/unresolved metadata, retain conservatively without
requiring a rendered-number resolver.

The merge-only boundary preserves the existing comparator, finite F293
helper, span and strict omissions at
`.claude/plans/F-X376-design.md:78`. Actual merge selection, candidate
content, checked width and publication order remain grounded in
`crates/rdocx/src/table.rs:1490`. The Native retained-section result and
Python existing section-owning refusal are separate requirements. The
actual binding staging, returned-owner preparation and commit/install path
is at `crates/rdocx-py/src/table.rs:2352`, and the plan preserves its first
errors and atomicity at `.claude/plans/F-X376-design.md:320`.

The genuine LOCAL F379 barrier at
`.claude/plans/F-X376-design.md:526` requires actual Native aggregates,
physical constructor integration, installed Python, unchanged controls,
meaningful restored mutants, scoped/HLD completion and an independent clean
implementation microscope before normal preparation/integration. Only the
integrated source ancestor with that gate actually passed can unblock F379.
It retains final Word/schema, Source/resource, immutable hash49, runtime,
SemVer/CI and F286 qualification debt. This matches the provider-prefix
exception at `.claude/WORKFLOW.md:35` without treating design approval as
implementation readiness.

## Limits and handback

No source, scratch, status or other record was changed. No scripts, tests,
Cargo, target/artifact probes, process probes, formatting or cleanup ran.
Fixture admission, borrowing/type checks, Base RED, fixed GREEN, mutants,
installed binding outcomes and final qualification remain unperformed by
this review. Only this report was written. Review ownership returns to INT.
