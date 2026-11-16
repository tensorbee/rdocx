# F-X379 contract review, pass1

## Verdict

0 defects, 1 smell, 0 nitpicks. The proposed mechanism and acceptance contract
are coherent. Reconcile S1's contradictory provider-readiness text before
approval. F376's actual completed LOCAL provider remains required before claim.

Reviewed the entire sole F379 plan at SHA-256
`a874444108ab96060e15c51f20ba468a05e931be3bfb5635ad7c595850cd2a81`,
the approved F376 plan at SHA-256
`9e54ec48b1f716652643a57d416727fb0f7b91224c326c0ee0f48b9dc3431029`,
its independent contract2 and the current affected source. All seven product
preparation pins match current files. F376's original b0b00a49 design identity
is historical reviewed content, not its current approval-metadata hash.
No execution or implementation acceptance is inferred.

## Defects

0 defects.

## Smells

### S1, Q121 still records an unresolved provider contract after its approval

`.claude/plans/F-X379-design.md:428` says the F376 Q121 amendment awaits
independent contract pass2 and approval, and that F379 cannot approve against
that unresolved provider. This contradicts the revised readiness at
`.claude/plans/F-X379-design.md:12` and the dependency section at
`.claude/plans/F-X379-design.md:229`, as well as the actual approved status at
`.claude/plans/F-X376-design.md:3` and completed independent review at
`.claude/reviews/F-X376-contract-pass-2.md:5`.

The open-question row is part of the machine-consumed contract. Its stale
approval blocker obscures the distinction between provider design approval,
which exists, and implementation/LOCAL completion, which remains pending.
Update this same Q121 row to the actual approved contract2 disposition while
retaining the actual completed/integrated provider prerequisite before claim.
This is metadata reconciliation, not a new Source or acceptance requirement.

## Nitpicks

0 nitpicks.

## Mechanism and evidence assessment

The three destructive production calls are exactly the span true-mode call
at `crates/rdocx/src/table.rs:2306` and the omission false-mode calls at
`:2208` and `:2226`. The finite direct classifier at
`crates/rdocx/src/table.rs:1012` remains the first necessary condition.
The plan's additional context condition at
`.claude/plans/F-X379-design.md:139` cannot broaden either direct domain.
It leaves nonconsuming edits/restoration unchanged and preserves candidate-only
publication and the established operation error at that admission position.
The explicit ordering qualification at
`.claude/plans/F-X379-design.md:221` correctly allows the new nonempty refusal
to precede an old later topology failure without moving earlier guards.

Sharing only F376's context proof is appropriate. Its concrete current
styles/settings borrow, actual inner table properties and selected-source/current
conjunction are retained at `.claude/plans/F-X379-design.md:97`. The helper
does not substitute merge's discard policy for strict omissions. Operation-local
lazy reuse at `.claude/plans/F-X379-design.md:148` expires at return and still
checks each current physical target through the original direct classifier.
Conservative cancellation/unresolved/opaque/duplicate/current-edit dispositions
are explicit and agree with the approved F376 context contract.

The proposed visible witness is source-supported: the cascade at
`crates/rdocx-layout/src/style_resolver.rs:486` includes docDefaults, table
properties and default paragraph chains. Numbering generation at
`crates/rdocx-layout/src/engine.rs:12665` has no nonempty-run prerequisite,
and the marker is emitted at `:12764`. The plan separately qualifies a resolved
positive decimal marker and zero-run target rather than claiming every
conservative refusal has visible ink.

Actual positioned evidence is specified at
`.claude/plans/F-X379-design.md:287`: bundled deterministic layout, nonempty
glyph/positive advance, physical cell association, accumulated group transform,
Base loss, fixed refusal preservation and saved/reopened output. This is
consistent with `crates/rdocx/src/document.rs:55089`,
`crates/oxml-layout/src/output.rs:508` and the actual glyph fields at
`crates/oxml-layout/src/output.rs:219`. The marker's missing direct source
span is disclosed. None of this evidence is claimed performed.

Python's real coordinate normalization and staged span publication at
`crates/rdocx-py/src/table.rs:637` and `:1137` are mapped to actual installed
calls and held/fresh refusal state. Native omissions use read/resave evidence
without inventing a Python setter. The required F376 LOCAL checkpoint,
independent implementation review, scoped evidence and integrated ancestor
remain explicit at `.claude/plans/F-X379-design.md:229`. Original ordinary
F293, F375 boundary and F376 merge controls, meaningful restored mutants and
all final schema/Word/runtime/Source/resource/hash/CI/SemVer riders remain due.

## Limits and handback

This review performed read-only inspection and wrote only this report. No
Source, scratch, status or other record changed. No scripts, tests, Cargo,
policy, process/target probes, formatter, cleanup or commit ran. Fixture
admission, actual Base/fixed markers, installed behavior and provider completion
remain pending. Review ends here and ownership returns to INT.
