# F346 instruction-result node source, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Read lower-observer-instruction-result-source/HND.md first, then the selected current F346 contract, Q579 correction, source ownership/cost/first-stage records and complete changed-source diffs. I authored the adjacent earlier arena implementation but not this proposal, source or tests. This assesses only the new instruction-owned result-descendant continuation, without recertifying the earlier implementation or runtime.

The packet is .claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-instruction-result-source. Its manifest684eb3303be79d8d65d0491235839490b7317f6626d432dbbd6e304a4ea5b349 and all31 listed members were verified. Source citations below abbreviate that packet's exact text.fixed.rs as S, hash a0ddc45c4b16d8b5a6a5fe62319a77fe4bc3d6325d50c990ef382cd75364695a. Cited anchors were checked against the actual numbered image, including every ANCHORS.json entry.

Ordinary source and packet metadata were read. No source mutation, Cargo, target access or runtime occurred. Only this report was written.

## Ownership and failure assessment

The handle derives Debug only at S:15194. Debug-only InstructionPart at S:32423 owns it through NestedObserved at S:32428. Cloneable InstructionOperand at S:32432 still carries only text or an occurrence index. No handle is copied by syntax classification or embedded in the semantic Field.

The slot table at S:15214 stores ready occurrences as an outer Some and retains a genuine unobserved child as Some(None). Recording at S:32600 follows the actual fields.push at S:32596. Materialization takes the actual Field at S:32455 before consuming the matching metadata at S:32459. Consume at S:15260 takes the outer slot exactly once, records missing/reused slots as first Pending, skips accepted growth for an inner None and reserves fallibly for actual observed handles. First-name omission remains in the actual classifier at S:32616. This does not infer consumption from equal values or cloned indexes.

The substantive node constructor at S:15385 captures result_slots before appending accepted instruction handles. Appending uses the existing checked count/width growth and fallible slot reserve at S:15352. Failure returns before parent-link/node commit. Older/unattached child checks at S:15409 and node reserve precede parent assignment at S:15435 and node insertion at S:15437. Both cache take and reattach reject slot >= result_slots at S:15460 and S:15488. Instruction suffix entries therefore cannot become canonical cached-child slots.

Valid-close construction at S:16508 moves the owner's own batch, canonical result slots and actual consumed instruction handles into one node. The same handle moves to the actual instruction handoff at S:16528, result slot at S:16536 or completed group. No descendant-row flattening or second annotation handle is introduced. Invalid parents drop positives without replacing actual semantic ownership.

The old parser, summary, construction, transfer, splitter and registry Results retain their actual order. Final runs.splice is S:16918, followed by node publication at S:16922. Global Pending is tested only after old paragraph construction succeeds at S:22265. Metadata growth failures stop new positive accumulation without clearing Pending or skipping old semantic work. The flat arena and existing iterative publisher at S:15508 retain unreachable nodes until teardown, without a recursively owned observation tree or cleanup allocation.

## Images, controls and costs

Before is e0445e50. Diagnostic a3266b8b is verified as literal before plus the common new helper/test insertion. Fixed is a0ddc45c. Diagnostic/fixed complete test modules compare byte-exact. Their918287-byte original suffix matches before exactly, preserving all14 prior observers and old assertions. Document before/diagnostic/fixed are byte-identical b8c41608. Core621 preservation remains the packet's retained immutable scope, not fresh live-tree execution authentication by this review.

The positive at S:33018 first compares ordinary parsing, establishes actual IF and two consumed Nested PAGE owners, then uses S:32984 to require each actual canonical cache's valid FORMTEXT grandchild. Distinct addresses and equal decoded names precede exact physical row/name assertions. The omitted-name and enclosing-decline bodies at S:33078 and S:33099 establish actual no-typed-root/fallback premises before zero rows. All three use real parser input without fabricated Field, Source, Pending, quota or branch selection. These premises remain UNCOMPILED and UNEXECUTED. A real constructor or premise failure must remain its first failure, not be relabeled RED or repaired by weakening input/assertions.

COST.md counts changed occurrence widths, accepted/suffix reserves, the result_slots scalar, parent checks, newly reachable traversal/output work, delayed Strings/capacities and existing infallible semantic carrier allocations. No allocator observation, identical allocation frontier, total linear bound, measured peak or funding result is claimed.

No concrete source defect was identified in this finite continuation. Actual compiler/borrow/strict qualification and genuine diagnostic/fixed execution remain later Root work. Complete-result-in-instruction still requires its own accepted-model/transfer proof. Non-Run/control/hyperlink/revision geometry, full inventory, actual fault production, B2/provider/formal/final gates remain open. No source authority or readiness is inferred from this assessment.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The finite source review ends with this report.
