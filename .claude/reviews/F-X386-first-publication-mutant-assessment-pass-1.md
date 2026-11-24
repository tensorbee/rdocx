# F-X386 first publication mutant assessment pass 1

Bounded M07 branch, output and ordinary error assessment. No execution or source changes performed.

The retained M07 variant is exactly the first literal right_source to left_source substitution in paired_run_replacement. Its SHA256 is `a7984d8b8dc0b30be562aa9487ad7423cff4f232d3bb66c56967bd49408b11fc`, against baseline `35e27199c76efec7b2690cd47aab7bc31fbfaa797f25b3281451add46e1b1d8c`. Both selected mixed/controlled bodies passed after successful compilation. This is a real survivor with zero kill credit, as recorded in worker `.claude/scratch/F-X386-mutants1/M07/RESULT.json:1`.

## Bounded output equivalence

When ignore_formatting is true, both baseline and M07 pass None at the changed argument. This is the only branch that can set projected true at worker `crates/rdocx/src/comparison.rs:24083`. The first publication's output is consumed for projected equality only at `comparison.rs:24123`. Thus the mutation cannot change that consumed output.

When ignore_formatting is false, projected remains false. The changed first publication still executes with Result propagation at `comparison.rs:24107`, but its successful string is shadowed by the unchanged second publication at `:24151`. The final inserted wrapper uses the second string at `:24183`. The first publisher receives shared metadata, and IdAllocator.generated takes shared self at `:800`, without allocating revision IDs. The output route therefore supplies no successful ordinary XML discriminator for this exact operator. Passing further successful lifecycle bodies would not strengthen that branch proof.

The approved table nevertheless requires right_source in both non-ignored publications at `.claude/plans/F-X386-design.md:178`. That is a literal source-role contract. The successful-output redundancy does not authorize changing it or removing the first call.

## Ordinary error limits

The first call is not dead Result evaluation. Baseline right_source invokes compose_run_property_source, while mutant left_source can select the same-source patch branch at `comparison.rs:14223`. Composition can refuse incompatible retained children or attributes for absent/Empty destinations at `:13325` and `:13342`. Publication also performs source-root, raw occurrence and final namespace checks at `:14263`, `:14429` and `:14467`. IdAllocator.generated can return a namespace closure error at `:815`.

The unchanged second publication retains the real right-source composition check, but that alone does not prove identical first errors. The mutant's earlier patch/content/root processing can run before the second call reaches a refusal that the baseline first composition would have emitted. The first and second calls also receive destination_parent versus revision_parent. No supplied actual witness establishes that competing ordinary errors are jointly reachable through public prepared input, and no source proof establishes their universal exclusion. I therefore do not claim universal Result equivalence or invent a malformed fixture kill.

## Recommendation

Keep M07's actual survivor and restoration receipts. Record the proven successful-output equivalence for this exact substitution and branch structure, without counting a kill. Do not expand successful-case sweeps or alter production solely to make this redundant output discriminator fail. M08 remains the separate active final-output source discriminator and needs its already selected absent/Empty/paired lifecycle qualification.

If the contract requires a non-equivalence verdict for M07's first-error behavior, that portion remains open. A meaningful additional discriminator must first qualify a public prepared paired input with an actual right-source absent/Empty refusal and a distinct competing earlier source/publication error, then compare exact error kind/message and unchanged state. A helper-only fabricated RunSource or an unqualified setup refusal would not discharge it. No such candidate is established by this bounded review, so the existing evidence cannot award that credit.

Product defect findings: 0. Structural smells: 0. Nitpicks: 0. Scope excludes resource counters, allocation budgets and timing. This report does not close the entire mutation criterion or any remaining gate.
