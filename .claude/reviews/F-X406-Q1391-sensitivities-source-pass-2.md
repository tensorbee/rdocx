# F-X406 Q1391 sensitivity baseline rebase, source pass 2

Verdict: **0 defects, 0 smells, 0 nitpicks**.

This affected review covers only rebasing the five sensitivity proposals onto the common Q1405 witness baseline. The substantive policy and deciding-assertion assessment in `.claude/reviews/F-X406-Q1391-sensitivities-source-pass-1.md` carries forward. I did not author this successor. My older F406 test authorship does not supply independent approval of unchanged legacy tests.

## Authentication and exact reconstruction

I authenticated HANDOVER `fbe5128ca9086ef3ea9f8714fc81dd87c9d4aeeb53204f2b1ce8db4248d4c488` and all15 payloads against manifest `381d8493bfed5d99a5e052eb55dee909ef0386b53802aee123d327bfd9bcccc3` in `.claude/scratch/F-X406-Q1391-sensitivities2-20261129`. All10 SOURCE-PINS match their actual bytes, including the canonical plan and independent witness review. The14 predecessor,28 production and15 witness payloads also authenticate.

All five before/restored pairs now equal comparison `7268829bf295564d61737fcf1d5e1bf0e2dfa21c91348ee0e59aae6e5631c58c` and revision `590b5635f3f561d38d2b2f0c2f9b52b0a023fab36a44cc61191342cad5504d33`. I applied every forward and inverse patch in memory, checking exact context and hunk lengths. Every reconstructed mutant size/hash matches MUTANTS.json. Every inverse restores the complete declared beforeimage. All ten patch files are byte-identical to sensitivities1.

| Mutation | Changed full-image SHA-256 | Verified predecessor relationship |
|---|---|---|
| K1 | `5bb0b3fe317be823cc4576e26ec99325ccb08c5a65da41b9cbec661e6f7d0aa0` | Removing only the exact seven-line witness recovers the entire prior mutant. |
| K2 | `8869c84a08e9439a0f082ea624bc279275e559b4660de4cf9737f974bb0090f7` | Mutant revision is byte-exact predecessor. Only its comparison companion is rebased. |
| K3 | `be0320e61a7bb0dcb2a9b772c64610714c986a77197266570ccc7d15aef98428` | Removing only the exact seven-line witness recovers the entire prior mutant. |
| K4 | `0be4beff2205b92488ab6018f5d16d155dbd2662db8b2dcbbe6c3c9c60cff83d` | Entire before/mutant/restored pair is unchanged from the predecessor. |
| K5 | `f2a2621334a2c0b0ade79b7e432a611e8f711765a079d09e0dad48e97905f4f7` | Removing only the exact seven-line witness recovers the entire prior mutant. |

The comparison member of every mutated pair contains exactly one byte-identical witness block. Removing that block from the unmutated witness recovers comparison8319f694 entirely. The rebase therefore changes no policy, literal expectation, setup, selector, case label, graph, observer or work rule. These are the distinct relationships declared at `.claude/scratch/F-X406-Q1391-sensitivities2-20261129/HANDOVER.md:7` and independently reconstructed here.

The original proof-count assertion remains at `.claude/scratch/F-X406-Q1405-direction-witness1-20261129/comparison.rs.candidate:64362`. The retained direction proof-set assertion is at `:64529`. The exact OLD Result assertion moves seven lines to `:64642`. The packet correctly distinguishes baseline citations from line numbers after applying a mutation at HANDOVER `:11`. K3's temporary flag and both bypass hunks remain exactly reviewed, and the inverse removes the flag completely. No test weakening accompanies the common baseline.

## Execution limits

This closes only the split-baseline preparation issue. HANDOVER `:15` retains actual healthy FIXED qualification on7268/590 and a separate Root execution grant. Root reports that private BODY1, explicitly selected with --ignored, completed successfully with both cases complete. Other bodies and the actual healthy direction witness remain pending at this review boundary. I did not inspect an unsealed running cohort or infer its remaining outcomes.

No mutation has run. The prospective direction proof failure remains distinct from a possibly unchanged public graph. Compiler, catalogue, setup, unrelated assertion and aggregate exit101 cannot supply semantic kill credit. Actual admitted cases, deciding assertions, complete child-END receipts and full source/config restoration remain required for each later run.

No preparation script, source mutation, compiler, native binary, Word action or target operation was executed. Only this review was written. The source rebase grants no healthy cohort, mutant, LOCAL or final acceptance credit. Review ends here.
