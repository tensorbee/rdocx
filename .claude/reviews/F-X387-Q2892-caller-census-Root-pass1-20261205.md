# F387 Q2892 caller census correction review

Defects: 0. Smells: 0. Nitpicks: 0.

Review phase ENDED. This pass assesses the different-author census correction, not the structural implementation or its compiler outcome.

Authenticated all17 proposal2 manifest members. The exact forward diff removes only revision.rs908 from Q2628. The selected Control parser remains the nine-argument definition at content_control.rs4184 with its sole actual caller2803. Revision908 resolves to its separate six-argument parser2762 and must remain untouched. The correction and resolution evidence are in CORRECTION.md:3 and RESOLVED-ARITY-CALLERS.json:92 under `.claude/scratch/F-X387-STRUCTURAL-LINT-CONTRACT-PROPOSAL2-Q2892-20261205`. Root independently traced these separate definitions and calls before adoption, retained at Q2892 in the existing plan. The actual different-author structural source review also checks101 migrations and the unchanged Revision caller.

The corrected census decreases102 to101. All other20 selected sets remain unchanged, including the distinct Body2, Cell3, Row3 and Table4 groups. ALL21-RECHECK.json retains the original and mechanical argument-vector checks. CONTRACT.md remains byte-exact SHA7287f499. No signature, alias, error order or borrow boundary is changed by this census successor. This review supplies no compiler, lint or test pass. Actual64858 separately failed on the observer alias lifetime and remains failed.
