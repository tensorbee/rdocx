# F-291, scope reopen, pass 11

**Reviewed**: Working diff on `sprint/s99` at `9df99d28bad32a6052cef9a8f68d9d15258dd579`. Six tracked changes, 234 insertions and 20 deletions. Diff SHA-256 `024921382d111af0912101d4b5a72d7db182a8821a3db73dbec993b9474298e2`.

**Implementer**: Codex, sprint integration session.

**Reviewer**: Codex, independent catalogue session.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

Zero findings.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Resolved findings and checks

- Pass 10 D1 is resolved. The guard requires an actual ancestor checkpoint that changes the provider plan, both sprint ledgers and a provider metadata review. The prior handoff must carry the precise F-ID, Base, Head, Branch and sprint-final-acceptance checkpoint fields. Both ledgers must carry the provider's completed row at that checkpoint. The guard archives the distinct worker, integration and checkpoint identities. See `scripts/sprint_workflow.py:4342` and `scripts/sprint_workflow.py:4360`.
- The actual Git handler accepted `c4cc3cb68120f94d1fbf3f31418606067549fa80` with the genuine F-291 worker Head `a5871b25ac25fd13255aa4caa24e1603021ba283` and integration `0ff07dc8ed0161f58c6477ce3db4e63a8568e908`. Substituting the integration as worker Head or supplying descendant `9df99d28b` as the checkpoint was refused. Separate controls refused a mismatched Base, missing worker handoff, prior full verification, prior sprint review, a caller-supplied Head and an ordinary transition out of completed. The genuine case preserved the unrelated running F-294 record. These checks substituted an isolated state and intercepted its write.
- The targeted reopen, live capability-owner and capability matrix tests passed. The reopen test covers an active consumer, stale worker facts on a blocked consumer, caller overrides, inconsistent historical facts and inherited checkpoints. See `scripts/test_sprint_workflow.py:13154`. `git diff --check` passed.
- The approved Q-S99-04 plan requires reversible full-grid geometry and linked resolution by any constituent. It preserves the existing splittable-span path and defers downstream dependence until the expanded provider clears the local gate. Native full-grid comparison and integrated final acceptance remain pending. See `.claude/plans/F-291-design.md:55`, `.claude/plans/F-291-design.md:89` and `.claude/plans/F-291-design.md:97`.
