# F409 scoped-checks method pass1

Defects:1. Smells:0. Nitpicks:0.

Independent text-only assessment of `.claude/scratch/F-X409-scoped-checks-preparation1-20261204/HANDOVER.md` and its complete RUN.py, with the actual Q2432 source metadata and existing F410 two-child pattern. No helper, tool, compiler, target, artifact or runtime operation was executed. No product/source verdict is supplied.

## D1. HLD metadata schema makes the initial guard fail before either check

`.claude/scratch/F-X409-scoped-checks-preparation1-20261204/RUN.py:18` groups CONFIG30.json and HLD5.json into one dictionary iteration. Line19 calls `.items()` on each. The actual frozen HLD5.json is a list of records, beginning with the path-bearing object at `.claude/scratch/F-X409-Q2432-ROW-BOOLEAN-FIXTURE-APPLIED1-20261204/HLD5.json:1` and `:3`. CONFIG30 remains a dictionary.

The first guard executes before evidence-directory creation at `.claude/scratch/F-X409-scoped-checks-preparation1-20261204/RUN.py:22`. It necessarily raises AttributeError on the HLD list, before FMT or CLIPPY. This prevents the promised two-check protocol from starting. The HLD iteration must use its actual record path/schema while preserving all five byte/hash checks. No source or metadata correction was applied in this review.

## Scope and unaffected observations

The selected commands at `.claude/scratch/F-X409-scoped-checks-preparation1-20261204/RUN.py:23` cover workspace format checking and all-target/all-feature linting for the three changed Rust crates, with locked/offline/jobs2 and warnings denied. This matches the format and changed-crate lint portion of `.claude/commands/verify.md:101` and `:103`. A failed first prerequisite stops the second child at RUN.py:28. The earlier F410 pattern has the same bounded two-command shape at `.claude/scratch/F-X410-scoped-checks1-20261204/RUN.py:9`.

The helper compares source8, progress, plan, worker HEAD, staged index and live GLOBAL/same-F409 pointers at RUN.py:13 through21. Its two commands and repeated guard are at RUN.py:23 through27. The durable END records actual child exits rather than treating the wrapper's ordinary successful reporting exit as lint success, consistent with the distinction in `.claude/commands/verify.md:42`. Root must consume those actual results.

Fresh tool/config/ENV/artifact applicability, released owner/wait custody, exact grant and the affected-row gate are expressly future Root prerequisites in `.claude/scratch/F-X409-scoped-checks-preparation1-20261204/HANDOVER.md:3`. This assessment does not grant execution or assume those future preflights passed. The two commands alone do not establish feature completion, resource acceptance, installed/full-input evidence or final hash-harness success. Their proper narrow role is format/lint feedback alongside applicable actual local regressions, as specified by `.claude/commands/verify.md:9`.

Review phase ENDED. Only this report was written.
