# F-X381 integration capture material pass 1

Independent INT capture review before execution. Defects: 3. Smells: 0. Nitpicks: 0. This reviews the helper authored by f401, not Root's own source reconciliation. No runtime or helper edits occurred.

D1. `.claude/scratch/F-X381-integration1-20261130/native-preparation1/RUN.py:181` matches the host with literal S+, which cannot recognize aarch64-apple-darwin. Use the qualified nonwhitespace host pattern. Preserve the unexecuted preparation and correct a successor before any native grant.

D2. `RUN.py:187` uses a doubly escaped newline exclusion for original51 receipts. In a raw pattern it excludes literal backslash and lowercase n rather than newline. It can cross real lines or omit valid named cases. Reuse the qualified exact case/stage token pattern and validate it against retained actual GOOD stdout.

D3. The same line187 accepts not observed as success even for the sole original51 document selector. A missing receipt bank must fail rather than supply original51 qualification. Condition the empty-bank exemption on the comment selectors only, requiring the exact ordered51 completePASS receipts for a passing document aggregate. Keep actual child status, catalogue and source/artifact guards separate.

The intended five-selector/fourteen-child scope, current source and target separation remain appropriate. These are pre-execution evidence defects, not product failures or authority to change tests. Correct only the patterns and document receipt requirement in an immutable successor, authenticate retained real host/GOOD records, and obtain clean narrow reassessment. END material review.
