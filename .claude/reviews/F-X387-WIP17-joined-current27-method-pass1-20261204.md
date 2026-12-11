# F387 WIP17 current27 method assessment, pass 1

Independent affected method review. Verdict: 1 defect, 0 smells, 0 nitpicks. Do not grant this runner until D1 is repaired and independently reassessed. No source, helper execution, Cargo, target, artifact, process or runtime action was performed.

## D1. The final positive-catalogue gate still requires 25 cases

`.claude/scratch/F-X387-WIP17-joined-current27-preparation1-20261204/RUN.py:422` requires `len(all_catalogued) == len(set(all_catalogued)) == 25` immediately before the BODY loop. The same runner requires 27 unique source selectors at line372 and groups2/24/1 at line375. The exact request and applied checkpoint roster contain those27 selectors. If all three catalogues correctly contain all required tests exactly once, `all_catalogued` has27 entries and this gate necessarily refuses. BUILD and all three CAT children may have ended, but no BODY child can begin. This is a method defect, not product failure or semantic RED.

Recommendation: change this sole stale executable cardinality to27 in a fresh preserved successor, retain both uniqueness and full roster equality, and rebind the helper and method seals. Keep the seven-child protocol, all required selectors and ordinary failure handling intact. No source change, omission or additional compiler probe is needed to repair this defect. POSTAUTH already requires27 at `.claude/scratch/F-X387-WIP17-joined-current27-preparation1-20261204/ROOT-TEMPLATES/POSTAUTH.py:44`.

## Reviewed preservation and limits

I authenticated the flat43-member method manifest and every actual59-member PROJECT-relative applied-source dictionary entry. The request selectors equal the applied ALL27 roster exactly, with old25 plus additive2 and groups2/24/1. The14 generic function ASTs and8599-byte generic prefix are exact against the complete preserved BEFORE runner. Static parsing of RUN, FINALIZE and POSTAUTH succeeded without importing or executing them.

The actual runner change is limited to epoch labels and the early selector/group counts. The finalizer binds the real59-member checkpoint, full7109 source/mode state, raw/NUL index, source355/config30/HLD5, actual final status, synchronized canonical and appended progress at `.claude/scratch/F-X387-WIP17-joined-current27-preparation1-20261204/ROOT-TEMPLATES/FINALIZE.py:33`. It acquires GLOBAL and same-F387 separately from actual released runstate at line31, then repeatedly compares their complete live pointer values in RUN.py:313. A genuinely newer released F409 GLOBAL therefore does not require rewriting a guessed session constant. The selected current224 acquisition remains the separately authenticated F387-completed-feedback schema at FINALIZE.py:70 and RUN.py:274. This review does not assert that any future pointer or acquisition already qualifies.

All three catalogues precede the BODY loop. Per-case outcomes, zero ignored, ordinary0/101 and full group counts are enforced at RUN.py:430. Qualified ordinary101 remains failed feedback and continues to the other finite groups. STOP/incomplete cannot obtain qualifying compiler or role projections under POSTAUTH.py:44 and POSTAUTH.py:104. The actual authority remains false and future role/source-review/tool/ENV/predecessor bindings require Root finalization. No WIP17 compiler or27-body result, full-A or Native-B acceptance is claimed.

## Pins

- RUN.py: 50945 bytes, SHA256 `6ad021759ee9c71fc7aa651e2ec42712013321bf2f4f1ae8141d180ced948b98`.
- Method MANIFEST.json: 5728 bytes, SHA256 `1e7ad02947415a40c5e79d0cd144b6324510b5ad29bb3f5107388b94f655dd17`.
- Applied source59 manifest: 18936 bytes, SHA256 `5db1a60637d913a8005fdda5dde4513875d814ce375821853da96371407e13c1`.
- FINALIZE.py: 29954 bytes, SHA256 `5e2174ee1769376732e1e2fad5111607732492413037431eb28398f46acab092`.
- POSTAUTH.py: 14101 bytes, SHA256 `96a7b3a238dd74bd8d65167a3856647a096b8cf7bb98f6aea039e9fcca71815d`.

Review lease ENDED. Root owns finding registration, remediation assignment, fresh fullread, authority, execution and postauth.
