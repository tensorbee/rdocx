# F-X387 Q2337 local9 method applied pass1

Independent affected method review. The reviewer did not author the repair. Scope is the exact Q2337 runner closure fix, preserved guards/protocol and honest unready state. This is not product microscopy, implementation acceptance or execution authority.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Exact repair and closure

Read preparation2 HANDOVER first. Authenticated all30 preparation manifest members, the complete actual preparation1 RUN, and its byte-identical BASELINE-RUN copy. The entire candidate differs only by the artifact-contract loop identifier and its two references at `.claude/scratch/F-X387-lower-A2-local9-preparation2-20261204/RUN.py:233` and234. Applying just those three identifier substitutions to the full actual old runner produces the full candidate byte for byte. No other helper byte or branch changes.

The enclosing main assigns the environment specification at RUN.py:182. The nested auth uses it at RUN.py:218. Its old later `for spec` made spec local to auth, causing the earlier read to raise UnboundLocalError even when the replacement branch was never entered. Static Python code-object inspection, without executing the helper, independently confirms the repair: candidate main captures spec as a cell, candidate auth has spec as a free variable and artifact_spec as a local variable. The baseline has spec local to auth and not free. Renaming does not change the selected artifact contracts, comparison predicates or replacement list.

All14 generic function ASTs are identical between actual baseline and candidate. Both begin with the same exact8599-byte GENERIC-PREFIX, SHA25651145c782c72ac171300b246e61b7bebf11347a5ce51408423c479a7b416b142. The reviewer parsed and compiled Python source to static code objects only, with no import, exec, eval or helper launch. The author proof is consistent with these independent checks at `AST-PROOF.json:1` in the same packet.

## Guard and protocol preservation

REQUEST.json is byte-equivalent as parsed data to actual preparation1. RUN.py:170-172 keeps the same exact maximum13 sequence: one default-feature three-package libtest BUILD, three CATs, nine separate BODYs. RUN.py:240-245 still requires the actual source's nine unique selectors and exact core/lower/Native role assignments before any child. The source NEW-SELECTORS list matches the request exactly.

RUN.py:187-239 retains the complete packet/textual/source/byte/full-mode/raw-index/NUL-stage/config/HLD/branch/Base/tool/ENV/target/predecessor guards. In particular the old original must be unchanged before BUILD, or later be named by an actual authorized compiler-artifact replacement record. The fixed loop at233 changes only its binding name. Preserved copies and fresh current originals/copies remain independently authenticated at220-236. No favorable artifact absence, stale predecessor alias or skipped environment qualification is added.

RUN.py:251-265 still requires an actually successful BUILD and actual matching test artifact records before catalogue/body dispatch. RUN.py:281-303 preserves normal dependency/native-link record retention, three exact catalogue presence checks and nine exact one-case body result checks. RUN.py:307-319 retains reached actual child outcomes, guard frontiers, complete failure prefixes and outer END evidence. The unchanged protocol's future live execution remains Root's responsibility. This report does not qualify a compiler record, dependency, executable, test outcome or complete provider.

## Frozen source, canonical and unready boundaries

The exact unchanged source dictionary39 was authenticated, SHA256b37d39d861674f3a117c95ec46b343dc44295bce248a6ce2738bb03b5e004e21, and all39 frozen members matched. This is integrity confirmation only, not a redundant product source assessment. The same source packet/worker canonical/progress guards remain selected at `BINDINGS.json:29` and `SOURCE-FREEZE.json:1`.

Independent byte comparison confirms the old immutable1808227-byte canonical466fa61a is the exact prefix of the current1809877-byte canonical831d96c4. The1650-byte suffix is precisely Q2337's metadata describing the setup failure and bounded rename. No product contract or source changes follow from that append. See `CANONICAL-APPEND-RECONCILIATION.json:12` and17. Actual live Root applicability still requires fresh authentication.

The failed old execution remains zero-child SETUP UnboundLocalError at `.claude/scratch/F-X387-lower-A2-local9-preparation1-20261204/EXECUTION1/STOP.json:2`. Its END records children_actual0 and no body results. It is not Cargo feedback, semantic RED or a persistent session result.

The successor is a fresh unused directory with no DELEGATED-AUTHORITY file or EXECUTION directory. FINALIZATION.json:2 remains ready=false, its execution authority is false, and its future session/exit/epoch/output bindings remain NULL at14-17. Actual GLOBAL/SAME and preserved artifact bindings remain NULL at BINDINGS.json:42-43 and59. ROOT-FRESH-PREFLIGHT.json:6-11 and FUTURE-AUTHORITY-SCHEMA.json:1 retain actual owner/grant/preflight work for Root. This clean affected assessment resolves the scoped method defect only. It supplies no permission to bypass those guards or infer success of incomplete A, Native B or local9.

## Pins and end

- Candidate RUN28860B SHA256413cefb7d7450b033f6f86ecda078e6463127f2c41d4016f30bbc7f111cd50cf.
- Actual baseline RUN28833B SHA2563426c92430203577f67ab7de4346d58480946ffa25927e2ee4681fcce2fcadfe.
- Preparation30-member MANIFEST SHA256a688c889b245c5c37b27d41c0cf838512d41cc28b2bc105b2685f238121e5239.
- Current canonical SHA256831d96c4709389cc343039544f39328e13470f3a4e54a4362b2f074c58fcacdd.

No helper execution, Rust, target/executable inspection, moving worker read, process/network action, source or state mutation occurred. Only this review file was written. END review lease.
