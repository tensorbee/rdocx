# F-X392 Python direct capture pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and identity

Independent review of the newly implemented one-phase capture helper against the already reviewed manual installed request. I authored neither. No helper import, tool probe, build, venv, install, collection or product execution occurred. Only this report is written.

Authenticated the2-member manifest376c382dbd9bc480135abf3b87aed360cc6b537540cbc30386c97db5b00dc174 and complete helperd0010f6cb6654a1e8ea4d4169a7a318d835b8a9dacd065c6aeaf3718d95bf3a1. All fourteen generic functions are byte exact against the reviewed CLI helper. Python AST parsing is source-only. The unchanged protocol3cce84c6 retains its separate request/validator assessment and no runtime qualification.

## D1 actual Cargo compiler identity is not bound to the pinned probe

`.claude/scratch/F-X392-python-direct-capture1-20261130/DIRECT-CAPTURE.py:176`

`.claude/scratch/F-X392-cli-capture-proposal1-20261130/RUN.py:169`

`.claude/scratch/F-X392-cli-capture-proposal1-20261130/RUN.py:170`

The new helper preserves inherited compiler settings but resolves the literal rustc from PATH as tools[0]. Its RUSTC-VERSION phase probes that executable and auth hashes only the five entries in tools. Cargo can instead use inherited RUSTC, CARGO_BUILD_RUSTC or a compiler wrapper. These values are captured by the environment specification but their presence neither selects the actual compiler for tool authentication nor stops the phase. Consequently a different Cargo driver or mutable wrapper can remain outside the pinned executable checks while every phase reports actual_tool_identity_exact true.

This differs materially from the reviewed CLI main, which resolves env.get('RUSTC', 'rustc') and explicitly rejects the alternate build-rustc and unapproved wrapper routes. Copying its fourteen generic functions does not carry those main-level checks. The prescribed environment overrides at direct helper170-172 do not remove or qualify these compiler overrides.

Bind the probe/hash to the actual selected compiler operand and retain the reviewed explicit disposition for unsupported compiler/wrapper overrides before any child. Do not treat an observed override string as executable identity. Preserve the manual request, seven other validator mechanisms, one-phase behavior and existing guard ordering. Issue a bounded successor for affected review. This is a proposed capture-binding defect, not evidence that any actual compiler or product run used a wrong tool.

## Other affected mechanisms

`DIRECT-CAPTURE.py:164` through167 bind the explicit execution grant, request manifest and helper hash before phase execution. Lines180-192 authenticate the packet, source355/config30, both plans, branch/HEAD, tools and ambient configuration before and after the actual child. The compiler-identity gap above limits the tool claim, not the source-hash predicates.

The five probes and fourteen requested phases form a fixed ordered inventory at193-195. Every predecessor must have qualified END at196. Exclusive START/END checks at197 reject replay. A single invocation selects exactly one phase and never advances itself. Root retains manual next-phase decisions and fresh-path initialization from the reviewed protocol. The helper requires the evidence directory to have been initialized already at168, rather than implementing that initialization itself.

Lines198-200 use the actual per-phase cwd. The sole BUILD runs in the binding crate, while probes and all other phases use the outside-checkout execution directory. Lines201-203 resolve installation from the authenticated actual wheel and require an empty wheel directory before BUILD. Lines204-212 record exact effective environment, source preguards, argv/cwd, owned Popen/wait, actual CHILD-END before postguard checks, and unqualified exit when guards fail. No autonomous loop or source-changing cleanup is introduced.

BUILD-END obtains actual wheel paths/hashes at219-222. The reviewed standalone validators consume the actual BUILD/COLLECT/BODY END receipts. Ordered predecessor checks place VERIFY-COLLECTION before BODY and VERIFY-BODY before postchecks. The original complete wheel/installed RECORD, shadowing and40-case collection/JUnit predicates remain in the unchanged request. An exit0 capture receipt is not a substitute for those later validator phases.

No additional defect, smell or nitpick is established. Correct D1 and obtain a different affected assessment before executing this helper. Actual availability, probes, wheel/install identity, all40 tests, postchecks and remaining LOCAL/final gates remain pending.

Defects: 1. Smells: 0. Nitpicks: 0. END.
