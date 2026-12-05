# F387 residual scanner1 method review

Defects: 1. Smells: 0. Nitpicks: 0.

Independent review of the ended `.claude/scratch/F-X387-scanner-residual1-Root-preparation1-20261205` method. All11 local manifest members authenticate. Complete RUN and launcher were read as text and parsed statically, with no import, execution, source change, target or executable inspection. This pass assesses method custody, not runtime results.

## D1. Receipt acquisition skips the actual manifest-owned runner

At `ROOT-LAUNCH.py:37-44` in the method packet, manifest members are verified and added to repeated metadata custody only when their suffix is json/stdout/stderr/txt/log. `.py` members are silently skipped. The actual `.claude/scratch/F-X358-FULL41-normal24-Root-run1-20261205/ROOT-FINAL-MANIFEST.json:14` declares RUN.py,3975 bytes SHA256 c0db76d06a85bb33057a12518e7b7f99a9bb070a19e1e1ca3b9eb90a629c91f1. Its resolved path is absent from both protected_pins and metadata_pins in this method's ROOT-BINDINGS.SEED.json. Therefore the selected actual71194 receipt loop does not verify that member against its genuine manifest or add it to subsequent pre/post checks. Pinning the manifest file alone does not authenticate its listed runner bytes.

The reused36615 loop repeats the same suffix whitelist at ROOT-LAUNCH.py:100-108, so the acquisition policy also leaves that class of future manifest member unclassified. Preserve all existing pins and actual receipts. Verify and retain every actual non-artifact manifest member, including the owned Python runner, with exact actual whole pins. Classify the explicitly declared Cargo originals/copies separately rather than silently dropping other members by extension. No executable origin or source outcome needs to be rewritten to close this gap.

## Assessed boundaries

RUN.py retains the finite lower BUILD, positive exact catalogue1 and one whole scanner BODY at thread1/show-output. The original scanner selector, fixed source47/bf0a, fresh diagnostic target, actual Cargo discovery/copy and full source/index/progress/config/HLD guards remain bound. Ordinary0/101 failures are preserved. Partial/setup/STOP feedback is not case or normal-role acceptance. Saved normalf173/progressd09b are checked as restoration operands, not claimed restored by this read-only method.

The selected71194 receipt is correctly treated as CAT/BODY-only reuse rather than an invented BUILD. ROOT-LAUNCH.py:71-85 verifies its complete END, actual owner/wait/Auth/full guard and whole24 counts with ordinary failed-body feedback. The dedicated36615 branch at :96-118 verifies original BUILD/CAT/BODY4, source identity, actual owner/wait/full postauth, exact artifact metadata and Cargo row provenance. The absolute-member allowance is restricted to declared originals/copies. D1 concerns the missing runner-member custody, not missing or invalid actual compiler/Cargo/copy/result evidence.

Same-story and normal-role/inventory pointers stay strict. Only GLOBAL may advance. A later Root F384 Native4 is constrained to the actual released complete three-child Native protocol, four-case counts, source4cb7, Root Native manifest and genuine Cargo/copy proof (:53-94, :119-142). No future outcome is presumed, and no passing-body condition is substituted for complete ordinary failure feedback. Existing normal roles and artifacts are not advanced by this diagnostic.

Source and method review pins, actual tool/environment receipt, full source preflight and shared Root lane claim remain required before execution. No runtime or acceptance credit is awarded. Preserve this nonzero report and remediate in a separate successor. END.
