# F-X374 Q1497 BODY2 replay controller, source pass 1

## Scope and independence

Independent source-only assessment of Root's proposed replay controller7b446b2d1b453b1264d23e3936a1d4fba81aee4ccabb5ede85abf421dce19203. This reviewer did not author or execute it. Only this report is written. No compiler, Native body, source, fixture, target, copied artifact or earlier receipt was changed.

## Defects: 1

### D1, the new stage receipt misstates the replay-only grant scope

`.claude/scratch/F-X374-OLD-native2-BODY2-replay1-20261129/RUN.py:17-20` restricts this new operation to BODY2 and fixes index=1. However, line28 writes other_body_not_granted as index==0, which is false. In this expressly BODY2-only replay, the other body is not newly granted or run. BODY1-END is copied historical context, not a fresh grant or child.

Make that stage field describe the actual new replay scope, either true for the ungranted other body or an explicit replay-only/BODY2 field. Do not let the inherited original-campaign flag imply a new BODY1 grant. Preserve the historical prior-context distinction and every actual child field. This is a narrow factual receipt defect, not an observed product failure or objection to the bounded fresh catalogue/body route.

## Smells: 0

None additionally established.

## Nitpicks: 0

None additionally established.

## Verified capture and context correction

The new child helper waits the actual child at RUN.py:15 and records its real argv/cwd/pid/start/end/duration/exit at line16, followed by complete post-guards. The final summary at line28 now uses BODY2-STAGE-END, distinct from the actual BODY2-END. Thus the former overwrite path is removed. No missing historical pid/timing is reconstructed.

Exactly six copied context operands authenticate to their PRIOR-CONTEXT hashes and original bytes. PINS exactly equals Source2's7333-file after-map. The copied executable authenticates to88e850205ff72cff494608056e4ce39c62946574a35f97fea002b07a38643dab and its actual artifact size. Request, prior artifact, BODY1-END and CAT2-END remain expressly copied context, not newly run children or compilation.

The dead build branch is absent. RUN.py:23-24 launches and fully waits only the new CAT2-REPLAY, requiring the sole exact positive selector and one test/zero benchmarks before BODY2. It then creates a new absent archive, supplies the same source-manifest/artifact authorities and launches only the fixed second selector at line27. The copied executable is hashed before the catalogue and after the actual body. Every new child retains its own7333 pre/post guards and raw streams. Exit and summary explicitly leave semantic RED classification to Root.

The first Native2 BODY2 raw outputs and guards remain useful bounded observations, but its overwritten child metadata remains missing and unqualified. The new replay cannot retroactively fill that old receipt. No actual fresh catalogue or body has run in this preparation, and no additional Native input or compiler action is selected.

## Disposition

The capture-path correction and immutable same-input/artifact binding are sound in the inspected source. The stage-scope field needs normal remediation and affected closure before this new receipt is final. This pass records1 defect,0 smells and0 nitpicks. Root still owns a separate exact replay grant and later actual raw/source-cause disposition. Full F374/installed/LOCAL/final obligations remain unchanged. END.
