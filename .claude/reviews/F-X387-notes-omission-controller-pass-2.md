# F-X387 Q1487 omission controller successor, pass 2

## Scope and independence

Independent affected source/material assessment of Root's SOURCE2 controller and its six recorded synthetic controls. This reviewer did not author the remediation or execute/import either controller or control script. Only this review is written. Original SOURCE1 and its unexecuted mutation remain immutable. This is not a mutation or Cargo grant.

Authenticated RUN.py d9fb739d28d12a6f6c356d7443c8c4841d163f1c3d88cc9e5022afc69ff7d732 and the exact AST-extracted helper71bedca2 recorded by the control output. REQUEST, all7109 PINS and complete GOOD/MUTANT bytes are exact SOURCE1 operands, retaining their checkpoint22 binding and already reviewed sole operator/selector.

## Findings

Defects: 0.

Smells: 0.

Nitpicks: 0.

## D1 closure

`.claude/scratch/F-X387-notes-omission2-20261129/RUN.py:22-25` enters try before the first selected-source write and the KNOWN-MUTANT guard. A failed guard or body therefore reaches the same finally. The initial good-source authentication stays before mutation and cannot strand a newly applied mutant.

The finally at RUN.py:29-41 obtains the selected source hash independently of full-roster success. It writes the exact good bytes only for the exact known mutant, verifies the resulting good hash, accepts an already-good source without rewriting it, and leaves unknown selected bytes untouched. Original guard/acquisition/body exceptions remain recorded. A restoration failure is separately recorded and raised with that original cause rather than silently converting failure into success.

The complete-good guard at RUN.py:43 uses the real guard_selected callback at lines71-73, which resets only the expected selected-file hash and authenticates the entire pinned roster. It occurs after the known inverse, not before it. An unrelated drift can no longer prevent that inverse, and a failed complete-good guard propagates before the restored qualification call at line78. No unrelated file is repaired or overwritten.

Outcome persistence at RUN.py:48-51 is itself guarded. If it fails, the outcome is emitted to stderr and the failure remains fatal. There is no successful protocol END on that path. This closes the originally reported known-mutant restoration gap without treating good-byte restoration alone as restored compiled GREEN.

## Recorded bounded controls

RESTORATION-CONTROLS.py:4-5 extracts and compiles only the exact named helper AST. It does not import top-level RUN.py or invoke its real product path, compiler or qualification. Its temporary files are confined to the named private-tmp synthetic directory. The actual JSON binds the complete controller and helper source hashes and records six passed cases. This review authenticates and inspects that evidence without rerunning it.

The six controls distinguish raw101 returned without semantic classification, post-apply unrelated drift with no body call and unrelated bytes preserved, failed guard persistence/acquisition with no body call, unknown selected bytes with inverse withheld and original error retained as cause, failed complete-good guard after restoration, and failed outcome persistence with stderr disclosure. The unknown case explicitly retains both restoration and post-guard failure records. These are ordinary synthetic controller observations, not an executed product omission or semantic kill.

The raw101 control only proves the helper returns the body's value after its successful guarded inverse. The actual qualifier still leaves semantic cause to Root at RUN.py:67, and END explicitly denies automatic kill credit at line79. The source-only controls do not substitute for reading a future actual first assertion.

## Retained qualification and disposition

The unchanged child helper still waits and records raw exit/timing before its post-guards. The qualifier at RUN.py:55-66 retains successful fresh build-finished, unique crate/library-test artifact with the expected feature set, copied-byte identity, completed exact sole-positive catalogue and the selected body. Separate mutant/restored artifacts and result records remain distinct. No next operator is selected.

SOURCE2 reaches0 defects,0 smells and0 nitpicks in this affected preflight, and prior D1 is closed for Root disposition. The real operator remains unapplied/unrun. Separate Root grant, exact actual guards/artifact/catalogue/body, raw semantic-cause classification, known inverse and fresh restored guarded GREEN remain required. Checkpoint22 finite19 and all broader F387/LOCAL/final limits remain unchanged. END.
