# F-X387 notes omission controller, source pass 1

## Scope and independence

Independent source-only preflight of Root's controller9df6c3ad3dd9c4f77e5b6d3498b9b516e8ca3d2614cee99da6a449bd7da15de3 and its REQUEST/PINS/GOOD/MUTANT operands. This reviewer did not author the controller. No controller import/execution, compiler, source mutation, restoration or target operation occurred. Only this review is written.

Authenticated all7109 pins against checkpoint22 and both complete good/mutant source images against its independently reviewed OMIT-NOTES images and requested hashes. The intended actual assertion frontier remains the already reviewed all-story body after main success and ordinary note admission. That omission remains unapplied and unrun.

## Defects: 1

### D1, guarded failure can strand the exact known mutant

`.claude/scratch/F-X387-notes-omission1-20261129/RUN.py:20` applies the mutant and performs KNOWN-MUTANT authentication before entering the try/finally at line34. `auth` raises on any mismatched guarded file at line9. If that post-application guard detects an unrelated mismatch while the selected source still exactly equals the known mutant, control never enters the restoration finally and the source stays mutated.

The same invariant fails inside the finally at RUN.py:37. Its full-roster BEFORE-RESTORE authentication runs before the source's known-mutant check and exact inverse. An unrelated guarded-file mismatch during qualification therefore raises again before the selected known mutant can be restored. The drift is correctly a qualification failure, but it must not block that independently authenticated exact inverse.

Put the mutating interval inside the restoration boundary before the first write. Preserve failed guard/acquisition observations without letting them bypass the exact selected-source restoration decision. Restore only when that source has the exact known mutant hash. Leave an unknown selected source untouched and record that frontier. For a known mutant, perform the exact inverse without altering unrelated files, then retain/report unrelated guard failure and require complete-good guards before any restored compilation or another operation. Do not mark restored GREEN from merely writing good bytes. A finite source-only fault control should distinguish unrelated drift after application, failed guard persistence/acquisition, and unknown selected-source bytes before any real mutation grant.

This is a concrete controller restoration defect, not a product defect, executed failure, semantic kill or authorization to run a mutation.

## Smells: 0

None additionally established.

## Nitpicks: 0

None additionally established.

## Otherwise retained material

The actual child helper at RUN.py:12-16 opens distinct raw streams, waits the child and records exit/timing before post-guards. The fresh build path at lines21-29 requires successful build-finished, a unique matching crate/library-test artifact, empty feature set and a hashed copied executable. Positive exact catalogue membership at lines30-31 precedes its selected body, with copied-byte checks surrounding body execution at line32. The restored epoch uses the same finite selector and fresh artifact path. These source properties are not actual runtime outcomes.

The result record at lines33 and39 explicitly leaves semantic cause to Root, so101 or an arbitrary body exit does not automatically earn a kill. No next operator is selected. Build/catalogue/artifact exceptions do not produce a false successful END, but D1 must be repaired before the controller can safely cover the whole mutating interval. Do not run this candidate or grant a semantic result from its preparation.

Checkpoint22's nineteen actual healthy bodies and the earlier exact omission-source preflight remain unchanged. A frozen normal remediation, different affected controller review and separate Root execution grant are next. Actual causal classification, exact inverse, restored guarded GREEN and all broader F387/LOCAL/final riders remain pending. END.
