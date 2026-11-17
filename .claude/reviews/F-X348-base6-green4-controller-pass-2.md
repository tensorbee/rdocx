# F-X348 Base6/Green4 controller review, pass2

## Verdict

0 defects, 0 smells, 0 nitpicks. Q128 resolves pass1 D1. No actual Base6/Green4
runtime, Source grant or feature acceptance follows this protocol review.

P denotes
`../rdocx-s961-f-x348-codex/.claude/scratch/F-X348-implementation1/base6-green4-controller-proposal2`.
C denotes its sibling `base6-green4-controller-controls2`. Read HANDOVER first,
the complete actual predecessor comparison and frozen diff, changed code,
derivation proof, full412line control script, confirmation-script comparison,
results, actual receipt and provenance limits. All1168predecessor controller
lines were read in pass1. The actual full comparison confirms only PACKET and
the ownership-assignment ordering changed, preserving all other active bytes.

Reviewed SHA-256 values:

- Controller: `3c87dab211f66d428a96bc2df111c3b857ed10ef07eff19a760c43fde0e6f7a5`.
- Manifest: `abc4937fd954f3b5a0e8c0826a44f7c48f570bed2d7860d3330dabcb7800514c`.
- HANDOVER: `596fd03ccd850a1b66a69b0be297bca43a2f2cf45d9f6802ad3124ab7a1b9311`.
- Complete diff: `362ca29a6d7f21ddb4a44d91ac8b7839e6ac85529fb193d273fb01bf6d7facfd`.
- Control manifest: `2ae13dbec26f7cd8fc2da8c50ccd52bca3237c671b3bf26f15e0ed4b3ab123e1`.
- Initial and confirmation results: `020fa47ae63220a1f837f274ed6b093ccd1cc39a5cc994b590efb3b543de8142`.
- Confirmation receipt: `42f1938f76a1208e2d02c9c12de7cf85a82b024df8f06142a699a7651be67ce2`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q128 closure

`P/controller.py:811` now performs the truncating no-follow open before
owns_mutation and owned_incomplete_write become true at `:812`. An initial
failed open therefore creates neither ownership flag. The old-phase finally
at `:903` does not invoke an unearned restoration, and the terminal check at
`:952` cannot use the incomplete-state exemption over foreign content.
The original failure remains primary and fixed dependent work remains barred.

If valid ownership already exists, a later restoration-open failure occurs
before either assignment and leaves that prior state intact. The existing
terminal restoration can therefore recover a genuine owned partial write.
Successful truncation still establishes incomplete ownership before writes,
and verified completion clears the incomplete flag at `:840`. Deferred TERM
during restoring is unchanged. The correction does not change Q127's saved
first write/fsync object/trace or separately retained later close fault.

## Actual bounded controls

The script extracts the exact existing combined main tail, including nested
replace_field, phase scheduling and finalization. Its observation wrapper
retains locals. Memory descriptor, Source, signal, child, raw, classifier,
namespace, guard and persistence providers are explicitly synthetic. It does
not import or execute the controller/helper/project modules. Actual host
filesystem activity is limited to reading frozen text and retaining control
packet evidence, not Source/target/descriptor/workload operations.

Seventeen distinct cases pass their declared assertions. The Q128 deciders
include failed initial open with unchanged Source, failed initial open followed
by foreign content before finally, genuine partial-write recovery, and failed
later restoration opens with both valid-complete and valid-incomplete prior
ownership. The foreign case requires one failed open only, unchanged false
ownership flags and foreign bytes left intact. The old-proposal sensitivity
actually reaches a second successful truncating open over foreign bytes,
changes them to fixed, and is rejected for that exact wrong authority path.
This distinguishes D1 rather than merely asserting that a failure occurred.

Other cases exercise Q127 write/fsync A plus close B and close-only behavior,
first object and saved traceback identity, classification/namespace refusal,
stops before and during writes/restoration/finalization, original fault plus
later raw/summary/restore/observer faults and complete schedule ordering.
The successful synthetic schedule requires twelve child-provider calls,
separate old/fixed raw labels and old qualification before physical synthetic
fixed restoration before fixed children. Failed old qualification/restoration
does not admit Green. Pending stop prevents whole-controller success, and all
terminal summary attempts precede original-handler restoration.

The actual confirmation receipt records completed Python exit0, chunkdc631c,
bound to the confirmation script and results. The confirmation script differs
only in output evidence filenames. Initial and confirmation result bytes are
identical. The earlier initial invocation's exit was not reconstructed after
compaction. Its result file remains retained with that explicit provenance
limit. These are seventeen unique cases, not34cases or a claimed passing
initial tool receipt. No failed control result is silently relabeled.

The providers deliberately stand in for raw and semantic predicates, compiler
artifacts and actual leases. Thus the controls qualify the combined control
flow under those providers, not genuine old31anchor-only RED, namespace
admission, actual all4GREEN, actual process cleanup or real Source restoration.
No control was rerun during this review.

## Preserved acceptance and handback

The unchanged protocol still consumes latest adopted fixed-premise seal5e7d,
91members,1977archives,615current witnesses and six actual clean waits. Historical
Base5/Base4/GREEN1/BASE3 and copied-source custody remain separate immutable
inputs. Exact21leg membership remains original20 plus one copied leg, with
four additional owner observations. The17public diagnostic-line count is not
an acceptance roster. No unrelated historical runtime rerun is required here.

Oldd7 remains only the three product inverses with unchanged tests. Actual
old101, original27plus copied4 anchor-only mismatches, strict old raw/ET owner
and namespace premises, complete natural fixed70c7 restoration and all4actual
fixed exits0 remain future gates. Old/fixed observations have separate labels.
Fresh:false artifacts,1309inventory/all4membership, full output archive/current
guards, fixed semantic profile/incremental1, same physical worker/target and
Q126/Q127 stage/outer/finalization protocols remain byte-exact. Maximum twelve
inner primaries,8970child seconds,14400inner and15600outer bounds remain.

Root separately authenticates packet, Source, historical archives/current
outputs and process ownership before an exact Source/runtime grant after the
active F362 compiler lease returns. This review did not access either target
or run a compiler, process probe, script, control or artifact. Only this report
was written, with no Source/status changes, imports, formatting, cleanup or
commits. Old31RED/all4GREEN, mutants, scoped/HLD/product microscope, prepare/
integration, F382 and all installed/schema/Word/resource/hash49/CI/SemVer/F286/
final sprint obligations remain pending. Review ends and ownership returns to
INT.
