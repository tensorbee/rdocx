# F-X362 canonical controller review, pass4

## Verdict

0 defects, 0 smells, 0 nitpicks. Q127 resolves pass3 D1. This independent
assessment grants no runtime, compiler, Source or target authority.

P denotes
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart4`.
C denotes the sibling `F362-controller4-controls1` packet. Read HANDOVER first,
the corrected function, complete actual predecessor comparison and frozen diff,
static comparison, pin/lineage changes, complete245line control script,
actual results/receipt and both failed-attempt scripts/receipts. The complete
predecessor controller was read in pass3. Actual comparison confirms that all
other ten function bodies are byte-exact, including main and outer. Changes
outside record are only PACKET and PIN_SHA selection metadata.

Reviewed SHA-256 values:

- Controller: `08db3d31cd4d9268a578cd50925f10c976c4b2bd0196b426eed7294b2bb88874`.
- Manifest: `8c4981896cec32f96e13e6c6feebead0a97f11fa991dcca8a643e426ffd73fb6`.
- HANDOVER: `a6fefda9bb778872b250a98a0c4f8c05e52e0c57171a3816f6edfa06ddc4e465`.
- INPUT-PINS: `4413605198606e9252a85ce2d5beb719c5d861bd50bdca92a7e33856783d0b8a`.
- Control script: `69a6b6c861b537836e6cf682f6b3e9d9c878ae42da4e4f0e0928f5fdb8f59c5e`.
- Control results: `28aea362af450f7f1d3701748bc1030df0458154f5bc8b1ec0478fc35db947a1`.
- Control receipt: `0c29fd1d5663c46669aab42b5a9fcc7cce887074642ebf33dcc29cdbeeaaf5c9`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q127 closure

`P/controller.py:46` preserves raw encoding and fresh exclusive/no-follow0600
open. A failed open propagates without closing an unopened descriptor. The
full-write loop and fsync remain at `:55` and `:60`. The actual first write or
fsync exception and its traceback are captured at `:61` before close executes.
Close is attempted once under its own boundary at `:65`. A close-only failure
becomes primary. With an earlier A, close B cannot replace A.

At `P/controller.py:77`, B's actual object and saved traceback are retained
separately on A. A guarded readable note adds formatted supplemental evidence.
Attachment or description failure cannot replace A. At `:85`, the actual A is
reraised with its saved traceback, so the unchanged inner/outer retention
machinery receives the correct first object. Supplemental evidence on the
in-process object is not a claim that failed storage made it durable.

Exclusive paths, short-write handling, no-progress failure, fsync and close
semantics remain intact. No partial file is overwritten, renamed into success
or excused by a later returned persistence attempt. This fixes the precise
two-fault path identified in pass3 without changing Source, raw predicates,
child schedule, signal authority or terminal retry policy.

## Actual controlled evidence

The control script extracts existing main-tail, whole outer, safe and record
AST under explicit memory providers. It does not import or launch the
controller/helper/project modules. MemoryPath, MemorySignal and MemoryOS
provide synthetic filesystem, dispatch and I/O observations. Actual packet
evidence writes are distinct from those simulated operations.

The final receipt records actual Python exit0 and completed wait for this
exact controller/script/results combination. Results contain fourteen unique
main/outer cases, seven exact-record cases and two deciding rejected
sensitivities. The clean101 cases preserve101 rather than manufacturing
semantic success. Stop/first-fault/write-fault cases check first-object and
saved-trace identity, independent final observations, bounded fresh terminal
names, pending stops and handler restoration after persistence attempts.
The old-tail and always-raise sensitivities require their actual wrong
disposition or replaced-first-object/skipped-persistence observations.

Record cases cover clean, open-only, write-only, fsync-only, close-only,
write+close and fsync+close. The exact extracted function is run against
MemoryOS, whose short writes exercise the full-write loop. Assertions require
the original A object and saved trace, exactly one close after an opened
descriptor, no close after failed open, and B's separate object/trace and note
in both two-fault cases. This supplies the bounded deciders requested by D1.

The failed history is disclosed rather than converted into success. Controls3
failed its memory target prerequisite. Controls4 attempt1 then failed its
observer's assumption that the pre-tail supplied summary was local. Attempt2
reached the sensitivity assertion but its guarded-observer injection did not
distinguish always-raise. Retained script comparisons show the observation
correction and explicit MemorySummary callback at the actual unguarded cleanup
assignment. The controller did not change across these attempts. Final unique
counts are not multiplied by attempts, and neither failed attempt is called
a completed passing control run.

These are author-run synthetic observations, independently assessed here.
They prove neither actual OS signals nor actual storage, safe process cleanup,
Source2 compilation/admission, raw diagnostic rows or artifact identity. This
review reran none of them. Fourteen formerly described cases now have their own
F362 exact-controller evidence, rather than borrowed F348 qualification.

## Unchanged boundaries and handback

The complete predecessor comparison preserves Source2 Native06ac9c3a,
catalogad045/manifest5d52,5120full-stat members and358compiler inputs, explicit
cache-only incremental1 and unchanged opt1/debug2/assertions/overflow profile.
Tool/config/source guards, full Cargo filename/executable archive unions,
fresh:false artifact binding, C0/C1 raw schema/purity/desiredOk0 and historical
custody separation remain unchanged. Maximum four inner primaries and
6000inner/6600outer bounds remain. Both Q126 terminal handlers still defer
through finalization and restore the original handler after bounded terminal
attempts. The tested4chelper remains the actual ownership/wait/TERM20 authority.

Root independently authenticates the complete packet, Source2, tools and
historical custody before any separate exact-hash execution/new-target grant.
The future runtime and target were not accessed by this review. Actual
target-idle/resource adjudication remains separate from collection/semantics.

Only this report was written. No imports, scripts/controls/tests/Cargo/policy,
process probes, artifact execution, Source/status changes, formatting, cleanup
or commits occurred. Current installation UNKNOWN, eligibility UNPROVED and
lower leaf UNKNOWN remain. All18criteria/A1-A12/B1-B4, hard202/SAMEreaderArc/
factory0, borrowed carrier repair, genuine LOCAL, scoped/formal/installed/native/
Word/hash/CI/SemVer/F286 and final sprint debt remain pending. Review ends and
ownership returns to INT.
