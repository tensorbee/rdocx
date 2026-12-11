# F-X375, GREEN controller, pass 4

**Reviewed**: Frozen GREEN10 integration-only successor to GREEN9, its forward
diff, complete changed protocol functions and unchanged custody/supervision
functions. Packet has67members and10290763bytes. This is an independent
nonauthor protocol assessment, not a product microscope or execution.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Do not launch GREEN10.

Read Source9 HANDOVER and GREEN10 HANDOVER first, approved F375 contract,
Q156, Source9 review and actual historical evidence. Independently verified
all67packet members and the3047archive/587current metadata correspondence in
actual Base3, premise5, GREEN8 and GREEN9 chronological order. No original
target path was accessed. Root granted the exclusive canonical writer lease
for this report. No controller/helper function, AST function body, project
code, Cargo, test or control was executed. No source, packet, progress, plan,
status or prior review changed. No process probe, cleanup or fix occurred.

All worker-relative citations below refer to
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex/`.

## Defects

### D1, compiler-input consumers treat full file rows as digest strings

`.claude/scratch/F-X375-green-controller10/controller.py:360` compares
`sha(TREE/name)` with the entire value from `COMPILER-INPUTS.json`.
That packet file contains224full-stat dictionaries, not digest strings.
Its Cargo.lock entry, for example, contains sha256, bytes69858, mode420 and
mtime_ns. A string digest cannot equal that dictionary.

The new Native adoption consumer repeats the same schema mismatch at
`controller.py:424`. Both Source8 and Source9 `AFTER-COMPILER.json` contain
full-stat dictionaries. The chained equality compares the old and new row
dictionaries with a string hash. It cannot pass for the unchanged223inputs.
The later proper row comparison at `:428` cannot repair an earlier failed
assertion.

The earliest deciding frontier is outer `source_guard()` before
`RUNTIME.mkdir`, as shown at `controller.py:913`. The inner controller,
Native adoption and every Cargo child remain unreachable in the frozen
proposal. This is a static necessary failure, not an observed runtime failure
or a semantic RED. No attempt was launched for this review.

Preserve frozen GREEN10. In a distinct successor, make BOTH consumers
explicitly validate and compare the declared full-row schema, including
sha256, size, mode and mtime with the appropriate permission-mode conversion.
Keep the exact223path-set exclusion and old/new/current correspondence.
Do not convert the catalogs silently to digests, weaken them to hash-only
checks or change the already qualified strict comparator. Check every other
full-row/digest consumer before freezing that successor. Root authentication
and a new independent protocol pass must precede any grant.

The preparation roster also needs accurate derivation: GREEN10
`STATIC-DERIVATION.json` lists `source_guard` as changed, but independent
source-segment comparison finds its body byte-identical to GREEN9. The value
schema changed underneath that unchanged digest consumer. Record that actual
cause in the new derivation instead of implying the guard was adapted. This
belongs to the same schema defect, not a separate product finding.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other protocol assessment

No additional full-row/digest mismatch was found in the reviewed consumers.
Static input manifests, historical runtime rows, tools, selector roster,
per-case evidence and archive/current comparisons use the strict comparator
with their declared full-mode or permission-mode conversions. The new Native
guard's remaining checks preserve exact Source8 provenance, retained artifact,
actual selectors, raw intervals, individual0results, waited leases and the
unchanged semantic environment except the newly granted fixture directory.
They do not run or relabel the historical Native binary.

The new schedule bounds at most5inner children: integration check1800,
conditional single no-run build7200, one list120, public boundary600 and
topology300. It contains no Native build, list or test. The exact integration
target includes package, manifest, kind, crate type, source, edition and
profile, and executable qualification requires fresh:false and X_OK. The
two new integration outcomes remain separate from15historical Native passes.
Fifteen genuine nonempty create_new fixtures are required before topology,
with actual producer provenance and exact final inventory.

The comparator, raw libtest classifier, record functions, explicit environment,
safe-lease predicate, archive-before-current publication and first-cause
preservation remain unchanged. Archiving includes all reported filenames and
executables even when fresh:true. Existing unreported current originals and
all immutable archives stay guarded. Inner/outer Q126/Q127 signal and
persistence finalization remain applicable. None of these retained properties
removes D1 or qualifies an unexecuted outcome.

Controller SHA256 is
`fb787d933c1f85b875d6c923d988a83008500643c83a8f11786d8f7381fbd50d`.
Manifest SHA256 is
`62656d9561d215f2b0ad3757f64d3032ec78f00b1c412a3a78d2c63982e191e4`.
HANDOVER SHA256 is
`8b41c8a81d165d810f680222a25d29f5d887185841bde2f38377f5be6029c031`.

## Remaining qualification

Source9 modeled baseline/no-op premises and both public tests remain
unexecuted. GREEN9 remains failed with zero fixtures. Its15actual Native passes
remain separately bounded historical evidence. A corrected controller needs
fresh independent review, full Root authentication, resource proof and an
exact separate execution grant. Installed Python, compiled mutants, scoped
gates, preparation, integration and every original final acceptance obligation
remain pending. This report supplies no execution authority or acceptance.

Review ends and the exclusive canonical review-file lease returns to INT.
