# F346 complete-result arena source review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed Template's ended complete-result implementation and three new tests. I contributed the predecessor result-sidecar and flat-arena design analysis, but authored neither this code nor these tests. This assesses the actual implementation, not independent recertification of my proposal. Read ordinary source and packet metadata. No source or shared record was changed. No Cargo, tests, target, helpers, controllers, scripts, process records, held trees or stopped experiment were accessed.

## Authentication

Authenticated manifest `38da106ac106898989300293e72733e68b0371dd58cbb804ad9c38b3ae55ebf7` and all 28 listed members by size and SHA-256. Reconstructed all 12 directional destinations exactly. The diagnostic image is before plus only the new tests/helpers. Diagnostic and fixed complete test modules match. The protected prior-nine/old-test suffix is 906,507 bytes with SHA-256 `3b6053e2ee7236399eb8a2bba1cc8e5bb047a06657d3f1e939c9889f7d6606f9`. Text test attributes increase from 376 to 379.

All three 5,567-row rosters retain membership and modes, with only the text row changed. Direct named Tree1 hashes match fixed text `87e82f09`, document `b8c41608` and core `621dfd82`. This is not fresh content hashing of all inherited inputs or new execution of core14. The incomplete checkpoint remains historical, as distinguished in `.claude/scratch/F-X346-parser-positions-feasibility-20261122/lower-observer-result-source/HND.md:7`.

## Ownership and Results

Packet `text.fixed.rs:15194` makes handles nonclone scalar observation indexes. Nodes own row and scalar-slot Vecs, not other nodes. No observer Drop recursively traverses children or allocates cleanup storage. Discarded nodes remain retained in the flat arena, with the real peak cost disclosed in `COST.md:13`.

The implementation records actual Field-only cache slots, including None for unobserved children, before the existing range insertion at `text.fixed.rs:15985`. Complex children move their one node into that same slot at `:16499`. Canonical extraction still selects parsed_cached_runs first. Only after the actual child take and successful geometry does transfer take its matching observation slot at `:14476`. Annotation cache cloning never clones an observation handle.

The transfer frame carries that handle into the atomic child payload at `text.fixed.rs:14498`. Actual ordered field_run insertion precedes reattachment at `:14610`. Reattachment is staged ownership, not publication. The old publish_complete_complex_result Result still gates advancement of the completed Field at `:14487`. Returned rows remain deferred until the enclosing runs.splice at `:16890`. Old Err, geometry absence, declined groups and global Pending retain separate behavior. Non-transfer roots explicitly discard only their result-descendant claims at `:16771`.

Node construction validates child-before-parent and unattached-child invariants before committing the node. Taking and reattaching slots update parent links. The final iterative walk checks strict index direction and its passed-root boundary, takes local batches and child slots once, and requires no auxiliary stack. See packet `text.fixed.rs:15361`, `:15410`, `:15437` and `:15479`. No value equality, name matching, duplicate cache enumeration or Source permission supplies these joins.

## Allocation boundary

New arena node, optional-handle slot and row/String container growth uses the checked fallible metadata path. First Pending stops new positive accumulation while old semantic work continues. See packet `text.fixed.rs:15328` and `:15361`.

That does not cover every allocation whose byte demand changes. Existing semantic builder/frame/completed/atomic Vecs still grow through their old infallible paths and now carry wider cfg(test) handle/slot state. The source concretely shows this in CompleteResultAtomicChild and CompleteResultTransferFrame at packet `text.fixed.rs:14367`, with old semantic push sites at `:14480` and `:14498`. A wider carrier can require more bytes than before. Its cost and potential failure exposure are real even though the container and allocation policy are inherited.

The selected contract distinguishes fallible node/slot/row growth from existing semantic parser allocation behavior, rather than promising universal fallibility. This implementation preserves that bounded distinction and discloses the widened carriers in `COST.md:5`. No universal recoverable-OOM, identical allocation frontier, fixed peak or funding conclusion is warranted. Actual fault production and broader resource qualification remain open. This disclosure does not convert infallible carrier growth into checked metadata allocation.

## Tests and limits

The tests use real raw paragraph construction, compare the ordinary returned model and establish actual ordered parent/legacy-child ownership before row assertions. The annotation case adds a leading run and direct comment reference, distinguishing Field-only slots and exercising the genuine dual-cache predicate. The decline case requires the real enclosing fallback before accepting zero rows. See packet `text.fixed.rs:33000`, `:33022` and `:33059`.

These premises remain uncompiled and unexecuted. No diagnostic RED, fixed GREEN, allocator failure or achieved fallback follows from source. Non-transfer and non-Run domains, full nested coverage, funding, full B2 and provider/formal/final gates remain open. No concrete additional finding in this source slice.

Pass ended. No remediation performed.
