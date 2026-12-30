# F-X593, Scope the README CI badge and handle cancelled SemVer jobs

**Status**: approved
**Sprint**: S100
**Size**: M
**Depends on**: F-X592, completed in S99.3

## Problem

S99.3 main CI run 52525185804, attempt 5, recorded the Apple Silicon native
SemVer job as cancelled with an empty runner name and no recorded steps.
The current CI gate and unified release workflow both require a completed
three-host SemVer union. The maintainer approved a cancellation policy that
allows release when the other release checks pass and a completed SemVer
failure remains blocking.

The README badge takes the latest main run across triggers. The failed manual
run 52589732600 produced a red badge even after the push run 52525185804
passed on the same source. The scoped badge returned passing.

## Spec reference

- `docs/hld/15-build-and-toolchain.md`, unified family tag workflow and release qualification.
- `.claude/commands/verify.md`, full SemVer evidence consumption.
- `.claude/commands/release.md`, publication preflight and final approval.
- `.github/workflows/ci.yml`, native producers, signer and CI gate.
- `scripts/sprint_workflow.py`, exact-source authority and registry inventory.

## Consumer map

| Consumer | Entry point | Contract |
|----------|-------------|----------|
| README badge | `README.md` CI badge and Actions link | Report main push CI with independent branch and event selectors. |
| Native SemVer producers | Linux, Apple Silicon and Windows jobs in `ci.yml` | Schedule each host independently of the other hosts' conclusions. Retain the actual job conclusion. |
| Native signer | `_prepare_release_semver_signing(target, producer_outputs, destination)` | Sign successful producers individually using the existing exact job, artifact and source binding. |
| CI gate | `ci-gate` in `ci.yml` | Check the ordinary jobs and report explicit native outcomes. An explicitly cancelled producer is admissible when all other applicable checks succeed. |
| Release preflight | `release-semver TAG --check-evidence ... --release-candidate` and `semver-evidence` in `wheels.yml` | Apply the same cancellation rule on exact-source completed CI. Refresh selected-family registry inventories even if every native producer was cancelled. |
| Publishers | Release assets, npm, PyPI, crates.io and GitHub release jobs in `wheels.yml` | Require approved exact-source release qualification and the existing package, artifact and publication checks. |

## Acceptance criteria

| ID | Input | Required outcome |
|----|-------|------------------|
| A1 | One exact-source native producer cancelled before a result, remaining native producers succeed, ordinary CI completes | Permit qualification and list the cancelled host and attempt separately from verified results. |
| A2 | All native producers cancelled, ordinary CI completes | Report all three cancellations and zero verified native hosts. Require the remaining independent checks, including live registry checks, to pass. |
| A3 | A native producer completed with a failure, or the available attempts include an unresolved failure followed only by native cancellation | Block release and report the failing attempt. Require a subsequent verified native success to resolve it. |
| A4 | Native success with missing or invalid signed evidence, unsuccessful signing for a successful producer, missing or ambiguous CI metadata, or cancellation of ordinary CI | Block release. Cancellation applies to native producers with an explicit GitHub conclusion. |
| A5 | Any allowed cancellation with an occupied version, failed installation, invalid release asset, or incomplete publication approval | Block publication through the corresponding existing gate. |
| A6 | Passing main push and newer failing manual run | The badge selects the push result. A failing main push remains visible. |

## Approach

Use the GitHub CI badge with `branch=main&event=push` and label it Main CI.
Link to the workflow filtered to main push runs.

Track native producer cancellation as a distinct exact-source observation.
Use the deciding workflow's GitHub job metadata. Select applicable attempts
with the existing ordering rules. Carry verified native results and recorded
cancellations as separate fields in the qualification output. Retain the
existing receipt, origin and artifact verification for successful producers.
Keep `native` for verified results and add `cancelled_native` keyed by host
with the selected job ID, run ID and attempt. For `--check-evidence` with no
paths, allow qualification only when every host has an admissible cancellation
in the independently collected authority.

Keep the ordinary CI decision independently available. The
`check_result` calls for ordinary CI jobs retain their success rule.
`_collect_release_semver_authority` records the exact producer conclusion
separately from the sign and CI gate conclusions. An explicit cancellation
may affect only the native producer disposition. A cancelled signing job
for a producer that succeeded remains blocking. An absent or running job,
a timeout, or a skipped required native check has no cancellation outcome.

Reuse attempt ordering and require an unambiguous maximal observation for
each current-source target. A cancellation supersedes an earlier
cancellation. An unresolved actual producer failure remains blocking until
a later verified success for that target resolves it. Failures of ordinary
CI remain observable under their own gate. Apply the same rules to the CI
gate decision and external release preflight. The release selector still
requires a completed exact-source ordinary gate with a successful
conclusion, and independently collects the actual GitHub job identities.

Try the current workflow topology first. Make the native producers
independent, require signing for each successful producer, and let the
CI aggregate record the explicit cancellation alongside its independent
ordinary result. In a hosted qualification attempt, verify the job and
run conclusions for cancellation of one native producer. If GitHub rolls
that cancellation up to the workflow, require a terminal run whose only
non-success is the admitted cancellation and whose ordinary gate passed.
A failed or cancelled ordinary gate, a missing owner or evidence artifact
for a successful check, or an unexplained aggregate failure is blocking.
If the current workflow cannot expose a reliable ordinary result, a
separate scoped workflow would need its own reviewed design.

Keep version and inventory validation independent of successful native packets.
Run the existing registry checks for the selected family before qualification
and again at the established publication boundary. Use the normal sprint
close and release route if a new reviewed source is needed.

## Dependency readiness

F-X592 is done. The released source is the S99.3 close. Both package families
published under that source's policy.

## Behavior contracts and evidence

The badge branch and event parameters follow the [GitHub status badge
documentation](https://docs.github.com/en/actions/how-tos/monitor-workflows/add-a-status-badge).
GitHub job conclusions supply the cancellation observation. An unsigned
successful producer, contradictory history involving a completed failure,
or an unsuccessful ordinary CI gate still blocks qualification.

## Test matrix

| Input | Expected outcome | Wrong behavior rejected |
|-------|------------------|-------------------------|
| Newer manual failure and older main push success | Main badge passing | Omitting the event filter |
| One or all native jobs cancelled with successful ordinary CI | Exact cancellation identities reported | Reporting cancellation as verified success |
| Completed failure followed by cancellation | Qualification blocked | Hiding earlier compatibility failure |
| Successful job with missing proof or failed ordinary CI | Qualification blocked | Dropping normal evidence or CI requirements |

## Test plan

- Exercise the existing CI and release workflow contract tests with the
  outcomes in A1 through A6. Include a signing failure paired with a
  separately cancelled producer.
- Run a hosted final-source test in which one native producer is cancelled
  and ordinary CI finishes. Verify the exact release preflight records that
  disposition. Add a completed native failure control to the workflow
  contract tests.
- Run the full verification and both family build-only rehearsals on the
  reviewed release candidate. Verify Apple Silicon CLI and Python artifacts.
- Check prose, agent skill synchronization and the deterministic hash harness.

## HLD impact

- `docs/hld/15-build-and-toolchain.md`
- `docs/hld/10-bindings-spec.md`, current hosted SemVer requirement.

## Risk routing

Release scripting requires full-source verification, an independent review
and separate final approval at the reviewed release SHA. Product version
carriers and package contents are outside this policy change.

## Hash harness

Unchanged. This story changes documentation and CI policy.

## Implementation checklist

- [ ] Scope the README badge and verify its selection.
- [ ] Add the cancellation decision and regression cases.
- [ ] Exercise the hosted cancellation and completed failure controls.

## Open questions

No outstanding maintainer policy choice. The approved first implementation
uses the existing CI workflow. Hosted confirmation of the aggregate outcome
remains required by A1. If the selected topology cannot meet that contract,
revise the design before using a separate workflow.
