# Development workflow

This document is the canonical reference for how features land in this
codebase. It is opinionated and load-bearing. **When in doubt, this file wins
over any other document**, including `CLAUDE.md` and everything in `docs/hld/`.
Those describe the product. This describes the process.

## Cybersecurity scope and stop rule

Cybersecurity work is out of scope for this repository's agent workflows.
Do not start or delegate security audits, vulnerability research, exploit
development, penetration testing, cryptanalysis or other cybersecurity work.
Before dispatch, identify cybersecurity-specific requirements and tests in mixed
work. Follow the user-approved scope, record excluded checks as skipped, and
continue the independent ordinary implementation and verification.

If any tool, platform or helper reports `possible cybersecurity risk`, stop
the affected task immediately. Cancel its active work where possible. Skip the
flagged check and the task that invoked it, even if the work began as an
ordinary functional test. Do not retry, rephrase, reproduce, investigate,
delegate or move the task to a different tool, model, environment or workflow.
Do not change or disable the platform safeguard. Keep existing changes and
evidence in place, record the stop in the task's existing progress record and
tell the user what was skipped. When the alert identifies an isolated check,
record that check as skipped. Continue only separately scoped work that does
not rely on the flagged task. If the alert cannot be isolated below the
sprint feature, or the flagged work remains necessary to meet its approved
acceptance, mark the F-ID `blocked` and skip it on resume. Its dependents stay
blocked and its work cannot be integrated or counted as complete.

## Atomic feature rhythm

Every F-ID flows through the same five steps:

```
1. /design F-XXX               Write the design plan, get aligned
2. /start-feature F-XXX        Mark in-progress, create test stubs
3. ...implement...             Code plus tests
4. /verify --scoped F-XXX      The feature gate must pass
5. /complete-feature F-XXX     Update tracking, commit
```

Required before completion:

```
4a. /microscope F-XXX --working   Review the implementation diff
```

`/microscope` is not optional and not skippable. Its exit condition is zero
defects and zero smells, iterating in numbered passes until it reaches that.

Keep each F-ID implementation limited to its approved design. The worker runs
unique local RED/GREEN regressions, F-ID-bound fast `/verify --scoped`,
and a zero-finding `/microscope`. Batch related local regressions that share a
test binary when practical, preserving each case's actual RED/GREEN outcome.
Use scoped checks between edits and rerun affected cases after meaningful
source changes. Do not repeatedly compile a large binary solely to add one
more case. Schedule the full, unfiltered `rdocx` `regression_test` binary once
in the final integrated workspace run. At story handoff, verify the named
affected cases, acceptance checks and mutation tests. If a cross-cutting
failure cannot be isolated with those cases, an early unfiltered run can
identify the failing tests. Record the reason and results in the existing
progress note, then rerun the affected cases during remediation.
External oracles, complete suites and risk riders remain due in the
final integrated union, with pending checks explicit.
Run `/verify --full` and `/sprint-review` once over the final integrated
sprint result. A formal dependency-prefix checkpoint completes its reviewed
prerequisite using scoped evidence and focused integration checks so a
dependent F-ID can start. This narrow provider implementation completion
exception requires an explicitly approved genuine LOCAL provider gate actually
passed, applicable scoped evidence, clean microscope and an integrated source
ancestor of the consumer Base. It may set existing run state completed and
BACKLOG/CURRENT_SPRINT done to satisfy the dependency edge, while the plan stays
approved with named final rider debt retained. AS_BUILT, SPRINT_TRACKER and final
plan completion wait for actual final acceptance and are written once. An
unperformed oracle-only dependency gate cannot qualify. Reviewed status alone
cannot unblock a formal dependency. No full workspace or sprint review runs at
this prefix checkpoint.
The release workflow consumes the closed sprint's applicable full and metadata
proof when the reviewed sprint and clean main merge trees are exact and relevant
inputs remain unchanged. It shares that evidence across requested families,
consumes included packaging evidence, and retains fresh mutable preflights and
final approval after
`/close-sprint` has merged and pushed `main`. A prepared family tag points to
that exact reviewed main merge SHA.

Review commands never patch the diff they audit. When an orchestration command
such as `/run-sprint` invokes a review, the completed review returns control to
the orchestrator. It may enter a separate remediation phase and launch the next
independent review pass in the same user invocation. The boundary separates
review from remediation, not one agent session from the next.

### Acceptance contracts and composition checks

Every model follows the same canonical commands and skills. Model names do not
relax gates or permit an implementer to claim another model's independent
review. A requested reviewer is retained in sprint run state. If the host
cannot invoke that reviewer, stop at a review handoff with actual source,
findings, evidence and pending checks. Do not record a clean review on its behalf.

Before implementation, the design must include a consumer map, numbered
observable acceptance criteria and a discriminating test matrix. Each criterion
names concrete input, expected output or refusal, affected consumers and exact
local/final evidence. Map every issue criterion separately. Missing or
unreduced criteria remain explicit, not silently dropped by a passing PR script.
Public signatures, compatibility changes and resource budgets need an explicit
design decision. Do not infer them from a contributed patch.

Apply `/design`'s validation checklist before approval. Verify factual
compatibility claims against pinned primary sources before proposing product
choices. Public contracts cover omission, clearing, units, numeric ties,
ownership and schema-valid placement where applicable. Every unresolved
decision has a stable sprint-wide ID and appears in the consolidated question
round. Improving instructions does not approve existing draft recommendations.

Approval also requires `/design`'s contract closure pass: every promised
operation has a callable API and evidence, supported kinds match payloads,
repeated signatures agree, and imported states have explicit read/preserve/edit
behavior. A populated template and answered decisions are insufficient.

An active worker may predate a canonical contract revision. Before continuing,
its owner acknowledges the applicable plan and instruction revisions and their
effect on local work in the existing progress record. Preserve dirty work and
keep shared trackers on the canonical branch. Integration reconciles against
the latest approved contract without replacing it with an older worker copy.

Plan in dependency order without pretending the providers are implemented.
Dependent drafts may use proposed in-sprint contracts. Dependent approval
requires approved provider contracts. Implementation still requires actual
dependency completion, including the required prefix checkpoint. External
unfinished dependencies remain explicit blockers.

Identify where the same rule reaches evaluation, cached state, serialized
output, layout, bindings or CLI. Compare the same source through the affected
consumers and lifecycle stages. A shared formatter does not prove its callers
supply equivalent defaults or context. Audit copied selection, scope, unit and
refusal policy. Reuse an existing concrete policy owner when practical.

Choose risk-based combinations, not an exhaustive product of every dimension.
Use zero/one/many collections, implicit/explicit scope, legacy/versioned modes,
direct/nested owners and before/after update and reopen where applicable. Name
the plausible wrong implementation each decisive fixture rejects. A one-level
number cannot distinguish relative and full context. Save/reopen cannot prove
that earlier live handles survived the mutation. Inspect actual positioned or
rendered values when the criterion promises rendering, not only cached XML.
These are local regressions unless an external oracle is explicitly needed.

After completion metadata changes, run the checks whose inputs changed. Product
evidence can remain applicable while a backlog/capability policy result becomes
stale. Reconcile status, ownership, capability evidence and plan text before
final freeze. The metadata-adoption helper checks current capability ownership,
including unresolved rows pointing at completed stories. It does not replace
other affected policy checks or invent an execution at the new metadata SHA.
Never rerun unaffected product/native gates solely for completion paperwork.

The trigger is the S95.11/S95.2 independent evaluation: local tests missed
cross-consumer numbering, empty implicit-loop scopes and post-gate status drift.
Record this trigger in F-X259's eventual AS_BUILT Notes for future sessions.

The S95.3 review adds concrete closure checks to the existing design and review
commands: lifecycle destination invariants, exact binding coverage and actual
raw-XML validation. `/verify` owns the distinct build, artifact and semantic
outcome requirements. Preserve that review as historical evidence. Process
clarifications do not fix its product findings, satisfy missing native evidence
or permit closure. Attribute this follow-up trigger in the eventual process
change's delivery notes, separately from product remediation.

S95.3 pass 2 retained the same nested-placement and XML-validation defects on
different inputs after direct-case repairs. `/implement-feature` owns the
targeted remediation discipline: invariant and caller analysis, a different
discriminating case where applicable, honest RED provenance and escalation
after repeated failed repairs. Preserve supported input contracts during fixes.
This instruction update does not close those findings or supply Word evidence.

The later focused S95.3 reviews also exposed a separate repeating-section
publisher using an equivalent predicate. Consumer coverage therefore includes
all publishers of the invalid state, not only callers of the first repaired
helper. Keep that coverage in the existing plan. Escalation names the actual
recipient and role and preserves sole-writer ownership. Review and repair
handoffs are distinct. These controls are defined in `/implement-feature` and
do not replace a missing native acceptance observation.

S95.3 Issue398 review found stale accepted text in a Codex-authored cache after
`Run.add_tab` and `Run.add_break`. Those existing publishers preserve owner
scopes. The design, implementation and differential-testing instructions now
require fact-changing publication coverage even when identity or revision stays
unchanged. Its follow-up also requires proving immutable and mutable accessors
select the same physical owner, since controlled content can change ordinal
meaning. This applies to every model. Record the trigger in F-X259 delivery
notes. These instructions do not close the product finding or replace pending
release measurements and native qualification.

The S95.3 release qualification exposed a separate binding-contract gap after
runtime suites passed: a missing export and range stub, an unusable typed
factory constructor, a misleading visible empty-sequence default and a stale
bullet return union in typed smoke. Implementation, microscope and the
binding reference now require concrete public typed uses, aligned export paths
and observable default signatures. Whole installed typing/stub checks remain
final riders. Record this trigger in F-X263 delivery notes. Instruction changes
do not repair a package or turn a failed typing run into a pass.

S95.3 pass4 found a remaining context-dependent customXml wrapper bypass after
nested-sdt checks passed. Implementation and microscope now require admitted
wrapper inventories, inherited destination grammar and compatible metadata
controls. This refines the existing placement invariant, not general imported
XML validation. Record this trigger with the B2 amendment, without rewriting
prior reports or treating instructions as product remediation.

The subsequent typed-context investigation found compatible empty payloads
still published repeating types inline. Type changes could also retire an
owner marker without preserving item context. Design, implementation and
microscope now separate physical type placement, payload grammar and enclosing
owner requirements, including inverse transitions. Preserve primary-source
containment versus immediate-parent distinctions. Record this refinement with
the B2 amendment. Instructions do not qualify a changed product artifact.

S95.3 pass5 exposed a modeled serializer changing imported type-marker identity
before a namespace-qualified placement guard. Implementation and microscope now
trace transformations before validation, distinguish raw passthrough from
modeled serialization, and compare expanded namespace identity after staging.
Alias and local-shadow controls must preserve compatible edits and opaque
metadata as well as prove refusal. Record this trigger with the B2 amendment.
Instruction changes do not qualify repaired source or its installed artifacts.

Repeated host disk-space pressure prompted a mandatory `hygiene` check in
`/microscope` on 2026-12-11. Every microscope pass audits untracked worktree
files, feature-created ad hoc artifacts in `.claude/scratch/`, `/tmp` or
sibling directories, and any new test or helper that writes temporary files
without guaranteed cleanup, flagging leftovers as defects for remediation to
remove before completion. Record this trigger in the next AS_BUILT entry's
Notes for future sessions.

### External CI source availability

Use the source availability checkpoint in `/run-sprint` when a required
external CI gate needs reviewed source on GitHub. This applies to both a new
feature workflow with a validated handoff and an existing workflow required
by the integrated sprint gate. The existing-workflow route requires the
applicable local sprint checks to have passed, all retained work to be
integrated and the required hosted evidence to be unavailable for that
source. Record any approved carry before using this route.

Only a fast-forward push of the clean, independently reviewed canonical
sprint ref is authorized at this checkpoint. Keep completion ledgers,
dependency unblocking, the main merge, tags and publication pending. Record
the exact remote, ref, SHA and named external checks. Bind actual successful
CI evidence to the reviewed source before ordinary completion.

Keep deciding hosted runs for the same protected source ordered. Resume the
recorded run when possible. When another run is required, wait for earlier
applicable attempts to reach terminal state. Dispatch only when the new run
will start strictly after every earlier attempt's observed upper bound.

## S96.1 approved-story implementation ruling

The user directed on 2026-11-24: "keep implementing in parallel where design is complete". For S96.1, an approved story with completed dependencies may start or resume while unrelated sprint plans remain draft. This sprint-specific ruling supersedes the all-designs-first barrier in `/run-sprint`. It does not approve any draft or waive an unresolved question within the selected story.

Use at most two product-source writers, isolated worktrees, explicit non-overlapping source ownership and one sequential Rust compiler lane. Preserve existing dirty workers and their recorded Base. All normal claim, independent review, scoped verification, prepare, integration and final sprint gates still apply. Record this trigger in the next delivery entry's Notes for future sessions.

## Parallel work

One F-ID at a time in one worktree is the normal case. When several independent
stories are ready at once, they run in parallel worktrees instead, and the
rhythm gains three steps:

```
/claim-feature F-XXX claude ../rdocx-fxxx   Branch and worktree, one commit
...the normal rhythm, inside that worktree...
/complete-feature F-XXX --prepare           Handoff, no sprint ledgers
/integrate-feature F-XXX work/f-xxx-claude  Back onto the sprint branch
```

`/run-sprint` drives all of this for a whole sprint, including the design phase
that has to come first. The rules that make it safe:

- **Only one agent may write a given worktree.** Two agents never implement the
  same F-ID.
- **Workers do not write the sprint's totals.** `AS_BUILT.md` and
  `SPRINT_TRACKER.md` belong to the integrator. Two parallel appends to a single
  ledger is a conflict in the one file that must not have one.
- **The hash-harness baseline is exclusive.** There is one baseline. Two
  stories re-recording it in parallel produces a delta nobody can attribute.
- **Integrated verification happens once, over the integrated result.** A
  worker's `/verify --scoped F-XXX` is feature evidence, not a substitute for
  the sprint's full gate. Two features that are individually correct and
  jointly wrong are invisible until they are merged.
- **A worker's claims are validated, not trusted.** `/complete-feature
  --prepare` writes `.claude/handoffs/F-XXX-ready.md`, and `/integrate-feature`
  refuses a branch whose handoff does not validate.
- **Never resolve a semantic conflict automatically.** Reconcile against both
  approved design plans, then re-review.

Worker branches are retained through integration, full verification and sprint
review. After a handoff is consumed and its local integration commit is
recorded, a clean completed worker worktree may be removed without `--force`
to save disk space. The branch remains available to recreate the worktree if
review needs it. After `/close-sprint` has merged and pushed both `main` and
the sprint tag, it removes completed worker branches and any remaining clean
completed worker worktrees. It never removes an uncommitted worktree, a
carried worker or an unrelated worktree.

## The command surface

Every command is defined in `.claude/commands/<name>.md`, and that file is the
contract. This table exists so you can find the right one, not so you can skip
reading it.

| Command | Does | Writes code |
|---|---|---|
| `/design` | Write the design plan. `--draft` defers the questions | no |
| `/start-feature` | Mark in-progress, create test stubs | stubs only |
| `/implement-feature` | Build against the plan and the stubs | yes |
| `/microscope` | Adversarially review one F-ID's diff | no |
| `/verify` | The gate | no |
| `/complete-feature` | Trackers, HLD, commit. `--prepare` for a worker | no |
| `/claim-feature` | Branch and worktree for parallel work | no |
| `/integrate-feature` | Bring a worker branch onto the sprint branch | no |
| `/run-sprint` | The whole sprint, design through review loop | yes |
| `/sync-sprint` | Open a sprint, create its branch | no |
| `/sprint-review` | Review the integrated sprint delta | no |
| `/release` | **The only command that creates `v*` release tags or starts publication** | no |
| `/close-sprint` | **The only command that merges to `main` or creates `sNN` tags** | no |
| `/sync-status` | Audit the trackers against each other | `--fix` only |
| `/audit-spec` | Audit the spec set against the code | no |
| `/realign-docs` | Repair accumulated documentation drift | no |
| `/spec-bump` | Version and tag the spec set | no |
| `/impact` | Trace what a proposed change would touch | no |
| `/study-crate` | Build understanding of one crate | no |
| `/differential` | Run the corpus against python-docx and python-pptx | no |
| `/regen-fixtures` | Rebuild generated artefacts | no |

The reference material commands cite lives in `.claude/skills/`:
`voice-rules`, `hld-discipline`, `risk-routing`, `differential-testing`.

## Every agent, one workflow

Claude, Codex, Grok and other implementing models follow the same rules. `.claude/commands/` and
`.claude/skills/` are canonical for every agent, and `AGENTS.md` is the entry point
for any agent that does not read `CLAUDE.md`.

Codex discovers repository skills under `.agents/skills/<name>/SKILL.md`. Those
files are **generated adapters**, each pointing back at its canonical source
with that source's SHA-256. They are never hand-edited, and a copy of the
workflow is never checked in, because a drifted copy is worse than no Codex
support: the two agents would follow different rules while believing they
agreed.

```bash
python3 scripts/sync_agent_skills.py           # regenerate after any edit
python3 scripts/sync_agent_skills.py --check   # what /verify step 6 runs
```

Adding a command means adding `.claude/commands/<name>.md` with a `description`
in its frontmatter, then regenerating. The description is required, since it is
what both hosts show in their command list.

An agent claims work under its actual lowercase host identity, such as `claude`, `codex` or `grok`, which is what the `Owner` column
in `CURRENT_SPRINT.md` records and what the `work/<fid-lower>-<agent>` branch
name carries.

## Sprint cadence

- Sprints are about 2 weeks of focused work.
- The sprint clock starts at the first `/start-feature` of that sprint, not at a
  fixed calendar date.
- Each implementation sprint carries 3 to 7 F-IDs from the active milestone.
- A plan-defined validation boundary may carry zero F-IDs. Its
  `CURRENT_SPRINT.md` must declare `**Validation-only**: yes`, and `/run-sprint`
  skips design, workers and feature ledgers while retaining the full verify,
  review and close gates.
- Long milestones span several sprints. M7 has 4, M10 has 4, M1 has 2.
- 13 milestones and 36 sprints to v1 per `docs/hld/14-development-backlog.md`.

## Where things live

| Artifact | Location | Updated by | Lifetime |
|----------|----------|------------|----------|
| Spec set | `docs/hld/00-vision.md` through `15-build-and-toolchain.md` | Rare, when scope changes | Permanent |
| Story definitions | `docs/hld/14-development-backlog.md` | Hand-curated | Permanent |
| Backlog status | `docs/sprints/BACKLOG.md` | `/complete-feature`, `/sync-status` | Live |
| Sprint roadmap | `docs/sprints/SPRINT_PLAN.md` | Hand-curated, rarely changes | Live |
| Active sprint | `docs/sprints/CURRENT_SPRINT.md` | `/sync-sprint SNN` | Replaced per sprint |
| Velocity log | `docs/sprints/SPRINT_TRACKER.md` | `/complete-feature`, `/close-sprint` | Append and update |
| Completion log | `docs/sprints/AS_BUILT.md` | `/complete-feature` | Append-only |
| Design plans | `.claude/plans/F-XXX-design.md` | `/design` | Tracked in git |
| Review findings | `.claude/reviews/F-XXX-<aspect>-pass-N.md` | `/microscope` | Tracked in git |
| Sprint reviews | `.claude/reviews/SNN-sprint-review-pass-N.md` | `/sprint-review` | Tracked in git |
| Worker handoffs | `.claude/handoffs/F-XXX-ready.md` | `/complete-feature --prepare`, consumed by `/integrate-feature` | Tracked, then deleted on integration |
| In-flight notes | `.claude/scratch/F-XXX-progress.md` | Hand-edited between sessions | Gitignored |
| Sprint run state | `.claude/scratch/SNN-run.json` | `/run-sprint`, `scripts/sprint_workflow.py` | Gitignored |
| Command definitions | `.claude/commands/*.md` | Hand-curated | Permanent |
| Reference skills | `.claude/skills/*.md` | Hand-curated | Permanent |
| Codex adapters | `.agents/skills/<name>/` | **Generated.** `scripts/sync_agent_skills.py` | Tracked, never hand-edited |
| Agent guidance | `CLAUDE.md`, `AGENTS.md` | Hand-curated | Permanent |
| Settings | `.claude/settings.json` (project), `.claude/settings.local.json` (gitignored) | Rare | Live |

**There is exactly one of each.** Never create a second backlog, tracker, design
plan or review record.

## The design plan is a machine-consumed contract

`/design` writes `.claude/plans/F-XXX-design.md` with these sections, and later
commands execute against them:

| Section | Consumed by |
|---|---|
| `## Spec reference` | `/start-feature`, which **refuses a whole-document citation.** Name sections |
| `## Consumer map` | implementation and review, including caller context and lifecycle comparisons |
| `## Behavior contracts and evidence` | design validation, exact API/numeric/schema behavior and pinned factual sources |
| `## Dependency readiness` | approved provider contracts for design, actual completion before implementation |
| `## Acceptance criteria` | numbered observable behavior, linked local and final evidence |
| `## Test matrix` | discriminating combinations and the wrong behavior each rejects |
| `## Test plan` | `/start-feature` step 5, which creates the stubs |
| `## Implementation checklist` | The implementing session |
| `## HLD impact` | `/complete-feature`, which updates **exactly those files** |
| `## Open questions` | `/design`, which asks them before writing code |

This is what stops the specification rotting. A story that changes behaviour the
HLD describes must name the section, and completion updates it.

## Voice rules

Enforced by `/verify` over tracked Markdown under `docs/`, `.claude/plans/`,
`.claude/reviews/`, `.claude/commands/`, `.claude/skills/`, over `CLAUDE.md`,
`AGENTS.md` and this file, and over commit messages.

- **No em-dash.** Use a comma, a hyphen, or rewrite the sentence.
- **No en-dash.** Write `M1 to M6`, not a dashed range.
- **No semicolon in prose.** Use a full stop or a comma.

Prose only. Code, identifiers and code comments are exempt. The full rule,
including what the scanner already exempts, is in
`.claude/skills/voice-rules.md`.

The reason is consistency of voice across a document set that several sessions
write into over many months.

## Test taxonomy

Six categories, defined in `docs/hld/12-testing-strategy.md`. Every design plan
picks the applicable ones and names exactly one as the story's test gate.

`unit`, `integration`, `regression`, `round-trip`, `golden`, `differential`.

**No binary fixture files.** Fixtures are constructed in code, including image
headers with precomputed CRCs. The deck corpus is the one exception and lives
outside the published crates.

Regression tests are **named as sentences describing the failure they prevent**,
so a reintroduction is obvious from the test name rather than from a diff.

## The hash harness

From M1 until M6 closes, **every PR gates on the output-stability harness.**

- An unexplained delta blocks the merge.
- An intentional behavioural change lands as its own labelled commit, with the
  expected delta stated in the message and reviewed.
- Never fold a behaviour change into a file move.

This exists because the extraction changes unit conversion and text-shaping
inputs, which alter output without failing to compile. The existing 320 tests
cannot see that class of defect.

## Git workflow

Per-sprint branches off `main`, named `sprint/sNN`. Every F-ID commit lands on
the active sprint branch, never directly on `main`.

Parallel work adds `work/<fid-lower>-<agent>` branches, cut from the sprint
branch head at claim time and squashed back by `/integrate-feature`. Their
branches are retained until `/close-sprint` has pushed the integrated sprint.
Clean integrated worktrees may be removed earlier. Worker branches are never
pushed unless asked.

- `/sync-sprint SNN` creates the branch off the latest `main`.
- `/claim-feature` cuts a worker branch from the sprint branch head.
- `/complete-feature` commits to the sprint branch.
- `/integrate-feature` squashes a worker branch onto the sprint branch.
- `/release vX.Y.Z` tags an already reviewed sprint SHA and starts publication.
- `/close-sprint SNN --next SMM` validates readiness, merges to `main` with an
  explicit merge commit, creates the annotated `sNN` tag, pushes both, removes
  completed worker worktrees and local branches, reconciles contributed PRs
  and issues against integrated acceptance evidence with human-written
  contributor thanks, then runs `/sync-sprint` for the next sprint.

Only `/close-sprint` may touch `main` or create an `sNN` sprint tag. Only
`/release` may create or push a `v*` release tag or start crates.io
publication. `/spec-bump` may create a local `spec-v*` tag but never pushes it.
No command crosses those namespaces implicitly.

Release notes carry a reviewed selected-family contribution inventory. Every
included GitHub issue and pull request is linked in the rendered changelog
body, and every authenticated external reporter or contributor receives
specific credit for the included outcome. `/release` reports the inventory and
planned comments before its separate final approval. After publication and
release-body verification, it posts one release-bound thank-you comment to
every included record and records the resulting URLs before completing the
release F-ID.

Commit message format, set by `/complete-feature`:

```
F-XXX, short title

One paragraph: what was built, why, and any non-obvious choices.

Tests, summary line
Harness, unchanged | expected delta and its justification
```

**No `Co-Authored-By` trailer, ever.**

Push to the sprint branch only when `/verify` passes locally.

## Sub-IDs when a story splits

If an F-ID grows into several natural chunks, letter-suffix the children:
`F-064` becomes `F-064a`, `F-064b`, `F-064c`. Each child gets its own design
plan and AS_BUILT entry. The parent closes only when every child closes. Update
both `docs/hld/14-development-backlog.md` and `docs/sprints/BACKLOG.md`.

Two stories are already sized `XL` and are expected to split: F-064, the
DrawingML text model, and F-098, shape text layout.

## Resuming mid-F-ID

1. Read `.claude/plans/F-XXX-design.md`, which is the contract.
2. Read `.claude/scratch/F-XXX-progress.md`, which is the in-flight memory.
3. Authenticate recorded local evidence against current source. Run only
   missing or invalidated affected checks. Run F-ID-bound `/verify --scoped`
   when locally ready, reusing applicable observations without rerunning them.
   If an older plan lists the unfiltered `rdocx` regression suite as local,
   carry its configuration to the final sprint gate and run its affected
   cases locally.
4. Continue.

Never resume from the diff alone.

## Escalation triggers

| Signal | Response |
|--------|----------|
| An F-ID consistently exceeds 2x its estimate | Split into `F-XXXa`/`b`. Update both backlogs |
| `/verify --scoped` exceeds 10 minutes on changed files | Investigate the slow check and narrow the feature scope without dropping named final qualification |
| The hash harness shows an unexplained delta | Stop. Do not proceed until it is explained |
| Corpus round-trip failures appear with no recent parser change | A corpus deck changed, or a dependency did. Find the root cause |
| A sprint exceeds 4 calendar weeks with no completion | Replan. Too many F-IDs in flight, or the scope is wrong |
| The same F-ID restarted 3 times from scratch | The design plan was wrong. Reset to `/design` with explicit questions |
| Velocity diverges from the plan by more than 30 percent over 3 sprints | Replan the remaining milestones rather than absorbing it |

## When this file changes

A process change is an ADR-sized event.

1. Note the trigger in the next AS_BUILT entry's "Notes for future sessions".
2. Update this file.
3. Update the affected `.claude/commands/*.md` and `.claude/skills/*.md`.
4. Run `python3 scripts/sync_agent_skills.py` and commit the regenerated
   `.agents/skills/` alongside. `/verify` fails otherwise.
5. Commit the workflow change **separately** from any feature change, so the
   rationale is legible in `git log`.
