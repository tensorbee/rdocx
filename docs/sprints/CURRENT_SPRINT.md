# Current Sprint, S99.1

**Milestone**: X, Cross-cutting.

**Goal**: Reproduce the December 2026 Word benchmark and identify the largest
measured gaps in DOCX-to-PDF conversion and rendered redlines. Qualify an
integrated candidate on macOS against the frozen corpus, including
Word Accept All and Reject All results. [Issue 456 benchmark baseline](https://github.com/tensorbee/rdocx/issues/456#issuecomment-7849469111)

## Spec references

- `docs/hld/03-architecture.md`, for comparison source ownership and publication boundaries.
- `docs/hld/04-opc-and-packaging.md`, for physical relationship custody and repair-free package output.
- `docs/hld/08-rendering-spec.md`, for font selection, line and page layout, deterministic output and revision views.
- `docs/hld/12-testing-strategy.md`, for pinned Word differentials, held-out controls and reporting.
- `docs/hld/14-development-backlog.md`, for Issue 456 acceptance thresholds, dependencies and scope.

## The wave

| F-ID | Title | Size | Status | Owner |
|------|-------|------|--------|-------|
| F-X431 | Reproduce the 2026-12 Word benchmark lanes | M | done | - |
| F-X432 | Resolve Office font discovery and family matching | L | in-progress | codex |
| F-X433 | Fix remaining conversion failures and clean pagination | L | pending | - |
| F-X434 | Improve tracked PDF markup fidelity | L | pending | - |
| F-X435 | Produce redlines that reopen in Word | L | pending | - |
| F-X436 | Expand comparison coverage with verified custody | L | pending | - |
| F-X437 | Qualify the integrated benchmark candidate and leaderboard rank | M | pending | - |

## Sequencing note

F-X431 freezes the benchmark edition, tool and font identities, published
denominators and held-out cohort. F-X432 and F-X435 then form separate conversion
and redline workstreams. The font results inform the clean pagination and
tracked markup work. The repair-free redline controls precede expanded strict
comparison coverage. F-X437 qualifies the integrated candidate after both
workstreams have delivered.

The implementation waves are F-X431, then F-X432 and F-X435, then F-X433
and F-X436, then F-X434, then F-X437. The conversion and redline providers
each need a checkpoint before their consumers start. F-X433 and F-X434
have separate waves to keep their shared Word layout and regression paths
exclusive. Split any later wave if measured fixes reach the same files,
test binary or deterministic baseline.

The sprint covers ordinary document conversion and revision interoperability.
Apply the repository stop rule to any affected task.

## Approved platform scope

The user deferred native Windows work because no Word for Windows runner
is available. S114 owns the Windows baseline and fonts (F-X439), conversion
and tracked PDFs (F-X440), redlines (F-X441), and integrated Windows rank
qualification (F-X442). Published Windows receipts below remain baseline
evidence. S99.1 retains its Mac gates, including the independent rank rerun.
F-X435 still needs a usable Word-open diagnostic or an ordinary reduction
on Mac. F-X432 resumes from the verified Mac font patch and needs its
scoped review and dependency checkpoint.

## Intake and benchmark provenance

- Issue 456 comment `7849469111` is the external sprint contract. F-X431
  reproduces the reported results, F-X432 covers font selection, F-X433
  covers conversion completion and the clean cohort, F-X434 covers markup,
  F-X435 and F-X436 cover redline generation and Word behavior, and F-X437
  owns independent candidate rank qualification. The open PR 462 is already
  assigned to S100. No additional open issues or PRs were assigned to S99.1
  at intake.
- The edition ref in Issue 456 returned 404. The publisher's reports, manifests
  and machine-readable lane results were located at upstream commit
  `8a050823210d6486967303d949f6c43df644dec2`. F-X431 records the exact
  manifest, report and scoring identities.
- Keep restart-safe, compact receipts for runs and any unreproducible native
  witnesses. Use a single bounded staging area for reproducible corpus data and
  generated PDFs. Remove bulk staging outputs after scoring and keep the
  existing periodic cleanup scoped to idle or merged rdocx assets.

### F-X431 published baseline reconciliation

Both manifests contain 1,000 distinct cases. Conversion contains 442 clean
documents, 436 tracked without comments, 96 tracked with comments and 26 clean
with comments. The accepted and rejected redline subsets use 107 and 105
cases. Both platforms' published score exports contain 19 and 21 scored
strict cases in those subsets, and 91 and 95 scored best-effort cases.

| Platform | Lane | Eligible | Scored | Published ITT mean | Recomputed ITT mean |
|---|---|---:|---:|---:|---:|
| Mac | Accepted PDF | 1,000 | 999 | 51.98 | 51.9798 |
| Mac | Tracked PDF | 1,000 | 999 | 60.75 | 60.7542 |
| Windows | Accepted PDF | 1,000 | 1,000 | 51.11 | 51.1094 |
| Windows | Tracked PDF | 1,000 | 999 | 59.13 | 59.1256 |
| Mac | Strict redline | 1,000 | 176 | 10.98 | 10.97985 |
| Mac | Best-effort redline | 1,000 | 923 | 40.77 | 40.76504 |
| Windows | Strict redline | 998 | 176 | 10.98 | 10.97942 |
| Windows | Best-effort redline | 998 | 927 | 40.96 | 40.96090 |

The Windows redline runner excludes two pairs for which Word supplied no
reference PDF. Its eligible denominator is 998, and missing candidates among
those eligible pairs contribute zero. Applying this rule reproduces the
published Windows means, medians and coverage counts from the pinned rows.
The nominal manifest still has 1,000 pairs. This rollup uses published
artifacts. The remaining native Mac replay is due in S99.1.

### F-X431 local dependency checkpoint

Reviewed local evidence integrated at `09fefdf5389275b1fbf46f74908d54022eead6c8`. Both Mac binaries
completed the paired ordinary conversion replay. The released binary
reproduced exactly the publisher's 200 strict and 956 best-effort written
redlines. The candidate wrote 205 strict and 956 best-effort redlines
without losing any released case. F-X432 and F-X435 may start. Full native
Mac checks and full visual scoring remain due at the sprint gate.

## Approved close scope

Deliver the measured F-X431 local benchmark baseline and the F-X432 Mac
Office discovery fix with its targeted verification. Carry F-X433 through
F-X437 to S99.2. F-X437 owns the retained Mac full-corpus visual, font
match, native Word and leaderboard qualification. The Mac thresholds and
individual failure investigation remain in the carried plans. S114 retains
all Windows qualification. Issue 456 remains open.

## Definition of done for this sprint

- Verify the pinned benchmark manifests and published score reconciliation,
  paired local CLI measurements, and the ordinary Mac Word and scorer controls.
- Verify the Mac Calibri and Cambria discovery improvement and byte-identical
  deterministic bundled controls. Run the required verification and
  independent review for the retained changes.
- Preserve unfinished F-IDs and their benchmark criteria in S99.2 and S114.
