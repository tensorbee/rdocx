# F-X431, Reproduce the 2026-12 Word benchmark lanes

**Status**: approved
**Sprint**: S99.1
**Size**: M
**Depends on**: F-X413a, F-X413e

## Problem

Issue 456's December 18 results changed the binary and font mode together. The published report supplies platform-specific totals, but the sprint needs attributable per-case results and a frozen candidate baseline before ranking fixes.

## Spec reference

`docs/hld/12-testing-strategy.md`, Ordinary Word comparison revision and graph controls. `docs/hld/14-development-backlog.md`, F-X431. `docs/hld/08-rendering-spec.md`, Word revision views.

## Approach

Use the existing CLI and pinned upstream score data. Keep the canonical scorecard in the current sprint delivery record. Freeze upstream commit `8a050823210d6486967303d949f6c43df644dec2` and the manifest blobs `23664b6625f0917fa1cdd3b2d1a8c60d6c3e4259` (convert) and `a7061a4cbef97a609b9efbd29f634fdcbd5c53a9` (redline). The edition branch link returns 404. Both publisher reports and the run notes exist at the pinned commit and agree with the Issue 456 headline rows. The Windows report identifies Word 16.0.20625. Pin the exact Mac producer, effective per-platform font faces, scoring implementation and dependency versions from primary run records before a full replay.

Recompute published results from the ordinary per-case rows and keep source publication separate from local execution. Replay 0.18.0 at source `190cf33a06fe1be8fe4ecce1670fe53aa22e17c9` and the start-of-sprint source `e5e3f8d904c8df428bfd1a0c1914e705180c9f42`. Within each conversion executable, vary only the font flag for each view. Reconcile distinct IDs, page counts, physical font families, failures and score differences. Group correlated originals and edits before reserving validation cases from both manifests. Publish the reserved IDs or a regenerable selection rule and digest before ranking fixes. Keep only checksummed manifests, compact measurements and irreplaceable native receipts in a restart-safe location. Fetch files from public dataset revision `eca24929304bc2194fa3bc8db66e63cf3fefa2a0` only where the ordinary manifests identify the exact requested input and its SHA-256. Stage a bounded batch outside the repository and discard generated PDFs and scratch tooling after verified scoring. Exclude hostile-input lanes. Use publisher receipts for reported Word opens that hung, plus independently generated ordinary controls for new fixes.

### Frozen validation set

Create connected groups by exact input document SHA-256. A conversion joins
its document's group. Each compare joins both endpoint groups. Identify each
group's smallest document digest and order groups by SHA-256 of UTF-8
`S99.1-validation-v1:<smallest-digest>`. Take a group when adding all its
cases leaves at most 200 conversion rows and 200 redline rows. Sort each
resulting ID list and join it with LF, including a final LF, before hashing.

| Manifest SHA-256 | Count | Held-out ID list SHA-256 |
|---|---:|---|
| convert `394e3f8cbd58b31457c034349b320dbc8bb9e8bcd36e0ec744c5d736594981a3` | 200 | `bf11f776d5167f9738c8f558f07d87c611c3dfc5a7d274d172723a510d6a0c3e` |
| redline `466151c780da6c93de0d4975d4959e2362ce669ab336a436e5b80a9dbff714dd` | 200 | `683b6bf0347fbd0ed7c99e14ce7b6cf42929ba41addbbf36e9e3147c352515b6` |

The conversion reserve includes 87 clean, 87 tracked without comments, six
clean with comments and 20 tracked with comments. The redline reserve includes
173 tracked without comments and 27 tracked with comments. Its two rare
clean strata remain covered by the full-corpus report and independent controls.
The largest shared-input component contains 292 pairs and remains in the
development group. No exact input digest spans the split. This selection was
made before product work or per-case failure analysis.

### Ranking computation

Conversion score exports contain a `per_doc` numeric map indexed by manifest
`stem`. Redline score exports contain `rows` keyed by manifest `key`.
Upstream `src/neurotic_docx_bench/pipeline.py::overall_from_result` prefers
`overall_score_pagefair` and falls back to `overall_score`.
The pinned `results/redlines_0929_full/measure.py::_stats` adds zeros for
eligible pairs missing a candidate and takes the mean and median. Mac has
1,000 eligible pairs. The Windows producer in
`scripts/winword_score.py::score_redline` invokes the same scorer with
`--fresh-only`. Two manifest pairs lack Word reference PDFs, so that script's
artifacts have 998 eligible pairs. Enforcing disjoint no-oracle and scored
sets and adding exactly the exported missing-candidate count reproduces all
four redline means and medians. The current sprint scorecard keeps both
nominal and eligible denominator information.

A local arm64 smoke used the v0.18.0 release asset, checked against its
published SHA256SUMS. The executable SHA-256 was
`4479d65710a8881edfcd00b26acd7bdff0cab526e0133a4c314f33b27778b9e5`.
Both `compare` modes emitted two ordinary body revision elements. The
CLI's `revision accept` and `revision reject` yielded text equal to the
edited and original control respectively. All four accepted/tracked and
bundled/system conversion combinations emitted one readable PDF. F-X432
keeps the repeatable fixture recipe and embedded font results. These CLI
checks are distinct from the pending native Word replay.

Installed Word for Mac 16.115.3 (16.115.26112915) also opened the released
CLI's synthetic strict redline in Compatibility Mode without a repair prompt.
The document showed both the original and edited paragraph. Native Accept
left the edited text and no remaining tracked changes. The document was
closed without saving. This verifies an ordinary open and an in-session
accept control. It leaves native reject, PDF and save/reopen observations
pending. The synthetic DOCX SHA-256 was
`b8284a6b5e0bf2acc25b5212a9300b6651adb23221c0ebc64687918dd8a7686f`.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Conversion | CLI convert, accepted omission or --revision-view tracked, paired --system-fonts | CLI commands::convert and Word per platform | CLI exit, rendered PDF, per-file score |
| Redline | CLI compare with pinned author, timestamp and granularity, default or --best-effort | Document comparison, Word open/render and Word Accept All/Reject All | Generation, score, reopened projections |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Score denominators | 1,000 distinct documents or pairs per lane. Mac redline and both conversion lanes per platform use 1,000 eligible entries. Windows redline has 998 eligible entries and two without Word reference PDFs. Missing candidates contribute zero among eligible entries. Accept All and Reject All use 107 and 105 entries | Issue 456 comment 7849469111 and pinned Mac and Windows REPORT.md | Reject duplicates, out-of-set rows and accidental scored-only means |
| CLI | No signature or default changes. Published artifacts and Candidate binary hashes go into the receipts | crates/rdocx-cli/src/main.rs Convert and Compare, v0.18.0 release | Omitted accepted mode and explicit tracked mode compared with one binary per A/B |

## Dependency readiness

Both S96.2 providers are done. The published result reconciliation is a genuine local provider gate. F-X432 and F-X435 also require the frozen ordinary case IDs, case provenance and usable baseline diagnostics relevant to their contracts. Missing Word execution is tracked explicitly and cannot be counted as a reproduction.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Published denominators and receipts | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. | F-X432 through F-X437 | Published-manifest joins and recomputed score summaries | Pin Word PDFs, font inventories, scorer dependencies and flags |
| A2 | Ordinary 0.18.0 and starting candidate | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. | Consumer workstreams | Seeded reserve reproducibility and incomplete-run checks | Genuine platform-specific Word and PDF replay remains due |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Published denominators and receipts | Published-manifest joins and recomputed score summaries | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. |
| C2 | Ordinary 0.18.0 and starting candidate | Seeded reserve reproducibility and incomplete-run checks | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

Run the ordinary released and candidate CLI with
`rdocx convert INPUT --to pdf --output OUTPUT`, add
`--revision-view tracked` only for the tracked lane, and add
`--system-fonts` only for the paired system-font run. Before counting a
conversion, require a successful process, an output PDF and a positive
page count from `pdfinfo`. Compare against the Word PDF identified by the
platform manifest. Use `rdocx compare BASE EDITED --author AUTHOR
--timestamp RFC3339 --granularity run --output OUTPUT`, adding
`--best-effort` only for that lane. Record ordinary generation separately
from the application and scoring stages.

The local negative controls are a duplicated manifest ID, a score row from
outside the manifest, and an absent PDF with a successful process status.
The first two are invalid inputs. The third consumes an ITT slot with zero
credit. A benchmark-only story exercises these gates externally and adds
no product test stub or public API.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | differential | A1 Published-manifest joins and recomputed score summaries | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. |
| final sprint | differential | A1 Pin Word PDFs, font inventories, scorer dependencies and flags | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. |
| local scoped | differential | A2 Seeded reserve reproducibility and incomplete-run checks | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. |
| final sprint | differential | A2 Genuine platform-specific Word and PDF replay remains due | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. |

**Test gate**: Reproduce the published denominators and controls, with any score discrepancy attributed to a recorded input, setting or scorer difference. Pair bundled and system font runs on the same executable. Keep ordinary conversion and redline inputs in scope under the workflow stop rule.

## HLD impact

`docs/hld/12-testing-strategy.md`, ordinary Word comparison qualification and benchmark provenance.

## Risk routing

External oracle comparison and external issue intake. Pin source, corpus, scorer and Word evidence. Independently rerun the denominator check and keep unreproduced rows explicit.

## Hash harness

Unchanged. Measurement and evidence only.

## Implementation checklist

- [ ] Freeze edition and reserve identities. Reconcile published numbers. Collect the versioned CLI, Word oracles and font measurements. Replay and record concise receipts.
- [ ] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
