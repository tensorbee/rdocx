# F-X431, Reproduce the 2026-12 Word benchmark lanes

**Status**: approved
**Sprint**: S99.1
**Size**: M
**Depends on**: F-X413a, F-X413e

## Problem

Issue 456's December 18 results changed the binary and font mode together. The published report supplies platform-specific totals, but the sprint needs attributable per-case results and a frozen candidate baseline before ranking fixes.

## Spec reference

`docs/hld/12-testing-strategy.md`, Ordinary Word comparison revision and graph controls. `docs/hld/14-development-backlog.md`, F-X431. `docs/hld/08-rendering-spec.md`, Word revision views.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X439). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Best-effort close decision

Local baseline and scored-control reproduction are the delivery boundary. Full Mac candidate visual scoring and native Word corpus qualification move to F-X437 in S99.2.

## Approach

Use the existing CLI and pinned upstream score data. Keep the canonical scorecard in the current sprint delivery record. Freeze upstream commit `8a050823210d6486967303d949f6c43df644dec2` and the manifest blobs `23664b6625f0917fa1cdd3b2d1a8c60d6c3e4259` (convert) and `a7061a4cbef97a609b9efbd29f634fdcbd5c53a9` (redline). The edition branch link returns 404. Both publisher reports and the run notes exist at the pinned commit and agree with the Issue 456 headline rows. The Windows report identifies Word 16.0.20625. Pin the exact Mac producer, effective Mac font faces, scoring implementation and dependency versions from primary run records before a full replay.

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

### Mac local replay checkpoint

The start-of-sprint source matches `e5e3f8d90` for Cargo manifests, the toolchain
and all crate files. The claimed worker built it with
`CARGO_BUILD_JOBS=4 CARGO_INCREMENTAL=0 cargo build --locked --profile release-cli --package rdocx-cli`
and a shared target directory. Its version was 0.18.0 and executable SHA-256
was `36ef82e45bcd164e715dc254b26690de3b3f8fef04302327f984cc4bdd0a43a1`.

Both release and candidate ran all 1,000 Mac conversion inputs in each view
and font mode. Their per-case readable PDF, page count, selected faces and
substitution diagnostics matched across all four modes. Bundled produced
1,000 readable PDFs and 94 clean page mismatches per view. System fonts
produced 999 readable PDFs and 97 clean page mismatches per view. The one
ordinary multilingual positioning failure is retained by case ID. The
publisher's clean mismatch count was 92. The exact publisher font inventory
is still needed to attribute the five-page-count difference.

The pinned development case scored 84.99561 in every measured mode on both
binaries through upstream `docx_to_pdf.score_folder_pair` at 144 DPI with
the `torch-mps:e0ee6277981a14b7` scorer. The environment used PyMuPDF
1.28.0, NumPy 2.5.1, scikit-image 0.26.0 and Torch 2.14.0. This is a
single-case scorer qualification. The publisher's ordinary accepted and
tracked system-font exports both report 84.9956 for the document. The full
visual score replay is still due.

On the candidate's ordinary local font control, system fonts alone used
Carlito, Caladea, Arial and Times New Roman. Supplying the installed Office
DFonts directory explicitly changed the first two to Calibri and Cambria.
Both outputs had one page. The input SHA-256 was
`9369e34ce5919a6b0781efd2f9326c8d7569b390d165fef16c9d47174b54c6ec`.

Word for Mac 16.115.3 opened the candidate's strict two-revision paragraph
comparison without a repair prompt. Accepting the changes on one copy and
rejecting them on another resolved to the edited and original text
respectively. Both native-saved copies reopened with the expected text.
An independent read of each saved package found zero tracked changes. The
native witness and its digests are retained with F-X431's evidence. Word
also opened a strict comparison of those two native-saved projections. Its
local Best for printing export contained the updated text and the deleted
original paragraph on one page. The input DOCX and Word PDF are checksummed
with the other native results. The full native PDF, Accept All and Reject All
cohort checks remain due.

Across the full candidate Mac corpus, diagnostics reported Calibri to Carlito
in 446 accepted-view and 524 tracked-view documents, and Cambria to Caladea
in 37 and 48. These are counts of documents emitting each substitution
diagnostic. They measure a different denominator from the publisher's family
use rate.

### Durable local receipts

Files are in the canonical scratch evidence directory
`.claude/scratch/S99.1-F-X431-receipts`.

| Receipt | SHA-256 |
|---|---|
| `mac-release-conversion.jsonl` | `f97df92fe6d6bf2dfa1c0894d92c7bd9d613da45b41e4230a1650c9cdb89ac19` |
| `mac-candidate-conversion.jsonl` | `8385b89ee27f7823bb136efc86ea3a99cc6fe6631e8aaa920ee0bf6abdcd13cf` |
| `mac-redline-generation.jsonl` | `d720a26ce99dbbb76089941cb53c77cb316a86dd4960b60a9c0bdffca96997fa` |
| `published-redline-stages.json` | `05dee47ebc7b8d449bd68cd72abcc9c945b597cb71fb98eaa691ce9e20b25829` |

The ordinary Mac redline replay covered all 1,000 pairs without input
errors or compare timeouts. The release wrote the same 200 strict and
956 best-effort pairs as the publisher. The candidate wrote 205 strict
and 956 best-effort pairs. These counts describe CLI generation. Native
Word rendering and score counts require their independent checks.

The publisher stage receipt joins each generation failure using its two
ordered input identities, then joins the platform case CSV and score
export by exact pair key. It distinguishes an omitted Word reference
from a written redline without a comparable Word PDF. The strict lane
wrote 200 pairs, of which 24 per platform lacked a comparable native PDF
with an eligible reference. Best effort wrote 956 pairs, with 33 such
Mac pairs and 27 Windows pairs. The 800 strict generation failures include
418 related-story shell refusals and 133 edited-story postcondition
refusals. Export gaps do not identify whether Word refused to open a
particular file or whether a later stage failed. Consult the stage receipt
and use independently generated ordinary controls before assigning a
cause or editing a writer.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Conversion | CLI convert, accepted omission or --revision-view tracked, paired --system-fonts | CLI commands::convert and Word for Mac | CLI exit, rendered PDF, per-file score |
| Redline | CLI compare with pinned author, timestamp and granularity, default or --best-effort | Document comparison, Word open/render and Word Accept All/Reject All | Generation, score, reopened projections |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Score denominators | 1,000 distinct documents or pairs per lane. Mac redline and both conversion lanes per platform use 1,000 eligible entries. Windows redline has 998 eligible entries and two without Word reference PDFs. Missing candidates contribute zero among eligible entries. Accept All and Reject All use 107 and 105 entries | Issue 456 comment 7849469111 and pinned Mac and Windows REPORT.md | Reject duplicates, out-of-set rows and accidental scored-only means |
| CLI | No signature or default changes. Published artifacts and Candidate binary hashes go into the receipts | crates/rdocx-cli/src/main.rs Convert and Compare, v0.18.0 release | Omitted accepted mode and explicit tracked mode compared with one binary per A/B |

## Dependency readiness

Both S96.2 providers are done. The local provider gate is the published
result reconciliation, frozen and verified case identities, paired local
Mac PDF measures, and case-keyed ordinary redline stages with usable font
and Word controls for F-X432 and F-X435. The dependency prefix may use
measured local evidence for those items. Full native Mac Word matrices, visual
ITT replays and independent leaderboard qualification remain final gates.

The reviewed provider was integrated at `09fefdf5389275b1fbf46f74908d54022eead6c8` and the local
dependency checkpoint has passed for F-X432 and F-X435. Plan status stays
approved through final Mac visual and native qualification.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Published denominators and receipts | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. | F-X432 through F-X437 | Published-manifest joins and recomputed score summaries | Pin Mac Word PDFs, font inventory, scorer dependencies and flags |
| A2 | Ordinary 0.18.0 and starting candidate | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. | Consumer workstreams | Seeded reserve reproducibility and incomplete-run checks | Genuine Mac Word and PDF replay remains due |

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
| final sprint | differential | A1 Pin Mac Word PDFs, font inventory, scorer dependencies and flags | Regenerate accepted/tracked and strict/best-effort counts and ITT mean/median to published precision. Attribute differences row by row. |
| local scoped | differential | A2 Seeded reserve reproducibility and incomplete-run checks | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. |
| final sprint | differential | A2 Genuine Mac Word and PDF replay remains due | Replay all four public modes. Distinguish generated, opened, scored, Accept All and Reject All. Freeze held-out identities before fixes. |

**Test gate**: Reproduce the published denominators and controls, with any score discrepancy attributed to a recorded input, setting or scorer difference. Pair bundled and system font runs on the same executable. Keep ordinary conversion and redline inputs in scope under the workflow stop rule.

## HLD impact

`docs/hld/12-testing-strategy.md`, ordinary Word comparison qualification and benchmark provenance.

## Risk routing

External oracle comparison and external issue intake. Pin source, corpus, scorer and Word evidence. Independently rerun the denominator check and keep unreproduced rows explicit.

## Hash harness

Unchanged. Measurement and evidence only.

## Implementation checklist

- [x] Freeze manifests, binary identities, and the reserve. Recalculate published denominators and ITT results.
- [x] Replay the scoped Mac conversion and redline generation provider cases, Word controls and pinned scorer control. Preserve compact restart-safe receipts.
- [ ] Run full native Mac qualification, the Mac visual score matrix and independent benchmark verification at the final sprint gate.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
