# S97 sprint review, pass 1

**Reviewed**: `sprint/s97` at `3484d05c1977832646f9521e7fe399b5527d5861` against merge base `190cf33a06fe1be8fe4ecce1670fe53aa22e17c9`, 66 files, 7,043 insertions and 328 deletions. Crates touched are `oxml-pdf`, `rdocx`, `rdocx-cli`, `rdocx-layout`, `rdocx-oxml` and `rdocx-py`.

**Implementer**: Codex, root integration session.

**Reviewer**: Codex, independent `workflow_review` session.

**Verdict**: 0 blocking, 0 should-fix, 0 nice-to-have.

## Blocking

Zero findings.

## Should-fix

Zero findings.

## Nice-to-have

Zero findings.

## Milestone gate

S97 is cross-cutting work in milestone X. It does not close a numbered milestone or inherit a separate end-of-milestone manual gate. The adopted sprint definition of done is in `docs/sprints/CURRENT_SPRINT.md:56`. It requires the Issue #381 acceptance matrix, Word save qualification for Issue #446, scoped checks and microscopes, integrated verification, deterministic hashes and independent sprint review. The individual backlog gates at `docs/hld/14-development-backlog.md:8122`, `:8134`, `:8146` and `:19460` are supported by the following observations.

- **F-X242, A242-1 through A242-5.** The layout provider and downstream writer use physical page placement and authored occurrence identity. Focused layout cases exercise source kinds and naming, placeholder exclusion, wrapping and split controls, repeated header occurrences, and ownership of value leaves next to static paint. The same-source integrated geometry receipt checks all four edges on the expected physical page for 14 distinct widgets across the matrix and linked control. The digest recomputed from `layout-geometry.tsv` is `942b49ea72fa32d9f8c5c8adf5ae8fe22f9d3768555ae81352d3043fddb4d99c`.
- **F-X243, A243-1 through A243-5.** Focused writer evidence supplies field/page binding, split refusal, appearance states and ordered `/Form` references, including the empty inline anchor and the existing link companion. The adopted matrix uses pypdf as its field oracle. The retained inventory binds values, flags, `/AP`, page and field backreferences, parent tree, date metadata and link preservation. Actual viewer edits contain U+00E9, which the initial page subsets lack and the embedded full field font covers. The exact PDF/A-2b, PDF/A-3b and PDF/UA-1 veraPDF 1.30.2 receipts match their archived hashes. All defaults and tested ordinary outputs preserve their bytes.
- **F-X244, A244-1 through A244-5.** Rust, Python and CLI route the opt-in through the same prepared field writer. The focused matrix covers the unsigned signature marker, valid empty position, split and unsupported marker refusals, caller font selection, boolean binding and prior-output preservation. I compared the retained matrix and integrated CLI artifact digests. Both are `4dbd49e6bdff3cc1d3d60e0abe61d52571d9758d31376633ce2183a382a1bb40`, the same bytes observed in the installed Python and two viewer sessions. Adobe Reader filled and cleared separate copies, saved and reopened each, and offered Digital ID configuration for the unsigned slot. Preview filled and reopened its copy. The three retained records show the expected value or empty value, both static neighbors, absent stale paint and an empty signature value. Four Poppler warnings apply to viewer-saved files and remain disclosed. The later native receipt supersedes the earlier candidate that clipped the rich field.
- **F-X425, A425-1 through A425-4.** The freshly saved and reopened local Word 16.115.3 packet pairs moved and untouched reporter, nested and imported cases. All six marker inventories preserve the expected logical comment identity, physical endpoints and anchors. The reporter parent is unchanged. The corresponding untouched controls reproduce exactly the approved nested Cy and imported Ben normalizations under Q-S97-07. The exact six marker records and 24 Office 2019/2021 SDK input/output checks match their recorded SHA-256 digests. The SDK rows record zero errors. The focused Native and installed Python checks bind the rdocx-produced input behavior.
- **Integrated verification.** The recorded full producer is `fb3cac081d17736fc7480cc1edec9538ad2fbadf`. The retained GitHub Actions run `50258305852` attempt 2 names that exact producer and records success for workspace testing, the three native SemVer jobs, three signing jobs and the aggregate `CI gate` job `155101416040`. Independent evidence-only consumption with refreshed registry and catalog SHA-256 `4e6402d4c62910e2e46d1398020d8ea490047a141234e81f56c713c719014385` validates 47 rows on each of Linux, macOS and Windows. Attempt 1 and earlier failed or unavailable evidence stay in the history. The final local policy run at the exact producer has 266 tests with two skips and zero failures. The workspace retry contains 57 suite receipts totaling 9,805 passes, zero failures and 92 ignored. Retained Python results include 1,706 installed tests, 27 skips, nine-file strict mypy and stubtest for eight modules. The exact Issue #158 fixture retries account for the two initial fetch failures. All 22 archive measurements are under 10 MiB. The local supply-chain retry passed. The 49 deterministic hash entries and all seven golden pixel buffers matched without a baseline change.
- **Completion and carries.** The reviewed head follows the verified producer by one delivery commit. I inspected its diff. It changes only the four in-sprint plan statuses and checkmarks and the four delivery ledgers. The completed stories have one AS_BUILT and tracker entry apiece and cleared ownership. F-X423, F-X424 and F-X426 are pending in S98 with the original input and equivalent evidence requirements preserved. The S98 run will use the Word version installed on its implementing machine and record the build. The carry records are pending evidence and have no completion credit. The observed three worked dates measure calendar throughput.

## Not found

- **Interaction.** No incompatible ownership, tagged structure, field appearance or signing marker behavior appeared at the layout/writer/binding boundaries. The tagged and off routes, signature name reservation, split refusal, Word comment provenance and the exact viewer-observed artifact reconcile with their approved plans.
- **Duplication.** No duplicate policy implementation found across the reviewed integration. The final SemVer producer and verifier use a shared exact-argument construction keyed by the producer target.
- **Layering and dependencies.** No crate manifest or lockfile delta, new external dependency or reverse `oxml-*` dependency. Layout owns Word field projection, PDF owns generic form emission and public entry points translate those models.
- **Harness.** Zero unexplained hash or pixel deltas. Neither baseline was rewritten.
- **Gate.** No uncovered retained criterion or incomplete deciding gate found. The formal review used retained actual observations without rerunning suites or native oracles.
- **Docs and scope.** HLD 08, 10, 12 and 14 and the final delivery ledgers match the retained product scope. The source availability workflow keeps signed evidence and final acceptance mandatory. No release or publication approval is claimed in this review.
- **Surface.** The new Rust, Python and CLI entry points match the approved additive contract. Existing export defaults and the Word comment editing surface retain their existing behavior.
