# F-X353, Implementation microscope, pass 4

**Reviewed**. `work/f-x353-codex` at base `005454edbb7736f4de8b506a887ed507563a099c`. Binary working diff SHA-256 `8b7df7f91236966e78840a67fa7127f696c1b638d424d4964e97ec8c9cb4d9de`. Full-index binary diff SHA-256 `96ee0b9c4f64d6169a6625a1371e54c5ee626cd854a7c4160078336214906b8a`. The diff touches 19 existing files, with 9,164 insertions and 1,258 deletions. The review includes the design amendments at `70bdca86d` and `821e50aac` and the escalated writer review from `203ee71db`.

**Verdict**. Zero defects, zero smells, zero nitpicks. D1 is closed. D2 through D5 remain closed.

## Findings

No defects, smells or nitpicks.

## D1 closure

| Public family | Reached outcome boundary |
|---|---|
| Frozen Field preparation, read-backed Field preparation and the preservation variant | `crates/rdocx-oxml/src/document.rs:11723` and `crates/rdocx-oxml/src/document.rs:12032` establish mode on the actual Field writer lease and decode its error before the public nested result. Both read-backed entries reach the same shared writer. The operation validates sticky state and Field membership before preparation. Frozen-model enrollment performs arithmetic and installs allowance, while the original-read enrollment's early sticky check is already covered by the public root's earlier typed check. |
| Accepted-run installation | `crates/rdocx-oxml/src/document.rs:11877` selects mode before building the actual emission in both frozen and read-backed branches. The selected Revision still uses the existing mapped paragraph writer and final inner reservation at `crates/rdocx-oxml/src/revision.rs:1432` and `crates/rdocx-oxml/src/revision.rs:1489`. The SDT branch forwards the same emission when it reaches a Revision through `crates/rdocx-oxml/src/content_control.rs:2428`. Invalid paths and prepared slots are decided before replacement. The emitted candidate becomes current only after refresh succeeds. |
| Scoped block literal replacement and explicit literal-input replacement | Both public entries pass mode to `crates/rdocx-oxml/src/document.rs:16819`. Whole admitted-source preparation still precedes the writer. The selected literal rewrite uses the same actual work lease through the nested accepted-run edit at `crates/rdocx-oxml/src/placeholder.rs:2319`. The root decodes the marker at the existing output error boundary. The ordinary outer Vec path retains the same output behavior. |
| Original textbox literal replacement | `crates/rdocx-oxml/src/document.rs:15502` selects mode on the actual rewrite lease. The changed paragraph at `crates/rdocx-oxml/src/placeholder.rs:5038` and the changed table, control and other modeled item paths at `crates/rdocx-oxml/src/placeholder.rs:3178`, `crates/rdocx-oxml/src/placeholder.rs:3232` and `crates/rdocx-oxml/src/placeholder.rs:3285` use the shared writer at `crates/rdocx-oxml/src/text.rs:6382`. That writer inherits the actual invocation mode and preserves the tagged cause until the public decode. |

Mode restoration at `crates/rdocx-oxml/src/text.rs:5703` reinstates the previous capture and mode on both normal and error exits. The mapped-source guard still selects the concrete registry error before considering a later sticky condition at `crates/rdocx-oxml/src/text.rs:7390`. The actual reached nested paragraph writer uses the existing first-error transformation while retaining the selected error class at `crates/rdocx-oxml/src/text.rs:18586`. Paragraph and row discovery and parsed paragraph enrollment now classify any reached mapped-work check at their real boundary. No-operand textbox discovery still reaches no changed textbox writer.

The actual predecessor runs failed both added test groups on the pass 3 source. The frozen preparation returned the expected payload in the outer result, and the actual frozen Revision installer reached its reservation and returned the outer error after using all 12,558 available bytes. The candidate runs all seven public entries. The installation entry exercises both ownership variants. The new tests compare Legacy and Classified payloads, consume ordinary work after genuine setup on the install/literal routes, and check sticky state, original input preservation and priority against actual bad-slot, foreign-owner and malformed-range requests. Eight route-specific mutants fail at their selected assertion, one for each of the three preparation paths, two install branches, two block literal entries and the textbox entry. The table, control and nested SDT forwarding above were traced in source. The two new reached tests exercise a real textbox paragraph and Revision owner.

## Other lenses

- **Correctness and contract.** The earlier model and read-backed Body, document, notes, comments, glossary and formatter protections remain in place, including actual constructor and nested sink errors. Wrapped and moved Sources remain subject to the existing actual-copy admission. The external immutable-copy comparison again stops stale clones and superseded reads at 142 copies each and completes 256 copies with the actual current read. The real optional 448-byte allocation denial again preserves the installed current model and returns optional `OutOfMemory`. The checked legacy wrappers keep their existing signatures and ownership rules.
- **Panics and OOXML.** Checked the actual copy reservation and writer paths, the nested error adapters, accepted-run replacement, source registry priority, namespace observation, raw runs and Field replay. The selected refusals preserve the actual earlier payload and old XML writer order. I found no additional panic, child-order, opaque markup or namespace regression.
- **Tests and structure.** The supplied scoped execution reports 21 passing tests. Clippy passed on the scoped provider. The detached baseline also reports 21 passing tests, and all 26 selected mutant cases fail a test assertion. The external client links all 53 exact callables, executes lexical and scoped rewrite controls, and is accompanied by the actual clone and allocation witnesses. Four existing HLD files carry the impact. There are no new test binaries added to the source tree and no new public nested-writer mechanism beyond the contracted surface.
- **Hygiene.** The worker removed two superseded provisional test snippets before the review cutoff. The exact predecessor patch and test receipts, active external witness artifacts and scoped compiler logs remain for qualification. The disposable mutation and predecessor build trees were removed by their controllers. No reviewed test writes unmanaged temporary files. The working diff has no untracked files or generated `samples/`, and `git diff --check` passed. The active witness binaries can be removed upon handoff once their exact identities and results are retained.

## Evidence and remaining qualification

I did not run Cargo or change product source in this pass. I read the actual source and supplied command outcomes and rechecked the worker diff after review.

| Evidence | SHA-256 |
|---|---|
| `/private/tmp/f353-pass3-executable-red.log` | `30c312e01808f4bff8647bc4dea6f43f56bcfd5e521bf02d653e855872746da7` |
| `/private/tmp/f353-pass4-final-tests.log` | `04766848343929c82f52251fa94a7df9b17fc69167d70b32d13f18928402d7b0` |
| `/private/tmp/f353-pass4-final-lint.log` | `88f6a57fe3a970c3ab23ceafdd29acec949abe93661ceff326d482b8b0056ffc` |
| `/private/tmp/f353-pass4-final-external.log` | `31c01db0fe58bbb02e21072d8c859f8f8b33f80c1907e7f37ff38971e51b5163` |
| `/private/tmp/f353-pass4-final-mutation-summary.log` | `680227a2ab3e89de3f3988c3bd2ac2ee5c8f3799913949a1efb94c8e11952f62` |

The review does not discharge the remaining provider acceptance matrix, including the deliberate shorter, kept and longer materialized output cases, the full joined Pending priority rows and the remaining named lower producer and mutation cases. The later same-prefix Native provider observation, F-X333 consumer routing and installed Python P14 remain separate under `821e50aac`. Integrated workspace, hash, native/oracle and sprint qualification still require their applicable observations. No release or final acceptance claim follows from this pass.
