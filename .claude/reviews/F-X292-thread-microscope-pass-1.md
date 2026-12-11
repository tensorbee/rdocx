# F-X292, all aspects, microscope pass 1

**Reviewed**: The working increment in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x292-codex`, branch `work/f-x292-codex`, against immutable Base `8518831f6dea4c1299d305bce98a6e72cfc2e23d`. Nine tracked files, 2164 insertions and 401 deletions. This includes the complete production, test and five-file HLD diff, including the physical-boundary correction. No implementation or controller execution was performed by this reviewer.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. This is a clean implementation microscope at the recorded local scope. It is not final differential acceptance, completion of F-X292 or closure of Issue446.

## Contract and frozen scope

The approved `.claude/plans/F-X292-design.md` SHA256 is `566461816cc6e542ccd84b07d00d6cae6e76cca1a9157674173ef6d1dcdf16b4`. The reviewed scope is Issue446 case2 and A292-1 through A292-8, including the D292-1 destination-boundary-group ordering correction. Other Issue446 cases and the performance follow-up remain with their named providers (`.claude/plans/F-X292-design.md:13`, `:72`, `:173`).

The final nine source hashes still match `physical-boundary-frozen-1/MANIFEST.json`, SHA256 `00bfb375563e70e32d01c3597274796c9fced70636e3b2eaec98ff8f51bbceb8`. HEAD remains the immutable Base. The source status contains those nine modified paths and no implementation changes by the reviewer.

| Tracked path | Reviewed SHA256 |
|---|---|
| crates/rdocx/src/comments.rs | 6cc10deb0798be54736e558ae97261dcded0f092a23042932cac00e92619da42 |
| crates/rdocx/src/document.rs | 4ad66e8917ea02c2ec13c5e21569b27d1681a8eaf4dd8b274d5e045c58589f40 |
| crates/rdocx-py/tests/test_core.py | 0111187ccea9b28d89bd4830ec1957c5db58537e177842d030c45a8c88e00a48 |
| crates/rdocx-cli/tests/integration.rs | 09a402a2cfc3ceb8a78d1ce95b60780ee00b9d449172ace166b646f2bb5c67e6 |
| docs/hld/03-architecture.md | a093f0d2e06e483fbaf3ebea0d2ca94edf1d2430a85ac6be80789152f58b1f73 |
| docs/hld/04-opc-and-packaging.md | 9bd07c2a4ed4731dc8db46ae6feb4aca0acb69db8778870d70c449ebe8c14ba6 |
| docs/hld/10-bindings-spec.md | 07186193e9bce8b74a44d4fca4c484a616ca79e8684f7e572be192d4688f2642 |
| docs/hld/12-testing-strategy.md | fbe97afe226652859de5f596ae875de14d6ebbd929572c5624e5a2467809b5f6 |
| docs/hld/14-development-backlog.md | 131d99789165c6040f0d10ae458992ad99c8309f4c3dfb14bf0e9590c1b684f7 |

All paths and line citations below are relative to that worker unless an evidence packet is explicitly named. Evidence paths are relative to `/private/tmp/rdocx-s961-f292-implementation-1`.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Not found

### Correctness

No correctness finding. The three Native movement consumers converge on complete selected parent-graph closure, rather than ID adjacency. Range movement uses `move_comment_thread_to_range`, literal movement prepares the same closure, and the comment branch of `move_story_range` retains its checked selected range (`crates/rdocx/src/comments.rs:872`, `:896`, `:981`, `:1058`). Every selected descendant is projected before publication. Selected physical references are found through the complete paragraph inventory, including reference-only descendants.

The no-op decision checks the entire selected closure and destination, not merely the root. Reference-run subtraction deduplicates actual removed run indices, while physical prefix qualification distinguishes a selected reference preceded by Symbol, no-break hyphen or an unrelated reference from a pure selected-reference prefix (`crates/rdocx/src/comments.rs:3171`, `:3202`, `crates/rdocx/src/document.rs:13884`, `:13995`). The negative and positive controls exercise those distinct branches (`crates/rdocx/src/comments.rs:5428`, `:5450`, `:5535`).

The range-boundary challenge does not expose another accepted mid-run case. Existing qualified projection refuses a selected range marker anywhere inside a Word run, before reducing it to logical coordinates (`crates/rdocx-oxml/src/text.rs:17786`). Outside runs, complete source-run prefixes determine the accepted indices (`:17866`). The existing remove-pair, checked placement and projection probe compares selected text and endpoint offsets (`:18388`). F292 projects every selected ranged descendant through that reader (`crates/rdocx/src/comments.rs:3360`). Zero-text material outside runs remains under the existing logical accepted-boundary contract. The new physical-prefix condition concerns reference placement and does not broaden range admission.

### Contract

No contract finding. Imported [0,0,0], [0,0,1], [1,1,0] and [1,1,1] shapes retain cardinality. Every ranged descendant uses the exact requested destination, including a child wholly before the original root. Source order is retained within the start group and within the terminal end/reference group, consistent with D292-1. It is not substituted with ID order or a source-relative reply offset (`crates/rdocx/src/comments.rs:896`, `crates/rdocx/src/document.rs:31628`).

Unknown and reply-root policy remains at the original checked entry. The successful change is prepared on an unpublished candidate, revalidates all captured definition/companion bytes, graph and marker counts, then reopens and commits once (`crates/rdocx/src/comments.rs:1001`, `:3250`). Refusal and successful publication retain their distinct held-handle policies. The Python Conservative successful-publication policy is not mislabeled as a Native byte no-op (`crates/rdocx-py/tests/test_core.py:5243`, `:5292`, `:5397`). Public movement signatures and binding/CLI surfaces are unchanged.

### Panics

No panic finding. Examined new indexing, reverse source edits, offset arithmetic, source-to-canonical joins, endpoint rebasing and internal `expect` assumptions. Captured reference lookup is checked before the corresponding invariant-backed indexing. Flow indexes are built from the same complete paragraph inventory that registers each selected location. Sorted nonoverlapping physical edits bound source subtraction, and run-index rebasing uses deduplicated removals and checked subtraction (`crates/rdocx/src/document.rs:31628`, `:31808`, `crates/rdocx/src/comments.rs:3171`, `:3360`). Malformed or unavailable ownership is not converted into an unchecked successful target.

### OOXML

No OOXML finding. Selected child transport is namespace-qualified and retains source payload and properties. A mixed reference run is partitioned once, preserving unselected children and opaque neighbors. Pure selected runs may be removed whole. The final skeleton's start, end and reference slots are separately qualified and replaced, rather than assuming one contiguous span or shared parent (`crates/rdocx/src/document.rs:13884`, `:31628`, `:31952`). Source removal and endpoint rebasing retain original owner scope and existing namespace replay (`:31808`, `:32000`).

Assertions distinguish shared-run cardinality, aliased attributes and unrelated source from merely obtaining parseable output (`crates/rdocx/src/comments.rs:5549`, `:5998`). Definitions and companion metadata are checked bytewise independently of marker relocation (`:5065`, `:3250`). No actual SDK or Word pass is inferred from these checks.

### Tests and evidence

No local test-evidence finding. The exact reporter path remains distinct from the shared frozen S0 composition. Source deletion, parent graph, metadata, held/fresh/reopen values and lifecycle operations are inspected, rather than accepting only two surviving IDs (`crates/rdocx/src/comments.rs:5096`, `:5648`, `crates/rdocx-py/tests/test_core.py:5221`, `:5243`, `crates/rdocx-cli/tests/integration.rs:5272`).

The original predecessor membership is retained as ten Native semantic REDs, one markerless positive and one shared-source setup failure. Python's three semantic REDs and the CLI harness/direct-companion histories remain distinct. Compiler, setup and sentinel failures are not semantic REDs. The later Symbol-prefix RED is a real admitted candidate-Dev failure, not a reconstructed released-M failure: `noop-symbol-prefix-probe-1/OBSERVATION.json` SHA256 `914d6b646f58c42286ee36e267cfb301e0c26908e3facc9a43c9ec76114dc4c1` records successful movement with the old physical order unchanged.

Current corrected Native evidence consists of eleven actual passing tests, including the two new physical-boundary controls and nine affected controls, in `physical-boundary-green-native-1`. Historical twenty-three-test evidence remains historical, with unchanged-path applicability for the other fourteen. It is not called a fresh run of all twenty-five. Affected Native and binding checks and strict Native Clippy have actual zero exits. The Native Clippy receipt is scoped to `-p rdocx`, not strict binding Clippy. Current Native binary SHA256 is `76d87c91a8f260b713e03c0986e36c371eb8058869b187a3d860464d03d388a0`.

The timely current Native output custody receipt is `physical-boundary-green-native-1/NATIVE_OUTPUT_EXECUTION_CUSTODY.json`, SHA256 `558dae76997bc702791013e9238538cd1934715218e439269e08a8c22218666f`. It binds the successful current Native producer, source inputs and output. The historical twenty-three-case output's later admission is not backdated into this receipt.

Fresh ordinary Dev wheel SHA256 is `3d7c8038c657aa706333ff247d6f5351df9f86c341b8cd22da2d8034ccfbcd5c`. Installed native SHA256 is `8b1f77e809388597641287cd16e2fdc053804020c59b560ac5ddd81100a29f62`. The retained build, wheel, installed RECORD/payload and isolated import chain applies to this artifact. This is functional Dev evidence, not optimized or deciding performance evidence.

`green-public-2/RESULTS.json`, SHA256 `49508506566b796b8a5bc4704c1eae5d48a7336372437495540782f2d25a2c39`, records six successful phases with all five guards true after each phase. JUnit and membership retain fifteen distinct Python passes with exact 1+1+1+4+4+4 membership, no skip, failure or error. CLI membership contains exactly the two intended successful tests. The actual CLI JSON producer and scoped CLI integration strict Clippy also exit zero. Original and retained CLI/harness guards agree.

`green-public-2/PACKAGE_GRAPH_JOIN.json`, SHA256 `b39f9efe1c9baf6371a78025562f4bb6987dca7b548ba85f6cdb3e118d87e8f9`, agrees with inspection of the actual three packages. All twelve member names and bytes and the complete graph are equal. Definitions and companions match frozen S0. Native, installed Python and CLI all produce complete ZIP SHA256 `7dd9761bab35f5023a66d48e160103715139106c6ee9da5cb69068095492dd87`. This includes the six physical markers and actual parent/metadata graph. No XML identity normalization supplies the byte equality.

### Structure

No structural finding. The change uses concrete private move preparation and source transport in the existing owning files. It introduces no module, public API, trait, feature flag or new cache. Shared closure policy lives in the Native move preparation rather than being duplicated in Python or CLI. The larger source-edit helper has explicit capture, removal, rebasing and restoration responsibilities. Its callers and invariant-bearing transport can be traced in the two production files (`crates/rdocx/src/comments.rs:896`, `:3163`, `crates/rdocx/src/document.rs:13884`, `:31628`, `:31808`, `:31952`).

## Acceptance coverage and remaining debt

| Criterion | Reviewed local coverage and limit |
|---|---|
| A292-1 | Exact live reporter, same-input Native control, installed Python and shared S0 CLI composition. Source paragraph deletion preserves the moved thread. Final A292-8 still applies. |
| A292-2 | Sparse transitive grandchild and unrelated overlap in `comments.rs:5329`, plus the existing crossing multi-reply control at `:6048`. Deep and branching controls are separate fixtures. No claim that one fixture covers every graph combination. Actual Word observation remains pending. |
| A292-3 | Four actual imported-shape cases at `comments.rs:5312` and Python `test_core.py:5328`, including child-before-root. Final qualifying SDK and imported Word representative remain pending. |
| A292-4 | Actual range controls cover table, header, controls, multiple paragraphs and before/after-reference rebasing (`comments.rs:5810`, `:5828`, `:5866`, `:5882`, `:5898`, `:5927`). Installed four-context controls additionally include footer. Cross-owner refusals are retained. |
| A292-5 | Checked original entry, full ownership/projection refusal, atomic source/model/held/next-ID assertions in `comments.rs:5602`, `:5936` and the installed refusal carrier. Final strict integrated/schema controls remain pending. |
| A292-6 | Shared mixed run, local aliases, raw attributes, opaque/unrelated source and physical-prefix controls at `comments.rs:5450`, `:5549`, `:5998`. Exact all-error schema qualification remains pending. |
| A292-7 | Incoherent-root-equal destination, coherent pure-reference no-op, post-move reply/resolve/remove and source deletion (`comments.rs:5428`, `:5535`, `:5648`). Native no-op and binding successful-publication policies are separately asserted. |
| A292-8 | Not executed by this local implementation evidence. Actual pinned Word open/save/reopen and complete SDK errors on exact produced and Word-saved bytes are required. No native parity claim is made. |

The five HLD changes match the plan worklist and current mechanism: architecture closure/physical movement, OPC namespace-preserving relocation, binding publication, bounded tests and backlog intent (`docs/hld/03-architecture.md:2696`, `docs/hld/04-opc-and-packaging.md:1798`, `docs/hld/10-bindings-spec.md:2465`, `docs/hld/12-testing-strategy.md:4399`, `docs/hld/14-development-backlog.md:9141`). They do not discharge final actual native evidence or change provider ownership.

Final optimized/integrated artifact qualification, full verification, installed typing/stubs, packaging/archive and applicable WASM, CI, hash/pixel and risk-based final union remain pending. No 79-flat, five-linear, 407, Issue437/445 timing, F276 memory or other numerical qualification is claimed here. The plan stays in progress and final acceptance belongs to the integrator after its recorded gates. The clean local review does not close the issue, mark a provider done or reset any review cap.
