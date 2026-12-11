# F-X389 residual controls and HLD, affected pass 1

## Scope and provenance

Independent affected source review of the five newly prepared residual control groups and five HLD reconciliations. No implementation microscope or runtime verdict is supplied. This reviewer authored none of these additions. Read the packet HANDOVER first, the sole F389 plan, current coverage audit and actual full inserted source.

Packet root is `../rdocx-s961-f-x389-codex/.claude/scratch/F-X389-residual-controls-source1-20261127/`. Independently authenticated all32 members against manifest1080b42b2f17897791a8db381ea33137aa9edb4fe32073145b8c9a00f63464da. BEFORE source is85bd8e80842812cb7a177ba4f33d85ac6d9959cb0cdeabe84f4ded8bfe40718c and AFTER is990a11abe8f9b35ad0d17cd9ff0b9bb622bc1723adc0f8c82b3a9cdb0028599c.

Independently compared full images: there is exactly one375-line insertion at the existing test module boundary. Removing that insertion recovers the complete prior source, including every preexisting test. The1135850-byte production prefix is exact, SHAcd2e65f032d58ba01e1be0cb1836dd407a8a90087c34c26e3e62dd7c40bf14a6. All35 after-role bytes/hashes match the actual frozen worker. Only comparison tests and five HLD files differ from the before-role set. revision.rs remains57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2. The packet includes complete forward/inverse artifacts and the author's restoration proof. No patch, compiler, helper or native body was executed in this review.

## Defect

### D1, provisional Q-S961-INT-1128, partial selector controls do not inspect affected content or marks

Citation: `../rdocx-s961-f-x389-codex/.claude/scratch/F-X389-residual-controls-source1-20261127/AFTER-comparison.rs:46774`, especially46784-46789.

The two partial branches select a real generated insertion ID by content-versus-mark role, resolve that ID, save/reopen, require count1 and the expected remaining ID set, retain the unrelated held snapshot, repeat the selected ID for0, then inspect only the unrelated held paragraph's literal XML. No assertion examines the affected terminal text/hyperlink owners, remaining paragraph marks or remaining revision kinds at their physical owners. The PASS event is printed immediately afterward.

An implementation could remove the selected wrapper and report the correct remaining IDs while dropping or moving affected terminal content, changing its hyperlink shell or relocating the remaining mark. This loop's current assertions would not distinguish those faults. Separate complete-author resolution at46791 starts from fresh pending bytes, so it cannot detect corruption specific to either preceding partial branch.

Approved A10 requires existing selection and actual remaining revision behavior at `.claude/plans/F-X389-design.md:203`. The bounded residual coverage audit explicitly requires remaining membership/content/marks and real generated-kind binding in `.claude/reviews/F-X389-remaining-local-coverage-investigation-pass-1.md:43`. The current predicates establish membership but leave that affected-state part untested. This is a source-supported test coverage defect, not a demonstrated product failure or an assertion that an uncompiled partial policy succeeds.

Add small independent predicates for the actual content-only and paragraph-mark-only outcomes: bind the selected ID to its unique actual kind and physical content or paragraph-mark owner, inspect the saved/reopened affected terminal text/hyperlink and surviving mark/kind/owner state, and retain all current count, membership, held and repeat assertions. Use the real existing resolution policy and first Result. If actual admission refuses either partial operation, classify that first outcome rather than inventing support or weakening the predicate. No product behavior change is recommended.

## Remaining affected assessment

The shared owner fixture constructs real main relationships, content types and owner-local same-spelled rIdLink edges, then uses normal from_package/save/reopen. Footnote/endnote main references and the header-contained complete comment range are actual fixture XML, not constant observer results. This is visible at AFTER-comparison.rs:46457. Normal admission and every exact success/error expectation remain uncompiled prerequisites, not claimed passing graphs.

The four meaningful ignored-comment/header cases at46503 vary changed owned payload and the actual corresponding option, retain original ignored bytes, check both saved destinations and own relationship targets, and compare to separately constructed effective-policy baselines. The three note/comment owner cases at46560 inspect actual StoryKind/part, both policies, graph edges and second comparisons. The missing-target control at46600 snapshots both packages and both revision lists around its expected existing error. No supported additional source finding was established in these bounded preparations.

Marker controls at46619 deliberately retain the earlier-owner first-frontier limit. The changed name/ID negatives can hit the earlier paragraph guard and are not isolated proof of terminal inventory. The packet PROOF.json marker_limit and source comments at46667 disclose that limitation. The unchanged-earlier/comment cases and disjoint partner do not erase it. Preserve the missing isolated public discriminator as pending acceptance, without manufacturing a new product defect or claiming these unrun assertions passed.

The complex Field group at46683 constructs actual Begin/Separate/End plus outside text, requires the existing Uncarried fact, snapshots both inputs/revisions and distinguishes the proposed earlier paragraph error from a separately exercised later table fault. These are explicit exact first-error expectations awaiting real admission and execution, not invented runtime receipts. The real unrelated held setup, author/full selectors and changed-held refusal are likewise concrete source preparations, apart from D1's missing partial affected-state predicates.

## HLD reconciliation

All five live worker HLD hashes match the packet reconciliation record. Comparing each final worker document against its packet canonical snapshot yields only bounded F389 insertions in03/04/10/12 and the F389 current-intent replacement in14. The existing provider additions in those canonical snapshots remain present. The source/transport distinction, field versus terminal operands, post-mark shell finalization, owner-specific graph policy, observer bounds, public signatures and final qualification debt remain explicit.

Relevant current-intent locations are worker `docs/hld/03-architecture.md:1819`, `docs/hld/04-opc-and-packaging.md:2130`, `docs/hld/10-bindings-spec.md:3429`, `docs/hld/12-testing-strategy.md:534` and `docs/hld/14-development-backlog.md:10570`. These are intended behavior statements, not new runtime acceptance evidence.

Canonical Q118 registry additions after this worker HLD freeze are outside these packet snapshots and must survive future integration. This report neither requires full current canonical/worker equality nor authorizes replacing canonical HLD with an older whole worker file.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Verdict and end

1 supported test coverage defect, 0 smells, 0 nitpicks. No product fault inferred from uncompiled fixture or exact-error assumptions. The marker-frontier limit stays explicit and pending. Full fixture admission, all five actual groups, meaningful mutants, whole implementation microscope, scoped/HLD/integration and final qualification remain required. No feature or provider completion follows.

Only this assigned report was written and prose-checked. No source/test/HLD/plan/status/scratch/Git changes, remediation, Cargo/native/helper/fixture execution or target/process inspection occurred. END releases the report-only lease and returns disposition to INT.
