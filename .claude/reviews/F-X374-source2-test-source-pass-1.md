# F-X374 Source2, affected test source pass 1

## Scope and independence

Independent affected source assessment of f359's frozen Source2. This reviewer did not author these changes. Authenticated handover83751d41 and all28 payloads under manifest32384081c74eaca4df33c43f91cd943132d6ee81b28cc049bdd2532cf1440224. Document572981b7 and Python60199fd2 are the actual reviewed afterimages. No Cargo, pytest, policy, installed or product operation was executed and no source/packet was changed. Only this review is written.

The7333 before/after maps have identical membership and exactly the five disclosed changed paths. Source355, Native24 and config30 rosters retain their recorded memberships. No shipping importer/Source route changed. Source1's actual LIB101, two E0599 fixture errors and unused_mut remain a failed compile epoch with no selected executable, catalogue, body, card, semantic RED or same-input output. Source2 is uncompiled/unrun.

## Defects: 1

### D1, unique extra commentEx owners remain invisible to the graph oracle

`.claude/scratch/F-X374-source2-tests-20261129/after/crates/rdocx-py/tests/test_core.py:27902-27907` now verifies supported qualified commentEx elements and unique non-None IDs. However, lines27908-27915 check only that each actual comment paragraph has an entry. They never require the complete entry key set to equal those actual comment paragraph owners.

For the frozen complete-thread inputs, append one qualified commentEx with a distinct unused paraId, such as F0F0F0F0, to the existing extended part. It passes the new type/non-None/uniqueness checks, leaves every actual comment's parent and done lookup unchanged, and is never examined by the loop over paras. This is a static oracle counterexample, not an edited fixture or observed product output.

The later physical comparison does not recover the omission: test_core.py:28036-28041 summarizes only Word comment-range/reference, note-reference, style and numId vectors. An extra w15:commentEx in the same existing part contributes to none of those vectors. Thus graph comparison against the reopened and Native comparands does not independently distinguish this extra extended owner. No claim is made that an actual product emitted it or that other Native assertions would also pass.

Require exact supported physical extended-owner membership for these fixed complete-thread graphs, beside uniqueness, before projecting entries. Preserve all current IDs/payloads/parents/metadata and healthy input behavior. An equality between the complete entry keys and the actual supported comment paragraph-owner keys, with required valid owner values, closes this missing converse without inventing a new expected ID from output. Keep any legitimate preexisting/unselected-entry policy explicit for the exact input rather than silently treating arbitrary extras as selected output. Retain the current duplicate checks and add no weak acceptable graph or product policy change.

## Smells: 0

None additionally established.

## Nitpicks: 0

None additionally established.

## Verified Native fixture remediation

The only Native changes in OWNED.diff are two Paragraph.inner accesses and removal of the template's unused mut. `crates/rdocx/src/paragraph.rs:887` supplies the actual crate-visible mutable CT_P field. The substantive CT_P methods at `crates/rdocx-oxml/src/text.rs:21096` and21120 accept the unchanged bookmark positions0/1, id9 and name. Both original bool assertions, fixed fixture bytes, public-operation calls, expected graphs, refusals and card reporting remain intact. Formatter wrapping adds no behavior. This resolves the source-level wrong-carrier issue and unused binding annotation, without claiming the next compilation succeeds.

The shipping and earlier Native code remain unchanged by these test-local hunks. No new public method, Source, clone route or importer is introduced. The immutable Native OLD source may receive its separate fresh build/catalogue/body grant while Python D1 remains explicit, without claiming this entire checkpoint clean or any card already visited.

## Verified six-marker and policy amendment

Exactly six functions gain s961_same_input: the two F379 supplied-input nodes, three F380 supplied-input nodes and the new F374 partner. Independently compared every preexisting Python function body's AST with Source1. All are identical. Only the new F374 function's body changes through the disclosed roster checks. No self-contained function, including the F380 internal hyperlink inventory, is marked.

The pyproject adds exactly one marker declaration, with no addopts/skip. CI changes only the actual ordinary pytest marker conjunction to not f295_final_growth and not s961_same_input. The policy file changes exactly the adopted complete argv expectation, quoted marker expectation and F295-inversion mutation operand. Independently reversing those three literal sites restores the complete policy file. The negative replacement retains the same-input exclusion and still actually changes the CI command. Existing assertions, methods, skips and unrelated guards remain intact. No policy test-count change is introduced.

This closes the source-level supplied-input selection defect under the separately reviewed/adopted Q1488/Q1492 contract. Explicit LOCAL nodes still have hard missing-input errors and all source/installed/Native authorities. Ordinary deselection supplies no parity or LOCAL credit, and all six real final outcomes remain mandatory. Actual policy256/2-skip and filtered/unfiltered membership have not run.

## Prior Python uniqueness and remaining work

The new qualified physical rosters reject duplicate normal comment IDs and duplicate extended IDs before dictionary construction, closing the precise duplicate-collapse path of the earlier source finding. Existing expected IDs, payload/parent/metadata, opaque content, note controls and Native comparands remain unchanged. D1 above identifies the still-missing complete extended-owner membership and must be resolved before Python graph qualification.

Historical SOURCE1-REFERENCES describes its earlier authoring boundary. The final selection ACK and handover separately acknowledge canonical384a8f3a and adoption before the affected writes. This distinction does not relabel Source1 or the failed compiler epoch. Author static fmt/AST/TOML/diff checks remain preparation evidence, not new Rust type or runtime qualification.

Source2 therefore has1 defect,0 smells and0 nitpicks. No fix or runtime is authorized by this review. Different normal remediation and affected Python source assessment remain required, followed by separately granted actual policy/selection/installed outcomes. All thirty Native cards, A374 criteria, HLD/scoped/sensitivity/whole-working and every original final rider remain pending. END.
