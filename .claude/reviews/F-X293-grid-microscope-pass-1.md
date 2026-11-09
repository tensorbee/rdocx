# F-X293, grid, microscope pass1

**Reviewed**: the complete working increment against Base/HEAD `c6e71aa89c43155460444fc3e93cefebfb91461c`, six tracked files,936 insertions and15 deletions. Independent reviewer: Codex. Implementer: Peer. Review date:2026-11-09.

**Verdict**:0 defects,0 smells,0 nitpicks. Clean for scoped implementation review. Final integrated acceptance and Issue446 closure remain pending.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Boundary and authority

The worker is `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x293-codex`. Relative source citations below refer to that worker. P means `/private/tmp/rdocx-s961-f293-implementation-1`. The approved plan SHA256 is `4c27c902cbe18184b6c8e02365402f49f05d0f07801be406bc5cbd64afbf59e9`. I read its complete operative field-domain refinement, A1-A8, completed F277c provider contract, applicable HLD paragraphs and microscope command. Current F293 is in-progress and its plan remains approved.

P/FINAL_BOUNDARY.json SHA256 is `0dd06f3ddcaa7ca8ced479a6aa30b4cdad439a5d9e15cf82a932e6211edc65ff`. P/FINAL_INCREMENT.patch SHA256 is `c9a005a9bdfecbd141d9b0731d4d55c7b713b8a984eefc7ad44e3d85ac866ee1`, equal to the actual working diff. The final implementation REPORT.md SHA256 is `f1af0cf8fa0602a7b069955973fb9ea70ea2db403d1e2d031db3f983181bbf5e`. Its later ignored evidence does not change the six-file freeze.

| Reviewed path | SHA256 |
|---|---|
| `crates/rdocx/src/table.rs` | `6a0b7f142747c184c3d658c94e7c9506a03383166c9e232afa98f4253f27d81a` |
| `crates/rdocx-py/tests/test_core.py` | `fd699df1f6ef67700de3782392cb82b5c4ff5909614853b7217da6408c5180a4` |
| `docs/hld/03-architecture.md` | `3d748879ed9a8fc4486e58d8a986f8efce96dcf5eb4073d086e6357a31498422` |
| `docs/hld/04-opc-and-packaging.md` | `c1a37f30dc9801716733c7b6ba2ba5d7908f9aba4dd703af9c64c6d6b5b43325` |
| `docs/hld/10-bindings-spec.md` | `893631be9fd9c0e0d3d228b359fe0df48dda529f209255e8b5570f31e986c600` |
| `docs/hld/12-testing-strategy.md` | `68d744e0fd851b78c1527bf8c189131afe5bf8ff2af00ffad197e8afd8e60b62` |

All six pins were rechecked before this write. Only this review file was written. I ran read-only source, hash, ZIP, AST and receipt inspection, with no product import, test, build, render or native action. The separate Root-routed formatting check changed no reviewed source.

## Not found

### Correctness: zero findings

`crates/rdocx/src/table.rs:678` extracts exactly the historical merge comparator: temporary clone, remove properties and recognized paragraph root-attribute carriers, compare all remaining payload to CT_P::new. Real source is never stripped. Merge calls that same rule at`:1553`, retains row-major substantive content and preserves the origin when all selected cells are lone-empty at`:1563`.

The new span guard at`:902` and paragraph-mark guard at`:781` exhaustively destructure all57 CT_PPr and59 CT_RPr fields. I checked the actual current declarations against the retained inventory. Only the selected scalar whitelist and qualified nested values enter default-based prototypes. Styles, numbering, section/frame/group ownership, revisions, source capsules and unknown properties remain excluded. Some(empty) remains distinct from None. New model fields require an explicit pattern update.

Nested shading/borders at`:689`,`:717` and`:737` reconstruct named fields, so extra attributes and border source_xml fail equality. The border model derives equality including source_xml at `crates/rdocx-oxml/src/borders.rs:20`. TabStop equality deliberately omits source_occurrence at`:622`, so the explicit check in `table.rs:768` is necessary and present. The direct typed token counterexample at`:4178` would reject a prototype-only equality shortcut.

### Contract: zero findings

All three helper consumers are explicit. `table.rs:2208` and`:2226` pass false for leading and trailing omissions. Only span growth at`:2306` passes true. Cell metadata at`:1022` remains width-only and cell raw XML remains disqualifying at`:1035`. Root-attribute records qualify only through the existing merge payload rule. No broader imported-pPr promise, visible-text/trim heuristic or semantic-reference deletion policy is introduced.

I independently compared both full omission/span method bodies to their predecessor after removing only the three policy arguments. Their remaining tokens are unchanged. Bounds, zero/None/1 behavior, checked width, consumed-cell order, span-cut errors, final topology and candidate assign-back retain their old order. The grid method commits only at`:2338` after validation. Acquiring Native table_mut still has its pre-existing document-cache behavior, with no newly promised cache-pure refusal.

Unchanged binding `crates/rdocx-py/src/table.rs:1137` normalizes/selects the physical table, stages a clone and keeps Conservative publication for changed cell count at`:1158`, property adoption otherwise at`:1168`. Merge at`:2309` retains cross-document/physical-owner/same-cell checks, edit_story_table and TableGrid publication at`:2356`, returned-owner capture before commit and final installation. No API/default/stub/public export or publication-policy change is hidden in this repair. F277c remains completed and broader merge behavior is deliberately preserved.

### Panics and atomicity: zero findings

New production helpers have no unwrap, expect, unsafe operation, indexing or unchecked arithmetic on input. They inspect borrowed typed values and allocate only temporary comparison values. No owner, source token or retained cache is installed. Existing candidate and topology checks dominate table indexing and assignment. Partial span consumption followed by a whitespace cell rejects without publishing the candidate at `table.rs:4069`. Actual Python refusal tests at `test_core.py:16794` retain immediate bytes and held owners, while successful structural publication stales the old cell with the existing first-cause name. Same-count behavior is separately checked at`:16835`.

### OOXML and source preservation: zero findings

The classifier uses neither a reader nor a serializer and changes no source/parser/writer implementation. Imported border/tab capsules and opaque metadata are refused rather than reconstructed into a falsely empty proof. The tests keep qualified root attributes separate from children, and keep cell metadata separate from paragraph formatting. Existing writer child order, unknown XML and physical source preparation remain authoritative.

The two successful public routes intentionally retain different physical edit paths. `TableLocation::edit` at binding `table.rs:126` uses a direct body table, whereas Cell.merge at`:2342` calls edit_story_table and closes the fragment's namespace scope. The corrected positive test at `test_core.py:16770` allows only the exact mc/r/w/wp table-root declarations matching the document root. Its lexical replacement must make every remaining main-part byte equal, all other members stay byte-identical, and the complete expanded trees agree. This is an exact fixture difference, not arbitrary XML normalization or a schema/native claim.

P/xml-disposition-proposal-1/ACTUAL_FACTS.json records the original captures and untouched neighbor bytes. I also independently compared actual old/current merge ZIP bytes from P/predecessor-merge-byte-witness-1 to the current captured outputs. Both complete ZIPs and every member are identical: False=`79aee1436db8db0629750d86be854a13f4896cf8cc6d02edee5b279532d4221b`, True=`50ce5bee758720ba6b93f3778919e4b286b9a5031d7816802a23c315725b1394`. That actual old-artifact witness closes the earlier missing merge-byte custody without relabeling the original failed Python batch.

### Tests and evidence: zero findings

The intended Native predecessor RED contains two actual failures only after successful same-input merge/reopen and property/zero-run assertions. Its retained summary is1PASS/2FAIL, actual child101. The later stdlib-only Python predecessor at P/predecessor-python-attempt-3 has two actual RdocxError failures at the public span call after successful same-byte merge checks, actual child1. I authenticated that raw log hash. Earlier compile101 and missing-lxml failures remain preparation failures, not semantic REDs.

Current Native evidence is9 unique exact cases plus1 existing integration case, actual child0 with canonical8MiB test threads. I inspected assertions and actual raw summaries, collection membership and retained binary hashes. The positives at `table.rs:4059` and`:4064` reject both the old exact-default predicate and an alignment-only repair. Leading-space/whitespace, real nontext/semantic/opaque/source-token cases, both strict omissions, partial candidate refusal and existing merge/topology/width controls are actual members.

Installed evidence is a union, not a relabeled passing original command. P/installed-results retains21 cases with19PASS/2FAIL/0SKIP. Both failures were the stronger raw XML equality after successful setters. Only that one parametrized function changed. I reversed the retained test-only patch in memory, authenticated the earlier source hash and confirmed all other function ASTs unchanged. P/installed-affected2 has2 actual PASS/0FAIL/0SKIP under the same ordinary wheel. Thus the21 unique local cases have applicable passing observations, while the original failed command stays failed. No unchanged19-case retry is credited.

### Structure and HLD: zero findings

The shared payload helper has two actual consumers. Nested helpers perform substantive field/source qualification in the existing Native file. Exhaustive patterns justify the explicit field list size and make additions fail closure. No trait, generic, forwarding wrapper, module, product file, flag, cache, dependency or public API is added. Product changes stay in table.rs. Existing Python and integration carriers are used, with no added test binary.

The four exact HLD work-list files are updated: `docs/hld/03-architecture.md:783`, `04-opc-and-packaging.md:1581`, `10-bindings-spec.md:641` and `12-testing-strategy.md:4533`. They accurately distinguish the finite new span domain, historical broader merge, strict omissions, source capsules and unchanged publication policies. They retain final schema/runtime/hash obligations and do not claim imported-property or native parity beyond evidence.

## A1-A8 reconciliation

| Criterion | Actual local evidence and boundary |
|---|---|
| A1 | Exact RIGHT/Total predecessor RED and Native/installed successor success, same saved source, two physical cells, one target paragraph, checked width/span and reopen |
| A2 | Historical comparator extraction, existing both-orientation/all-empty/nontext merge controls and actual two-input old-artifact complete ZIP/member equality |
| A3 | Combined direct formatting plus literal leading-space Total, untouched third cell, consumed whitespace refusal. No trimming |
| A4 | Native typed/source/nontext corpus and installed10 refusal variants, exact error/atomic receiver and live owner checks. No broad imported-pPr admission |
| A5 | Installed3 actual nested/footer/control table cases at test_core.py:16859, same-shaped unrelated sibling retained, fresh/reopened target and control wrapper preserved |
| A6 | Actual structural held-stale and separate same-count held-live checks, unchanged Conservative/property/TableGrid code. No newly invented owner rule |
| A7 | Both actual omission callers pass false, both formatted-edge refusal tests and malformed-topology control |
| A8 | Actual source/root-attribute/nested-value boundaries, clone input preservation, candidate-only mutation and old merge output custody. Final affected SDK/schema and full integrated lifecycle union remain pending |

This covers the selected finite local repair. It does not close Issue446 case1/2/performance or replace F291/F292/F294 acceptance.

## Artifact and gate custody

I independently verified all233 declared ordinary artifact source inputs against current files. The full final Native table source equals the successful wheel-build input. Later Python assertion changes are test-only and do not relabel that build. Effective ordinary release opt3/fatLTO/codegen1/strip, existing extension-module packaging, locked/offline tool/source/config identity and separate actual build/install/import exits are retained in P/ARTIFACT_BUILD_INPUTS.json and ARTIFACT_BUILD_RESULTS.json. No F286 overlay or diagnostic runtime is used.

Wheel SHA256 `0dfc607f16da35fb8510f534f397e1ee347be382dbfb3fbb519a0b9ccd608a6e` and installed native SHA256 `abb642fe21b19743e0033869e716837315ac9003bb97e8bb30152464eeed4a4a` were independently checked. Actual14 unique wheel members have full RECORD coverage,13 hashed entries validate and only RECORD is unhashed. All18 installed RECORD rows validate and all10 runtime/native/stub/typed payloads equal the wheel. Actual isolated CPython3.12.13 import paths are private installed paths, with child0. This is ordinary installed Python evidence, not CLI/hosted/native-Word evidence.

Affected Native/binding all-target/all-feature check0 and strict Native Clippy0 are in P/GREEN_CHECK_RESULTS.json. Its format entry is formatting application0, not the later check. Actual P/FORMAT_CHECK.json separately records cargo fmt --all --check0 and all six inputs unchanged, SHA256 `0c362ca5e2d18242f92d2824393e16ce8c2c35198b9ccc97cca364442fbb63da`. Prose, adapters and diff0 are in P/CHEAP_CHECK_RESULTS.json. I did not rerun those gates.

The original installed failure, source setup failures, compile corrections and diagnostics remain preserved. P/predecessor-merge-byte-witness-1/EXECUTION.json records actual old-artifact child0 with unchanged inputs/native. No historical or independent lookalike input is substituted for its two exact captured subjects.

## Remaining debt and disposition

No remediation was performed. F293 remains in-progress pending orchestrated scoped verification/prepare/integration and final acceptance. Final affected schema/order SDK, complete installed3.9/3.12 and typing,49 hashes/seven deterministic pixels, WASM/docs/archive/hosted and inherited risk applicability remain in the integrated union. This regression-only story adds no new mandatory Word UI campaign. No performance, RSS, resource allowance, native parity, broader imported-property qualification, provider completion or Issue446 closure follows from this review. Original provider status and review caps remain unchanged.

The independent review pass ends with this file.
