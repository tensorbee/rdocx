# F-X340, code microscope, pass 1

Reviewer: Codex, independent agent `/root/contract_334`, nonauthor of this F340 implementation, tests and mutation campaign.

Mode: `/microscope F-X340 --working`. The sole worker write in this pass is this report. No source, test, plan, HLD, status, Cargo, target, probe, temporary file, preparation or commit writes. INT granted report-only worker ownership, and the implementation author's source phase is frozen.

## Reviewed identity

Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x340-codex`, branch `work/f-x340-codex`, Base and HEAD `bcb5d002311c2ce1c6d6cbded71a01360340559a`. Actual F334 source integration8497011c and LOCAL checkpoint6221ac5d are ancestors, independently checked. The diff covers five tracked files, 1667 insertions and 55 deletions, with tests added to the existing integration binary.

`REVIEW-SOURCE.json` SHA-256 `02c93ffe149bb3f448966cc65d41deed71b8fa61c7ad5b02183a503391e409c7` and complete diff SHA-256 `3f37ece57df23f913871dfca8782ac558931328f24e025b21950dde5da064a98` match independently. All 4,994 tracked inputs and all 358 current compile inputs match the frozen manifests with zero mismatches. Current compile manifest SHA-256 is `4cc431c2ba58f835eaaa5173e180d80609d785bf5a69f0248154f0f638143f58`.

| Input | SHA-256 |
| --- | --- |
| field.rs | `88669238ec6db68d709190a2fa177c980904423c42230de0c9876f9811546482` |
| bibliography.rs | `96223a2066e903ba4b89fc2b13d59ec21d0a293ea6e2275cb0d84559daf86bcc` |
| integration_test.rs | `5b9ac2e26fadd8bf31e8bdeb626f5a1160a4454b6ea0b6d3aaf96a1dba39d596` |
| Worker approved plan | `07c10eef6dd5afa0e805b1b7f7f0dc31c4d9e1d004b173e9598b17586e28c4a8` |

Read the story custody handover, approved contract and continuation, current progress, workflow and microscope/verify guidance, generated adapters and canonical risk, differential, HLD and voice rules. Reviewed the production and test diff, actual helper consumers and HLD impact. Historical prototype pins remain separately attributed.

## Findings

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Correctness and contract

`element_inner_scope` starts with F334's actual scope before the selected physical tag, then applies the retained tag's own declarations for either Start or Empty. Bounds use a checked slice. This permits an empty element to gain children under its own scope without dropping attributes or declarations. It does not infer the nested group's bindings from the settings root.

`close_used_namespaces` collects prefixes actually used by generated element and attribute names across each top-level subtree, excludes declaration attributes, and closes every top-level fragment independently. A binding is held only when both prefix and URI match. The production callers supply controlled generated bare fragments and finite available bindings. This is not a raw XML normalization surface or a recursive cleaner for retained producer subtrees. Its depth/error handling and slice boundaries preserve existing fragment bytes outside the inserted declarations.

Mail-merge placement passes the actual mailMerge scope for generated settings children and the retained odso's own scope for its new children. A synthetic odso assembles bare children before its caller closes the enclosing generated fragment. That keeps relationship bindings at the intended generated top level and avoids unused r declarations on text settings. Recipient children remain under the recipient part root's existing Word binding. Removal generates no new fragment and is unchanged.

Bibliography placement closes add, appended properties/LCID/Author and replaced contributor values at their actual collection/source/role parent. Default, ns0 and foreign-b scopes receive the required b declaration, and retained producer nodes keep their own lexical declarations. SourceXml adds exact input displacement to both event boundaries and accepts the declaration at that displaced initial position. All its full/content spans, empty-element probes, append/replace/remove and style-attribute consumers therefore index the same physical bytes. It neither strips the signature nor changes fragment-relative policies.

The F334/Q88 empty retained pPr/rPr inside-scope handling remains intact, as do document3d7a555d and templatef8c1710f. No old whole-file prototype replaces those providers. HLD04 contains only the approved bibliography and mail-merge intent additions. No public API, dependency, module, trait, generic, flag or output family is added.

## Tests and acceptance coverage

The committed regression uses real public constructors and package ingress, saves/reopens each leg, scans all XML/rels parts, and compares the complete 40-leg/499-part vector. Independently checked all 16 raw input literals against the original custody probe, byte for byte. The expected literal remains exactly SHA-256 `299bc8eb78b3048593dd45e78e1752d9e76026615691584681105576995d4c4d`. There is no updated expected vector that hides a product delta.

| Acceptance | Discriminators inspected |
| --- | --- |
| A1 to A5 | External/embedded sources, complete text options, repeated calls, w/ns0 settings, retained odso, odso-owned r, synthetic odso, recipient data and removal. |
| A6 to A8 | Multiple source additions, source/contributor replacement, appended members, source removal and unrelated settings/custom-XML controls. |
| A9/A11/A12 | Marked settings and collection inputs, add/replace/remove/options with original signature retained, plain controls and bibliography reading. |
| A10 | Actual Document::mail_merge output carries the authored package bytes. Related mail-merge families remain actual shared callers, with broader final coverage pending. |
| A13/A15 | Root/source foreign-b, default namespace, foreign-r and foreign-w/r odso placements. The independent scanner records unresolved names and conventional prefixes resolving to foreign URIs, alongside redundant declarations and complete part hashes. |
| A14 | Independent replay of retained strip comparison over original dump bytes gives 477 equal parts, 16 settings binding-placement differences and exactly six previously refused marked collection mutations. |
| A16 | FW1 preserves root refusal. FW2 and FV2 explicitly retain 4 and 12 foreign settings-model names for F347, while this story's generated children close their own bindings correctly. |
| A17 | Three existing affected public consumer tests each pass on actual Base and fixed artifacts, six one-test outcomes. Whole binaries and final native/binding qualification remain pending. |

Inspected the scanner's declaration stack, Start/Empty behavior, prefix-plus-URI foreign classification and mc token resolution. The quick-xml 0.41 deprecated scanner call is replaced by its equivalent normalized-value delegate, without a dependency change. The constructor port reports in memory and has no fixture files or environment-dependent dump path. Exact lexical bytes and every-part hashes supplement internal resolver agreement. These tests establish product correctness and round-trip behavior, not native Word parity.

The retained second-authoring run has 14 actual successful legs and matches its reviewed vector. Retained producer declarations may remain redundant on those later retained nodes by the approved preservation rule. They are not newly generated descendants silently excused from the initial generated-fragment contract.

## Actual RED, GREEN and mutation evidence

Evidence directory: `/private/tmp/s961-f340-codex-implementation`. Authenticated corrected Base, fixed, restored and post-lint integration artifacts and receipt/log hashes. Independently replayed the immutable committed regression directly, capturing output in memory without files or target writes:

| Artifact | Actual independent replay |
| --- | --- |
| Corrected Base `3e1abdcc4bec839e65a958db4cacb00110a7cda94c2137e7649af76815e18e27` | Exit 101, the asserting regression fails semantically. The recorded actual vector equals original Base, with exactly 33 of 40 leg blocks differing from the intended vector. |
| Post-lint `481765b6d6cf6b8f829feadabc08e5d9068149e6ac338f431c8efd8a9ad5aa0c` | Exit 0, the complete asserting regression passes. |

The first attempted raw-literal transport changed 15 inputs by indentation. Its failure is retained as invalid evidence and receives no semantic RED credit. The corrected Base precedes product changes. Fixed and restored committed regressions and separate public producers match the reviewed 40-leg outputs.

All 11 negative variants have actual full shipping builds with exit 0 and identified public producer execution with exit 0. Their semantic RED is the observed public output mismatch against fixed, not a claimed test-process failure. Independently reconstructed each variant in memory from its exact guarded replacement rules and matched both product-file hashes to its recorded compile manifest. Authenticated each executed probe binary/log and rebuilt the actual per-leg comparisons. All exact differing sets equal both receipts and retained historical discriminator sets:

| Variant | Semantic difference | Exact differing legs |
| --- | --- | --- |
| N1 | Ignore actual scope | 22 |
| N2 | Close only first top-level element | 6 |
| N3 | Declare unused bindings | 14 |
| N4 | Use outer rather than odso-owned scope | 4 |
| N5 | Close synthetic children separately | 9 |
| N6 | Keep declarations on valued children | 16 |
| N7 | Omit source parent's own declarations | 4 |
| N8 | Splice contributor value bare | 5 |
| N9 | Keep declarations on source children | 15 |
| N10 | Treat prefix presence as matching URI | 7 |
| N11 | Omit SourceXml input displacement | 6 |

The source restoration is recorded at the pre-lint 358-input identity. Later removing one unused mut in MM1 changes only integration_test.rs, from59c626cf to5b9ac2e2. Independently confirmed the exact one-token diff, unchanged 16 literals/expected vector and current 357 other inputs. The earlier mutation evidence remains applicable through this explicit boundary. It is not relabeled as an identical full current 358-input manifest. Shipping restoration and post-lint committed GREEN are actual successful rebuild observations.

## Scoped gates, structure and limits

Authenticated scoped check, formatting and final strict all-target/all-feature Clippy receipt/log hashes and actual exit 0. The earlier strict Clippy exit 101 is retained and correctly attributed solely to the new test's unused mut, followed by the narrow correction and rerun. Prose, 26 adapters and diff checks pass. No lint waiver or unrelated cleanup ships.

The helper structure is concrete and matches the approved two existing-file design. Production scans validate available event attributes and preserve exact retained bytes. No new untrusted indexing or arithmetic hazard was found in the changed paths. Errors continue through the existing staged public transactions. The input arithmetic is a byte displacement for the actual allocated input, without rounding, decoding equality or unit conversion.

Rust 1.97.1, locked/offline/jobs 2, stack 8388608, the worker's exclusive target and opt-level 1 semantic configuration are identified. No performance, RSS, rendered baseline or native application claim is made.

F361 integrated after this worker Base. Integration must preserve its newer independent helper changes and reconcile the combined tree, rather than replace old whole files. Actual reviewed F340 bytes, the genuine LOCAL provider checkpoint and consumer ancestry still require the normal integrator workflow. No completion follows merely from this report.

Whole current lib/integration/regression binaries, Python/CLI, full Source/binding/schema/native/Word/oracle, unchanged hash49, CI, risk and three-host qualification remain pending. Historical design whole-suite and hash observations keep their own source/profile attribution. No baseline was re-recorded or new harness pass inferred. F347 retains its registered settings-model residual.

## Handoff

Pass 1 is clean at 0 defects, 0 smells and 0 nitpicks. No remediation is requested. Return sole worker write ownership to INT. This review ends with the report and performs no approval, preparation, integration or commit.
