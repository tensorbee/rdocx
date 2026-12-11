# F-X380, full working microscope, pass 1

**Reviewed**: full four-file working diff in worktree rdocx-s961-f-x380-codex, branch work/f-x380-codex, Base/HEAD278c32c5a80a9ab564802813feeea9215d314379. Actual diff8255 insertions and167 deletions: document.rs4401/54, field.rs1951/103, template.rs1446/10 and Python test_core.py457/0. Canonical Root approved plan1d62e8ee067a87f9142685e52166e457f037b10c2351c56b6cc8849c1b3ff7d5, current Root HLD03/04/10/12/14, current in-progress records and worker progress/custody govern this pass. The stale worker plan/HLD are not authority.

**Verdict**:2 defects,0 smells,0 nitpicks. Both defects are source-derived selected-H/F numbering counterexamples. Neither has been executed as a runtime RED in this pass. No source, test, metadata, worker, target, Cargo, UI or product action was changed or executed. Only this review is written.

Frozen full source identities independently match documenta602a38341a6889575471acc6e849db2d1564bd197937c54b5398e54a73ae5f7, field3f1e20434d83931e2e434efe2d2d4787082722f6edc9a385c821e18caa265aaa, template834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6 and Python12ee9227c68fc0523c0e126dace12a99109a036a659c2c0ed5b295180ce839ed. No mutation remains active. Worker paths below refer to that actual frozen tree, not a Root source file with coincidentally similar line numbers.

## Defects

### D1. Numeric-equivalent header/footer numId spellings never enter the suffix edit batch

`../rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:8879`

The suffix makes its changed-number map from numeric source keys using to_string at8889, then discovers original physical number slots through word_value_edits at8905. That scanner only records a slot when replacements.get(&value) matches the original decoded attribute string exactly at11671. Consequently a selected header/footer reference such as w:numId/@w:val="07" is not found by the actual map key "7". It never reaches the later numeric parse or checked current-frame slot validation.

This is an admitted numeric value, not the malformed/unresolved policy: actual closure discovery parses the same value as u32 at field.rs:10463, and the ordinary paragraph-property reader parses numId while retaining its original raw lexical form at `crates/rdocx-oxml/src/paragraph_properties.rs:1808`. Raw retention can preserve that exact spelling through serialization at2447. A source-level discriminator is the existing healthy header-only7 case with only that selected header's lexical reference changed to07, using a destination whose successful suffix allocation is7->1. Its definition is selected/allocated numerically, but the physical reference remains numeric7 instead of receiving1. The new owner cannot satisfy A1/A3's exact mapped graph. An unrelated later validation refusal would not repair that missing edit or make the input malformed.

The existing positive fixture emits the formatted canonical number at `../rdocx-s961-f-x380-codex/crates/rdocx/src/document.rs:65504`, so its green literal7->1 check does not distinguish this case. The original-coordinate unit control at field.rs:42044 exercises entity spelling for string style IDs, not numeric-equivalent numId spellings.

Required remediation: qualify the original numeric slot key consistently with the already admitted numeric dependency identity while retaining its actual qualified byte range and current-frame/receipt proof. Do not normalize unrelated/unchanged raw XML, cascade maps, fabricate Source or silently alter old-P decisions. Add bounded admitted OLD/FIXED cases in existing tests for noncanonical numeric spelling and normal canonical spelling, with exact final definition/reference linkage and immutable old/unselected state. Preserve foreign lookalikes and existing malformed/unresolved outcomes. Any shared-helper compatibility change must be explicitly reconciled with the existing P contract before application.

### D2. A numbering-level character-style dependency is allocated but its rStyle reference is not remapped

`../rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:8831`

New S numbering serialization applies the final style map only to styleLink, numStyleLink and pStyle. It omits rStyle, even though the same closure explicitly discovers rStyle at field.rs:10513 and the approved plan requires numbering pStyle/rStyle/styleLink/numStyleLink edges at `.claude/plans/F-X380-design.md:77`.

A concrete admitted source is a header-only selected numId whose abstract level contains rPr/rStyle=R, with R otherwise used only by that numbering level. Give the destination a different existing character style R and no RMerge1. The suffix discovers R and allocates/installs the new source style RMerge1, but serialized numbering keeps the qualified rStyle=R. The new level therefore references the old destination style rather than its selected imported definition. This is not opaque unsupported XML: actual numbering recognizes rStyle among modeled run-property children at `crates/rdocx-oxml/src/numbering.rs:124`, stores level.rpr at3622 and emits/preserves it at4181. The actual run-property reader assigns that style at `crates/rdocx-oxml/src/run_properties.rs:1272`. Numbering installation copies the already prepared abstract rows without another style-reference repair at `../rdocx-s961-f-x380-codex/crates/rdocx/src/document.rs:54599`.

Existing C-CHAIN construction injects styleLink/numStyleLink and level pStyle at document.rs:65411, with their deciding assertions at67966. Direct header run-style assertions do not exercise a conflicting style used exclusively by a numbering-level rPr. The green cohorts therefore do not disprove this source counterexample.

Required remediation: include the actual qualified numbering-level rStyle in the suffix final original-key map application, preserving foreign/unmodelled attributes, physical definition order and completed P objects. Add a bounded conflicting character-style witness plus an identity/reuse partner in the existing chain/control test. Check the installed actual level rPr style ID and its imported style definition after save/reopen, independently of the header's own direct rStyle. Keep old prefix outcomes explicit if the substantive shared helper is changed. No new parser, allocator, API or quota is needed.

## Smells: 0

None established in the reviewed scope. Concrete transport, original-slot receipts, comparison-only style views and substantive reserve/install/reference splits have real present consumers. No new shipping module/file, trait, public signature, speculative feature or forwarding-only facade is introduced. Test instrumentation is cfg(test) and not a production policy input.

## Nitpicks: 0

None established in the reviewed scope.

## Full feature assessment

All four changed files were assessed by actual diff, substantive production paths, caller closure, changed test assertions and risk-bearing variants. No passing aggregate was used as a substitute for inspecting deciding assertions.

| Criteria | Examined mechanism and evidence boundary |
|---|---|
| A1/A3 | Actual retained selected H/F roster, shared dependency fixed point, source physical style/abstract/instance order, seeded actual maps, typed/raw final references and installed numbering graph. D1/D2 block complete qualification |
| A2 | Completed P maps/results retained once, S-only style choices and seeded numeric reservation, original-key simultaneous slots, literal AMerge collision and interleaved/shared-abstract controls. No additional defect found in these canonical-spelling controls |
| A4 | Actual reused destination association, fresh-copy dependency and reference-driven companion closure, old H/K bytes/rels, own-map precedence, aliases, opaque-target validation and imported parent repoints. Existing U-SAME/U-MAP predicates distinguish reuse from mutation of an old owner |
| A5 | Existing General/rich independent/sections/region callers, repeated selected-owner transport and part-local target resolution. Actual R-row input/call/count/saved-graph assertions remain distinct from final Word/render evidence |
| A6 | Genuine Some/Bytes factories, current Arc registration/canonical part identity and resolved aliases, projected prior-section acquisition, empty-S producer completion, public pre-operation style change, source-owned numbering refusal, legacy0/1/2, grammar1 and formatter controls. Source is not minted from equal bytes |
| A7 | Namespace-qualified attributes and Start/Empty paths, original-coordinate width/overlap, own/global reference correspondence, old first-error controls, checked allocator failures, old target/content-type preservation and complete immediate-state atomicity. No additional concrete panic/namespace/raw-preservation defect established |
| A8 | Actual core/Python constructor, lazy/full/cached owner inventory and public mutation publication, snapshots/captured/stale/foreign/constructed-record resolution, complete content types and same-input strict graph predicates. Existing20-route map was traced to the common actual inventory policy and frozen binding callables |

The core internal-hyperlink inventory distinction has two substantive actual consumers, checked story_link_info and cache eligibility. First-ID selection precedes type/mode eligibility, exact internal/External modes and case-equivalent actual target membership are retained, and internal URL projection is None with actual rel_id/anchor/text. Explicit strict URL getters remain unchanged. Invalid cache eligibility falls back to the full fallible owner inventory rather than becoming success. Python eager constructor and lazy/publication paths retain full checks. D0 Native live duplicate injection and Python serialized duplicate PackageError are honestly different domains. Mandatory duplicate-package preflight still masks public duplicate editor omission. Unique-ID shared/unshared edits retain fresh external edges and old internal target bytes/types.

The final S reference path retains qualified original/current census correlation, complete-P logical value validation, own-definition precedence and finite secondary companion closure before publication. Changed scoped comments use the actual model writer, frame-specific recensus/edits, scoped source_comments, and complete current-comments scalar publication/read before preparation. Both real writers and all related read/storage/error work remain visible, with General/Bytes/no-edit paths unchanged. This is not free work or a new Source budget.

Production indexing/expect sites examined obtain their indices from the retained actual selected roster or preceding checked correspondence. Existing edit-range validation and checked translation guard untrusted boundaries. Raw selected owners are edited through qualified actual spans, preserving unrelated bytes. Schema ordering uses existing substantive writers/publishers. This source review is not final SDK, Word or rendering qualification.

## Evidence consumed and remaining gates

Actual Native3 manifest9d222568 and independent runtime reviewf6d0dc7d qualify focused18, aggregate24 with U-MAP/S-SOME/S-NONE owner channels and strict6/3 with12 graphs at their frozen source. Actual matching installed3 manifest2bf01cfb and independent reviewb9db9b22 qualify both installed nodes on wheele7e900be/extension10893a19, without relabelling a Native test as Python. Their fixed oracles and actual assertion/caller content were inspected. These existing successes do not include07 or the numbering-level conflicting rStyle witness.

K1 and K2-K6 have separate actual intended semantic-frontier reviews. K7-K11 and URL-MODE execution/restoration are separately recorded and their independent batch disposition is not manufactured here. Any earlier first semantic panic supplies only its reached predicate, not later row/channel kill credit. No compile/setup/captured-wrapper error becomes a semantic kill. Public first-ID editor omission remains masked.

Fresh pre-remediation final healthy manifestabb7c46acf7540726b538aab0f16ef43b024e3aadd8d073c6da82332542576f0 and all107 members authenticate. Copied artifact9eaab16a follows actual LIB0, two separately completed sole positive CATs and actual focused18/aggregate24 body0 with three channel vectors. The archive contains the unchanged original70 plus7 supplemental already qualified channel inputs. PACKAGING-FRONTIER retains the incorrect author count70 assertion and missing downstream capture, without a product/test failure, rewritten oracle or rerun. No scoped Cargo formatter/Clippy child started. Recorded pinned scoped formatter, Python AST and full owned diff check are limited static evidence.

Strict scoped Clippy and completion gates remain pending. Final Word/schema/render/hash49/resource/SemVer/full/release riders remain pending. No suite, oracle, target or product call was rerun by this review. Canonical HLD current intent and actual in-progress state are not treated as evidence that LOCAL/provider completion already occurred.

## Disposition

Normal Root registration/remediation is required for D1 and D2 before a clean working microscope, scoped completion or provider acceptance. Preserve all existing actual evidence and source epochs. Freeze bounded counterexamples and OLD/FIXED source before claiming runtime outcomes, then obtain the next affected/full review as required. No fix, plan/status update, LOCAL, integration or full feature approval occurs inside this pass. END.
