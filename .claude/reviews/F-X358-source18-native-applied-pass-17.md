# F-X358, Source18 Native completion and carriers, pass 17

**Reviewed**: The full affected Source17 to Source18 Native change in document.rs, field.rs, template.rs and four comparison.rs test operands. The retained semantic deltas contain1569 added and317 removed lines, including the five new Native test families and existing test carrier migrations. Reviewer /root/f358_native18_review is independent of source author Retire.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Contract and evidence

Read HANDOVER first, AGENTS.md, CLAUDE.md, the canonical workflow and microscope command through its generated adapter. Confirmed work/f-x358-codex, its dirty in-progress state and both shared F358 status rows. Read the operative Native completion, table-context, ownership/carrier, caller, detached-result and template contracts, their acceptance and HLD impact sections, current progress ACK/END and prior qualified lower handoff. The governing canonical is1559449 bytes, SHA-256 ad7ec275082d80613fba029f6d7b9e7c0f9083d4f8953efdfefc4f94ee42b22b.

Authenticated all78 packet members under manifestfa2988ec2cf70887e059c6133bd71f8a0cf13177e60abdadb34f8205381f9a1e. Independently applied all24 forward/inverse semantic, format and owned equations in memory across the four files. Every equation recovered its complete expected image. Authenticated current355 sources, config29 and HLD5. The7807 before/after inventories differ at exactly the four authorized Native files. This is inventory authentication, not a content audit of every unrelated file.

Current document is5655953 bytes,a352fdcd98ff90c0430f300ecb64052095eeee3da28ba3ca8ea7b1cc60ba702c. Field is1860463 bytes,3eb248aa6969a8e12b193d3511b9c01de1ab0f3ddf32dfb103a7b99bf051de8a. Template is366007 bytes,23b8cd112a52cfffaf3b7258a4ba30a30b1bda2652e836a38de7da4cc078e828. Comparison is3050382 bytes,bf7575aa4ffd84e9ffef4d28a5be2eae93d6ea291a01056798847ea6a718ff16. All match the retained AFTER images. No compiler, formatter, runtime, source or progress change occurred in this audit.

## Defects

### D1, carrier spans are writable sibling fields contrary to the private aggregate contract

`crates/rdocx/src/document.rs:11875`
`crates/rdocx/src/document.rs:11876`
`crates/rdocx/src/field.rs:4647`
`.claude/plans/F-X358-design.md:8219`

PreparedMainRead exposes content and children as pub(crate) fields, and the Field source consumer reads children directly. The operative carrier contract explicitly keeps these fields private to document.rs and gives sibling consumers borrowed projections tied to the held aggregate. The current implementation instead makes the owned span storage directly writable throughout the crate, despite the aggregate being the coherence boundary for owner, bytes and spans.

Keep the fields private and provide the concrete read-only sibling projection actually needed by the Field consumer. Internal document.rs consumers can retain their direct access. Do not add unused projections or another wrapper, and retain the existing owner/XML lifetime and source correspondence checks. This is a contract and encapsulation defect, not a claim that an existing caller has already corrupted a span.

### D2, the leaf installs each target before completing the remaining detached results

`crates/rdocx/src/field.rs:70`
`crates/rdocx/src/field.rs:85`
`crates/rdocx/src/field.rs:95`
`.claude/plans/F-X358-design.md:8215`

complete_prepared_paragraph_rubies calculates one CT_RubyPr and immediately installs it inside the target loop. It then calculates the next target against the already modified paragraph. There is no checked detached-result vector. The operative contract requires calculating every target's detached properties before any postorder installation, with model borrows dropped before setters.

The difference is substantive for the shared leaf: any later completion Err occurs after earlier targets have already been installed, and later completion reads observe a paragraph changed by those earlier installations. The current five Native controls have only one actual required target per selected paragraph and do not distinguish this ordering. This is source evidence of the phase violation, not an observed runtime failure or a claimed public live-receiver mutation.

Build the checked detached result list for all supplied occurrence coordinates first, preserving their actual run-chain contexts. Drop all borrowed Ruby/property references, then install the prepared values in the required postorder. Retain every all-target/lock guard before font extraction, the same lazy manager and unchanged target identities. Add a meaningful later-completion failure/earlier-target preservation discriminator where an actual supported failure can be constructed, plus a multi-target current-context control. A setup error or speculative failure must not be labeled as that discriminator.

## Other production paths examined

The immutable paragraph inventory and mutable lazy traversal share the existing ordinal domain. Separate accepted membership and removed-table exclusion prevent deleted rows or a wholly removed table from becoming untabled default contexts. Required table owners use the actual Layout companion, with borrowed paragraph identity confined to the synchronous capture and owned small contexts retained before COW. The global immutable false decision returns before the mutable model gateway. Required target preparation and known-target lock checks precede the one embedded-font extraction and deterministic manager load.

Mutable staged preparation aggregates actual property materialization with normalization. The ordinary main writer prepares its actual pending candidate. Template production and its two existing Source/Bytes helpers preserve original operation/lineage acquisition, then prepare and complete the actual candidate before publishing initial current programs and callback correspondence. The audit does not infer F405 APIs or a final composed accounting proof on this older worker.

RubyReadOwner retains either the actual borrowed document or one completed staging clone. The clone isolates main_body_scans. The ready tuple serializer remains the shared substantive core, with a pending-owner invariant refusal and no scoped rebase or silent completed fallback. Canonical copies and span fallbacks stay at their existing reached sites. CurrentMainPublication and PreparedMainRead consumers use their held owner for model, package, retained/current proofs, scans, layout, strict location, namespace restoration and picture collection. Escaping Completed StorySource Cows become owned, while Borrowed keeps genuine original borrows. The Field physical-source consumer retains the carrier through owner-sensitive work. D1 remains the explicit storage-visibility defect in that closure.

Read the139-row actual caller census and the affected production diff, including ordinary/scoped serialization, callback snapshots, source blocks, optional refusal proofs, strict body/cell lookup, note identities and the two picture collectors. The four comparison changes are only the old tuple-return projections. No additional concrete stale-owner pairing or escaping completed-generation borrow was found in this affected source pass.

## Controls and acceptance limits

All five Native families remain uncompiled and unrun. They meaningfully cover11pt/24pt/13.5pt actual context and saved/reopened properties, a real completed readonly owner with isolated scans and original custody, explicit and source-equivalent no-font paths versus an actual font-table refusal, public zero-count template materialization, and deleted-row/whole-table exclusion with preserved ordinals and real table style. D2 identifies the missing multi-target detached-phase discrimination.

The Root-owned Source17 actual lower seven-case PASS remains its distinct source epoch. Formatting, packet preservation and this audit do not establish new Native compilation, current GREEN or G1/G2. The old Footnote/Comment root-CT_P traversal is deliberately preserved under Root's phase ruling. Already-owned related typed producers, headers/endnotes and any unrepresented nested block/table producer, REF destination/copied-run completion, evaluator/SEQ context and lifecycle/fresh factories remain named later work. They are not silently treated as implemented or as new findings in this bounded cohort.

All full F358 criteria, contextual and source-policy controls, scoped/LOCAL/HLD/client/API inventory, final composition, bindings, Word/schema/hash/resource/SemVer and release gates remain due where not separately qualified. No whole-feature completion or dependency unblocking follows from this pass.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found and return

No further concrete panic, OOXML namespace/raw preservation, current table selection, strict locator, public surface or structural defect was found in the affected paths beyond D1 and D2. No new trait, public type, module, product file, feature flag, Source account or observer appears in this cohort.

Only this review report was written. Return to INT for a separate remediation phase and a different affected pass. No code fixes or tests were performed inside this review.
