# F-X387 Source112B cell-composition contract pass 1

**Verdict:** 1 defect, 0 smells, 0 nitpicks. Amend the live-index contract before implementation approval.

## Scope and basis

This is an independent assessment of the proposed Native cell-composition amendment, not an applied code review or a source grant. I did not author the proposal. Repository review restrictions apply. Branch sprint/s96.1, actual Root status and both in-progress F-X387 delivery rows were confirmed. Existing Root changes were left untouched.

The proposal is .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md, 17957 bytes, SHA256 fd44466ef109cfd6bd3224114b7ce982c1c6c819887d659ce0a3808b62a91e4b. Its actual flat three-entry MANIFEST.json is 423 bytes, SHA256 fd7ae3bc62951bb04551bddee9894445d30c6add316a782e529347645c2bd951. All three member hashes and sizes and all six external PINS.json records match.

The governing canonical remains .claude/plans/F-X387-design.md, 1492645 bytes, SHA256 fc9ef0213aadf6a825cbcd9ac20568630ca9697c58ce5908c6c45935beeab989. The source basis is frozen Source112B at .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs, 4477111 bytes, SHA256 a1abbb52f045e73b6910e31aaff0e1a45f7848ca46787c59b963b8ae093c54c2.

I read source, proposed operands and ended textual receipts only. No compiler, formatter, executable, target query, runtime/controller import, process probe or source modification was performed. Source113 work and moving worker source were not inspected.

## Defects

### D1. Proposed cell binding consumes cloned root indices after earlier cell edits rebase them

The proposal names current_root.control_metadata_records as the actual cell-binding operand, while requiring earlier removals to shift surviving numeric references. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:43 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:48.

The concrete selected walk collects cloned root observations for the entire GuardItem before processing the first root. Later current_root values are therefore snapshots of their original control_metadata_records, not the live observation vectors that step 8 updates. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13923 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:13929.

For two ordinary roots in the same GuardItem, let their actual protected cells be 0 and 1. Retiring cell 0 for the first root correctly shifts the second live cell and its canonical/reference indices to 0. The second queued current_root clone still names cell 1. A subsequent source-bound proof using that explicit proposed operand now selects an absent or different row, so a healthy independently eligible second root declines or fails its binding. Correctly rebasing the live vectors alone cannot repair the stale cloned operand.

Recommendation: specify a stable observation-slot identity for root iteration, then resolve all current numeric cell pairs and canonical positions from the live item after prior root edits and after the existing coarse field operation. A retained clone may identify the immutable occurrence, but must not supply mutable cell positions. Keep the existing source identity and old coarse missing-record error priority. Journal and restore actual live vectors and canonical positions in reverse mutation order.

Add a genuine same-GuardItem two-root case with independently eligible Some/None cells. Require the second root to succeed after the first removal shifts its cell. Include an unrelated surviving cell and verify its row, owning coverage and all numeric references. Introduce a later fault only after this healthy complete baseline and require exact restoration. The existing late test places its two parents in separate paragraph items, so it cannot distinguish this stale same-item snapshot error. Its actual two-item printed operands are at .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/BODY-01.stdout:133.

This is a missing callable/source-input closure in the proposed amendment, not a claim that unimplemented cell-removal code already ran.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual causal evidence

The ended receipt records 12 actual complete whole bodies, 7 PASS, 5 FAIL and 0 ignored. The source-work remediation body passed. The original whole matrix, coordinate body, channel availability body, late-record body and public lifecycle body failed. See .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/END.json:5 and .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/AUTHOR-OWNER-WAIT.json:9. The failed tails remain unvisited, despite the batch completing all selected whole bodies.

I independently extracted the balanced content_metadata Debug values from the actual late-test printed lines without invoking product equality or a source parser. Each side has two GuardItems. Both field buckets are exact:

- Item 0, 2011 bytes, SHA256 82e557b35f237f7a48e5b98594a2eadbb24ef2f5f3b5629318b27685650952d0.
- Item 1, 2016 bytes, SHA256 339ee5bf3f0e92b12a22d440f04bbd610f449f5ed03a2a6e6542402932c0b1f2.

Each actual item additionally has one field-control row, with cursor 0, width 1 and the complete flattened four-piece payload. Neither wanted item has that bucket. These observations agree with FIELD-CELL-EVIDENCE.json. See .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/BODY-01.stdout:133 and .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/BODY-01.stdout:134.

The selected-member cause for this direct fixture is supported: SourceMetadata independently publishes field-control rows when its actual qualified channel succeeds, while the existing mapper changes the coarse field bucket only. GuardItem equality still selects content_metadata. See .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:19389, .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:14017 and .claude/scratch/F-X387-Source112-work-remediation1-20261203/comparison.FINAL.rs:23776.

The public and full-original failures report the later acceptance postcondition, not the former strict parent equality error. Their exact accepted/wanted GuardItems are unprinted. The direct fixture does not prove their unequal member or prove that the proposed repair alone will cure them. Both complete public bodies remain mandatory gates. See .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/BODY-01.stdout:559 and .claude/scratch/F-X387-Source112B-Native-batch-preparation1-20261203/EXECUTION1/BODY-01.stdout:144275.

The original body reached uncontrolled formatting-false, uncontrolled formatting-true and controlled formatting-false markers. It did not reach controlled formatting-true or the later original tails. Their coverage remains pending.

## Other contract observations

Subject to D1, the proposed bounded representation rule has concrete existing operands and consumers. It retains source-produced flattened control payloads by move from the already executing qualified_channels reconstruction, adds site.pieces validation against independently constructed control_payload, and binds canonical cells through actual source/part/record/domain/coverage/index data. It does not authorize global omission, a whole-bucket copy, equal-wire ownership or another source replay. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:41 through the numbered proposal at line 49.

The None cases remain distinct. Both absent does nothing. Both present remains strict. Actual absent/input present stays refusal. Only independently discharged actual present/input genuinely unpublished can retire a row. Alias authorization must be for the same genuine canonical owner, with unrelated or ambiguous ownership refusing. The proposal requires unrelated rows, channels and payloads to remain ordered and strict.

The proposed substantive ControlRemove undo is appropriately bounded to the actual operation. Moving removed rows, the empty bucket/key, affected pair vectors and retired canonical values avoids whole-item cloning and new source holds. Surviving numeric references and bucket absence versus present-empty must restore through the same metadata journal before display-stage restoration. D1 supplies the missing live operand rule for this transaction. The work clause requires actual comparisons, entry visits, shifts, backing and failed-prefix accounting rather than a successful-output estimate. These remain implementation obligations, not verified implementation properties.

## Q2209 coordinate migration

The proposal supplies a source-derived correction rather than adopting the observed value 2. It requires actual old producer indices and independently established absent input channels, adds only genuinely retired metadata positions to the displacement law, and preserves the physical control opening and source/model/property/readonly assertions. Retained/replaced optional channels are not subtracted. Explicit retirement-to-None and genuine readonly-map absence remain required. This is a justified prospective expectation amendment, subject to Root adoption and actual execution. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:63.

## Q2210 premise and provider boundary

The failed no-leading-data qualification assertion is not a source-backed proof that the Simple input must qualify. The proposal correctly leaves its declining predicate unproved, retains the fixture and semantic/rollback checks, and does not flip a flag based on the failed run.

Two independently parsed copies of the already qualified literal Complex construction are a concrete bounded helper-level both-qualified recipe. They do not establish a both-qualified full Simple-to-Complex operation or ordinary same-form conversion permission. Any stronger claim requires its own genuine consumer/source premise. See .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:67 and .claude/scratch/F-X387-Source112B-Native12-causal-proposal-20261203/HANDOVER.md:71.

Source113 remains a separate lower projection obligation, without predicted automatic cure of these lone Empty-property fixtures or the unprinted public mismatches. Its qualification may change actual observations, which must be assessed honestly on the composed source. It does not replace the Native cell law. Q2210's full-operation availability premise therefore remains pending actual composed qualification, explicitly rather than silently waived.

## Disposition

Return for the D1 contract correction and its same-item discriminator before source implementation approval. The observed Q2211 direct cell omission is established. Q2209 is a proposed derived-coordinate migration. Q2210 retains its qualification-dependent premise. Q2212's exact public cause remains unproved. No source grant, current product success, provider completion or final acceptance follows from this report.

Only this review file was written. No source, scratch, plan, progress, status or controller file was changed.

