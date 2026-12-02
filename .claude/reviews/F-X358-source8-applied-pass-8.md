# F358, Source8 affected repair, pass8

**Reviewed**: Source7 to Source8, exactly two expressions in existing lower document.rs, two added and two removed lines. Root authored the repair. This reviewer is a different actual agent.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authentication and scope

Read HANDOVER first and authenticated all19 members under manifest226b0e8e9d1b21bb86f3ee77dce3c72defec36b0852c835d39b74a3fc30868f1. Current document1793941B SHA78b584dcfe26547fe16dd10bc143b2dcbca61ba5126fa6df78a50beb3b9d708e matches its complete afterimage. Reversing only the two unique member projections reconstructs the complete Source7 document1793937B SHAe122ed312acbb88f65fe7303b33b15b6bf664a0ec0760d2294f9cd5fa92336b4. No other byte or test changes.

Independently verified current7807/355 bytes, index/filesystem modes, config29/HLD5, work/f-x358-codex/Base11b52ba62cc2a321667e669f3afc8729e813ef3a, approved1545633B0d9 plan and progress30997B79addb70. Before/after maps show other7806 tracked images and354 source inputs exact. Source7 text/ruby images and its separate semantic/format epochs remain unchanged.

## Q1970 and Q1971 assessed

At `crates/rdocx-oxml/src/document.rs:5376`, ruby_property_after_capture retains its outer Result for actual reader and namespace-context errors and returns only RubyPropertyChild::read's original Result as the inner value. The added `.1` performs no decoding twice and introduces no question-mark promotion of the constructor error into that outer Result. Its callers at document.rs6429 and6608 still consume that outer Result at their existing point, then pass the unchanged inner outcome to the original recorder.

At `crates/rdocx-oxml/src/document.rs:5795`, the actual Empty-property branch selects the same original Result before record_ruby_property at5797. Alias construction, event ordering, frame selection and deferred namespace/capture behavior are unchanged. The recorder's actual Result-only signature at document.rs4045 therefore remains appropriate. No required occupancy is discarded from the new semantic gate, whose separate actual consumer at text.rs41753 still destructures and uses both tuple members.

The full lower source census finds the ordinary read_child at ruby.rs315 consuming its Result member, these two repaired admission sites, the substantive current-raw summary using both members and the direct decoder test. No further old Result-only caller remains unmigrated. These exact changes address Source7's two actual E0308 findings Q1970/Q1971 without changing source classification, old error payloads, work policy or public API. Successful successor compilation is a separate observation and is not inferred from this assessment.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Qualification limits

Source7's affected semantic review remains its actual bounded assessment of Q1968. Source8 supplies no new runtime evidence, full G1 closure, provider LOCAL or whole-feature acceptance. All directed tests, Native and Layout completion/lifecycle/REF/evaluator work, public clients, HLD/resources and final gates retain their pending scope. A separately owned successor CHECK may proceed on this frozen source, but this review neither runs nor impersonates that check.

Only this report was written. No source, progress, plan, formatting, compiler, runtime, target or process probe was changed or run. Review END.
