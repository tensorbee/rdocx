# F405 Q1784 foreign-owner refusal causal review, pass 1

Result: **1 test premise defect, 0 established production defects, 0 smells, 0 nitpicks**. Reuse Q1784. The actual run advances past Q1782 setup but does not qualify sticky refusal.

## Actual evidence and source

Authenticated all ten members of `.claude/scratch/F-X405-Source22-lower-foreign-owner-20261201/MANIFEST.json`, SHA-256 `027e9765bc9f8f949302f8977059940313a91c497c82e7667ada1c264dfa1382`. Read complete stdout and stderr. Actual one-test outcome is zero passed, one failed, zero ignored. The owned session68406 was actually waited to exit101 with qualified guards and released lane. No Native runtime ran.

The actual failure is the assertion at frozen Source22 lower document.rs17085 after the fixed 16384 frame calls. Typed Paragraph, retained foreign root, expected text, ordinary acquisition/completion, inherited equal output/no acquisition, and both clear old output-writer error assertions preceded it and completed. The following sticky/error/no-output/no-new-owner/fresh-None tails remain unvisited.

Used `.claude/scratch/F-X405-Q1782-source22-20261201/after/crates/rdocx-oxml/src/document.rs` and the immutable Source18 text afterimage, whose hash equals Source22's text pin. Moving Native, Field and progress were excluded. I executed no test or producer and changed no source.

## Q1784: the repeated frame has no positive selected namespace demand

At frozen Source22 `after/crates/rdocx-oxml/src/document.rs:17075`, the control assumes that `body_frame_xml_with_body_work` is a positive namespace producer for this exact document. It is not:

- The fixture at line 17039 has canonical document bindings, an attribute-free Body, no background and no section properties. Its foreign-w metadata belongs to the paragraph child, not the Body frame.
- `body_frame_xml_with_body_work` at line 16654 forwards the same parent into `write_part(PartWrite::Frame, ...)`. `write_part_contents` at line 16601 writes the existing document root, then invokes Body writing. It does not invoice all serialized frame bytes as new namespace demand.
- Body preparation at line 16049 sees no retained Body record for this attribute-free Body. Frozen text `CT_Body::root_start` at `.claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs:1625` performs a zero admission check. There is no record merge and no foreign destination-root repair for this canonical document.
- `write_contents_marked` at Source22 lower document.rs16068 checks zero admission. Its line 16069 executes child writers only for Whole, so Frame never reaches the foreign paragraph's metadata or any child closure. No sectPr follows in this input.
- The frame-return check at line 16588 is also `admit_namespace(0)`. The actual private debit at line 6611 adds only its supplied amount and marks refusal only when baseline plus cumulative demand exceeds the unchanged limit, or state is already refused.

The earlier `capture.check_refusal().unwrap()` completed, so the parent is clear before this loop. Every reached frame admission adds zero. Repetition therefore cannot newly exhaust the account, independently of whether there are 16384 calls or another finite count. The observed failure is explained without assuming excessive held-model capacity, a renewed parent, missing propagation or undercharging an affected producer.

This is a wrong depletion premise in the new control, not evidence that ordinary model acquisition or inherited ownership is broken. The contract counts actual selected namespace additions rather than every output byte. Charging the canonical existing frame merely to make the control fail would change the product accounting rule. Increasing the count, lowering capacity or assigning refusal would likewise hide the premise rather than test the invariant.

Repeating the foreign paragraph is not a source-proven replacement either. Its exceptional route uses Source role, and frozen text.rs1709 preserves source attributes directly and returns before Publication producer-prefix rewriting. A real-looking writer name is insufficient to establish positive demand.

## Bounded source-backed next material

Recommend an explicitly authorized test-only revision of the depletion phase, preserving the existing document literal, parent, fixed 16384 ceiling, all completed checks and all later sticky/ordinary assertions. Use the already adopted actual producer `ParseCaptureWork::try_push_preescaped_namespace_attribute` at Source22 lower document.rs6636 on a real BytesStart with a declaration from the existing held namespace context, such as xmlns:x and urn:fx405:opaque. This is a concrete output operation, not the private numerical debit. Its implementation derives name length plus preescaped value length plus four, calls admission and actually appends once. The existing lower producer control beginning at line 16986 demonstrates the selected source-level structure for real append, failed prefix and independent parent checks.

The revised material should first assert an actual successful attribute push and positive corresponding namespace-spent delta on this same parent. Each repetition must append to an actual output buffer. Refusal must be the existing Body cause before the pending push mutates output. Independently derive this exact held forest's capacity and positive per-attempt demand to justify the unchanged finite ceiling, without calibrating the ceiling or inputs from the failed run. Preserve actual completed prefixes and no refunds. Generated attribute output supplies no input capacity or Source permission.

After that genuine producer establishes sticky state, the original foreign paragraph must still be attempted with the same parent and must satisfy every unchanged error/no-output/no-acquisition assertion. A fresh ordinary None operation must still succeed independently. This changes the named test discriminator from a zero-demand frame to an actual selected producer, not the product contract, predicate, quota or Source authority. It needs separate Root disposition, affected test review and execution. No repair is implemented here.

## Disposition

Defects: **1 test premise defect under Q1784**. Additional established production defects: **0**. Smells: **0**. Nitpicks: **0**.

The completed earlier assertions are credited only for their actual reached scope. The whole test remains failed and the sticky tails remain unqualified. Prior static clean reviews did not supply execution evidence for their depletion premise. No old failure is relabeled, no owner GREEN is claimed and no new lower or Native completion follows. Review ends without edits or execution.
