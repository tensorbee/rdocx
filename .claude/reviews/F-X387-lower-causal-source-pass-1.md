# F-X387 Q1472-Q1474 affected lower source preflight, pass 1

## Scope and independence

Independent review of different-author causal proposal1, limited to the unused private adapter and four new-test operands/literals. This is not the unfinished lower implementation's whole working review. No candidate, compiler, runtime or producer was executed, and only this review is written. The original focused results and unvisited tails remain immutable.

## Findings

Defects: 0. Smells: 0. Nitpicks: 0.

## Identity and exact preservation

All36 members authenticate under manifesta2b59414c5256d83f845bab1c727266c64d05867bd69b198b4005199be2115eb. Handover8ba32417f39c73a6cbbdc82c3fbd246be65e49950ff56cac445a3b53fc383895 binds actual beforetext071be0c3 and proposed d559b39899f7bd5caa76dfa5c5e04bb98eb6564a4b4fa9a122e5c4822f23d04b. Full forward/inverse reconstruction is exact. The7109-file prospective map changes only crates/rdocx-oxml/src/text.rs. No other source or test carrier is changed.

The captured base-text matches the actual Git object at Base50ffcf4fb237ab8f41f3adb6d9367340e859169e, with whole hash558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51. All three complete parser/write-policy sections are byte-identical between that Base and checkpoint16. This independently establishes retained behavior, rather than inferring expectations from failed output.

## Q1473 initial and refreshed routes

The ordinary paragraph constructor creates a logical route containing Paragraph at .claude/scratch/F-X387-lower-implementation1-20261129/Q1472-Q1474-CAUSAL-PROPOSAL1/text.before.rs:26360. Its hyperlink child copies that logical route while extending the separate physical path at :26675. The admitted hyperlink revision appends Revision of revision_base plus the actual current revision count and records that route at :35038. This input has one leading ordinary run and its first revision, not a preceding revision. Paragraph followed by Revision0 is therefore the source-derived containing route.

record_revision validates the selected range and control bounds, then reserves the actual root slot and inserts revision_sources at text.before.rs:4550. Changing the new test's contains_key operand and manual recorder route to the complete Paragraph/Revision0 at PROPOSED.diff:13 uses that existing record. It adds no second capture, token, constructor or lookup fallback. The physical original path/range, held origin, source opening, generated gaps, aliases and all later checks remain unchanged.

The separately refreshed revision has a fresh wrapped constructor and explicitly records its root with an empty route at .claude/scratch/F-X387-lower-implementation1-20261129/CHECKPOINT16/revision.rs:1561. That file's hash matches the actual7109 source map. The test's distinct empty-route refresh assertion at text.before.rs:39125 remains byte-exact. The proposal correctly preserves both real contexts rather than treating them as one route.

## Q1474 normalized model instruction versus original physical padding

The simple-field header reads the actual decoded instruction attribute and classifies it at text.before.rs:15891. classify_instruction_tokens trims the model raw instruction at :38054. Syntax materialization feeds Field::parsed at :15950. Thus physical input containing surrounding spaces and modeled raw PAGE are distinct existing operands. Both remain retained in their appropriate source/model roles.

The surgical simple writer explicitly emits field.instruction.raw into reconstructed instruction pieces at text.before.rs:31824. The ordered simple flag writer likewise emits that operand in its reconstructed header at :29051. instruction_for_write retains the unchanged normalized model operand at :33714. These source paths and the byte-identical Base policy derive the literal emitted PAGE without using the actual failed output as an oracle.

Only the two newly authored expected_open literals change at PROPOSED.diff:38 and :47. Physical padded input literals, original source offsets and retained attribute fragments are unchanged. Expected output offsets still derive mechanically from expected_open length. Complete output equality, control geometry, source fragments, held/opening/work and unchanged-input raw-copy assertions remain. This corrects an expectation for reconstruction, without granting normalization of an unchanged raw-copy route.

## Q1472 unused private adapter

The authenticated current Rust census contains only the private into_word_mapped_parts definition at text.before.rs:9252. The complete beforeimage contains that identifier once. Removing exactly this forwarding adapter leaves substantive into_produced_word_parts and all actual calls/Results intact. No public API, suppression, dummy consumer or product policy is added. Exact reconstruction confirms the entire non-test implementation is otherwise unchanged.

## Actual and pending qualification

The retained ten-body first wave has seven actual passes and three actual first-assertion failures, with completed successful catalogues and no unresolved child. BODY5's route premise and BODY6/BODY9's padded expected headers are ordinary regression failures, not deliberate OLD kills. This review supplies source causality and prospective correction only. No assertion later than those actual first failures is credited.

Affected source scope reaches0 defects,0 smells and0 nitpicks. Root may separately adopt/apply the exact candidate and grant fresh compilation, completed positive catalogues and the three affected bodies. Their actual results, full27, all2134, A1-A12, upper bridge, installed/local, working review and final riders remain pending. END.
