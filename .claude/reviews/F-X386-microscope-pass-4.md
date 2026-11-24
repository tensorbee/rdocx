# F-X386, affected microscope, pass 4

**Reviewed**: Q836 two Q834 current-model XML observations only.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Authenticated all5 ordinary packet members against manifest `74c97352b44c360ad39cfdf4383264541e10e23d422e8b9a0a756122b9132477`. Independently reconstructed both exact read substitutions inside the Q834 body, matching each intermediate whole-file hash and the complete inverse. Current comparison.rs matches fixed SHA256 `b1b1b3cd85c3f37a86a8828257690dd1eedd8736782201a14b4102df07ee68bc`. All other7 freeze2 files remain exact.

Both inspect_opaque and the generated-state loop now obtain main_part_with_body_spans bytes instead of the potentially unflushed package member. That existing provider calls serialized_main_part, whose contract is current writer bytes without claiming a flushed part (`crates/rdocx/src/document.rs:31550`, `:31674`). This is the appropriate current-model observation after comparison. The owned local byte buffer outlives its XML views and XmlTree. No source authority is fabricated, no writer/helper is changed globally, and no production code changes.

Every expanded state/MC/QName predicate, exact opaque assertion, pending serialization, from_bytes/reopened and resolved model/destination check remains byte-identical. This corrects observation freshness without weakening the generated-marker requirement or substituting model text for XML source. Unchanged prior source-review conclusions and other-body outcomes retain their actual applicability.

Root reports the preceding actual CHECK/build0 and24 Native PASS, with only Q834 failing its stale package observation. That failure remains retained. Corrected CHECK and the Q834 body are running separately and receive no inferred pass here. Prior CLI mixed3 modes and installed mixed3 modes per interpreter remain separate completed results under unchanged product. Mutants/scoped and every final gate remain pending at their own boundary.

No source edits, Cargo/test/runtime, controller/process or held-tree access occurred. This affected pass ends here.
