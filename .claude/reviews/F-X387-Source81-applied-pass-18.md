# F-X387, Source81 exact witness work oracle, pass 18

**Reviewed**: One existing test expression and its description in lower properties.rs, four added lines and two removed. Independent reviewer /root/f387_source81_review is different from author Source10.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Evidence and assessment

Read HANDOVER first, repository workflow and microscope instructions, governing Q2018, worker progress ACK/END and Source80 applied pass17. Confirmed work/f-x387-codex and F387 in-progress in both shared records. Canonical1097815 bytes,7799dd3645743b9835188311380f34b3c34b24689bcbd130505d2fbedfb97e6b matches the pre-write ACK.

Authenticated all32 packet members under58faad22723160f795d3519110e4b169f87e09ce8b53a5b76aaaf7a0b260731f. Independently applied both exact edits and their inverses in memory, recovering the entire before and after images. Current properties402323 bytes,8afb16e42759532f9f0e6a429048bf419a3674def0addf5ab9adb22aa8b92845 equals the final image. The semantic and formatted images are identical. Current7109 tracked inputs,355 source inputs, filesystem/index modes, config30 and HLD5 authenticate against the final maps. Only properties.rs changes between those tracked inventories. Native comparison remains the exact4119200-byte7016a667 image.

At crates/rdocx-oxml/src/properties.rs:8214, the expected capacity adds the actual Option prior/range witness and Option selected-root header sizes. These match the two fixed locals observed by production at properties.rs:2404. The minimal Text case reaches that observation even though its namespace-child frame is absent. Every previous expected term remains, and the exact equality at properties.rs:8217 still rejects omitted or duplicate storage accounting. No observed result is assigned back into the expectation.

The description names the additional real headers. No fixture, production, bound, vector-capacity, overflow, failed-prefix or other assertion changes. The complete two-edit recovery proves Source80 production and its directed test remain unchanged. Source80's separate clean applied pass17 retains its own scope. This pass does not reapprove that whole mechanism or establish current runtime success.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Limits and return

No correctness, contract, test-discrimination or structural issue was found in this bounded expectation update. No Cargo, formatter, test, target or source/progress operation ran. Only this review record was written. The complete existing legacy-ownership/work unit, new lower unit and unchanged Native regression still require actual current-source qualification. LOCAL, composition and final gates remain pending. Review END.
