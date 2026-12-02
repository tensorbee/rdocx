# F-X358, Source9 actual decoder fixture, pass9

**Reviewed**: Two changed test lines in existing lower text.rs. Root reviewer differs from Retire author. Read HANDOVER, whole diff, actual failed runtime frontier, shared Ruby decoder and substantive attribute/toggle helpers.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Evidence and assessment

Authenticated all15 members under manifest7633720f59a4b01d15f689faf48b8df58a5e87afc9efe0a3d53b75b0f076884d. Recorded text2998263B0ef0ccb1 and progress33036Bc92ca85b preserve every production byte, all other tests and the complete two-line inverse. All7806 other tracked paths and354 crate inputs remain unchanged under the recorded index/filesystem/configuration/HLD guards.

The test at `crates/rdocx-oxml/src/text.rs:72903` now supplies one non-UTF8 byte in the actual ordinary value attribute while retaining ASCII structural names and valid Empty event framing. The real shared decoder reaches get_word_val_attr at `crates/rdocx-oxml/src/properties.rs:620` and actual attribute_text's UTF8 conversion at:638. The previous unknown reference is deliberately retained as raw text at:640-643 and the existing toggle parser at:701 is permissive, so it was not an actual decoder error. Product tolerance remains unchanged.

The same actual decoder call establishes the expected error from the same input bytes. The subsequent raw property carrier, real checked installer error comparison, atomicity, actual locked Field earlier error and unchanged-state assertions remain exact. This corrects the initial fixture premise without manufacturing an error hook, changing the decoder or weakening later assertions. Namespace-prefix selection need not decode this ordinary value and remains the same path.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Remaining qualification

Fresh lower LIB compilation and the complete affected decoder/install/lock body remain required. Thirteen Source8 PASS bodies retain their actual source epoch and do not need replay for this test-only correction. The failed initial premise and unvisited later tails remain historical until actual requalification. Whole G1/Native/Layout/REF/evaluator/LOCAL/provider/final obligations remain pending. Only this review was written. Review END.
