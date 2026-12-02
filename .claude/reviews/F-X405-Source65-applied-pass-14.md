# F-X405, Source65 ordinary fixture corrections, applied pass 14

**Reviewed**: The two changed existing test bodies in Native field.rs and document.rs, necessary scoped formatting, complete outside-function preservation and mandatory unchanged priority partner. Reviewer /root/f387_source81_review is independent of author Source19.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Authenticated scope

Read HANDOVER first, governing adopted Q2035/Q2036/Q2042 and contract pass2, complete two test bodies and actual constructor/collector/writer types. F405 remains in-progress in both records. Governing canonical1787518 bytes,1af3902bf82441e2e3188bf57a62903ab1b42645be96d4263b99cd45e34b9288 matches the pre-source ACK.

Authenticated all49 packet members under6c168ec9c85412ad703c70796652d738b2aaa4c70f95456372bab59805b996a9. Independently replayed all twelve semantic/format/full forward/inverse equations across both files in memory. Every complete expected image recovered. Current Field1966100 bytes,ab274ac5833126f25664f668ff6f5117948cc90de7b0a7276f4447f5cebc159a and Document5848005 bytes,e31eb2fa64237bafe445dcc0b7a7f9a4391126a0372db6ba298cdd58e9f22024 match their final images. Complete prefix/suffix outside each changed function is byte exact. Current7563 tracked inputs,355 source inputs, index/filesystem modes, config30, HLD5 and identity records authenticate. Other tests and all production are unchanged.

## Defects

### D1, the new text-shape guard compares CT_Text directly with a string

`crates/rdocx/src/field.rs:33159`
`crates/rdocx-oxml/src/text.rs:9936`
`crates/rdocx-oxml/src/text.rs:2147`

The new matches guard binds text from RunContent::Text and evaluates text == "original body". The actual variant contains CT_Text, so the slice-pattern binding is a borrowed CT_Text. That struct owns a String text member and preserve_space. Its derived PartialEq compares CT_Text with itself. There is no PartialEq string implementation or Deref to str for this type. Consequently this new prerequisite assertion is not type-correct and blocks compilation of the test binary.

Compare the existing text.text String with the same literal, retaining the complete one-element Text shape and every other input assertion. Do not add a comparison trait, wrapper, new API or fixture change. This is a source-established compile-blocking test defect, not an observed compiler result. No Cargo ran during this review.

## R2 input and output discrimination

Apart from D1, the parsed fixture and preconditions implement the reviewed contract. The original stored XML changes from290 to341 bytes through the actual used namespaced attribute. The test requires the sole retained paragraph root-record tuple at usize::MAX, confirms CT_P::raw_is_root_attributes and its exact73-byte spelling. The actual parser at lower text.rs23501 installs that sentinel record, and the collector counts its actual raw length. Run raw/position/drawing/property slots are empty, text shape is asserted, and removing only the retained record recovers the entire old held model. Selected related slots, glossary, comments, notes, document/body/background input and the exact28-byte namespace pair are constrained before the equation.

Only after those prerequisites does field.rs33178 derive B442, K124 allowance54808 and1713 actual32-byte declarations requiring54816. No observed successful threshold or output input is used. The existing acquisition formula at lower document.rs6478 agrees. These are prospective assertions whose execution remains required, not a claim that parsing or the equation has passed.

Both independent output families remain healthy under their actual existing scopes. The namespace-free rich combined contrast, separately labeled flat/rich charged refusals and charged owner custody remain. The whole previous low-record section/body/final-sectPr/NextPage, empty-error and original-held-custody suffix is byte exact. No part-root declaration is falsely charged per paragraph, and no high-count flat combined success is invented.

## R6 zero-work and priority coverage

The corrected body constrains the original model/storage to genuine zero input before acquisition. Both Footnote and Endnote must publish exact ordinary empty-note bytes through the same healthy parent, retain healthy status and finish successfully. The existing direct fixed-root declarations and absence of dynamic w14 work justify that boundary.

The separate fresh zero parent is first healthy, then genuinely refused by an actual header declaration attempt. Each missing-note call must refuse without part installation, retain original stored package bytes and preserve the actual Footnote name-assignment frontier. The Endnote name behavior, later healthy-real-host branch and final original model/package custody remain explicit. No fake debit, reset or new output policy appears.

The exact existing priority partner at document.rs114045 is unchanged and listed as the third mandatory whole runtime selector alongside both corrected bodies. Its actual same-refused-parent invalid-kind error, existing-part no-output return, sticky refusal and missing-part/name frontier close the prior contract finding when actually qualified. Neither its source nor its unchanged status is claimed as a current pass.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Limits and return

No additional contract, arithmetic, retained-attribute, ordering, custody or structural issue was found in this bounded increment. Only this review record was written. No source, progress, formatter, compiler, runtime, target, deliberate production alteration, sensitivity experiment, process probe or held-worktree operation occurred. Test-only remediation, independent reassessment and actual three-body qualification remain due. The nine earlier passes retain their source scope. No LOCAL, provider, Q2016 implementation or final acceptance follows. Review END.
