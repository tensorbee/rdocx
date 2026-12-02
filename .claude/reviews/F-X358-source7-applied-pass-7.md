# F358, Source7 affected repair, pass7

**Reviewed**: Source6 to Source7 in two existing lower files. The semantic preformat diff adds221 and removes111 lines. Separate formatting adds993 and removes233 lines, including earlier unformatted Source6 code. Independent reviewer differs from the author.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Q1968's specific raw-cardinality mechanism is repaired in source, but actual compilation fails at two unmigrated existing consumers. No runtime qualification follows.

## Identity and evidence

Read HANDOVER first. Authenticated all46 final packet members under manifest86fa2d40b89df64b2c813ccc2232dbb8090ce87ce7b181436dd6b9cc933a5ece and the nested nine-member semantic epoch6d6ce96b6c8d0a625f49a8e72f19c8c663689badabb888d25aa70895e426329a. Actual final text2998254B SHA8c04b89695bfafd2ab2305fc7beb839d9e43bbb96e565b8f5524b0037c46b421 and ruby94986B SHAc632a8dea775166aab7639370fe65c4e9d73ac6b1f42ead0b29bdaeabde86acb match the reviewed images.

Independently verified current7807/355 bytes, index/filesystem modes, config29/HLD5, work/f-x358-codex/Base11b, canonical1545633B0d9 and progress29447Be0154971. Applied the sealed format inverse in memory to recover both complete preformat images, then the semantic inverse to recover both complete Source6 images. The full final inverse independently reaches those same beforeimages. Only the two selected files differ. Formatter START/END records retain actual pinned Rust1.97.1 child38221, exit0, empty streams and postguards. A separate optional textual token comparison was interrupted by this reviewer before completion, with no source write or claimed result. No compiler or formatter was run by this reviewer.

During the audit Root supplied the separate actual CHECK failure. Read its complete raw stderr, END and actual author-owned wait receipt. Execution manifest2600B SHA13147826a325d9fd5770facb996e28a6095ba4898d8cb67e1db79b67e2199d68 remains separate from source material. Its actual author personally waited15200/chunk7b9084/exit101, with one child ended and all four guards exact. Raw stderr4841B SHAf71bfe9aecc705f2b566a7a770007d152595d3ded38a6c64357beaed37aa532f reports the two distinct E0308 sites below, each emitted for lib and lib-test. These are compile errors, not semantic RED or executed tests.

## Defects

### D1, Q1970, captured property replay returns the new pair as the old inner Result

`crates/rdocx-oxml/src/document.rs:5376`, `crates/rdocx-oxml/src/ruby.rs:510`.

RubyPropertyChild::read now returns independent occupancy plus its original Result. The existing ruby_property_after_capture still promises Result<Result<RubyPropertyChild>> but wraps the entire new pair in Ok. The actual CHECK reports E0308 at5376. This caller belongs to the old completed-child capture/read error chronology, rather than the new occupancy consumer.

Select only the pair's existing Result member at this call, preserving the outer reader/context Result and inner constructor Result separately. Do not question-mark the inner Result into the outer one, reconstruct a decoder, expose the new occupancy through this old API or change its call/error order. Existing substantive capture and constructor-failure paths must compile unchanged after that migration.

### D2, Q1971, Empty-property qualification passes the new pair into a Result-only recorder

`crates/rdocx-oxml/src/document.rs:5795`, `crates/rdocx-oxml/src/document.rs:5797`, `crates/rdocx-oxml/src/document.rs:4045`.

The actual Empty-child branch still passes the complete new read return into record_ruby_property, whose argument remains Result<RubyPropertyChild>. The actual CHECK reports E0308 at5797. This is a second actual caller migration, not four independent failures from repeated lib/lib-test diagnostics.

Pass only the original Result member into the existing recorder. Keep namespace aliases, Empty-versus-Started chronology, deferred property capture and all existing negative constructor facts unchanged. Occupancy belongs to the new preinstall summary, not this original admission API. Require a separate actual successor CHECK before claiming compilation.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q1968 repair assessed

At ruby.rs327, check_current_raw_properties carries one summary through every actual raw fragment and calls the shared walker without a namespace budget or generated input. Required modeled values retain their existing range/language checks. Independent required-name occupancy and combined raw-plus-modeled dirty cardinality are checked before installation. The lexical unchanged imported branch remains separate at ruby.rs752, without a new Source claim.

At ruby.rs510, the substantive existing decoder now returns required occupancy from the same qualified branch while retaining its original value Result. Missing/invalid required values can remain Raw while still occupying a required slot. Dirty uses the same parse_word_toggle. The ordinary read_child consumes only the original Result at ruby.rs315. The two additional admission consumers above were found by the complete lower source call census and remain the only unmigrated call sites.

At text.rs41715, the shared direct-root walk consumes complete Started roots and continues through every later root. Real root-local declarations override the canonical raw-vector aliases. Opaque descendants do not enter the direct-property summary. New semantic/context errors stay in the summary while reached outer root/namespace errors retain their Result boundary. The existing retained_binding_plan at text.rs41867 keeps source/default augmentation, escaped lengths and initial budget check before the same walker with semantic output None. Existing namespace-use, declaration-growth and insertion planning remain in their original order. No synthetic reserve, second semantic decoder, new public API or source-input authority was added.

The new test families at text.rs72809,72858 and72902 exercise both checked installers for modeled/raw dirty, multiple raw dirty, later required roots including missing value, malformed trailing/Started content, foreign and locally shadowed names, opaque descendants, actual local Word aliases/default bindings, original decoder error text and lock priority. They assert model preservation on refusal. These are substantive source-level discriminators, currently unrun because compilation failed. No further defect is established in the bounded semantic repair.

Source6's other reviewed mechanisms retain their historical assessment, with formatting separated from the semantic repair. Native contextual completion/carriers/lifecycle/REF, Layout providers, evaluator/SEQ/comparator, public clients, HLD, real resources, full microscope, provider LOCAL and final acceptance remain explicit later work. No duplicate finding is manufactured from that acknowledged scope.

Only this review report was written. No source, progress, plan, formatting, compiler, runtime, target or process probe was changed or run. Review END.
