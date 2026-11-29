# F-X378 Q1338 Source8 qualification, pass 1

**Reviewed**: one qualified type path in the existing new leaf test, document.rs63585. Full Source7 before-imagec6cd2f10 and Source8 after-image46a21bbb, forward/inverse diffs, source/configuration guards and actual failed Source7 stage were inspected.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this affected preflight. No compilation, strict or functional GREEN is inferred.

## Independence and custody

F359 authored this correction. I did not author it. My previous combined Source7 preflight4ae7bbed missed this module-path error. Its historical static identity is preserved. The actual Source7 E0433 supersedes that type plausibility and is not relabeled Source8 qualification.

Read HANDOVER first. Authenticated all8 payloads under manifestc205f03485455793fc50b4a5afb383509b576e64bf572965e6f32c15e0e4d0c0 and handover12809155249141caccb6ee3d97f3eee21dd54f2fd66918ce3028d14b1060314b. Exact comparison proves Source8 differs only by comments to comments_extended in this one CT_CommentsEx path. Reversing that exact occurrence restores the entire Source7 document. The change is9 bytes, with no formatting or surrounding expression change.

Authenticated the live355-source and17-configuration records against the applied Source7 snapshot. Only document.rs changes. The other354 sources, including field7a489a2e and Python, remain exact. No fixture, expected value, production code, other test, Source operation, counter or predicate changed.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Concrete type and unchanged meaning

At `.claude/scratch/F-X378-Q1338-source8-20261129/document.rs.after:63585`, the expression now calls rdocx_oxml::comments_extended::CT_CommentsEx::from_xml on the same actual commentsExtended.xml part. `crates/rdocx-oxml/src/lib.rs:8` publicly exposes that module. Its actual CT_CommentsEx definition at `crates/rdocx-oxml/src/comments_extended.rs:27` owns comments, whose CT_CommentEx values expose para_id and para_id_parent at `:18`. The existing from_xml method at `:41` takes the same byte slice and returns the same Result-shaped typed model expected by the unchanged assertion.

This selects the real extended-thread model, not the similarly named ordinary CT_Comments suggested in the compiler diagnostic. The unchanged test still locates the copied reply paragraph entry and requires its parent to equal the independently copied root paragraph. Existing Native callers already use this correct module, including the frozen Source7 caller at `.claude/scratch/F-X378-source7-combined-proposal1-20261129/document.rs.PROPOSED.rs:61833`. No new API, import convention, parser, graph inference or weaker expectation is needed.

## Actual failure and remaining gates

Authenticated the four preserved stage records identified by CHECKS. Source7 format exit0 and strict exit101 remain in `.claude/scratch/F-X378-source7-scoped-lint4-20261129/1-END.json` and `2-END.json`. Actual `2.stderr:2` reports E0433 for the old comments::CT_CommentsEx path at document.rs63585. Source7 did not earn a usable new Native qualification or a semantic result from that failure.

The one-path correction is source-coherent. Fresh Source8 strict compilation, artifact-bound positive catalogues and actual Native bodies remain pending. No controller, target, Cargo, runtime, worker, plan, progress or status action was performed in this review. Source6 survivors retain zero kill credit. All original32, strict uncoupled, work/leaf/prefix/opaque tests, separately granted sensitivities/restoration, cumulative working microscope, integration and final riders retain their actual source identities and obligations.

Only this review file was written. END.
