# F-X354 baseline fixture source review, pass 1

Review ended. Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and authenticated input

This independent pass assesses only the initial public baseline fixtures. It does not approve a complete F-X354 implementation or discharge the remaining A1 to A9 and R1 to R4 contract. No source, test or shared delivery state was modified. No compiler, test, saved helper or historical executable was run.

The reviewed worker is `work/f-x354-codex`, based on `5de043a37eb3698dec4f26c8913ff60c92bff39e`. The immutable packet is worker `.claude/scratch/F-X354-baseline-source1`, with manifest SHA-256 `e803cb146f7f9c43099176a7b62ed0f1cf732c0d4eb2d3eccc922ca602244899`. All seven ordinary members were authenticated against their declared sizes and hashes. The packet contains source, diffs and descriptive data, with no executable member to inspect or run.

The before snapshot is byte-identical to Base's existing `crates/rdocx/tests/regression_test.rs`. The fixed snapshot equals that before snapshot plus the exact 7480-byte, 130-line `INSERTION.rs`, producing SHA-256 `cf070754990161fc738a1711f25172fbbb555c990c4c68ac6fad343d272a32d8`. The three unchanged production source pins were independently confirmed: Native document `cb4feadb06f1b42bf8931a66cdbe9ea0d0c47f4fef011a4b125afa5f7a278b02`, Native field `16e7d072a36dd181e1843bf1e2cd8ec177b6af5a866f693482a3f3e3901cad1c`, and lower document `3863ab1f80ca34ac3a19b16a9f03ccac8cb0c6c3bfd6b80b2f95ea8e1e955235`. The worker status contains only the regression source modification.

The sole approved plan, its current A/R rows, public compatibility boundary and HLD04 note ownership and staged-publication contract govern this assessment. Historical private observations supply no fresh baseline runtime credit.

## Public fixture and admission assessment

`INSERTION.rs:3` creates a genuine public document and body paragraph. Its family branch invokes the real public `create_footnote` or `create_endnote`, resolves the corresponding actual public story and takes the story's part name. These match the current Native APIs at `crates/rdocx/src/document.rs:41218`, `:41327`, `:41657` and `:41662`. There is no fabricated root carrier, private model injection or claimed public scoped Endnote route.

`INSERTION.rs:24` supplies a concrete retained producer item with VML image content, a relationship-qualified image ID, a foreign attribute with quoted entity spelling and an opaque descendant that locally shadows `r`. The actual note-part root explicitly binds canonical Word and relationship prefixes plus VML and Office prefixes. Real separator and continuation records precede the normal item. The image relationship belongs to the actual note part, its relative target resolves to the installed `/word/media/fx354.png`, and the content type and marked PNG bytes are installed before ZIP writing. The existing `f_x204_picture_fixture` supplies the ordinary one-pixel PNG and its calculated marker CRC at `crates/rdocx/tests/regression_test.rs:3336`.

`INSERTION.rs:38` requires the complete edited package to pass public `Document::from_bytes` admission before returning the fixture. This is a legitimate source arrangement for observing retained VML and opaque producer preservation. Successful admission is still an actual runtime obligation, not established by this source assessment.

## Assertions and intended failure frontier

The two independently named tests at `INSERTION.rs:77` and `:102` exercise ordinary public Footnote and Endnote consumers separately. The Footnote mutation uses current `add_footnote` at Native `document.rs:41146`. The Endnote mutation uses the current direct-body public route, whose actual final staged reopen is visible at Native `document.rs:41430`. A Footnote result cannot stand for execution of the Endnote body.

Before checking generated closure, both bodies save the actual current document, open its real OPC package, assert the complete retained producer element occurs byte-for-byte, compare the retained image payload, and publicly reopen the result. Footnotes compare current and reopened normal-note lists and retain a separate held document. Endnotes compare current and reopened newly authored story text and independently retain the original held story text. These checks precede the targeted declaration assertion. They are finite fixture observations and do not prove the complete reference, relationship, settings or held/current contract matrix.

`INSERTION.rs:42` reads resolved names from the actual saved note part. It selects a direct child with the expected expanded Word name and exact generated ID, rejects local `xmlns:w` and `xmlns:r` on that generated owner, and requires exactly one selected owner. Literal canonical `w:id` is appropriate to these specific generated fixtures. The documented nonempty owner assumption is satisfied by these initial authored note wrappers. This helper supplies no alias, Empty-owner or general parser claim.

Both bodies author zero, one and two additions across save/reopen iterations. On the intended unchanged baseline, the first generated-owner declaration failure at the one-addition iteration terminates that body. The later many-addition and next-addition assertions are therefore authored source coverage, not baseline runtime coverage unless execution actually reaches them. A compile, package-admission, producer-preservation, image or text failure before the intended declaration assertion would be unqualified for the requested semantic RED.

## Disposition and remaining boundary

The initial source fixtures are suitable for their bounded public baseline attempt. At review end, compilation, discovery, admission, prerequisite assertions and the intended duplication failure remain UNRUN in this review. The separately owned ongoing baseline check is not inferred or polled here.

The remaining implementation, exact expected byte delta, full destination namespace and root matrix, scoped Source roles/maps/copy/refusal observations, custom and special replacements, generic exclusions, reference and package invariants, mutation/restoration evidence, HLD update and normal verification remain pending under the sole plan. The initial fixture does not replace those obligations. This report grants no runtime execution, LOCAL completion, integration or final acceptance.
