# F-X354 residual contract source, pass 3

## Verdict and independent scope

Defects: 1. Smells: 0. Nitpicks: 0.

The new G2 observer compares all note types against an expected vector containing only normal notes. Both actual public creation paths can add the missing separator/continuation notes in this exact fixture. The proposed after-create assertion therefore rejects healthy existing behavior. This is a source-level test defect, not an observed compiler or test result.

I authored none of F354's source, helper, metadata or this extension. Root authored the source and is recused. I read proposal3 HANDOVER first, complete fragments, full before/after and both directional pairs, preserved clean source2 report and predecessor, actual Source/note/property/public-creation APIs, current contract/progress and audit rules. Only this assigned report was written. No candidate parsing, compiler/import/function/body/helper/application/actor/grant, Source/Target, process inspection, shared/status/Git or cleanup operation occurred.

P denotes `/private/tmp/s961-f354-residual-contract-source-proposal3`. A denotes `/private/tmp/s961-f354-residual-contract-author3`. C denotes P/NATIVE-PROPOSED.rs.txt.

## Defects

### D1, all-type observed vector omits legitimate generated special notes from its expectation

`/private/tmp/s961-f354-residual-contract-source-proposal3/NATIVE-PROPOSED.rs.txt:109053`

`/private/tmp/s961-f354-residual-contract-source-proposal3/NATIVE-PROPOSED.rs.txt:109077`

The closure maps every actual source_notes result to id/type without filtering. The independently constructed initial fixture at C:109019 contains only the seed normal note and retained normal91, plus normal92 for append. Its expected_notes is correspondingly normal-only. After the real next public addition, line109077 appends only its returned Normal entry and line109078 compares that vector against all observed note types.

The unchanged public Footnote path calls missing_note_specials at C:41439 and extends the actual note stream before appending the new normal. The unchanged Endnote path calls the same helper at C:41590 and appends its serialized special fragments before the new normal. That helper explicitly creates absent id-1 Separator and id0 ContinuationSeparator at C:18180. Neither special is present or occupied in this normal-only fixture. The actual source factory returns those entries too, so the all-type vector gains three entries, while the expectation gains only one. Both families and both append/replacement routes encounter the mismatch once preceding lifecycle premises succeed. Final reopen's identical comparison would retain the same incorrect expectation.

Align the observer domain with the expressly selected normal-note G2 contract, for example by explicitly selecting actual NoteType::Normal entries before collecting the ordered id/type facts. Alternatively, an intentionally all-type observation must independently expect the legitimate generated special entries and their actual order. Preserve the separate missing-special/continuation public fixtures and their full expected behavior. Do not change product creation, suppress special notes or relabel a future failure semantic RED. Root owns registration and the separately preserved repair. No fix belongs to this audit.

## Whole source authentication and preservation

P/MANIFEST matches e0cbe891c120a33fb3c23c4168b7a678f0d251b8ea86d39570dcffb0b16d902c. All seven regular payloads,9,394,441 bytes match exact membership and each recorded byte length, full mode, mtime and hash. A/MANIFEST matches fec6cb70b91ecf0d15cf682491c155febee6c1d13986321bb5eccda4cca527a1. Its eleven payloads,9,402,709 bytes likewise match. Original proposal2 is preserved whole with distinct file identities. CLEAN-SOURCE-PASS2 equals the actual canonical report3233f34c0cfadadaf876fe8dc2005905f138665d35268a687930a66de8e30589 and retains its narrower0D/0S/0N source scope.

The complete beforeimage remains4,676,046 bytes,4e804f2d86b1ea8e2865abe0b07ef4841c02a4e62c2b871bf542f86f1759de87. Current afterimage is4,685,422 bytes,4d4f0b27d73a9b553d15c5d54fcb534d800ec859f8e86a8aef7d925a4438b41f. Both complete original-to-current10234-byte directions independently regenerate exactly. Both complete source2-to-source3 extension3191-byte directions also regenerate exactly. No full Source or actor was exported or observed.

The entire beforeimage is recovered by removing the one exact destination-test fragment plus its joining newline and the one exact generic-continuation insertion. Both remain inside explicit cfg(test) boundaries. Destination fragment is byte-exact to clean source2. Relative to source2, only the generic observation closure, independent expected vector and before/after/final facts/properties assertions are added. Every production byte, prior assertion, fixture input, publisher, owner/reference/held/fresh check and destination scope remains unchanged. No public helper, module, visibility, product policy or quota changes.

## Actual API, ownership and eight-variant assessment

The existing generic fixture has two note families, append/replacement and ordinary/scoped publishing, eight concrete variants. Its original old/payload XML fixes independent normal-note order: seed id then retained91, then appended92 only in append mode. Replacement preserves the original selected slot. The new returned public id is appended to that independently built expectation, not inferred by reparsing the output under test. That pre-create expectation is appropriate for the initial normal-only stream. D1 is its mismatch with the observer after legitimate special-note creation.

The closure uses actual existing ScopedWordOperation::new, source and source_notes APIs. At `crates/rdocx-oxml/src/document.rs:6485`, source returns an owned ScopedWordSource, so the temporary empty binding map does not remain borrowed. At the actual source_notes entry:7728, the factory returns owned CT_Footnotes. Its ordered footnotes collection contains both normal and special types and accepts both Footnotes and Endnotes roots through the existing lower parser. The closure returns only owned i32/Copy NoteType tuples. It does not transport a reader or operation borrow across later Document mutation.

Document::note_properties at C:49848 returns the selected family's optional CT_NoteProperties reference. The new cloned snapshot owns its value before the public mutation. CT_NoteProperties supports Clone/PartialEq/Eq at the actual lower definition. Later reference-versus-owned-option comparisons are type-consistent. assert_eq borrows the expected vector, permitting its intended later reuse. No new borrow/API defect was found by inspection, and no compiler pass is claimed.

The actual save/reopen, exact held package bytes and producer owner lookup precede real public create_footnote/create_endnote. Existing distinct-ID, actual direct-body reference, new-note text, fresh lexical producer/retained bytes, held storage and second save/reopen checks remain. Actual note_story rejects duplicate matching normal IDs rather than converting an ambiguous note id into an arbitrary owner. Family-property snapshots cover the actual optional policy present in this finite fixture. They do not supply unseeded rich-policy combinations, special-note or unrelated lifetime qualification.

The unchanged destination test retains nine independent v/o binding combinations for each family, ordinary/scoped exact expected bytes, w/r-only closure removal, retained child/nested/foreign attributes, actual expanded-name resolution and decoded A&B text. The source2 resolver correction remains reader.resolver().resolve_attribute. Its borrowed resolved namespace is consumed within the attribute iteration, before the next mutable reader access. The current G2 extension neither repairs nor weakens any destination assertion.

## Zero categories and remaining limits

Smells: 0. Nitpicks: 0. No additional production-scope, API/borrow, ownership or unchanged destination-source defect was found. No missing runtime is manufactured into another finding. D1 must be separately repaired and reassessed before a meaningful current residual execution can be adopted.

This remains a private proof proposal. No source application, current compiler artifact, positive exact discovery, eight actual G2 outcomes, new destination bodies or finite actual adoption exists from this pass. Previous source2 cleanliness and earlier combined seven-body results remain valid only within their unchanged scopes. A later concrete runtime failure must retain its actual stage/result and cannot be hidden by an aggregate pass or changed expectation.

Whole contract, formal approval/claim/implementation/microscope/integration, wrapper5/adverse waits/read-copy/global/process/lifetime and provider/final risk union remain pending. Installed bindings/Word/schema/Source, unchanged49 baselines, hostedCI/three-hostSemVer/resources/fullverify/sprintreview/close remain unqualified. No shared status, actor authority or final acceptance follows.

END with1 defect,0 smells,0 nitpicks. Return the sole source-review writer lease to Root. No remediation, application, execution or confirmation pass follows.
