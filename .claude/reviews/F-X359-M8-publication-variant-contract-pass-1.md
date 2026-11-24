# F-X359 M8 publication variation contract review, pass 1

## Counts and disposition

Defects: 0. Smells: 0. Nitpicks: 0.

The proposed temporary ordinary publication variation has a concrete reachable seam and a discriminating completed-save marker assertion. Accept it as a bounded preparation direction only. No patch/source lease or execution result is granted. Stronger saved-target/external-byte observations before the failure remain separate unselected work. No geometry-neutral or Source/resource claim follows.

Reviewed the complete markdown_field_fix-authored `.claude/scratch/F-X359-ordinary-recovery-20261120/M8-PUBLICATION-VARIATION-PROPOSAL.md`, SHA256 `ba63b7e8ca5fced30869d8061c4d8807eab836a91f42c098e4b58ceab7564ca0`. Used immutable `.claude/scratch/F-X359-ordinary-remaining-variants-repin-20261120/base/field.rs`, authenticated `9fbc718003ae9ffa41e0a89e0279a30802be030b6a2b84d88445f362defe00c0`, and its base/regression_test.rs, authenticated `7105240d3b3eae807c18fdb9fdaa8b166845426dc86f3828d848d488e616946b`. Source references below resolve to those frozen files.

## Publisher, marker selection and coordinates

Selected retained pairs become bookmark_by_paragraph entries with insert=false and remain in the map passed to insert_toc_bookmarks_xml. That call is unconditional with respect to bookmark_count. Inside the helper, insert=true filters insertion work rather than the caller's map. Paragraph/map validation and the actual xml.to_vec still occur on retained-only reuse. Thus the proposed caller-side seam has both the complete selected map and its actual returned provisional byte image. See frozen `field.rs:3792`, `:3839`, `:3914`, `:14495`, `:14509`, `:14560`.

Scanning that returned image avoids applying original-coordinate deletions after possible insertions/repairs. toc_fragment_physical_scan provides namespace-qualified Word bookmark events, Word-qualified decoded IDs/names, paragraph indices and actual displaced physical spans. The explicit Empty-suffix tests exclude expanded marker wrappers. Matching both events, paragraph and physical order selects complete Empty-tag pairs. Sorted reverse deletion leaves earlier coordinates usable and does not select text or hyperlink event ranges. Every ID in the selected map is protected, irrespective of name or insert flag. See frozen `field.rs:13878`, `:13882`, `:13901`, `:14095` and the proposal at `:20` through `:50`.

Later TOC replacement rederives provisional spans, and actual selected map entries still supply generated targets/placeholders. The extra scan remains real work with its own possible errors. The proposal correctly does not suppress those failures or claim geometry neutrality. See frozen `field.rs:3928`, `:3979`, `:14810` and the proposal at `:52`, `:60`, `:68`.

## First actual history row and intended assertion

The existing normal selector starts w/plain/live/descending. Its literal nested marker order is IDs8,7,6,5,1 around Omega, with the selected first retained name _Toc8 and separate external hyperlinks to every name. Both ends of all five pairs are Empty tags. The proposed branch protects8 and can remove the four other pairs without changing the fixture or marker provenance after capture. This establishes source applicability, not an observed outcome. See frozen `regression_test.rs:425260`, `:425263`, `:425264`, `:425266`.

The row calls public rebuild, asserts entry_count1/bookmark_count0 and then document_xml. That helper performs actual to_bytes, opens the package and extracts document.xml before the row compares the complete marker vector. The proposed kill therefore targets completed public rebuild plus actual save followed by the original missing-marker assertion. It is not a private selector failure or an extra synthetic save. See frozen `regression_test.rs:19463`, `:425267`, `:425268`.

The current page path obtains TargetPage values and looks up each generated placeholder's selected bookmark. External hyperlink anchors alone do not add one lookup per deleted name. Keeping selected8 makes the proposed route plausible, but successful parse/reopen/layout/substitution/admission/commit/save still requires actual execution. Any earlier refusal is the actual boundary, not this intended completed-output kill. See frozen `field.rs:4035`, `:4049`, `:4078`, `:4087`, `:15906` and the proposal at `:62`, `:78`.

## Copy, errors and evidence limits

Deletion operates on the existing owned provisional Vec before set_part. The range Vec stores metadata, not another whole output clone or Source map. Existing downstream copying, parsing, layout and staged commit remain substantive. No new ScopedWordSource, registry, captured-input registration, map transport or allowance is authorized. Exact later patch/inverse preparation must retain these boundaries. See frozen `field.rs:14560`, `:3924` and the proposal at `:66`, `:68`, `:70`.

On the intended first-row marker failure, its later saved signature, public bookmark values, external-anchor assertions and stable/reopen helper are unvisited. The body catches each row's panic and can continue later rows before its final aggregate failure. That does not make the failed row's later assertions reached, and no later-row result is inferred here. Source-level range protection is distinct from positively observing final saved target/external bytes. See frozen `regression_test.rs:425262`, `:425268`, `:425269`, `:425270` and the proposal at `:74`, `:76`.

A stronger before-failure companion or retained first-save artifact would require explicit selection. No such test/artifact is prepared here. Current baseline qualification, exact source-only hunk/inverse review, compiler/discovery, first actual body result and full restoration remain future phases. Full feature and final gates remain open.

Only this fresh report was written. No source/test/patch change, compiler, discovery or runtime action occurred. Review ended without remediation.
