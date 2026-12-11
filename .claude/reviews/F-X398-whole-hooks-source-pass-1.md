# F-X398, Whole hooks affected source, pass1

**Reviewed**: immutable source packet e25e97ef5177a278ccaaa25ff1c9143cb1ecba6c5328d8d6c4350f845df517fd, all12 ordinary members authenticated, including the complete1309-line forward diff across comparison.rs and HLD04/HLD12. Fixed comparison SHA a498e018901758b8052c1d419ca41bc6bffa052049ee62c9749a2133314f65f2. Native revision e38a9f33 is unchanged in this stage. All comparison line citations below refer to that frozen worker image, retained as fixed-comparison.rs in the packet.

**Verdict**:2 defects,0 smells,0 nitpicks. Both defects are the compiler issues already registered by INT as Q968 and Q969. No new finding ID is requested. No additional semantic defect was established in the assessed hook/restoration scope. This is an affected source assessment, not full-feature microscope, approval or completion.

## Defects

### D1, receiving namespace slice does not match the finalizer parameter, Q968

`crates/rdocx/src/comparison.rs:12930`
`crates/rdocx/src/comparison.rs:20028`

The body builder's source_bindings is a borrowed namespace slice, established at:12472. It is passed directly to finalize_whole_entries, whose destination parameter is &NamespaceBindings, with NamespaceBindings defined as Vec at:29. This is not an implicit slice-to-Vec conversion. The frozen implementation cannot compile at this call. Preserve the actual receiving frame while making the private operand types coherent. No namespace seeding, changed side, reconstructed main receiver or output-policy change follows from the type correction. INT has already adopted this source/actual-CHECK finding under Q968.

### D2, the new comparison scanners call a sibling module's private method, Q969

`crates/rdocx/src/comparison.rs:19460`
`crates/rdocx/src/comparison.rs:19907`
`crates/rdocx/src/revision.rs:2536`

whole_physical_run_spans and restore_whole_hyperlink_envelopes invoke XmlTree::direct_word_child from comparison.rs. The actual method is private to revision.rs, so neither sibling-module call is callable. This prevents compilation before any requested body executes. Repair the bounded checked child selection using the approved existing Native tree operands, retaining uniqueness and actual expanded Word qualification. Do not infer an available public accessor or broaden a lower/public API. INT has already registered the two sites together as Q969.

## Smells

None found in the affected scope.

## Nitpicks

None found.

## Assessed source correspondence

- Eligibility comes from the actual original/edited unmatched carried entry, with moved body entries excluded at comparison.rs:12570. Cell membership is returned beside the unchanged alignment at:20720/:20814 and consumed at:20924. Block-control selection uses its actual carried sets at:21520. The borrowed paragraph reference and deleted side follow that branch, rather than the combined frame's final input_role value. ordinary_whole_owner at:19856 excludes actual result-origin/unproved/result-path owners. These changes do not create new terminal eligibility or tag matched/moved/un-carried entries by equal values.
- Capture at:19585 requires a unique actual paragraph key and takes its raw/parent pair and closed paragraph from that SAME frame. Checked initial opening growth requires unchanged descendant bytes. Source and staged direct roots are interpreted under actual respective frames. The staged w binding at:19623 corresponds to the real explicit wrapper constructed by tracked_paragraph_children at revision.rs:1263, not an inferred source binding. No legacy convention scanner is repurposed as source authority.
- whole_run_groups at:19489 consumes the original typed run vector and its real field fragment/replacement coverage. It groups logical continuations while consuming each source/staged physical member once, and rejects unmatched coverage. capture binds each descriptor's actual direct-root order and physical partitions, with nonempty membership and checked ranges. This is not same-text/header selection. Required shared/split/zero successful schedules still need actual qualification. No universal group correctness is inferred from this inspection.
- final_paragraph at:15223 and deleted/inserted publishers at:19352/:19390 capture the actual once-produced paragraph children before wrapping. The unchanged Native optional receipt records direct-root input/output events, then finish at:19700 checks exact staged ranges, order, bounds and copied shell before installing its child bytes/ranges. Stage assignment follows successful output generation. Moved and nonselected routes retain None. No metadata borrow crosses revision allocation and no partial receipt is exposed on the error path.
- The finalizer at:20024 requires zero selected in-entry leaf records, reobtains the unique live source root, and updates its owned output slot only after the helper succeeds. restore at:19869 validates the same actual owner/descriptor count and unique physical members. Its qualified p/pPr boundary scan requires the exact stored tracked-child tail after prior property/mark mutations. Receipt offsets are rebased from that actual final child start, without a post-tracking modeled-run scan or find-by-content.
- validate_whole_root_attributes at:19805 compares known id/anchor/tooltip/docLocation presence and values to the actual descriptor in both source/current roots, while unknown attributes preserve lexical QName, namespace, value and order. Source opening/closing bytes are copied around CURRENT children only. Current direct children are compared under their actual generated scope and retained-source scope, closed only where needed, and their remaining bytes stay exact. Retained root/token facts are independently compared under the actual proposed paragraph frame. No relationship remap is guessed from a matching value.
- The existing bounded analyzer at:3602 and closure at:3797 use actual frame stacks, lexical/expanded duplicate checks, URI-qualified MC/XSI token rules, local shadows and empty-default obligations. Meaning comparisons discard only external-origin bookkeeping. The actual closure emitter is used as an insertion producer followed by same-parent rereading and unchanged non-opening-byte checks. Unknown opaque values do not acquire QName interpretation. This preserves the approved Q958 proof structure, without claiming the pending namespace matrix or literal guard has passed.
- Body finalizes before interleaving at:12926, cell before rendered concatenation at:21088, and control before child shifts at:21681. Control receipts now retain actual content-slot indices and compute prefixes from FINAL slot lengths at:21705, including earlier whitespace entries, then keep the existing enclosing-root shift. Selected zero-leaf checks retain unrelated observations rather than discarding them. Existing alignment callers project their old alignment result in tests instead of changing their expected predicates.
- The HLD04 and HLD12 additions describe this private ledger/receipt/local-closure and final-slot policy without promising a new public API or changing Source authority. They retain literal guard, authored/opaque custody and final native/schema/oracle obligations. No extra shipping file/module or speculative framework is introduced.

## Evidence limits and remaining work

INT reports the new CHECK stops at the two adopted compile invariants above, so no LIB or body ran on this epoch. This review independently confirms those source causes. It does not reauthenticate an unprovided runtime packet or relabel the earlier two-primitive runtime as current hook GREEN. The genuine174-line live-presaved/reopened fixture and its source/assertions remain unchanged. The updated stage test uses the actual revision issuer, distinct physical equal roots, retained source headers, current revision children and changed-tail refusal, but current runtime acceptance is unperformed.

After the exact compiler corrections, the requested three-body batch still needs a current build, exact positive catalogues and separate actual frontiers. Both L/R literal-guard success, full gain/loss and policy/save/reopen/recompare lifecycles, shared/split/zero/opaque/default/shadow and nested body/cell/control/related-source cases remain mandatory under A1-A8. Conservative refusal of an unproved case does not discharge a required positive. Semantic mutants, scoped gates and full independent microscope remain due. No baseline49, samples, Word, installed surfaces, external oracle, CI, SemVer or final acceptance is claimed.

Only this canonical review file was written. No source/progress/plan/status change, compiler or saved executable operation occurred in the review. Return to INT for normal remediation of existing Q968/Q969.
