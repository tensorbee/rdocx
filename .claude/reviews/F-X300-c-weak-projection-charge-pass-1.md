# F-X300 C Weak projection and request charge, pass 1

**Proposal author**: scope_successor_design_review.
**Independent reviewer**: cell_picture_review.
**Scope**: New plain-owner survival, writer-success attachment and pinned-target request-charge contract. This is a source-contract review, not an implementation microscope or approval of F298/F300.
**Verdict**: 0 defects, 0 smells, 0 nitpicks in this bounded proposal.

## Custody and independence

Read the complete REPORT/HANDOFF and current selected F300 tail, relevant F298/286 contracts, exact current callers/model declarations and retained primary charge proof. Authenticated all four packet members and all19 retained members of the four upstream manifests represented by INPUT_AUTH.

- Packet: `/private/tmp/s961-f300-c-weak-projection-charge-closure-1`.
- MANIFEST SHA256: `2e393bc6260c4617edd7f6b4a5e61e626a28addf85c29cf22810d567110cf558`.
- REPORT SHA256: `d97db2dac24648d0628593733ea461a66fc824881c6e353ebb14a2084aaddd23`.
- INPUT_AUTH SHA256: `f69c1dc62326c2469f4069f92bf73449629e3612031313f2e8ae05d233a931d9`.
- SOURCE_PINS SHA256: `cb21a135a1df314a50873f689d968b2825d3ac2844425aed119e8d786b836c01`.
- Actual Engine source SHA256: `ad3168433d28927f90f288a8bfed392fff80b8c9a6f806781d3a79172837417b`.
- Actual Native document source SHA256: `cc930687f388b6ea815a50a6b886271ebb58f19799549de1781c85af8900a8b3`.

Of20 declared current pins,19 match exactly, including ALL product sources, F300/F298/F286/F290 plans, prior reviews and retained compiler/liballoc/libstd bytes. F301 draft metadata changed from captured `4c2c56c6deae042490ebd2b15f2df827579429c3bfeb9bfd9a59d8523fe867a0`/15417 bytes to `c86f9560ffa004512534ab1e906634378d9a0c4f49f7601c16397f2fb1db68ba`/16822 bytes. No product-source equality is inferred from that changed plan. This review gives no new independent credit to intervening F301 changes.

This reviewer authored the earlier storage successor. Its sorted-row/scalar-charge delta is therefore consumed through Readiness's actual independent review at `.claude/reviews/F-X300-restart-storage-contract-pass-2.md`, SHA256 `b95c330bcd857ec44ab6f3cf431b30e68bae52084b4742c61b19867982a51633`. It is not independently reapproved here. The prior C callable closure is likewise retained in its actual independent reviewed scope, SHA256 `b33eee9e62e115a13bc8a2cfe578abe46d8c5fe57707cdca37edb0ba60406f4d`.

## New contract assessment

### Exhaustive eligible domain

0 defects. Proposal `REPORT.md:13` to `:15` accounts for every current field of CT_P/CT_R and CT_Tbl/CT_Row/CT_Tc at `crates/rdocx-oxml/src/text.rs:17196/:9642` and `table.rs:3366/:2890/:2399`. Paragraph properties, hyperlinks, comment/bookmark projections, all raw XML, controls, revisions, equations and ruby are excluded. Selected run content can only be Text, with no RPr/raw positions/alternate drawings. Tables have no grid/properties/exception/raw/control/nested table or nested control. ContentControl/RawXml body variants decline. A future field is not admitted by a wildcard.

This is deliberately narrower than every ordinary table. It is not a promise that existing table factories qualify, nor that a plain-looking source bypasses validation. Invalid Text still reaches the actual writer. Complete borrowed resource validation and actual source scans are retained before owner shortcuts. Actual text/properties/Source authority is not inferred from a fingerprint or name.

### Survival through Native projection

0 defects. The relevant current paths are Native `document.rs:52393` model clone, even-header filtering, `:53336` inheritance, `:19637` source binding, `:19794` physical projection and `:19781` semantic projection. The proposed inspect-before-make_mut adjustment is limited to helpers whose exact eligible branches cannot mutate payload, consume an anchor or call a fallible child reader.

The physical run helper only enumerates raw/drawing children at `document.rs:19917`, and paragraph handling only invokes revision/control/raw helpers when those actual collections contain entries at `:19978`. The proposed plain collections are empty. Table/row/cell recursion at `:20083` reaches only those no-op paragraphs. The enclosing physical function still clones the body shell, scans source and transactionally publishes after success at `:20139`. No original source scan, optional binding failure or non-plain child error is removed. Whole-body Source errors are not replaced by model plainness.

Header inheritance only mutates actual paragraph/control section properties and the final body section at `document.rs:53336`. Plain paragraphs have no pPr, plain tables do not enter the section branch, and final sectPr is an independent shell field. The proposed sharing therefore has a source-supported no-payload-write domain. Its actual Arc survival is still conditional on F298's future representation and implementation.

### Survival through Engine preparation and repeated transactions

0 defects. `crates/rdocx-layout/src/engine.rs:13924` validates all borrowed modeled owners before authoritative revision selection and optional LayoutInput clone. The proposal retains that order. The actual plain branches of `prepare_layout_body_projection:14194` and its row/cell/paragraph/run helpers have no revision/control/drawing work. A different block/story may still require Cow::Owned, which must clone the future C shell/vector without preemptively taking a mutable plain payload loan.

Sequence snapshot assignment at `engine.rs:4475` changes the input shell. Both reference transactions at `:4578` and the bounded page-note loop at `:4612` borrow the SAME prepared input variable. Their actual pending resets, errors, reference seed and convergence checks remain. The packet does not propose a new owner between passes or turn page-note-ineligible work into restart eligibility. These are future allocation relations requiring actual controls, not observations of current Vec/Box source.

### Writer success and exact owner association

0 defects. The actual matcher retains fingerprint-first and current memo-slot behavior at `engine.rs:3526`, with three matching traversals at `:5263/:5278/:5295`. The packet permits Weak lookup only for an actual NotComputed current slot and preserves Computed, Unserializable and missing-slot outcomes.

The actual success sequence is concrete at `engine.rs:3571`: take the real identity, then for_content_with_identity and paragraph_note_references. Serialization success alone does not guarantee a complete entry. At `:6275` prefix has priority, suffix maps its actual old index, and only middle entries call the constructor. Each input index produces at most one entry, so body_complete at `:6300` prevents filter_map omission from silently shifting retained ordinals. The old aggregate accepts payload before any optional new association at `:6342`.

Proposal `REPORT.md:48` to `:57` therefore has a sufficient success boundary. The immutable current owner is available through the previously reviewed C callable path, while the fallback writer at `engine.rs:3717` must still deep-clone its value into the required future Arc wrapper and execute its real default writer. That temporary writer allocation cannot become the key. Prefix/suffix copied entries carry only their original success-associated Weak. A new equal owner cannot be attached merely because the retained bytes match. No extra writer-result vector or repeated constructor is required.

### Request reservation and lifetime

0 defects in the new pinned-target relation. The retained exact-commit Rust1.97.1 source proof establishes the aarch64 prefix layout16/alignment8 for the specified sized default-allocator Arc backing. The proposed checked `Layout::from_size_align(16,8).extend(Layout::new::<BodyContent>()).pad_to_align()` is the correct composition of that prefix with the ACTUAL compiled T size/alignment. It does not guess a numeric BodyContent enum layout or equate Weak handle size with the retained backing. See proposal `REPORT.md:73` to `:89` and authenticated upstream `arc-layout-source-proof-1` primary provenance.

The new meaning is expressly allocation REQUEST reservation, not allocator usable size, fragmentation or RSS. That distinction must remain in any adoption. The request proof does not automatically cover another compiler/target/constructor. Full F298 constructor applicability, actual compiled type layout and supported-artifact admission remain unclosed, as the proposal states. An unsupported proof cannot enable an estimated size. The inherited scalar row/quota mechanism is consumed from its prior independent review, without new self-review credit.

The new Weak edge retains sized backing after payload death and can change get_mut/make_mut behavior. The packet charges every logical row conservatively, including aliases and dead Weak, and separately requires actual physical unique-backing accounting, fixed Engine-field layout and old/new placements. Temporary upgrade is held only through ptr_eq and then dropped. No strong owner, cloned AST, mandatory-state relabel or surrogate history is introduced by this proposal. Existing F286 failures and no-added-observer-Weak lane remain binding.

### Controls and honest limits

0 defects. Proposal `REPORT.md:109` to `:118` distinguishes actual pointer survival from an old document pointer, plain siblings from changed owners, real writer/constructor failure from successful association, old carried keys from fresh middle keys, dead/equal-new/different owners, memo failures, predicate work and actual target/layout/loan/COW/death observations. These controls are unexecuted. A writer-call reduction alone does not establish total work or allocation savings.

The actual current `CT_Body.content` remains `Vec<BodyContent>` at `rdocx-oxml/src/document.rs:13111`. F298's proposed occurrence/template/related-owner migration and version/constructor contract are NOT implemented or completed. The packet says so. A future shared-allocation alias cannot be treated as already occurrence-safe. None of the reviewed owner logic can replace those requirements, supply Source/Field identity, or complete F300/F306 dependency readiness.

## Findings and handback

Defects:0. Smells:0. Nitpicks:0. No additional finding in correctness, contract, panic/error handling, OOXML/source preservation, proposed controls or structure within the new assessed scope.

This clean bounded result does not approve the whole F300 plan, unresolved F298 obligations, unknown target/constructor applicability, implementation, any numerical/memory result or a runtime lease. All actual semantic/error/activation/charge/loan controls and original final gates remain due. No product, compiler, import, parser, source writer, prototype, test, allocator query or native action ran. Only this private review file was written. The review pass ends here.
