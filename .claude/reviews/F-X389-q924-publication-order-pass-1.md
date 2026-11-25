# F-X389 Q924 publication order pass 1

Ended independent shared-publication order assessment. Defects: 1. Smells: 0. Nitpicks: 0. Retain Q924, with no new finding ID.

## Actual stage inventory

Read the packet HANDOVER and complete publication inventory first. Authenticated all 38 ordinary members of active worker `.claude/scratch/F-X389-q924-root-diagnostics-run1-20261125`, manifest SHA-256 `14438e01d055508bcec693a7e363329d2f1d0ae4b3cc3c84a07b25103ca8b2ff`. Independently joined all thirteen stage XML files to their exact raw events at lines 8179, 8192, 8193 and 8195, verified their hashes and the complete paragraph-opening census. Source-before and source-after pins are exact. Artifact records are descriptors only. No executable, Cargo command or historical controller was queried or executed.

Six BOX cases complete. The first DrawingML block-control gain still fails acceptance, and the final loss remains unvisited. The local selected-root unit passes only its immediate compositor boundary. It does not prove final physical publication.

The full census corrects the earlier partial attribution. Physical left/right textbox sources at event 8192 have raw unclosed terminal paragraph roots. At event 8179, tracked and wrapped payloads already contain a closed OLD deleted paragraph root and a clean NEW inserted root. Resolution retains the old root around the merged current content. The closure therefore predates resolution. Projected/derived and final inserted host bytes carry it forward. The complete actual guard at line 8465 still differs by the extra 99-byte mc tuple, not a separate ID difference. No resolver insertion cause is established.

## D1, selected root finalization precedes a later root-producing mark mutation

`crates/rdocx/src/comparison.rs:14823-14840`, `:12645-12656`, `:19965-20015`, `:20840-20843`, and `:20887-20911` in worker comparison source faa39875. Existing resolver: `crates/rdocx/src/revision.rs:4010-4030`.

The selected old paragraph's compositor restores its raw source root correctly at its immediate return. While emitting the subsequent final inserted paragraph, the control branch calls `mark_previous_paragraph` on that already emitted old entry. The helper calls `source_fragment` on its current bytes, then `marked_paragraph_xml` preserves that standalone-closed opening. This produces root declarations after the earlier source-aware finalization.

The same helper serves body terminal branches and the cell `mark_previous_cell_paragraph` adapter. Consequently a point fix at the old entry's first compositor return cannot establish the shared final publication invariant. The observed failure is the same generated-versus-authored scope fault as Q924, exposed after another real publisher. The resolver correctly retains the first paragraph opening when joining the terminal chain. Changing it to discard declarations would hide the earlier source-custody violation.

## Last-publication invariant and minimal bounded correction

Retain the current immediate terminal hyperlink compositor checks and source-aware child publication. Establish an additional selected-root finalization boundary after all alignment and previous-mark mutations, before final body/cell/control concatenation, source interleaving and leaf-offset rebasing.

Capture each selected old/new emitted slot when the existing alignment entry actually matches `TerminalHyperlinkPair.original` or `.edited` and its corresponding output entry is pushed. This transient output-slot record identifies the actual emitted object from that operation. It is not a source ordinal, equal-text owner search, persistent mode or generic inventory. Require exactly one old and one new slot for the admitted pair, distinct slots, correct paragraph owner kinds and the existing suffix/held-owner/mark conditions. Missing or contradictory custody refuses rather than guessing another entry. Retain the real side-specific raw paragraph source and actual destination scope already supplied by the pair and emitter.

At the end of each existing body, cell and block-control emitter's alignment loop, finalize only those selected roots through `restore_extracted_root` with the actual raw side source and actual destination parent. All previous paragraph-mark allocation and property composition must already be complete. This operation only removes generated root declarations absent from the authored source and identical to the actual destination binding. It preserves authored equal declarations, differing local shadows and needed bindings, actual QName/opaque attributes, current properties, all children, revision IDs and graph checks. It does not run recursively or on arbitrary sibling output.

The concrete integration sites are the existing body `output` and parallel `owner_leaves` before `interleave_story_source` at `comparison.rs:12656` onward, cell `output` and parallel `leaves` before concatenation and shifting at `:20252` onward, and control `content` before child-offset rebasing and `replace_element_inner` at `:20911` onward. The existing complete raw pair admission and source-frame relation remain authoritative. This is a finalization of the proved selected entries, not a second selection by value.

A scoped post-mark restore of the actual previous selected slot could also satisfy this boundary, but only if the code proves it is the pair's recorded old emitted entry and covers every applicable last mark producer. The end-of-loop selected-root boundary makes that coverage explicit across all three publishers without changing the generic mark helper's ordinary behavior. No global namespace cleaner or resolver change is recommended.

## Leaf maps, offsets and atomicity

Do not retain offsets calculated from an earlier paragraph length after removing root declarations. Existing `mark_previous_cell_paragraph` at `comparison.rs:19965-20015` demonstrates the required concrete proof: compare the unchanged physical tail before/after the prefix edit, validate every retained leaf lies in that tail, calculate a checked signed delta and call existing `shift_leaf_publications`.

Apply that same actual per-entry tail relation to final selected-root edits before global offsets are formed. Body and cell already retain parallel per-entry publication collections. The control path records publication index ranges in `child_offsets`. Recompute its prefix offsets from final entry lengths before its existing shifts. Do not assume that a previously cached offset remains correct because one observed terminal pair has no in-chain leaves. The six completed examples and preceding-only actual observations do not justify a general empty-publication assumption.

Existing source gap, graph, owner, range, held-mark and resolver checks remain. No additional revision IDs should be allocated during root finalization, and ID generation order/uniqueness must remain unchanged. A missing slot, contradictory source, non-tail publication or offset overflow returns an error inside the existing unpublished candidate. No partial document, package, scope or observer map may be committed. Ordinary unselected and None paths retain their original helpers and error order.

## Qualification and limits

The full source order and actual census establish one remaining Q924 defect. The report recommends a bounded normal finalization contract, not an applied repair or successful runtime. Preserve the root-unit PASS as finite local evidence, its enclosing BOX failure and all earlier failed epochs.

Before closing Q924, qualify actual body/cell/control selected publication after the last mark mutation, with authored-equal and shadow/needed declaration controls, exact unknown attributes/current children, no in-chain observed-leaf invention, checked retained-leaf maps and both public destinations/repeat comparisons. Record tracked OLD and NEW root outcomes, not only the projected new paragraph. Keep real ID/graph/geometry/source guards and all original expected values. BASIC72, alias F397, remaining local controls, mutants, strict, full microscope and final sprint gates remain at their actual pending scope. No new provider authority or Native source write is granted by this review.
