# F-X387 Source118 facade applied microscope pass 58

## Result

1 defect, 0 smells and 0 nitpicks. The defect is Q-S961-INT-2267, a discarded validation render leaking its numeric suffix into the selected parent emission. This is a static applied-code finding, not a runtime RED claim. No remediation was performed in this pass.

This review covers the frozen Q2262 facade-emitter prefix only. Actual Native restored-leaf, body-cut, host replacement and final publisher handbacks remain explicitly pending under the adopted contract. They are not new findings and this report supplies no whole-feature acceptance.

## Frozen evidence

The handover at `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1/HANDOVER.md` was read first. All 19 members of the array manifest were authenticated against actual bytes and hashes. Manifest SHA-256 is `5194701b99c08222f92d224d171e1b561372802333007ec53ea0c8d429935f09`.

| Alias | Frozen file | Bytes | SHA-256 |
|---|---|---:|---|
| C | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1/comparison.FINAL.rs` | 4687632 | `7f5f266dedb5f7d0cea2ca0964ddf53f9eaa3e1f87943329413955494755d900` |
| R | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1/revision.FINAL.rs` | 472718 | `7cd53b67a6c6fbeb0160bc85c5cb7386799c45254c94878b10872c944ac87e2c` |
| P | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1/progress.FINAL.md` | 448620 | `faa44f1667777610bd8221a3e51e536ca5691cd06bb6e5fbba2dac666b798cbd` |

C and R line citations below expand to those full immutable paths. Both preserved beforeimages and finite diffs were inspected. Canonical revision `22328fbc` supplies the adopted full proposal. The reviewed implementation remains an incomplete prefix of that contract.

## Defect

### Q-S961-INT-2267: discarded proofing-mark validation retains an active output suffix

The before-table route calls `validate_removed_paragraphs` when a selected removed paragraph mark precedes a table whose rows survive. That helper intentionally permits a nonempty Word `proofErr` child to be rendered and discarded. The new observer is still active during that render, so its local output pieces are appended to the shared flat vector even though its bytes never enter the parent output.

Concrete primary citation: `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1/revision.FINAL.rs:5704`. The following line explicitly exempts `word && local == "proofErr"` from the old nonempty-output refusal. Neither that render nor the helper records and discards its numeric suffix. This is a real old successful route rather than a speculative future provider requirement.

The complete static trigger and consequence are:

1. With Accept/Ids selected, no observed leaf requiring the separate merge branch, a removed paragraph mark and a surviving next table select `before_table` at `R:5063`. The actual caller reaches the validation helper at `R:5099`.
2. For the paragraph's `pPr`, the existing `validate_selected_descendants` uses its old discarded state at `R:5617`. Other children instead use the ordinary active `self.render` call at `R:5704`. A permitted nonempty `proofErr` therefore executes the actual Empty or Start emitter and records local numeric output at `R:4355` or `R:4463`.
3. That returned validation buffer is dropped by the helper. The parent continues at `R:5107` without appending those bytes and subsequently renders the actual surviving table. Its child numeric output is rebased to the real parent offset at `R:5118`, while the earlier proofing-mark pieces still occupy the same local output interval.
4. The enclosing suffix check consequently encounters an overlapping or discontinuous sequence. `C:16907` rejects it and `C:16917` clears capture. The old semantic output can still succeed, but a healthy supported emission loses its receipt because bytes that were never published participated in its numeric transcript.

The defect is limited to observer selection and suffix ownership. The old proofing-mark allowance and validation order must remain unchanged. It does not authorize turning the discarded bytes into `Copy`, Generated or another published role.

Recommendation: checkpoint the numeric suffix around the validation-only child render and discard that suffix when its returned bytes are not appended. Preserve the original render, its old Result and validation decision, all old leaf/resolution state and reached-work accounting. Merely toggling the renderer's existing semantic discarded flag could change old state updates, so do not substitute that for a precise observer suffix discard without proving parity. Preserve failure propagation before any later successful handback. Add an existing-module control with the actual allowed proofing mark before a retained table, Accept/Ids and Some/None output, count and leaf parity. The successful selected capture must remain nonempty and contain no interval from the discarded proofing mark.

## Other applied checks

The shared algebra uses the existing flat vector. Scoped pushes validate the local output suffix independently of preceding parent pieces. Child suffixes are rebased only around actual appends. Delayed opening prepend shifts the previously rendered child suffix and rotates the completed opening pieces into the real emitted order. Missing capture remains missing instead of restarting at a later child. Checked arithmetic and optional reservation failure remain metadata loss rather than a new product Result. See `C:16811`, `C:16874`, `C:16895` and `C:16920`.

The private type, field and substantive operation visibility permits the existing facade to use that same algebra. It adds no second parser, registry, trait, generic representation or public API. The ordinary resolver wrapper and whole-publication-root operation retain None, and both existing RenderState constructors are accounted for. Capture is limited to the selected Accept/Ids path at `R:1249`.

The actual existing namespace insertion, QName rename and self-closing slash operations supply their measured recipes. Source prefix and suffix intervals are kept separate from generated declaration, QName and slash bytes. Current absent properties, removed table/hyperlink/property shells and selected omitted revisions discard their unselected numeric material. Retained numbering children, selected revision inner output, ordinary child output and observed/no-leaf merge paths were checked against their executed append branches. The allowed discarded proofing-mark case above is the concrete exception found. See `R:4125`, `R:4256`, `R:4307`, `R:4976`, `R:5282`, `R:5401`, `R:5718`, `R:6167` and `R:6318`.

The old Reject-only property replacement remains outside this Accept/Ids capture. Existing leaf qualification, resolved-ID state updates and old errors are preserved by the diff. Invalid input or a late semantic error supplies no successful receipt or gate credit. No physical Source authority is inferred from numerical ranges.

## Tests and remaining evidence

The three new controls at `C:53871`, `C:53903` and `C:53926` use the actual resolver. They check selected namespace relocation with nonempty copied bytes, repeated Unicode content and generated declarations, Start/Empty identity and old invalid-range error parity, and metadata reservation failure with inactive None fault preservation. Their expectations are meaningful and do not manufacture physical source facts. They do not exercise the allowed discarded proofing-mark route in Q2267.

Independent test-module comparison confirms all 291 existing comparison tests remain after removing the explicit new test block. Their remaining diff consists of 15 private None operands and whitespace. All 41 existing facade tests remain, with only 10 private None operands in their diff. No old assertion literal or logical condition was changed.

No Cargo, linked body, formatter, target inspection, process query or runtime action was performed by this reviewer. The new controls remain unrun by this pass. Root's separate ordinary type-feedback check is not runtime qualification. The explicit downstream and full caller, provider, source/context, normalizer, resource and final obligations remain in force.

## Category counts

- Defects: 1, Q-S961-INT-2267.
- Smells: 0.
- Nitpicks: 0.

END.
