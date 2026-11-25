# F-X349 implementation pass 2

**Reviewed**: complete final frozen seven-file implementation against claimed Base `3b19904b2fabfdc0d60dd668deb91ebf8a1be499`, 3962 diff lines, 3237 insertions and 222 deletions. Reused the exact unchanged five-file full assessment from pass 1 and independently assessed the complete changed HTML production and tests.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Both pass 1 findings close on the reviewed source. Review ended, no source changed.

## Source and contract custody

Read the pass 2 HANDOVER first, the complete current F349 contract including adopted Q926/Q927, the prior full pass and relevant caller policies. Authenticated all six ordinary members of active worker `.claude/scratch/F-X349-Q926-Q927-remediation-20261125/full-microscope-pass2`, manifest SHA-256 `e7263b8406d428f0f8aba69228361549106b7a7bb679a345faf69c2ca8f95df9`, all 50 direct evidence pins and all seven immutable source images. No executable is included in this snapshot.

Final HTML emitter is `192a41f85e63e3b6d40a906706db9209983dfc3710cfe5a5a03eadd04e89cc84` and tests are `efd74a94ba1c4e33fefdf7f15a651e08667719951e0d4f7c08ce0f9a1ae642e2`. Lower f4e7d31c, Markdown 6ee2c335, Native document e6fc3623, regression 58e3b0e7 and HLD10 585a3cc2 exactly reuse the first sealed full snapshot. Their complete Base diff sections are byte identical to pass 1. The HTML test successor only inserts the two remediation bodies, leaving the earlier bodies unchanged. No live temporary mutation source, saved executable, target artifact or controller was read or executed.

All source citations below refer to the current immutable pass 2 images or, for unchanged providers, their identified immutable first-full images. No compilation or runtime was performed by this reviewer.

## Pass 1 D1 closed: effective properties precede Field markup

At `crates/rdocx-html/src/emitter.rs:359-416`, `emit_run` derives effective inherited and child properties through the existing concrete `CT_RPr::merge_from`. Its provider explicitly copies present false values as well as true values for bold, italic and strike, at unchanged `run_properties.rs:2358-2381`. An absent child value inherits the parent. The effective property set is then passed into selected Field emission or merged with each current fallback segment before opening markup.

Ordinary surrounding content has its wrappers closed at a Field boundary and reopened for subsequent ordinary content. The Field is no longer trapped inside an outer semantic wrapper it must undo. Nested results receive the same effective context. Shared concrete start/end helpers preserve tag order and existing CSS/escaping, including style-only empty runs. Ordinary non-Field content retains its existing behavior. The explicit unreachable Field match is dominated by the preceding Field dispatch and does not introduce an input-dependent panic.

The new property body at `crates/rdocx-html/src/lib.rs:450` proves real parsed Simple/Complex owners, direct and nested children, inherited marks, explicit false and true overrides, ordinary text before/after and unchanged input. Its two fallback rows use genuine parsed Complex ownership and real locked-descendant refusal, with the actual current segment false premise before output. This closes both prepared and semantic-fallback branches rather than testing only a constructed string.

## Pass 1 D2 closed: actual enclosing hyperlink is propagated

At `emitter.rs:321-336`, the paragraph passes its actual current target into one concrete `FieldContext`. At `:562-610`, selected Field output considers an inner target only when no enclosing target exists, and passes the effective enclosing target through nested result rendering. Empty output still does not transition a link, each selected run renders once into the reused buffer, and final closure, safe URL selection and attribute escaping remain intact. Existing paragraph ownership therefore yields one anchor layer. Without a paragraph target, the genuine accepted inner target remains available.

The new link body at `lib.rs:622` uses a genuine independently parsed Q918 ordered Complex Field and a genuine independently parsed paragraph hyperlink run, then installs that existing Field through the current CT_R content carrier. The successor independently checks the actual installed outer Field, retained child count and empty current child display, selected inner owner and relationship, outer hyperlink presence/target and Some preparation. Four outer/no-outer and empty/nonempty cases require exact escaped target, literal label, ordinary boundaries and unchanged input.

This is a valid typed-model exporter composition. It is not combined-XML ingress evidence or F395 Simple-field metadata qualification. Neither claim is needed or fabricated to close this actual emitter-context defect.

## Actual old-source evidence and current runtime boundary

Joined the OLD3 property and OLD5 hyperlink build, exact positive catalogue, body results, artifact descriptors in actual compiler streams and unchanged pre/post source guards through the direct pins. OLD3's property body exits 101 at its final collector after fourteen observations. The decisive direct/nested Simple/Complex false and refused-fallback false rows retain outer strong/emphasis/strike markup on the old emitter. Other collector differences in equivalent wrapper boundaries are not separately claimed semantic defects. OLD5 reaches the four-case collector and its nonempty outer-owned row records actual nested outer and inner anchors. The no-outer and empty-child controls remain distinct. Earlier failed qualifier attempts and OLD3's earlier unrelated link-premise failure do not receive semantic RED credit.

The current snapshot adds explicit post-installation child premises without replacing either meaningful discriminator. The parent has reported current CHECK/build and ten affected bodies passing, but their ended sealed runtime packet was not supplied before this report ended. Accordingly this review records those as author-reported, not independently authenticated fixed GREEN. Actual current ten-body evidence, M12 changed-path sensitivity and strict scoped gates remain separately reportable gates until their actual receipts are consumed. No source review substitutes for them.

## Complete implementation aspects

The unchanged full assessment still covers A1-A7 across field-only three-kind mappings, all seven scoped content calls and nine owner computations, simple ingress/extraction, current cache and segment authority, ordered scalar removal, typed visibility and ordinary Run/offset compatibility. Current preparation retains one root clone, child postorder, explicit parent precedence, accepted owner selection, current fallback and no input publication. Complex replacement preserves unknown Word/foreign source and only admits qualified empty special forms. Hyperlink run origin rebasing keeps independent physical, accepted and tracked coordinates. Markdown keeps marked pieces, actual kinds, current reference lookahead, field boundaries and outer-code dispatch.

Reused the full Native held/fresh/visibility/source/save assertions and unchanged layout, comparison signature, RTF, EPUB and ODT route assessment. HLD changes remain the exact two approved current-intent paragraphs. No new public API, dependency, feature flag, module, file, trait or generic is introduced. `FieldContext` has three concrete state fields actually used by paragraph, prepared and nested Field callers, and the start/end helpers remove existing duplicated real emission logic. No forwarding-only wrapper or speculative extension was found.

The fixed 120 lifecycle rows, eight payload-link cases, lower scalar/opaque/hyperlink controls, 23 authority states, five preparation shapes, Native controls and local reader 4642/seven/36/four finite outcomes retain their prior qualified source scope. Q923's real three-level fallback baseline remains qualified on unchanged code and tests. Independently packaged cmark and final reader union remain unperformed. The Simple RTF importer divergence stays with F396 and is not normalized into an expected loss. F395 and F396 obligations remain explicit.

The prior campaign's 305 ordinary evidence members, fourteen qualified semantic kills, uncredited initial M05/M07 survivors and seven-file restorations retain the pass 1 audit. The saved binary remains excluded. M12 specifically mutates the changed selected Field path, so its repeat qualification cannot be inferred from those old bytes. No global allocation, universal equivalence, timing or unreachability claim follows from these finite controls.

No additional correctness, panic, ownership, OOXML ordering, opaque-preservation, test-contract or structural defect was found. Zero smells and zero nitpicks are explicit. The source is clean for this full microscope pass, with actual scoped/mutation/runtime consumption, normal preparation/integration, LOCAL and all final sprint acceptance still separate. No additional confirmation review is required absent a real subsequent change, failure or affected integration concern.
