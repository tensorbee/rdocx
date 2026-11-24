# F355 wrapper invariant contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Review only the selected Q566 checked private navigation invariant at .claude/plans/F-X355-design.md:747 through :753 against the actual ordinary Native traversal and representative public wrapper bodies. Root authored this policy. I supplied the separate staging analysis, so Q567 is excluded from this assessment. No whole-wrapper170-method audit, implementation, compiler result or provider readiness is claimed.

Read current F355 progress and governing plan context. Ordinary canonical Rust source was read. No source, private tree, shared record or progress note was changed. Only this new review report was written. No Cargo, runtime, saved helper/controller/script, process record, held tree or stopped alias task was used.

## Finite assessment

The invariant is logically coherent for the selected representation. Construction must first establish the exact target exists and retain its enclosing mutable root slot with root-local navigation. Existing Document::paragraph_mut already selects a successful optional traversal before constructing the present borrowed wrapper at crates/rdocx/src/document.rs:42547. Existing root selection first searches borrowed content and then performs make_mut on the chosen enclosing child at crates/rdocx/src/document.rs:24037 and :24059. The proposal requires a different root-retaining wrapper, not a claim that this source already implements it.

The traversal treats a selected CT_P as one leaf. Control descent is through the ancestor control content variants at crates/rdocx/src/document.rs:24070 and :24163. Table and row navigation uses ancestor row/cell/control containers at :24226 and :24268. Cell descent treats a paragraph as a leaf at :24310. Paragraph contents, run counts, properties and inline descendants do not determine the number of ancestor paragraph leaves in those helpers. Exclusive retention of the mutable root slot prevents another safe borrower from replacing those ancestor containers while the wrapper exists.

Representative actual operations respect that boundary. set_alignment_value modifies only the selected paragraph properties, including its existing None/no-properties return, at crates/rdocx/src/paragraph.rs:1356. set_text can replace the entire selected CT_P at :1015, and split_run similarly replaces that CT_P at :1302. These replacements retain the paragraph leaf in its ancestor slot. They are not counterpaths to stable navigation, although their publication-preservation policy remains separately restricted by the selected contract at .claude/plans/F-X355-design.md:737.

Actual child loans include equation_mut at crates/rdocx/src/paragraph.rs:1033 and add_run at :1068. They expose descendants of the selected paragraph, with lifetimes tied to the wrapper borrow. The edit_run callback receives a Run over a local replacement before that run is installed at :1262. These routes do not expose ancestor control/table/row/cell containers. The present detached constructor at :894 retains only its supplied paragraph and belongs to the Borrowed variant in the proposed split. No concrete safe ancestor-mutation counterpath was established in the inspected bodies.

Consuming alignment takes and returns Self at crates/rdocx/src/paragraph.rs:1345. Retaining the complete root/navigation representation while moving that Self is compatible with the invariant. This does not establish that every current body can be mechanically adapted to a Drop implementation. Q566 expressly retains constructor, consuming-body and loan source qualification at .claude/plans/F-X355-design.md:753.

The optional helper remains a real dynamic branch. In particular, its mutable index is working traversal state: take_paragraph decrements it at crates/rdocx/src/document.rs:24032, and row traversal decrements it at :24298. An implementation must preserve the stored original navigation and resolve using fresh working state on each access. Reusing a consumed index or retaining an overlapping long-lived mutable CT_P loan would violate the selected representation. This is an implementation obligation under Q566, not an existing implemented counterpath or a newly inferred API guarantee.

## Disposition and limits

Q566 explicitly replaces the former absolute no-new-panic-branch constraint with an invariant check at .claude/plans/F-X355-design.md:751. Given successful exact construction, exclusive root retention and paragraph-only mutation, an invariant assertion is a consistent safe-Rust failure policy. It is not ordinary malformed-input fallback, unsafe access, a silent setter no-op or a new public Result. The existing optional traversal alone does not prove that invariant, and this assessment does not label it statically infallible.

Zero cited defects, zero smells and zero nitpicks were found in this finite policy. Complete constructor and170-body source review, actual borrow/Drop compilation, child-loan behavior, lookup costs, publication handback, layout/auto-traits and wider F355 obligations remain required. No source preparation or formal advancement follows from this report. End review pass.
