# F355 root-group handback contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite assessment of q511/Root's final Q559 proposed root-group COW handback section at `.claude/plans/F-X355-design.md:718`. I did not author this mechanism. Earlier F355 capture/source reviews and adjacent owner/field proposals are disclosed context, not independently recertified here. This pass evaluates the bounded group mechanism against actual ordinary ownership and mutator definitions, not the full170-method adaptation or implementation availability.

Read applicable F355 handover/progress context, the final proposal and named canonical Rust. Sole plan at read is110703 bytes, SHA-256 `db2e5d7525810dfac65d67ad16383a13aca92d6641a581d1768c76722e9a9ad8`. Current progress hashes to `d122a25fa660470b509a77b874e367c0cb83b9a0eece765548b78bfbc7738f53`. The report path was absent and untracked.

## Real enclosing COW unit

Actual paragraph_mut invalidates layout and delegates nested selection to nth_paragraph_in_body at `crates/rdocx/src/document.rs:42547`. That helper first locates the target through borrowed body slots and only then calls Arc::make_mut on the selected whole BodyContent child at `:24052` through `:24059`. An out-of-range index detaches no body slot.

Its nested control walkers traverse paragraphs, tables, rows, cells and child controls. Sources: `crates/rdocx/src/document.rs:24070` and `:24163`. The allocation being detached therefore can contain several observed paragraph rows. The proposal correctly couples current succession to that enclosing root group instead of independently advancing only the selected paragraph's row.

The producer-side proposed contiguous rows range is expressly a batch established at the actual enclosing Arc construction. Actual Body completion constructs those Arcs at `crates/rdocx-oxml/src/document.rs:14075`. A future contiguous batch is not inferred from current text, a later traversal or equality. The plan retains that producer obligation and distinguishes input/birth/current association at `.claude/plans/F-X355-design.md:733`.

## Retire-before-COW and deferred group stamp

The proposed BodyControl storage retains the actual mutable Arc slot and optional mutable group link, rather than both that slot and a long-lived mutable CT_P reference. It authenticates the current group/row before COW, drops temporary comparison Weak values, retires current and then performs the actual make_mut. Source: `.claude/plans/F-X355-design.md:735`.

This direction handles both strong-sharing clone and Weak-only dissociation without retaining an artificial strong model owner to force either branch. Each method subsequently obtains a scoped paragraph reborrow from the same root/navigation. The successor Weak is deferred until those borrows end. No Arc::get_mut-after-Weak shortcut or overlapping mutable paragraph/root storage is proposed.

One eligible wrapper Drop may stamp the actual retained root for the whole group. Unsupported mutation first removes its publication option, leaving current absent, so Drop cannot restore it accidentally. Forgetting the wrapper likewise yields no completed successor stamp. These rules do not turn Weak identity alone into source/input authority. Parsed replacement invalidates unmatched groups before interpreting old row indices against new rows. Sources: `.claude/plans/F-X355-design.md:733` and `:735`.

No concrete borrow conflict is inherent in this selected storage direction. Actual reborrow invariants and full wrapper compilation remain required. The current navigation helper returns Option, and the proposal explicitly declines a new panic, silent fallback or unit-setter error policy. That is a disclosed implementation boundary, not a claimed existing callable proof.

## Narrow preserving operation

The one proposed preserving setter is actual set_alignment_value. It returns without modification for None when properties are absent, otherwise changes only properties.jc through ensure_ppr. It does not alter SdtContent structure or the established navigation index. Sources: `crates/rdocx/src/paragraph.rs:1356` and `:2559`. Group-wide succession after that operation is therefore coherent for sibling rows whose root allocation changes but owner topology does not.

The plan does not extend that classification to all mutable methods. Other setters, child-loan constructors and callbacks retire before mutation until individually qualified. Consuming builders must carry the storage through Self and stamp only at eventual Drop. Source: `.claude/plans/F-X355-design.md:737`. A census of170 declarations is not represented as an audit of their bodies.

Actual Paragraph today contains only &mut CT_P at `crates/rdocx/src/paragraph.rs:886`; detached construction at `:894` assumes that layout. Introducing root-owning storage and Drop must adapt real constructors, direct inner uses, returned child borrows and consuming methods. The proposal names this work rather than asserting that existing wrappers already carry the new link.

## Explicit integration and cost stops

clone_for_staging currently returns Self and shares Parsed through parsed.clone at `crates/rdocx/src/document.rs:27842` and `:27853`. That does not transport a new per-Document mutable link vector by itself. Its storage allocation/failure frontier and any checked or borrowed handoff remain an explicit decision in `.claude/plans/F-X355-design.md:739`. The proposal claims neither free cloning nor an error channel on the existing infallible method.

The same final paragraph retains exact input/read association, safe navigation, old Result/Pending order, constructor/Drop compatibility, private layout, auto-traits and full save/publication joins as open. It does not claim that a BodyContent-reaching wrapper has the old Send/Sync behavior or that borrowed input/mutable group joins have compiled. These are material source/integration gates, not new contradictions established by this bounded group proposal.

No new public type or callable, strong snapshot, equality-based birth relation, Source role/input, budget, per-child renewal or full A5/A6/B1/B2 closure is selected. Group/link capacity, weak lifetimes, row construction and succession work remain real costs requiring later exact source proof.

## Disposition and activity

No new defect, smell or nitpick is established in the proposed root-group mechanism. Its coupling and retire-before-COW/deferred-stamp rules are coherent within the stated alignment-only preserving scope. This is not full contract closure, source selection, API availability, provider completion or formal/final acceptance.

Read ordinary source. No source or shared record was changed. Only this report was written. No Cargo, runtime/test execution, target, helper/script, controller, process record, probe, held tree or stopped alias task was accessed. End review without remediation.
