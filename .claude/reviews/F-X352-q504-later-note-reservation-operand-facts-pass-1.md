# F352 later-note reservation operand facts, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent bounded assessment of q511's state-transition argument for the ordinary NF3409 update spine. I authored the earlier retirement, later-name and emission contracts. Those are comparison inputs, not independently reapproved here. I did not author this new argument or its narrowed conclusion.

Read HND first and complete FACTS/direct PINS. All three manifest members and seven direct inputs match their lengths and hashes. Manifest SHA-256 is `8438c43c637c8abb6e37470f907e73cc61b1484a99d95e8c191883e4391ea0fd`. FACTS matches `856a105c1fc578c028ffbc2a5d614a33c0644c52fcf622a5876782ebf980e706`. The ordinary source identities are Native document `6ba15d67` and field `958aff38`. No predecessor recursion, execution or source mutation. Output was absent and untracked before writing.

## Assessment

The initial boundary is sufficient for the stated implication. The actual initial flush tests dirty and nonempty, reserves and assigns the real Some name before parsing/output, and clears dirty on successful completion. Old failure escapes before later policy/preflight. When inactive, clean state may retain None, while dirty-empty state remains the separate case requiring a later population transition. This follows from the actual guard rather than an assumed public-state invariant. See `.claude/scratch/F-X352-q504-later-note-reservation-operand-facts-20261122/FACTS.md:9` and `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/document.rs:32808`, :32820, :32937, plus field.rs:3409.

The cached-update transitions preserve the implication. Actual field.rs:4370 stages and validates related updates before publication. A Footnotes publication at :4428 replaces the typed notes and explicitly clears dirty. The actual document-side source setter likewise clears dirty at document.rs:18098. These routines need not preserve an empty typed vector, but any such population does not retain dirtytrue through this transition. They do not assign a stored None. See FACTS.md under Physical cached updates.

The direct REF route assigns Some through note ensure before its same-owner acceptance check. Ordinary note publication writes the real package target without adding a typed footnote or setting the facade dirty flag. Later named cache refresh clears dirty when installing typed notes. Comment/companion copy is separate from the note dirty/name fields. The bounded claim therefore does not depend on guessing that the reserved name is globally fresh. See FACTS.md under REF note copies, field.rs:17376 and document.rs:42085, :42137, :42219 and :33291.

The normalization path operates on existing note and paragraph indices. Its lazy footnote accessor can detach an owner through Arc::make_mut and return the indexed paragraph, but does not append a note or set dirty. The returned outer changed boolean is not assigned to the note dirty flag. An initially empty note vector supplies no footnote iteration. This is actual source behavior, not a change requested by this review or a new product finding. See FACTS.md under Current-field normalization before preflight and document.rs:30811, :30922, :26287 and :26334.

The exact ordinary preflight invokes reserve_footnotes_bundle only under dirty/nonempty. Combining the actual transitions rules out newly reaching that branch with None on the examined successful spine. The conclusion does not establish OPC key equivalence, successful public alias construction or Original payload provenance. Some operands still require genuine original-map membership and role-survival proof. See FACTS.md under Preflight implication and actual operand, document.rs:32191 and :46438.

The exclusion boundary is honest. The two inspected public footnote creators reserve before setting dirtytrue and flush/refresh their actual staged candidates. They are not invoked by the direct ordinary policy body. The actual evaluator takes shared self and FieldEvaluationContext contains value data, not a mutating callback into the exclusive candidate. Rich-fragment import, nested-story relationships, composite outer creators and wider temporal role selection remain separate. This removes the specific ordinary later-None uncertainty, rather than declaring a global no-mutation or fresh-key theorem. See FACTS.md under Supported public producers and excluded import boundary, field.rs:2684, :3184 and :4046, document.rs:41198 and :41299.

## Bounded disposition

No concrete defect, smell or nitpick found. The finite state argument supports closing the stated later dirty/nonempty/None activation question on this ordinary path. It supplies no new policy, code, runtime, complete forest, Source/Original grant or provider approval. Earlier actual errors, completed scalar/publication effects and all unresolved caller/temporal/resource gates remain. Only this review file was written. The pass ends here.
