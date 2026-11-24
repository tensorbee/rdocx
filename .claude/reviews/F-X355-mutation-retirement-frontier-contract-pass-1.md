# F355 mutation retirement frontier contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Review Root's selected finite mutation/loan retirement policy at .claude/plans/F-X355-design.md:786 through :794. Read q511's complete current-body audit in the existing F355 progress record as context, then independently inspect the named order-sensitive ordinary source routes. I did not author that audit or this policy. This is not a repeated170-body audit, a new wrapper source review or a compiler/Drop claim. Earlier invariant and staging work is not recertified.

## Order-sensitive source assessment

The selected distinction between local work and actual paragraph mutation is supported by the source. set_text first scans anchors and constructs its replacement, with checked bookmark reconstruction before assigning the selected CT_P at crates/rdocx/src/paragraph.rs:1015. split_run clones the paragraph and can reject its selected path or split before assignment at :1292 and :1302. edit_run selects and clones an accepted run, invokes the callback only on that local replacement, then requests replacement at :1262. Retiring at entry would unnecessarily discard publication eligibility on those unchanged-owner failure paths.

The actual lower direct replacement commits at crates/rdocx-oxml/src/text.rs:19082, while stale selection returns false before assignment. Other recursive branches delegate to their real lower owner rather than establish a universal atomicity guarantee. Likewise remove_accepted_run performs actual refusal checks and edits a local clone before assigning at crates/rdocx-oxml/src/text.rs:19425. The plan explicitly requires identifying any actual partial effect before Err at .claude/plans/F-X355-design.md:792. Retirement must therefore follow real commit behavior, not merely a generic test that the final Result is Ok.

add_hyperlink_with_tooltip validates tooltip XML before pushing a run or hyperlink at crates/rdocx/src/paragraph.rs:1165. set_numbering_value rejects an invalid level before obtaining paragraph properties at :1403. set_outline_level_value does the same at :2458. Their absent-property clear paths return before creating properties. Keeping the publication option through those checks preserves the selected unchanged-owner positive rather than granting correspondence for an unsupported mutation.

The tab family has a substantive staged frontier. try_add_tab_stop modifies local cloned properties and refreshes their source before assignment at crates/rdocx/src/paragraph.rs:2209 and :2239. try_set_tab_stop and try_remove_tab_stop can return false for an absent target, and only assign after refresh_tabs_source succeeds at :2272 and :2312. try_clear_tab_stops returns on absent properties/tabs and otherwise refreshes its local candidate before assignment at :2338. Convenience set_tab_stop/remove_tab_stop/clear_tab_stops keep their own old false/ignored Result conversions at :2260, :2307 and :2333. These are not a channel for newly selected group transport debt, as the plan expressly states at .claude/plans/F-X355-design.md:792.

## Mutable loans and alignment

equation_mut can return None from the actual descendant lookup at crates/rdocx/src/paragraph.rs:1033. run_mut can reject either a missing accepted path or a non-direct path before returning a Run loan at :1246. Those paths issue no mutable loan. A future wrapper can preserve its publication option through the selection checks and retire immediately before exposing a successful descendant borrow. Exact disjoint root/group reborrowing, including any repeated lookup, remains implementation work rather than a compiler result.

Methods such as add_run both mutate and issue a descendant loan at crates/rdocx/src/paragraph.rs:1068. Their first actual unsupported mutation is already a retirement frontier, so retirement must not wait until a later returned loan. mark can create properties/rPr before exposing its ParagraphMark at :2546. The selected actual-commit rule covers that earlier mutation as well as an existing-property successful loan.

Alignment remains a special preserving operation at crates/rdocx/src/paragraph.rs:1356. Its ensure_ppr call is an internal property reborrow within that setter, not a public mutable loan escaping to a caller. Retiring unconditionally inside every private ensure_ppr invocation would defeat the explicit alignment exception. The selected per-body frontier can keep that internal borrow preserving while retiring at successful externally issued descendant loans. The actual helper at :2559 does not itself distinguish those contexts, so concrete source adaptation must place retirement at the owning operation rather than infer it from the helper's mutable return alone.

No new semantic-equality classifier is supplied by this policy. A concrete unchanged early return and a committed assignment are different source frontiers, even when an assignment might produce an equal value. The selected rule does not authorize name/value equality to establish source correspondence.

## Root-group Weak coherence

The initial removal of current before actual COW remains separate from removing the wrapper's publication option. The actual enclosing-root COW occurs at crates/rdocx/src/document.rs:24059. After that COW, a rejected input, missing descendant or discarded local candidate can leave the actual retained root semantically unchanged while its allocation identity differs. Keeping the option permits eligible Drop to stamp that actual successor root once for the whole group. It does not restore the obsolete Weak by pointer guess or retain a strong snapshot.

Conversely, taking the option at an unsupported committed mutation or successful public mutable loan prevents later Drop from treating it as the alignment-only preserving route. Subsequent no-ops cannot recreate a previously taken option. Consuming alignment moves and returns the whole Self at crates/rdocx/src/paragraph.rs:1345. The contract continues to require preserving its complete root/navigation state and delaying successor Weak until descendant loans end at .claude/plans/F-X355-design.md:794. No inspected route establishes a concrete contradiction in that finite policy.

## Disposition and activity

Zero defects, zero smells and zero nitpicks in the finite selected retirement policy. New representation, all-body adaptation, constructors/private consumers, safe accessor/loan/Drop compilation, actual weak stamping, error effects, lookup/storage costs, funding and full COW/emission/provider acceptance remain open. This pass does not authorize source preparation or formal advancement.

Read ordinary canonical Rust source and current plan/progress. No source, shared record or progress note changed. Only this new report was written. No private live tree, target, Cargo, runtime, saved helper/controller/script, process record, held tree or stopped alias task was accessed. End review pass.
