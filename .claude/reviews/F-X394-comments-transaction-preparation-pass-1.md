# F-X394 comments transaction preparation, pass 1

Preparation only. No defect, smell or nitpick is established by this bounded inventory. This is not complete B3 closure, design approval, provider qualification, optimization permission or runtime evidence. F394 remains draft and unclaimed, with F298 actual LOCAL completion and integrated ancestry still required.

Source identities: canonical Native document.rs `b128429f7dfafbcf39b737f9dff8aa1fb1cc31527ae30928d07596bcf6efe136` and comments.rs `abe6ef2fbf851c54a231c05c5638bd65702b50fa354dafbdc5ee60db3d540128`. Existing F394 B1/B2 inventories, B3 blockers and governing WORKFLOW remain the scope boundary.

## Selected concrete route

Select public Document::replace_story_content for an ordinary modeled paragraph or table replacement that can remove complete comment anchors. At `crates/rdocx/src/document.rs:40065-40134`, it rejects end, mismatched-kind and preserved-node requests and section-owning fragments first. It clones one staging candidate and flushes it before obtaining actual story source/item ownership. A paragraph may additionally select paired AlternateContent ranges through its actual owner. The actual replacement namespace placement and splices precede set_story_source_xml. Only then does it call candidate.reconcile_comment_removal(self), prepare_and_reopen_staged and commit_staged_mutation. Every reached Result failure exits before the final commit. This is a destructive structural route, not a public save or a standalone comments deletion call.

The original receiver and edited candidate are distinct current objects and package states. The additional reconciliation source below is cloned from the original receiver, not from the edited candidate. Equal bytes or shared Arcs do not merge their keys. clone_for_staging at document.rs:29583-29615 clones package/frame values and shares actual model/cache handles according to its existing code. It does not create a completed-work receipt.

## Owner-by-owner two-document reconciliation

At `crates/rdocx/src/comments.rs:4427-4440`, reconciliation first resolves the original and candidate glossary comment owners and refuses if they differ. The ordered owners are main owner, then the optional shared glossary owner. This gives one or two reached owner iterations on a successful route, not a count of all package stories.

For each reached owner, `comments.rs:4442-4450` creates a fresh source clone from before, flushes that source, then flushes the edited candidate. The ordering is source first. A source flush error prevents the candidate flush and both inventories for that owner. A candidate flush error prevents both inventories. These are existing mutable staging operations with no independent rollback promise inside the candidate. The outer public route still withholds its final commit.

It scans source marker inventory, then candidate marker inventory and compares actual per-ID marker counts. At4451-4463, no decrease returns immediately without validating unrelated definitions. A decrease next reads qualified source definition entries. If no actually defined ID decreased, it returns without full ownership graphs. These early-return cases must remain separate reached prefixes, not charged as full deletion validation.

A defined decrease reaches original ownership first and remaining candidate ownership second at comments.rs:4482-4485. Each ownership call invokes the real graph builder, which scans the source marker inventory again and reads actual definitions at4192-4213. Current owner graphs also enforce actual definitions/relationships at4377-4397. The initial cheap inventory is not a reusable completed graph. Partial/ambiguous source deletion or a surviving descendant anchor refuses at4497-4516. Only a nonempty proved removal set calls remove_comment_ids_staged_at.

That removal helper re-reads the candidate ownership graph at comments.rs:4530, refuses an unrelated marker carried by a removed definition, groups actual source spans, sorts and removes contained spans, and refuses overlap before modifying that part. It copies actual current part bytes, drains ranges in reverse, updates commentsExtended when applicable and installs each changed story through set_story_source_xml. Main-owner identifier retirement and owned-empty-part cleanup follow at4591-4601. A later error can leave earlier edits on the unpublished candidate. The outer receiver is still committed only after successful preparation/reopening.

Inventory is actual package work: `comments.rs:3987-4034` resolves current story parts, excludes the separate glossary domain from the main inventory, follows applicable local comments/footnotes/endnotes relationships for other owners and scans every existing reached payload. Dangling story relationships are skipped here for separate package validation. Missing main source and malformed reached markers still error. These are actual owner-resolved scans, not one document-wide model count.

## Finite caller-level count and alternatives

For a fully successful selected route with O actual reconciliation owners, the visible caller edges contain one initial candidate flush, two flushes per owner, and one final preparation flush: 2+2*O explicit flush calls, with O in1..2. Each owner also creates one original-source clone, in addition to the initial edited candidate. This is an exact count of those explicit edges only. It excludes any additional operations inside story-source setters, getters, lower writers, part publication and reopening, so it is not a total emission, parse or transaction bound.

The selected route has one explicit prepare_and_reopen_staged call after reconciliation, and no explicit saved_package, staged_current_output, to_bytes or ZIP export. At document.rs:33078-33128, prepare_and_reopen_staged invokes prepare_staged_package directly, then the existing reopen path. It does not use prepare_staged_output's optional comments .ok() comparison at33064-33076. Public to_bytes instead reaches staged_current_output and that separate comparison at32762-32802. Those alternative public-save edges must not be silently counted in this selected structural route.

The one successful final preparation contains one canonicalize_drawing_ids dispatch, after related-story flush and before cache refresh/final flush at document.rs:33011-33057. Its unchanged shortcut versus canonicalize_all alternatives, repeated opaque leaf calls, drawing scans and debug reference work are the preceding drawing-fanout inventory's separate component. A failed reconciliation reaches none of this final preparation. Flush alone at34200-34222 is a distinct operation and must not be counted as another call to prepare_staged_package or canonicalize_drawing_ids.

Any canonicalizer masked relationship document is yet another actual modified model/current key under document.rs:30215-30246. It is neither this before clone nor the edited reconciliation candidate. Original-key facts cannot be assigned to it by byte equality. No new masked document is directly created by the comments count comparison itself.

## Remaining boundary

Smallest draft direction is a reached-prefix table retaining these actual original/candidate/owner states, the early no-decrease and undefined-decrease returns, repeat graph scans, part-copy edits, one final preparation and its separate canonicalizer alternatives. Count attempts, successes and actual bytes separately. Existing signatures suffice for this accounting description. No new receipt transport, retained completed read, parser shortcut, complexity ceiling or latency improvement is selected.

B1 whole-child emission and mandatory validation handoff, B2 cold typed join/storage, complete B3 structural/raw/note fan-out and receipt lookup disposition, and B4 layouts/qualification/public facts remain unresolved. This one ordinary structural route does not supply maxima for other raw edits, note creation/moves, header replacement, template or debug routes. Their actual predicates and call chains remain separately due. No provider or formal status advances.

Only this preparation review file was written. No source, plan, progress, shared status, target or archive changed. No Cargo, executable, runtime, process or network operation occurred. End of bounded preparation.
