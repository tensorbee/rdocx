# F-X355, Q559 body-control callable contract, pass 1

**Reviewed**: Finite proposed Q559 inventory, with preceding body-control/CURRENT-versus-ORIGINAL trace, retained signatures and current registration as context.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Scope and independence

q511/Root authored the proposed inventory. I did not author it. My earlier finite body-control trace review and planning recommendation supply context only and are not independently recertified here. Read applicable current-design and full-domain/two-domain handovers, current progress, the preceding capture-domain distinction and final proposal. Historical handover status and signatures remain historical rather than competing selected APIs.

Ordinary Rust source was read to check public type visibility, private path grammar and recursive emission. No source, plan, progress or shared/status record was changed. Only this review was written. No runtime, script, controller, process record, held tree or stopped alias work was accessed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Inventory and callable returns

The proposed inventory is internally consistent: three public types are ParagraphSourceRoot, ParagraphPublicationTarget and retained ParagraphRootPublication. Two existing proposed reader methods change their inner payload to Vec<ParagraphSourceRoot>, the other five selected methods retain their signatures, and the one new substantive locate method yields eight methods total. The proposal explicitly supersedes the older row representation only after assessment and INT selection. Hidden documentation is not treated as a SemVer exemption. Sources: `.claude/plans/F-X355-design.md:561`, `:564`, `:584`, `:597`, `:604`, `:608`.

Both ordinary and scoped readers still return their actual model in the outer Result, with new observation metadata in the inner Result. The proposal does not add another reader or public Source/context/error carrier. Earlier Q430/Q436 priority and full-root success requirements remain, with actual new-domain observation timing expressly unresolved. Sources: `.claude/plans/F-X355-design.md:493`, `:499`, `:597`, `:604`, `:608`, `:616`.

## Borrowed lookup and authority

locate ties returned Weak/range references to the row borrow and the publication target to the independently supplied current BodyContent borrow. There is no borrowed temporary or forced path clone in that signature. Its substantive traversal can follow private WordBlockComponent kinds through the current model, with absent/mismatched routes returning None. Those existing private paths record actual successful insertion and include control/table/cell transitions. Sources: `.claude/plans/F-X355-design.md:584`, `:610`, `crates/rdocx-oxml/src/text.rs:15032`, `:15035`, `:15066`.

The signature deliberately does not certify the supplied root's valid COW succession. Native must retain that distinct before/after relation. Original input range, CURRENT capture windows, successful insertion and the new row do not establish one another by equality or ordinal. The remaining Field-independent birth/capture transport is explicit, rather than assumed from the existing Field-origin map channel. Sources: `.claude/plans/F-X355-design.md:540`, `:542`, `:544`, `:546`, `:610`, `:616`.

## Whole-control target and limits

The borrowed ControlParagraph target contains both the actual outer control and paragraph. These are public concrete types, while the route remains private. For a top-level BodyContent::ContentControl, the contract requires whole outer-control emission and a unique actual paragraph invocation within it. A nested control must not replace that outer target and omit its lexical frames. The recursive writer already reaches paragraph, table and nested-control consumers with the same work/emission operands. Sources: `.claude/plans/F-X355-design.md:577`, `:612`, `crates/rdocx-oxml/src/content_control.rs:1217`, `:1305`, `:2943`, `:2945`, `:2954`, `:2973`.

Pointer comparison is restricted to selecting a proved live invocation after membership/uniqueness, not discovering original correspondence. A control under another top-level root remains outside this finite extension until its whole-root target contract closes. The proposal does not silently advertise all A5/A6 domains as covered. Sources: `.claude/plans/F-X355-design.md:612`, `:616`.

## Cost, error and qualification boundaries

Borrowed lookup need not allocate solely to return its references, but actual traversal and row/path storage are not free. Width/reserve/copy/peak, metadata failure timing, invalid lookup, COW handback and complete nested writer transport remain named obligations. No constant-time lookup, fresh input/Source authority, Field credit or renewed materialization funding follows from the row. Existing None/RawXml fallback and ambiguity/error/admission requirements remain. Sources: `.claude/plans/F-X355-design.md:614`, `:616`, `:528`, `:511`.

The Q559 registrations describe a proposed three-type/eight-method extension and explicitly withhold availability and implementation approval. They agree with the final proposal. Sources: `.claude/plans/F-X355-design.md:556`, `docs/sprints/CURRENT_SPRINT.md:3723`, `docs/sprints/BACKLOG.md:3776`.

## Not found

No additional inventory contradiction, lifetime mismatch, public private-type leak, authority shortcut or unsupported full-domain readiness claim was found. This finite algorithm can be assessed coherently without demanding an implementation in this review. Actual source/borrow/error/work and representative qualification, wider B1/B2 and formal/final gates remain open. Review ends here.
