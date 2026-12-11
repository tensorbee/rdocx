# F358 Q458 bounded projection contract pass 2

Defects: 1. Smells: 0. Nitpicks: 0.

The direct-run visibility correction is exact. The related cross-module owner-entry budget obligation remains undeclared, so the exact bounded callable contract is not yet closed.

## Finite scope and authentication

Model authored the original proposal and this correction. I authored neither. This pass consumes the unaffected pass1 assessment rather than repeating its semantic/source conclusions. Adjacent Ruby/F362 authorship grants no provider or implementation credit. Only this report was written. No source, scratch, plan, status, live/private tree, target, Rust, network, old records/probes or held-tree access occurred.

Authenticated all9 revision2 members under manifestd8c8d7a99cc377ccf5ef5db6191489da79654e77510fa0e951b73511fe4775ac. BEFORE-CALLABLES is the original a10cc5cc image. The full forward/inverse differences exactly match the before/after images. CONTRACT and CONTROLS are byte-exact copies. All5 original proposal members and all21 parent barrier members remain unchanged. Sources: `.claude/scratch/F-X358-q455-epub-measurement-source-prep-20261121/bounded-projection-contract-revision2/MANIFEST.json:1`, `PROOF.json:1`, `FORWARD.diff:1` and `PINS.json:1` in that packet.

The sole signature edit makes visit_cached_run pub(crate), retaining its actual run borrow, target, depth and ProjectionStop return. This provides the previously missing direct CT_Sdt Run handoff without exposing plan fields/constructors or adding an external API. The appended explanation says exactly that. Sources: `.claude/scratch/F-X358-q455-epub-measurement-source-prep-20261121/bounded-projection-contract-revision2/CALLABLES.md:150`, `:243` and `FORWARD.diff:1` in that packet.

## D1. No declared sibling-callable guard before owner descent

The contract requires an actual visit before every accepted-owner descent and depth/visit checks before recursive entry. Those checks must cover an empty control/revision chain as well as a chain that eventually reaches a Run. Sources: `.claude/scratch/F-X358-q455-epub-measurement-source-prep-20261121/bounded-projection-contract-revision2/CONTRACT.md:29`, `:33` and `:41`.

The proposed plan's budget remains private to text.rs. AcceptedRunOutput exposes data variants, but declares no owner-entry budget operation. Its only crate-visible plan method is visit_cached_run, which requires an actual CT_R. The sibling CT_Sdt/CT_Revision methods receive only that output enum. A pub(crate) type does not expose its private budget fields. The paragraph-only text entry cannot guard arbitrary sibling control recursion. Sources: `.claude/scratch/F-X358-q455-epub-measurement-source-prep-20261121/bounded-projection-contract-revision2/CALLABLES.md:115`, `:138`, `:150`, `:173`, `:185`, `:190` and `:197`.

The actual frozen control walker invokes revisions at1919 and recursively invokes a nested ContentControl at1932. These branches can reach further controls, or end with no Run at all. Thus guarding only visit_cached_run is too late or never occurs. The existing revision walker also may return without a paragraph/run. Neither the correction paragraph nor the existing declarations supply a callable for charging those owner entries and checking the caller's actual limits before recursion. Sources: `.claude/scratch/S96.1-restart-20261116-1/SOURCE-OVERLAYS-CP148/F358/files/crates/rdocx-oxml/src/content_control.rs:1919`, `:1930`, `.claude/scratch/F-X358-q453-B1-html-source-revision2-20261121/prepared/crates/rdocx-oxml/src/revision.rs:908` and revision2 `CALLABLES.md:243`.

Declare the substantive shared owner-entry route and exact budget/depth handoff before selecting source. It may be a crate-visible plan/output operation that checks and charges the real owner before descent, or an explicit text-module entry that owns the actual bounded owner recursion. It must cover empty/no-run chains, preserve one global budget and define the depth carried into and back from nested calls. Keep legacy Paths free of the new limit/error behavior. Do not expose all budget internals by implication, fabricate an empty Run/paragraph, reset limits per owner or postpone checks until a descendant emits text. This is one surviving cross-module bounded-callability obligation under Q458, not a compiled-source failure or an assertion that the unchanged semantic policy is wrong.

## Disposition

Retain pass1's unaffected assessment and all explicit producer/fallback/classification, borrow/type/capacity, old-getter, Source/resource and full B1-B4/formal/final gates. Correcting direct-run visibility alone supplies no proof for owner-entry enforcement. No API/source approval, implementation, test outcome or runtime result is established by this finite pass. Sources: revision2 `HANDOVER.md:9` and `CONTRACT.md:85`.
