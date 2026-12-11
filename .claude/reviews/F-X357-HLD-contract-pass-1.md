# F-X357 HLD and API contract aspect, pass 1

**Reviewed:** Owned changes in the four FIXED HLD files against the ten actual Rust images and sole governing plan in worker357 `.claude/scratch/F-X357-whole-working-freeze2-20261128`. All 46 members authenticated under manifest `fb475b2029beb772812d7713b7562a9e749409fd1a1f3e5111b8fe867b51388d`. This independent documentation/API aspect does not replace the separate full working microscope. Citations below refer to the packet's FIXED images unless stated otherwise.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. No cross-document/code inconsistency established in the owned hunks.

## API and publication contract

`docs/hld/10-bindings-spec.md:1781` names the actual opaque module path `rdocx_oxml::styles::StylesPublicationPlan`, with the real owned-Vec plus fallible-ranges tuple. The implementation has private fields, no added Clone/Default or public literal constructor (`crates/rdocx-oxml/src/styles.rs:19`), the exact consuming tuple at line 329, and the actual CT_Styles method at line 7302. Existing lib.rs exposes the styles module without a new plan re-export at the crate root. The HLD does not promise one.

The Core QName path and return type match `crates/oxml-core/src/xml.rs:339`. Its existing implementation body is unchanged apart from public visibility and explanatory documentation. The function borrows a lexical prefix and validates the existing QName grammar, without namespace resolution or a new XML payload validator. Core's existing public xml module supplies the documented export path.

The selected-root producer exception in `docs/hld/04-opc-and-packaging.md:2563` agrees with actual unit/property qualification and omission planning. Original producer declarations and provider closures are both eligible, with exact prefix plus decoded URI equality. Empty Style headers participate through genuine unit proof. Required rebinding, default/reset/shadow distinctions, one XML-S separator, exact other bytes and raw/foreign/unselected/earlier-owner exclusions remain explicit. No generated-origin inference, raw QName ownership or new reader permission is claimed. Ordinary fragment and Source routes remain conservative.

## Readers, metadata and lifetime boundaries

`docs/hld/03-architecture.md:48` describes the active family/schema/parent-generation/item row vector and the actual grouped-LAST, scalar-FIRST, vector and clear/no-assignment policies. The independent unit read and source/copy correspondence remain the authority, rather than model equality alone. The backlog's 165-field inventory explicitly excludes inventing an owner for a field without an emitter (`docs/hld/14-development-backlog.md:9898`). It is not a promise that every raw field has a positive root.

The one-attempt and one-or-two-reader wording is local to complete style/default qualification. Actual identical view/context shortcuts and separate selected-reader paths are visible at `styles.rs:713` and line 789. Temporary observations drop before the next reader, temporary models before the next unit, while context stores namespace facts rather than model caches. The text expressly includes other actual nested reads and scratch work and does not generalize this to a global one-read or constant-memory theorem.

The extra selected cached-table read is explicitly described in HLD03. Its actual producer writes the old raw bytes first at `styles.rs:4957`, then invokes observe_cached_style_table_copy at line 4964. That helper performs the real complete reader, typed correspondence and local drop at line 7901. Unsupported input declines optional membership. The HLD does not claim this additional reader or its temporary model, namespace scope and projections are free.

Failed-capture subtree retirement, frame restoration and existing pending preservation match the source. The selected owned buffer remains separate from planning Result, allowing Native's old stages to retain priority. The HLD correctly keeps genuine IO, coordinate, phase and original-path failures separate from optional alternate-view decline. Added metadata allocation failure remains fallible rather than success-on-refusal or a quota extension.

## Native composition and current intent

HLD03 and HLD04 describe actual conservative writer/root replay/read/proof/classification before compaction. That order matches Native `crates/rdocx/src/document.rs:34282` onward. Full compaction rereads its actual final bytes. Append compacts only wholly contained new suffix ranges, proves the actual suffix-compacted reference, constructs the original-prefix/tail append and performs its actual final reread/equality check at line 34390. The final read supplies the cache model, with no emitted-model snapshot for a reconciled append. Existing conservative fit and scope restrictions remain explicit.

The documented no-op/cache and constructor behavior preserves the actual infallible signatures and checked expect boundary. Compatible construction uses the existing real styles serializer expect at `document.rs:10552`. Minimal construction does not gain a fake preexisting styles cache. New source, cache or observation facts are not described as Source/Field authority.

The four owned hunks state current architecture and acceptance intent, rather than narrating compiler failures or findings. HLD14's local/final separation remains explicit at line 9920: meaningful fault policies, full microscope and scoped checks still precede completion, while integrated deterministic49 XML/render, declared sample deltas, Word/schema, installed-binding/resource, controlled CI and SemVer/version/review/close obligations remain. No baseline re-recording or final acceptance is implied by local observations.

F399's separate existing PPr/section relationship-context reader repair is not claimed as part of F357. The HLD wording stays with actual admitted producer paths and does not say that independent reader-domain gap has been fixed. Unrelated newer canonical HLD additions outside these owned hunks remain an integration reconciliation responsibility, not a defect in this old-Base worker snapshot.

## Limits

This report establishes documentation/API consistency for the immutable owned changes, not compile success, mutant kills, installed binding execution, Native oracle acceptance, resource bounds or whole feature completion. The separate full source reviewer must consume it alongside its own implementation assessment. Actual proof of pending gates remains separate.

Only this review was written. No source, documentation, compiler, product, target, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
