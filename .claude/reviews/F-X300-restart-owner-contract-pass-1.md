# F-X300 restart-owner source-contract review, pass 1

Independent reviewer: cell_picture_review. Preparation author: s96_parallel_readiness.

Result: **1 defect, 0 smells, 0 nits**. The finding is confined to the proposed C representation's concrete owner-check callable. This review does not select V or C, strong or Weak custody, storage, charge, an API migration or a production lease. R and whole F300 remain unclosed.

## Authenticated scope

Read the complete five-file packet `/private/tmp/s961-f300-restart-owner-contract-closure-1`, current F298/F300 contracts and applicable F286 invariants, and the actual restart, model, projection, mutation, writer and charge code. All three manifest members and all 21 external source/binary/evidence pins match their recorded length and SHA-256.

- MANIFEST.json: `8144a93b43608c3d90843c56c34761cee01e5dc21eeca9426931abc32a5f05fc`.
- REPORT.md: `40a84f4c4263ae6892fe04d744e2d5b1e42f1db510a2940a62346c2771ec4bef`.
- SOURCE_PINS.json: `ba79509a7785abffde49e4ac7e6c1a91569e1b88049c7bba834f6fde58544868`.
- PRIMARY_DOCS.json: `a73ba85275ddbae94445362d95411df9bb43c4a579bd8b490e12bca689b33226`.
- SEAL.json: `fec20fee45d0d6de37db268b77a47eb6c7c5d32063ddb0893058bfd4ee929337`.

Actual Engine source is `ad3168433d28927f90f288a8bfed392fff80b8c9a6f806781d3a79172837417b`. Actual Native document source is `cc930687f388b6ea815a50a6b886271ebb58f19799549de1781c85af8900a8b3`. Current F300/F298/F286 plan pins are respectively `426b89dfae15b5c39c51b09614c54c2a2eac69882bbe016425992bd60e0cc56f`, `d5fdc1cef67545ea8bac80692a197832d6e37408e684289c3dc6026b0f2234dd`, and `19bd9591d224de1caf526e499f9a2ee0b99ff69373b3406bd6c61fd861fc7ac6`.

This is a new R-only review. It does not repeat or extend the prior clean F/I/T/SA partial review.

## D1. The C branch loses the owner handle required by its specified check

**Citations:** `/private/tmp/s961-f300-restart-owner-contract-closure-1/REPORT.md:32`, `:38-40`. Existing erased-owner seams: `crates/rdocx-layout/src/engine.rs:3526-3537`, `:3569-3586`, and `:3717-3728`. Existing enum shape: `crates/rdocx-oxml/src/document.rs:9871-9876`.

C puts the real shared allocation outside the enum as `Arc<BodyContent>`, retaining the enum's boxed payloads. The proposed `same_writer_owner(&self, content: &BodyContent) -> bool` receives only the dereferenced value. It cannot inspect the current outer Arc, downgrade it for key creation, or pass it as the second Arc to the specifically required `Arc::ptr_eq` comparison. Upgrading the retained Weak supplies only the retained side. The current matching and identity/constructor seams also accept `&BodyContent`, so merely invoking the proposed helper from those unchanged signatures does not restore that owner authority.

V differs: its hypothetical enum variant contains the payload Arc, so matching the enum can expose that handle. The same callable cannot be claimed closed for both shapes as written. The [official Arc::ptr_eq API](https://doc.rust-lang.org/std/sync/struct.Arc.html#method.ptr_eq) takes two borrowed Arc handles.

Before adopting C's composition, specify the exact retained-current-owner parameter and threading through successful writer/key construction and all matching sites, or explicitly leave C outside this callable claim. A different checked live-allocation predicate would need its own exact proof and signature. This finding does not assert that C is impossible or select a migration. An equal reconstructed owner, newly allocated Arc, integer address or shadow registry would not satisfy the present contract. No implementation or remediation was performed in this pass.

## Other assessed categories

1. **Writer and failure authority: 0 additional defects.** `engine.rs:3717-3728` uses the actual fresh default CT_Document single-block publication writer, not an original source slice. `:3662-3709` retains operation-local Computed/Unserializable behavior, and `:3581-3606` can still reject paragraph note extraction after writer success. The proposed key is explicitly success-bound to this postprojection value, preserves fingerprint-first ordering and permits the old writer on every miss. It does not assert XML Source credit. The unchanged writer validates actual model resources at `crates/rdocx-oxml/src/document.rs:14042-14065`. Model maxima at `:1490-1611` use local traversal state. Nothing here approves skipping private work outside the proposed plain domain.

2. **Plain-domain closure: 0 additional defects.** The conservative predicate at packet `REPORT.md:54-59` covers the actual CT_P and CT_R side fields at `text.rs:17196-17227` and `:9642-9657`. Text payloads contain only owned text and preserve-space state at `:1671-1674`. Its table/row/cell restrictions cover the actual declarations at `table.rs:3366`, `:2890` and `:2399`. Properties, Fields, raw capsules, revisions, controls, drawings and notes decline to the unchanged writer. This is a prospective sufficient subset, not proof of activation, broader source eligibility or completed restart support.

3. **Projection and lifecycle: 0 additional defects.** The identified Native model clone, header inheritance, physical drawing binding and semantic projection are real at `crates/rdocx/src/document.rs:52393-52444`. Physical binding scans actual owners/source before projection at `:19637-19680`. Engine admission precedes semantic needs-projection inspection at `engine.rs:13924-13963`. Its mutable projection at `:14194` currently receives ordinary mutable body values. Read-first/change-only COW is proposed future implementation work, not an existing invariant. The report correctly keeps actual source/error order, changed projection negatives, postprojection identity and observed identity survival pending.

4. **Weak, strong and COW facts: 0 additional defects.** The [official Weak documentation](https://doc.rust-lang.org/std/sync/struct.Weak.html) distinguishes dropped values from retained allocation backing. The [Arc make_mut documentation](https://doc.rust-lang.org/std/sync/struct.Arc.html#method.make_mut) confirms Weak dissociation when the sole strong owner mutates, and get_mut's stricter uniqueness condition. The fetched primary pages identify 1.99.1. They are not pinned 1.97.1 library source or allocator-layout evidence. The proposal preserves that distinction. A call-local upgrade, real production Weak and retained strong root have different effects and cannot be hidden behind a zero-memory claim.

5. **Charges and cache admission: 0 additional defects, expressly unresolved.** `engine.rs:8164` charges fixed restart-entry capacity and retained identity/note allocations. Aggregate admission at `:6833-6867` combines actual live/pending cache charges. Inline optional handles can change entry size even when empty. External metadata, live/dead Weak backing and strong retained payload require their own charge and lifecycle closure. Packet `REPORT.md:89-98` states these gaps and leaves placement/formula unselected. This review does not approve slack admission, an inline layout change, dropped payloads, raised caps or a free unactivated key. Transfer, clearing, pending admission and last-owner behavior still need exact chosen implementation proof.

6. **F286 and delivery boundaries: 0 additional defects.** Packet `REPORT.md:93-103` keeps all original omission/equivalence/history/calibration obligations and the genuine complete F300 provider gate. A new ordinary restart root must appear in the composed graph and no-Weak/COW controls. The 28-ID and 302-byte failures remain failed. Existing source fact review supplies no ordinary/private equivalence, last-owner observation, RSS savings or completed F306 provider.

## Handback

D1 prevents treating the C callable composition as closed. Independently of D1, the packet itself leaves representation, charge/location, projection implementation and actual semantic/work/lifetime proof unresolved. They remain approval blockers rather than silently selected alternatives. F300/F298 stay drafts and Q07 is unanswered.

No product program, fixture, generator, test, compiler, import, serialization, oracle, measurement or native app was executed. Only source/file analysis and official primary-document reads were used. Only this new private review artifact was written. No canonical, source, plan, tracker or candidate file changed. The review ends here.
