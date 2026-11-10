# F-X286, ordinary producer consistency design investigation, pass 1

Read-only candidate investigation. No source, Normal implementation, comparator, fixture, generator, runtime, compiler or tracker was changed. No ordinary repair or contract amendment is selected.

## Bounded conclusion

The earlier Body-route proposal remains a plausible internal binding representation change, with unclosed consumer proof. It cannot currently be recommended as a closed amendment that resolves both F286 failures while preserving all existing public output, first-error, resource and held-identity behavior.

Three separate obligations must not collapse into one: internal binding Body route representation, context-sensitive publisher behavior, and Native LocalCell allocation-custody admission with byte-distinct fallback output. Uniform internal Body routes could address the first. They do not establish the other two. The actual28-difference and LocalCell raw302-byte failures remain unchanged.

## Authority and current source

Consumed the approved `.claude/plans/F-X286-design.md`, latest worker seat-return checkpoint, prior Owned investigation, and the retained ordinary-body-route proposal. The proposal's canonical retained report is `.claude/scratch/S96.1-design-inputs/memory-bridge/ordinary-body-route-investigation-1/.claude/reviews/F-X286-ordinary-body-route-consistency-investigation-1.md`, SHA `3e24066dec86a784e6d4f5a1192aed38542476b0ce684966cadafd70c028691f`. Its original conclusion was plausible but unselected, with missing Native-bound escape proof. That conclusion is not silently upgraded here.

The distinct LocalCell investigation is reused at `.claude/scratch/S96.1-design-inputs/memory-bridge/local-cell-adapter-source-investigation-1/REPORT.md`, SHA `cd8eda1100d52996057a3ba4ea2e838ab947c74d0c87db43717c08b4e4913ee0`. Its actual raw failure and history analysis are not rerun or reinterpreted. The current Owned adapter report is `.claude/reviews/F-X286-owned-body-fingerprint-adapter-investigation-pass-1.md`, SHA `3abc791ae1e725d74f83467000f429275fe8ad532e5187502aba4af9626ab5ef`.

Public API source below is the canonical working tree at HEAD `b2ddab795cbd3108c00cec322212f0e066cb55cf`. Binding sources retain the earlier proposal's exact hashes. Current private qualification remains separately pinned to Source16 manifest `05c50e1638cda8ed3a2751e69aece0fc59fd1dfbf147f4f609e52d77f2b010f1` and patch `3acda926e244010db15dede6f74b112c1bb2bd056130e55d9a583bebceff8cf4`. Public canonical citations are not presented as a new private build.

| Current canonical file | SHA-256 |
|---|---|
| crates/rdocx/src/document.rs | `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8` |
| crates/rdocx/src/lib.rs | `40b82abb9addcbdf5025651a6122da139c29eef3fc54f3cee962edce701b8931` |
| crates/rdocx-py/src/document.rs | `c2979bd93d7e8deeaa0c48a2da0b8ccf6e4883f69f997d060f088aeeb618e5d9` |
| crates/rdocx-py/src/paragraph.rs | `6c3d87fe7482c9a1de35146aa6bffac21b06d1fd99993b3d95f76cbd336bb4f1` |
| crates/rdocx-py/src/table.rs | `b3e9be2dbee1db5be29329e32c32030b618d12f24ef0f962ee92b46a174e2756` |
| crates/rdocx-py/src/run.rs | `fd0d992e98892896e359ab0e267dadaa2ed66a7a308c0aa1aa100c696f393361` |
| .claude/plans/F-X286-design.md | `48950b57917360da515b567742890c2aa6e7a7b152e7a5f109e6ce7a39e6a187` |

## Public versus internal identity

`StoryId` and `ContentLocation` are public Native types re-exported at `crates/rdocx/src/lib.rs:75` and `:84`. Their fingerprint-bearing Eq/Hash/Debug implementations are part of observable Rust values, even though the fingerprint field lacks a public getter. `crates/rdocx/src/document.rs:1248` and `:1304` derive those operations. Public `Document::stories` at `:30901` returns real physical fingerprints. Public StoryItemSnapshot.location at `:1818` exposes a ContentLocation. The operative location type here is ContentLocation, not a separate discovered StoryLocation type.

The strict consumer at `crates/rdocx/src/document.rs:31011` rejects a stale physical fingerprint. `StoryId::new` at `:1262` deliberately creates an unfingerprinted checked-lookup identity, and its documentation requires actual discovered identities for mutation. Zero cannot become a wildcard. Neither all Native Body snapshots nor these public equality/stale contracts may be reclassified as internal binding bookkeeping.

A different distinction exists inside Python. `crates/rdocx-py/src/document.rs:1107` exposes Story kind/part/owner index plus private causal binding, without a public fingerprint field. Its native_story at `:12465` first validates ownership and obtains a fresh actual Native identity. Its native_location at `:12591` retains owned-item and explicit numeric-selector revision checks before constructing a fresh location. ParagraphLocation at `crates/rdocx-py/src/paragraph.rs:175` and TableLocation at `crates/rdocx-py/src/table.rs:89` similarly refresh Related routes through actual Document::stories before Native reads or edits. The table cell constructor at table.rs `:1991` explicitly handles an unfingerprinted inventory Body route by refreshing it before Native cell access.

These concrete paths support a bounded internal-route candidate. They are not exhaustive proof that every indexed location reaches every Native consumer through such a refresh. Retaining that distinction avoids both an unjustified public API change and an unjustified safety claim.

## What the Body-route candidate could and could not do

A precise candidate invariant remains: newly published internal binding Body owner addresses and Body paragraph projections use the same checked-lookup representation, retaining actual part, owner index, kind, path and end state. All non-Body identities remain physical and exact. Native snapshots, physical joins, Source readers, public identities, contexts, errors, scope selection and collector values remain otherwise unchanged. This would be an ordinary producer change in both Normal and omission, not collector normalization or a private zero substitution. It is not approved here.

Its concrete production seams are full owner construction at `crates/rdocx-py/src/document.rs:5997`, address construction at `:6014`, and full projections at `:5338`. Any representation decision must happen after all authority-bearing physical joins. It must also close detached-table construction at `:7383`, local graft placement and all subsequent index publication, rather than changing one full inventory return. FormSources at `:4985` carries actual raw XML and multiplicities under complete route keys. The address conversion must not run before its source collection or alter ambiguity handling. These remain the earlier proposal's concrete proof gaps.

Such a candidate would make the stored Body identity representation consistent. It does not reconstruct omitted historical BodyItemContext or establish equal branch-dependent work, first errors, resource verdicts and publication decisions. Canonical F286 plan `:242` includes those decisions in mandatory state, and `:265` expressly refuses to infer equivalent fallback from fresh current facts. An internal route repair cannot be treated as proof that the existing context guard has become unnecessary. The observed changed-context case must remain a discriminator after any future representation repair.

The ordinary debug proof at `crates/rdocx-py/src/document.rs:5951` explicitly sets aside Body fingerprints. Its existence explains the old implementation's representation distinction. It is neither the proposed production implementation nor permission to weaken the F286 raw comparison.

## Why this does not close Native LocalCell

The retained LocalCell report at `:36` records actual same-operation Normal878 versus omitted1180-byte main parts. The302-byte namespace insertion is a real public serialized output distinction, not an internal binding route string. Public snapshot XML at `crates/rdocx/src/document.rs:1843`, Document.part_xml at `:43229` and serialized package output make those bytes observable. Uniform Python owner keys cannot alter this Native publisher result.

The current Native certificate remains explicit at `crates/rdocx/src/document.rs:7893`. At `:7926` it tests the earlier classified allocation and ordered declarations. The public, though doc-hidden, direct_body_table_cell_candidate at `:40058` returns None before invoking the callback when that certificate does not apply. On success it invokes the callback at `:40089` and validates actual candidate resource limits at `:40096`. Commit at `:40105` asserts the same custody. These are externally callable functions on the exported Document type, not wholly private cache machinery.

The ordinary regression at `crates/rdocx/src/document.rs:93040` specifically requires same-byte package allocation replacement to remove eligibility and actual reopen/flush to establish eligibility. Replacing that history-sensitive predicate with fresh owner-free classification changes Some/None admission and potentially callback/error order. It is not merely changing a storage layout.

The real Related fallback is also substantive. `crates/rdocx/src/document.rs:37265` reads the checked paragraph, invokes the callback and replaces through a ContentFragment. `:35169` promises preservation of the surrounding source. At `:35217` the replacement is admitted for insertion and at `:35232` its destination namespace scope is closed before source publication and checked reopening. Removing declarations solely to make the package comparator agree would change that source writer. Forcing all calls onto the direct route would change the certificate contract. Forcing all calls onto the fallback would change the retained Normal output and cost/error path. None is justified by Body identity consistency.

## Missing closure and decision

No single minimal ordinary producer repair is established that closes both failures under the stated preservation constraints. The following are separate technical blockers, not new test campaigns or requests to reopen accepted scope:

1. Close the internal Body route's Native-bound escape and every producer/projection/index seam while leaving public Native fingerprints strict. Existing refresh examples are insufficient as exhaustive proof.
2. Prove the remaining context-sensitive branch behavior preserves first error, resource verdict, Source reads and held identity without restoring omitted context or changing Normal guards. Raw route equality alone cannot answer this.
3. Supply a Native same-operation publisher mechanism that produces the exact existing Normal bytes for every admitted history while retaining current callback, certificate and namespace/source contracts. The inspected Body-route mechanism supplies no such mechanism.

If a later proposal intentionally chooses different Native admission or serialized output, it must identify that concrete public behavioral delta and revise the relevant approved contract before implementation. It cannot be described as preserving existing output or as an internal-only repair. No such alternative is selected, and no user policy question is invented or sent by this report. Routine technical design can continue only when it supplies the missing mechanism/proof. The current failure does not itself authorize an output change, new retained authority or waiver.

Existing mandatory comparators, all failed receipts, the unqualified BindingPieces/LocalCell outcomes and held combined modes remain unchanged. No full equivalence, NativeAll/PythonAll, history, calibration, final-source or RSS credit is claimed. Root retains source, contract, tracker and acceptance ownership.
