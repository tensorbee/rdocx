# F-X381, product applied source, pass 1

**Reviewed**: frozen ProductSource1 against Source3 and the complete current Base diff. Four dirty feature files against Base,2885 additions/7 removals:328 additions/7 removals in comments.rs,453 additions in field.rs,1837 additions in document.rs and267 additions in Python test_core.py.
**Verdict**: 5 defects, 0 smells, 0 nitpicks.
**Recommendation**: remediate the five concrete source paths before compiler scheduling. Preserve the original banks and qualified OLD epoch. No fixed result or feature acceptance is inferred.

I authored none of F381's implementation or capture. I read the approved plan1673edf5, current progress, ProductSource1 handover and complete three-file delta, actual provider/caller code, OLD Native2 handover and independent evidence review. Product citations refer to the frozen `rdocx-s961-f-x381-codex` worker. Only this Root review is written. No compiler, product runtime, formatter, helper import, target, source, progress or scratch write ran.

## Defects

### D1, selected ownership ignores colliding unselected paragraph owners

`crates/rdocx/src/comments.rs:4602`

The new selected projection records unselected paragraph identities at4555, then skips those definitions before building/checking selected paragraph ownership at4602-4627. It never rejects overlap between unselected_paragraphs and the selected terminal or parent-paragraph keys. A selected root and an unselected definition can therefore share a case-equivalent paragraph identity, while a single commentsIds row naming it is accepted as selected ownership. Parent linkage through the same shared paragraph is also ambiguous.

The ordinary selected importer does not establish the missing uniqueness. selected_fragment_comment_ids at2787 uses the included definition/parent relation to choose its closure, and the completed allocation map covers that selected closure. An unselected independent root with no companion row need not enter it. In the new graph projection, the ambiguity is then deliberately skipped. The old full graph path would inspect both paragraph owners, while the new selected path falsely qualifies the selected modern row.

The contract permits skipping unrelated unselected rows, but requires rejecting ambiguity that can affect selected linkage. Check selected paragraph/parent identities against other physical definition owners without turning this into package-wide unrelated-row validation. Retain positive unrelated distinct identities and add case-equivalent overlap negatives with unchanged source/destination/live state. This is a source-established path, not an executed reproduction.

### D2, repeated scoped copies cannot resolve already published modern-part Source

`crates/rdocx/src/field.rs:10518`

The factory's new metadata at `crates/rdocx/src/document.rs:1637` retains the current document's modern-part Arcs. The late source lookup nevertheless calls only lineage.original_part_source. That helper at `crates/rdocx/src/template.rs:605` requires identity with an Arc in the frozen original_parts inventory.

After the first successful modern publication, the importer installs a new part Arc and registers its actual Source in evaluation.sources.related at `crates/rdocx/src/field.rs:10654`. A subsequent copy obtains that current Arc from the same mutable candidate. It is no longer a frozen original Arc, so this source lookup returns None and raises `modern comment original Source is unavailable`, despite the same operation holding the real published Source. This blocks the required repeated Source route independently of Q1603's later ordinary ownership frontier.

The existing TemplateMainWriter::take_related_source at `crates/rdocx/src/document.rs:12300` understands current related storage plus its operation-owned Source before falling back to the original lineage. The new code uses that mechanism only for the destination later, not for this current source operand. Retain and resolve the actual current source through its existing owning operation at the late point, without early acquisition, equal-byte fallback, fresh Source permission or a synthetic original Arc. Cover repeated modern copies and source/destination sharing the current part, with exact cache/lifetime and old-error behavior.

### D3, preserved root payload relationships are neither transported nor qualified

`crates/rdocx/src/field.rs:10569`

Explicit relationship discovery and copying scan only each selected row's xml. Fresh-container composition at `crates/rdocx/src/field.rs:10416` also preserves the source wrapper and all unknown root payload outside those rows. A root attribute or unknown direct root child bearing a qualified relationship id is therefore retained without its actual owner-local relationship being copied or rewritten. For example, a supported internal hyperlink r:id on that retained payload survives in the new modern part while the part's destination .rels lacks that edge.

The existing-container case has a related authority gap. At `crates/rdocx/src/field.rs:10482`, byte-identical stripped envelopes are accepted as equivalent. The same root rId spelling can resolve to different targets under the two actual modern-part owners. Raw envelope equality alone does not establish that the source root payload's relationship meaning is preserved by retaining the destination envelope.

The approved fresh opaque-root positive and the general owner-local relationship rule require handling all actually retained relationship-bearing payload, rather than only the selected-row subset. Use the actual modern source owner and existing copier/policy for supported retained root references. Any claimed equivalent envelope must include actual relationship authority. Preserve unrelated destination users and the existing General/rich external distinction. Add fresh and existing-envelope partners with equal rId spellings but distinct actual targets. Do not silently discard root payload or manufacture global id identity.

### D4, new container offsets omit the existing UTF-8 BOM displacement

`crates/rdocx/src/field.rs:10267`

fragment_modern_container indexes the original xml using raw NsReader buffer positions at10267/10271 and the row read-to-end position. The existing qualified row reader uses story_xml_source_displacement at `crates/rdocx/src/comments.rs:4013` for precisely this reader-to-original-frame distinction. The existing F309 original-BOM row control at `crates/rdocx/src/comments.rs:8784` fixes the expected original coordinates.

For a valid BOM-prefixed modern part, the new layout's rows/root bounds are displaced from the original byte frame. Fresh composition compares those layout row spans with the correctly displaced qualified selected spans at `crates/rdocx/src/field.rs:10424`, so selection no longer matches. Envelope draining and container insertion also use wrong offsets, potentially deleting wrong bytes or rejecting a valid self-closing destination. A valid input encoding must not lose selected rows or become malformed through a new coordinate scanner.

Keep all new container positions in the same actual original-byte frame as qualified rows and Source slices. Add BOM/no-BOM source and destination partners, including nonempty rows and a self-closing destination, with exact retained bytes and saved/reopened selected graph. No runtime was executed to establish a new output result in this pass.

### D5, inactive modern transport validates unrelated destination rows before proving demand

`crates/rdocx/src/comments.rs:1376`

The method returns early only when selected ordinary comments are empty or both source modern relationships are absent. With selected legacy comments and valid modern rows owned exclusively by an unselected source thread, the selected graph can contain no modern rows to copy. The destination durable scan still runs before rows are selected at1411 onward. It can reject an unrelated destination modern row for missing/invalid durableId at1386-1394 even though the eventual parts vector would be empty and no modern part should change.

The old ordinary import prefix does not require that destination modern validation. The contract explicitly limits new demanded modern checks and says a present part with only complete unselected rows does not cause copying or synthesis. This new unrelated error therefore changes the no-selected-modern path rather than preserving legacy absence.

Establish actual selected modern demand before inspecting destination durable allocation state. Keep the zero-selected ordinary fast path, selected legacy plus unselected-modern-only positive, and an unrelated malformed destination partner distinct from genuine selected-modern refusals. Preserve the old ordinary Result and atomicity, without treating an unrelated invalid owner as authority for new modern work.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Authentication and preserved scope

ProductSource1 MANIFEST24 is SHA-256 `e5192f7993a32f7f10f4c0dd355fc0f279163d65fa801656e780ef047b4f4af0`. All24 payload lengths/hashes independently match. HANDOVER is `df4fee10c89e786f1afdd35cc13db1263dd82c3c7140179f4da67b21aa165e11`. All355 current source and30 configuration guards match, and current progress equals its saved afterimage. Branch remains work/f-x381-codex at Base `ac8f0a94e410041c11ef2f0b9e2f33b67271baa5`, with the acknowledged integrated F378 provider.

Current comments.rs is `103a1d20e0df21c3830788e8670f1ec21b7c2793ecae76de4485c16e7906e30f`, field.rs `830036b5379cc1111e90380d032a27de3a7ab2352d85f5b1a39c46140d02b55a`, and document.rs `bdfc0d76c5149ff580cbd54fef06895dccc923b8d24740af62e4c7dd439a8f58`. Each matches its actual afterimage. The document beforeimage is the exact OLD Native2 source `1b2120efcd9527d701f7ed3742504b3d934f8f4e202d0b6e2eaf9141ce12a096`. Python stays exact0e068750. No new shipping file, module, public API, Source role, quota or record vocabulary is introduced.

The real F378 result supplies source_owner, selected definition order and the completed single paragraph map. Durable allocation visits selected source rows in physical order, keeps valid noncolliding spelling including zero/MAX and uses the existing allocator on collision. Lookup normalization remains separate from lexical preservation. Qualified root-row attribute edits and relationship edits are computed together in the actual closed row frame, avoiding cascaded identity substitution or foreign descendant rewriting.

Source and destination implicit modern relationships resolve through their actual main owners, independently of the comments-definition part. Duplicate/external/missing relationships remain checked, and shared modern targets under another implicit owner are refused. Row relationship references use their actual modern-part owner, existing closure copier and unchanged rich external policy. D3 identifies retained root payload outside that row loop. Existing destination containers append and preserve old bytes, fresh containers retain the source wrapper while omitting unselected owned rows, and unproved differing opaque envelopes have the approved exact Other refusal. D4 identifies the new byte-frame inconsistency within that composition.

The new invocation is after the complete older fallible importer prefix and inside its existing outer candidate/publication boundary. Every old graph reader caller migrates with selected None and retains its full-graph path. The new selected interpreter skips marker inventory rather than manufacturing anchors. D1 and D5 are defects in that selected projection/demand handling. Native body-only callers on this Base bypass the new General transport, without changing their current policy or claiming the separate F374 union already exists.

Template metadata retains physical Arcs and does not itself grant Source. Actual row selection, namespace closure, exact edits, container Source composition and related publication use the existing operation. Actual acquisition remains late. D2 identifies a missing current-source lifecycle rather than permission to recover by bytes. The bytes-only route retains its separate None path. New container scans, retained envelopes, copy buffers, closure work and Source operations still need actual resource/work qualification on a corrected source. No cost, capacity or absence of failure is established by static metadata alone.

## Q1615 and actual predecessor limits

The adopted Q1615 correction changes only the unnecessary late-publication counter premise. At `crates/rdocx/src/document.rs:63026`, exactly one actual selected Header, its physical part/StoryId and source_parent Some replace a vacuous all-header iteration plus late-only count. The actual helper still constructs Source and asserts imported.source Some. Missing-original checks and actual selected comment/paragraph maps remain. The input/operation is unchanged, and no forced header edit or new source role is introduced. This is a valid source-derived premise correction, not a passed execution or waiver of separate genuine F378 late-publication controls.

The qualified OLD Native2 epoch af63daa9 remains the six-child0/0/0/0/0/101 execution independently reviewed in F-X381-old-native-execution-pass-1. Its51 actual attempts contain6 complete healthy controls and45 failures at separately classified frontiers. G-DEFAULT/RELOCATED/RENAME provide genuine public Ok then zero-versus-two modern row RED. The seven ordinary orphan-root and two S-SOME premise failures retain their own earlier frontiers. No current source result is inferred from them.

Q1603 is still the separately observed ordinary template ownership gap. F407 draft readiness supplies no approved dependency, implementation or retirement policy here. This candidate contains no GC, reanchoring, extra anchors, weakened validation or phantom Source. The T/S contract and strict51-bank obligations remain, with honest actual-frontier classification until their owning policy and runtime work qualify them.

All current compiler/artifact/catalogue/bodies, fixed Native results, installed Python8, meaningful compiled/restored sensitivities, affected controls, Source/resource qualification and clean independent successor review remain pending. The five approved HLD intent updates remain due before verification and are not falsely claimed complete. Full scoped/LOCAL/prepare/integration and original final Word/schema, hash49, F286, CI, SemVer/version, sprint and release gates remain unchanged. Review ended without remediation.
