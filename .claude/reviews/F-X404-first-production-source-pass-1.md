# F-X404, first production source preflight, pass 1

**Reviewed**: worker work/f-x404-codex, immutable Base88d5bf52c2571f421e673098d8447ac0dc0ca2f1, approved plan0c2fd32c9332b18139862efa062fe8b50f5e1f1f19c9902434395e170ac6b19f. One production file, seven hunks,458 additions and0 deletions against the authenticated tests-first image. Current revision.rs is be8fbb466ac7dd97e9cd4b0060c06b70a6f018b7b0f9e397ec4e3f134c74a028. Manifestc1a01c60dba50664544559a692dee8f16fc21a166242bfcaf9819959148857a7 authenticates all10 payloads, individually checked. The complete eight-test tail is byte-identical before/after.

**Verdict**: 1 defect, 1 smell, 0 nitpicks. Source preflight only. No compilation, runtime, UI, source correction or approval performed.

**Independence**: I authored the initial F404 design and earlier donor causality analysis. I did not author this implementation or its tests. This pass audits f401's frozen production source independently of its author. It is not an independent reconsideration of my original design authorship.

All revision.rs citations below refer to the exact frozen worker file, with the repository-relative path retained for readability. Canonical plan citations refer to its current approved byte image.

## Defects

### D1, actual classifier storage exceeds the approved endpoint-sized contract

`crates/rdocx/src/revision.rs:1662`, `crates/rdocx/src/revision.rs:1663`, `crates/rdocx/src/revision.rs:1664`, `.claude/plans/F-X404-design.md:101`.

The classifier unconditionally allocates stories and child_slots with E entries and boundaries with E+1 entries, including when the tree has no move endpoints. These are new operation-local allocations. They cannot be attributed to the already parsed XmlTree. The approved work contract specifies O(R) temporary records/indices. Increasing unrelated paragraphs at fixed R=0 therefore distinguishes this implementation from that promise without needing a timing experiment.

There is also actual selected-occurrence storage: the side walk pushes every selected revision index at revision.rs1991, joins both sides at2062 and stores the resulting Vec at2072. Its extent V can grow while the four endpoint count remains fixed. Namespace/key strings and the real helper temporaries are additional byte costs, not free endpoint indices. ordinary_note_attributes at2079-2124 rebuilds source scope, decoded attribute records and expanded-name uniqueness sets. source_scope at3461-3475 walks ancestors and merges namespace vectors. The supplied O(E + R*D + endpoint opening bytes) time shorthand must not hide candidate-shell attribute bytes or the actual width/copying work of those scope merges.

The handover accurately discloses this discrepancy, which prevents a false evidence claim but does not amend the approved contract. Before execution/adoption, Root must explicitly select either a narrower representation satisfying the old promise or a material truthful bound covering the E arrays, actual retained occurrence storage and owned bytes/helper work. Do not replace O(R) with a guessed bound or call existing resource checks proof of these new allocations. A10 deterministic controls still need to measure the selected representation's real visits, namespace work and allocation cardinalities, including zero endpoints with increasing unrelated elements. This is a contract/resource defect, not an observed runtime failure or a fabricated resource refusal.

## Smells

### S1, persisted revision-index vector has no rendering consumer

`crates/rdocx/src/revision.rs:312`, `crates/rdocx/src/revision.rs:1984`, `crates/rdocx/src/revision.rs:1991`, `crates/rdocx/src/revision.rs:2062`, `crates/rdocx/src/revision.rs:690`, `crates/rdocx/src/revision.rs:1176`.

Every actual descendant still must be inspected to establish complete selection. Retaining all their indices is a different decision. The completed record's revisions Vec is only read by two debug_assert length checks. The renderer uses the removed-paragraph map membership at4444, the four endpoint indices to populate retirement sets at691/1177, and the existing RenderState.resolved for actual counts. No later ownership, leaf, validation, lookup or transport operation consumes the stored revision indices. Release builds still construct and retain this allocation even though the debug check is absent.

Recommend retaining the full selection walk but using the minimum concrete result actually consumed, such as a checked scalar occurrence count if the debug invariant is retained. This must be reconciled with the approved private record signature in the same contract amendment rather than changed silently. S1 concerns unnecessary production state independently of D1's inaccurate bound. Merely broadening the space formula would not supply a consumer for this vector.

## Not found

No additional correctness, panic, OOXML ordering, namespace ownership, caller coverage or public API defect was established in this source pass.

- Both actual RenderState entry sites install the same classifier after their existing setup and carried-simple-field validation, revision.rs687-694 and1173-1180. The two private observed/publication entry paths converge on render_with_source_ranges at902/917. No copied third policy was found.
- The classifier uses current tree indices, scoped expanded attributes, story identities and the same immediate block container, revision.rs1662-1738 and1807-1859. Block sdtContent ascends through its actual sdt parent. Paragraph/row-only ancestors decline the new rule. Normal-note checks do not authorize whole-note retirement or widen F391 ownership.
- Unique directional IDs/names, ordered endpoint geometry, connected overlap rejection and interior endpoint counts are checked at1742-1800 and1998-2060. A missing opposite header is handled by Option at2020. Map indexing examined in the pair loop follows actual insertion/uniqueness premises. No untrusted-input panic was established.
- Shell qualification at1860-1983 declines foreign/unknown/duplicate properties, raw nonwhitespace gaps, wrong-direction or partial-selection content. The complete subtree walk at1984-1994 still checks every actual revision against the current scope. Declining qualification adds no eager Result and returns to the old renderer.
- Only the four positively recorded endpoints retire at3684-3686. Only the positively indexed removed paragraph takes the whole-shell branch at4444-4449. The generic adjacency/table/terminal route remains after it at4451 onward. Retained paragraphs retain ordinary rendering and namespace relocation. No blanket range skip, note-definition deletion or next-neighbor merge was added.
- The removed paragraph validates selected descendants under the existing discarded state at5035-5046. Existing observed leaf setup is unchanged, discarded leaves remain absent, and actual retained leaf shifting remains on the ordinary render path at3807 onward. This source trace does not replace the pending nonempty leaf/publication discriminator.
- Public resolution still stages a candidate before rendering and later reparses the main candidate, revision.rs633-635 and700-706. The classifier adds no live-package mutation or early publication. Full held-object and error-order atomicity tests remain required.

## Evidence and remaining gates

The actual OLD manifest006e08682fcbdd1b39e342fd0c56738dda31e1fa21d7e5db5967f739d1b5daf8 and Root's adopted disposition are preserved in the handover. They report17 waited direct children, six genuine required-support adjacency failures, two unchanged-policy body passes and successful build/catalogues. Those are OLD outcomes, not current candidate results. All later support/count/owner/offset/lifecycle tails were unvisited at OLD. No new RED or GREEN is created by this review.

The frozen eight tests cover four literal public A/R direct/alias cases, two genuine Word main-component A/R cases and two unchanged-policy control bodies, revision.rs7086-8194. They retain their exact source and predicates. The handover correctly keeps the remaining A3-A7/A9/A10 cases, all sensitivity/restoration, scoped strict/static, five HLD updates, independent full microscope and integration pending. The present missing later tests are not misreported as completed acceptance. A8's whole-donor next frontier and all F391/F392, Word, installed, schema, hash49, resource, SemVer and full sprint riders remain separate.

Root disposition and a new narrow source grant must precede remediation. No fix is applied in this pass. END.
