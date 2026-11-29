# F-X378, working microscope, pass 1

**Reviewed**: Independent full implementation, tests, sole approved plan and five declared HLD files in `work/f-x378-codex`, against base `e1458886b5b40b87661d9d7bcadea21b1225726f`. The complete baseline diff contains 10 files, 4556 inserted lines and 164 deleted lines. HLD14 includes intervening canonical neighbor records, distinguished from the feature-owned HLD edits by the frozen five-file donor patches.

**Reviewer**: Codex agent `/root/f378_full_microscope1`, independent from the implementing author. Review-only worker lease, 2026-11-27.

**Verdict**: 3 defects, 0 smells, 0 nitpicks. Not ready for implementation approval or provider completion.

## Source and evidence boundary

Read worker guidance, canonical workflow, generated microscope adapter and full canonical command, risk routing, HLD discipline and applicable composition guidance. Read the complete sole plan, worker progress and applicable independent contract, early implementation, Native-policy and scoped-publication reviews. Both sprint status records retain F378 in-progress.

The reviewed shipping/test identities are:

| File | SHA256 |
|---|---|
| `crates/rdocx/src/field.rs` | `18e028f19433d09f9ed454fb3bef30ed5a171d9c0a9671ad98246e1d3ba146a7` |
| `crates/rdocx/src/document.rs` | `5c548d26cd4a8aced315b8feabf07c4867d01fc53adbbcae8711f8c5b30a6c9e` |
| `crates/rdocx/src/comments.rs` | `2964e89d59de0642d25223ea7e176ec5baef3ef9a9ae8e8d92fc7dcbe87d0c9e` |
| `crates/rdocx/src/template.rs` | `21f0b0681bdf0e9467ea48dc6cd18a4e9905a8618b53d02712015ee81a8a3cc4` |
| `.claude/plans/F-X378-design.md` | `fe1fbfbbf1a45000b3a68a4d9cccc04d4b06e4093ffb97d41ef0b8d98dd558cf` |

Read both assigned HANDOVER files before their packets. Independently authenticated all 45 HLD1 members against manifest `966a264a220cfba959dd2069845e456c01180e577c739b3cb145e90fdd3f1de3`, all three native1-result members against `5cd4e88576aa979034777ccac17aa8974cef4495980035d651ac6362f24cd643`, and all 20 actual attempt files against the retained attempt manifest. These were ordinary file reads and hashes, without replaying product code or querying the executable.

Actual attempt `F378-BASE-20261127T132123Z-f46727f3` records three waited children: library build 0, exact catalogue 0 and body 101. Raw body output visits every one of the 32 labels once, reports 30 PASS and failures only for T-LEGACY-0 and S-NONE. Wrapper success is not body success. The historical BASE name does not turn this current implementation run into predecessor evidence. Root's authenticated source/config guards and fresh Cargo artifact descriptor remain the execution provenance.

## Defects

### D1, Q118 scope boundary, header-only styling is implemented inside the F378 continuation

`crates/rdocx/src/field.rs:7238`, `crates/rdocx/src/field.rs:7259`, `crates/rdocx/src/field.rs:9243`, `crates/rdocx/src/field.rs:9312`

Every selected header/footer enters `delta_owners`, even without a newly discovered note or comment. The complete delta is passed to the definition merger. That helper concatenates every owner's XML, prunes the original styles/numbering against it, then actually reserves, merges and maps the retained definitions. Final header edits consume those dependency maps at `crates/rdocx/src/field.rs:7710`.

A normally selected header with a paragraph style H used nowhere in selected body, notes or comments therefore imports H through this B path. If the host already has a conflicting H, the continuation plans a new style identity and rewrites the header to it. A header-only numId similarly enters numbering selection and allocation. This is substantive behavior, not merely returning the provider roster or applying an already required note/comment dependency map.

The explicit approved boundary assigns exactly this header/footer-only dependency repair to F380 at `.claude/plans/F-X378-design.md:60` and repeats that exclusion in the Q118 helper contract at `:340`. F378 may retain the headers in its physical roster and transport note/comment references, but the definition delta must be driven by its newly selected note/comment payloads. Current HLD03 also describes implicit styling as separately owned at `docs/hld/03-architecture.md:2781`. The implementation crosses that boundary and contradicts the documented provider split.

Recommendation: preserve the real header/footer roster, but restrict this story's appended definition selection to the approved newly selected note/comment dependency domain. Preserve existing phase-A maps and any legitimate use of those maps in final owner transport. Add a discriminator retaining an actual header-only style/list alongside the required new-note positives. Any intentional adoption of F380 behavior needs an explicit same-owner scope reconciliation before implementation approval. This is source-supported behavior, not an executed additional fixture or a claim that F380 is complete.

### D2, Q118 identity closure, newly selected owners do not share a completed identity transport map

`crates/rdocx/src/field.rs:7488`, `crates/rdocx/src/field.rs:7494`, `crates/rdocx/src/field.rs:7631`, `crates/rdocx/src/field.rs:7704`

New notes allocate an actual own bookmark/other identity map, then join phase-A bookmark names into that local map. The new note's own map is consumed for its publication and discarded. It is never joined back into the cross-owner result. Final selected headers still join only `identity_remap`, which was allocated from the old body/note/comment prefix before new-owner discovery. Later new notes and final comments also cannot consume earlier new-note bookmark mappings through that result.

A concrete supported General import can select a header containing a note reference and a local hyperlink anchor B, with the complete B bookmark defined only inside that newly reached normal note. The B note is absent from the old dependency closure. Its bookmark is renamed by `remap_fragment_xml_identities`, which allocates an actual generated name at `crates/rdocx/src/field.rs:16686`. The header's original B anchor has no entry in its final map and remains B. It no longer identifies the copied bookmark. A destination bookmark B makes the wrong-owner outcome explicit. The local-anchor consumer uses the supplied bookmark map, not a later global name lookup. Outer bookmark canonicalization at `crates/rdocx/src/document.rs:29678` only adjusts authored main-body numeric IDs and does not repair this lost related-owner name correspondence.

The same incomplete identity closure has a second reachable variant. A complete independent comment first selected through the header is appended from the original comment model. Its final reconstruction restores original payload at `crates/rdocx/src/field.rs:7580` and applies only the phase-A identity map at `:7631`. No allocator has processed that new comment's own bookmarks, content controls or drawing identities. A bookmark B unique to this new source comment, with B already present in the host, is not given the fresh identity that the old comment path provided. Original numeric identities can also collide, producing an invalid candidate or later duplicate refusal instead of the supported identity transport. Marker-family freshening at `:7641` does not allocate bookmark names, bookmark IDs, control IDs or drawing IDs.

These are two consumers of the same missing completed new-owner identity result. They are grouped under the existing Q118 transport invariant rather than counted as separate fault classes. The ordinary comment/paragraph allocator itself does return its actual maps. That result cannot substitute for the distinct bookmark and other identity maps.

Recommendation: allocate and retain actual own identity results for the entire newly selected identity closure before final cross-owner reference transport, with the existing own-versus-cross precedence and original-key coordinate discipline. Retain phase-A results without replaying or globally cascading them. Add conjunctive new-note-to-header and new-comment collision discriminators in existing carriers, checking actual copied definitions and anchors after save/reopen. If the required affected old-owner reference handoff exceeds the approved schedule, resolve that specific contract seam explicitly. No new runtime failure, RED or executed witness is claimed here.

### D3, existing Q1125, formatter control checks agreement without checking the original location

`crates/rdocx/src/document.rs:61876`, `crates/rdocx/src/document.rs:61906`

The fixture constructs the original document and renders immediately. It retains callbacks and compares their two locations to each other, but never captures or checks the actual pre-render location of the selected scalar-bearing item. Both callbacks could report the same wrong item and still satisfy every location predicate in this row.

The adopted Q1125 correction explicitly requires capturing the typed actual original ContentLocation before render and requiring both callbacks to equal it at `.claude/plans/F-X378-design.md:289`. Path, occurrence and count checks are useful separate predicates, but they do not establish that physical location provenance.

Recommendation: retain the actual original typed location from the original document before rendering and require each callback to equal it, preserving the current path, ordered occurrences, count and graph predicates. The actual current row passed its weaker predicate. That pass is not proof of the missing origin assertion and is not a product callback defect.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other assessed properties and exclusions

The actual Native body-only guard precedes late discovery at `crates/rdocx/src/field.rs:7223`. Its empty roster reaches the helper's early no-op. The actual public Native discriminator executes inside G-H-R. The known earlier policy defect is not reopened by these source facts.

Original definition and storage handles are retained before destructive pruning. Late note owners require their actual kind-specific relationship and unique normal owner. Physical ranges and namespace scopes are separate from closed XML. Existing completed note-reader models are retained rather than recovered by replay. Comment definition ownership remains separate from main-owner relationships. The comment allocator preserves completed ID/paragraph entries, appends only unprocessed definitions and reports final source-definition order separately from allocation chronology.

The examined final header path derives simultaneous edits against complete original part storage, sorts and checks nonoverlap, and requires genuine same-operation original Source for scoped composition. It uses the existing full-part publisher with actual current destination bytes as a publication precondition. It does not mint Source from those bytes. Missing original Source still skips an explicitly unqualified path at `crates/rdocx/src/field.rs:7730`. No genuinely reachable public ingress witness was established in this review, so that pending domain is not promoted into an additional defect. Its general reachability and required semantics remain unresolved acceptance debt.

Fresh target ownership is distinguished from preexisting reuse. The affected reused-part path copies to an owned target and edits the imported parent correspondence. Alias destinations reuse that fresh target. Parent rereading is conditional on an actual repoint. The copier retains part-local relationship scope and existing external, missing-part, opaque-target and signature refusals. Actual fixture assertions cover foreign same-local comment atoms, retained opaque bytes, owner-local targets, complete ordinary marker graphs, note multiplicity, metadata parent links and unchanged old users. None of these observations discharges the new identity examples in D2.

The style and numbering factor exposes actual allocation maps and preserves its fresh-call body insertion/numbering sequence. Suffix, shared-abstract and source-comment3/generated-destination3 controls contain actual map assertions, not merely common-output equality. Their actual PASS results are useful evidence for those specific inputs. They do not qualify all owners or Source-work schedules.

A preliminary comparison against the original base showed copied-story marker preparation moved after comment preparation. It is not counted as a new Q118 implementation finding: revision2 explicitly pins phase A to partial829b, whose authenticated `field.rs.partial-fixed` SHA is `829b4fb1a4b6cdfadc34e65b480b76014ccfec5ac6805a87ff0ee093ce5b5b26` and already has that schedule. Current code retains that approved relative placement. The review uses the actual adopted phase-A baseline rather than silently treating the earlier base as its replacement.

No additional defect was established for namespace alias handling, schema child order, unknown-payload framing, unchecked input slicing, public signatures, exports, new traits/generics, dependency layering or the empty comment result. This is a source assessment with finite evidence, not oracle or all-input assurance. The previously retracted argument-count concern remains retracted under the inherited crate lint policy.

The five declared HLD files preserve the provider gates, Native policy and pending qualification domains. D1 and D2 identify places where implemented mechanism does not yet meet that stated intent. The HLD packet retains neighboring canonical records and does not mark the provider complete. No extra HLD file contradiction was identified in this review's affected scope.

## Acceptance still pending

The existing T-LEGACY-0 F341 owner-disappearance boundary and S-NONE unqualified mixed-context fixture remain failed rows, without a waiver or substitution. The actual Native aggregate is 30 of 32, not a genuine full LOCAL pass. Its Some/B control proves genuine Source and one actual B publication for that fixture only. It does not prove missing-original-Source unreachability or all no-new-work call schedules.

Meaningful compiled mutations, required no-new-work/first-error Source observations, remaining scoped checks, source-bound remediation qualification, subsequent clean independent passes, prepare/integration and the genuine provider checkpoint remain due. Installed Python/typing, schema/Word, immutable 49-entry deterministic harness, full Source/resource/RSS/timing qualification, relevant archive/WASM/CLI checks, hosted CI, three-host SemVer, F286 and final sprint verification/review remain separate gates. No completion, dependent unblocking, baseline update, push or tag follows this review.

Only this assigned worker review file was written. No source, test, plan, HLD, progress, scratch, status or Git mutation, compiler/native/helper execution, formatter, product Source operation, measurement or remediation occurred. END returns control and the worker review lease to INT.
