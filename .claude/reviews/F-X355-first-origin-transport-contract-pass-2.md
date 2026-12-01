# F-X355 first-origin transport contract review, pass 2

**Reviewed**: complete direction2 first-copy transport successor, exact thirteen-method/two-type surface, Native companion declarations and actual diff against immutable direction1.
**Verdict**: 1 defect, 0 smells, 0 nitpicks. Q1845's lower opaque-carrier operation gap is addressed. Three selected Native companion declarations still need sibling-callable visibility.

## Authentication and affected scope

Read HANDOVER first, then complete proposal, signatures, coordination and retained source extents. Authenticated all eight packet members against manifest SHA-256 `0858bd95dde61ba0681f61b1e44779ed01b5aafaf990f857c985d2f94a59c052`, including HANDOVER `a2387d22569ef80e111e37ac28de623c2fb6cf3a403380cb3108606cd6010256`. Every declared path pin matches its actual complete bytes. CALLERS.json remains byte-identical to direction1. Independently regenerated SUCCESSOR.diff and matched it exactly. Matched all fourteen new source extents to the actual retained D/N/P images.

The prior source-backed first-producer and lifetime assessment remains applicable. This pass assesses only the bounded first transport and its real copy/close adaptations. The final Part/capsule/read/install/ordinary publisher counterpart is separately authored and remains unavailable to this review. No whole F355, B1/B2 or Q865 approval follows.

## Defects

### D1, exact Native companion declarations are private to the wrong module

`.claude/scratch/F-X355-first-origin-transport-direction2-20261201/PROPOSAL.md:152`

The selected package_template_body_publication and package_authoritative_body_publication declarations at152 and158 are plain fn in Native document.rs. The selected template_require_cell_publication method at165 is likewise plain fn inside impl Document in that module. The exact Native adaptation table requires the sibling template.rs implementation to call these companions at its package and required-cell sites P2179/P2182 and P2363. Plain private items in document.rs are not accessible from its sibling template module.

The retained source makes the intended boundary concrete: existing package_authoritative_body_fragment at N17622, package_template_body_fragment at N17783 and Document::template_require_cell_paragraph at N57643 are pub(crate), and their actual callers are those sibling template sites. The successor does not select a different enclosing module, an existing accessible carrier-bearing entry or another legal callable path that removes the need for that access.

Required bounded correction: select pub(crate) visibility for the three actual Native companions, or explicitly choose an equally concrete existing callable boundary with the same actual transport. Keep the substantive shared bodies and existing old Vec wrappers. This is a Native crate-local visibility correction, not another public lower method or type, so it need not change the proposed thirteen/two or composed22/six lower API subtotals. Do not duplicate implementations or expose mutable transcript fields to work around the gap.

## Smells

None.

## Nitpicks

None.

## Not found

The new append_pieces, owned append, replace_range, borrowed-range close_namespaces and append_source_range provide concrete lower carrier operations for the original mandatory Native copies. They distinguish borrowed slices from owned extend/splice and preserve original destination allocation, piece order, reverse replacement and child-buffer release. Invalid tuple/range cases are explicit new API errors, without reclassifying actual accepted Native input. Authentic source/output records move through actual copies, while raw None syntax remains protected and cannot issue generated-origin authority.

The pre-parse namespace-close seam is now selected explicitly and shares the actual old FragmentNamespaceClosure read/write. Its prefix and suffix copies and declaration insertion occur at their old positions, preserving escaping, capture admission, no-missing-binding copy and Native error conversion. The selected range API avoids an extra item Vec. Generated close syntax is protected scaffolding, not automatically removable Publication origin. This closes the earlier missing ingress transport in the bounded first-cut design.

Mixed composition retains actual Source membership and old raw-piece None classification. The new compose companion shares the substantive assembly and materialization rather than copying output afterward. The finish companion runs actual existing finish checks once and moves the resulting Vec with its private namespace channel. The scoped-parent alias-copy operation covers the genuine prefix path without exposing a getter or creating Source authority for unscoped bytes. Existing constructors and format/copy paths retain their other maps, identity and accounting meanings.

The Native package/strip/cell design uses the actual old selectors, kept intervals and output statements. It preserves prefix copying before later fallible closure, intermediate closed allocations, empty/None package behavior, section handling, old inherited-declaration stripping and required-cell insertion. The private input-view modes have real ordinary and tracked consumers. No second parser, output-equality repair, new scan or arbitrary supplied edit-map is selected. The remaining D1 concerns callability of their exact declarations rather than those algorithms.

Whole versus cut owner coverage remains distinct. A discarded attribute is retired by actual removal. A cut or ambiguous envelope is unavailable, not certified empty. Authentic splice/copy correspondence cannot be reassembled from matching names, lengths or origin ID alone. Authored identical declarations, Source-role output and unknown input remain protected. Public HyperlinkSpan fields do not gain origin authority.

Pending metadata failure survives intermediate carrier calls while old byte, namespace, parser, callback, reservation, Writer and cleanup work continues in order. A later old error retains priority. New qualification failure is selected only at the actual final relevant acceptance boundary under Q573. Actual infallible Vec growth and its old failure effects are not relabelled recoverable metadata allocation. No transcript seeds a budget, clears refusal, renews an input root or pays for output.

The count is explicit: thirteen proposed methods and two types in this first transport, composed subtotal22 methods/six types with the unchanged selected nine/four. The final counterpart and full public key union remain separate. Shared Bytes/Transform names and the coordinated mutable-to-frozen phase are compatible conceptually, but the final unsealed design is not treated as an available export or approved mechanism. Actual work/funding, current model handback and B1/B2 remain open.

All original acceptance, exact Q865 input and expected archive,49 baselines, formal dependency readiness, API/client/Drop/SemVer/HLD, representative runtime/LOCAL, provider, microscope, Word/schema and final sprint gates remain due. This static assessment supplies no execution, declaration-removal eligibility or source lease.

Review END. Only this report was written. No source, progress, canonical plan, previous packet, HLD, tracker, Cargo, runtime, controller, probe, target or remediation action occurred. Return control to Root for separate bounded remediation.
