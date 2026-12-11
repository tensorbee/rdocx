# F-X355 first-origin transport contract review, pass 3

**Reviewed**: direction3's exact Native sibling-callability correction against complete direction2.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Q1847 is closed at the contract level.

## Authentication and affected assessment

Read HANDOVER, CALLABILITY, full proposal, repeated signatures and both directional patches. Authenticated all seven packet members against manifest SHA-256 `656238196f0c57d7d957eb48d4dd0cabfdecfaeb8bdc30ad63df5c629eb8a500`, including HANDOVER `1447bb3e567292bd13fb2cffdad29403cda89da8369f0a897692bc28574cbaf3`. Every declared complete-file pin matches its actual bytes. Earlier packets and ended review reports remain immutable.

Independently compared complete direction2 and direction3 proposals. The only differences are pub(crate) insertions on package_template_body_publication, package_authoritative_body_publication and Document::template_require_cell_publication. Removing exactly those three insertions restores direction2 byte for byte. Their full repeated signatures agree with the corrected declarations. No operand, return, algorithm, reservation, error, lifetime, output, metadata coverage or copy-order contract changes.

Crate visibility makes those document.rs companions callable from the selected sibling template.rs sites P2179/P2182/P2363. The actual retained old counterparts already use that visibility at N17783/N17622/N57643. This resolves the prior concrete access defect without exporting a public Native authoring API, duplicating a body or exposing opaque transcript state.

The previously assessed first-copy operations and pre-parse namespace-close closure remain unchanged. The lower proposed public inventory is still thirteen methods/two types, and its subtotal with the old nine/four remains22/six. These three Native crate-local visibility corrections add nothing to that lower public count. The separate final Part/capsule/read/install/ordinary-publication counterpart remains unapproved and outside this bounded assessment.

Actual API availability, source implementation, first Q865 producer attribution, generated-origin-to-final-owner join, B1/B2 work funding and whole F355 approval remain unproved. Original input and expected archive,49 baselines, formal dependency readiness, full API/client/Drop/SemVer/HLD, representative runtime/LOCAL, provider, microscope, Word/schema and final sprint obligations remain unchanged. This review grants no implementation or declaration-removal eligibility.

## Defects

None.

## Smells

None.

## Nitpicks

None.

Review END. Only this report was written. No source, progress, canonical plan, previous packet, HLD, tracker, Cargo, runtime, controller, probe, target or remediation action occurred. Return control to Root.
