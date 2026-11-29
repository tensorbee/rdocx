# F-X374 shared comment context contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent affected contract assessment of ROOT-CONTEXT-MATERIAL2, not implementation or runtime approval. All three payloads authenticate against manifest SHA-256 `9772480bfed041dcc902d08cc693c87ed028e0f46a347e137c868761a9a9b75e`, including handover `8b6af97010a661ef893f6b3548dc4a819ce2685660a3e934ced4d069c1b74f16`. All six pinned plan, HLD, source and predecessor-manifest inputs independently authenticate. I did not author this material. No source or runtime action occurred.

## Assessed contract

The context defect has a real shared publication seam. Both initial staged comment import and its later delta use the same publisher, with actual source root attributes, selected entries and completed ID/paragraph maps already present. Normal and extended entries expose the two concrete attribute-vector consumers. The selected dependency producer retains normal root attributes through the existing patch/reparse route. This requires neither another General clone nor a new Source read. See `crates/rdocx/src/comments.rs:1194`, `crates/rdocx/src/comments.rs:1214`, `crates/rdocx/src/comments.rs:1251`, `crates/rdocx/src/comments.rs:1281` and `crates/rdocx/src/field.rs:7263`.

The proposal correctly replaces the earlier Native-only choice with one substantive private helper shared by normal and extended selected-entry publication. Its explicit modeled prefix is consumed by the actual fixed-name writers. Existing signatures, selected ownership, maps and reservation order remain. It operates only on newly cloned local entries, leaving source, destination roots, old users and already imported entries untouched. Empty selection retains its earlier return. See `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:17`, `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:27` and `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:31`.

Resolving ancestor grants before applying entry lexical overrides is necessary. The HLD defines cumulative resolved URI authority, so an own blank list cannot erase an inherited grant and an own prefix rebind cannot retarget it. The proposed fresh-alias strategy preserves both meanings without rebinding existing prefixes or rewriting opaque QName-valued payloads. It resolves qualified MC attributes rather than trusting the spelling mc, retains own token order and extends only the explicitly selected Ignorable value when inherited contributions require it. No second attribute with the same expanded name is permitted. See `docs/hld/04-opc-and-packaging.md:3176` and `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:35` through its explicit union algorithm at line 41.

The two lower writers substantiate the namespace-custody need and the fixed modeled-prefix restriction. Normal comments retain root attributes separately from entry attributes, while extended comments likewise serialize their own root and entry attributes. Merely cloning the entry omits root Ignorable authority. Foreign fixed modeled-prefix domains remain outside this extension's support rather than becoming newly copied bindings over modeled names. See `crates/rdocx-oxml/src/comments.rs:93`, `crates/rdocx-oxml/src/comments.rs:249`, `crates/rdocx-oxml/src/comments_extended.rs:17`, `crates/rdocx-oxml/src/comments_extended.rs:114` and `crates/rdocx-oxml/src/comments_extended.rs:155`.

The late local-vector installation is concrete and compatible with the existing candidate transaction. All old fallible reservation/remap/parent work must complete before the nonfallible context closure. Thus this change adds no earlier refusal and cannot replace an existing parent-outside-closure error with a new context error. Actual per-entry root scans, alias searches, copied strings, temporary lists and descriptor storage remain ordinary charged work. No linearity, quota or Source-credit claim is invented. See `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:29` and `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:55`.

The malformed/unresolved-token fallback and other MC constructs are explicitly legacy and unqualified. They receive neither a new General/Native error nor false exact-context preservation credit. ProcessContent, PreserveElements, PreserveAttributes, MustUnderstand and other root producer attributes are not silently promoted to Ignorable or generalized support. This preserves the bounded decision and the existing strict admission policies. See `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:49` and `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:51`.

## Required implementation evidence

The finite controls are appropriately discriminating: empty-destination Native C1 through all three modes, saved/reopened effective context, actual full111 General and same-input Python, independently seeded extended-entry context, blank/additional/rebound/occupied-prefix grants, repeat delta, old roots/users, strict partial/modern refusals, first-error priority and explicit unresolved legacy behavior. Opaque payload equality alone cannot discharge the resolved-context predicates. See `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:61`.

Root adoption, exact applied source/caller review, meaningful omission sensitivity, Native/Python execution, all thirty cards, LOCAL and final riders remain pending. This clean bounded contract assessment supplies none of those results. See `.claude/scratch/F-X374-product1-20261129/ROOT-CONTEXT-MATERIAL2/PROPOSAL.md:69`.

END.
