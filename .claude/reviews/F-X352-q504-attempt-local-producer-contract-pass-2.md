# F352 Q504 attempt-local producer contract, pass 2

Defects: 1. Smells: 0. Nitpicks: 0.

This reviews Root's separate Q522 correction. I authored adjacent causal-prefix and selector work and the ended pass 1 review, but not this correction. Those earlier artifacts are comparison inputs, not independently recertified here. No source, compiler or runtime assessment was performed.

## Authentication and resolved issue

Authenticated all 22 input, three reference and two output entries in the correction PINS against their actual bytes and SHA-256 values. CONTRACT is 25,452 bytes with SHA-256 `a10558be190a535e3b19830dd3e0248dfa75c7cb9a0ce4d361bd2846f895ec5a`. The original packet and pass 1 remain unchanged.

The proposed `CaptureNamespaceInput` replaces the inherited-slice argument rather than adding an eighth argument. Its two borrowed fields, separate mutable pool and synchronous closure lifetime resolve the original argument-count defect. The contract retains actual stack/ABI costs and leaves consumer, representation and successful-release work explicitly pending. See `.claude/scratch/F-X352-q522-attempt-local-producer-contract-revision2-20261121/CONTRACT.md:106` and `:127`.

## D1: The claimed complete caller inventory omits checked reader admission

The corrected contract specifies direct literals at only three callers and calls these all real caller constructions. It omits `admit_reader_source`. See `.claude/scratch/F-X352-q522-attempt-local-producer-contract-revision2-20261121/CONTRACT.md:125` and `:144`.

The frozen source has a fourth direct call at `.claude/scratch/F-X352-q493-q497-namespace-source-revision3-20261121/before/crates/rdocx-oxml/src/document.rs:9333`. This call passes an empty inherited slice and the actual owned `Some(reader)`, then performs weighted capture admission at `:9342`. Changing the second parameter's type also requires this real checked-read ingress to supply the proposed context. The three listed adaptations therefore do not close the declared callable inventory.

Specify the fourth direct literal with the same empty inherited slice and `root_closure: None`, preserving `Some(reader)`, qualification, capture, admission and error/drop order. This is a missing proposed adaptation, not an observed compiler failure or product regression. It requires no new operation, reader or namespace authority.

## Disposition

The seven-argument correction is sound within its stated borrowed-transport scope. Correct the incomplete caller inventory before selecting that transport for source preparation. The unchanged per-attempt candidate, representation and release stops remain pending and are not additional findings. No implementation, SourceReady, funding, provider or runtime approval is implied.
