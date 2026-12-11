# F352 standalone MODEL owner contract, pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and authentication

Independent bounded assessment of q511's new standalone MODEL extension. I authored owner-storage6a614d52 and adjacent coordinator, detached-span and mutation-boundary work. Those are comparison contracts, not independently reapproved here. I did not author this extension, shared-initializer signature or context convergence choice.

Read HND first, then the complete CONTRACT and direct PINS. Authenticated all three manifest members and thirteen direct inputs by byte length and hash. MANIFEST matches `903f8b9c873dc31400b22997a2e3a12f03483c6359d9ca1ef51d0147368707fb`. The complete contract matches `7aad793e558c2218f7a03f8a65e4a465dd5fca5cc5a7aac2fabacffea6ee3d28`. The directly inspected ordinary images are document `cdc02f71` and text `8a246ffa`. No predecessor recursion or Rust execution. Output was absent and untracked before writing. Only this review file was written.

## D1: cross-module initializer returns a module-private error type

`.claude/scratch/F-X352-q504-standalone-model-owner-contract-20261122/CONTRACT.md:14` through :16 proposes `pub(crate) fn from_model_roots(...) -> WordSourceResult<Self>`. Its actual standalone consumers include text-owned Field and Paragraph coordinators at CONTRACT.md:64 and :76. However, the pinned ordinary `.claude/scratch/F-X352-q504-glossary-storage-source-prep-20261122/prepared/crates/rdocx-oxml/src/document.rs:301` declares `WordSourceFailure` without crate visibility, and :320 declares its `WordSourceResult` alias module-private. The concrete result therefore exposes a document-private error type to the proposed sibling-module callers.

This is a missing callable boundary, not an executed compile failure. The proposal explicitly extends the initializer's consumers beyond the prior document-local scalar constructor, but supplies no matching error-return conversion or visibility choice. Its general future promotion/failure/visibility gate at CONTRACT.md:114 does not specify which boundary makes this exact new cross-module call usable. The claim at :80 that the typed storage-to-state callable is closed needs this finite correction first.

Choose an explicit crate-usable return boundary for this dedicated new-only acquisition producer, or explicitly select the necessary internal visibility adaptation. Preserve producer-only Resource mapping and fixed diagnostic, with no public scalar/error export, error-text classification, copied observer, new catch around old semantic work or extra forwarding constructor. This review does not select that remedy or require implementation to assess the algorithm.

## Other bounded conclusions

The actual cfg(test) root enum contains the existing Word owner variant, and the existing fold already owns the complete checked scheduler, storage slots and global shared allocation union. Field, Run and Paragraph are real WordOwner cases. One substantive complete-root initializer shared by whole construction and standalone roots avoids a second acquisition algorithm and per-child capacity summation. Production promotion remains explicit rather than being implied by the private storage runtimes. See CONTRACT.md:5 through :33 and pinned document.rs:1543, :35136 and :35407.

Renaming the direct context constructor to from_owner coherently accommodates XML and MODEL stack consumers. It keeps two independent lifetimes, the real mutable stack-owner loan and old optional cursor. It chooses no basis or capacity, adds no for_model forwarding constructor and does not expose Source/Weak-derived ledger access. Mandatory inherited mutable contexts remain distinct from independent public owner-creating wrappers. See CONTRACT.md:35 through :57.

The proposed Field roots use the complete held Field, not a selected ordered child or derived projection. The current view can recursively reach the ordered paragraph and the unit refresh performs coupled cached_result/derived_parent_cache assignments. Whole-empty view delivery and unit no-update failure remain the selected specific policies, without an old-error catch or success receipt. The contract explicitly identifies the context-only inner mutation-query callable as still missing because the selected finish receives a private Mutex. That is an acknowledged bounded stop, not a supplied helper or a second finding here. See CONTRACT.md:59 through :70 and pinned text.rs:7844, :7853, :8192 and :8227.

The detached-span design preserves a lazy whole-Paragraph root after the first successful old registration, one root across spans and repeated real old per-span registration. No-span return has no invented acquisition. The actual old public loop calls its span emitter and advances its run index only after the result/push. The proposed local owner/context lifetimes preserve raw references tied to self rather than the temporary state. See CONTRACT.md:72 through :78 and pinned text.rs:22866.

General Run/Paragraph writer admission placement, inherited public-call classification, context-only pre-mutation checks and Native cross-crate transport are explicitly not solved by this initializer. Their old admission/work/Results cannot be duplicated or reordered merely to acquire early. No Source authority, full provider, implementation, runtime or formal approval follows from the accepted structural direction. See CONTRACT.md:80 through :114.

The pass ends with this report. No remediation was performed.
