# F358 reusable registration contract, pass1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed the new Q594 proposal at .claude/plans/F-X358-design.md:2671 through2733 and matching progress appendix, not the earlier shared-capture review again. I authored adjacent prior F358 analysis and reviews, but neither this minimal owned representation nor its refinement analysis. No implementation, runtime or public API is approved here.

Direct authentication matches frozen T d190fa61216faed0c22c96754c82455002e22c35a7b6f24a9e5bfbc615cb468f, D f4c2baf78210319afa2568eccbbff3f0af2d74ecdc4875ee0b8d6e32a8a33fa0, R d0dbf1877c005abe79b7c05be50392d30d6b338bfd192262c0e4729b011ff872 and V0959b0f4f0735689dee2763c3a23755e051fb50bceeec9c1a8fa82e1f0e00737. T/R are the signed-raise-source/fixed text/ruby files, D the run-owned-qualifier-source/fixed document file and V the nested-context-analysis revision.before.rs. Applicable source handovers retain their historical claims.

## Owned representation and actual handoff

Plan2677 proposes exactly current address, born ParsedRubySource and map Arc, without a global consumed/emitted/ever flag or all-rows-visited completion condition. ReturnedRubyInputs owns registrations and has no retained semantic-model reference or phantom lifetime. Same-owner idempotence additionally requires the actual born Weak/range and map Arc identity. Equal bytes or address alone do not suffice. Changed descriptors/maps, relocation, absent born and direct-frame disposition remain explicit gates.

D:3566 already stores map and Field registry in separate Arcs. Actual capture D:3899 constructs the owning map Arc once and separately clones the registry. T:11972 captures the Ruby input, T:11980 borrows it for the substantive constructor and T:11986 publishes facts only after actual Typed success. R:475 is the signed constructor, and R:490 through495 creates the genuine source fact and returns Typed. A later Arc clone after that loan can transport this same map without slicing it, cloning its vectors or cloning the registry. Visibility, born descriptor extraction and current raw qualification remain proposed seams, not existing accessors.

T:10535 defines ParsedRubySource as an owned range plus Weak and already implements Clone. T:3294's existing Ruby facts can therefore be extended with the proposed owned descriptor/map pair without a semantic-model lifetime. This does retain real Arc/Weak storage and backing lifetimes. It is not free capacity or Source authority.

## Actual repeated-use distinction

T:28292 creates the cached matcher's consumed bitmap for that single matching pass. The proposal preserves its cardinality, uniqueness, overlap and current-source checks. It does not turn removal of a proposed root-global latch into removal of that real local bitmap.

T:28333 performs actual write_owned, whereas T:28464 through28466 can legitimately skip it when source_matches. V:1346 also emits before its later refresh/reparse and enclosing serialization. Consequently an unconditional global once-emitted or all-registrations-visited condition is not established by those consumers. Q594 leaves exact direct-frame and copy-forward qualification open rather than claiming these facts alone prove replay. No required positive descriptor may be dropped to evade those decisions.

## Failure, locks and reconciliation

Plan2697 preserves the existing shared Root capture, first typed cause, direct-root snapshot/guard-release discipline and old inheritance order. There is no new registry Arc, Root-to-child ownership edge, duplicate Root lock or capture-to-ledger reverse acquisition. Both-outcome lease restoration and explicit completion retain old root errors, later w14/admission and nested later Results before a new root cause. Payload-free Correspondence classifies only new matching checks. It does not classify an old resource or writer error by payload.

The two current ledgers contain25 substitutions each and identical new appendices. Context-qualified inversion followed by all25 unique forward substitutions reconstructs each current preappend region. Edit14 contains edit24's new substring, and edit25 is identified by the existing Q582 creation-variant context. These relationships are documentation transformation checks, not historical source or runtime qualification. The reconciliation explicitly supersedes unimplemented consumption/map-copy proposals while preserving Q582's conservative complete-root first-cause policy and all frozen artifacts.

Exact substantive operation signatures, poison/context completion, conflicting registrations, missing born, descriptor/raw proof, standalone domains and Native cross-crate error transport remain unqualified. Costs include owned rows, reserve work, retained maps, Arc/Weak operations and locks, with no quota or funding claim. Only this report was written. No source, Cargo, target, runtime, helper/controller/process, held-tree or remote work occurred. The pass ends with zero findings in all categories.
