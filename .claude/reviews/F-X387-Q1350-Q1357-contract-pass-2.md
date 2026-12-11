# F-X387 Q1350, Q1357 and Q1361 contract review, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** The affected ownership/callability revision closes prior D1. This is contract closure, not implementation approval, Rust typecheck, Native qualification or feature completion.

## Scope and identity

Read F-X387-q1361-proposal2-20261129/HANDOVER.md first, the actual prior1D0S0N report5cf6efc6, exact amendment replacement diff, complete revised amendment and OWNERSHIP2, actual creator/extraction source and caller census. Authenticated all17 payloads under manifestb1193d9f5b934bad6bf68906471ed828ded10608e3e74d78f7f43ea546da262a. Current sole canonical plan is the exacta1e83ef33a5cda67e9a8b39268cfe9b85ee71b16324db60d0783a37dce5b5eb8 prefix of full effective imaged9eb3a79c0391333a2489ab28704d56a011eca2d3cfdfed68a65fd4c2b110749. The complete revised amendment is4609e1e8d863be8eb34f2be2194f8ae63debe834bd462cd6e1594f94d1307f53.

Verified LITERALS.json, COMMANDS.json and LEGACY-CALLER-CENSUS.txt are byte-exact predecessor copies. All27 full literal rows and three inherited public records remain intact. All29 worker source/configuration pins are unchanged, including comparison.rsfcc88369ae5b91a578edde485c60e66d7b87caf20a957d2c97afe3757cb5a994. No F378 or other current-provider source is silently adopted into that worker.

I did not author this mechanism or successor. This is an independent changed-contract review. Only this report was written. No source, plan, progress, scratch, status, compiler, runtime, target or UI change occurred.

## Prior D1 disposition

The shared-reference-to-mutable mismatch is removed. OWNERSHIP2.md:63-86 explicitly declares field_source_metadata with an owned Option<FieldMetadataProjection>. Its local mutable option can be reborrowed for each observed child call. source_child_observed receives the mutable sidecar together with the actual scalar parent-view handle, and returns an owned String plus optional child handle. Neither returned value borrows the sidecar or caller XML. The existing two-operand source_child compatibility entry retains all old callers and maps the substantive core's successful tuple to the old String.

The contradictory XML ownership is also removed. OWNERSHIP2.md:5-61 defines the sparse sidecar's actual owned token arena, origin, views/edit descriptors and pending flag. It contains no XML buffer, model clone, borrowed slice, interior mutability or self-reference. Existing returned Strings remain sole owners of XML. Token/view handles index vectors within the same final owned metadata record. No full Field/control-text clone or all-byte mapping is added.

The two real creators are closed at OWNERSHIP2.md:88-94 against comparison.rs:13305 and :13844. The paragraph creator ends its occurrence/snapshot borrow, reborrows its own optional sidecar through the original preprocessing and optional shared-root projection, then moves it into metadata extraction. The control creator hoists the existing field_result_source_paragraph expression in the same evaluation order. It constructs the sparse record only from the actual already captured occurrence/closure, retains field_scopes order, completes both existing helpers and only then inserts Arc::new(facts). No self.fields mutable borrow encloses these calls.

Simple extraction at OWNERSHIP2.md:96-108 preserves the current comparison.rs:9047-9078 sequence. It saves main_view before child extraction, then supplies projection.as_mut().zip(main_view). Every direct Run explicitly uses the same field_view parent, rather than whichever Run last changed a current-view cursor. Sequential exclusive borrows end on each tuple return. The observed lower result is joined and moved while that Run String remains alive, then the String drops. The old field_xml-to-shell move, reverse direct-Run removals, shell-to-remainder copy and final shell-first/Run-order fact concatenation retain their existing owners and order.

Shell Edits and parent Splice descriptors keep their distinct scalar handles. Actual fact-vector lengths supply checked final index rebases. Complex form has its one existing observed residual call and no simple-form clones or child loop. Completed metadata receives the sidecar by move, so nothing points into a dropped local String or popped frame. This is a coherent concrete operand/lifetime chain and closes D1 without requiring an invented mutable borrow or metadata XML copy.

## Preserved errors, transfer and resource constraints

Zero further finding. Old XML/namespace/source_fragment/lower residual errors retain their reached positions. New inconsistent source-site/view proof remains pending and cannot preempt later old reads. No incomplete metadata record is inserted. Existing occurrence and field_scopes partial effects retain their old contract, without a fabricated rollback guarantee.

OWNERSHIP2.md:110-114 carries the entire immutable Arc through SourceSnapshots, prepared binding, installation and exact Some/None reverse restore. Scalar handles never become clone/model identity. The actual original occurrence and publication association remain separate from view offsets. G-only typed coverage, P's no-extra-getter boundary and the dual expected-only display plus independent metadata consumers remain unchanged.

Sparse paths, namespace/opening facts, transform/staging records, fact copy-out and alternate emitter visits remain charged at actual sites. Views share one token arena. Sibling Runs add only their actual child descriptors and observations. The fixed helper/extraction/splice chain does not authorize a full view-history scan per site, token cloning per Run or a new XML traversal. Old preprocessing/child/remainder allocations retain their old accounting. No Source credit, quota, allowance or materialized-output authority is introduced.

## Inherited applicability and remaining gates

The prior review's clean assessment of the same parsed-tree alternate observation, exact legacy vector, maximal partition/core/coverage proof, complete opaque namespace policy, corrected direct alias classification, original-biased dual consumer, transaction/receipt rules and27 discriminators remains applicable. The replacement diff changes their projection ownership/caller wording and appends the explicit bounded ownership mechanism. It does not rewrite those policies, physical publishers, independent baselines or prospective commands.

Defects:0. Smells:0. Nitpicks:0. No remaining affected callability, ownership, source/error-priority or structural finding was established. All new fields/signatures remain uncompiled/unrun. Root adoption, actual source applicability reconciliation, independent source preflight and separately granted compiler/runtime checks are still required. Original7/44/Q195/Q1305/N194/A1-A12, Q1329/Q1335/Q1336, historical failed/passing epochs and full API/HLD/scoped/microscope/installed/native/Word/schema/hash49/RSS/resource/SemVer/final debts remain intact. END.
