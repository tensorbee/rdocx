# F-X405 legacy setter contract review, pass 1

Verdict: both bounded prospective contracts are coherent. Defects: 0. Smells: 0. Nitpicks: 0.

This is genuine independent contract review of Q1801 and Q1803, authored by a different agent. It is not implementation review, source authorization or a completed-feature microscope. Only this report was written. No source, plan, progress, HLD, Cargo, runtime, controller or target action was performed.

## Authenticated authority and custody

Read each HANDOVER before its packet. Authenticated all six members of Q1801 direction2, manifest SHA-256 `2ea69c2d50e9ad4423f4eb84eb89b2bb960747956c9fb7f6e371d20a3ea0af82`, and all five Q1803 members, manifest SHA-256 `595e3cd17a3fcc5468ed1af4f5b1d023e809678987593a82463fc7d61b3945ca`. Authenticated every PINS input, including the immutable lower Source18 text and Body implementation, Source15 Control and Source27 Native files, and the sole current F405 plan at 787459 bytes, SHA-256 `21b2fa3e81e46980aa2f691c5439cd81b3a7699afb2868bb89738d11c3763bf8`.

Read both complete proposals and caller censuses and compared the substantive source paths and exact symbol census against those immutable images. References below use original crate paths and their pinned source line numbers. Moving workers were not used as source authority.

Q1801 direction2 explicitly supersedes direction1. Its SUPERSESSION record preserves the original direction1 manifest `96f1d0adbb58863c1cae3ef14a3cd93eb1899ae64eb64e9ad52d82977fcccfb6` and original proposal. Both original pins were authenticated. Q1805's three corrected HLD filenames are disclosed rather than silently replacing the old packet. This custody correction adds no implementation or approval claim.

## Q1801, inherited source-order Field mutation

Defects: 0. Smells: 0. Nitpicks: 0.

The proposed mandatory-parent public sibling has a complete signature, value/remaining ownership and Result<bool> behavior. It selects the existing private core once with None Word and Some parent. It does not expose WordOperationWork or introduce a new recursive mutation algorithm. The existing ordinary public signature and None,None delegation at `crates/rdocx-oxml/src/text.rs:8479` remain exact. The actual Native caller at `crates/rdocx/src/field.rs:2286` already receives the continuing parent and migrates only this boundary, preserving value and error conversion.

The proposal correctly retains malformed-owner validation before account acquisition/status in the existing core at `crates/rdocx-oxml/src/text.rs:8494`. Current-owner decrement, original nested order, raw-only suppression and structure-changed fallback remain the actual algorithm. Recursive argument/switch calls at lines 8527, 8541 and 8555 keep optional existing Word work and the same capture. The Control helper at `crates/rdocx-oxml/src/content_control.rs:3267` deliberately stays a private Some Word, Some Body call. Routing it through the new public sibling would discard policy and is expressly prohibited.

Partial effects are described precisely. Remaining can already be decremented when a later nested owner fails or raw-only suppression returns false. No whole-call rollback is promised. Selected leaf validation, required ffData, canonical display/value-kind errors, separate Word model work, candidate clone and both publication comparisons retain their actual order at `crates/rdocx-oxml/src/text.rs:9016`. The existing final zero admission in the recursive core covers both successful true and false results at `crates/rdocx-oxml/src/text.rs:8564`, while reached old errors escape first. Only an actual locally owned account finishes. Some neither reacquires nor finishes.

The caller census distinguishes the sole direct Native gap, three existing private recursive calls, Control's Word-preserving helper, upstream body/table/row/cell/control/textbox traversal and test-only hooks. The historical Source27 test arity state is explicitly historical and must be rebound against coherent current source before implementation. The sibling does not purport to fix Q1803 or the upstream read-only selection operation.

Prospective controls discriminate early versus late status gates, source order unlike storage order, raw-only versus structured instruction changes, actual no-op versus mutation, partial remaining effects and old malformed/type/publication errors. Genuine repeated producers must establish refusal rather than manually setting quota or flags. Compatibility and lifetime tests are explicit, and no unrun test is claimed as evidence. Real representable old error fixtures still need execution after implementation.

## Q1803, inherited inline Control mutation

Defects: 0. Smells: 0. Nitpicks: 0.

The proposed new public sibling and private owning/borrowing core close the actual Native setter at `crates/rdocx/src/field.rs:2366`. The old ordinary public signature remains. The shared core contains the real orchestration rather than duplicating the staged mutation. Its explicit sequence matches the old implementation at `crates/rdocx-oxml/src/content_control.rs:1444`: preflight, model_fields, optional actual Control acquisition, outer candidate clone, existing staged call, successful owned finish or inherited check_refusal, then false or install.

This is a genuine distinction between ownership and inheritance. The None branch retains its old acquisition and finish. The Some branch borrows the actual parent, omits renewal and ownership finalization, and checks refusal only after successful staging before either false or commit. Existing finish is a delegation to check_refusal in the pinned Body implementation at `crates/rdocx-oxml/src/document.rs:6628`, so the proposed terminal status check uses the existing public operation without a numerical work hook.

Preflight errors and Word model errors retain priority over a sticky Body state. Staged ordinary errors still escape before final status and install. The existing projection preflight and prepared clone are not confused with the outer candidate and are retained at `crates/rdocx-oxml/src/content_control.rs:1716`. False discards the candidate, successful true installs only after the final account gate, and shared work plus already performed upstream ordinal decrements are not rolled back.

The staged body at `crates/rdocx-oxml/src/content_control.rs:1464` remains the single substantive algorithm. The proposal preserves actual paragraph projection, private Field selection, normalization, canonical and shared physical span branches, complete cardinality and actual source-slice checks, independently owned child/revision rejection, real replacement-child parsing, reverse splices, source record rebasing and pending edits. No typed slot, fake Source, parser retry or new selected source domain is introduced.

The exact symbol census and callers agree with the pinned sources. Ordinary repeated-owner tests at `crates/rdocx-oxml/src/text.rs:53206` and `crates/rdocx-oxml/src/text.rs:53213` keep their ordinary API calls and actual serialized/reopened assertions. Proposed inherited controls preserve those outcomes while exercising real same-parent continuity, false-path refusal and candidate atomicity. Earlier preflight/Word failures, later coverage/source/parse failures and paid prefix effects are distinct obligations, not one generic error-string assertion. All remain prospective and require genuine qualification.

## Public surface, HLD and retained debt

Both doc-hidden methods are honestly treated as additive public Rust surface. Each receives one exact API8 inventory row, ordinary compatibility and documentation duties, installed/package/WASM applicability and inclusion in the final three-host SemVer/F321 union. No release, tag, version or publication is selected by these proposals.

The actual existing HLD list is retained: 03-architecture.md, 04-opc-and-packaging.md, 10-bindings-spec.md, 12-testing-strategy.md and 14-development-backlog.md. Future built-state prose must follow coherent implementation and qualification. Neither packet adds a second operative plan or claims to complete the wider F405 provider, current-source rebind, work census, fixed profiles, INPUT, HLD, LOCAL, microscope or final sprint riders. Different independent review is now supplied for these two proposals, but Root adoption and an explicit source grant remain separate from this review verdict.

## Totals and end

Q1801: 0 defects, 0 smells, 0 nitpicks. Q1803: 0 defects, 0 smells, 0 nitpicks. Overall: 0 defects, 0 smells, 0 nitpicks.

END. Return to Root for prospective adoption and a distinct implementation phase. No self-fixes or runtime claims.
