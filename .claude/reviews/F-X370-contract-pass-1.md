# F-X370, full design contract, pass 1

**Reviewer**: Codex contract_360_fresh, independent of Root's F370 plan and any F370 writer implementation. I authored the discovering F344 fixture, not the independently confirmed writer finding or proposed writer repair. Actual independent334 composition triage24814633 is consumed as discovery evidence, not as F370 implementation acceptance.

**Reviewed**: Entire sole F370 draft SHA256 4ad7150cc648d9d43bbf99344176dc028e740e315c14c4a3d37b5c53dc306dff, proposed genuine LOCAL writer gate, actual render_inline1300-1530, F203/F335/F337 contracts and current Native callable/importer boundaries.

**Verdict**: 0 defects, 1 smell, 0 nitpicks.

## Defects

0 new shipping defects found. Registered D1 remains the problem owned by this story, not another finding from this pass.

## Smells

### S1, distinguish preserved semantic rows from affected exact-form pins

`.claude/plans/F-X370-design.md:37`, `:69`, `:71` and `:98`, with `crates/rdocx/tests/regression_test.rs:406928`, `:406937` and `:406941`.

The proposed rule closes every emphasis/strike span around each nonempty gap, while A7 says to preserve all22800original F335 writer assertions and the LOCAL gate requires preserved F335 controls. The existing original control also asserts exact output forms. At least two pinned forms explicitly retain a span across a gap: the D1-derived form at406928 keeps a space inside strong/del, and the exotic form at406937 keeps U+0085 inside del after the strong Euro core. The containment assertion at406941 still requires those exact strings to occur.

Those are not merely the unchanged22800 non-whitespace semantic observations. The latter should remain exact, but preserving the old gap-enclosing literals is incompatible with the stated new gap-placement rule for their constructed pieces. The plan acknowledges intentional Markdown-byte changes generally, yet gives these local control pins no explicit disposition. An implementer could either retain a now-invalid exact form to make the old control pass or silently repin it under the broad delta statement.

Clarify A7/local-control preservation: retain every original fixture, expected source character and non-whitespace mark observation, and all unaffected exact forms. Explicitly allow only exact-form changes genuinely caused by the approved gap-ending behavior, with their independent placement expectation and actual old/fixed bytes reviewed as the labelled behavioral delta. Inventory the affected exact pins rather than deleting the assertions or treating an old whitespace-blind total as their justification. New expected strings can be established during the actual implementation proof. This closure needs no new API, writer feature, corpus skip or pre-approval runtime campaign.

## Mechanism and current caller audit

The existing core extraction at `crates/rdocx-html/src/markdown.rs:1358` trims only piece edges and moves whitespace-only pieces into gaps. Nonempty internal text such as a single marked core containing a space remains inside that core. The code path at `:1328` precedes this trimming, preserves code text untrimmed and performs the existing equal-code merge only with an empty gap and its original hard-boundary policy. Code_span conversion at `:1382` also precedes ordinary emphasis span planning.

Consequently the proposed change can stay in span planning at `markdown.rs:1405` and matching longest-lasting-mark lookahead at `:1429`. A nonempty gap ends every current span, then existing emission closes before gap bytes at `:1504`, writes the unchanged gap at `:1511`, and reopens after it at `:1512`. Empty gaps and actual physical hard boundaries remain distinct. Lookahead must stop at the same future gaps, with the current core still counted at offset0. No code flag, fabricated owner boundary, carrier, postprocessor or parser is necessary. Existing flanking uses the actual gap's first/last characters at `:1471` and retains star/underscore/HTML escalation.

F203's existing undecorated whitespace-only rule is explicit at `.claude/plans/F-X203-design.md:544` through `:549`. F335's physical owner boundaries and current F337 code joins, raw padding, special/literal hyphen and tab distinctions remain required. Closing spans at an external gap does not require splitting code whitespace or internal core content. This is a concrete existing representation, not a general whitespace-normalization proposal or a universal complexity improvement.

Existing Native `Document::to_markdown(&self) -> String` and `to_markdown_with_diagnostics` are callable at `crates/rdocx/src/document.rs:55596` and `:55601`. The low-level actual writer entry is `crates/rdocx-html/src/lib.rs:128`. Production scope stays existing markdown.rs, with existing-unit/regression tests and HLD10. Input model/package/Source authority is not changed by export.

## Actual evidence and proposed local proof

Independent report24814633 attributes the actual s seed335/index0 space0-to6 loss to the current b639 writer, whose literal returned Markdown already encloses the gap in em/del. The source physical space, real package open, actual exported string and fixed-F344 import result provide discovery attribution. This report neither executes that fixture nor treats its private F344 executable as F370's current producer.

The planned worker can reproduce its actual physical source with existing Native construction/package/open APIs, explicitly inspect the selected gap's direct properties and both gap positions, then call its own current Document writer. A desired source-gap0 assertion against independently stated output placement is genuine old-writer semantic discrimination without an absent API or copied comparator. Actual package bytes and held input values can remain unchanged through this read-only export.

Current canonical importer1239 drops raw inline tags, so its public gap observation cannot prove complete source mark fidelity. For example a del scope can be lost by that importer independently of whether the writer correctly represents it. A4 explicitly narrows that observation and separately requires direct expected strings or token placement. That combination can qualify the local writer invariant without borrowing F344 or claiming full parity. Code c and all remaining characters/marks must be recorded honestly, including legacy importer limitations. Full composed Native/source parity still requires actual F344.

## Proposed genuine LOCAL and final boundaries

The gate at `.claude/plans/F-X370-design.md:98` is a genuine proposed Native writer regression gate: actual old/fixed source-gap premises and output, complete bounded gap/context/code controls, meaningful compiled mutants with exact restoration, strict scoped/HLD10 and actual independent implementation microscope. It contains no unperformed external-oracle-only substitute. S1 needs closure before this contract is approved, but no additional prototype or oracle run is demanded by this review.

F337 is the real done prerequisite and current b639 source is pinned. F344 is not a borrowed formal provider. F370 must be labelled, integrated and actually composed into F344 before its current-writer LOCAL checks. The plan retains the fixed F344 expected gap0, every14label witness, full14 producer counts, both independent readers, complete Native import/reexport and all exclusion inventories. No whitespace filtering or accepted gap6 replaces that obligation.

VT is a distinct target-representation boundary. A7 requires per-actual-written-input classification and preserves all original writer fixtures. It does not infer540refusals from family membership, skip the remaining representable rows, replace forbidden characters or weaken XML1.0. The independent triage's22200completed rows are explicitly non-whitespace observations, not complete Native parity.

HLD10 is the complete declared intent file list. Actual Markdown-byte/sample deltas remain named behavioral changes, never baseline recording. Final14spaces/two-reader/full composed Native parity, samples/hash49, installed Python/WASM/CLI/Word/schema/Source/SemVer/CI/F286/RSS/full verification/review/delivery remain pending. Proposed LOCAL is neither approval nor current provider completion.

## Limits and ownership

Correctness, source/consumer contract, panic/resource, OOXML preservation, test provenance and structure checks establish no other finding. Nitpicks0. Current writer SHA256 b6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429 and canonical importer1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579 remain unchanged. Independent triage SHA256 24814633d138f57fbcd3f9a46f1aa723d2da12c2960bafc578f621d38e3bc2a5 authenticated. The plan is draft and every F370 runtime, mutant, strict and LOCAL outcome remains UNEXECUTED.

No Source, Cargo, probe/replay, executable, target, progress, evidence/seal, plan/status, approval or baseline mutation occurred. Only this designated report was written. The pass ends here with all ownership returned to Root. F344 remains suspended with no automatic implementation continuation.
