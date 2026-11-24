# F-X355, body control publication domain, pass 1

**Reviewed**: Finite final body-control trace at sole-plan lines518 to530, against its A5/A6 obligations, selected Direct/TableCell signatures and cited ordinary Rust.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Scope and independence

The body-control trace was authored by q511/Root. I recommended identifying one next mandatory domain during planning triage, but did not author this trace or its cited mechanism. This assessment does not independently recertify prototypes, historical results or the whole F355 plan.

Read applicable promised-domain, original full-domain, corrected full-domain and two-domain HANDOVERs, existing progress, A5/A6, selected publication signatures and the final trace. No dedicated body-control HND was present in the named ordinary handover inventory. Only this report was written. No source, scripts, runtime, status, held worktree or stopped alias task was accessed or changed.

Reviewed sole-plan SHA-256: `f7f93eec9bfc1133508e5549a41287399394e7c9d5cb2b03e0b5065ce88f071e`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Capture and successful model insertion

The source trace correctly separates actual original capture, optional capture-map binding, namespace-completed detached bytes and successful typed insertion. Body parsing captures the sdt, completes external bindings, then calls the control parser. The latter creates its own reader over those detached bytes, binds available captured maps and records SdtContent at the actual successful child insertion. None falls back to whole RawXml. No typed success or original-part coordinate is inferred from that fallback. Sources: `crates/rdocx-oxml/src/document.rs:13939`, `:13963`, `:13976`, `:13990`, `crates/rdocx-oxml/src/content_control.rs:2544`, `:2548`, `:2562`, `:2570`, `:3263`, `:3268`, `.claude/plans/F-X355-design.md:522`, `:528`.

The enclosing body Arc is created at body completion, rather than attached retrospectively by matching a paragraph. Existing private WordBlockComponent paths describe successful producer insertions and include SdtContent. They are candidate transport plumbing, not an F355 namespace receipt or a public nested target. Sources: `crates/rdocx-oxml/src/document.rs:14075`, `crates/rdocx-oxml/src/text.rs:15032`, `:15041`, `.claude/plans/F-X355-design.md:522`, `:530`.

## COW and actual lexical emission

The selected mutable body paragraph is first located through borrowed slots. Only its containing body root then reaches Arc::make_mut, and nested control descent returns the inner paragraph. The final trace correctly requires the old root to be authenticated before that frontier and the actual successor to be carried through supported mutation. The returned Paragraph wrapper itself supplies no missing original birth join. Sources: `crates/rdocx/src/document.rs:24037`, `:24052`, `:24059`, `:24070`, `:42547`, `.claude/plans/F-X355-design.md:524`.

Control publication performs actual model admission, publication budget and preflight before its sdt start. It opens the distinct sdtContent frame and sends its real paragraph child through the paragraph writer using the same work and emission operands. The paragraph assembles retained root attributes before its start is emitted, then writes descendants. Serializing that paragraph alone cannot prove the enclosing-control invocation or its lexical frames. Sources: `crates/rdocx-oxml/src/content_control.rs:2870`, `:2879`, `:2934`, `:2945`, `crates/rdocx-oxml/src/text.rs:22363`, `:22381`, `:22384`, `.claude/plans/F-X355-design.md:526`.

The existing scoped from-read body-item publisher still owns source validation, returned-input association, Field registration, its real work lease, complete owner write, extraction, lease drop and output admission. The trace preserves these operations and does not replace them with control capture maps or route metadata. Sources: `crates/rdocx-oxml/src/document.rs:6973`, `.claude/plans/F-X355-design.md:528`.

## Exact remaining contract seam

A5 includes controls and nested owners. A6 retains ordinary/scoped agreement and genuine Source/Field/occurrence/copy obligations. The selected public enum has only Direct and TableCell, and its successful reader row supplies a body-root Weak, range and optional fixed table route. Those selected representations do not express the traced detached-control child relation plus current whole-control emission target. Sources: `.claude/plans/F-X355-design.md:75`, `:76`, `:406`, `:411`, `:454`, `:475`.

The final section therefore identifies an existing mandatory full-domain STOP rather than claiming the seven methods already cover this input. It leaves widening the two types versus another concrete API disposition for a separate explicit decision. It selects no eighth method, new error policy, namespace authority, renewed input or allowance. Actual work/copy/peak, ambiguity, broader positives, B1/B2 and provider/local/final requirements remain. Sources: `.claude/plans/F-X355-design.md:520`, `:530`.

## Not found

No additional capture/map/COW/emission contradiction, invented callable coverage, unsupported Source authority or qualification claim was found in this finite trace. This review supplies neither the missing representation decision nor source readiness or design approval. The pass ends here.
