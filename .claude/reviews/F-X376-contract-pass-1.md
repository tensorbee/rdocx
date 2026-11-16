# F-X376 contract review pass 1

**Mode**: independent design contract review, read-only
**Verdict**: 1 defect, 0 smells, 0 nitpicks
**Recommendation**: close the imported property-source proof before approval

Reviewed the sole plan SHA256 `ab208aa036bc57cfb0499010ccb871ab4281234df6a329e1a4b99c24fbd7ca2f`, including the Q117 consumer reconciliation and concrete LOCAL provider gate. This reviewer authored neither F376 nor its proposed context mechanism. Read AGENTS, CLAUDE, WORKFLOW/design/risk and composition rules, current F376/F379 backlog scope, F293 constraints, the actual Table/Row/Cell/Document/HTML constructors, Native/style/layout resolution and source-property models, and the Native/Python merge and section-publication paths. Canonical branch is sprint/s96.1. Other untracked plans/reviews were left untouched. No F348 worker or target was accessed.

## Defect

### D1, Typed pPr finiteness does not prove absence of opaque imported property source

**Citations**: `.claude/plans/F-X376-design.md:133`, `:167` and `:170`.

The chosen context rule says to use the finite guard on typed pPr layers, then asserts that the existing style projection retains source carriers. It explicitly leaves choosing the relevant imported source-capsule/default/table discriminators until before approval. The current projection is not a complete source-opacity proof, so that factual decision remains blocking.

`parse_scoped_ppr_with_observation` calls the typed parser after consuming the property root and passes namespace bindings, not its arbitrary root attributes, at `crates/rdocx-oxml/src/numbering.rs:1466-1475`. The ordinary justification branch at `crates/rdocx-oxml/src/paragraph_properties.rs:991-994` reads w:val into jc and supplies no carrier for additional attributes on that modeled child. The finite Native comparison reconstructs allowed typed ordinary fields at `crates/rdocx/src/table.rs:902-1010`. Therefore an imported pPr with ordinary right alignment and an additional opaque producer attribute can have the same CT_PPr projection as the clean ordinary property, while their full source differs. This is a source-model observation, not a claim that Word interprets that foreign attribute as numbering.

That full source survives separately. A style stores the captured pPr at rank20 in modeled_xml at `crates/rdocx-oxml/src/styles.rs:441-444`. Document defaults retain the complete source_xml wrapper at `:696-710`. Conditional layers retain raw_xml alongside their typed projection at `:164-188`, and their direct pPr projection is produced at `:2253-2259`. The proposed borrowed CT_Styles can reach those facts, but the plan does not specify which exact selected source capsule is authoritative, how current typed edits are reconciled with its retained original, or a bounded proof that distinguishes an ordinary source wrapper from an unproved opaque property. Passing the typed finite guard alone cannot implement its declared conservative opacity policy. Rejecting every sourced layer would instead fail the explicitly required same-source ordinary positives at plan:173-175 and A4.

Before approval, specify one concrete bounded source/projection rule for selected docDefaults, default paragraph/base-chain pPr, table/base-chain pPr and conditional pPr, including current typed edits, duplicate/selected physical occurrences and namespace-only ordinary wrappers. Name the exact existing source fields/seams it consumes and the retain result when proof is unavailable. Include a discriminating pair whose typed pPr projections agree but whose retained property source differs by an opaque root or modeled-child attribute. Add clean same-source ordinary positives for each relevant layer and an edit-after-import case so stale original source cannot silently override current facts. Keep F293's helper and grid/omission behavior unchanged, and do not create a general XML interpreter to answer this finite proof.

This same unresolved premise affects A4/A5 and LOCAL gate conjunct1 at `.claude/plans/F-X376-design.md:414`. A prospective list of runtime tests cannot substitute for choosing the actual imported-state contract before provider approval. It does not require executing those tests during design review.

## Smells

0 smells. The concrete readonly styles/default-table inputs on existing handles are a bounded mechanism. Immutable borrows share the existing handle lifetime, so ordinary safe Rust cannot mutate document styles through a competing mutable Document borrow while the handle is live. Reading current paragraph/table properties at merge avoids a stale derived flag. No new public context factory, renderer dependency, wrapper framework, cache or Source allowance is proposed.

The constructor map covers the actual mutable literals in document.rs, table.rs and the HTML importer, including nested tables and the local-cell seam. These paths still need real scoped compilation and the declared lifetime/auto-trait checks. Their current source inventory does not justify claiming that compilation or behavioral propagation has already passed.

## Nitpicks

0 nitpicks.

## Remaining contract assessment

The complete-chain rule correctly refuses to treat collect_style_chain's cycle/missing-base truncation as proof. It conservatively retains explicit styles, all direct or inherited numbering metadata including0 and unresolved IDs, selected default/table/conditional potential numbering and unknown relevant context. Unrelated numbered styles are excluded from that decision. The defaultTableStyle settings candidate is accurately described as a conservative boundary rather than an asserted current layout input. This is merge-only policy. Inherited grid loss remains F379, while F293 admission and F375 boundary rebasing remain unchanged.

Native merge first errors, same-cell behavior, checked width/span and candidate assignment remain in their actual order. Python's document/table/owner checks and same-cell object return precede its staged edit. Its real replace_story_content path can refuse a retained section-owning paragraph before revision commit. Native model retention and Python atomic refusal are correctly separate outcomes. Existing row-major payload concatenation and continuation structure remain authoritative. Rust borrowed handles and actual Python owned-view staleness are not conflated.

The LOCAL gate at plan:414-418 is a genuine prospective conjunction: actual named Native aggregates, the existing integration entrypoint's constructor/physical-owner tests, actual installed Python, bounded unchanged controls, meaningful restored mutants, scoped evidence/HLD, independent clean implementation review and normal prepare/integration. Only an integrated ancestor with that approved gate actually passed may qualify F379's provider-prefix completion. It is not satisfied by a reviewed-only F376 or by an unperformed final Word campaign. D1 must be closed before that gate's imported-context predicates can be approved. All SDK/Word, full installed/runtime/resource/hash49/CI/SemVer and sprint final riders remain pending.

Only this review report was written. No Source, plan, status, HLD, scratch packet or other file was modified. No test, project script, probe, observer, Cargo, policy suite, formatter, cleanup or remediation ran. Review pass ended and ownership returns to INT.
