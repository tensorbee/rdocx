# F-X375 independent contract review pass 1

**Mode**: independent read-only design contract review
**Verdict**:0defects,0smells,0nitpicks
**Recommendation**: contract is suitable for INT approval, with all implementation and final evidence still pending

Reviewed the entire sole plan SHA256 `6783a47530e5e389e0993313be342ecdc1f8733f23f113961628ecf80ccef4c8` at canonical `fec3bb960c95c39f7ba4a5df2866e50394cc5c47`, against AGENTS, CLAUDE, WORKFLOW, canonical design/risk/composition guidance, current Native helpers and six vector publishers, lower row parser/emitter, actual Python coordinate/publication code, approved F293 finite property contract and pinned PR448 body/HANDOVER/matrix/complete Native table patch. I authored neither this plan nor its proposed implementation. This pass writes only this report under Root's canonical review-file grant. No source, plan, tracker, scratch evidence, target, process or execution state was changed. No test, probe, controller, policy suite or Cargo command ran.

## Defects

0defects.

## Smells

0smells.

## Nitpicks

0nitpicks.

## Boundary and control assessment

The removal and two insertion transforms at `.claude/plans/F-X375-design.md:91` through `:106` are concrete and internally consistent with the current lower representation. Direct-cell boundaries precede cell p or are terminal at n. Removal coalesces old i followed by old i+1, shifts later boundaries and excludes root-attribute sentinels from arithmetic. Before-children insertion uses the equal-boundary shift while after-children insertion leaves that boundary leading. Span/trailing restoration and leading restoration therefore have distinct stated ties. The plan explicitly declines to recover erased empty-cell provenance and defines the observable coalescing policy instead.

Current `crates/rdocx-oxml/src/table.rs:230` emits each boundary by raw ordinal and interleaves controls at that ordinal. Its parser at `:3093` stores the number of preceding raw children alongside the boundary. The plan correctly requires adding the old left raw count to right-boundary control ordinals on removal and preserving left-before-right order when ordinals coalesce. It handles interleaved storage groups by serialized boundary order, not incidental cross-boundary vector order. This goes beyond moving raw positions alone and does not introduce a lower writer catch-all for invalid out-of-range children.

All six current span/omission vector directions are assigned to the existing helpers with explicit insertion bias. Existing insert_column/split_cell callers retain the previous bias. Existing removal consumers remain on the same serialized boundary policy. The separate column/merge control refusal at `crates/rdocx/src/table.rs:1182` is not imported into span/omission setters whose `row_cell_ranges` and `validate_table_topology` paths differ at `:585` and `:636`. Already admitted empty boundary controls remain controls, with no wrapped-cell coverage or newly accepted payload grammar. The zero-cell case is limited to a private helper, while public omissions still require active row coverage.

## Admission, public consumers and publication

The plan preserves current `cell_is_discardable_for_grid_edit(cell,true)` for span and false for omissions at Native table.rs:1012. The F293 finite domain remains frozen, including its restricted numbering, section, revision, indirect style, source capsule and cell metadata states. It does not import PR448's universal consumption classifier, modeled cell formatting deletion, own-span consumption or numbered-empty paragraph loss. F376's separate merge paragraph-property repair remains outside scope.

Native setters at table.rs:2155 and :2250 retain their clone, original validation/error order and final topology assignment. The plan avoids promising document cache rollback merely because a lower table candidate refused. Widths keep checked integer twip sums and existing overflow behavior. None versus Some(0), span None/one, zero refusal and active-column constraints are stated separately rather than inferred from roundtrip.

Actual Python cell_coordinates at `crates/rdocx-py/src/table.rs:637` normalizes row/col against physical row/cell counts. The public setter at `:1137` stages the document, selects the actual table, uses Conservative preparation only on direct-cell-count change and otherwise adopts a property edit. The plan preserves those existing behaviors and existing extraction rather than inventing a new bool/coercion policy. It names real installed binding tests and held/fresh/error-state observations. Python has no omission setter, so Native omission outputs are compared through Python read/resave instead of claiming a nonexistent route. Direct/nested/related owner tests retain actual physical-source selection.

## Acceptance and verification assessment

All six PR448 marker directions C18 through C23 map separately to A1 through A4. F293-related C1 through C10/C25 remain constraints, not new adoption. A5 adds full control interleaving and zero-cell helper discrimination. A6 covers late candidate refusal, unchanged classifiers and full pre-call state. A7 covers actual installed Python publication. A8 covers existing helper callers and exclusions with concrete reasons. The audit instruction searches direct vector publishers by behavior and does not rely only on helper-name references.

The tests use literal marker, raw-byte, cell and width expectations and compare actual emitted/reopened qualified XML. Names or two readers agreeing are not the proof. Foreign lookalikes, sentinel attributes, nested opaque payload, multiple boundaries and controls, terminal markers, both restore biases, failed later consumption and existing caller defaults are independently discriminated. The compiled mutation roster covers real removal, shift, tie, ordinal, order, admission and premature publication mistakes. Setup/compile failure is not semantic RED and unexecuted mutant descriptions are not kills.

The plan keeps one regression gate with actual Base/fixed tests in existing modules and entrypoints. Local binding qualification, scoped checks and independent implementation microscope remain required. Schema/application parity is not claimed from parser admission. SDK3.0.1, the applicable Word16.115 session, installed Python versions/typing, unchanged49baselines and all integrated resource/CI/SemVer/F286 gates remain pending. No threshold, skip, baseline or final rider is weakened by this clean contract verdict.

## Input identities and limits

Current source hashes match the plan: Native table.rs `b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b`, lower table.rs `f44485b3e5a34992bcaf3edd881d44685d89ae2dcd14a26a9b0ed44204210d4f`, Python table.rs `6658cf5f18e1cf661c5ba0e795a69386c7bcd363ec7d1f56047a753a24dc65aa`, F293 plan `f38cae6d3afcd251a01af038f4fff040015f2b0aef5b0d57092ee7944af88657`. PR448 manifest remains `d9d154ab6a96397174868ab0d102cbef3d32dd58207dd5a1c806b22f9b2e7eeb`, donor head `77c101edd5a8394daf9a993aaa0154285cdb7e4d` and base `eb980e94c8ae1f8b42612f918482bc627e0141a0`.

This is contract suitability, not implementation readiness, a provider completion, proof of fixture admission or an executed correctness/schema/native result. No finding is manufactured to fill a category. Ownership returns to INT after this report and the companion F374 report are written.
