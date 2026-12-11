# F-X358 lock and returned transcript contract, ordinary pass 1

Reviewed the other author's LOCK-AND-RETURNED-TRANSCRIPT-PROPOSAL.md in full, 84 lines, against the cited frozen private source and the sole plan's A7/B4/current-source obligations. Verdict: 0 defects, 0 smells, 0 nitpicks. This is bounded design-selection readiness, not implementation, publication, source-work or full B4 approval.

I did not author the reviewed proposal. My earlier publication/mechanism/disposition notes are outside this review. This report does not independently attest to those notes or re-review my earlier product implementation. Current product source is inspected only to verify this other author's proposed mechanisms and factual compatibility claims. Root supplied fresh report preflight368fec. No Git operation or compiler/test was used to create a second preflight or runtime result.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Lock scope and error-order checks

The proposed distinction is supported. Existing direct ordered scalar replacement checks the selected child Field lock and preserves that Field object, whereas whole cached-run replacement checks its target lock and has separate held ordered-source-owner guards. It does not establish a general recursive descendant-lock prohibition on every removed container. See private `crates/rdocx-oxml/src/text.rs:12550`, `:6509` and `:12633`. The proposal explicitly limits its new rule to selected Ruby retirement under ordered scalar replacement and excludes ordinary run replacement and set_cached_runs from the added recursive rule, at proposal `:7`, `:14` and `:18`. This is an explicit new typed-path decision rather than an incorrect historical compatibility claim.

Checking physical rt before base is coherent for a whole Ruby being retired, even though its display is base-only. The proposed axis excludes private baseline, alternative unselected carriers, raw lookalikes and instruction operands, while keeping actual selected cached descendants. It does not treat that physical inventory as a current-display selector. See proposal `:24-26` and current `text.rs:8289`, where enclosing lock permission already follows actual cached Field owners. Parent scalar authority remains separate from this narrowly new removal rule.

The chosen failure frontier is precise. ordered_normalization_plan performs its current model/work/attachment checks before normalized_from_plan stages and normalizes children. replace_ordered_result_text validates the requested scalar/reserves leaf work, then processes content in accepted order. A new Ruby check at that Ruby action preserves earlier scalar/work/child/stale-path errors instead of moving every lock to a global preflight. See current `text.rs:6772`, `:6812`, `:12455` and `:12515`, and proposal `:28-37`.

Live-owner atomicity is not falsely expanded into zero candidate mutation or complete ledger rollback. The existing normalized candidate installs only on success at `text.rs:6748`, and the existing locked-child control preserves the already assigned public pending scalar at `text.rs:50955`. Proposal `:39` retains that distinction and sticky/refused side effects. The required direct/rt/base/deeper lock, scalar-empty/nonempty, earlier-error and whole-replacement contrasts are named at proposal `:80`. Those are future evidence, not claimed executions.

## Returned parser transcript checks

The identified missing links are real and distinct. ParsedWordText and ParsedWordRunTexts currently identify direct content slots and run facts at `text.rs:3102`. returned_run_inputs resolves direct Text and actual inline/anchor drawing maps at lower `document.rs:5604`. The natural Ruby push passes no Ruby text facts at `text.rs:10539`, the rt path lacks input/facts at `ruby.rs:583`, and the base path's child parser still calls parse_run_raw without child input at `ruby.rs:828`. A paragraph-wide base-only vector cannot encode nested rt/base ownership. Proposal `:45-56` states those facts without claiming current correspondence already works.

The private extension at proposal `:62-66` supplies actual content-index-bearing Ruby facts, separate run-aligned rt/base facts and raw/property maps in the existing run transcript. It preserves the block-owner path domain, avoids a new public Source/path API, captures the real child WordFieldInput before parsing, records only successful model pushes, and preserves empty physical slots. This is sufficiently concrete for bounded source selection. The full-Ruby and legacy base-only observation channels must consume the same actual parser result under their respective callers, not parse or clone the model again to manufacture facts.

The namespace-completion stop is necessary and correctly explicit. Current complete_fragments at `ruby.rs:764` computes retained-root plans and can replace a fragment with namespace-completed bytes. A source map of the pre-completion capture is not automatically the map of that result. Proposal `:68` requires actual writer mapping transport or a stop for explicit private mapping adaptation. It does not infer authority from equal length, byte equality, root baseline or model order. This report therefore supplies no claim that transformed raw correspondence is already solved. Both drawing roles, DeletedText disposition and kind/cardinality refusal are retained at proposal `:68-70`.

## Field receipts, projection and selection readiness

The proposal retains the substantive existing producers. WordFieldInput::register is an actual original-read registry path at lower `document.rs:3372`. Complex projection builds replacement runs, remaps coverage and registers actual Fields through the real registry at `text.rs:16232`. prepare_template_field_from_read requires successful read facts and an actual Field source map before preparation at lower `document.rs:6789`. Proposal `:74-76` preserves those policies and the distinction between original parser facts and later current-to-new-current clone handbacks. A Field-shaped value, an outer receipt or equal independent allocation does not become a new origin.

It also correctly declines to claim that transcript plumbing itself constructs a typed complex Field or repairs publication. The existing Ruby child reader parses individual runs. A separately selected run-container projection must return real physical/logical coverage and remapped child facts, with no one-to-one run-count assumption. Simple-form disposition and Q370 remain outside this mechanism's claimed result. See proposal `:76` and current ComplexFieldProjection at `text.rs:15378`.

Ready for independent INT selection of this bounded lock policy and private transcript/source-preparation direction, retaining the stated namespace-completion and separately selected projector/publication stops. It is not ready to claim source budget closure, implemented lock behavior, typed import, save/reopen, authored simple publication or the three later Native lifecycle methods. Actual clone/work/error/capture tests and all B1-B4/final gates remain pending as proposal `:80-84` says. No requirement was waived to obtain the zero-finding result.

## Scope and authentication

Read only the designated proposal, relevant current source and canonical process/contract text. No source, proposal, plan, scratch packet or shared-record edit occurred. No compiler, test, parser/candidate execution, old helper, process probe, Git/remote action or remediation occurred. Only this review report was written, and the review ends here.

Reviewed proposal SHA-256: `6a56a439b6547659a35c4488cdc097a0f6a3a672dcd1d398b702b36ed2f8e80e`.
