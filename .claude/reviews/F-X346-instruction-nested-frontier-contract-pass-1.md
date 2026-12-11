# F346 instruction-nested frontier contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and disclosure

Review only Ruby/Root's new proposed instruction-nested observation frontier at .claude/plans/F-X346-design.md:437 through :447. I authored the earlier lower observer source and admission remediation, but not this proposal. Their semantics, prior source assessments and actual body outcomes are context, not independently recertified here. Read current plan/progress, canonical ordinary parser source and the specifically cited retained fixed source. No source preparation or full B2 assessment is performed.

## Occurrence and acceptance relation

The proposed association has actual substantive seams. InstructionPart::Nested owns its Field and summary at crates/rdocx-oxml/src/text.rs:31323. parse_instruction_syntax assigns a fresh fields slot to each actual Nested insertion at :31428, then records that slot in its token. Equal names, values or XML do not collapse those slots. InstructionOperand::materialize takes the exact slot once at :31343. Extending the private ownership payload with a staged batch can therefore transport the same physical child's rows without a model-equality search, source-string lookup or new Field provenance flag.

The first token is genuinely different from a consumed argument. classify_instruction_tokens consumes it as the instruction name and gives a Nested first token an empty name at crates/rdocx-oxml/src/text.rs:31454. Later nested arguments and switch operands are materialized through their actual argument positions by InstructionSyntax::materialize at :31381. A batch paired with the fields slot must transfer only at the same fields[index].take(), not merely because syntax classification saw the child. The proposal explicitly requires that distinction at .claude/plans/F-X346-design.md:441.

Actual complex close materializes the instruction before constructing its parent Field at crates/rdocx-oxml/src/text.rs:15544. A valid child then moves into parent instruction ownership at :15704, while result-region children follow the separate cached-run path at :15716. A valid top-level Field enters completed at :15721. The proposed cohesive batch payload follows those ownership moves rather than publishing a row at child close. No concrete impossible borrow or ownership requirement was identified for this design-level private payload extension. Its exact cfg(test) signatures and absent-batch initializers still require source assessment.

## Final projection frontier

Completed Fields sharing a physical run are grouped together at crates/rdocx-oxml/src/text.rs:15734. This grouping is not itself final acceptance. In the retained lower-observer-admission-source/text.fixed.rs, the group can continue without replacement at :16214, :16273 or :16306. Carrying the batch with the actual completed/grouped payload permits those paths to discard only their own positives.

The real field_span_runs receives the owned Field vector at crates/rdocx-oxml/src/text.rs:16907. Its successful bare/fallback path emits each owned Field at :17066, and its successful shaped path consumes one Field per proved Field part at :17080. Thus a successful replacement retains the instruction-owned children carried by those Fields. Registry work can still fail before the actual runs.splice at :16032. Appending observation rows only after that splice, as selected at .claude/plans/F-X346-design.md:443, avoids claiming typed paragraph acceptance for a declined or failed group.

Equal physical children remain distinct because their batches accompany separate owning fields slots and completed entries. Grouping adjacent or same-run Fields does not authorize merging rows by name or content. This is a concrete occurrence relation, not a claim that grouped numerical indices grant source authority. A later old paragraph error still prevents the coordinator from returning any successful observations.

## Pending, excluded paths and costs

The three-state distinction at .claude/plans/F-X346-design.md:443 is consistent with the earlier observation contract: absent semantic form, accepted but unproved geometry, and actual metadata failure are different. Discarding a positive batch must not clear whole-paragraph Pending. The proposal expressly retains that policy rather than introducing an unreviewed per-child failure-discard rule. New batch allocation failure must stop disposable observation work while old Field construction, parser errors and projection continue unchanged. A named-but-unproved row cannot be rewritten as name None.

The result-cache exclusion is concrete. CompleteResultTransferFrame consumes cached children by slot and later publishes atomic children in retained lower-observer-admission-source/text.fixed.rs:14423 through :14459. That route needs its own paired batch transport. Enumerating cached_fields and parsed_cached_runs afterward would not establish two physical occurrences. Excluding this route from the first slice at .claude/plans/F-X346-design.md:445 does not claim complete nested coverage or authorize rows for an unproved result transfer.

The source contract explicitly counts new reserves, copying and movement through ancestor levels, simultaneously retained batches and actual lookup/shell work at .claude/plans/F-X346-design.md:447. No linear bound or funding is inferred. A particular moved Vec may transfer without copying its elements, but merging descendant rows into successive ancestor batches can still entail repeated movement and larger retained storage. No allocator, fault, latency or runtime result was established by this review.

## Disposition and activity

Zero defects, zero smells and zero nitpicks in this finite proposed instruction-nested frontier. The proposed genuine controls distinguish materialized outer/child ownership, discarded nested name occurrences, enclosing or group fallback, and equal-named distinct physical children. Exact source plumbing, discriminating outcomes, result-cache/non-Run joins, metadata fault priority, funding and full B2 remain open. No public/provider/formal advancement or source lease follows.

Ordinary canonical and retained Rust source was read. No source, private live tree, shared record or progress note changed. Only this review report was written. No Cargo, runtime, saved helper/controller/script, process record, target, held tree or stopped alias task was accessed. End review pass.
