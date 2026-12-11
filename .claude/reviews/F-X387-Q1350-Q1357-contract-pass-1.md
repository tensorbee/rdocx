# F-X387 Q1350 and Q1357 contract review, pass 1

**Verdict: 1 defect, 0 smells, 0 nitpicks.** D1 is a projection ownership/callability gap in the new creator chain. No implementation, compilation or runtime failure is claimed. The material amendment needs a bounded revision and different affected review before adoption and source work.

## Scope, identity and independence

Read `.claude/scratch/F-X387-q1350-proposal1-20261129/HANDOVER.md` first. Authenticated all14 payloads under manifest57e32a8b5ef0aac19c241f4e99d9cd9c086088de4215ffa1785183b823709814. The current sole plan is exactly CURRENT-PLAN.md, SHA04af1aabc031bea7516809e16d10918a7be637cb1c73b10da35ff1b88dbbf93a. The full1627-line effective proposal4931ebabf72b20e7cda6b4d41da1fd78c59e0372152ffd9ad5977702d51a7602 preserves that entire canonical prefix and appends the mechanism,27 literal rows, caller census and prospective commands. AMENDMENT.md is726d47e421fbc1d96928bc88f8a4efcadd2a5ba13a731342aef6734579bac2e2.

Read the changed mechanism, complete literal/caller/command appendix, governing canonical acceptance and relevant prior clean contract reviews. Checked the actual lower residual reader/emitter, Native source/projection creators, graph coverage acquisition, protected carrier and caller signatures. The29 inherited worker source/configuration pins still match. comparison.rs remainsfcc88369ae5b91a578edde485c60e66d7b87caf20a957d2c97afe3757cb5a994. The old unapplied test candidate and failed epochs are preserved, not a new implementation baseline.

I did not author this proposal or F387 implementation. This is an independent material contract audit. Only this review file was written. No source, canonical plan, progress, scratch, status, target, Cargo, controller, runtime or UI operation was changed or executed.

## Defects

### D1, the simple-Field projection chain requires a mutable record that its declared caller cannot supply

Citations: `.claude/scratch/F-X387-q1350-proposal1-20261129/AMENDMENT.md:143`, `:172`, `:177`, `:179`, `:217`. The corresponding effective-plan declarations are FULL-PLAN-PROPOSED.md:938 and :967-980. Actual current extraction sites are `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:9056` and `:9060`.

The amendment requires those two existing extraction call sites inside field_source_metadata to invoke the substantive source_child_observed path with projection recording. That helper takes Option<&mut FieldMetadataProjection>. However field_source_metadata itself is explicitly declared to receive only Option<&FieldMetadataProjection>. It cannot reborrow that shared reference as the required mutable reference. The caller table repeats this migration, but specifies no separately owned mutable extraction record, return receipt or ownership transfer that supplies the missing operand. Passing None would leave the required child namespace/opening-growth/source-token projection absent for the simple-Field partition this amendment is intended to qualify.

This is not a hypothetical new framework requirement. The proposal's actual positive simple-Field SDT cases need the selected source token/path mapping after namespace closure and direct-Run removal. The prescribed shared-reference entry cannot perform the specified mutable recording without changing the declared contract or introducing additional ownership/interior mutability. No such alternative is selected. It is a static contract-closure defect, not an executed E0502 or other compiler diagnostic.

Close this as one coherent projection ownership revision, including the related XML ownership wording at AMENDMENT.md:141 and :167. Those paragraphs say the projection owns the produced XML, while the source_without* signatures at :182-189 still return an owned String beside the mutable projection and :147/:265 prohibit another full Field/control-text clone. The revised chain should explicitly select one owner for the existing XML and a callable mutable sparse-record path. A minimal option is to keep the existing returned String as its sole owner, make the projection a sparse sidecar, and let field_source_metadata receive/reborrow the actual mutable sidecar through both reached extraction calls. Another coherent owned-result design is possible, but must name the real creator/extraction/consumer operands and lifetimes, without silently adding a full XML clone, parser pass or getter. This review does not apply or approve that repair.

Preserve direct-Run read-before-shell error priority, shell-first fact-vector ordering, one old read per reached site, pending correlation disposition and all existing68 compatibility callers. Add the concrete source/signature migration to the same bounded revision rather than treating an implementation compiler repair as a new semantic result.

## Smells

0.

## Nitpicks

0.

## Remaining material mechanism assessment

No additional defect was established in the selected decomposition or dual-consumer policy.

**Actual lower tree and legacy preservation.** The current properties.rs:820-955 reader records descendant nodes and raw events even under an unknown parent. Its emitter at :1085-1151 stops descent for an opaque root. The proposal therefore has a real existing tree for its counted alternate emission. A separate alternate known-parent/model flag is needed and explicitly retained at the same attribute/event sites. Legacy known state, namespace decode order, fact strings and ordinary Result remain unchanged. The simple fldSimple/sdt edge is genuinely opaque in the current classifier at properties.rs:1027-1060, so a whole-fact partition with a complete strict remainder and actual modeled coverage is substantive rather than an assumed four-range subtraction.

**Partition and namespace policy.** Maximal partitions own disjoint legacy ranges. Nested controls have distinct sites within one partition, and nonselected/opaque descendants remain protected. Replacement requires strict core, all four payload pieces and genuine typed/model/display coverage. Unsupported or partial proof retains the entire legacy fact. Source proof retains actual ordered attributes, form, declarations and original effective bindings. Known values normalize only through existing typed ControlScalar/CT_DataBinding semantics. Unknown attributes/subtrees retain complete real namespace maps and encoded/raw distinctions. No arbitrary foreign QName grammar or prefix-based deletion is authorized.

The exact former direct alias pair remains an independently frozen strict negative. The two separate positives test known-only shadow aliases and opaque aliases with identical COMPLETE actual maps. This correction does not remove or weaken the original matched public alias lifecycle. Real child-local declarations are never discarded as synthetic based on spelling or URI equality.

**G/P and caller coverage.** The actual checked owner acquisition at comparison.rs:12612 already occurs in G graph capture, while P adds no new getter. Proposed accumulation at the existing graph_paragraph/graph_links/graph_control_links loops has real current callers, with None on other entry routes and no authority for the physical-run-only fallback. Coverage is joined through actual ordered source/model paths, not global pointer or tag/text equality. P retains its distinct original occurrence and actual reached publisher operands. The expected G target independently qualifies its complete partition. Six SourceMetadata recursive routes, the body call sites, prepared binding and FieldCloneBinding save/install/reverse restore are enumerated. D1 concerns the still inconsistent projection input ownership, rather than absence of those named consumers.

**Independent metadata and display guards.** SourceMetadata::run currently records the old whole Field facts at comparison.rs:9277, and GuardItem equality independently compares content_metadata. The proposed field/field-control split preserves that full equality conjunct. Encoding conversion remains limited to the core field record. A committed original-root payload receipt must validate and stage both expected display and independent metadata sites atomically. Direct/rejection and unproved paths receive no reconciliation. No candidate fact becomes authority and no whole-field residual is simply cleared.

**Errors, transactions and work.** Old source/attribute/guard/conversion errors complete before a required pending correlation disposition. A direct no-receipt guard stays strict without a new source-constructor refusal. Pool/receipt suffix rollback, partial clone restoration, nested transfer and post-validation expected-copy installation remain explicit. G and P are independently acquired and charged. Sparse path/namespace copies, alternate emit visits, core bytes, overlapping windows and staged expected copies are real costs, with no added quota, Source credit or free cached reparse. The proposed counters and24-event/12-node pure complex input values are prospective source-derived controls, not executed work measurements. D1's revision must preserve these constraints while making the ownership chain callable.

## Test, API and inherited-review limits

All27 rows were inspected. They retain the three full inherited public literal records, both destinations and Run/Word/Character configurations, strict direct negatives, known/opaque alias positives, metadata presence/order/comment/PI controls, modeled id/form/attribute-order equivalences, unbound lower compatibility, old first errors, core descendants, missing coverage, nested partition ownership and private site/rollback sensitivities. Expected baselines are independently stated. No test expectation is derived from a future produced candidate and no row has run under this proposal.

The original seven/44/Q195/Q1305/N194, Q1329, Q1335/Q1336 and A1-A12 remain required. Earlier clean reviews of publishers, interval fan-in/fan-out, four-piece policy, source/error/transaction and inherited tests retain their bounded applicability. This pass neither reopens their unchanged mechanism nor uses them to approve the new lower API or D1 chain. Existing compiler/failed/passing/diagnostic epochs remain historical. No support GREEN or cache qualification follows a diagnostic101.

The additive doc-hidden Rust observation API is correctly disclosed as material published-crate scope, not hidden behind unchanged Native/Python/CLI signatures. Root must separately adopt that scope after contract closure. Lower legacy-output differential, actual source preflight, supported lower/Native builds and positive catalogues, substantive bodies, meaningful restoration sensitivities, changed-crate strict/scoped/HLD and a clean full implementation microscope remain due. Installed/public API/package/WASM/SemVer, native/Word/schema/hash49/RSS/resource and all inherited final riders remain pending.

Defects:1, D1. Smells:0. Nitpicks:0. No self-remediation or implementation approval. END.
