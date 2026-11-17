# F-X385, contract, pass 1

**Reviewed**: Complete sole draft, its source/analysis operand mechanism,
consumer inventory, A1 toA12, R1 toR7, HLD impact and final qualification.
Read repository guidance, generated design adapter and canonical workflow,
intake2 HANDOVER/C13, exact donor regression, F291 preservation and F294/F286
coordination. This is an independent nonauthor design assessment.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The bounded private mechanism is
approvable by INT. This report does not approve, claim, implement or qualify
runtime acceptance of F385.

Root granted the exclusive canonical review-file lease only. No source, plan,
progress, shared record, intake or prior report changed. No authored/extracted
function, project import, AST execution, Cargo, compiler, test, Target/process
probe, network, cleanup or remediation occurred.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual contract and source identity

The sole plan hashes
34e7c61a0630f734d738040af01cf71924cd2fbed1acb3ec20caa5aa3fa015fc.
Progress hashes
1ca76067c665c9f840d9453f203a05392444bf4ed93a9c4d554b3bba9dd2e0c2.
Actual source SHA256 values match the plan:

- comparison.rs,23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3.
- document.rs,6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87.
- lower text.rs,77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f.

These pins identify the source inspected, not a build or current semantic RED.
The branch is sprint/s96.1 and F385 remains pending in both shared ledgers.
The design retains no formal dependency while preserving completed F291 and
in-progress F294/F286 contracts. No donor-stack edge is silently adopted.

## Both reads and the five callers

`crates/rdocx/src/comparison.rs:9468` actually snapshots the faithful model
before drawing graph normalization at9475. GuardProjection observation and
SourceMetadata remain before project_source_body at9536. The proposed call
passes that original model separately from its existing cleaned/inspection
analysis clone. The properties-only second snapshots.body at9896still runs
at its existing position on the faithful source operand, with actual source,
bindings, original options and fallible property extraction retained.

Independently inventoried all calls: three production calls at9536,9736and9752,
and the existing F298/opaque-property unit calls at26020and26048. The exact
private signature accounts for both operands at every call. Related owner-local
and root paths retain their actual story_document model/source/bindings and
normalize one same-call clone with the actual document and physical owner.
Unit controls pass the same model twice when no normalization occurred.
No arbitrary same-count pairing, lower accessor, read reuse or public API is
introduced by this contract.

SourceSnapshots::paragraph at11156onward still performs shared-field grouping,
modeled run spans, source replacement/detachment and Field metadata work even
on the properties-only route. The plan preserves those calls and their errors.
Lower `crates/rdocx-oxml/src/text.rs:22995` to23048continues to require actual
outside-run shape and boundary correspondence for a shared Field span. No
normalization-specific equality exemption or raw-source rewrite is proposed.
Exact constructor/read counts are not established by this static observation.

## Property correspondence and clone cost

`comparison.rs:9961` changes typed DrawingML inline/anchor identities and
relationship values. Its drawing walker at9983does not change the ordinary
paragraph topology. Native `document.rs:27326` detects drawing-bearing root
slots before Arc detachment. Table roots can copy contained payload, so a
per-paragraph cost bound would be false. The plan explicitly retains that
larger real related-clone cost.

GuardProjection's body/table/row/cell/control/paragraph methods at8981onward
write matching existing indices. Recorded run host writes at9248clear raw
host payload or shape text-body fields. They do not insert, remove or reorder
the ordinary body paragraph domain. The borrowed visitor at
`document.rs:25873` and lazy visitor at26354traverse matching body, paragraph
controls, table/row/cell and nested-control owners. They exclude DrawingML
shape text bodies and Field-result paragraphs from this ordinary walk.
Those readers retain their separate checked domains.

That actual closed transformation chain supports the ordinal property map:
snapshot lookup uses source paragraph pointers, while the corresponding
analysis paragraph receives lazy marked-source removal. Equal counts alone
supply no certificate. The R4same-count/different-owner and sparse-property
controls are material discriminators. A future transform changing this walk's
domain requires a revised mechanism, not an unchecked generalized zip.

The existing F298 tests at comparison.rs25968onward retain the marked-only
`typed[2][0] == 1` and written-slot guard-inspection controls. R7requires real
clone observations for0/1/8drawing-bearing related roots. The plan does not
claim free COW, invent a new counter/export or waive F294 throughput and F286
RSS/work contracts. Missing Field-constructor/allocation measurements remain
explicit rather than inferred from a reader count or elapsed time.

## Downstream consumers remain source-qualified

Default run_signature at22865uses the modeled Field-owner signature, with
run_content_signature at22896not reading physical Field spans. Nondefault
policy_run_boundary at16421and attributed_run_units at17564operate on modeled
units. normalized_body_with_options at23240and postcondition_body at23144
consume the private analysis values and existing property/Empty-marker policy,
without a further checked source snapshot. The ordinary-part Character
postcondition option stays distinct from original snapshot options.

Original SourceMetadata/shared-root grouping remains attached to original
model pointers and first snapshots at9506and the existing metadata functions.
Later detach_field_spans at23646and modeled_paragraph_run_spans at25085retain
their actual original-model/source routes. Paired text boxes at24192onward
parse fresh owner-local source models, obtain their own snapshots and keep
the significant shared-root refusal at24225. The three signature analysis
models are not returned as source authority to those consumers.

This static boundary is necessary but does not prove the complete public
comparison succeeds after the argument correction. The plan requires actual
later detachment/shared-root and reopened public outcomes. A later refusal
must remain unqualified and trigger exact source-backed revision of this sole
mechanism if another normalized-source consumer is discovered. Passing the
second snapshot alone is expressly insufficient.

## Complete C13 and public qualification

Intake C13/Q137keeps both mandatory reads, drawing/Field grammar, owner graphs,
wrong-source/owner and late-error controls. The authenticated donor regression
is `PR450/verified-head/crates/rdocx/tests/regression_test.rs:413118` in intake2.
It builds a real image seed, shares drawing and complex Begin in one run and
asserts the retained refusal in all three granularities. Its source supports
the concrete fixture recipe. No donor executable,90case success claim or
native outcome is adopted here.

R1retains that unreduced shared Begin trigger with real source/graph premises,
all three granularities and changed/identical inputs. R2retains shared End,
separate runs, complete/incomplete/nested shells, drawing-free controls and
VML. R3retains actual inline/anchor image/chart graphs, related root/owner-local
parts and equal textual rIds with different physical targets. R4/R5retain
qualified namespace aliases, opaque/foreign states, actual ignore policies,
wrong source/owner, stale or rearranged input, late failures and unchanged
publication. Their expected behavior remains current branch-specific support
or original refusal, without declaring every missing graph inherently refused.

The concrete cause is established only for typed DrawingML normalization.
VML and other Field/related contexts remain required factual controls with
unproved shared cause. They cannot disappear after a simpler positive passes.
Current admitted RED, Rust/type feasibility, source traversal observations and
fixed public success are all still unperformed.

The actual Native compare/compare_with_options signatures at1128/1138remain,
with diagnostics separate from revision counts. Actual accept_all/reject_all
in revision.rs507/512and story_revisions in document.rs42460supply the named
resolution/listing routes. Existing Python compare/resolution and CLI callers
retain their actual option and consumer boundaries. R6requires actual pending
revisions, independently reopened Accept and Reject destinations, graph/raw
preservation and no published analysis docPr0or graph signatures. Installed
Python, CLI, held/fresh state and final native qualification are not supplied
by private helper tests or source facts.

## Closure and remaining gates

A1 toA12map to the seven concrete existing-carrier regression groups, public
consumers, preservation controls and final riders. The local regression gate,
meaningful compiled mutants, exact five-file HLD intent and matched risk rows
are concrete. No new public representation, module, trait, generic, flag,
validator or unchecked equality rule is proposed. Immutable49baselines and
seven samples stay unchanged. Every intentional behavioral delta needs its
normal labelled commit and reviewed Tests/Harness evidence.

INT may approve this source-closed design separately. Claim/start still needs
the current approved plan, source/coordination recheck and normal workflow.
Actual current RED, fixed outcomes, all R1 toR7controls, clone/resource
reconciliation, installed consumers, mutants, implementation microscope,
scoped gates and preparation/integration remain due. SDK/Word16.115,
hash49, full installed typing/runtime/CLI/WASM, F286/F294 final measurements,
SemVer, the authorized final hosted CI action, full verification, sprint
review and close remain pending. This review supplies none of those results.

Review ends and the exclusive canonical review-file lease returns to INT.
