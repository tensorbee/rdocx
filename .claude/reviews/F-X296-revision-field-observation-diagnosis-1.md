# F-X296, revision Field observation diagnosis, pass 1

**Scope**: Read-only escalation after the second actual Field fixture failure. Current Native source remains `afcba66ad03e3c431414ff3b6c66346dd961e18a8eefa589c6c142fa686a5867`. The previous independent whole static review is retained as its original observation. This report adds the diagnosis of the newly available failure. No source patch, compiler, parser execution, test or runtime operation was performed by this reviewer.

**Result**: One confirmed fixture precondition defect. No product defect identified by this diagnosis. The current source's simple-field revision is supported deferred source, rather than an already modeled live Field omitted by the helper.

## Actual failure and evidence boundary

The retained `/private/tmp/s961-f296-remaining20-transport-1/remaining-1/case-00.stderr` ends at `crates/rdocx/src/document.rs:64682` with `actual live revision`. The supplied run has a fresh Native producer and eight successful memberships, then this selected case fails. No new selected case is credited PASS. Earlier simple/control and the two complex histories reached their assertions before this later revision failure, but that does not make the whole selected case pass or establish imported revision coverage.

## D1, the revision fixture requires a live Field before its intentional materialization

`crates/rdocx/src/document.rs:64607` constructs `<w:ins w:id="7" w:author="Context">` containing the same simple PAGE field used by the direct simple-field case. `crates/rdocx/src/document.rs:64680` applies the nonempty retained-live-Field requirement to this revision, but this is not the initial state that the canonical revision reader produces.

The helper at `crates/rdocx/src/document.rs:64542` calls `CT_P::source_runs()` and selects actual `RunContent::Field` values. This is an appropriate observer of already retained Fields. The diagnosis does not support repairing it by reparsing XML or forcing deferred content into a Field.

### Actual grammar and representation

`crates/rdocx-oxml/src/revision.rs:253` selects Ordered mode for Insertion and MoveTo. `crates/rdocx-oxml/src/revision.rs:591` invokes that mode for the original valid insertion. Its raw header has the required integer ID and author under the real header reader at `revision.rs:421`. The source is not an unsupported revision payload merely because no initial live Field is visible.

The ordered revision parser at `crates/rdocx-oxml/src/revision.rs:1865` invokes the canonical CT_P parser with `source_facts: Some(&mut facts)` at `revision.rs:1897`. For a Start fldSimple, `crates/rdocx-oxml/src/text.rs:21619` captures the raw source. When source_facts is present, `text.rs:21633` sets `simple_fields_deferred` and pushes raw XML into extra_xml. It does not call parse_simple_field or create a RunContent::Field in that branch. Empty fldSimple has the same explicit distinction at `text.rs:21814`.

The returned revision stores `semantic_fields_pending` from those facts at `crates/rdocx-oxml/src/revision.rs:606`, selects Marker when physical facts.runs is empty at `revision.rs:607`, and still keeps the paragraph projection at `revision.rs:614`. `RevisionContent::Marker` here does not mean the raw revision or its field source was discarded. The original subtree remains in raw_xml, with a separate deferred projection state.

This behavior is explicitly discriminated by existing `semantic_revision_projection_keeps_initial_raw_admission_and_models_actual_simple_fields` at `crates/rdocx-oxml/src/revision.rs:3609`. For ins/moveTo, it asserts that initial content_paragraph.runs is empty. Only after `physical_content_paragraph_mut` does it require actual SEQ/TC Field values. `materialized_simple_field_revision_refresh_keeps_checked_typed_owner` at `revision.rs:3642` separately asserts the pending state and materialization lifecycle. These are inspected source assertions, not new execution claims.

### The observer already traverses revisions

`crates/rdocx-oxml/src/text.rs:18303` delegates source_runs to tracked_paragraph_runs. `text.rs:18030` visits BoundaryOwner::Revision. `text.rs:18063` first traverses the revision's content_paragraph, otherwise its actual RevisionContent::Runs and nested revisions. Thus adding a generic RevisionContent recursion to the helper is not the missing mechanism. For this insertion, the paragraph projection exists but contains deferred wrapper XML. `BoundaryOwner::Wrapper` is deliberately skipped at `text.rs:18033`. There is no retained typed Field for an immutable run observer to expose at that stage.

Calling `physical_content_paragraph_mut` to make the assertion pass would change the subject. At `crates/rdocx-oxml/src/revision.rs:708` it can parse actual retained raw source, replace content_paragraph, clear semantic_fields_pending and clear read_context. That is a substantive state transition with real reader and possible Field-construction effects. It cannot be smuggled into an observation helper or preparation after the original state is frozen. Field construction itself assigns the actual owner identity at `crates/rdocx-oxml/src/text.rs:7479`.

## Finite remediation recommendation for Root

Preserve the exact original simple-field insertion history as a distinct deferred-source control. Before and after old/current locator samples, establish that the actual typed revision exists with its original kind/id/author, exact retained wrapper bytes and its original deferred projection. Compare complete root model, package parts and writer XML as before. Require the actual admission dispatch premise independently. This branch must preserve all mandatory old scanner/nth work and no optional scalar/address work. It may explicitly assert its expected absence of initially modeled Field values, but must not discharge the promised live-Field-under-revision criterion by an empty vector.

Add a separate live-Field revision history using an actually modeled complex Field. A concrete source precedent is `accepted_revision_refresh_changes_one_field_of_a_shared_run` at `crates/rdocx-oxml/src/revision.rs:2782`. Its insertion contains complex DATE and PAGE sequences within one physical run and requires a PAGE RunContent::Field through content_paragraph before mutation. A finite PAGE/cached carrier following that same physical shape is a justified candidate. It must first prove an actual typed revision and nonempty actual root-owned Field source tuples in both fresh and imported subjects. That setup remains to be executed, rather than assumed from the precedent.

For the new live revision case, retain the existing per-root owner ID, instruction, cached result and source replacement tuple. Compare each root to its own original facts across both samples, never normalize IDs or equate independently parsed roots. Keep full model/parts/XML preservation and actual prefix dispatch scanning. Require exact old/current full fallback counts and named work maps. Keep the original public edit callback-once, untouched Field source, save/reopen and changed selected neighbor assertions.

A different useful discriminator is a revision containing one modeled complex Field beside one deferred simple Field. Its source_runs result must contain the modeled complex owner while the simple source remains in its original preserved representation. This rejects both a helper that misses all revision owners and a helper that reparses deferred XML into fresh Fields. It is an optional bounded discriminator to execute after its exact representation has been established, not a replacement for either original simple revision or the live complex revision control.

The revision admission latch at `crates/rdocx/src/document.rs:17971` is set before the actual CT_Revision::story_raw_is_typed call. The latter runs the actual constructor at `crates/rdocx-oxml/src/revision.rs:500`, regardless of whether every nested source becomes an initial live Field. Keep that dispatch test independent of Field presence. Neither this deferred case nor the modeled complex case licenses a lexical-marker predicate or a false-admission shortcut. Existing reached-false and later-reader-error cases at `crates/rdocx/src/document.rs:64807` remain required.

Supported deferred source must not be relabeled unsupported or dropped. Existing opaque/declining source controls must retain their actual representation and first-error policy. Do not alter parser/materialization behavior, Source registry, public APIs, callback placement or locator fallback to accommodate a fixture assumption.

## Product assessment and handback

The actual failure is at the fixture's pre-sample nonempty-field assertion. It supplies no evidence that the optimized locator changed a revision owner, dropped source, skipped a required reader or returned a wrong location. The source trace explains the observed empty helper result using an intentional, separately tested deferred representation. No product defect is established. Actual execution of a corrected distinction and the remaining current cases is still required.

The earlier case-11 complex premise failure and this new revision failure remain immutable historical outcomes. No test completion, scoped F296 acceptance, F295 composition, installed public consumer, numerical or memory qualification follows from this diagnosis. Root owns the distinct remediation phase. This review ends here.
