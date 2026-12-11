# F-X395, revision projection contract, pass 1

**Reviewed**: The actual tests-only Base frontier and existing deferred revision materializer, against approved A2/A6/A8/A9 and the proposed private accepted-projection caller adaptation.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. This is a fixture/contract qualification defect, not proof of a new parser or materializer fault. The bounded clone-based caller adaptation is source-feasible within F395's promised projection scope, subject to the explicit policy below and normal independent source/runtime review.

## D1, fresh deferred revision is mistaken for a materialized accepted paragraph

`crates/rdocx-oxml/src/text.rs:48001`, in the identified tests-only F395 source epoch. The complete frozen insertion at `F-X395-baseline-source1-20261125/rdocx-oxml-text.rs.insertion.txt:108` asserts physical `paragraph.accepted_text()` equals P!xZ before invoking either projected getter. Actual LOWER2 stops there with PZ. The accepted revision's projection and later move-to/wrapper rows are unvisited.

The source deliberately distinguishes initial physical read facts from materialized semantic Field content. Revision construction at `crates/rdocx-oxml/src/revision.rs:755` records deferred simple Fields, including a content paragraph whose run vector is not yet semantic. `content_paragraph` at `:865` is a borrow of that stored state, not a materializing getter. The existing unit at `:3864` explicitly expects empty initial insertion/moveTo runs and then obtains the two actual simple Fields through `physical_content_paragraph_mut`.

The approved plan's mode inventory and A9 narrative describe the already materialized revision case as though it also qualified a fresh deferred import. A2 at `.claude/plans/F-X395-design.md:140` and A9 at `:147` still require the real imported insertion/moveTo projection, current authority and semantic/coordinate evidence. Neither row authorizes priming the fixture or weakening its eventual projected characters. The test must distinguish the original stored deferred view from the returned semantic exporter view.

### Required bounded disposition

Amend the sole plan's revision branch inventory and A9 fixture explanation to distinguish fresh deferred revisions from already materialized revisions. Record actual initial PZ and the four reached direct/SDT mode observations as Base facts. Keep P!xZ, actual link destination/range and both returned modes mandatory on the repaired projected view. Preserve the original physical deferred model, paths and raw bytes before/after every query. Do not materialize or mutate the test's source revision to establish its premise.

The proposed normal adaptation belongs in the existing `append_accepted_inline_revision` at `text.rs:18349`, carried into F395's common run/link/boundary append policy. Its existing kind filter must run first, accepting only Insertion and MoveTo. On that selected revision, clone once and call the already public doc-hidden `physical_content_paragraph_mut() -> Result<Option<&mut CT_P>>` at revision.rs:873. On Ok(Some), recursively append that actual semantic paragraph through the common projection policy and preserve mode. Do not modify the original revision or widen the method's accepted kinds. Deletion and MoveFrom remain omitted without materialization.

The infallible public projection signatures remain unchanged. Specify Err/None as unavailable semantic materialization, retaining the original revision's existing nonmaterialized accepted fallback for that mode. Do not unwrap, add a getter error, guess a linked label, retry through unscoped raw parsing, force an unchanged flag or turn a materialization refusal into admitted source. Preserve whatever original accepted content the existing fallback has, rather than inventing Field text on failure. A named refusal control must establish this branch without fabricated Source facts. Success must be qualified separately and cannot be inferred from clone construction.

This policy is a bounded caller adjustment to an existing semantic reader. It requires a plan amendment because the materialization/error boundary was omitted from the approved implementation prescription. It requires no new API, parser admission, owner model or change to the materializer itself.

## Source and authority assessment

`CT_Revision` derives Clone at revision.rs:339. Its raw XML, parsed context, current paragraph and deferred flag therefore travel together. The materializer at `:880-897` reparses only when the paragraph is absent or semantic Fields remain pending. It forwards the successful reader's actual raw map and live registry through the existing produced-input route. It does not register a new ingress or derive authority from the display string. The original raw XML remains serializer authority. Its context clearing and Arc detachment affect the clone, not the retained input revision.

For an already materialized revision, that same method returns its current paragraph without reparsing the original raw XML. The existing refreshed-cache unit at revision.rs:3896 proves why the distinction matters: a materialized Field can have a new current cache and serialized source. The adaptation must preserve that current state. It must not refresh accepted content or normalize Field caches merely to obtain a projection. The existing `simple_field_source` unchanged guard at text.rs:17767 still determines whether a Field's old simple source may expand. Scalar overrides, clear and checked child replacement retain their existing current/prepared route.

Both projection modes must reach the same owned semantic child append, while physical `append_accepted_revision_runs` and physical run-path APIs remain unchanged. The current borrowed helper at text.rs:18409 cannot return loans from a temporary materialized clone, which is why adapting the owned inline helper is the concrete feasible location. No temporary references may escape it.

Layout already uses this materialization API in `prepare_layout_paragraph_projection` at `crates/rdocx-layout/src/engine.rs:14927`, on its own prepared model. Native HTML input at `crates/rdocx/src/document.rs:55990` clones the document model and does not itself promise that semantic preparation. Thus a layout-only existing caller cannot qualify the exporter route. A9's field-aware joined-layout, current-cache, effective-property, drawing and source-coordinate checks remain mandatory after the projection shape changes. No layout GREEN is inferred here.

## Evidence and finite limits

Claimed Base is `4a269acfb5cc807b8c2030f4e6f8985231f3f96f`. Production lower text remains integrated F349 `fcaf074d`, with a tests-only live epoch identified by the frozen source packet. Read each HANDOVER first and authenticated all seven ordinary source members, manifest `44995f68f1c06792ba8ea72e8e8eef5bd8ef896e1b3cb011f385ca0b0797548c`, and all 46 ordinary runtime members, manifest `b88715157457ba6e5883cc1e3c7c9e903e693f1c0e96ec5bcc7f4075201b1f54`. Both packets are under the active F395 worker's `.claude/scratch/`, dated20261125. Artifact descriptors are inert and no saved executable was accessed.

Actual CHECK, fresh builds and three positive catalogues succeed. LOWER1 reaches actual source/Field/link premises and reports genuine missing-link RED in both modes. LOWER2 prints direct false/true and inline-control false/true, then fails its insertion physical-text premise. No complete14-mode observation is claimed. The separate HTML body stops at a different source_replacement premise and supplies no exporter RED credit in this report. These distinctions remain preserved rather than repaired by assertion relabeling.

No product, fixture, plan or status was changed by this reviewer. No Cargo, test, helper, controller or retired/held tree was accessed. Actual implementation, qualifying imported projection GREEN, the remainder of A1-A9, mutants, independent microscope, scoped and final integrated evidence remain pending.

## Smells

None found.

## Nitpicks

None found.

Return to INT for the bounded contract/fixture disposition, then normal source authoring and independent affected review. This pass is ended.
