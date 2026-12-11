# F-X399 first fixed roundtrip frontier, pass 1

Defects: 1 test reconstruction-context defect. Smells: 0. Nitpicks: 0. No additional production defect is established by this frontier.

## Actual bound observation

Worker paths are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex`. Read the completed fixed-lower records and exact matrix test. The current PPr file authenticates to `63e2c97245c2958752ab1c7283e8da158c1cefca783f88ec4120cb1d0b9d2d94`. Its production change is the approved section-only binding vector at worker `crates/rdocx-oxml/src/paragraph_properties.rs:1287`, supplied to the unchanged observed six-operand reader at line1309. No source operation was performed by this reviewer.

Saved `F-X399-fixed-lower-build.jsonl` reports actual build-finished success true and its matching lib-test artifact fresh=false. `F-X399-fixed-lower-artifact.json:1` records SHA `e6b30fc9b8c5607d5d668defab42f345b1931895c0a292f94075ac65627c479b`. Catalogue succeeds and names the selected test. `F-X399-fixed-lower-results.json:1` contains one completed body, exit101. This is saved-record provenance, not a target executable query or a claim of an unavailable sealed manifest.

Actual `F-X399-fixed-lower-body-1.stderr:2` through `:5` identifies `section_local/defaults/ordinary_reopen headers`, actual empty versus required default/h1. The preceding imported header AND footer assertions passed. The ordinary section write and reconstructed-document parse both returned Ok. No first-roundtrip full matrix success is inferred.

## D1: reconstructed parent omits the ordinary writer's canonical relationship binding

The first case is section_local, with no ancestor declaration and a relationship declaration only on the imported section, worker PPr4335 onward. The matrix's imported scope at line4414 declares q as Word and w as foreign. After successful import the test invokes `section.to_xml` at line4477. At lines4478 through4482 it constructs a new document root by changing only the original foreign w binding to Word and embedding the ordinary fragment. For this first case the new root declares q and w, but not r. The imported rel alias does not bind the distinct r prefix.

This contradicts the actual ordinary fragment writer's parent context. Canonical `crates/rdocx-oxml/src/document.rs:12735` routes `CT_SectPr::to_xml` through Publication with no source context. In an ordinary unscoped call the existing section writer selects Word prefix w at line12806 and relationship prefix r with declare_relationship=false at line12824. It emits canonical r:id on header and footer references at lines12844 and12878. The canonical full document writer provides that context explicitly: `document.rs:15829` declares xmlns:r to the relationships URI on its document root. No change to those existing ordinary writer semantics is part of F399.

The new test manually recreates the parent instead, omitting that binding. Namespace lookup at `document.rs:14216` requires an actual encoded same-prefix URI entry, so unbound r:id is not recognized when that handmade document is reopened. Its parsed header vector becomes empty. This is not evidence that the ordinary writer omitted the modeled reference children or lost their IDs. There is also no justification to broaden the reader to accept a lexical r name without its declaration.

The raw saved streams do not contain the complete serialized fragment or reconstructed output XML. Accordingly, the canonical-r emission and absent parent binding are source-derived facts from the exact executed operations, not a claimed captured byte comparison. The branch is sufficient to explain the observed first loss without a new diagnostic or guessed writer repair.

## Narrow next action and limits

Correct only the test's reconstructed ordinary-publication parent to supply the canonical relationship namespace used by the actual ordinary writer. Keep original import scopes and all missing/foreign/default/shadow negatives unchanged. Keep the independent literal header/footer ID, type and order assertions. Do not add relationship authority to the original imported negative inputs, relax the ordinary reader or change the writer's namespace policy. The existing normal full document root is the concrete reference for this wrapper context.

A fresh affected qualification remains necessary. The only earned fixed observation is successful first section_local/defaults imported header/footer modeling followed by a successful ordinary write and parse of the incorrectly scoped reconstruction. The ordinary_reopen footer assertion, remaining four placements, nine later input cases, and final completed50 marker are unvisited. The separate preservation/error test, styles producer fixture, four unchanged lower controls and every fixed Native consumer are also unvisited in this fixed run. Their historical OLD outcomes remain separate. No claim is made that the x-root preservation frontier or later errors are already fixed by this execution.

Only this report was written. No fixture/source edit, compiler, target, executable, Native output or unrelated operation occurred.

END. Review lease released.
