# F-X399 OLD preservation frontier, pass 1

Defects: 1 existing reader-scope defect. Smells: 0. Nitpicks: 0. Fixture defects established: 0.

## Actual reviewed epoch

Worker paths below are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex`. Read the new PPr preservation test and completed `F-X399-old-lower-*` source/results/raw records only. No changing Native output, target or executable was inspected. Production remains the original reader, with tests added for this feature. This is a first-frontier assessment, not a full implementation microscope or a new product execution.

The saved build JSON reports build-finished success true and one matching actual lib-test artifact with fresh=false. `F-X399-old-lower-artifact.json:1` identifies rdocx_oxml-319aa9a0175c1911, SHA `493645df8e133bc6b421dcc3e0f1149bea42a1dc895357f3acad6976ae8430ff`. The saved catalogue contains the selected tests. These are saved compiler/record joins, not an independent hash of the target executable. There is no sealed aggregate manifest supplied for these loose lower logs, so no additional manifest-authentication claim is made.

## D1: valid local opaque-attribute binding is unavailable to mandatory section root capture

The test literal at worker `crates/rdocx-oxml/src/paragraph_properties.rs:4491` explicitly declares `xmlns:x='urn:opaque'` on the same sectPr that carries `x:flag='a&amp;b'`. The x:opaque subtree is inside that declaration's physical scope. The enclosing document declares the actual q Word binding at line4494. The original literal is therefore not missing the x binding. The first operation on that source is `CT_Document::from_xml(...).unwrap()` at line4496. No ordinary writer has yet run and no serialized intermediate could have lost the declaration.

Actual `F-X399-old-lower-body-2.stderr:2` through `:3` records that first parse failing with `InvalidValue("root attribute prefix `x` is unbound")` at line4496. This is an existing mandatory parser limitation on a source-bound attribute, not an observed serialization defect or failed imported-reference assertion.

The source chain is concrete. The current PPr branch obtains real decoded local overrides and merged section bindings at canonical `crates/rdocx-oxml/src/paragraph_properties.rs:1284` through `:1286`, but passes the narrowed prefix operand separately at line1299. Its `properties::word_prefixes_at` helper retains only actual Word declarations (`crates/rdocx-oxml/src/properties.rs:543` through `:565`). The local x declaration is available in sect_pr_bindings, but absent from that prefix operand.

Before reading section children, the mandatory section reader calls `bindings_outside_retained_root(owner_bindings, root, word_prefixes)` at `crates/rdocx-oxml/src/document.rs:11293`. That helper captures root attributes using only word_prefixes at `crates/rdocx-oxml/src/text.rs:30947`. `capture_root_attribute_record_in` constructs its namespace map solely from that argument at `text.rs:1168` through `:1178`. `RootAttributePlan::read` skips namespace declarations as independently retained attributes at line1066 and resolves x:flag against the supplied map at line1070. `root_attribute_namespace` returns the actual unbound-prefix error at line1013. It does not merge the root's local declarations itself. Thus the separately complete section-owner bindings cannot rescue this existing call path.

This exposes the same complete-scope operand deficit selected by F399, with an earlier root-attribute error than the header/footer vector comparison. It does not justify a global parser change, a missing-binding exemption or deletion of the opaque attribute. Keep this valid source and apply only the already approved section-only effective-binding enrichment to the current observed call. That operand must carry actual x as well as relationship bindings, while preserving root/owner/consumer/observation arguments and old error order. The implementation then needs actual qualification of this entire preservation and error test. No success of that future action is inferred here.

## Other actual lower outcomes and unvisited work

`F-X399-old-lower-body-1.stderr:2` through `:5` shows actual empty imported headers versus literal expected default/h1 in section_local/defaults/imported. The new scope matrix stops at that first comparison, so its later consumers and lifecycle cases are unvisited. `F-X399-old-lower-body-3.stderr:2` through `:5` shows the existing styles fixture's imported header count 0 versus 1. These are genuine reader RED observations, distinct from the earlier mandatory error in body2.

Body2 never reaches its imported reference count/ID assertions at worker PPr4510, either ordinary preservation epoch, raw/change/entity custody assertions, reopen at line4520 or the three direct-versus-paragraph error controls at lines4522 through4550. Its authored complete marker is unprinted. None of those promises is qualified by this failure.

The four unchanged direct/body controls in results rows4 through7 exit0. Each corresponding raw stdout contains one passed test and zero failures. Their existing assertions remain bounded unchanged-path controls, not proof that the affected PPr boundary is fixed. Overall, seven lower bodies were run: four pass, two stop at genuine missing-reference RED assertions, and one stops at the existing mandatory root-scope error described above. Native build or consumer outcomes are outside this pass.

Only this assigned report was written. No source, fixture, compiler, target, Native run or parser-policy modification occurred.

END. Review lease released.
