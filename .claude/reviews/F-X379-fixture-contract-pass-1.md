# F-X379 bounded fixture contract pass 1

Independent tests-only assessment against Base `70488995e4a54ebb2b19b720d8667438a86baf74`. No source changes or execution performed. This is not the full implementation microscope.

Verdict: 0 defects, 0 structural smells, 0 nitpicks within the bounded initial fixtures. The remaining full contract is explicitly unauthored or unqualified, as described below.

The author confirmed the immutable baseline packet and Python snapshot before review. Reviewed integration snapshot `5affca060fa9b8d8e5fd37eb6c8adaffa6d0626fc1cdcbab6c76173abfcdd2da` and Python snapshot `943a47d7a953b5679c44634289491c232bd20d5bcdd127d5770e90c08c8c7a81`. Both retain their complete Base files byte-for-byte and append only the new test. The integration addition is 10660 bytes, Python 4260 bytes. Live integration authoring is outside this assessment.

Authenticated baseline manifest `1c68c9b83b0560df930fecb47cf94043483f1328feff4ab69262a6db003b8493` and all 35 non-executable members. The 36th member is the saved executable, intentionally unopened. Its declared identity is read from ARTIFACT.json only. Original wrong-import snapshot and the exact Q866 import correction are retained separately. That initial CHECK failure is not semantic RED.

## Native fixture and marker assessment

The appended integration test at `crates/rdocx/tests/integration_test.rs:54368` constructs an admitted two-column, 3000-twip-per-column table. The selected physical target has exactly one paragraph, absent direct properties, no runs and empty text. The sole other cell is Total with explicit numId0. A real default paragraph style supplies decimal numId7, level0, start1 and `%1.` with its numbering relationship and content type. The numbered and ordinary variants differ in that inherited paragraph layer, rather than modifying the target to manufacture visible text.

The painted reader uses deterministic layout and actual glyph runs. It applies the accumulated walker Transform to each origin, handles both Text and MultilingualText and records text, glyph IDs, coordinates, font size and advance. A unique `1.` marker, nonempty glyphs, finite coordinates/size and positive finite advance must precede the operation. Its position is separated from Total on the appropriate side. A new unprimed load receives each destructive span, leading or trailing call. This preserves the plan's qualification-versus-operation schedule.

Each numbered Base-success branch checks one remaining physical cell and loss of the positioned marker after save/reopen before recording that schedule as a failure. The aggregate continues through all three schedules and all three ordinary controls before its final named refusal assertion. The fixed-error branch requires the exact operation-specific error, complete body-model and serialized-byte equality, and the same marker text/glyphs plus coordinates/font/advance within 1e-6. These are meaningful discriminators of the intended loss/refusal delta, rather than an effective-property-only observation.

The retained body output and stderr agree with EXECUTION.json: three qualified old successes remove their marker, three ordinary controls pass, then the final assertion fails with span, leading and trailing names. The recorded positive values are glyphs20/17, font11, advance9.173828125, with transformed x222 for span/trailing and x72 for leading. No new runtime was performed in this review. This qualifies only the initial default-paragraph direct-table witness, not all inherited context layers or physical owners.

## Python frozen input and preservation assessment

`crates/rdocx-py/tests/test_core.py:26266` reads the actual Native fixture bytes rather than reconstructing a similar donor. It separately checks empty selected paragraph/runs, absent target pPr, Total's direct numId0 and equality of every saved input member before mutation. Positive and equivalent negative coordinates select the same origin. Held selected paragraph/cell, origin cell and table are retained across the call. Numbered refusal requires the exact public error, held and fresh values and unchanged saved bytes/members. Ordinary success retains existing stale-target behavior. A separately loaded document and saved/reopened result provide additional independent-owner/lifecycle controls.

The omission loop at `test_core.py:26336` reads the actual Native leading/trailing input and output packages. Complete member dictionaries must remain equal through public load/save/reopen. This preserves raw paragraphs, numbering, relationships and omission representations more strongly than a text-only check. It claims no Python omission setter or Python destructive omission operation. The supplied initial Python snapshot is source-qualified here, not an independently audited installed-runtime packet.

## Remaining scope

The progress and baseline handover accurately retain unchanged product table e34d5354 and Document79e54fec. This review grants no product correctness, fixed GREEN, wheel/runtime or full LOCAL acceptance. The full current-context/source matrix, docDefaults/base/table/default/conditional layers, conservative semantic controls, same-handle current edits, nested/related physical owners, unrelated held-owner controls, first-error and partial-candidate cases, nonconsuming/restoration paths, provider regressions, Native reading of Python saved marker outputs, HLD, mutants and scoped verification remain required by the sole plan. No missing full implementation domain is silently discharged by these initial fixtures. Final sprint riders and immutable baselines remain pending. End of bounded review.
