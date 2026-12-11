# F-X374 Q1488 supplied-input selection, contract pass 1

## Scope and independence

Independent contract assessment of Root's proposed s961_same_input marker amendment, after OLD test-source preflight D1. This reviewer did not author the amendment or edit tests/configuration. Read the current sole plan's Q1488/Q1489 dispositions, actual six consumers and ordinary hosted command. This review writes only this report and executes no pytest, installation, compiler, product or hosted operation. It assesses proposed selection, not applied source or actual collection membership.

## Findings

Defects: 1.

### D1, existing policy consumers are omitted from the proposed file scope

`.claude/plans/F-X374-design.md:295` limits the additive amendment to test_core.py, pyproject.toml and ci.yml. The actual command also has existing machine-consumed policy callers in `scripts/test_sprint_workflow.py:2997` and `scripts/test_sprint_workflow.py:13147`. The first compares the complete old pytest argv exactly, and the second requires the old quoted marker expression. The proposed new CI expression fails both existing checks if these policy operands stay unchanged.

`scripts/test_sprint_workflow.py:13198` additionally uses the complete old quoted expression as a mutation operand. It would no longer match the amended CI command, making that negative control operate on unchanged YAML and fail to discriminate its intended policy change.

Extend the disclosed file scope minimally to scripts/test_sprint_workflow.py before editing. Update the existing exact command expectation, marker expectation and mutation operand to the adopted conjunction. Preserve the negative control's F295 policy inversion and the new same-input exclusion, and retain every existing failure assertion and unrelated CI guard. Do not weaken literal equality to a broad contains check, remove a mutation, add a skip or change the256-test/2-skip count. Existing exact assertions can continue to enforce both clauses. This is one concrete contract/caller omission, not an executed policy failure or a product defect.

Smells: 0.

Nitpicks: 0.

## Actual supplied-input consumers

The proposed marker has exactly these six consumers in the existing test_core.py carrier:

| Owner | Function and source definition | Actual first supplied authority |
|---|---|---|
| F379 | `crates/rdocx-py/tests/test_core.py:26266`, test_checked_grid_context_refusal_preserves_owners | F379_NATIVE_FIXTURE_DIR at26272 |
| F379 | `crates/rdocx-py/tests/test_core.py:26351`, test_checked_grid_current_context_selects_physical_owners | F379_NATIVE_FIXTURE_DIR at26359 |
| F380 | `crates/rdocx-py/tests/test_core.py:26923`, test_fragment_selected_story_styles_and_numbering | F380_PY_FIXTURE_DIR at26961 |
| F380 | `crates/rdocx-py/tests/test_core.py:27380`, test_f380_numbering_derivatives_and_level_run_styles_same_input | F380_NUMBERING_PAIR_DIR at27410 |
| F380 | `crates/rdocx-py/tests/test_core.py:27601`, test_f380_old_prefix_numeric_note_comment_owners_same_input | F380_OLDP_NUMBERING_DIR at27623 |
| F374 | `../rdocx-s961-f-x374-codex/crates/rdocx-py/tests/test_core.py:27792`, test_native_compatible_insert_document_companion_graph | F374_CASE_ARCHIVE at27809 |

These are actual function-body os.environ subscripts and source-bound manifest/output obligations. They are not optional self-contained tests or collection-time skips. F374 explicitly states that missing LOCAL inputs are setup failures. Their fixture hashes, Native comparands, installed identities, fixed graphs and per-case expectations remain inside unchanged substantive bodies. The existing global pytest import supports the proposed decorators without another import or wrapper.

## Ordinary and explicit selection

`.github/workflows/ci.yml:555` currently runs the entire selected binding test directory with only not f295_final_growth. That command provides no six-test Native fixture authorities. Adding the conjunction not s961_same_input to this actual command is a concrete selection change, rather than changing the tests' missing-input semantics. The proposed marker declaration belongs in the existing rdocx-py pyproject.toml markers list at line37. It does not repurpose f295_final_growth or change F295's separate meaning.

The pinned local pytest9.1.1 primary implementation, `_pytest/mark/__init__.py:255-270`, applies config.option.markexpr to collected item markers and explicitly deselects nonmatching items. Without a mark expression it returns without deselection. Therefore an explicit LOCAL node run without the ordinary exclusion remains selected and reaches its exact hard missing-input/error predicates. Do not implement skipif, environment-dependent collection, missing-fixture fallback, or a global addopts exclusion that would silently filter explicit LOCAL nodes.

The ordinary command is shared with the rpptx matrix row. The new marker expression does not decorate or exclude any additional unmarked rpptx test. No rpptx marker decorator or new marker registration is required there merely to evaluate the negative expression. All existing self-contained rdocx and rpptx bodies and their original f295 selection remain unchanged. The self-contained F380 internal hyperlink inventory test is not among the six marked consumers.

## Final union and compatibility

The contract explicitly retains all six supplied-input nodes as mandatory consolidated final outcomes, each with its genuine source-bound Native inputs and installed configuration. Ordinary deselection contributes zero paired, parity or LOCAL credit. Their explicit commands must not inherit the ordinary negative marker filter, and their actual positive membership, bodies and complete outcomes remain required. A marker alone never supplies a missing fixture or qualifies an unvisited tail.

The already earned F380 LOCAL provider prefix and prior F379 evidence remain their exact historical source/artifact epochs. Additive decorators and selection configuration do not retroactively erase those observations or earn a new final result. Final affected source/config/wheel applicability and all mandatory gates still require their normal explicit qualification. This amendment neither extends public input/API policy nor selects a new Source, graph, importer or refusal.

The six decorators, one existing rdocx-py marker declaration and actual ordinary CI expression are concrete. D1 requires the fourth existing policy-consumer file to be disclosed before those edits. Later source preflight must verify exactly those memberships, unchanged bodies, updated existing policy operands and unrelated tests/configuration. Actual filtered/unfiltered collection and supplied-input LOCAL outcomes remain pending. No new file, module, test binary or public API is needed.

## Disposition

Q1488's selection mechanism is concrete, but this full consumer assessment records1 defect,0 smells and0 nitpicks. Root must first reconcile the omitted policy-consumer scope and obtain affected closure. The proposed marker does not itself close unapplied source, actual CI or final execution. No policy or pytest command was run. Q1489's distinct physical comment-uniqueness remediation remains separate and is not reviewed or closed by this report. The immutable Native OLD epoch may proceed under its separate grant while Python/config remains frozen until that epoch ends. All thirty F374 cards, provider barriers, installed/final acceptance and source/resource riders remain unchanged. END.
