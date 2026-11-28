# F-X385 Q1220 post-projection contract pass 2

## Verdict and identities

Defects: 0. Smells: 0. Nitpicks: 0. The Q1222 contract blocker from pass1 is resolved by the explicit actual-caller transport. This is contract closure, not implementation or actual repaired-repeat acceptance.

Independent review of the revised sole worker385 plan, full SHA `07eaa62a48073acd368572eff0fdb920ad1f162db07bf370701d3f917c7a2bae`. Its exact raw section beginning at line445, including the terminal newline, hashes to `dcf360005972b4b0fa6b9e7ec82fd2a81e38bb10f7b535e393dabb70be8f6952`. Source/tests remain19974468. Reuse pass1's assessed unchanged physical, graph, namespace, output, error and work boundaries, while reviewing the actual changed handoff in full.

## Resolved actual-caller mismatch

At `.claude/plans/F-X385-design.md:463`, the new private main_origins operand lends actual paragraph/run references only for one synchronous paired_run_replacement call. This is callable from the real compare_granular_paragraph Replace branch at immutable `crates/rdocx/src/comparison.rs:18079`, which retains both input paragraphs, source-unit owner indices, assembled selections and the already merged local runs.

Plan line465 selects an origin only from a genuine unit owner index and actual source_paragraph.runs.get(owner). It requires one selected unit and one complete contributing unit for that owner, ignored false, complete raw/typed selection equality and complete clone equality. This closes the distinction identified in pass1: equality confirms an independently established original owner, rather than discovering provenance by searching equal content. Existing complete_run_selection at `comparison.rs:14989` and merge_unit_runs at `comparison.rs:19491` supply actual operands. The latter's same-owner check alone is not treated as complete coverage. No second merge or model cache is proposed.

Plan lines467 to475 correctly keep the actual original borrows distinct from locally reconstructed CT_R addresses and the mutable projector result. Root-frame pointer checks apply to the borrowed parse owners. The actual immutable frame entries and incoming RunSource must agree before projection. After actual projector true, the unchanged original/left source remains bound, while the current right source is checked for its genuine owner and projected slot0. The derived model is not required to equal its pre-projection edited model. These borrows remain inside the existing call and frame lifetime, without a Metadata lifetime extension.

The finite inventory at plan line469 explicitly makes all other four production and six existing test calls None. A nested, copied-without-origin, partial, scalar, generated, multiorigin or wrong-frame route cannot obtain the new specialization by reverse-searching metadata. The public actual attributed path is a mandatory positive in the revised tests, preventing direct borrowed-run unit tests from standing in for it.

## Preserved deciding boundaries

The new specialization remains after both successful real publications and only after the existing exact-byte and single-direct rules decline. The original_xml and updated right-source raw equality are actual diagnostic premises, not guessed reconstruction. The existing six-run pre-matcher and single-direct policies stay unchanged.

Only the produced seven-run grammar is considered. Actual three typed runs, complete plain-cache PAGE, namespace-only carriers, source roles, positive prepared media and significant projector/held/source checks remain required. The new hole is exactly the qualified outer direct docPr value. Nested ID/raw XML, Field form/cache/source, namespaces, root attributes, geometry and every residual byte remain literal. Full temporary CT_R equality adjusts only the outer typed ID/raw cache. Success returns the existing original publication through the existing no-op disposition. No general resplitting, output-as-input authority or Source exemption is approved.

The eighth private operand does not require a new suppression or wrapper. Existing `crates/rdocx/src/lib.rs:23` already applies allow(clippy::too_many_arguments) crate-wide. Normal affected compile and strict checks still decide the implementation, with no implied successful type check here.

The revised tests preserve the real mixed-input public consumer, prior90-case/carrier/physical controls, actual successful projector/publication prerequisites and independent provenance/changed-data negatives. Mandatory reads and errors retain their order. Explicit candidate rows, scope/XML work and selected run clones remain accounted work, without new allowance or receipt. Q1220 runtime acceptance remains open until the implemented actual attributed path and full R3 repeat qualify, followed by changed-source microscope, sensitivity, scoped/strict and all final riders. Only this report was written. No source, plan, tracker, target, compiler or runtime operation occurred.
