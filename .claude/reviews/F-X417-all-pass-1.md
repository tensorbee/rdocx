# F-X417, all, pass 1

**Reviewed**: working tree diff against `7e81a9839` (15 files changed, 1114 insertions, 128 deletions)
**Verdict**: 0 defects, 2 smells, 1 nitpick

## Defects

None.

## Smells

### S1, Chart axis validation skips Strict OOXML chart namespace and relationship URI
`crates/rpptx/src/lib.rs:4220` and `crates/rpptx/src/lib.rs:4255`

`chart_package_axis_issues` matches chart relationships with exact equality against Transitional `rel_types::CHART` rather than `rel_types::is_same_relationship_type`, and `chart_axis_reference_issues` only recognizes the Transitional ChartML namespace `oxml_chart::C_NS`. A Strict OOXML presentation carrying a chart under `http://purl.oclc.org/ooxml/officeDocument/relationships/chart` and `http://purl.oclc.org/ooxml/drawingml/chart` with an undeclared plot `axId` would bypass the check.

### S2, Text control-character refusal formats run and frame errors inconsistently
`crates/rpptx/src/lib.rs:26430`

`reject_non_xml_text` delegates to `oxml_core::xml::reject_non_xml_characters` when `allow_vertical_tab_break` is `false` (producing `"invalid value: ..."` via `OxmlError::Display`) and uses a separate `format!` without that prefix when `allow_vertical_tab_break` is `true`. Unifying both paths through one predicate produces identical message formatting across all text setters.

## Nitpicks

- `crates/rpptx/src/lib.rs:4195` and `crates/rpptx/src/lib.rs:4232`, prefer `if let Some(rels) = package.part_rels.get(source)` over `package.part_rels[source]` indexing.

## Not found

- `correctness`: checked `CT_ParaRPr` ordering, empty `w:tc` detection (including nested tables and `w:txbxContent` boundaries), document-wide duplicate bookmark and revision id tracking outside `mc:Fallback`, undefined style downgrade to warnings, OPC `TargetMode` checking, chart `c:axId` depth state machine, and non-mutating text refusal across `rpptx` and `rpptx-py`. No defects found.
- `contract`: checked all 5 acceptance criteria (A1 to A5), test matrix cases (C1 to C3), consumer map parity, and both listed HLD updates (`docs/hld/04-opc-and-packaging.md` and `docs/hld/06-presentationml-model.md`). No defects found.
- `panics`: checked every new production helper in `oxml-opc`, `rdocx`, `rpptx`, and `rpptx-py` for `unwrap`, `expect`, slicing, and overflow on untrusted input. No panic paths found.
- `tests`: verified `fx417_*` regressions cover every positive control and failure mode and would fail if the implementation were reverted. No defects found.
- `structure`: verified `chart_package_axis_issues<F>` has two real instantiations today (`stored_package_issues` and `Presentation::validate`), no speculative traits or wrappers were added, and no new `tests/` binaries were created. No defects found.
- `hygiene`: verified `git status --short --untracked-files=all` has zero untracked files, `.claude/scratch/` and `/tmp` have zero leftover F-X417 artifacts, generated `samples/` was removed, and `fx417_pptx_validation_catches_bad_target_mode_and_undeclared_axis` uses an RAII `Drop` guard (`Fx417TempDir`) for guaranteed temp cleanup. No defects found.
