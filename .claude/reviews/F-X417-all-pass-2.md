# F-X417, all, pass 2

**Reviewed**: working tree diff against `7e81a9839` (15 files changed, 1112 insertions, 128 deletions, plus pass 1 review record)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: verified S1 remediation (`rel_types::is_same_relationship_type` and Strict ChartML namespace `http://purl.oclc.org/ooxml/drawingml/chart` alongside `oxml_chart::C_NS`), verified S2 remediation (`reject_non_xml_text` unified into one predicate with consistent message formatting across run and frame setters), and re-verified all Word and PowerPoint validation and refusal paths. No findings.
- `contract`: verified all 5 acceptance criteria (A1 to A5), test matrix cases (C1 to C3), consumer coverage across `oxml-opc`, `rdocx`, `rdocx-cli`, `rpptx`, `rpptx-cli`, and `rpptx-py`, and both listed HLD updates (`docs/hld/04-opc-and-packaging.md` and `docs/hld/06-presentationml-model.md`). No findings.
- `panics`: verified N1 remediation (replaced `package.part_rels[source]` indexing with `package.part_rels.get(source)`) and re-checked all new production code for `unwrap`, `expect`, slicing, or integer overflow on untrusted inputs. No findings.
- `ooxml`: verified Transitional and Strict ChartML namespaces, `CT_ParaRPr` child order, `CT_Tc` block-paragraph presence without leaking across nested `w:tbl` or `w:txbxContent`, `mc:Fallback` exclusion for duplicate bookmark and revision ids, and ECMA-376 `ST_TargetMode` exact matching (`"Internal"`, `"External"` or omitted). No findings.
- `tests`: verified `fx417_*` regressions and updated validation assertions pass across `oxml-opc` (`111/111`), `rdocx` (`regression_test` + `integration_test`), `rpptx`, `rdocx-cli`, and `rpptx-cli`, plus `clippy -D warnings`, `fmt --check`, `wasm32`, and `hash_harness.py --check` (`49/49`). No findings.
- `structure`: verified no speculative traits, wrappers, feature flags, or new `tests/` binaries were introduced, and `chart_package_axis_issues<F>` has two concrete instantiations. No findings.
- `hygiene`: verified zero leftover untracked worktree files outside `.claude/reviews/`, clean `.claude/scratch/` and `/tmp`, removed `samples/` output, and RAII `Drop` temp cleanup in `fx417_pptx_validation_catches_bad_target_mode_and_undeclared_axis`. No findings.
