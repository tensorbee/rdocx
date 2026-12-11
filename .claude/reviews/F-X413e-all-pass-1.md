# Microscope review, F-X413e, pass 1

**Target**: working tree on `work/f-x413e-gemini` against base `5184919451ad6b0ade66d2662d4ad84c21cdae70`
**Scope**: `all` (`correctness`, `contract`, `panics`, `ooxml`, `tests`, `structure`, `hygiene`)
**Verdict**: 2 defects, 1 smell, 0 nitpicks

## Defects

- **D1 (`crates/rdocx/src/comparison.rs:40717`, `crates/rdocx/src/comparison.rs:40758`)**: `compare_best_effort_fallback` materializes `base_snapshot = comparison_input(base_doc)?` to read `/word/document.xml`, but then clones `base_doc.package` instead of `base_snapshot.package` (and reads `base_doc.doc_part_name` instead of `base_snapshot.doc_part_name`). Any unserialized in-memory parts added to `base_doc` before calling `compare_best_effort` (for example `base_doc.set_header(...)`) are silently dropped from the fallback output package.
- **D2 (`crates/rdocx/src/comparison.rs:38969-39006`)**: In `sanitize_w_subtree`, when a `<w:numPr>` child holds `<w:ilvl>` alongside a `<w:numId>` missing from `allowed_nums`, `<w:numId>` is skipped while `<w:numPr><w:ilvl .../></w:numPr>` is still written to output, producing an incomplete `w:numPr` without `w:numId`. Lines `38970-38972` also leave dead placeholder bindings (`let sub_start = ...; let _ = sub_start;`).

## Smells

- **S1 (`crates/rdocx-cli/tests/integration.rs:11607-11708`)**: `cli_compare_enforces_admission_limits_on_both_operands` verifies bounded admission limits on `compare`, `revision accept`, `revision reject` and `--unbounded`, but no CLI integration test invokes `rdocx compare --best-effort` end to end and checks `rdocx revision accept`/`reject` parity on a cross-story pair.

## Nitpicks

None.

## Clean aspects

- **Panics**: Checked all slice indexing in `comparison.rs` and `document.rs`. `read_balanced_element_slice` and `BodyStep::CaptureDocTag` use `.get(...)` and `rfind('<')` (ASCII boundary `<`) with no unchecked byte slicing or `.unwrap()` in production paths.
- **Contract**: Default `Document::compare`, `Document::compare_with_options`, and `rdocx compare` preserve strict XML-custody semantics unchanged. `DocumentAdmissionLimits::CLI_DEFAULT` enforces `reject_doctype`, `max_xml_depth`, `max_sections` and `max_attributes_per_element` before DOM parsing across both compare operands and revision commands.
- **OOXML**: Emitted fallback `<w:p>`, `<w:tbl>`, `<w:tblGrid>`, `<w:tr>`, `<w:tc>`, `<w:ins>` and `<w:del>` follow OOXML child order, guarantee non-empty `<w:tc><w:p/>` cells, normalize Strict OOXML inputs to Transitional OOXML, and resolve XML character/entity references via `Event::GeneralRef`.
- **Hygiene**: `git status --short` contains only the 8 planned tracked files. Zero temporary `/tmp/rdocx_*` files or untracked scratch files remain in the worktree. (`/tmp/neurotic_docx_bench` is intentionally retained only until umbrella `F-X413` closes.)
