# F-X405, all, pass 1

**Reviewed**: uncommitted working tree diff on `work/f-x405-gemini` against base `e4f613b2a3c1883a9fdc0570d0b89946d8d81afc`, 15 files changed, 2420 insertions, 256 deletions
**Verdict**: 0 defects, 2 smells, 0 nitpicks

## Defects

None.

## Smells

### S1, `CT_Document::write_body_item_in` installs thread-local root binding scope before admission envelope check
`crates/rdocx-oxml/src/document.rs:20963`

`write_body_item_in` calls `self.root_binding_scope()?` before computing `needed > allowance` at `crates/rdocx-oxml/src/document.rs:20998` and `admit_word_model` at `crates/rdocx-oxml/src/document.rs:21003`, even when `self.body.root_attributes` is `None`. That performs an owned frame allocation and mutates thread-local `EMITTED_BINDINGS` ahead of the preallocation envelope guard described at `crates/rdocx-oxml/src/document.rs:20932-20935`. Derive the temporary parent snapshot locally only when `self.body.root_attributes.is_some()` (without mutating thread-local state), and keep installing `_binding_scope` and `_body_scope` after both `needed > allowance` and `admit_word_model` pass.

### S2, lower body census test omits combined main-body plus `txbxContent`, `xmlns=""` undeclaration, and `mc:Ignorable` QName-valued controls
`crates/rdocx-oxml/src/document.rs:45759`

`fx405_body_capture_census_demand_and_error_priority` verifies bare, local-prefix, default-namespace, escaped qualified, unqualified and foreign-body byte demands plus Q492 `w:document` versus `w:body` error priority, but does not directly exercise three inherited T6/T10 combinations: explicit default-namespace undeclaration (`<w:body xmlns="">`, 31 bytes) parity between `plan_original_capture_records` and `CT_Document::from_xml`, QName-valued `mc:Ignorable` prefix retention on `w:body`, and simultaneous main-body plus nested DrawingML `w:txbxContent` capture demand confirming `txbxContent` does not duplicate main-body demand.

## Nitpicks

None.

## Not found

- `correctness`: checked `CT_Body::root_start`, `merge_root_attributes` contextual omission policy, `capture_body_root_attribute_record`, `original_capture_body_root_attributes`, `CT_Document` `Start`/`Empty` capture, `glossary.rs` `write_contents_marked`, `unsafe_serializer_namespace_prefix`, `MainPartBlocks::assemble_in` / `proved_document_matches`, `apply_readback_replacements`, `BodyItemContext`, `TemplateBodyGapScan`, `package_template_body_fragment`, `package_template_body_source`, `ReplayFacts::{after_splice, after_opening}`, and `field.rs` rich mail-merge propagation. No defects found.
- `contract`: checked all 15 modified files against `.claude/plans/F-X405-design.md` existing-file inventory, HLD impact list (all 5 files updated, zero tracker files touched), and A1 through A12 / T1 through T12 contracts. No defects found.
- `panics`: checked `standalone_body_item_span`, `body_start_tag`, `package_body_fragment_items` / `package_body_source_items` cursor guards, `package_template_body_fragment` slice bounds, `ReplayFacts` checked arithmetic, and `original_capture_body_root_attributes` checked arithmetic. No panics on untrusted input found.
- `ooxml`: checked schema child order (`w:body` children before final `w:sectPr`), namespace preservation on `Start`/`Empty` main `w:body`, `docPartBody` and `txbxContent` wrapper separation, XML S lexical gap preservation, and verbatim unmodelled retention. No defects found.
- `structure`: checked `AGENTS.md` structural rules. Zero new traits, generics, feature flags, files, or test binaries introduced. Every new private struct directly implements a selected design-plan carrier. No findings.
- `hygiene`: checked `git ls-files --others --exclude-standard`, `.claude/scratch/`, and all new tests in the diff for temporary file creation. Zero leftover ad hoc artifacts or uncleaned temp files found.
