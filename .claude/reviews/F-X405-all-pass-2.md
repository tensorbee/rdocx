# F-X405, all, pass 2

**Reviewed**: uncommitted working tree diff on `work/f-x405-gemini` against base `e4f613b2a3c1883a9fdc0570d0b89946d8d81afc` after pass-1 remediation, 15 files changed, 2516 insertions, 255 deletions
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None. Pass-1 `S1` is resolved at `crates/rdocx-oxml/src/text.rs:564-587` and `crates/rdocx-oxml/src/document.rs:20963-21018`: `write_body_item_in` derives a local `EmittedBindingSnapshot::from_root_declarations` only when `self.body.root_attributes.is_some()` and installs `_binding_scope` and `_body_scope` only after both `needed > allowance` and `admit_word_model` pass. Pass-1 `S2` is resolved at `crates/rdocx-oxml/src/document.rs:45800-45869`: `fx405_body_capture_census_demand_and_error_priority` now verifies explicit default-namespace undeclaration (`xmlns=""`, 31 bytes), QName-valued `mc:Ignorable` prefix retention with exact census parity, and simultaneous main-body plus nested DrawingML `w:txbxContent` capture demand with `txbx_body.root_attributes == None`.

## Nitpicks

None.

## Not found

- `correctness`: rechecked `EmittedBindingSnapshot::from_root_declarations`, `CT_Document::write_body_item_in` ordering, `CT_Body::root_start`, `merge_root_attributes`, `capture_body_root_attribute_record`, `original_capture_body_root_attributes`, `glossary.rs` `write_contents_marked`, `unsafe_serializer_namespace_prefix`, `MainPartBlocks::assemble_in` / `proved_document_matches`, `apply_readback_replacements`, `BodyItemContext`, `TemplateBodyGapScan`, `package_template_body_fragment`, `package_template_body_source`, `ReplayFacts`, and `field.rs` rich mail-merge propagation. Zero findings.
- `contract`: verified all 15 modified files match `.claude/plans/F-X405-design.md` existing-file inventory and HLD impact list, zero sprint tracker or backlog files modified, and all A1 through A12 / T1 through T12 contracts covered. Zero findings.
- `panics`: rechecked all new slice, indexing, and checked-arithmetic paths across `rdocx-oxml` and `rdocx`. Zero findings.
- `ooxml`: rechecked schema child order, namespace preservation on `Start`/`Empty` main `w:body`, `docPartBody` and `txbxContent` wrapper custody, XML S gap preservation, and verbatim unmodelled retention. Zero findings.
- `tests`: verified `rdocx-oxml` (1554/1554 + 1/1 doctest), `rdocx` lib/integration/regression `fx405_` suites (2 + 1 + 3 passed), clippy on `rdocx-oxml`, `rdocx`, `rdocx-cli`, `rdocx-py` (0 warnings), `wasm32` check on `rdocx-wasm`, `cargo fmt --all --check`, `prose_check.py` (0 violations), `sync_agent_skills.py --check` (26/26), and `hash_harness.py --check` (49/49 entries match). Zero findings.
- `structure`: verified zero new traits, generics, feature flags, modules, source files, or test binaries. Zero findings.
- `hygiene`: verified only `.claude/reviews/F-X405-all-pass-{1,2}.md` are untracked, `.claude/scratch/` is clean, and no test creates uncleaned temporary files. Zero findings.
