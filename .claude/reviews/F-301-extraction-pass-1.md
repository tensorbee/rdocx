# F-301, SmartArt model extraction, pass 1

**Reviewed**: Working binary diff from `06b45f9678ede6f784b02264b305f905575ef9ad`, SHA-256 `5bb535107d2daadcf97fcc7620f1abde4c22eb4d0285e6a0823effd694e40c06`. Five tracked source files, 2,078 additions and 2,008 deletions. This pass covers the standalone model and namespace extraction and PowerPoint compatibility for A4.
**Verdict**: PASS. 0 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

None.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- Compared the extracted models against the claim base. Their bodies match after accounting for imports, the shared root reader's name and visibility, and formatting. The original PowerPoint module still exports the models and values under their old names. The format-facing relationship payload and its inherited-scope parser and exact remapper remain in PowerPoint. The data model retains its own drawing-extension remapping. `crates/oxml-drawing/src/diagram.rs:333`, `crates/oxml-drawing/src/diagram.rs:868`, `crates/rpptx-oxml/src/diagram.rs:13`, `crates/rpptx-oxml/src/diagram.rs:40`
- The shared scope retains the last declaration, explicit empty default namespace, prefix order, unqualified attribute behavior and normalized attribute values. PowerPoint keeps its writer-specific prefix conflict checks. Exact namespace comparisons at the existing diagram root and relationship attribute entry points retain the prior Strict and Transitional admission boundary. DrawingML has no new dependency on a format crate. `crates/oxml-drawing/src/namespace.rs:12`, `crates/oxml-drawing/src/diagram.rs:896`, `crates/rpptx-oxml/src/namespace.rs:45`, `crates/rpptx-oxml/src/diagram.rs:102`
- All thirteen scoped SmartArt checks passed, including corpus byte preservation, alias and schema order, and opaque prefix shadowing. The exact duplicated-diagram relationship graph regression passed. Scoped Clippy passed and the deterministic hash harness matched all 49 entries. `crates/rpptx-oxml/tests/integration.rs:138`, `crates/rpptx-oxml/tests/integration.rs:510`, `crates/rpptx/tests/integration.rs:6173`
- The completed one-shot claim helper is absent at review close. Retained logs and the frozen diff serve current verification. This standalone change does not qualify Word authoring, editing, rendering, or bindings. Those feature gates remain in the approved plan. Only this review record was written. `.claude/plans/F-301-design.md:208`
