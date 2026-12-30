# F-301, Word SmartArt authoring, pass 1

**Reviewed**: Working binary diff against standalone extraction `68d340f9d871b6b0d5f8640ad1ea1f74680fb918`, SHA-256 `3e78d808536d362b81370c38aa1c05fe985713bfd7d0dd1cde5e32a781919ce3`. The original claim base is `06b45f9678ede6f784b02264b305f905575ef9ad`. 19 tracked files, 2,514 additions and 82 deletions.
**Verdict**: FAIL. 3 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D1, case-equivalent relationship targets bypass shared diagram isolation

`crates/rdocx/src/document.rs:72892`, `crates/rdocx/src/document.rs:72973`, `crates/rdocx/src/document.rs:72992`, `crates/rdocx/src/document.rs:73000`, `crates/oxml-opc/src/package.rs:1199`, `crates/oxml-opc/src/package.rs:2077`

The edit guard compares resolved relationship targets by string equality, while the OPC reader resolves case-equivalent names to the same physical part. Two authored body diagrams with distinct data relationship IDs were reopened after the second relationship was redirected to a case-equivalent spelling of the first data part. Both inventories report the same data. On the exact installed wheel, editing the first occurrence successfully changes both occurrences. Their distinct relationship IDs also bypass the later same-ID check. Count shared data and drawing targets using canonical OPC part identity. A positive control should still edit an exclusive diagram, and the shared-alias case must preserve the unselected occurrence and its bytes.

### D2, a retained opaque extension can hide the qualified diagram cache from rendering

`crates/rdocx/src/document.rs:3742`, `crates/rdocx/src/document.rs:87559`, `crates/rdocx-oxml/src/drawing.rs:1702`, `crates/oxml-drawing/src/diagram.rs:1813`

The template qualifies the single schema-owned cache locator. The renderer instead consumes the first `dsp:dataModelExt` anywhere in the data part. An otherwise admitted source with an opaque vendor child wrapping a same-namespace `dataModelExt` before the real extension copies and reopens with the expected node inventory but renders no diagram on the exact installed wheel. The unchanged qualified source produces both diagram labels in the PDF text. Use the same qualified role and direct path for authoring and projection, while preserving the opaque bytes. Extend the opaque-extension control to distinguish visible cache rendering from package and inventory success.

### D3, superseded implementation fragments remain in local scratch

`/private/tmp/rdocx-s100-f301-evidence/word-diagram-api.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-model.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-template.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-python.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-python-values.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-wasm.rs:1`, `/private/tmp/rdocx-s100-f301-evidence/word-diagram-wasm-values.rs:1`

These one-shot implementation fragments duplicate the integrated working source. No active replay script, log or feature progress record references them. Remove them during remediation. The native probes, exact package builds, fixtures and independent receipts serve current verification.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The insertion route stages all five role relationships and corresponding parts in the physical Word story, then reopens before publishing. Data-model and cached text edits preserve the unaffected roles and node mapping in the supported controls. The checked template rejects incomplete, mismatched or unsupported roles. Foreign occurrences, changed occurrences, unknown nodes and no-op edits have discriminating native or binding checks.
- Direct drawing detection distinguishes nested diagram content from its outer textbox. The native placement regression exercises body, table, header, footer, both note streams, rejected comment insertion, and one logical occurrence across the retained text-box branches. Header cache rendering is exercised with a colliding body chart ID. Existing chart authoring and checked note measurement controls remain green.
- The exact native batch passed 16 cases, comprising five Word diagram cases and eleven chart controls. The qualified Strict and Transitional diagram parser control, scoped Clippy, nine-case Node WASM suite, installed Python contract case and installed npm alternate-template edit passed. The binding declarations expose owned templates, checked occurrences and the intended factory paths.
- The standalone PowerPoint extraction was reviewed separately. Exact Word and browser replay and final integrated verification remain separate gates. Only this review record was written.
