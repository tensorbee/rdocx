# F-X357 Native cache-miss retry fixture, pass 1

**Reviewed:** Source-only evidence for an admitted styles model whose existing conservative full writer refuses. Read immutable shared-source3 HANDOVER first. All 13 members authenticated under manifest `91ef99be63a1828a7b04949bf497136272cbf3f7d3aa3e2d237006e0836409c0`. Styles fixed image is `2265a789c7ed8445e1005fa15c8e81da588784629172fe31f9ebafc753b44598`.

The source-build pins independently match the canonical immutable full-field audit freeze for PPr `a5a8e6a76959076b3620623d992c8d78238e7f8c51e0fdcb721c7d61fdcc19ce`, numbering `24d3c475fc18c01275589585cb4372a15bf039e5fbbb91c2bf3d88e662932b6d`, text `558c79bbf65cfecd54078bdc00c4ded850126a9eece325d6ce47264c28c3fb51`, and Native `81c756ce80102b7ee71eee37cf558e69f93f7bdc3cacd55508fa09599ebbedd9`. Citations to those four files below refer to `.claude/scratch/F-X357-fullfield-audit-freeze-20261128`.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. A concrete existing refusal recipe is supported by source. No execution or new retry qualification is claimed.

## Existing admitted-reader and refused-writer seam

The existing `a_foreign_w_binding_on_num_pr_fails_closed` test in `crates/rdocx-oxml/src/paragraph_properties.rs:4869` supplies a namespace-qualified Word alias for numPr and numId while locally binding w to a foreign URI. It uses the existing parser and then requires the ordinary writer to fail with the specific shadow message at line 4876. This is an existing concrete semantic-owner recipe, rather than a fabricated Unserializable cache flag.

A bounded full-styles candidate embeds that same owner:

```xml
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Normal">
    <w:pPr>
      <q:numPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:producer">
        <q:numId q:val="7"/>
      </q:numPr>
    </w:pPr>
  </w:style>
</w:styles>
```

The Word alias makes the numPr and numId genuinely typed. PPr's existing namespace-aware branch recognizes the actual Word numPr at `paragraph_properties.rs:1143` and calls `parse_num_pr`. That parser preserves its actual root attributes at line 1763 and decodes the qualified numId into the current numeric field at line 1806. `preserved_num_pr_root_attributes` at line 624 removes only a local w declaration equal to Word, retaining the foreign w declaration at line 654. Existing consumer-scope closure preserves retained local declarations rather than deleting this contradiction.

The conservative Publication writer then explicitly rejects retained `xmlns:w` with a non-Word value outside a Source/scoped-paragraph context (`paragraph_properties.rs:2295`). Its exact error is `w:numPr shadows the Word namespace` at line 2301. `text.rs:773` confines scoped property names to a real Publication paragraph frame. The actual Style scope is not such a paragraph frame.

The full Style writer cannot evade this error merely because its parsed property equals its retained snapshot. Shared-source3 `styles.rs.fixed:4802` generates the current PPr through the existing Publication writer before calling `style_property_bytes` at line 4838. The ordinary fragment branch similarly calls the real PPr writer at line 4815. The refusal therefore precedes unchanged raw-property copying. No B1 planner failure or new namespace validation is needed to make the candidate unsavable.

This is a source-backed candidate using an already-existing lower parser/writer test. Its complete CT_Styles admission and Native retry have not been run here and must be asserted in the actual test. The recommendation does not authorize weakening fixed-w refusal or any namespace/Source policy.

## Exact cache-miss qualification required

Native `crates/rdocx/src/document.rs:34129` parses the actual package styles bytes on cache miss. It performs the first real full-writer attempt at line 34136 and records its genuine failure as Unserializable. The second attempt at line 34151 is reached only if the current styles model equals that newly parsed model, because an unequal model takes the changed-style return at line 34141.

The fixture should therefore prove actual public `CT_Styles::from_xml` success, current num_id and retained foreign-w facts, and the real conservative `full_publication_plan` error before invoking this route. Establish a genuine package-byte identity cache miss and current-model equality from those actual parsed bytes. Do not seed only `StylesSerializationProof::Unserializable`, use a synthetic source_xml mismatch or substitute a different model that returns through the changed-style branch. Existing `issue437_failed_styles_proof_retries_writer_without_publishing` at `document.rs:66794` is the separate cache-hit synthetic control and is not evidence for this cache-miss path.

Use the existing work observation to require one source parse and two actual writer attempts for the isolated cache-miss call. Assert the actual second writer error and unchanged package bytes/cache publication state. If exercising an enclosing full flush rather than the direct existing consumer, qualify its real graph and stage premises so an unrelated earlier error does not substitute for the intended retry. None of these observations may be inferred from the source recipe alone.

No parser, hook, private proof-state seed, Source work, framework or new API is required. No test or product code was authored. No Cargo, product, target, executable, process or UI operation occurred. Only this report was written.

END. Review-only lease released.
