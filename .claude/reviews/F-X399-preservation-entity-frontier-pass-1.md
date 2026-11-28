# F-X399 preservation entity frontier, pass 1

Defects: 1 continuing test-oracle defect under Q1297. Smells: 0. Nitpicks: 0. No distinct shipping defect is established.

## Actual source and reached observation

Worker paths below are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex`. Read actual `F-X399-oracle1-lower-2-body.stderr`, progress and the preservation test, with the approved plan through Q1297/Q1298. Compiled PPr is `593d52826de7f7844ffc57fe6bd7d84a5f453f68832bbd1340896c65d411561f`, artifact `ea43547107eed814ffc91a9a5f1b5e21a9a25881df01f5a16d89866f6fd3c253`. Current PPr `6058baf58a66164362a208839cecbbfbec867cce08faa0581d571c991d1c79b1` has only the separately authorized, unexecuted matrix-reporting-string change. This pass does not call the current file a newly executed artifact.

Actual stderr lines2 through3 record body exit101 at worker `crates/rdocx-oxml/src/paragraph_properties.rs:4646`, imported epoch. The full ordinary XML is saved in stderr, unlike the earlier matrix frontiers. It contains canonical root xmlns:r with the literal relationships URI, first/h1 and even/f1 reference children with r:id, exact opaque `raw&#x20;value`, the independently expected closed revision and x:flag="a&amp;b". It does not contain the input namespace declaration's `relation&#115;hips` spelling.

The failure is after imported header/footer count1/1 and exact h1/f1 assertions at PPr4637 through4640, ordinary document publication at4641, exact opaque literal at4643, independently closed exact revision at4644 and a&amp;b at4645. Those observations are earned. The failing assertion alone must not erase them or qualify the unvisited tail.

## D1: a generated namespace declaration is tested as protected lexical payload

The encoded relationship declaration is explicit in the input at worker PPr4618. The output predicate at line4646 globally requires that same lexical entity spelling anywhere in the ordinary generated document. That requirement does not match the selected publication contract.

Existing `crates/rdocx-oxml/src/numbering.rs:1871` decodes and normalizes namespace declaration values when building actual local bindings. Its value operation at line1888 resolves the numeric character reference before namespace use. The new PPr transport preserves that actual URI authority, not the original declaration token as an opaque source child. The header/footer writer selects canonical relationship r for ordinary publication at `crates/rdocx-oxml/src/document.rs:12824` and writes modeled r:id values at lines12844 and12878. The normal document root emits the canonical full URI at `document.rs:15829` through15830.

Root attribute preservation also explicitly distinguishes declarations from payload. `crates/rdocx-oxml/src/text.rs:1062` through1067 does not retain a namespace declaration merely for its own sake. It retains real attribute facts and redeclares dependencies as needed. Opaque source payload, exact revision transport and a protected entity inside an actual raw attribute remain separate obligations, and their preceding literal assertions must stay.

Thus the observed output is consistent with the existing ordinary namespace writer. The absence of the original declaration's quote/entity spelling is not evidence of lost relationship meaning, a missing reference or generic namespace stripping. The raw output actually has the correct canonical relationship declaration and modeled children. This is a continuation of Q1297's distinction between required namespace closure/publication and protected original payload, not a new product defect or permission to normalize arbitrary raw XML.

## Narrow correction and remaining evidence

Preserve the original encoded declaration input unchanged. State the expected decoded relationship URI independently as the fixed relationships URI, and assert the actual published headerReference/footerReference are qualified Word elements whose id attributes resolve to that exact URI with h1/f1 and first/even. Keep the independently specified imported and reopened typed vectors. Do not derive the expected URI from the same output or accept a global URI substring as proof of the references' namespace. The document root normally contains that substring even when a child id uses the wrong namespace.

The input's literal encoded spelling plus the real imported h1/f1 success remains the entity-decoding discriminator. Retain the exact raw opaque subtree, exact independently closed revision and a&amp;b custody checks. Do not strip declarations, compare all XML through general equivalence, change reader/writer policy, or remove the namespace-sensitive input. Only the incorrect global lexical-declaration output expectation needs replacement.

Actual reopen at PPr4647, the entire second ordinary_reopen epoch and all three error schedules at PPr4649 through4677 remain unvisited. The final preservation marker is unprinted. Separately, `F-X399-oracle1-independent-styles-result.json:1` records catalogue0/body0 for the unchanged compiled styles source. Its raw body has a complete generated-section marker and one passed footer. That independent styles result neither fixes this preservation failure nor completes the F400-blocked matrix.

No full source microscope, scoped result, integration or final acceptance is inferred. Only this assigned report was written. No source/test edit, parser, compiler, target, executable, rerun, held-tree or stopped-work operation occurred.

END. Review lease released.
