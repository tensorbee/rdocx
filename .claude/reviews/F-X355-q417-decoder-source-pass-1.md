# F355 Q417 decoder source review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: the bounded warning remediation preserves observer behavior and is ready for a separate source/application decision. No warning-free build, successful Before qualification or Q418/Q419 resolution is established. Root authored this correction, not this reviewer.

## Authentication and exact scope

Read HANDOVER first, DECODER-CORRESPONDENCE, PROOF, complete snapshots/diffs, ADDITION and inventories. The requested report was absent and Git-untracked. Manifest `f482dbc4836025acefe029cf86ceebfee55f4069ed6fb03f866fab2ab5f65a0e` authenticates all eleven members. All six pinned authority/source/evidence files match hash/length.

The beforeimage is exactly the reviewed39c42290 source. The complete candidate is `17d364c6931e85885a041f3a2d3e0049077010f8799f4fe23ba4d54de995021a`. Independently reconstructed it by making the four substitutions in the original addition and replacing only that addition. Both complete forward/inverse diffs match the transformations. Removing the new whole addition recovers complete c472 production and old tests. Assertions, literals, selectors, QName predicates, visit order and guards remain byte-exact.

The 5567 before inventory matches actual private source hashes, lengths and executable modes. Candidate membership/modes remain unchanged, with only Native document.rs hash/length changed. The live source still authenticates as39, so this is an uninstalled candidate, not a new compiled epoch (`.claude/scratch/F-X355-q417-decoder-source-prep-20261121/PROOF.json:3`, `HANDOVER.md:3`).

## Decoder correspondence

The four sites replace only decode_and_unescape_value(reader.decoder()) with decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, reader.decoder()). Return handling, owned conversion, early predicates and surrounding assertions do not change (`.claude/scratch/F-X355-q417-decoder-source-prep-20261121/forward.diff:3`, `:12`, `:21`, `:30`). The modern signature and enum path exist, and the canonical Native source already uses that API (`crates/rdocx/src/document.rs:739`).

The locked quick-xml0.41.0 implementation supplies direct correspondence: the deprecated method delegates to decoded_and_normalized_value_with using Implicit1_0, the same decoder, depth1 and resolve_predefined_entity. The selected modern method delegates with those same operands (`/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/events/attributes.rs:205`, `:342`). Thus this source change does not newly introduce a normalization policy at these sites under the actual locked dependency.

The finite fixture observations are additionally unchanged: qualified paraId values, VML/outer namespace URIs and producer flag contain no whitespace/reference/version-sensitive variation. The opaque x:flag entity-bearing attribute is outside these selected decoding branches (`.claude/scratch/F-X355-q417-decoder-source-prep-20261121/DECODER-CORRESPONDENCE.md:3`). No unrelated attribute parser, product API, emission/work/source role or allowance changes.

Q417's original four warnings and all actual failed bodies remain preserved. Q418's changed-save refusal and Q419's blanket parent-binding premise remain untouched. The source removes the deprecated calls without adding suppression, but absence of warnings still requires a later actual compiler result. There is no R, Fixed/deletion expectation or semantic RED in this correction. No source application, compiler, test or remediation occurred in this review.
