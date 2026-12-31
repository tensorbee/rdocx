# F-301 SmartArt SemVer remediation microscope pass 1

**Reviewed** the four-file candidate in `/private/tmp/rdocx-s100-f301-semver-remediation` against `ec0bd0f87063990f48f33a77291b72977a1398f4`. The tracked binary diff SHA-256 was `f6c2ad320a10409c8741aba272ccba43e9ec1b33a8d2ea52d3a4c5f2fd4c0b6d`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 1 smell, and 0 nitpicks.

## Smells

### S1. The macro expands an internal reader as a public PowerPoint item

`crates/oxml-drawing/src/diagram.rs:873`, `crates/rpptx-oxml/src/diagram.rs:5`, and `crates/rpptx-oxml/src/diagram.rs:31`

The shared definition emits a public, doc-hidden `read_part_root_and_children` in both crates. The prior implementation needed cross-crate access from the PowerPoint facade, but the call now shares the same module as the generated reader. Neither published PowerPoint baseline exposed this helper. Documentation hiding leaves it callable downstream despite the lack of a public contract. Make the reader private in its owning modules. The cross-crate macro itself still needs a hidden public export for PowerPoint to instantiate the schema.

## Other paths examined

- Compared the macro body with the previous shared schema, ignoring indentation and resolving the three hygienic imports back to their original DrawingML paths. The rest of the schema code matches. The combined generated type and constant inventory matches both published PowerPoint baselines. Point and connection variants, data and raw preservation, and the existing layout, style, color and cached drawing parts retain the same implementations. PowerPoint's relationship parser remains at its original path and still owns exact remapping. `crates/oxml-drawing/src/diagram.rs:8`, `crates/oxml-drawing/src/diagram.rs:20`, and `crates/rpptx-oxml/src/diagram.rs:7`
- The owning crate expands the same source into the existing named PowerPoint module. Word keeps its shared DrawingML path. I independently ran the retained released-path consumer, which checked the PowerPoint nominal type path, enum variant imports, public value construction and exact schema round trip. All four retained cargo-semver-checks runs for released 0.17.0 and 0.17.1, with default and all features, passed. The PowerPoint schema and duplicated part graph tests and the seven Word diagram tests passed. `crates/rpptx-oxml/src/diagram.rs:5`, `/private/tmp/rdocx-s100-f301-semver-evidence/released-diagram-client.rs:1`, and `/private/tmp/rdocx-s100-f301-semver-evidence/rdocx-word-diagram.log`
- The macro lives in normal crate source and uses existing dependencies in each expansion. Published package verification must use the updated `oxml-drawing` dependency, which supplies the shared schema and macro. This pass observed the workspace build and compatibility runs. Staged release package verification is separate. The approved plan and HLD describe separate nominal types with one shared schema and do not promise assignment across crates. `Cargo.toml:57`, `crates/rpptx-oxml/Cargo.toml:20`, `.claude/plans/F-301-design.md:19`, and `docs/hld/05-drawingml-model.md:586`
