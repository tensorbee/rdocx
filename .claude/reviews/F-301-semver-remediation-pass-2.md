# F-301 SmartArt SemVer remediation microscope pass 2

**Reviewed** the localized successor in `/private/tmp/rdocx-s100-f301-semver-remediation` against `ec0bd0f87063990f48f33a77291b72977a1398f4`. The tracked binary diff SHA-256 at entry and exit was `75d78d6f408ef64a8528fb8929f7c2efb277aa8a4507a03a04ec1c443a5fa742`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this scoped pass.

## Pass 1 finding

S1 is closed. The common reader is private in both expansions. Its consumers are in their respective diagram modules, including the PowerPoint relationship parser. No caller needs the former hidden public function. The PowerPoint module documentation now describes its schema types and relationship payloads. The hidden exported macro remains necessary for that crate to instantiate its nominal definitions. `crates/oxml-drawing/src/diagram.rs:6`, `crates/oxml-drawing/src/diagram.rs:873`, and `crates/rpptx-oxml/src/diagram.rs:1`

I compared the successor's complete macro body against the prior shared schema, accounting for indentation, the hygienic imports, and the now-private reader. The remaining source matches. The released PowerPoint type names and the approved separate Word type identity are unchanged by this refinement. The physical relationship parser still invokes the shared schema reader without an additional wrapper or dependency. `crates/rpptx-oxml/src/diagram.rs:25` and `docs/hld/05-drawingml-model.md:586`

## Verification scope

The four exact successor compatibility logs pass for released PowerPoint schema 0.17.0 and 0.17.1, under default and all features. All 13 focused PowerPoint schema cases passed on the exact successor. The preceding scoped Word cases verified the same schema body. The staged archive and package verification remains separate. `/private/tmp/rdocx-s100-f301-semver-evidence/mac-final-0.17.0-default.log`, `/private/tmp/rdocx-s100-f301-semver-evidence/mac-final-0.17.0-all.log`, `/private/tmp/rdocx-s100-f301-semver-evidence/mac-final-0.17.1-default.log`, and `/private/tmp/rdocx-s100-f301-semver-evidence/mac-final-0.17.1-all.log`
