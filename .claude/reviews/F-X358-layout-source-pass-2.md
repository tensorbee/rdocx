# F-X358 ordinary layout source/runtime pass 2

Disposition: the Q367 traversal correction and Q369 collector correction support their bounded source and selected runtime claims. Defects: 0. Smells: 0. Nitpicks: 0. Prior pass1 D1 is resolved in this private prototype. This is not whole F358 approval or B1-B4 closure. I authored neither the F358 implementation/tests nor these runtime packets.

## Source assessment

The natural hidden-run branch now visits only actual RunContent::Ruby children before continuing. Each uses the existing measurement route with the containing effective properties. Hidden scalar text, scalar Field and unrelated runs retain suppression. The normal visible dispatch remains the same route. See `.claude/scratch/F-X358-ordinary-hidden-20261120/final-source/crates/rdocx-layout/src/engine.rs:13204` and `:13390`.

The iterative line frame resolves the containing properties but no longer discards all children solely because vanish is true. It suppresses the scalar slice before annotation_scalar_text can request Field projected text, then visits each actual nested Ruby with that containing context. The shared resolver applies actual child character/direct properties last, so direct false can override inherited true. Empty/all-hidden base still stops before annotation-only painting. See `.claude/scratch/F-X358-ordinary-hidden-20261120/final-source/crates/rdocx-layout/src/engine.rs:18364`, `:18371`, `:18379`, `:18341` and `final-source/crates/rdocx-layout/src/style_resolver.rs:593` within the same packet.

The production-only diff has exactly these two traversal sites. No Field cache/raw inspection, lifecycle method, source authority, default completion, signed arithmetic, font metric or metric-containing extent policy is added. The final style_resolver.rs is byte-identical to the reviewed initial version. This preserves the selected boundary in `.claude/plans/F-X358-design.md:687` and the specific Q367 direction at `:698`.

## Collector and discriminator quality

The new collector arm is gated by empty public multilingual text and then asserts empty base text, glyph IDs, advances, all shaping advance/offset/cluster vectors, zero width and source=None through existing public accessors. It changes only the collected glyph observations. It neither removes the actual layout strut nor changes its nonzero font A/D metrics. Nonempty multilingual items and every other unsupported item retain the diagnostic wildcard panic. See `.claude/scratch/F-X358-ordinary-hidden-20261120/final-source/crates/rdocx-layout/src/engine.rs:19048`.

All three new bodies test inherited None and explicit true negatives before direct-false positives. Nested base and nested rt cases retain hidden sibling suppression. The natural-owner fixture also contains an unrelated hidden run and hidden scalar Field. Explicit8/4sizes, source=None and all-hidden/empty-base behavior remain asserted. See the same immutable engine at `:18995`, `:19010` and `:19025`.

The entire fixed engine test module equals observer-v2 byte-for-byte. The original engine suffix beginning with the synthetic numeric tests, and the entire style file, remain unchanged from the original layout packet. Thus the original eight N/D/E/S/style bodies and expected vectors were not repinned. E1 remains advance9 versus metric-containing13, not measured glyph ink. N4 still uses the bundled deterministic manager and source=None. See immutable engine `:19186`, `:19208` and `.claude/scratch/F-X358-ordinary-hidden-20261120/EXISTING8-CUSTODY.json:2`.

## Actual failure and success boundaries

The first two BeforeFix bodies genuinely fail at child vanish=Some(false) after their negative legs, with missing visible child vectors. These are semantic RED. The initial third body instead fails its collector wildcard, and the diagnostic successor identifies the actual empty MultilingualTextSegment at vanish=None before that same panic. Neither is third-case semantic RED. Raw citations are `.claude/scratch/F-X358-ordinary-hidden-20261120/beforefix-body-1.stderr:3`, `beforefix-body-2.stderr:3`, `beforefix-body-3.stderr:3` and `diagnostic-1/body.stderr:2` and `:55` within that packet.

After the narrow observer correction, the BeforeFix production source reaches the third direct-false assertion and genuinely fails with actual[] versus visible-base8/visible-rt4. Its earlier inherited/true cases have therefore completed. This distinct corrected RED is preserved at `.claude/scratch/F-X358-ordinary-hidden-20261120/observer-v2/body.stderr:3`. It is not a relabeling of either earlier collector failure.

All four raw compiler streams end success=true. They retain five existing rdocx-oxml dead_code diagnostics, with no layout engine/style diagnostic or syntax/accessor migration. The final ordinary no-default-features LIB build exits0, and its actual459-test list contains each selected exact name once. All eleven raw fixed bodies report1passed/0failed/0ignored and agree with BODIES.json. See `.claude/scratch/F-X358-ordinary-hidden-20261120/fixed/build.jsonl:106`, `:113`, `fixed/discovery.stdout:138`, `:424`, `fixed/body-1.stdout:5` and `fixed/body-11.stdout:5` within the packet. The retained commands use Rust1.97.1, locked/offline/jobs2, opt1 and stack8388608. No whole binary was executed.

## Authentication and remaining scope

Read CHECKPOINT.md and the full145-member HIDDEN manifest before detailed source assessment. Direct hashes authenticate all145members, the original36layout members and retained premise33/diagnostic17/observer16packets. All5567fixed input records match the live F358 tree. Final engine is29851600e8ac1f82a41c0caea3e1a69a3f9adb66d60824def709e25421bb7188 and style is1f5a2fa753c1c8116f002ab9087e24a346d125c9e679cb8ad4da3260e8029d23. Final/fixed source copies agree. All four saved test executables match their phase artifact hashes and nonfresh Cargo rows. The saved final executable and actual final selected target both hash840496a63e269aa4d88ec57075ea6136628df99c2bd1eef6d059999f980be8fd. Old mutable target paths were not assumed to identify earlier executables.

This assessment uses FINAL-RESULTS.json for final producer/outcomes. Root RESULTS.json retains its initial producer and is not treated as final evidence. B1-B4, complete Native/migration/source/imported/Field lifecycle/default/signed/explicit-positive compatibility, meaningful mutants and final integrated renderer/application/installed/resource/hash/CI/SemVer work remain pending under `.claude/plans/F-X358-design.md:579`. Those acknowledged unperformed obligations are not manufactured findings in this narrow pass.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only source/text/JSON/hash inspection and this exact report write occurred. No compiler, test, candidate or old helper/controller execution, OS/process probe, Git/remote action, source/plan/shared-record edit, F359 private-source access or remediation occurred. Review ends here.
