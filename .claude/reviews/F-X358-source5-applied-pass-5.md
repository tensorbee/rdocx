# F-X358, Source5 affected test constructor repair, pass5

**Reviewed**: Two struct-update bases in one final existing lower Ruby test,2 added and2 removed lines. Different reviewer from the Source5 author. No production re-review or whole-story qualification is claimed.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authenticated evidence

Read Source5 HANDOVER first, complete forward/inverse, actual final test and concrete CT_R constructor, original failed-check context and both stopped author scripts. Authenticated all25 members under manifest9ea8e36524d69ca29b149a68414270c852c11c997d8a197729d964cb54e66817.

Actual work/f-x358-codex remains at11b52ba62cc2a321667e669f3afc8729e813ef3a. Current ruby.rs91158 bytes has SHA0de989c0ac6c43158503f882cb4afd1cd398a1f1e6f8bd132b18c243d1c53ea1. Actual progress21912B673a867134e5101707181d1294e3e6eb0bff35826bf21b9f3011ecf640ed0208 and sole approved1545633B0d9d19e3459ccfd821da856589816e3a9e2fbf206521da4dbb0157988c4dc488 authenticate.

Independently authenticated all7807 current tracked images and filesystem modes, full index membership/modes,355 crate entries,CONFIG29/HLD5. Only ruby.rs differs, preserving7806 other tracked images and354 crate entries. Scoped the inverse to the unique final test and recovered the complete91162-byte beforeimage. Its entire prefix, including every production byte and earlier constructor use, remains exact.

## Examined without findings

The two update bases at `crates/rdocx-oxml/src/ruby.rs:2127` and:2132 now call existing CT_R::new(""). Its actual declaration at `crates/rdocx-oxml/src/text.rs:14440` accepts &str and returns propertiesNone, a text content vector and empty retained raw/position/alternate-drawing vectors. Each struct literal explicitly supplies content, so that content overrides the constructor's temporary empty text vector. The resulting first run contains the exact original Field, and the second contains the exact original Ruby. No empty Text survives in either final content vector, and no retained metadata or run properties are introduced.

The genuine complex Field construction at `crates/rdocx-oxml/src/ruby.rs:2117`, Ruby base ownership, held clone, existing actual model_fields acquisition, normalization and Arc pointer-sharing/text/equality assertions remain unchanged. The shared-state condition at:2145 is not weakened to semantic equality, and no new Default API, cloned ephemeral borrowed model, extra account or input capacity is created. These test-construction expressions execute before the same actual work/model inspection. No allocation or performance result is inferred from their source shape.

The initial author inverse was overly broad because earlier constructors already exist. Both preserved scripts place their rejecting assertions before source/progress writes, as reported. The corrected author scopes its actual inverse to the unique final test. Earlier constructors are untouched. This is a transparent author-preparation correction under Q1961, not a hidden compiler/runtime retry or relaxed test predicate.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Qualification

Source5 remains UNCOMPILED/UNRUN. The prior actual Source4 CHECK101 and constructor diagnostics keep their original epoch. These are source-addressed repairs pending an actual separately granted successor, with no semantic GREEN or LOCAL claim. G1/current-owner/property/lifecycle/REF, evaluator/SEQ/full comparator, HLD/client/API/resource/provider and all integrated final obligations remain open.

Only this report was written during the review. No source/progress/plan/status edit, formatter/compiler/runtime, target/executable access, controller, process probe or held-tree action occurred. Review END and return to Root.
