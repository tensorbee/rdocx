# S100 oxml-layout SemVer remediation microscope pass 1

**Reviewed** the one-file working diff with nine insertions and nine deletions against `ec0bd0f87063990f48f33a77291b72977a1398f4`. The tracked binary diff SHA-256 at review entry and exit was `df9c0573131a2a64eb46422fda2d82e4ee43997d7c1a32f3371be455bf2f713e`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this scoped remediation.

## Released declaration and current change

I compared the locally cached published `oxml-layout` 0.17.1 source with the source at `v0.19.0` commit `635416f96b113d14b5f1bfe1c49acc247d3f4137`. Both declare `LinearOpacityMask`, then `OuterShadow`, then `GaussianRectShadow`. The candidate retains that order and appends the new `TransformedOuterShadow`. The enum remains non-exhaustive, and every variant retains its exact payload fields and types from the previous sprint candidate. `crates/oxml-layout/src/output.rs:440`

## Rendering and verification

Raster and PDF shadow preparation select the named variants while iterating the effects vector. SVG recognizes the transformed variant by name and PowerPoint recognizes the Gaussian variant by name. The variant reorder leaves those branches and vector ordering intact. I found no consumer that indexes or serializes `Effect` by variant ordinal. `crates/oxml-layout/src/output.rs:594`, `crates/oxml-pdf/src/raster.rs:958`, `crates/oxml-pdf/src/raster.rs:1235`, `crates/oxml-pdf/src/conformance.rs:208`, `crates/rdocx/src/svg.rs:670`, and `crates/rpptx-render/src/lib.rs:883`

The focused library test log reports a passing run with one ignored test. This record reviews the source correction. The independent compatibility verification output and final sprint gates remain separate. `target/s100-final-gates/semver-local-compatibility/oxml-layout-lib.log:245`
