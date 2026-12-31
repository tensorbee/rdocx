# F-297, picture authoring, pass 3

**Reviewed**: Working diff at `5738bd90f`, digest `dce60309a0c702e1b6ea3e2eb151a43eac826ed8f90e2557e6f34e4974abe7c7`, 29 files, 3142 additions and 285 deletions.
**Verdict**: 1 defect, 0 spec or HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D2, raster truncates the declared blur support at the page size

`crates/oxml-pdf/src/raster.rs:990`, `crates/oxml-pdf/src/raster.rs:1054`, `crates/oxml-pdf/src/raster.rs:1082`, `crates/oxml-pdf/src/raster.rs:1283`, `crates/rdocx/src/svg.rs:687`

The transformed raster path now composes the affine projection and offset before capture. Its capture and blur still use a radius clamped to the destination's largest dimension. For a 32 by 32 page at 72 DPI, place a black rectangle at `x=2..17`, `y=6..26`, project its shadow left by 50 points and request a red shadow with blur radius 48 points. The full mapped alpha at `x=-48..-33` contributes to the visible left edge under the 48-point box kernel. The raster cap changes the radius to 32 and the capture starts at `x=-32`, discarding all that alpha. PDF retains the declared radius in its padded resource, and SVG expands the filter and takes the declared blur. This is a source-traced viewport discriminator. The reported backend tests use zero blur or a radius below the page cap and do not exercise it.

The implementation already limits capture sampling by pixel count at `crates/oxml-pdf/src/raster.rs:1085`. Keep that or an equivalent bound on raster work while preserving the effect's physical support. Retain the projected-off-page, originally-off-page, below-cap blur and basic shadow controls beside the new discriminator.

## Verified remediation and pending evidence

- The Pass 2 zero-blur example and the originally-off-page source now map directly through final shadow coordinates. The two controls compare a visible raster sample to the PDF soft mask at the same point. `crates/oxml-pdf/src/raster.rs:985`, `crates/oxml-pdf/src/raster.rs:3948`.
- When the requested blur fits the current page cap, the halo captures outside alpha before compositing and the control distinguishes an affected edge pixel from a point beyond the kernel. `crates/oxml-pdf/src/raster.rs:1080`, `crates/oxml-pdf/src/raster.rs:4001`.
- The basic outer shadow still reads the same rendered foreground alpha, retains its blur calculation and draws its offset with the inherited mask. The Gaussian rectangle branch retains its existing independent renderer. SVG moves the referenced foreground into final shadow coordinates before the filter applies its enlarged region. `crates/oxml-pdf/src/raster.rs:959`, `crates/oxml-pdf/src/raster.rs:995`, `crates/rdocx/src/svg.rs:685`.
- The worker reported five focused backend controls and scoped lint passed at the reviewed identity. Native SVG and WASM runtime results were still in flight. Final Word geometry, deterministic hashes and installed packaging remain separate. No prior finding besides D2 reopened.

## Escalation

D2 has survived two repair passes on the shared clip-after-map invariant. Send the existing finding, exact frozen diff and wide-blur discriminator to the designer or a more capable independent reviewer before another patch. The prior zero-blur and below-cap controls remain applicable. Review changes are confined to this record.
