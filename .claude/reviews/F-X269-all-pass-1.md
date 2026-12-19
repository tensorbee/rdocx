# F-X269, all aspects, pass 1

**Reviewed**: Working diff at claim Base 460e27cb809676ddc87349291a49b63ed0901c42. The first independent clipping pass reviewed 11 paths. Later discriminators in the same provisional review evaluated the uncommitted f7e6ca74 source and direct runtime observations in the review logs.

**Verdict**: 3 defects, 0 smells, 0 nitpicks.

## Defects

1. The public Gaussian effect lost its shadow when the same group had an explicit clip. SVG declined the shadow under its clip wrapper, while raster passed the ancestor mask to the shadow and clipped the foreground separately. A diagnostic on an overwide clip and a mismatched raster pixel expose this independently of the timeline producer. See provisional `crates/rdocx/src/svg.rs:680` and `crates/oxml-pdf/src/raster.rs:692`. Moving the first clip into a caller wrapper exposed a second case of the same invariant. At fractional clip coverage through the foreground and shadow overlap, both layers were masked separately before raster compositing. The sampled green channel was 173 in raster and 193 in SVG where one final clip predicts 194. Retain the legacy neutral shadow path and apply the Gaussian scene clip once after composition.
2. A completed full entrance wipe kept the evaluator-owned clip on a rotated Gaussian group. Rotation precluded an active expanded union, and the same condition erroneously controlled terminal retirement. The held rotated native frame retains an outside-foreground shadow. The provisional product's dark bounds equalled its foreground bounds. See `crates/rpptx-layout/src/timeline.rs:144` in the provisional diff. A real caller override still needs its clip.
3. The matched shadowed held and removed 1980 ms frames missed the original geometry and similarity limits although the no-shadow frame passed. The direct shape used its original foreground pivot and retained the fixed physical shadow vector during animation. See provisional `crates/rpptx-layout/src/context.rs:3810`. The native offset-sign, beyond-blur and three exact-time controls demonstrate the painted-union pivot. The approved design at 319a6287f records the required bounded repair.

## Smells

None.

## Nitpicks

None.
