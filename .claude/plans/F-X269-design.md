# F-X269, Qualify PowerPoint shadow falloff and wipe paint domains

**Status**: completed
**Sprint**: S98
**Size**: L
**Depends on**: F-X267

## Problem

F-X267 qualified a soft wipe on plain paint. The historical shadowed source exposed a native static shadow mismatch and a wipe-domain mismatch. Its one-literal hold/remove comparison also changes the visibility of later opacity. Current `rpptx-layout/src/timeline.rs` projects a linear wipe and `rpptx-render/src/lib.rs` lowers the projected mask against shape bounds alongside existing shadow effects.

## Spec reference

- HLD08, deterministic animation, raster outer shadows and SVG effects.
- HLD12, independent native animation evidence and deterministic measurements.
- HLD14, F-X269 and the F-X267 retained threshold and timing controls.
- F-X267 design, Root-assessed native remediation after Q26 and Q26 source-specific native halo acceptance amendment.

## Approach

Recover the original shadowed source, the original native static PDF and exact animation frames with their manifests. The cited supplemental and wipe-factor directories are absent at their historical locations. The held source hash `53d7fdc382b3bd0650a7279626800b1d8f64205083c7772dfd1d4befffabca9c` and remove source hash `35bbcdb88f1d469fd0f5d7dc4e3df793316487928e78c4892ac8c7dea9a362e5` are retained in F-X267. Authenticate both inputs and record the PowerPoint build on recapture. Local PowerPoint reports 16.115.3 build 26112915. Historical comparisons used 16.114.1.

The S98 observations below establish separate static, active-wipe and held-entrance behavior from matched fresh native inputs. Keep the original source/output identities as historical records and the existing thresholds in the final gate.

### Approved S98 bounded implementation

**Static rectangle shadow.** PowerPoint's embedded mask gives exact radius padding and a Gaussian edge response with sigma equal to one third of authored blur radius at 6 and 12 pt. The zero-radius control is crisp. The 20-degree `rotWithShape` pair moves the shadow by (-2.88, +1.92) pt when the authored 10 pt offset rotates from 45 to 65 degrees. The corresponding unrounded displacement is (-2.845, +1.992) pt. At 300 PPI the rotated Gaussian rectangle predicts the sampled native alpha within one count. For a qualified direct opaque rectangle, convert distance and radius from EMU by 12,700 and direction from 60,000ths degree. Preserve the rectangle and shadow alpha. Use the DrawingML default true for omitted `rotWithShape`, and keep a false offset in slide axes. [DrawingML outer-shadow schema](https://schemas.liquid-technologies.com/OfficeOpenXML/2006/outershdw.html)

Proposed additive variant on existing non-exhaustive `oxml_layout::Effect`: `GaussianRectShadow { bounds: Rect, dx: f64, dy: f64, blur: f64, color: Color, rotate_with_shape: bool }`. Here `bounds` is a child-local opaque rectangle, `dx/dy` are authored distances in points, and `blur` is the supported radius in points. Existing `OuterShadow` remains the representation for Word, existing callers, nonrectangular, stroked, image and text-bearing objects and other unsupported source modes. The PowerPoint resolver opts in only for finite direct single rectangles with solid opaque paint, no other visible silhouette or shadow scale/skew and an orthonormal or uniform placement. The renderer uses the actual post-timeline rectangle and compensates fixed slide-axis offsets against its qualifying rotation. No new `ResolvedShape` or `GroupElement` fields.

Calculate the Gaussian rectangle in raster by integrating the Gaussian over the two source intervals at each pixel centre. Crop the shadow to the physical transformed silhouette's axis-aligned bounds expanded by the physical radius. Inverse-map each destination coordinate for the separable CDF evaluation. Use checked page-clipped integer bounds and finite arithmetic, with no radius-sized per-pixel convolution or image-wide addition to the existing scratch. Preserve crisp zero-radius rectangle coverage with the resolved offset. In SVG, use the same sigma and vector with a shadow-only support clip equivalent to the physical bounds before merging foreground. Verify rotated SVG support by rendering the emitted SVG with the existing interpreter. Apply color/alpha once and retain caller clipping. Extend effect color conformance and keep the existing unsupported PDF group-effect diagnostic. The old neutral raster and SVG effect retain their algorithm and output.

The first rotated SVG comparison showed that the installed resvg switches its Gaussian filter approximation at sigma 2 and differs by 15 grayscale counts from the analytical raster sample. For this new effect use the same rectangular Gaussian interval coverage through two orthogonal child-local alpha-mask profiles. Use bounded gradient stops at deterministic normalized positions across the feathered edges, sufficient for the existing numerical discriminator. Multiply the two profiles through nested masks, intersect the physical support for the shadow alone and keep foreground, caller clip and outer wipe order. Keep zero-radius coverage crisp, and share the analytical coverage policy between consumers. The existing SVG neutral-shadow filter remains unchanged. Re-run the actual SVG rasterizer comparison at the retained tolerance.

**Active wipe.** At the same encoded time, the native half-alpha crossing is x531 without shadow, x553 with positive x shadow, x524 with negative x shadow and x508 with the beyond-blur negative offset. The beyond-blur case distinguishes the bounding union from using the shadow box alone. The opposite reveal starts at the other union edge and crosses x340 against a prediction of x339.17. Draw the existing linear ramp over the bounding union of the foreground rectangle and the translated rectangle inflated by the authored radius. Keep the existing progress curve and stops. The direct-leaf rendering path projects evaluator mask points and its bounds into this child-local paint domain. Apply the mask after composing shadow and foreground. Preserve custom/public clips, disabled masks, transformed cases outside the scope and the existing group/PDF fallback. A terminal fully revealed entrance that still carries its own matching authored full clip must preserve the qualifying shadow, while a caller clip continues to clip.

**Held entrance.** A terminal `fill=hold` entrance wipe retains precedence over the same target's later sequential style.opacity animation and outgoing fade inside the same active root. It does not gate motion, scale, rotation or explicit visibility sets. The single-factor native hide case makes the held rectangle disappear after the authored hide, then both variants resume appearance after the root boundary. Represent this as target-local evaluator ownership established by the completed entrance, with root scope and existing explicit visibility precedence. Preserve remove, freeze, active wipes, earlier authored opacity, other targets, public overrides and unsupported concurrent/replacement cases. No clock shifts, node-ID tests or blanket lock in the renderer.

A shape target ID can identify a group in the actual slide. Admit held precedence only when the deck layout supplies a known direct leaf. Group and unknown targets retain the existing fallback evaluator and flattened descendant-opacity behavior. The public standalone evaluator without a slide target classification retains its existing behavior and signature. A bounded evaluator regression compares the same timing structure for a direct leaf and a group, and checks a fresh unrelated sequence.

**Simultaneous geometric animation.** At 1980 ms the plain PowerPoint control matches the product within 0.48 pt and 0.99978 SSIM. The preliminary shadow implementation passes the other eight exact-time samples and misses both simultaneous rotation, scale and motion samples. PowerPoint rotates and uniformly scales the combined paint about its original bounds center. The nine independent offset/time comparisons distinguish this center from the foreground center and the independently translated shadow center. At 1188/600, the beyond-blur control moves the foreground by (+12.75, +16.00) pt relative to plain paint. The paint-union prediction is (+12.50, +15.69) pt. A shadow-only center predicts (+15.97, +20.04) pt. The other two offset signs and two additional native sample times support the union prediction.

For the admitted direct rectangle with an originally axis-aligned shape and a fixed-slide-axis shadow, apply a finite positive uniform animated scale and rotation to the composed paint when there is no active wipe. Let `A` be the animation's linear transform and `d` the original paint union center relative to the foreground center. Apply `(I - A)d` as an additional page translation and preserve the existing independent motion term and clocks. Apply `A` to the fixed physical shadow offset and multiply the radius by the uniform scale. Keep the resolved foreground size and angle from the existing geometry path. Keep static offset behavior, explicit clipping and the unsupported transformed active-wipe fallback. Retire a matching evaluator-owned full entrance clip even after the shape has rotated. Leave nonuniform animation, other placement types and public evaluator transforms in their existing paths.

The preliminary exact-frame diagnostic using that calculation measures 0.48 pt and 0.999684 SSIM for hold, and 0.96 pt and 0.999735 for remove at cutoff 240. Cutoff 250 remains a sensitivity observation and measures 1.92 and 2.40 pt. Source and movie hashes, the 12 exact native decodes, the plain control and candidate diagnostic are in `.claude/scratch/S98-F-X269-animation-pivot.zip`, SHA-256 `7dee09a8078df4510e3f284c20b8b6c93333b89d1ada9d3bc430f4f69cd9942f`. The diagnostic modifies the preliminary rendered scene. The implemented route must produce the result from the unchanged packages.

The fresh native captures and measurements are in `.claude/scratch/S98-later-native-controls.zip`, F-X269. The opposite-reveal receipt and encoded frames are retained separately in `.claude/scratch/S98-F-X269-right-wipe.zip`. The current product's 12.96 pt and 0.98537 wipe comparison, and held opacity/exit failures, are the existing diagnostic REDs. The final exact-time independent comparisons retain the original 1 pt and 0.99 limits.

## Consumer map

| Rule | Entry points and outputs | Governed behavior | Stages |
|---|---|---|---|
| Static shadow | Deterministic slide render, layout shadow resolution, raster and SVG lowering | Neutral outer-shadow effect and paint bounds | Resolve geometry and alpha, render and compare native PDF |
| Wipe paint domain | `evaluate_timeline`, `render_timeline_deterministic`, raster and SVG lowering | Timeline resolves state. Render derives the mask and composes it with clipping and paint | Resolve at exact native sample, lower, render and compare |
| Held entrance lifetime | Same timeline evaluator and rendering routes | Effective state composes the entrance with later opacity and exit | Observe active/completed hold/remove states at retained times |
| Uniform animated shadow paint | `apply_timeline_state`, deterministic timeline render and raster/SVG lowering | Paint-union center determines the extra translation. Animation transforms shadow offset and blur | Resolve original support, apply existing animation, compare held, remove and plain outputs |

## Behavior contracts and evidence

The plain-paint entrance uses `clamp(8*p - 7*u, 0, 1)` and exit uses its complement. F-X267 records the source and native observations for this finite family. The animation geometry and SSIM limits are 1 pt and 0.99. Retain source-specific cutoff 240 and sensitivity control 250 and their original applicability. Preserve source timing, public clip authority and PDF's existing unsupported effect handling. The approved bound is the direct opaque rectangle and the scoped timing transitions above. The new effect enum variant is additive and uses existing public entry points.

## Dependency readiness

F-X267 is done in BACKLOG. Its plain-paint and hold/remove controls provide the comparison boundary. They leave A269-1 through A269-3 open.

## Acceptance criteria

| ID | Input | Expected evidence | Consumers | Local / final evidence |
|---|---|---|---|---|
| A269-1 | Regenerated plain, transformed, overlapping and 0/6/12 pt controls | Independent foreground bounds, shadow extent and falloff fit the retained case limits | Layout and static raster/SVG render | Compare with lossless regenerated native static output. F-X429 retains the original native sources and outputs |
| A269-2 | Same shadowed source in the retained directional wipe samples plus plain paint | Correct expanded mask domain and preserved plain behavior at exact existing sample times, with 1 pt and 0.99 limits retained | Timeline, lowering, raster/SVG | Use existing wipe direction/public clip and soft-mask lowering tests as controls. Compare regenerated exact-time samples. F-X429 retains the original source comparisons |
| A269-3 | Matched held/remove entrance sources followed by opacity and exit | Match independently observed visibility and paint across the three stages, preserving clocks and source order | Timeline state and raster/SVG | Establish a discriminating scoped regression from the paired native captures. Recheck exact native samples with regenerated paired inputs. F-X429 retains original-file proof |

## Test matrix

| Case | Modes | Wrong implementation rejected |
|---|---|---|
| C269-1 | Plain vs shadowed static, transformed and overlapping | Fitted geometry offset or per-shape clipping masquerading as falloff parity |
| C269-2 | Plain vs expanded paint with opposite directions and explicit clipping | A mask bounded to foreground alone or a dropped caller clip |
| C269-3 | Active, held and removed entrance with later opacity and exit | Always discarded hold or unconditional reuse of the entrance mask |
| C269-4 | Beyond-blur offset, plain and reversed offset at the same time | Shadow-only extent, fitted clock or unchanged foreground-domain ramp |
| C269-5 | Zero/6/12 pt static blur and paired 20-degree rotate flag | Linear box-blur step, doubled radius, incorrect fixed-axis offset or changed foreground |
| C269-6 | Same-target explicit hide, root boundary and unrelated target | Global held visibility lock or precedence leaking beyond the effect owner |
| C269-7 | Positive, opposed and beyond-blur shadow offsets during uniform scale, motion and rotation, with plain and static controls | Rotation around the foreground or shadow center alone, or an animated shadow retaining its static offset and radius |

## Rejected alternatives

- Replacing original native references with samples generated by the product removes independent evidence.
- Fitting offsets, changing sample clocks or relaxing source-specific cutoffs hides the effect under test.

## Test plan

**Test gate**: regression.

Retain `native_wipe_mask_projects_all_directions_and_respects_public_clip` and `native_soft_wipe_lowers_one_mask_without_losing_caller_clip_authority` as local controls. Add an exact shadow support and alpha-profile test in the existing raster test carrier and a raster/SVG same-scene mask-order and clip discriminator in the existing SVG carrier. Extend the timing test carrier with matched held/remove and explicit hide and unrelated target controls. Scope changes to the existing resolver, timeline, render lowering, neutral effect, raster, SVG and PDF color check. The final integrated gate must execute the deterministic render checks and the three native comparisons in the acceptance table, retaining input hashes, exact sample identities and measured outcomes.

## HLD impact

- `docs/hld/08-rendering-spec.md`, shadow composition, animation paint and backend boundaries.
- `docs/hld/12-testing-strategy.md`, native provenance and separate comparison cases.
- `docs/hld/14-development-backlog.md`, F-X269 scope and qualified outcomes.

## Risk routing

- Layout/effect composition and numeric boundaries. Verify actual extents, retained fixed thresholds, caller clips, deterministic font mode and unchanged plain-paint controls.
- Independent native comparison. Pin PowerPoint, source, PDF/movie, exact time samples and measurement tools. Review applicability of any different native build before adopting its results.
- Public effect extension in an existing non-exhaustive enum. No source break or new dependency is proposed. Verify existing match sites, shared Word effects and PDF conformance. Run the actual affected publication and WASM riders in the final union.
- Resource behavior. In the analytical rectangle path the pixel work is bounded by the page-clipped destination, independently of blur radius. Verify large-radius and non-finite refusal and retained foreground coverage.

## Hash harness

No harness change is assumed at design intake. Identify affected ordinary and animated outputs before implementation, and isolate any intentional delta for independent review.

## Implementation checklist

- Original source and native static, wipe and held/remove authentication carries to F-X429 in S113.
- [x] Establish the exact paint and timing contract and scope and size the implementation.
- [x] Approve the revised plan and run scoped RED/GREEN and independent microscope against the implementation.
- [x] Run the final integrated deterministic, native and publication verification gates.

## Open questions

Q-S98-03, A269-1 through A269-3. New independently captured static radius and rotation controls, opposing and beyond-blur wipe controls and a held explicit-hide discriminator establish the bounded design. The user directed fresh evidence generation where originals are unavailable. The missing original source bytes remain historical custody debt. Use the fresh matched controls for scoped design and comparison, and retain the original metrics and final provenance check. The work is re-estimated at L because it needs independent raster, SVG and evaluator changes rather than a threshold adjustment.

S98 generated a static plain/shadow/rotation/overlap deck and a schema-qualified timing pair differing only in the entrance node's hold/remove literal. PowerPoint 16.115.3 build 26112915 exported the static deck and both 1080p movies. At 150 DPI the four foreground bounds match the deterministic product exactly. The plain shadow case differs by 4.32 pt at the retained grayscale cutoff. Ten exact-time deterministic/native comparisons show 12.96 pt and 0.98537 SSIM at the shadowed wipe midpoint. At opacity and exit midpoints the product lightens both variants. PowerPoint retains the darker foreground in the held variant. The product diagnostic binds the retained S97 artifact. Source-bound tests must reproduce the failures on the claimed Base before changing product behavior.

## Scoped implementation checkpoint

The reviewed implementation is `82350547803fe6db093efa72953f3dc173c341bc` from claim Base `460e27cb809676ddc87349291a49b63ed0901c42` under the canonical contract at `319a6287f6fffbbba6337510349dedfa862d9d47`. Source and HLD diff SHA-256 is `7eef2b353df290b364578e53c566a1da12e1d1378333bccd373469dbbf278017`. Scoped RED and GREEN checks and [independent microscope pass 2](../reviews/F-X269-all-pass-2.md) support this checkpoint. The unchanged regenerated inputs and exact source-bound comparator passed 10 primary and 17 additional timing samples at the deciding cutoff 240, with at most 0.96 pt position error and at least 0.999438 SSIM. Static foreground bounds matched exactly and measured shadow bounds were within 0.48 pt. Native and product intake hashes and measurement receipts are recorded in `.claude/scratch/S98-F-X269-source-bound.zip`, SHA-256 `6c06159b8ce19459537eb33c29155e527d7d86e01c275b79cc6d86f8b1a0dc4a`. Retain the adverse cutoff 250 sensitivity and historical source custody debt in final reconciliation. Integrated suite, hash, native source and timing, publication and WASM gates remain pending. The Word sample harness is expected to stay unchanged. The qualified PowerPoint shadow output intentionally changes.

## Approved S98 close scope

S98 verifies the reviewed PowerPoint behavior on independently captured regenerated inputs. F-X429 retains historical source authentication, the exact original static and timing comparisons, the 1 pt and 0.99 limits, and the original cutoff sensitivity checks. The user approved this carry.
