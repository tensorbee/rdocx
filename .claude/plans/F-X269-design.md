# F-X269, Qualify PowerPoint shadow falloff and wipe paint domains

**Status**: draft
**Sprint**: S98
**Size**: M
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

Isolate static source, foreground and shadow first using a plain control and transformed and overlapping shadowed shapes. Measure static alpha falloff independently of foreground edges before attributing an animation mismatch to the wipe domain. Then compare the same paint through the existing native time and directional controls. Finally test the held entrance against the one-literal remove control with unchanged subsequent opacity and exit. Keep original source/output identities and existing thresholds. The static falloff criterion and precise expanded mask boundary need authenticated native observations before implementation can be designed.

## Consumer map

| Rule | Entry points and outputs | Governed behavior | Stages |
|---|---|---|---|
| Static shadow | Deterministic slide render, layout shadow resolution, raster and SVG lowering | Neutral outer-shadow effect and paint bounds | Resolve geometry and alpha, render and compare native PDF |
| Wipe paint domain | `evaluate_timeline`, `render_timeline_deterministic`, raster and SVG lowering | Timeline resolves state. Render derives the mask and composes it with clipping and paint | Resolve at exact native sample, lower, render and compare |
| Held entrance lifetime | Same timeline evaluator and rendering routes | Effective state composes the entrance with later opacity and exit | Observe active/completed hold/remove states at retained times |

## Behavior contracts and evidence

The plain-paint entrance uses `clamp(8*p - 7*u, 0, 1)` and exit uses its complement. F-X267 records the source and actual native observations for this finite family. The animation geometry and SSIM limits are 1 pt and 0.99. Retain the source-specific cutoff 240 and sensitivity control 250 and their original applicability. Preserve source timing and public clip authority. Exact shadow bounds, falloff, mask-domain policy and held effect composition are pending, as is whether any backend exceeds the present scope. The existing PDF group-effect limitation remains in scope as a refusal/control. No new public signature is proposed.

## Dependency readiness

F-X267 is done in BACKLOG. Its plain-paint and hold/remove controls provide the comparison boundary. They leave A269-1 through A269-3 open.

## Acceptance criteria

| ID | Input | Expected evidence | Consumers | Local / final evidence |
|---|---|---|---|---|
| A269-1 | Original native static shadow and authenticated transformed and overlapping controls | Independent foreground bounds, shadow extent and falloff fit the retained case limits | Layout and static raster/SVG render | Scope the regression after the authority is recovered. Compare with lossless native static output in the final gate |
| A269-2 | Same shadowed source in the retained directional wipe samples plus plain paint | Correct expanded mask domain and preserved plain behavior at exact existing sample times, with 1 pt and 0.99 limits retained | Timeline, lowering, raster/SVG | Use existing wipe direction/public clip and soft-mask lowering tests as controls. Compare original samples in the final gate |
| A269-3 | Matched held/remove entrance sources followed by opacity and exit | Match independently observed visibility and paint across the three stages, preserving clocks and source order | Timeline state and raster/SVG | Establish a discriminating scoped regression from the paired native captures. Recheck exact native samples in the final gate |

## Test matrix

| Case | Modes | Wrong implementation rejected |
|---|---|---|
| C269-1 | Plain vs shadowed static, transformed and overlapping | Fitted geometry offset or per-shape clipping masquerading as falloff parity |
| C269-2 | Plain vs expanded paint with opposite directions and explicit clipping | A mask bounded to foreground alone or a dropped caller clip |
| C269-3 | Active, held and removed entrance with later opacity and exit | Always discarded hold or unconditional reuse of the entrance mask |

## Rejected alternatives

- Replacing original native references with samples generated by the product removes independent evidence.
- Fitting offsets, changing sample clocks or relaxing source-specific cutoffs hides the effect under test.

## Test plan

**Test gate**: regression.

Retain `native_wipe_mask_projects_all_directions_and_respects_public_clip` and `native_soft_wipe_lowers_one_mask_without_losing_caller_clip_authority` as local controls. Before approval, identify the decisive local RED cases tied to the recovered static and held/remove observations. The final integrated gate must execute the deterministic render checks and the three native comparisons in the acceptance table, retaining input hashes, exact sample identities and actual measured outcomes.

## HLD impact

- `docs/hld/08-rendering-spec.md`, shadow composition, animation paint and backend boundaries.
- `docs/hld/12-testing-strategy.md`, native provenance and separate comparison cases.
- `docs/hld/14-development-backlog.md`, F-X269 scope and qualified outcomes.

## Risk routing

- Layout/effect composition and numeric boundaries. Verify actual extents, retained fixed thresholds, caller clips, deterministic font mode and unchanged plain-paint controls.
- Independent native comparison. Pin PowerPoint, source, PDF/movie, exact time samples and measurement tools. Review applicability of any different native build before adopting its results.
- Parser or public API changes require revision if evidence earns them. The draft proposes neither.

## Hash harness

No harness change is assumed at design intake. Identify affected ordinary and animated outputs before implementation, and isolate any intentional delta for independent review.

## Implementation checklist

- [ ] Authenticate the original source and native static, wipe and held/remove evidence.
- [ ] Establish the exact paint and timing contract and scope and size the implementation.
- [ ] Approve the revised plan and run scoped RED/GREEN, independent microscope and integrated gates.

## Open questions

Q-S98-03, A269-1 through A269-3. Recover the original packets or establish documented source identity for a fresh capture, then determine the exact three native behaviors. This is an evidence blocker. The M estimate remains provisional pending those results.

S98 generated a static plain/shadow/rotation/overlap deck and a schema-qualified timing pair differing only in the entrance node's hold/remove literal. PowerPoint 16.115.3 build 26112915 exported the static deck and both 1080p movies. At 150 DPI the four foreground bounds match the deterministic product exactly. The plain shadow case differs by 4.32 pt at the retained grayscale cutoff. Ten exact-time deterministic/native comparisons show 12.96 pt and 0.98537 SSIM at the shadowed wipe midpoint. At opacity and exit midpoints the product lightens both variants. PowerPoint retains the darker foreground in the held variant. This establishes three observed mismatches on fresh inputs. The product comparison binds the retained S97 artifact, and the original capture and direction/extent applicability still require review. Use the F-X269 section of `.claude/scratch/S98-generated-native-evidence.zip` to draft the remedy by effect and identify affected consumers before approving or re-estimating the design.
