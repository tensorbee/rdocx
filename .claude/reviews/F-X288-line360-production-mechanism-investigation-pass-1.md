# F-X288, line360 production mechanism investigation, pass 1

Read-only candidate design work. No product edit, input generation, render, oracle, compiler, import, tracker or HLD change occurred. The original seven failed outcomes and0.5pt bounds remain unchanged. This is not implementation approval or repair qualification.

## Conclusion

The new18pt facts establish a real line-height-sensitive native text-placement effect that the current horizontal frame painter lacks. They strengthen a baseline-policy candidate, but do not close its absolute coordinate authority or the footer overflow rectangle. A complete production amendment resolving all seven failures is not justified yet.

The concrete own-story obstacle omission remains a separately source-closed submechanism. It must eventually use the same qualified prepared rectangle as paint and main-body obstacles, with existing bounded reflow. It cannot supply the still-unknown overflow rectangle. No constant, fitted baseline, page clamp,0.24pt grid, authored-offset rewrite or effective11.04pt font substitution is selected here.

## Authenticated new facts

The F288 owner supplied the final corrected seal for `/private/tmp/rdocx-s961-f288-line360-native-inspection-1`. All45 declared members match their lengths and hashes. This report consumes the existing Root Word actions and extractor outcomes without repeating them.

| Evidence | SHA-256 |
|---|---|
| MANIFEST.json | `6a580bdf51c448e5a0174004838ef14c21b0c483013dd10a86baa5ffc04c0585` |
| REPORT.md | `5ff1cfa3405d9ffd5b8eac417bc485a0555f73c962cc12eaec721373663d0c92` |
| COMPARISON.json | `75c95fb4c65cf0713907e79b94d235f3807c6c87fa5d4bd2cf3416222864bc4c` |
| PHYSICAL_FONT_JOINS.json | `aa01af3ff90e26ab53ae8a3366fd62d84e1b6f35cc2725b4bf237e21f4050d20` |
| CLIP_RECORD_DISCLOSURE_CORRECTION.json | `3e7a9b3d79f26e0f4521c1f208c4e7635cf4c009697e1e27d624a21480254469` |

The actual source-only edit was exact line240 to360,12pt to18pt. Source frame height remains400twips=20pt with hRule exact, font remains nominal11pt Liberation Sans, and frame offsets remain unchanged. Static inspection of the retained source paragraphs confirms no direct textAlignment setting. The header retains margin anchoring and100pt y. The wide footer retains explicit text anchoring,100pt y and216pt width. These actual fixed-height18pt lines satisfy the approved discriminator's source precondition.

The sealed report at `REPORT.md:3` binds Root's two actual Word16.114.4(26110224) exports and the five completed Poppler children. At `:7` it joins both actual subsets to physical LiberationSans-Regular SHA `e5b0af421ea2bfbc1ac8d251d647268087ae82786234c57f757d1f0b90fa8b49`, through global and recursive glyph/hmtx facts. Both native outputs have one page and one occurrence of each relevant label. Observed native em11.04 and descriptor905/-212 remain export facts, not source-font authority.

| Actual label | Retained12pt native baseline | New18pt native baseline | Native change | Ordinary-M library change |
|---|---:|---:|---:|---:|
| HEADER_FRAME |145.44 |150.24 |+4.8 |0 |
| FOOTER_FRAME, wide overflow |781.68 |786.48 |+4.8 |0 |

Header BODY_MARK remains45.6 and FLOW_TARGET27.6. Wide-footer BODY_MARK remains45.6 and FLOW_TARGET remains(288,771.6). The new header maximum library/native word-edge difference is4.291415pt. The library wide-footer frame is still absent from on-page bbox output, its raw baseline remains871.958, and its FLOW_TARGET remains x72 rather than288. These are retained diagnostic failures, not new baselines or completed original acceptance rows.

The disclosure correction matters. Retained12pt clip lists contain two identical records per case, whereas each new18pt list contains one. Header tuples match at[72,635,145,22], and footer tuples match at[72,-1,217,21], but complete sequences differ. `REPORT.md:13`, `:17` and `:29` preserve that limitation. Neither unchanged complete clipping context nor a physical frame rectangle is proved. The correction preserves initial narrative/manifest bytes and does not alter raw measurements.

## Current producer and painter ownership

Current canonical source citations below are from the inspected files, not a newly built artifact.

`crates/rdocx-layout/src/engine.rs:15454` resolves paragraph style and direct properties. At `:15464` ordinary non-drop-cap frame eligibility determines frame width for paragraph layout. At `:15471` the existing paragraph producer creates the shaped block and paint. Adjacent equal frame properties group at `:15534`, with continuations skipped by the furniture consumer. This grouping and Source/field identity must remain intact.

`crates/rdocx-layout/src/convert.rs:189` skips non-exact Word remeasurement for exact lines and `:200` preserves authored line height. The ordinary horizontal frame therefore retains the shared face ascent rather than using authored exact height as its text baseline authority. `crates/rdocx-layout/src/paginator.rs:7133` explicitly passes baseline_policy None. Common paint at `:5890` consequently adds line.ascent. This explains the unchanged library baseline when line height changes while font and placement inputs stay fixed. It does not mean the authored line height is ignored for all container/flow purposes.

`crates/rdocx-layout/src/paginator.rs:7005` owns frame geometry. It derives width and exact/atLeast/automatic height from source and measured content. At `:7046` it distinguishes omitted/margin, explicit text and page anchor bases. At `:7060` it combines the authored offset with that base. `render_frame_blocks` at `:7090` puts this prepared rectangle into the local paint origin. Text bbox and exported clipping cannot replace that geometry owner.

## Existing0.8 policies are distinct, not a drop-in proof

The new measured delta equals0.8 times the6pt exact-line increase. That is evidence for investigating an exact-line-dependent paint policy. It does not alone establish absolute baseline equals0.8*height from a certified origin.

The current source has two different0.8 mechanisms:

- `crates/rdocx-layout/src/paginator.rs:5664` documents a rotated exact-line policy. At `:5718` it uses0.8 times authored line height plus an optional actual face central metric. Its existing main-body tbRl producer resolves alignment at `crates/rdocx-layout/src/engine.rs:4821`. Absent/auto/center adds the central metric, while explicit baseline does not. HLD08 `:1107` limits that qualified rule to main-body tbRl. The new horizontal frames do not automatically inherit that policy or its alignment interpretation.
- `crates/rdocx-layout/src/engine.rs:13021` selects the multilingual exact Word baseline path. At `:17230` that path uses0.8 times actual font size. Font size is unchanged in the new discriminator, so this separate mechanism does not explain the observed4.8pt delta.

Reusing the rotated helper with a conveniently chosen central flag would itself select new horizontal alignment semantics. Reusing the font-em rule would select the wrong varying input. Neither is justified merely because both source constants contain0.8.

For a fixed origin, a height-minus-fixed-descent term would instead change by6pt. The new facts constrain that simple counterfactual, but an independently fixed absolute origin is not established by the clip/bbox evidence. The observed baseline difference combines origin and within-frame text-placement changes. A coefficient match cannot remove that ambiguity or justify an intercept/offset adjustment.

## Reservation is concrete, overflow geometry remains missing

`crates/rdocx-layout/src/paginator.rs:503` prepares one rectangle for the frame group. At `:511` it adds that rectangle only to body_frame_wraps, then skips ordinary-flow height. At `:634` furniture reflow may return immediately when its separate wraps list is empty. At `:652` the solver consumes only wraps, so a frame-only own-story obstacle is missing. The prior fitting footer and144/216pt width facts already distinguish this from an overflow-only or hardcoded-width issue.

A future membership repair has a concrete invariant: the same admitted rectangle and wrap distances feed selected furniture own-story reservations and existing main-body reservations, while FrameContinuation is not painted or reserved twice. Existing Flow-only iteration at `:664` prevents the group from wrapping around itself. The furniture union policy at `:4917` and `:4969`, legitimate rebreak requirement at `:5019`, and complete-state32-candidate solver at `:638` through `:704` must remain. Paint-only movement or a second independently computed obstacle would violate that invariant.

This source-closed membership direction is still insufficient for the original explicit-text footer. The current footer origin at `crates/rdocx-layout/src/paginator.rs:619` depends on page height, footer distance and actual story flow height. Authored text offset is then added at `:7062`. The resulting rectangle is off-page in the retained source. Adding only that off-page rectangle to own-story wraps cannot reserve the on-page native flow band.

The18pt footer result keeps FLOW_TARGET fixed while its frame label moves4.8pt, but source frame height remains20pt and clip-record count changes. It supplies no independent physical frame top/bottom or primary overflow boundary. Page-minus-frame-height, page-minus-line-height, descent-based caps and paint-only clamps remain unselected hypotheses. The presence of an on-page label is not a license to infer which rectangle Word used for flow.

## Remaining amendment closure

No complete production amendment is recommended from these facts alone. The precise unresolved mechanism is the absolute baseline authority for qualified horizontal exact frames, together with the footer overflow rectangle before painting and reservation. A later contract must name the source condition and producer for each, preserve nominal fonts/authored offsets, and transport one geometry consistently through paint, own-story reflow and body clearance. It must also retain non-exact/unsupported fallback, paragraph grouping, alignment behavior and actual selected variants. General body frames, drop caps, global font metrics and all-coordinate quantization remain outside this scope.

The existing private header/footer semantics at `crates/rdocx-layout/src/paginator.rs:315` and paint view at `:7128` are concrete possible transport seams after that rule is justified. Their existence is an implementation opportunity, not missing proof of the rule itself. This report selects no new API, carrier, measurement campaign, numeric tolerance or source edit and asks no user preference about an unresolved engineering fact.

HLD08 `:2106` still describes the current missing own-story reservation and at `:2127` retains all seven exceptions. Initial F288 HLD impact remains None until a complete independently reviewed production amendment supplies its definitive work list. A1-A6, original0.5pt bounds, original seven sources, affected public/native lifecycle controls and integrated resource/hash obligations remain due. The two new facts do not complete F288 or turn any prior failure into a pass.

## Source and retained-input pins

| Input | SHA-256 |
|---|---|
| crates/rdocx-layout/src/engine.rs | `0b5a2acb45209989a877a056e69d218c396b57e76fa1233f1daf0ec587c5353c` |
| crates/rdocx-layout/src/paginator.rs | `6730b92008d9c7599c6dc8d4526c376b604f49d77d6f357684e971f7817a5597` |
| crates/rdocx-layout/src/convert.rs | `802897fe95f82ed84c8de89e3a92a50c89bbc880e01588afaaa761a561847f07` |
| .claude/plans/F-X288-design.md | `165590ce13ca56099684a90d71c82215da86f4af847eb3f67dc56f58b22a5c88` |
| docs/hld/08-rendering-spec.md | `ae6123dc79a66b1f067580cd65593a2b61447ff1e647dfab819149502af9fc74` |

The retained source-closure F288 candidate SHA is `a948cb668074c678f4a1d51c7f101b40ac120c4384ea28f69a3fa09d2bdaaa7b`. Prior nine-native fact report SHA is `d4a67564171d604efab45d6dc5bf15ea06fb63416f36d9da57d6f2449e69619e`. Prior cross-face source-term report SHA is `6c1675e4dfde1c4dfa95970765f677f14be790b228112f016f9550fb799fbaaf`. These retained facts constrain the current candidate and are not relabeled post-repair evidence.
