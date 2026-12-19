# F-X219, Qualify full-range text watermark interoperability

**Status**: draft
**Sprint**: S113
**Size**: M
**Depends on**: F-X201

## Problem

`Document::set_drawingml_text_watermark_for` in `crates/rdocx/src/document.rs` refuses every text watermark opacity except 0.5 because previous native Word and LibreOffice endpoint controls disagreed with authored semantic opacity. The half-opacity representation and its strict source fingerprint are qualified. F-X201 is done in BACKLOG.

## Spec reference

- HLD14, F-X219, full zero-to-one real text opacity and retention of failed endpoint evidence.
- HLD03, Owned publication and causal paths, staged source and retained authority.
- HLD04, Checked Word operation source ownership, selected header and complete physical owner preservation.
- HLD08, Word watermarks and Authored Word page appearance and note references, actual selected paint, true text, alpha and rotation.
- HLD10, Python Word document operations and section-aware page authoring, unchanged public section API.
- HLD12, Word live-story and page-authoring controls, actual native and independent package evidence.
- HLD15, Deterministic rendering, stable bundled-font baselines.

## Approach

Keep the existing signatures and checked staging path. The candidate must preserve genuine text at the requested API opacity, a styled WPS representation, an equivalent genuine VML fallback and one selected branch. On 2026-12-18 the user authorized qualifying the Word-native transparency interpretation in the owned Word branch. This revises the earlier blanket rule against complementing authored alpha for that branch. The 0.5 guard remains until the full acceptance matrix qualifies a faithful representation. Preserve ordinary imported opacity semantics, the API range and units, and the existing validation and owner checks.

Any supported correction stays in existing `rdocx/src/document.rs`, existing Word run-properties/drawing projection and layout engine only if the chosen source earns it, and existing regression and Python test carriers. Preserve header variant selection, placement, dimensions, rotation, reserved identity, source fingerprints and strict checked replacement. Keep legacy VML and image paths unchanged. Full-range admission is an intentional labelled behavior change, not a cleanup.

First authenticate the prior endpoint inputs. A minimal design discriminator compares the same editable text, on the same background, at 0, 0.25, 0.5, 0.75 and 1 in both native viewers. Capture the selected branch and actual paint before and after native save. This preliminary discriminator chooses whether a representation qualifies for design. Final integrated qualification covers ownership, geometry and reopen as well. S98 intake confirmed Word 16.115.3 build 26112915 and the retained LibreOffice executable reporting 26.2.5.2 `cd7284b4cbbfeb507e630c1aac019f4157393acb`, executable SHA-256 `5a5cfc4621df7a9284c1152b9f1a04dbc71e961b5883b7609ba88079abb97940`. The historical endpoint receipt is absent at its cited location.

## Consumer map

| Rule | Entry points and outputs | Governed behavior | Stages |
|---|---|---|---|
| Editable alpha | Rust and Python section watermark authoring, package XML, layout and PDF | Document staging publishes a selected header only after both the active source and fallback are representable | Set, inspect source and getter, render, native save, reopen |
| Physical custody | Existing watermark replacement and removal, including imported VML and inactive branches | Existing source fingerprints govern which physical owner can be changed | Compare original and staged packages, live handles and ordinary reopen |

## Behavior contracts and evidence

The existing Rust and Python APIs and opacity unit interval stay in scope. The qualified half-opacity case remains the control. Zero must be invisible, one fully opaque, and 0.25 and 0.75 must retain their order and distinct alpha in the same physical text. Nonfinite or out-of-range values fail before publication. The concrete carrier, conversion and schema-ordered publication remain pending native evidence. The existing refusal applies until a carrier qualifies.

## Dependency readiness

F-X201 is complete. The pending native source and paint discriminator is a design blocker.

## Acceptance criteria

| ID | Input | Observable result | Consumers | Local / final evidence |
|---|---|---|---|---|
| A219-1 | Zero, asymmetric intermediates, half and full opacity | One selected editable text watermark with faithful requested alpha and existing geometry | Authoring, own layout/PDF, Word, LibreOffice | Full-range source regression and native differential matrix below |
| A219-2 | Replace/remove with active and inactive branches, then invalid input and a changed owner | Qualified active edit only, exact retained inactive source, atomic refusal and usable unrelated handles | Staging, package, Rust and Python | Existing source ownership and refusal controls, ordinary reopen |

## Test matrix

| Case | Modes or state | Expected discriminator |
|---|---|---|
| C219-1 | Same text at 0, 0.25, 0.5, 0.75 and 1 | Asymmetric inputs expose complemented alpha that half opacity alone would pass |
| C219-2 | Active and inactive sources, before/after replacement and after invalid input | Byte comparisons expose destructive fallback replacement or a publication before refusal |

## Rejected alternatives

- Deleting only the guard leaves the demonstrated native endpoint risk unresolved.
- Raster text or flattened RGB violates the editable-text contract. Interpreting transparency globally would change imported generic text fills. The user authorized qualification confined to the Word-native owned branch.
- Repeating the half-opacity positive does not distinguish correct alpha from its complement.

## Test plan

**Test gate**: regression.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing text watermark regression carrier extended with `fx219_text_watermark_full_range_source_and_atomicity` | Actual Base refuses0/0.25/0.75/1, fixed source admits only the faithful selected representation, reads identical requested alpha after save/reopen |
| local scoped | regression | Source ownership and invalid input controls in existing native/Python carriers | Nonfinite/out-of-range, invalid section/variant/font, changed owner and allocation failures preserve package, ids and live handles. Exact no-op, repeated replacement/removal, inactive opaque branches and unrelated header/body/borders remain exact |
| final sprint | differential | Native Word and pinned LibreOffice open, local printing PDF, native save, known close and normal disk reopen at0/0.25/0.5/0.75/1 | Exact app/build and source/font/tool hashes, genuine text with requested alpha, asymmetric values distinguish complement error, one paint, correct rotation/geometry and retained body/header/border regions |
| final sprint | golden | Deterministic own renderer and saved-package alpha inspection | API/getters/source agree, endpoints invisible/opaque correctly, no system-font baseline |

Retain `/private/tmp/S91-F-X201-LO-opacity-endpoints-root-1/failed-endpoint-visual-receipt.json` and the old Word endpoint record in the completed F201 design. Historical receipts remain historical. A native investigation failure cannot become local GREEN or completed interoperability.

## HLD impact

- docs/hld/04-opc-and-packaging.md
- docs/hld/08-rendering-spec.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/14-development-backlog.md

Update implemented intent before microscope/final freeze, preserving pending native qualification explicitly and correcting current scheduling references to S113. Do not rewrite historical delivery entries.

## Risk routing

Parser/serializer: read HLD04 checked source ownership and HLD06 preservation. Final checks retain schema order, namespace scope, exact opaque branches and no-op/refusal byte identity. Layout/font changes: HLD08 and HLD15 deterministic font mode, unchanged bundled inputs and actual native app/build identity. Published API and binding changes, if earned: HLD10, actual affected verified archives below10MiB, both WASM graphs, fresh complete installed family suites and strict typing/stubtest in the final sprint union. External oracles: canonical differential-testing skill, pinned Word and LibreOffice26.2.5.2 with Poppler26.01.0. Native application PDFs are separate from deterministic product baselines. No new dependency, module, crate or tracked font input is planned.

## Hash harness

Expected unchanged for the49 hash and7 deterministic pixel cases. A discovered intentional paint delta must be separately labelled and independently reviewed before the sole baseline writer changes anything. Native outputs are never product baselines.

## Implementation checklist

- [ ] Authenticate Base, prior failure artifacts, source and actual candidate representation authority.
- [ ] Add actual Base RED and minimal faithful correction plus fixed-source GREEN controls.
- [ ] Preserve all ownership, inactive-source and invalid-operation contracts.
- [ ] Update exactly the HLD impact list before source freeze.
- [ ] Pass scoped local checks and independent microscope, with final native debt explicit.
- [ ] Pass the final integrated Word/LibreOffice opacity matrix and own-renderer agreement.
- [ ] Complete delivery records only after actual full-range acceptance.

## Open questions

Q-S98-01, A219-1 and A219-2. The earlier investigation found no shared faithful representation. Establish a concrete source and independent native result under the existing opacity contract before approving this draft. This is an evidence blocker. The previous user-approved carry and 0.5 restriction still apply.

S98 generated five exact-alpha solid-fill inputs. Word 16.115.3 build 26112915 rendered the complement at 0, 0.25, 0.5, 0.75 and 1. LibreOffice 26.2.5.2 and the deterministic product honored the requested values. Word painted both equal-stop gradient probes fully opaque at 0.25 and 0.75. Both carriers failed the independent Word observation. Sources, local printing PDFs, receipts and specifications are in the F-X219 section of `.claude/scratch/S98-generated-native-evidence.zip`. No faithful candidate is established.

On the same current Word build, a real editable header WordArt object placed behind text was saved with independently entered 25% and 75% Text Fill transparency. Its WPS text-box run and duplicated VML text-box run each have `w14:textFill` with `w14:alpha` values 25000 and 75000 respectively. A separate alpha 60000 belongs to the default shadow. This directly confirms native transparency authoring behavior for the same run-level carrier that inverted the synthetic authored opacity. The native source pairs in `.claude/scratch/S98-wave-native-controls.zip` provide source authority for the subsequent user decision to qualify the Word-native encoding.

### Native encoding qualification under the revised user direction

The revised candidate stores Word transparency 100000/75000/50000/25000/0 for API opacity 0/0.25/0.5/0.75/1. The genuine VML textpath retains direct opacity. Open XML SDK 3.0.1 Office2019 and Office2021 checks admitted all five sources. With pinned Poppler at 144 DPI, both Word and LibreOffice reproduced darkest grayscale 255/191/127/64/0 at first open and after each app saved and reopened its own output. Word's nonzero bounds were stable within one pixel. Product placement equivalence and owner-authenticated product projection remain unqualified.

Word rewrote the zero-opacity file to a plain `wps` choice and a VML text box. LibreOffice 26.2.5.2 painted that Word-saved source black with 46,361 dark pixels in the measured central zone. Changing that generated WPS text warp to `textNoShape` did not restore transparency and rotated the visible result toward horizontal. Changing the native reference's selected run fill from theme black to sRGB was pixel-identical in the finite LibreOffice probe. Neither controlled change repaired the cross-editor endpoint. The complete native and cross-editor packet is `.claude/scratch/S98-F-X219-native-encoding.zip`. Keep the 0.5 restriction and the exact failed transition. Any next candidate must preserve rotation, one editable watermark and correct opacity through the Word-to-LibreOffice lifecycle, as well as native same-app reopen and owned product projection.

A genuinely native WordArt control was authored behind the text with 315° rotation and both anchors centered relative to the physical page. The raw WPS and VML alternatives retain the rotated value and native 25% transparency. Word printed the text at approximately −44.77°. LibreOffice preserved the nominal opacity but printed the same visible text horizontally at approximately +0.18°. Centering removed the off-page confound from the earlier native rotated probe. The centered source, ordinary Word and LibreOffice print PDFs and extracted operators are retained in `.claude/scratch/S98-native-rotation-and-apa.zip`. The faithful cross-editor representation requirement remains unsatisfied.
